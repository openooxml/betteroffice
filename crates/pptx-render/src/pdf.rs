//! Vector PDF pages for laid-out slides.

use std::collections::HashMap;
use std::sync::Arc;

use ooxml_drawingml::GeometryPathCommand;
use ooxml_pdf::{
    Affine as PdfAffine, Cluster, Color, Dash, Document, FillRule, Font as PdfFont,
    FontId as PdfFontId, Glyph, GlyphRun, ImageData, ImageId, ImageSource, LineJoin,
    LinearGradient, LinkTarget, Op, Page, Paint as PdfPaint, Path as PdfPath, PathSeg, Point,
    RadialGradient, Rect as PdfRect, Stroke as PdfStroke, TextMode,
};
use ooxml_text::{BaseDirection, FontId, FontStore, bidi_paragraphs};

use crate::RenderError;
use crate::display_list::{
    GradientType, Paint, PositionedTextLine, PositionedTextRun, Primitive, SurfaceDisplayList,
    TextLinkTarget, TextParagraph, Transform as SlideTransform,
};

const PT: f32 = 72.0 / 96.0;
const BROWSER_FONT_ID: u32 = u32::MAX;

#[derive(Debug, Clone, PartialEq)]
pub struct PdfWarning {
    pub page: Option<u32>,
    pub kind: PdfWarningKind,
}

#[non_exhaustive]
#[derive(Debug, Clone, PartialEq)]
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
    /// A link used an unsupported URI scheme.
    LinkSchemeRejected,
    /// A referenced named destination was missing.
    DestinationMissing { name: String },
    /// Vertical text could not be written.
    VerticalTextUnsupported,
    /// A drawing operation could not be written.
    OpUnsupported,
    /// Text of a run could not be mapped.
    TextUnmapped,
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

/// Turns slides into pages of one PDF document.
pub struct PdfBuilder {
    document: Document,
    fonts: HashMap<FontKey, Option<PdfFontId>>,
    images: HashMap<String, Option<ImageId>>,
    warnings: Vec<PdfWarning>,
}

impl PdfBuilder {
    pub fn new() -> Self {
        Self {
            document: Document {
                pages: Vec::new(),
                fonts: Vec::new(),
                images: Vec::new(),
                outline: Vec::new(),
                lang: None,
                metadata: None,
            },
            fonts: HashMap::new(),
            images: HashMap::new(),
            warnings: Vec::new(),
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

    /// Records a warning the caller observed while preparing the slides.
    pub fn add_warning(&mut self, warning: PdfWarning) {
        if !self.warnings.contains(&warning) {
            self.warnings.push(warning);
        }
    }

    pub fn finish(self) -> (Document, Vec<PdfWarning>) {
        (self.document, self.warnings)
    }

    /// Appends `slide` as the document's next page.
    pub fn add_slide(&mut self, slide: PdfSlide<'_>) -> Result<(), RenderError> {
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
        let ops = {
            let mut paint = SlidePaint {
                builder: self,
                fonts,
                media,
                page,
                destination,
                ops: Vec::new(),
                reading_index: 0,
            };
            paint.ops.push(Op::Dest {
                name: format!("slide-{index}"),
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
            for primitive in &list.primitives {
                paint.primitive(primitive)?;
            }
            paint.ops
        };
        self.document.pages.push(Page {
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
    page: u32,
    destination: &'a dyn Fn(&TextLinkTarget) -> Option<String>,
    ops: Vec<Op>,
    reading_index: u32,
}

impl SlidePaint<'_> {
    fn warn(&mut self, kind: PdfWarningKind) {
        let warning = PdfWarning {
            page: Some(self.page),
            kind,
        };
        if !self.builder.warnings.contains(&warning) {
            self.builder.warnings.push(warning);
        }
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
            let index = self.builder.document.fonts.len() as u32;
            self.builder.document.fonts.push(PdfFont {
                data: Arc::from(bytes),
                index: 0,
                coords: Vec::new(),
            });
            PdfFontId(index)
        });
        self.builder.fonts.insert(key, entry);
        entry
    }

    fn pdf_image(&mut self, asset: &str) -> Option<ImageId> {
        if let Some(&entry) = self.builder.images.get(asset) {
            return entry;
        }
        let entry = (self.media)(asset).map(|bytes| {
            let index = self.builder.document.images.len() as u32;
            self.builder.document.images.push(ImageData {
                source: ImageSource::Encoded(Arc::from(bytes)),
            });
            ImageId(index)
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
        parsed.sort_by(|left, right| left.0.total_cmp(&right.0));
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
        if stroke.head_end.is_some() || stroke.tail_end.is_some() {
            self.warn(PdfWarningKind::OpUnsupported);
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

    fn primitive(&mut self, primitive: &Primitive) -> Result<(), RenderError> {
        let affine = local_affine(primitive);
        self.ops.push(Op::PushState);
        if let Some(affine) = affine {
            self.ops.push(Op::Transform(affine));
        }
        match primitive {
            Primitive::Shape {
                x,
                y,
                w,
                h,
                path,
                fill,
                stroke,
                shadow,
                clip: shape_clip,
                even_odd,
                ..
            } => {
                if shadow.is_some() {
                    self.warn(PdfWarningKind::EffectDropped);
                }
                let bounds = [*x, *y, *w, *h];
                let Some(outline) = shape_path(path, bounds) else {
                    self.ops.push(Op::PopState);
                    return Ok(());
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
                    self.ops.push(Op::StrokePath {
                        path: outline,
                        stroke: style,
                        paint,
                    });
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
                if shadow.is_some() || !effects.is_empty() || tile.is_some() {
                    self.warn(PdfWarningKind::EffectDropped);
                }
                let frame = [*x, *y, *w, *h];
                let (kept_x, kept_y) = crop.kept();
                if kept_x <= 0.0 || kept_y <= 0.0 {
                    self.ops.push(Op::PopState);
                    return Ok(());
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
                if let Some(asset_id) = asset_id {
                    if let Some(image) = self.pdf_image(asset_id) {
                        let rect = PdfRect {
                            x: (dest.x - crop.left * dest.w / kept_x) * PT,
                            y: (dest.y - crop.top * dest.h / kept_y) * PT,
                            width: dest.w / kept_x * PT,
                            height: dest.h / kept_y * PT,
                        };
                        let bounded = !crop.is_whole() || path.is_some();
                        if bounded {
                            if let Some(outline) = outline.clone() {
                                self.ops.push(Op::PushState);
                                self.ops.push(Op::Clip {
                                    path: outline,
                                    rule: FillRule::NonZero,
                                });
                                self.ops.push(Op::Image {
                                    image,
                                    rect,
                                    opacity: 1.0,
                                    alt: None,
                                });
                                self.ops.push(Op::PopState);
                            }
                        } else {
                            self.ops.push(Op::Image {
                                image,
                                rect,
                                opacity: 1.0,
                                alt: None,
                            });
                        }
                    } else {
                        self.warn(PdfWarningKind::ImageUndecodable);
                    }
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
                    return Ok(());
                }
                if !*overflow {
                    self.ops.push(Op::PushState);
                    self.ops.push(Op::Clip {
                        path: rect_path([*x, *y, *w, *h]),
                        rule: FillRule::NonZero,
                    });
                }
                for line in lines {
                    for run in &line.runs {
                        self.text_run(run, line);
                    }
                }
                self.links(paragraphs, lines);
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
                for child in primitives {
                    self.primitive(child)?;
                }
                self.ops.push(Op::PopState);
            }
            Primitive::Placeholder { .. } => {}
        }
        self.ops.push(Op::PopState);
        Ok(())
    }

    fn text_run(&mut self, run: &PositionedTextRun, line: &PositionedTextLine) {
        if run.glyphs.is_empty() {
            return;
        }
        if run.font_id == BROWSER_FONT_ID {
            self.warn(PdfWarningKind::FontSubstituted);
            return;
        }
        let Some(font) = self.pdf_font(FontId::from_u32(run.font_id)) else {
            self.warn(PdfWarningKind::FontSubstituted);
            return;
        };
        let Some(color) = parse_color(&run.color) else {
            self.warn(PdfWarningKind::Other);
            return;
        };
        if !run.font_size_px.is_finite() || run.font_size_px <= 0.0 {
            self.warn(PdfWarningKind::Other);
            return;
        }
        let size = run.font_size_px * PT;
        let Some(origin_x) = run
            .glyphs
            .iter()
            .map(|glyph| glyph.x + glyph.x_offset)
            .find(|x| x.is_finite())
        else {
            return;
        };
        let baseline = line.baseline;
        let mut glyphs = Vec::with_capacity(run.glyphs.len());
        for glyph in &run.glyphs {
            let Ok(id) = u16::try_from(glyph.glyph_id) else {
                self.warn(PdfWarningKind::TextUnmapped);
                return;
            };
            let x = glyph.x + glyph.x_offset;
            let y = glyph.y_offset;
            if !x.is_finite() || !y.is_finite() || !glyph.advance.is_finite() {
                self.warn(PdfWarningKind::TextUnmapped);
                return;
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
        self.ops.push(Op::GlyphRun(GlyphRun {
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
            paint: PdfPaint::Solid(color),
            mode: TextMode::Fill,
            reading_index: self.reading_index,
        }));
        self.reading_index += 1;
        self.decorations(run, line, color);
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

    fn links(&mut self, paragraphs: &[TextParagraph], lines: &[PositionedTextLine]) {
        if paragraphs
            .iter()
            .all(|paragraph| paragraph.links.is_empty())
        {
            return;
        }
        // A link range counts UTF-16 units from its paragraph's start, while a positioned run
        // counts from the story's start, where the paragraph break is one more unit.
        let mut bases = Vec::with_capacity(paragraphs.len());
        let mut base = 0u32;
        for paragraph in paragraphs {
            bases.push(base);
            let length: usize = paragraph
                .runs
                .iter()
                .map(|run| run.text.encode_utf16().count())
                .sum();
            base = base
                .saturating_add(u32::try_from(length).unwrap_or(u32::MAX))
                .saturating_add(1);
        }
        let texts: Vec<String> = paragraphs
            .iter()
            .map(|paragraph| paragraph.runs.iter().map(|run| run.text.as_str()).collect())
            .collect();
        let destination = self.destination;
        for line in lines {
            for run in &line.runs {
                let Some(paragraph) = paragraphs.iter().zip(&texts).zip(&bases).find_map(
                    |((paragraph, text), &base)| {
                        let start = run.start.checked_sub(base)? as usize;
                        let end = run.end.checked_sub(base)? as usize;
                        (end <= text.encode_utf16().count()
                            && utf16_slice(text, start, end).as_deref() == Some(run.text.as_str()))
                        .then_some((paragraph, base))
                    },
                ) else {
                    continue;
                };
                let (paragraph, base) = paragraph;
                for link in &paragraph.links {
                    let start = base.saturating_add(link.start).max(run.start);
                    let end = base.saturating_add(link.end).min(run.end);
                    if start >= end {
                        continue;
                    }
                    let Some(rects) = glyph_rects(run, line, start, end) else {
                        continue;
                    };
                    let target = match &link.target {
                        TextLinkTarget::Url { href } => match url_target(href) {
                            Some(target) => target,
                            None => {
                                self.warn(PdfWarningKind::LinkSchemeRejected);
                                continue;
                            }
                        },
                        other => match destination(other) {
                            Some(name) => LinkTarget::Dest(name),
                            None => {
                                self.warn(PdfWarningKind::DestinationMissing {
                                    name: destination_name(other),
                                });
                                continue;
                            }
                        },
                    };
                    self.ops.push(Op::Link { rects, target });
                }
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

fn utf16_slice(text: &str, start: usize, end: usize) -> Option<String> {
    let mut out = String::new();
    let mut offset = 0usize;
    for character in text.chars() {
        let length = character.len_utf16();
        if offset >= start && offset + length <= end {
            out.push(character);
        }
        offset += length;
    }
    Some(out)
}

fn glyph_rects(
    run: &PositionedTextRun,
    line: &PositionedTextLine,
    start: u32,
    end: u32,
) -> Option<Vec<PdfRect>> {
    let mut left = f32::INFINITY;
    let mut right = f32::NEG_INFINITY;
    for glyph in &run.glyphs {
        if glyph.cluster < start || glyph.cluster >= end {
            continue;
        }
        let x = glyph.x + glyph.x_offset;
        left = left.min(x);
        right = right.max(x + glyph.advance);
    }
    if !left.is_finite() || right <= left {
        return None;
    }
    let top = line.baseline - run.font_size_px * 0.85;
    let bottom = line.baseline + run.font_size_px * 0.2;
    Some(vec![PdfRect {
        x: left * PT,
        y: top * PT,
        width: (right - left) * PT,
        height: (bottom - top) * PT,
    }])
}

fn utf16_to_byte(text: &str) -> Vec<usize> {
    let mut offsets = vec![0usize; text.encode_utf16().count() + 1];
    let mut utf16 = 0usize;
    for (byte, character) in text.char_indices() {
        for _ in 0..character.len_utf16() {
            offsets[utf16] = byte;
            utf16 += 1;
        }
    }
    offsets[utf16] = text.len();
    offsets
}

fn clusters_for(run: &PositionedTextRun) -> Vec<Cluster> {
    let offsets = utf16_to_byte(&run.text);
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
    let starts: Vec<usize> = run.glyphs.iter().map(byte_of).collect();
    let mut distinct: Vec<usize> = starts.clone();
    distinct.sort_unstable();
    distinct.dedup();
    let mut ends: HashMap<usize, usize> = HashMap::with_capacity(distinct.len());
    for (index, &start) in distinct.iter().enumerate() {
        let next = distinct.get(index + 1).copied().unwrap_or(text_len);
        ends.insert(start, next);
    }
    let mut clusters = Vec::new();
    let mut used = HashMap::<usize, usize>::new();
    let mut before = 0u32;
    let mut index = 0usize;
    while index < run.glyphs.len() {
        let start = starts[index];
        let mut end = index + 1;
        while end < run.glyphs.len() && starts[end] == start {
            end += 1;
        }
        let mut text_end = *ends.get(&start).unwrap_or(&text_len);
        if let Some(&seen) = used.get(&start) {
            text_end = seen;
        } else {
            used.insert(start, start);
        }
        clusters.push(Cluster {
            glyphs: before..(index as u32 + (end - index) as u32),
            text: (start as u32)..(text_end as u32),
        });
        before = end as u32;
        index = end;
    }
    clusters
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
    use crate::display_list::PositionedGlyph;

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
