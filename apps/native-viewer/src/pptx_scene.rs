use std::collections::{BTreeMap, HashMap};

use anyhow::{Context, Result, bail};
use betteroffice_pptx::{
    GradientType, ImageCrop, Paint, PositionedGlyph, PositionedTextLine, PositionedTextRun,
    PptxPackage, Presentation, Primitive, Stroke as DisplayStroke, SurfaceDisplayList, Transform,
};
use ooxml_drawingml::GeometryPathCommand;
use serde_json::{Value, json};
use vello::kurbo::{Affine, BezPath, Rect, Shape, Stroke};
use vello::peniko::{Blob, Color, Fill, FontData, Gradient, ImageBrush, ImageData};
use vello::{Glyph, Scene};

use crate::scene_shared::{PageScene, SkipStats, color, draw_transformed_placeholder, with_dashes};

const CARET_DRIFT_TOLERANCE_PX: f32 = 0.05;
const ARIAL_REGULAR: &[u8] =
    include_bytes!("../../../packages/fonts/assets/LiberationSans-Regular.ttf");
const ARIAL_BOLD: &[u8] = include_bytes!("../../../packages/fonts/assets/LiberationSans-Bold.ttf");
const ARIAL_ITALIC: &[u8] =
    include_bytes!("../../../packages/fonts/assets/LiberationSans-Italic.ttf");
const ARIAL_BOLD_ITALIC: &[u8] =
    include_bytes!("../../../packages/fonts/assets/LiberationSans-BoldItalic.ttf");
const FONT_FACES: &[(&str, bool, bool, &[u8])] = &[
    ("Arial", false, false, ARIAL_REGULAR),
    ("Arial", true, false, ARIAL_BOLD),
    ("Arial", false, true, ARIAL_ITALIC),
    ("Arial", true, true, ARIAL_BOLD_ITALIC),
];

pub struct PptxSceneResources {
    fonts: PptxFonts,
    images: PptxImages,
    pub font_faces: Vec<String>,
}

#[derive(Default)]
pub struct PptxSlideSummary {
    primitives: BTreeMap<String, PrimitiveCounts>,
    pub glyph_audit: GlyphAudit,
}

#[derive(Default)]
struct PrimitiveCounts {
    total: usize,
    translated: usize,
    skipped: usize,
}

#[derive(Default)]
pub struct GlyphAudit {
    pub glyph_runs: usize,
    pub glyphs: usize,
    pub caret_stops_checked: usize,
    pub missing_caret_stops: usize,
    pub drifted_caret_stops: usize,
    pub max_caret_drift_px: f32,
    pub width_checks: usize,
    pub drifted_widths: usize,
    pub max_width_drift_px: f32,
    drift_samples: Vec<String>,
}

impl PptxSlideSummary {
    pub fn structured(&self, skipped: &SkipStats) -> Value {
        let primitives = self
            .primitives
            .iter()
            .filter(|(kind, _)| kind.as_str() != "background")
            .map(|(kind, counts)| {
                (
                    kind.clone(),
                    json!({
                        "total": counts.total,
                        "translated": counts.translated,
                        "skipped": counts.skipped,
                    }),
                )
            })
            .collect::<BTreeMap<_, _>>();
        let background = self.primitives.get("background").map_or_else(
            || json!({ "present": false, "translated": false, "skipped": false }),
            |counts| {
                json!({
                    "present": true,
                    "translated": counts.translated == 1,
                    "skipped": counts.skipped == 1,
                })
            },
        );
        let total = self
            .primitives
            .iter()
            .filter(|(kind, _)| kind.as_str() != "background")
            .map(|(_, counts)| counts.total)
            .sum::<usize>();
        let translated = self
            .primitives
            .iter()
            .filter(|(kind, _)| kind.as_str() != "background")
            .map(|(_, counts)| counts.translated)
            .sum::<usize>();
        let skipped_total = self
            .primitives
            .iter()
            .filter(|(kind, _)| kind.as_str() != "background")
            .map(|(_, counts)| counts.skipped)
            .sum::<usize>();
        json!({
            "background": background,
            "primitives": primitives,
            "totals": {
                "total": total,
                "translated": translated,
                "skipped": skipped_total,
            },
            "skipReasons": &skipped.reasons,
            "glyphAudit": {
                "glyphRuns": self.glyph_audit.glyph_runs,
                "glyphs": self.glyph_audit.glyphs,
                "caretStopsChecked": self.glyph_audit.caret_stops_checked,
                "missingCaretStops": self.glyph_audit.missing_caret_stops,
                "driftedCaretStops": self.glyph_audit.drifted_caret_stops,
                "maxCaretDriftPx": self.glyph_audit.max_caret_drift_px,
                "widthChecks": self.glyph_audit.width_checks,
                "driftedWidths": self.glyph_audit.drifted_widths,
                "maxWidthDriftPx": self.glyph_audit.max_width_drift_px,
                "driftSamples": &self.glyph_audit.drift_samples,
                "tolerancePx": 0.05,
            },
        })
    }

    fn seen(&mut self, kind: &str) {
        self.primitives.entry(kind.to_owned()).or_default().total += 1;
    }

    fn translated(&mut self, kind: &str) {
        self.primitives
            .entry(kind.to_owned())
            .or_default()
            .translated += 1;
    }

    fn skipped(&mut self, kind: &str) {
        self.primitives.entry(kind.to_owned()).or_default().skipped += 1;
    }
}

impl PptxSceneResources {
    pub fn new(presentation: &mut Presentation) -> Result<Self> {
        let fonts = PptxFonts::load(|family, bold, italic, bytes| {
            presentation
                .register_font(family, bold, italic, bytes)
                .map_err(anyhow::Error::from)
        })?;
        let images = PptxImages::load(presentation.package());
        let font_faces = fonts.labels.clone();
        Ok(Self {
            fonts,
            images,
            font_faces,
        })
    }

    pub fn translate(
        &self,
        display_list: &SurfaceDisplayList,
        max_texture_dimension_2d: u32,
    ) -> Result<(PageScene, PptxSlideSummary)> {
        translate_slide(
            display_list,
            &self.fonts,
            &self.images,
            max_texture_dimension_2d,
        )
    }
}

struct PptxFonts {
    vello: HashMap<u32, FontData>,
    labels: Vec<String>,
}

impl PptxFonts {
    fn load(mut register: impl FnMut(&str, bool, bool, &[u8]) -> Result<u32>) -> Result<Self> {
        let mut vello = HashMap::new();
        let mut labels = Vec::new();
        for &(family, bold, italic, bytes) in FONT_FACES {
            let layout_id = register(family, bold, italic, bytes)
                .with_context(|| format!("register PPTX layout font {family}"))?;
            vello.insert(layout_id, FontData::new(Blob::from(bytes.to_vec()), 0));
            labels.push(format!(
                "{family}{}{}",
                if bold { " bold" } else { "" },
                if italic { " italic" } else { "" }
            ));
        }
        Ok(Self { vello, labels })
    }

    fn vello_face(&self, id: u32) -> Result<&FontData, String> {
        self.vello
            .get(&id)
            .ok_or_else(|| format!("font id {id} was not registered"))
    }
}

enum PptxImage {
    Decoded(ImageData),
    Failed(String),
}

struct PptxImages {
    assets: HashMap<String, PptxImage>,
}

/// Decoded RGBA every picture of one deck may hold together, charged in
/// archive order; the viewer decodes them all when the deck opens.
const MAX_DECK_IMAGE_BYTES: u64 = 1 << 30;

impl PptxImages {
    fn load(package: &PptxPackage) -> Self {
        let mut budget = MAX_DECK_IMAGE_BYTES;
        let assets = package
            .media
            .iter()
            .map(|part| {
                let image = crate::picture_decode::decode_bounded(&part.bytes, false, &mut budget)
                    .map(PptxImage::Decoded)
                    .unwrap_or_else(|error| {
                        PptxImage::Failed(format!(
                            "image {} ({}) is undecodable: {error}",
                            part.part_path, part.content_type
                        ))
                    });
                (part.part_path.clone(), image)
            })
            .collect();
        Self { assets }
    }

    fn get(
        &self,
        asset_id: &str,
        effects: &[pptx_render::ImageEffect],
    ) -> Result<ImageData, String> {
        let mut image = match self.assets.get(asset_id) {
            Some(PptxImage::Decoded(image)) => image.clone(),
            Some(PptxImage::Failed(reason)) => return Err(reason.clone()),
            None => return Err(format!("image asset {asset_id} is missing")),
        };
        if !effects.is_empty() {
            let mut pixels = image.data.data().to_vec();
            pptx_render::apply_image_effects(&mut pixels, effects);
            image.data = Blob::from(pixels);
        }
        Ok(image)
    }
}

fn translate_slide(
    display_list: &SurfaceDisplayList,
    fonts: &PptxFonts,
    images: &PptxImages,
    max_texture_dimension_2d: u32,
) -> Result<(PageScene, PptxSlideSummary)> {
    let width = dimension(display_list.width, "slide width", max_texture_dimension_2d)?;
    let height = dimension(
        display_list.height,
        "slide height",
        max_texture_dimension_2d,
    )?;
    let mut translator = Translator {
        scene: Scene::new(),
        fonts,
        images,
        skipped: SkipStats::default(),
        summary: PptxSlideSummary::default(),
    };
    let slide_bounds = Rect::new(0.0, 0.0, width, height);
    match &display_list.background {
        Some(paint) => {
            translator.summary.seen("background");
            match prepare_paint(paint, slide_bounds) {
                Ok(paint) => {
                    paint.fill(&mut translator.scene, Affine::IDENTITY, &slide_bounds);
                    translator.summary.translated("background");
                }
                Err(reason) => {
                    translator.summary.skipped("background");
                    translator.skipped.record("background", reason);
                    draw_transformed_placeholder(
                        &mut translator.scene,
                        Some(slide_bounds),
                        Affine::IDENTITY,
                    );
                }
            }
        }
        None => translator.scene.fill(
            Fill::NonZero,
            Affine::IDENTITY,
            Color::WHITE,
            None,
            &slide_bounds,
        ),
    }
    for primitive in &display_list.primitives {
        translator.translate_primitive(primitive, Affine::IDENTITY);
    }
    Ok((
        PageScene {
            background: Scene::new(),
            scene: translator.scene,
            width,
            height,
            skipped: translator.skipped,
        },
        translator.summary,
    ))
}

struct Translator<'a> {
    scene: Scene,
    fonts: &'a PptxFonts,
    images: &'a PptxImages,
    skipped: SkipStats,
    summary: PptxSlideSummary,
}

impl Translator<'_> {
    fn translate_primitive(&mut self, primitive: &Primitive, parent: Affine) {
        if let Primitive::Chart {
            x,
            y,
            w,
            h,
            primitives,
            transform,
            ..
        }
        | Primitive::Table {
            x,
            y,
            w,
            h,
            primitives,
            transform,
            ..
        } = primitive
        {
            self.translate_container(
                primitive_kind(primitive),
                Frame::new(*x, *y, *w, *h),
                primitives,
                *transform,
                parent,
            );
            return;
        }
        let kind = primitive_kind(primitive);
        self.summary.seen(kind);
        let result = match primitive {
            Primitive::Shape {
                x,
                y,
                w,
                h,
                path,
                fill,
                stroke,
                transform,
                clip,
                even_odd,
                ..
            } => Frame::new(*x, *y, *w, *h).and_then(|frame| {
                self.draw_shape(
                    frame,
                    path,
                    fill.as_ref(),
                    stroke.as_ref(),
                    *transform,
                    parent,
                    clip.as_deref(),
                    *even_odd,
                )
            }),
            Primitive::Image {
                x,
                y,
                w,
                h,
                asset_id,
                effects,
                crop,
                destination,
                path,
                stroke,
                transform,
                ..
            } => Frame::new(*x, *y, *w, *h).and_then(|frame| {
                self.draw_image(
                    frame,
                    PictureSource {
                        asset_id: asset_id.as_deref(),
                        effects,
                        crop: *crop,
                        destination: *destination,
                        path: path.as_deref(),
                    },
                    stroke.as_ref(),
                    *transform,
                    parent,
                )
            }),
            Primitive::TextBox {
                x,
                y,
                w,
                h,
                paragraphs,
                lines,
                overflow,
                transform,
                ..
            } => Frame::new(*x, *y, *w, *h).and_then(|frame| {
                self.draw_text_box(
                    frame,
                    paragraphs
                        .iter()
                        .flat_map(|paragraph| &paragraph.runs)
                        .any(|run| !run.text.is_empty()),
                    lines,
                    *overflow,
                    *transform,
                    parent,
                )
            }),
            Primitive::Placeholder { label, name, .. } => Err(format!(
                "placeholder primitive is not translated: {}",
                label.as_deref().unwrap_or(name)
            )),
            Primitive::Chart { .. } | Primitive::Table { .. } => unreachable!(),
        };
        match result {
            Ok(()) => self.summary.translated(kind),
            Err(reason) => self.skip(primitive, parent, kind, reason),
        }
    }

    /// Clips a container's children to its rectangle: charts and tables both.
    fn translate_container(
        &mut self,
        kind: &'static str,
        frame: Result<Frame, String>,
        primitives: &[Primitive],
        transform: Transform,
        parent: Affine,
    ) {
        self.summary.seen(kind);
        let placeholder = frame.as_ref().ok().map(|frame| frame.rect);
        let prepared = frame.and_then(|frame| {
            let affine = frame.transform(transform, parent)?;
            Ok((frame, affine))
        });
        let (frame, affine) = match prepared {
            Ok(prepared) => prepared,
            Err(reason) => {
                self.summary.skipped(kind);
                self.skipped.record(kind, reason.clone());
                draw_transformed_placeholder(&mut self.scene, placeholder, parent);
                for primitive in primitives {
                    self.skip_subtree(
                        primitive,
                        parent,
                        format!("parent {kind} skipped: {reason}"),
                    );
                }
                return;
            }
        };
        self.summary.translated(kind);
        self.scene
            .push_clip_layer(Fill::NonZero, affine, &frame.rect);
        for primitive in primitives {
            self.translate_primitive(primitive, affine);
        }
        self.scene.pop_layer();
    }

    #[allow(clippy::too_many_arguments)]
    fn draw_shape(
        &mut self,
        frame: Frame,
        commands: &[GeometryPathCommand],
        fill: Option<&Paint>,
        stroke: Option<&DisplayStroke>,
        transform: Transform,
        parent: Affine,
        clip: Option<&[GeometryPathCommand]>,
        even_odd: bool,
    ) -> Result<(), String> {
        let path = build_path(commands, frame)?;
        if path.is_empty() && (fill.is_some() || stroke.is_some()) {
            return Err("shape path is empty".to_owned());
        }
        let fill = fill
            .map(|paint| prepare_paint(paint, frame.rect))
            .transpose()?;
        let stroke = stroke
            .map(|stroke| prepare_stroke(stroke, frame.rect))
            .transpose()?;
        let affine = frame.transform(transform, parent)?;
        if let Some(clip) = clip {
            let clip = build_path(clip, frame)?;
            self.scene.push_clip_layer(Fill::NonZero, affine, &clip);
        }
        if let Some(fill) = fill {
            let rule = if even_odd {
                Fill::EvenOdd
            } else {
                Fill::NonZero
            };
            fill.fill_with_rule(&mut self.scene, affine, &path, rule);
        }
        if let Some((style, paint)) = stroke
            && style.width > 0.0
        {
            paint.stroke(&mut self.scene, &style, affine, &path);
        }
        if clip.is_some() {
            self.scene.pop_layer();
        }
        Ok(())
    }

    fn draw_image(
        &mut self,
        frame: Frame,
        source: PictureSource<'_>,
        stroke: Option<&DisplayStroke>,
        transform: Transform,
        parent: Affine,
    ) -> Result<(), String> {
        let asset_id = source
            .asset_id
            .ok_or_else(|| "image has no asset id".to_owned())?;
        let image = self.images.get(asset_id, source.effects)?;
        if image.width == 0 || image.height == 0 {
            return Err(format!("image asset {asset_id} has no pixels"));
        }
        let stroke = stroke
            .map(|stroke| prepare_stroke(stroke, frame.rect))
            .transpose()?;
        let affine = frame.transform(transform, parent)?;
        let outline = image_outline(frame, source.path)?;
        let bitmap = source
            .destination
            .map_or(Ok(frame), |rect| Frame::new(rect.x, rect.y, rect.w, rect.h))?;
        let mapping = image_mapping(bitmap, image.width, image.height, source.crop)?;
        self.scene.push_clip_layer(Fill::NonZero, affine, &outline);
        self.scene
            .draw_image(&ImageBrush::new(image.clone()), affine * mapping);
        self.scene.pop_layer();
        if let Some((style, paint)) = stroke
            && style.width > 0.0
        {
            paint.stroke(&mut self.scene, &style, affine, &outline);
        }
        Ok(())
    }

    fn draw_text_box(
        &mut self,
        frame: Frame,
        has_text: bool,
        lines: &[PositionedTextLine],
        overflow: bool,
        transform: Transform,
        parent: Affine,
    ) -> Result<(), String> {
        if has_text && !lines.iter().any(|line| !line.runs.is_empty()) {
            return Err("text box has text but no positioned runs".to_owned());
        }
        let affine = frame.transform(transform, parent)?;
        let mut prepared = Vec::new();
        for line in lines {
            finite(line.baseline, "text baseline")?;
            for run in &line.runs {
                prepared.push(self.prepare_text_run(line, run)?);
            }
        }
        if !overflow {
            self.scene
                .push_clip_layer(Fill::NonZero, affine, &frame.rect);
        }
        for run in prepared {
            self.scene
                .draw_glyphs(&run.font)
                .font_size(run.font_size_px)
                .brush(run.color)
                .transform(affine)
                .draw(Fill::NonZero, run.glyphs.iter().copied());
            if run.underline && run.width > 0.0 {
                let top = run.baseline + run.font_size_px * 0.08;
                let thickness = (run.font_size_px * 0.05).max(1.0);
                let underline = Rect::new(
                    f64::from(run.x),
                    f64::from(top),
                    f64::from(run.x + run.width),
                    f64::from(top + thickness),
                );
                self.scene
                    .fill(Fill::NonZero, affine, run.color, None, &underline);
            }
        }
        if !overflow {
            self.scene.pop_layer();
        }
        Ok(())
    }

    fn prepare_text_run(
        &mut self,
        line: &PositionedTextLine,
        run: &PositionedTextRun,
    ) -> Result<PreparedTextRun, String> {
        let x = finite(run.x, "text run x")?;
        let width = nonnegative(run.width, "text run width")?;
        let font_size_px = positive(run.font_size_px, "text font size")?;
        let font = self.fonts.vello_face(run.font_id)?.clone();
        let glyphs = run
            .glyphs
            .iter()
            .map(prepare_positioned_glyph)
            .collect::<Result<Vec<_>, String>>()?;
        self.summary.glyph_audit.glyph_runs += 1;
        self.summary.glyph_audit.glyphs += glyphs.len();
        self.check_width(run);
        self.check_carets(line, run);
        Ok(PreparedTextRun {
            font,
            font_size_px,
            x,
            baseline: line.baseline - finite(run.baseline_offset_px, "text baseline offset")?,
            width,
            glyphs,
            color: color(&run.color, 1.0)?,
            underline: run.underline,
        })
    }

    fn check_width(&mut self, run: &PositionedTextRun) {
        let glyph_width = run
            .glyphs
            .last()
            .map_or(0.0, |glyph| glyph.x + glyph.advance - run.x);
        let drift = (glyph_width - run.width).abs();
        let audit = &mut self.summary.glyph_audit;
        audit.width_checks += 1;
        audit.max_width_drift_px = audit.max_width_drift_px.max(drift);
        if drift > CARET_DRIFT_TOLERANCE_PX {
            audit.drifted_widths += 1;
            push_drift_sample(
                audit,
                format!(
                    "run {}..{} {:?} width {:.4} vs glyph advances {:.4}",
                    run.start,
                    run.end,
                    text_sample(&run.text),
                    run.width,
                    glyph_width
                ),
            );
        }
    }

    fn check_carets(&mut self, line: &PositionedTextLine, run: &PositionedTextRun) {
        let mut starts = run
            .glyphs
            .iter()
            .map(|glyph| glyph.cluster)
            .filter(|start| *start >= run.start && *start < run.end)
            .collect::<Vec<_>>();
        starts.push(run.start);
        starts.push(run.end);
        starts.sort_unstable();
        starts.dedup();
        let mut expected = vec![(run.start, run.x)];
        let mut cursor = run.x;
        for pair in starts.windows(2) {
            if let Some(glyph) = run.glyphs.iter().rfind(|glyph| glyph.cluster == pair[0]) {
                cursor = glyph.x + glyph.advance;
            }
            expected.push((pair[1], cursor));
        }
        let mut largest_drift = None;
        for (position, expected_x) in expected {
            let Some(actual) = line
                .caret_stops
                .iter()
                .filter(|stop| stop.position == position)
                .min_by(|left, right| {
                    (left.x - expected_x)
                        .abs()
                        .total_cmp(&(right.x - expected_x).abs())
                })
            else {
                self.summary.glyph_audit.missing_caret_stops += 1;
                continue;
            };
            let drift = (actual.x - expected_x).abs();
            let audit = &mut self.summary.glyph_audit;
            audit.caret_stops_checked += 1;
            audit.max_caret_drift_px = audit.max_caret_drift_px.max(drift);
            if drift > CARET_DRIFT_TOLERANCE_PX {
                audit.drifted_caret_stops += 1;
                if largest_drift
                    .as_ref()
                    .is_none_or(|(_, _, _, largest)| drift > *largest)
                {
                    largest_drift = Some((position, actual.x, expected_x, drift));
                }
            }
        }
        if let Some((position, actual_x, expected_x, drift)) = largest_drift {
            push_drift_sample(
                &mut self.summary.glyph_audit,
                format!(
                    "run {}..{} {:?} caret {position} at {:.4} vs glyphs {:.4} (drift {:.4})",
                    run.start,
                    run.end,
                    text_sample(&run.text),
                    actual_x,
                    expected_x,
                    drift
                ),
            );
        }
    }

    fn skip(&mut self, primitive: &Primitive, parent: Affine, kind: &str, reason: String) {
        self.summary.skipped(kind);
        self.skipped.record(kind, reason);
        let (bounds, transform) = placeholder_frame(primitive, parent);
        draw_transformed_placeholder(&mut self.scene, bounds, transform);
    }

    fn skip_subtree(&mut self, primitive: &Primitive, parent: Affine, reason: String) {
        let kind = primitive_kind(primitive);
        self.summary.seen(kind);
        self.summary.skipped(kind);
        self.skipped.record(kind, reason.clone());
        let (bounds, transform) = placeholder_frame(primitive, parent);
        draw_transformed_placeholder(&mut self.scene, bounds, transform);
        if let Primitive::Chart { primitives, .. } | Primitive::Table { primitives, .. } = primitive
        {
            for child in primitives {
                self.skip_subtree(child, transform, reason.clone());
            }
        }
    }
}

struct PictureSource<'a> {
    asset_id: Option<&'a str>,
    effects: &'a [pptx_render::ImageEffect],
    crop: ImageCrop,
    destination: Option<pptx_render::ImageDestination>,
    path: Option<&'a [GeometryPathCommand]>,
}

/// The picture's own outline when it has one, else its frame.
fn image_outline(frame: Frame, path: Option<&[GeometryPathCommand]>) -> Result<BezPath, String> {
    match path {
        Some(commands) => {
            let outline = build_path(commands, frame)?;
            if outline.is_empty() {
                return Err("image mask path is empty".to_owned());
            }
            Ok(outline)
        }
        None => Ok(frame.rect.to_path(0.1)),
    }
}

/// Maps the kept part of the source bitmap onto the frame.
fn image_mapping(frame: Frame, width: u32, height: u32, crop: ImageCrop) -> Result<Affine, String> {
    let (kept_x, kept_y) = crop.kept();
    if [crop.left, crop.top, crop.right, crop.bottom]
        .iter()
        .any(|edge| !edge.is_finite() || *edge < 0.0 || *edge > 1.0)
        || kept_x <= 0.0
        || kept_y <= 0.0
    {
        return Err("image crop is invalid".to_owned());
    }
    let source_width = f64::from(width);
    let source_height = f64::from(height);
    let kept_width = f64::from(kept_x) * source_width;
    let kept_height = f64::from(kept_y) * source_height;
    Ok(Affine::translate((frame.rect.x0, frame.rect.y0))
        * Affine::scale_non_uniform(
            frame.rect.width() / kept_width,
            frame.rect.height() / kept_height,
        )
        * Affine::translate((
            -f64::from(crop.left) * source_width,
            -f64::from(crop.top) * source_height,
        )))
}

struct PreparedTextRun {
    font: FontData,
    font_size_px: f32,
    x: f32,
    baseline: f32,
    width: f32,
    glyphs: Vec<Glyph>,
    color: Color,
    underline: bool,
}

enum PreparedPaint {
    Solid(Color),
    Gradient(Gradient),
}

impl PreparedPaint {
    fn stroke(
        &self,
        scene: &mut Scene,
        style: &Stroke,
        transform: Affine,
        shape: &impl vello::kurbo::Shape,
    ) {
        match self {
            Self::Solid(color) => scene.stroke(style, transform, *color, None, shape),
            Self::Gradient(gradient) => scene.stroke(style, transform, gradient, None, shape),
        }
    }

    fn fill(&self, scene: &mut Scene, transform: Affine, shape: &impl vello::kurbo::Shape) {
        self.fill_with_rule(scene, transform, shape, Fill::NonZero);
    }

    fn fill_with_rule(
        &self,
        scene: &mut Scene,
        transform: Affine,
        shape: &impl vello::kurbo::Shape,
        rule: Fill,
    ) {
        match self {
            Self::Solid(color) => scene.fill(rule, transform, *color, None, shape),
            Self::Gradient(gradient) => scene.fill(rule, transform, gradient, None, shape),
        }
    }
}

#[derive(Clone, Copy)]
struct Frame {
    rect: Rect,
}

impl Frame {
    fn new(x: f32, y: f32, w: f32, h: f32) -> Result<Self, String> {
        let x = finite(x, "primitive x")?;
        let y = finite(y, "primitive y")?;
        let w = nonnegative(w, "primitive width")?;
        let h = nonnegative(h, "primitive height")?;
        Ok(Self {
            rect: Rect::new(
                f64::from(x),
                f64::from(y),
                f64::from(x + w),
                f64::from(y + h),
            ),
        })
    }

    fn transform(self, transform: Transform, parent: Affine) -> Result<Affine, String> {
        let rotation = finite(transform.rotation_deg, "primitive rotation")?;
        let center = self.rect.center();
        let flip = Affine::translate(center.to_vec2())
            * Affine::scale_non_uniform(
                if transform.flip_h { -1.0 } else { 1.0 },
                if transform.flip_v { -1.0 } else { 1.0 },
            )
            * Affine::translate(-center.to_vec2());
        Ok(parent * Affine::rotate_about(f64::from(rotation).to_radians(), center) * flip)
    }
}

fn prepare_paint(paint: &Paint, bounds: Rect) -> Result<PreparedPaint, String> {
    match paint {
        Paint::Solid { color: value } => Ok(PreparedPaint::Solid(color(value, 1.0)?)),
        Paint::Gradient {
            gradient_type,
            angle_deg,
            stops,
        } => {
            if stops.is_empty() {
                return Err("gradient has no stops".to_owned());
            }
            let stops = stops
                .iter()
                .map(|stop| {
                    if !stop.position.is_finite() {
                        return Err("gradient stop position is not finite".to_owned());
                    }
                    Ok((stop.position.clamp(0.0, 1.0), color(&stop.color, 1.0)?))
                })
                .collect::<Result<Vec<_>, String>>()?;
            let center = bounds.center();
            let radius = bounds.width().hypot(bounds.height()) / 2.0;
            let gradient = match gradient_type {
                GradientType::Linear => {
                    let angle = finite(angle_deg.unwrap_or_default(), "gradient angle")?;
                    let radians = f64::from(angle).to_radians();
                    let dx = radians.cos() * radius;
                    let dy = radians.sin() * radius;
                    Gradient::new_linear(
                        (center.x - dx, center.y - dy),
                        (center.x + dx, center.y + dy),
                    )
                    .with_stops(stops.as_slice())
                }
                GradientType::Radial => {
                    Gradient::new_radial(center, radius as f32).with_stops(stops.as_slice())
                }
                GradientType::Rectangular => {
                    return Err("rectangular gradient is not translated".to_owned());
                }
                GradientType::Path => return Err("path gradient is not translated".to_owned()),
            };
            Ok(PreparedPaint::Gradient(gradient))
        }
    }
}

fn prepare_stroke(stroke: &DisplayStroke, bounds: Rect) -> Result<(Stroke, PreparedPaint), String> {
    let width = nonnegative(stroke.width, "stroke width")?;
    let mut style = Stroke::new(f64::from(width));
    style.join = match stroke.join.as_deref() {
        Some("round") => vello::kurbo::Join::Round,
        Some("bevel") => vello::kurbo::Join::Bevel,
        _ => vello::kurbo::Join::Miter,
    };
    if stroke.dashed && width > 0.0 {
        style = with_dashes(
            style,
            [f64::from((width * 2.0).max(3.0)), f64::from(width.max(2.0))],
        );
    }
    let paint = match &stroke.paint {
        Some(Paint::Gradient {
            gradient_type: GradientType::Rectangular | GradientType::Path,
            angle_deg,
            stops,
        }) => prepare_paint(
            &Paint::Gradient {
                gradient_type: GradientType::Radial,
                angle_deg: *angle_deg,
                stops: stops.clone(),
            },
            bounds,
        )?,
        Some(paint) => prepare_paint(paint, bounds)?,
        None => PreparedPaint::Solid(color(&stroke.color, 1.0)?),
    };
    Ok((style, paint))
}

fn build_path(commands: &[GeometryPathCommand], frame: Frame) -> Result<BezPath, String> {
    let x = frame.rect.x0;
    let y = frame.rect.y0;
    let w = frame.rect.width();
    let h = frame.rect.height();
    let point = |px: f64, py: f64| -> Result<(f64, f64), String> {
        if !px.is_finite() || !py.is_finite() {
            return Err("shape path coordinate is not finite".to_owned());
        }
        Ok((x + px * w, y + py * h))
    };
    let mut path = BezPath::new();
    for command in commands {
        match *command {
            GeometryPathCommand::Move { x, y } => path.move_to(point(x, y)?),
            GeometryPathCommand::Line { x, y } => path.line_to(point(x, y)?),
            GeometryPathCommand::Quad { cpx, cpy, x, y } => {
                path.quad_to(point(cpx, cpy)?, point(x, y)?);
            }
            GeometryPathCommand::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => path.curve_to(point(cp1x, cp1y)?, point(cp2x, cp2y)?, point(x, y)?),
            GeometryPathCommand::Close => path.close_path(),
        }
    }
    Ok(path)
}

fn placeholder_frame(primitive: &Primitive, parent: Affine) -> (Option<Rect>, Affine) {
    let (x, y, w, h, transform) = primitive_frame(primitive);
    let frame = Frame::new(x, y, w, h);
    match frame {
        Ok(frame) => (
            Some(frame.rect),
            frame.transform(transform, parent).unwrap_or(parent),
        ),
        Err(_) => (None, parent),
    }
}

fn primitive_frame(primitive: &Primitive) -> (f32, f32, f32, f32, Transform) {
    match primitive {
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
    }
}

fn primitive_kind(primitive: &Primitive) -> &'static str {
    match primitive {
        Primitive::Shape { .. } => "shape",
        Primitive::Image { .. } => "image",
        Primitive::TextBox { .. } => "textBox",
        Primitive::Placeholder { .. } => "placeholder",
        Primitive::Chart { .. } => "chart",
        Primitive::Table { .. } => "table",
    }
}

fn prepare_positioned_glyph(glyph: &PositionedGlyph) -> Result<Glyph, String> {
    let x = finite(glyph.x, "glyph x")?;
    let x_offset = finite(glyph.x_offset, "glyph x offset")?;
    finite(glyph.advance, "glyph advance")?;
    Ok(Glyph {
        id: glyph.glyph_id,
        x: finite(x + x_offset, "positioned glyph x")?,
        y: finite(glyph.y_offset, "glyph y offset")?,
    })
}

fn push_drift_sample(audit: &mut GlyphAudit, sample: String) {
    if audit.drift_samples.len() < 16 {
        audit.drift_samples.push(sample);
    }
}

fn text_sample(text: &str) -> String {
    text.chars().take(48).collect()
}

fn dimension(value: f32, label: &str, max_texture_dimension_2d: u32) -> Result<f64> {
    let value = positive(value, label).map_err(anyhow::Error::msg)?;
    if value > max_texture_dimension_2d as f32 {
        bail!(
            "requested {label} {value} exceeds GPU texture dimension ceiling {max_texture_dimension_2d}"
        );
    }
    Ok(f64::from(value))
}

fn finite(value: f32, label: &str) -> Result<f32, String> {
    if value.is_finite() {
        Ok(value)
    } else {
        Err(format!("{label} is not finite"))
    }
}

fn nonnegative(value: f32, label: &str) -> Result<f32, String> {
    let value = finite(value, label)?;
    if value >= 0.0 {
        Ok(value)
    } else {
        Err(format!("{label} is negative"))
    }
}

fn positive(value: f32, label: &str) -> Result<f32, String> {
    let value = finite(value, label)?;
    if value > 0.0 {
        Ok(value)
    } else {
        Err(format!("{label} is not positive"))
    }
}

#[cfg(test)]
mod tests {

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

    #[test]
    fn a_tiff_whose_decode_its_size_does_not_bound_is_not_loaded() {
        let tiff = jpeg_tiff();
        assert!(image::load_from_memory(&tiff).is_ok());
        assert!(crate::picture_decode::decode_bounded(&tiff, false, &mut unlimited()).is_err());
    }

    fn unlimited() -> u64 {
        u64::MAX
    }

    fn png(width: u32, height: u32) -> Vec<u8> {
        use image::ImageEncoder as _;
        let mut png = Vec::new();
        image::codecs::png::PngEncoder::new(&mut png)
            .write_image(
                &vec![0; (width * height) as usize],
                width,
                height,
                image::ExtendedColorType::L8,
            )
            .unwrap();
        png
    }

    #[test]
    fn a_picture_past_the_raster_size_limit_is_not_decoded() {
        const { assert!(8192 * 4096 == crate::picture_decode::MAX_IMAGE_PIXELS) };
        let error =
            crate::picture_decode::decode_bounded(&png(8192, 4097), false, &mut unlimited())
                .err()
                .unwrap();
        assert!(error.contains("size limit"), "{error}");
        let small =
            crate::picture_decode::decode_bounded(&png(3, 2), false, &mut unlimited()).unwrap();
        assert_eq!((small.width, small.height), (3, 2));
    }

    #[test]
    fn pictures_past_the_deck_budget_are_not_decoded() {
        let picture = png(16, 16);
        let mut budget = 2 * 16 * 16 * 4;
        for _ in 0..2 {
            assert!(crate::picture_decode::decode_bounded(&picture, false, &mut budget).is_ok());
        }
        assert_eq!(budget, 0);
        let error = crate::picture_decode::decode_bounded(&picture, false, &mut budget)
            .err()
            .unwrap();
        assert!(error.contains("budget"), "{error}");
        const { assert!(MAX_DECK_IMAGE_BYTES == 1 << 30) };
    }

    use super::*;
    use vello::peniko::{ImageAlphaType, ImageFormat};

    #[test]
    fn stroke_joins_match_canvas_and_raster() {
        for (join, expected) in [
            (Some("round"), vello::kurbo::Join::Round),
            (Some("bevel"), vello::kurbo::Join::Bevel),
            (Some("miter"), vello::kurbo::Join::Miter),
            (None, vello::kurbo::Join::Miter),
        ] {
            let stroke = DisplayStroke {
                color: "#000000".to_owned(),
                width: 2.0,
                dashed: false,
                dash_style: None,
                paint: None,
                head_end: None,
                tail_end: None,
                join: join.map(str::to_owned),
            };
            let (style, _) = prepare_stroke(&stroke, Rect::new(0.0, 0.0, 100.0, 100.0)).unwrap();
            assert_eq!(style.join, expected);
        }
    }

    #[test]
    fn prepares_gradient_outlines_in_the_primitive_bounds() {
        for kind in [
            GradientType::Linear,
            GradientType::Radial,
            GradientType::Rectangular,
            GradientType::Path,
        ] {
            let stroke = DisplayStroke {
                join: None,
                color: "#00FF00".into(),
                width: 8.0,
                dashed: true,
                dash_style: None,
                head_end: None,
                tail_end: None,
                paint: Some(Paint::Gradient {
                    gradient_type: kind,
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
            let (style, paint) =
                prepare_stroke(&stroke, Rect::new(20.0, 40.0, 220.0, 40.0)).unwrap();
            assert_eq!(style.width, 8.0);
            assert_eq!(style.dash_pattern.as_slice(), &[16.0, 8.0]);
            let PreparedPaint::Gradient(gradient) = paint else {
                panic!("gradient")
            };
            assert_eq!(gradient.stops.len(), 2);
            if let vello::peniko::GradientKind::Linear(line) = gradient.kind {
                assert_eq!(line.start, Point::new(20.0, 40.0));
                assert_eq!(line.end, Point::new(220.0, 40.0));
            }
        }
    }
    use betteroffice_pptx::{CONTRACT_VERSION, GradientStop};
    use vello::kurbo::Point;

    const ELLIPSE: [GeometryPathCommand; 6] = [
        GeometryPathCommand::Move { x: 1.0, y: 0.5 },
        GeometryPathCommand::Cubic {
            cp1x: 1.0,
            cp1y: 0.75,
            cp2x: 0.75,
            cp2y: 1.0,
            x: 0.5,
            y: 1.0,
        },
        GeometryPathCommand::Cubic {
            cp1x: 0.25,
            cp1y: 1.0,
            cp2x: 0.0,
            cp2y: 0.75,
            x: 0.0,
            y: 0.5,
        },
        GeometryPathCommand::Cubic {
            cp1x: 0.0,
            cp1y: 0.25,
            cp2x: 0.25,
            cp2y: 0.0,
            x: 0.5,
            y: 0.0,
        },
        GeometryPathCommand::Cubic {
            cp1x: 0.75,
            cp1y: 0.0,
            cp2x: 1.0,
            cp2y: 0.25,
            x: 1.0,
            y: 0.5,
        },
        GeometryPathCommand::Close,
    ];

    fn maps(affine: Affine, from: (f64, f64), to: (f64, f64)) -> bool {
        let point = affine * Point::new(from.0, from.1);
        (point.x - to.0).abs() < 1e-3 && (point.y - to.1).abs() < 1e-3
    }

    #[test]
    fn overflowing_text_keeps_only_the_enclosing_chart_clip() {
        let mut presentation = Presentation::open(include_bytes!(
            "../../../crates/pptx-render/tests/fixtures/text-overflow.pptx"
        ))
        .unwrap();
        let resources = PptxSceneResources::new(&mut presentation).unwrap();
        let source = presentation.render_slide(0).unwrap().display_list;
        let text = source
            .primitives
            .iter()
            .find(|primitive| matches!(primitive, Primitive::TextBox { object_id: 2, .. }))
            .unwrap()
            .clone();
        for overflow in [false, true] {
            for parent_clip in [false, true] {
                let mut text = text.clone();
                if let Primitive::TextBox { overflow: flag, .. } = &mut text {
                    *flag = overflow;
                }
                let primitive = if parent_clip {
                    Primitive::Chart {
                        object_id: 100,
                        shape_id: None,
                        name: "Clip".to_owned(),
                        x: 20.0,
                        y: 20.0,
                        w: 500.0,
                        h: 200.0,
                        label: String::new(),
                        primitives: vec![text],
                        transform: Transform::default(),
                        data: None,
                    }
                } else {
                    text
                };
                let list = SurfaceDisplayList {
                    primitives: vec![primitive],
                    ..source.clone()
                };
                let (page, summary) = resources.translate(&list, 8192).unwrap();
                assert_eq!(summary.structured(&page.skipped)["totals"]["skipped"], 0);
                assert_eq!(page.scene.encoding().n_open_clips, 0);
                assert_eq!(
                    page.scene.encoding().n_clips,
                    2 * (u32::from(parent_clip) + u32::from(!overflow))
                );
            }
        }
    }

    #[test]
    fn a_table_clips_its_cells_exactly_as_a_chart_clips_its_parts() {
        let mut presentation = Presentation::open(include_bytes!(
            "../../../crates/pptx-render/tests/fixtures/text-overflow.pptx"
        ))
        .unwrap();
        let resources = PptxSceneResources::new(&mut presentation).unwrap();
        let source = presentation.render_slide(0).unwrap().display_list;
        let text = source
            .primitives
            .iter()
            .find(|primitive| matches!(primitive, Primitive::TextBox { object_id: 2, .. }))
            .unwrap()
            .clone();
        let container = |table: bool| {
            let (object_id, shape_id, name) = (101, None, "Cells".to_owned());
            let (x, y, w, h) = (20.0, 20.0, 200.0, 80.0);
            let label = String::new();
            let primitives = vec![text.clone()];
            let transform = Transform::default();
            if table {
                Primitive::Table {
                    object_id,
                    shape_id,
                    name,
                    x,
                    y,
                    w,
                    h,
                    label,
                    primitives,
                    transform,
                    grid: None,
                }
            } else {
                Primitive::Chart {
                    object_id,
                    shape_id,
                    name,
                    x,
                    y,
                    w,
                    h,
                    label,
                    primitives,
                    transform,
                    data: None,
                }
            }
        };
        let render = |primitive| {
            let list = SurfaceDisplayList {
                primitives: vec![primitive],
                ..source.clone()
            };
            let (page, summary) = resources.translate(&list, 8192).unwrap();
            let structured = summary.structured(&page.skipped);
            (
                page.scene.encoding().n_clips,
                page.scene.encoding().n_open_clips,
                structured["totals"].clone(),
            )
        };
        let (clips, open, totals) = render(container(true));
        assert_eq!(open, 0);
        assert!(clips > 0);
        assert_eq!(totals["skipped"], 0);
        assert_eq!((clips, open, totals), render(container(false)));
    }

    #[test]
    fn a_table_is_counted_under_its_own_primitive_kind() {
        let mut presentation = Presentation::open(include_bytes!(
            "../../../crates/pptx-render/tests/fixtures/text-overflow.pptx"
        ))
        .unwrap();
        let resources = PptxSceneResources::new(&mut presentation).unwrap();
        let source = presentation.render_slide(0).unwrap().display_list;
        let list = SurfaceDisplayList {
            primitives: vec![Primitive::Table {
                object_id: 102,
                shape_id: None,
                name: "Empty".to_owned(),
                x: 20.0,
                y: 20.0,
                w: 200.0,
                h: 80.0,
                label: String::new(),
                primitives: Vec::new(),
                transform: Transform::default(),
                grid: None,
            }],
            ..source
        };
        let (page, summary) = resources.translate(&list, 8192).unwrap();
        let structured = summary.structured(&page.skipped);
        assert_eq!(structured["primitives"]["table"]["translated"], 1);
        assert_eq!(structured["totals"]["skipped"], 0);
        assert_eq!(page.scene.encoding().n_open_clips, 0);
    }

    #[test]
    fn a_cropped_picture_maps_its_kept_source_onto_the_frame() {
        let frame = Frame::new(100.0, 50.0, 200.0, 100.0).unwrap();
        let crop = ImageCrop {
            left: 0.1,
            top: 0.2,
            right: 0.3,
            bottom: 0.1,
        };
        let mapping = image_mapping(frame, 1024, 1024, crop).unwrap();
        assert!(maps(mapping, (102.4, 204.8), (100.0, 50.0)));
        assert!(maps(mapping, (716.8, 921.6), (300.0, 150.0)));
        let whole = image_mapping(frame, 1024, 1024, ImageCrop::default()).unwrap();
        assert!(maps(whole, (0.0, 0.0), (100.0, 50.0)));
        assert!(maps(whole, (1024.0, 1024.0), (300.0, 150.0)));
        let nothing = ImageCrop {
            left: 0.6,
            right: 0.6,
            ..ImageCrop::default()
        };
        assert_eq!(
            image_mapping(frame, 1024, 1024, nothing).err().as_deref(),
            Some("image crop is invalid")
        );
    }

    #[test]
    fn a_picture_is_outlined_by_its_own_geometry_or_its_frame() {
        let frame = Frame::new(100.0, 50.0, 200.0, 100.0).unwrap();
        assert_eq!(
            image_outline(frame, Some(&ELLIPSE)).unwrap(),
            build_path(&ELLIPSE, frame).unwrap()
        );
        let outline = image_outline(frame, None).unwrap();
        assert_eq!(outline.bounding_box(), frame.rect);
        assert!(
            outline
                .elements()
                .iter()
                .all(|element| !matches!(element, vello::kurbo::PathEl::CurveTo(..)))
        );
        assert!(image_outline(frame, Some(&[])).is_err());
    }

    #[test]
    fn picture_effects_do_not_recolour_the_shared_source() {
        let source = vec![3, 167, 223, 128];
        let images = PptxImages {
            assets: HashMap::from([(
                "image".into(),
                PptxImage::Decoded(ImageData {
                    data: Blob::from(source.clone()),
                    format: ImageFormat::Rgba8,
                    alpha_type: ImageAlphaType::Alpha,
                    width: 1,
                    height: 1,
                }),
            )]),
        };
        let recoloured = images
            .get(
                "image",
                &[pptx_render::ImageEffect::BiLevel { threshold: 0.25 }],
            )
            .unwrap();
        assert_eq!(recoloured.data.data(), &[255, 255, 255, 128]);
        let plain = images.get("image", &[]).unwrap();
        assert_eq!(plain.data.data(), source);
    }

    #[test]
    fn a_cropped_masked_picture_translates_through_its_mask() {
        assert_cropped_masked_picture(None);
    }

    #[test]
    fn a_picture_outset_maps_the_bitmap_inside_its_transformed_frame() {
        assert_cropped_masked_picture(Some(pptx_render::ImageDestination {
            x: 100.0,
            y: 90.0,
            w: 180.0,
            h: 60.0,
        }));
    }

    fn assert_cropped_masked_picture(destination: Option<pptx_render::ImageDestination>) {
        let crop = ImageCrop {
            left: 0.1,
            top: 0.2,
            right: 0.3,
            bottom: 0.1,
        };
        let transform = Transform {
            rotation_deg: 30.0,
            flip_h: true,
            flip_v: false,
        };
        let display_list = SurfaceDisplayList {
            contract_version: CONTRACT_VERSION,
            width: 400.0,
            height: 200.0,
            background: None,
            primitives: vec![Primitive::Image {
                geometry_fallback: false,
                object_id: 1,
                shape_id: None,
                name: "Photo".to_owned(),
                x: 100.0,
                y: 50.0,
                w: 200.0,
                h: 100.0,
                asset_id: Some("ppt/media/image1.png".to_owned()),
                effects: Vec::new(),
                crop,
                destination,
                tile: None,
                path: Some(ELLIPSE.to_vec()),
                stroke: Some(DisplayStroke {
                    join: None,
                    color: "#ff00ff".to_owned(),
                    width: 2.0,
                    dashed: false,
                    dash_style: None,
                    paint: None,
                    head_end: None,
                    tail_end: None,
                }),
                shadow: None,
                transform,
            }],
            alt_text: Default::default(),
            title_shape: None,
        };
        let fonts = PptxFonts {
            vello: HashMap::new(),
            labels: Vec::new(),
        };
        let images = PptxImages {
            assets: HashMap::from([(
                "ppt/media/image1.png".to_owned(),
                PptxImage::Decoded(ImageData {
                    data: Blob::from(vec![0u8; 1024 * 1024 * 4]),
                    format: ImageFormat::Rgba8,
                    alpha_type: ImageAlphaType::Alpha,
                    width: 1024,
                    height: 1024,
                }),
            )]),
        };
        let (page, summary) = translate_slide(&display_list, &fonts, &images, 8_192).unwrap();
        let structured = summary.structured(&page.skipped);
        assert_eq!(structured["primitives"]["image"]["translated"], 1);
        let encoding = page.scene.encoding();
        let frame = Frame::new(100.0, 50.0, 200.0, 100.0).unwrap();
        let affine = frame.transform(transform, Affine::IDENTITY).unwrap();
        let (near, far) = destination.map_or(((100.0, 50.0), (300.0, 150.0)), |dest| {
            (
                (f64::from(dest.x), f64::from(dest.y)),
                (f64::from(dest.x + dest.w), f64::from(dest.y + dest.h)),
            )
        });
        let near = affine * vello::kurbo::Point::from(near);
        let far = affine * vello::kurbo::Point::from(far);
        assert!(encoding.transforms.iter().any(|transform| {
            let mapping = transform.to_kurbo();
            maps(mapping, (102.4, 204.8), (near.x, near.y))
                && maps(mapping, (716.8, 921.6), (far.x, far.y))
        }));
        assert!(encoding.transforms.iter().any(|transform| {
            let mapping = transform.to_kurbo();
            let near = affine * vello::kurbo::Point::new(100.0, 50.0);
            let far = affine * vello::kurbo::Point::new(300.0, 150.0);
            maps(mapping, (100.0, 50.0), (near.x, near.y))
                && maps(mapping, (300.0, 150.0), (far.x, far.y))
        }));
        let cubics = encoding
            .path_tags
            .iter()
            .filter(|tag| tag.0 & 0x3 == 0x3)
            .count();
        assert_eq!(cubics, 8);
    }

    #[test]
    fn rejects_advanced_gradient_types_with_visible_reasons() {
        let paint = Paint::Gradient {
            gradient_type: GradientType::Rectangular,
            angle_deg: None,
            stops: vec![GradientStop {
                position: 0.0,
                color: "#ffffff".to_owned(),
            }],
        };
        assert_eq!(
            prepare_paint(&paint, Rect::new(0.0, 0.0, 100.0, 100.0))
                .err()
                .as_deref(),
            Some("rectangular gradient is not translated")
        );
    }

    #[test]
    fn counts_unsupported_paint_as_a_shape_skip() {
        let display_list = SurfaceDisplayList {
            contract_version: CONTRACT_VERSION,
            width: 100.0,
            height: 80.0,
            background: None,
            primitives: vec![Primitive::Shape {
                clip: None,
                even_odd: false,
                object_id: 1,
                shape_id: None,
                name: "advanced fill".to_owned(),
                x: 10.0,
                y: 10.0,
                w: 40.0,
                h: 30.0,
                geometry: "rect".to_owned(),
                geometry_fallback: false,
                path: vec![
                    GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                    GeometryPathCommand::Line { x: 1.0, y: 0.0 },
                    GeometryPathCommand::Line { x: 1.0, y: 1.0 },
                    GeometryPathCommand::Close,
                ],
                adjust_values: BTreeMap::new(),
                fill: Some(Paint::Gradient {
                    gradient_type: GradientType::Path,
                    angle_deg: None,
                    stops: vec![GradientStop {
                        position: 0.0,
                        color: "#ffffff".to_owned(),
                    }],
                }),
                stroke: None,
                shadow: None,
                transform: Transform::default(),
            }],
            alt_text: Default::default(),
            title_shape: None,
        };
        let fonts = PptxFonts {
            vello: HashMap::new(),
            labels: Vec::new(),
        };
        let images = PptxImages {
            assets: HashMap::new(),
        };
        let (page, summary) = translate_slide(&display_list, &fonts, &images, 8_192).unwrap();
        let structured = summary.structured(&page.skipped);
        assert_eq!(page.skipped.counts["shape"], 1);
        assert_eq!(structured["primitives"]["shape"]["skipped"], 1);
        assert_eq!(
            structured["skipReasons"]["path gradient is not translated"],
            1
        );
    }

    #[test]
    fn builds_normalized_paths_in_the_primitive_frame() {
        let path = build_path(
            &[
                GeometryPathCommand::Move { x: 0.0, y: 0.0 },
                GeometryPathCommand::Line { x: 1.0, y: 1.0 },
            ],
            Frame::new(10.0, 20.0, 30.0, 40.0).unwrap(),
        )
        .unwrap();
        assert_eq!(path.bounding_box(), Rect::new(10.0, 20.0, 40.0, 60.0));
    }

    #[test]
    fn script_underlines_use_the_glyph_baseline() {
        let mut presentation = Presentation::open(include_bytes!(
            "../../../crates/pptx-render/tests/fixtures/text-baseline-script.pptx"
        ))
        .unwrap();
        let resources = PptxSceneResources::new(&mut presentation).unwrap();
        let rendered = presentation.render_slide(0).unwrap();
        let mut translator = Translator {
            scene: Scene::new(),
            fonts: &resources.fonts,
            images: &resources.images,
            skipped: SkipStats::default(),
            summary: PptxSlideSummary::default(),
        };
        let mut shifted = 0;
        for primitive in &rendered.display_list.primitives {
            if let Primitive::TextBox { lines, .. } = primitive {
                for line in lines {
                    for run in &line.runs {
                        if run.baseline_offset_px != 0.0 {
                            let prepared = translator.prepare_text_run(line, run).unwrap();
                            assert!((prepared.baseline - prepared.glyphs[0].y).abs() < 0.001);
                            shifted += 1;
                        }
                    }
                }
            }
        }
        assert_eq!(shifted, 3);
    }

    #[test]
    fn uses_display_list_glyph_positions() {
        let glyph = prepare_positioned_glyph(&PositionedGlyph {
            glyph_id: 42,
            cluster: 3,
            x: 12.0,
            advance: 8.0,
            x_offset: 1.5,
            y_offset: 20.0,
        })
        .unwrap();
        assert_eq!(glyph.id, 42);
        assert_eq!((glyph.x, glyph.y), (13.5, 20.0));
    }

    #[test]
    fn rejects_slide_dimension_over_device_limit() {
        let error = dimension(8_200.0, "slide height", 8_192).unwrap_err();
        assert!(error.to_string().contains("slide height 8200"));
        assert!(error.to_string().contains("8192"));
    }
}
