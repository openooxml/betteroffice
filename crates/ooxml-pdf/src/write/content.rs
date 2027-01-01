use std::collections::{BTreeMap, BTreeSet};
use std::fmt::{self, Write};
use std::ops::Range;

use crate::font::FontSet;
use crate::page::{
    Artifact, ArtifactKind, Cluster, Color, FillRule, GlyphRun, GradientStop, LineCap, LineJoin,
    Op, Page, Paint, Path, PathSeg, Stroke, TextMode,
};

use super::document::ResourceWriter;
use super::gradient::{self, Geometry, GradientRef, Pattern};
use super::validate::ordered_artifacts;
use super::{MemoryBudget, PdfError, canonical_number};

const TJ_ADJUSTMENT_SCALE: f64 = 100.0;
const MAX_TJ_ADJUSTMENT: f64 = 1.0e7;
const MAX_TJ_ARRAY_ELEMENTS: usize = 4096;
const IDENTITY_MATRIX: [f64; 6] = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];

/// The uncompressed content and resources for one page.
pub(super) struct PageContent {
    pub(super) stream: Stream,
    pub(super) resources: Vec<Resource>,
    pub(super) unsupported: bool,
    pub(super) bad_images: BTreeSet<u32>,
}

/// A page or form stream and the resources it references directly.
#[derive(Default)]
pub(super) struct Stream {
    pub(super) text: String,
    pub(super) resources: StreamResources,
    pub(super) fonts: BTreeSet<u32>,
    pub(super) images: BTreeSet<i32>,
}

#[derive(Default)]
pub(super) struct StreamResources {
    pub(super) entries: BTreeSet<usize>,
    pub(super) patterns: BTreeSet<i32>,
    pub(super) masks: BTreeSet<i32>,
}

/// A numbered resource in order of first use on the page.
pub(super) enum Resource {
    Alpha {
        fill: Option<f32>,
        stroke: Option<f32>,
    },
    Form {
        stream: Stream,
        bbox: [f32; 4],
    },
}

impl Resource {
    /// Returns the resource name used by content operators and dictionaries.
    pub(super) fn name(&self, index: usize) -> String {
        let prefix = match self {
            Self::Alpha { .. } => "GS",
            Self::Form { .. } => "Fm",
        };
        format!("{prefix}{}", index + 1)
    }
}

/// Accumulates resource references and warnings for a page.
struct Renderer<'a, 'writer, 'doc> {
    fonts: &'a mut FontSet<'doc>,
    writer: &'a mut ResourceWriter<'writer, 'doc>,
    resources: Vec<Resource>,
    alpha_indices: BTreeMap<(Option<u32>, Option<u32>), usize>,
    page_size: [f64; 2],
    unsupported: bool,
    bad_images: BTreeSet<u32>,
}

/// A stream sink that charges the memory budget as operators are written.
struct Operators<'a> {
    text: &'a mut String,
    budget: &'a MemoryBudget,
}

impl Write for Operators<'_> {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        self.budget
            .charge(text.len() as u64)
            .map_err(|_| fmt::Error)?;
        self.text.push_str(text);
        Ok(())
    }
}

impl Operators<'_> {
    fn emit(&mut self, args: fmt::Arguments<'_>) -> Result<(), PdfError> {
        self.write_fmt(args).map_err(|_| self.budget.exceeded())
    }

    fn path(&mut self, path: &Path) -> Result<(), PdfError> {
        for segment in &path.0 {
            match *segment {
                PathSeg::MoveTo(p) => self.emit(format_args!(
                    "{} {} m\n",
                    canonical_number(p.x),
                    canonical_number(p.y)
                ))?,
                PathSeg::LineTo(p) => self.emit(format_args!(
                    "{} {} l\n",
                    canonical_number(p.x),
                    canonical_number(p.y)
                ))?,
                PathSeg::CubicTo(a, b, p) => self.emit(format_args!(
                    "{} {} {} {} {} {} c\n",
                    canonical_number(a.x),
                    canonical_number(a.y),
                    canonical_number(b.x),
                    canonical_number(b.y),
                    canonical_number(p.x),
                    canonical_number(p.y)
                ))?,
                PathSeg::Close => self.emit(format_args!("h\n"))?,
            }
        }
        Ok(())
    }

    fn stroke(&mut self, stroke: &Stroke) -> Result<(), PdfError> {
        let cap = match stroke.cap {
            LineCap::Butt => 0,
            LineCap::Round => 1,
            LineCap::Square => 2,
        };
        let join = match stroke.join {
            LineJoin::Miter => 0,
            LineJoin::Round => 1,
            LineJoin::Bevel => 2,
        };
        self.emit(format_args!(
            "{} w\n{cap} J\n{join} j\n{} M\n[",
            canonical_number(stroke.width),
            canonical_number(stroke.miter_limit)
        ))?;
        if let Some(dash) = &stroke.dash {
            let mut separator = "";
            for &length in &dash.array {
                self.emit(format_args!("{separator}{}", canonical_number(length)))?;
                separator = " ";
            }
            self.emit(format_args!("] {} d\n", canonical_number(dash.offset)))
        } else {
            self.emit(format_args!("] 0 d\n"))
        }
    }

    fn actual_text(&mut self, text: &str) -> Result<(), PdfError> {
        for unit in text.encode_utf16() {
            self.emit(format_args!("{unit:04X}"))?;
        }
        Ok(())
    }

    fn actual_whitespace(&mut self, text: &str) -> Result<(), PdfError> {
        for ch in text.chars().filter(|ch| ch.is_whitespace()) {
            self.actual_text(ch.encode_utf8(&mut [0; 4]))?;
        }
        Ok(())
    }
}

struct RunText<'a> {
    run: &'a GlyphRun,
    size: f64,
    pen: Option<(f64, f64)>,
    array_elements: usize,
}

impl RunText<'_> {
    fn glyphs(
        &mut self,
        out: &mut Operators<'_>,
        range: Range<usize>,
        codes: &[u16],
        fonts: &mut FontSet<'_>,
    ) -> Result<(), PdfError> {
        let run = self.run;
        let origin_x = f64::from(canonical_number(run.origin.x));
        let origin_y = f64::from(canonical_number(run.origin.y));
        for (glyph, code) in run.glyphs[range.clone()].iter().zip(&codes[range]) {
            let x = origin_x + f64::from(canonical_number(glyph.x));
            let y = origin_y + f64::from(canonical_number(glyph.y));
            let adjusted = self
                .pen
                .filter(|&(_, baseline)| baseline == y)
                .map(|(pen, _)| (pen, (pen - x) * 1000.0 / self.size))
                .filter(|&(_, adjustment)| adjustment.abs() <= MAX_TJ_ADJUSTMENT);
            let (x, adjustment) = if let Some((pen, adjustment)) = adjusted {
                let adjustment = canonical_number(
                    (adjustment * TJ_ADJUSTMENT_SCALE).round() / TJ_ADJUSTMENT_SCALE,
                );
                (pen - adjustment * self.size / 1000.0, adjustment)
            } else {
                self.end_array(out)?;
                out.emit(format_args!("1 0 0 -1 {x} {y} Tm\n"))?;
                (x, 0.0)
            };
            let elements = 1 + usize::from(adjustment != 0.0);
            if self.array_elements + elements > MAX_TJ_ARRAY_ELEMENTS {
                self.end_array(out)?;
            }
            if self.array_elements == 0 {
                out.emit(format_args!("["))?;
            }
            if adjustment != 0.0 {
                out.emit(format_args!("{adjustment} "))?;
            }
            out.emit(format_args!("<{code:04X}>"))?;
            self.array_elements += elements;
            let width = fonts.written_width(run.font, glyph.id)?;
            self.pen = Some((x + width * self.size / 1000.0, y));
        }
        Ok(())
    }

    fn end_array(&mut self, out: &mut Operators<'_>) -> Result<(), PdfError> {
        if self.array_elements != 0 {
            out.emit(format_args!("] TJ\n"))?;
            self.array_elements = 0;
        }
        Ok(())
    }
}

/// Encodes one page in model coordinates and collects its resources.
pub(super) fn render<'doc>(
    page: &'doc Page,
    fonts: &mut FontSet<'doc>,
    budget: &MemoryBudget,
    writer: &mut ResourceWriter<'_, 'doc>,
) -> Result<PageContent, PdfError> {
    let mut stream = Stream::default();
    Operators {
        text: &mut stream.text,
        budget,
    }
    .emit(format_args!(
        "1 0 0 -1 0 {} cm\n",
        canonical_number(page.height)
    ))?;
    let mut renderer = Renderer {
        fonts,
        writer,
        resources: Vec::new(),
        alpha_indices: BTreeMap::new(),
        page_size: [f64::from(page.width), f64::from(page.height)],
        unsupported: false,
        bad_images: BTreeSet::new(),
    };
    let space = DrawSpace {
        page_to_local: Some(PageToLocal::IDENTITY),
        pattern_matrix: [1.0, 0.0, 0.0, -1.0, 0.0, f64::from(page.height)],
        page_matrix: [1.0, 0.0, 0.0, -1.0, 0.0, f64::from(page.height)],
    };
    let artifact_count = page
        .artifacts
        .iter()
        .filter(|artifact| !artifact.ops.is_empty())
        .count();
    let _artifact_refs = budget.reserve((artifact_count * size_of::<&Artifact>()) as u64)?;
    let artifacts = ordered_artifacts(page);
    renderer.ops(&page.ops, &mut stream, budget, space, &artifacts)?;
    Ok(PageContent {
        stream,
        resources: renderer.resources,
        unsupported: renderer.unsupported,
        bad_images: renderer.bad_images,
    })
}

/// Maps top-left page coordinates back into the current drawing space.
#[derive(Clone, Copy)]
struct PageToLocal([f64; 6]);

impl PageToLocal {
    const IDENTITY: Self = Self(IDENTITY_MATRIX);

    fn after_transform(self, transform: [f32; 6]) -> Option<Self> {
        let [a, b, c, d, e, f] = transform.map(f64::from);
        let det = a * d - b * c;
        if det == 0.0 {
            return None;
        }
        let [a, b, c, d, e, f] =
            [d, -b, -c, a, c * f - d * e, b * e - a * f].map(|value| value / det);
        let [g, h, i, j, k, l] = self.0;
        Some(Self([
            a * g + c * h,
            b * g + d * h,
            a * i + c * j,
            b * i + d * j,
            a * k + c * l + e,
            b * k + d * l + f,
        ]))
    }

    fn bounds(self, [width, height]: [f64; 2]) -> Result<[f32; 4], PdfError> {
        let [a, b, c, d, e, f] = self.0;
        let mut min_x = f64::INFINITY;
        let mut min_y = f64::INFINITY;
        let mut max_x = f64::NEG_INFINITY;
        let mut max_y = f64::NEG_INFINITY;
        for (x, y) in [(0.0, 0.0), (width, 0.0), (0.0, height), (width, height)] {
            let local_x = a * x + c * y + e;
            let local_y = b * x + d * y + f;
            if !local_x.is_finite() || !local_y.is_finite() {
                return Err(invalid_group_bounds());
            }
            min_x = min_x.min(local_x);
            min_y = min_y.min(local_y);
            max_x = max_x.max(local_x);
            max_y = max_y.max(local_y);
        }
        let [left, right] = round_bounds(min_x, max_x);
        let [bottom, top] = round_bounds(min_y, max_y);
        let bbox = [left, bottom, right, top];
        if !bbox.into_iter().all(f32::is_finite) {
            return Err(invalid_group_bounds());
        }
        Ok(bbox)
    }
}

#[derive(Clone, Copy)]
struct DrawSpace {
    page_to_local: Option<PageToLocal>,
    pattern_matrix: [f64; 6],
    page_matrix: [f64; 6],
}

impl DrawSpace {
    fn transformed(self, transform: [f32; 6]) -> Self {
        Self {
            page_to_local: self
                .page_to_local
                .and_then(|local| local.after_transform(transform)),
            pattern_matrix: concatenate(self.pattern_matrix, transform),
            page_matrix: concatenate(self.page_matrix, transform),
        }
    }

    fn in_form(self) -> Self {
        Self {
            pattern_matrix: IDENTITY_MATRIX,
            ..self
        }
    }
}

fn concatenate([a, b, c, d, e, f]: [f64; 6], transform: [f32; 6]) -> [f64; 6] {
    let [g, h, i, j, k, l] = transform.map(f64::from);
    [
        a * g + c * h,
        b * g + d * h,
        a * i + c * j,
        b * i + d * j,
        a * k + c * l + e,
        b * k + d * l + f,
    ]
}

enum PaintRef {
    Solid(Color),
    Gradient(GradientRef),
}

impl PaintRef {
    fn has_alpha(&self) -> bool {
        match self {
            Self::Solid(color) => color.a < 255,
            Self::Gradient(gradient) => gradient.mask.is_some(),
        }
    }
}

fn round_bounds(min: f64, max: f64) -> [f32; 2] {
    let mut lower = min as f32;
    let mut upper = max as f32;
    if f64::from(lower) > min {
        lower = lower.next_down();
    }
    if f64::from(upper) < max {
        upper = upper.next_up();
    }
    [lower, upper]
}

fn invalid_group_bounds() -> PdfError {
    PdfError::InvalidDocument("group bounds exceed the representable range".into())
}

impl<'doc> Renderer<'_, '_, 'doc> {
    fn ops(
        &mut self,
        ops: &'doc [Op],
        stream: &mut Stream,
        budget: &MemoryBudget,
        mut space: DrawSpace,
        artifacts: &[&Artifact],
    ) -> Result<(), PdfError> {
        let mut saved = Vec::new();
        let mut artifacts = artifacts.iter().peekable();
        let mut artifact_end = None;
        let mut link_end = 0;
        for (index, op) in ops.iter().map(Some).chain([None]).enumerate() {
            let mut out = Operators {
                text: &mut stream.text,
                budget,
            };
            if artifact_end == Some(index) {
                out.emit(format_args!("EMC\n"))?;
                artifact_end = None;
            }
            if let Some(artifact) = artifacts.next_if(|artifact| artifact.ops.start == index) {
                let begin = match artifact.kind {
                    ArtifactKind::Header => {
                        "/Artifact << /Type /Pagination /Subtype /Header >> BDC"
                    }
                    ArtifactKind::Footer => {
                        "/Artifact << /Type /Pagination /Subtype /Footer >> BDC"
                    }
                    ArtifactKind::PageNumber | ArtifactKind::Other => "/Artifact BMC",
                };
                out.emit(format_args!("{begin}\n"))?;
                artifact_end = Some(artifact.ops.end);
            }
            let Some(op) = op else { break };
            match op {
                Op::PushState => {
                    saved.push(space);
                    out.emit(format_args!("q\n"))?;
                }
                Op::PopState => {
                    space = saved.pop().ok_or_else(|| {
                        PdfError::InvalidDocument("PopState has no matching PushState".into())
                    })?;
                    out.emit(format_args!("Q\n"))?;
                }
                Op::Transform(affine) => {
                    space = space.transformed(affine.0);
                    let [a, b, c, d, e, f] = affine.0.map(canonical_number);
                    out.emit(format_args!("{a} {b} {c} {d} {e} {f} cm\n"))?;
                }
                Op::Clip { path, rule } => {
                    let clip = match rule {
                        FillRule::NonZero => "W",
                        FillRule::EvenOdd => "W*",
                    };
                    out.path(path)?;
                    out.emit(format_args!("{clip}\nn\n"))?;
                }
                Op::FillPath { path, rule, paint } => {
                    if let Some(paint) = self.resolve_paint(paint, space)? {
                        let fill = match rule {
                            FillRule::NonZero => "f",
                            FillRule::EvenOdd => "f*",
                        };
                        if paint.has_alpha() {
                            out.emit(format_args!("q\n"))?;
                        }
                        self.paint(&mut out, &mut stream.resources, &paint, true, false)?;
                        out.path(path)?;
                        out.emit(format_args!("{fill}\n"))?;
                        if paint.has_alpha() {
                            out.emit(format_args!("Q\n"))?;
                        }
                    }
                }
                Op::StrokePath {
                    path,
                    stroke,
                    paint,
                } => {
                    if let Some(paint) = self.resolve_paint(paint, space)? {
                        if paint.has_alpha() {
                            out.emit(format_args!("q\n"))?;
                        }
                        self.paint(&mut out, &mut stream.resources, &paint, false, true)?;
                        out.stroke(stroke)?;
                        out.path(path)?;
                        out.emit(format_args!("S\n"))?;
                        if paint.has_alpha() {
                            out.emit(format_args!("Q\n"))?;
                        }
                    }
                }
                Op::Group { opacity, ops } => {
                    let Some(local) = space.page_to_local else {
                        self.singular_destinations(ops, space.page_matrix)?;
                        continue;
                    };
                    let bbox = local.bounds(self.page_size)?;
                    let alpha = self.alpha(Some(opacity.clamp(0.0, 1.0)), None);
                    let form = self.resources.len();
                    self.resources.push(Resource::Form {
                        stream: Stream::default(),
                        bbox,
                    });
                    stream.resources.entries.extend([alpha, form]);
                    let alpha_name = self.resources[alpha].name(alpha);
                    let form_name = self.resources[form].name(form);
                    out.emit(format_args!("q\n/{alpha_name} gs\n/{form_name} Do\nQ\n"))?;
                    let mut child = Stream::default();
                    let reset = self.alpha(Some(1.0), Some(1.0));
                    child.resources.entries.insert(reset);
                    let reset_name = self.resources[reset].name(reset);
                    Operators {
                        text: &mut child.text,
                        budget,
                    }
                    .emit(format_args!("/{reset_name} gs\n"))?;
                    self.ops(ops, &mut child, budget, space.in_form(), &[])?;
                    self.resources[form] = Resource::Form {
                        stream: child,
                        bbox,
                    };
                }
                Op::GlyphRun(run) => {
                    self.text(
                        &mut out,
                        &mut stream.resources,
                        &mut stream.fonts,
                        run,
                        space,
                    )?;
                }
                Op::Image {
                    image,
                    rect,
                    opacity,
                    ..
                } => {
                    if *opacity <= 0.0
                        || rect.width == 0.0
                        || rect.height == 0.0
                        || space.page_to_local.is_none()
                    {
                        continue;
                    }
                    let [x, y, width, height] =
                        [rect.x, rect.y, rect.width, rect.height].map(canonical_number);
                    out.emit(format_args!("q\n"))?;
                    if *opacity < 1.0 {
                        self.set_alpha(&mut out, &mut stream.resources, Some(*opacity), None)?;
                    }
                    if let Some(reference) = self.writer.image(*image)? {
                        stream.images.insert(reference.object);
                        let top = f64::from(y) + f64::from(height);
                        let flip = canonical_number(-height);
                        out.emit(format_args!("{width} 0 0 {flip} {x} {top} cm\n"))?;
                        if let Some([a, b, c, d, e, f]) = reference.transform() {
                            out.emit(format_args!("{a} {b} {c} {d} {e} {f} cm\n"))?;
                        }
                        out.emit(format_args!("/Im{} Do\n", reference.object))?;
                    } else {
                        self.bad_images.insert(image.0);
                        out.emit(format_args!("0.75 g\n{x} {y} {width} {height} re\nf\n"))?;
                    }
                    out.emit(format_args!("Q\n"))?;
                }
                Op::Link { target, .. } => {
                    if index >= link_end && space.page_to_local.is_some() {
                        link_end = index;
                        let rects = ops[index..].iter().map_while(|op| match op {
                            Op::Link {
                                rects,
                                target: next,
                            } if next == target => {
                                link_end += 1;
                                Some(rects.as_slice())
                            }
                            _ => None,
                        });
                        self.writer.links(rects, target, space.page_matrix)?;
                    }
                }
                Op::Dest { name, point } => {
                    self.writer.destination(name, *point, space.page_matrix)?;
                }
            }
        }
        let mut out = Operators {
            text: &mut stream.text,
            budget,
        };
        for _ in saved {
            out.emit(format_args!("Q\n"))?;
        }
        Ok(())
    }

    fn singular_destinations(
        &mut self,
        ops: &'doc [Op],
        mut matrix: [f64; 6],
    ) -> Result<(), PdfError> {
        let mut saved = Vec::new();
        for op in ops {
            match op {
                Op::PushState => saved.push(matrix),
                Op::PopState => {
                    matrix = saved.pop().ok_or_else(|| {
                        PdfError::InvalidDocument("PopState has no matching PushState".into())
                    })?;
                }
                Op::Transform(affine) => matrix = concatenate(matrix, affine.0),
                Op::Group { ops, .. } => self.singular_destinations(ops, matrix)?,
                Op::Dest { name, point } => self.writer.destination(name, *point, matrix)?,
                _ => {}
            }
        }
        Ok(())
    }

    fn text(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut StreamResources,
        fonts: &mut BTreeSet<u32>,
        run: &GlyphRun,
        space: DrawSpace,
    ) -> Result<(), PdfError> {
        if run.glyphs.is_empty() {
            return Ok(());
        }
        let codes = self.fonts.use_run(run)?;
        fonts.insert(run.font.0);
        let (mode, fill, stroke) = match &run.mode {
            TextMode::Fill => (0, true, None),
            TextMode::Stroke(stroke) => (1, false, Some(stroke)),
            TextMode::FillStroke(stroke) => (2, true, Some(stroke)),
            TextMode::Invisible => (3, false, None),
        };
        out.emit(format_args!("q\n"))?;
        if fill || stroke.is_some() {
            let paint = self
                .resolve_paint(&run.paint, space)?
                .unwrap_or(PaintRef::Solid(Color {
                    r: 0,
                    g: 0,
                    b: 0,
                    a: 0,
                }));
            self.paint(out, resources, &paint, fill, stroke.is_some())?;
            if let Some(stroke) = stroke {
                out.stroke(stroke)?;
            }
        }
        let size = run.size.to_string();
        out.emit(format_args!("BT\n/F{} {size} Tf\n{mode} Tr\n", run.font.0))?;
        let mut text = RunText {
            run,
            size: size.parse().unwrap_or(f64::from(run.size)),
            pen: None,
            array_elements: 0,
        };
        if run.level & 1 != 0 {
            let tagged = !glyphs_name_their_text(run, &codes, self.fonts);
            if tagged {
                out.emit(format_args!("/Span << /ActualText <FEFF"))?;
                out.actual_text(&run.text)?;
                out.emit(format_args!("> >> BDC\n"))?;
            }
            text.glyphs(out, 0..run.glyphs.len(), &codes, self.fonts)?;
            text.end_array(out)?;
            if tagged {
                out.emit(format_args!("EMC\n"))?;
            }
        } else {
            ltr_text(out, &mut text, &codes, self.fonts)?;
            text.end_array(out)?;
        }
        out.emit(format_args!("ET\nQ\n"))
    }

    fn resolve_paint(
        &mut self,
        paint: &Paint,
        space: DrawSpace,
    ) -> Result<Option<PaintRef>, PdfError> {
        let (geometry, stops) = match paint {
            Paint::Solid(color) => return Ok(Some(PaintRef::Solid(*color))),
            Paint::Linear(g) => (
                Geometry::Axial([g.start.x, g.start.y, g.end.x, g.end.y]),
                &g.stops,
            ),
            Paint::Radial(g) => (
                Geometry::Radial([
                    g.start.x,
                    g.start.y,
                    g.start_radius,
                    g.end.x,
                    g.end.y,
                    g.end_radius,
                ]),
                &g.stops,
            ),
        };
        if geometry.is_degenerate() || stops.is_empty() {
            return Ok(self.fallback_gradient(stops));
        }
        if let Some(color) = gradient::solid_color(stops) {
            return Ok(Some(PaintRef::Solid(color)));
        }
        let Some(local) = space.page_to_local else {
            return Ok(None);
        };
        let matrix = space
            .pattern_matrix
            .map(|value| canonical_number(value as f32));
        let [a, b, c, d, _, _] = matrix;
        let det = a * d - b * c;
        if !matrix.into_iter().all(f32::is_finite) || det == 0.0 || !det.is_finite() {
            return Ok(self.fallback_gradient(stops));
        }
        let page_size = self.page_size;
        self.writer
            .gradient(Pattern {
                geometry,
                stops,
                matrix,
                mask_bounds: || local.bounds(page_size),
            })
            .map(|gradient| Some(PaintRef::Gradient(gradient)))
    }

    fn fallback_gradient(&mut self, stops: &[GradientStop]) -> Option<PaintRef> {
        self.unsupported = true;
        stops
            .iter()
            .max_by(|a, b| canonical_number(a.offset).total_cmp(&canonical_number(b.offset)))
            .map(|stop| PaintRef::Solid(stop.color))
    }

    fn paint(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut StreamResources,
        paint: &PaintRef,
        fill: bool,
        stroke: bool,
    ) -> Result<(), PdfError> {
        match paint {
            PaintRef::Solid(color) => {
                if color.a < 255 {
                    let alpha = f32::from(color.a) / 255.0;
                    self.set_alpha(
                        out,
                        resources,
                        fill.then_some(alpha),
                        stroke.then_some(alpha),
                    )?;
                }
                if fill {
                    set_color(out, *color, false)?;
                }
                if stroke {
                    set_color(out, *color, true)?;
                }
            }
            PaintRef::Gradient(GradientRef { pattern, mask }) => {
                if let Some(mask) = mask {
                    resources.masks.insert(*mask);
                    out.emit(format_args!("/SM{mask} gs\n"))?;
                }
                resources.patterns.insert(*pattern);
                if fill {
                    out.emit(format_args!("/Pattern cs\n/P{pattern} scn\n"))?;
                }
                if stroke {
                    out.emit(format_args!("/Pattern CS\n/P{pattern} SCN\n"))?;
                }
            }
        }
        Ok(())
    }

    fn set_alpha(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut StreamResources,
        fill: Option<f32>,
        stroke: Option<f32>,
    ) -> Result<(), PdfError> {
        let index = self.alpha(fill, stroke);
        let name = self.resources[index].name(index);
        resources.entries.insert(index);
        out.emit(format_args!("/{name} gs\n"))
    }

    fn alpha(&mut self, fill: Option<f32>, stroke: Option<f32>) -> usize {
        let fill = fill.map(canonical_number);
        let stroke = stroke.map(canonical_number);
        *self
            .alpha_indices
            .entry((fill.map(f32::to_bits), stroke.map(f32::to_bits)))
            .or_insert_with(|| {
                let index = self.resources.len();
                self.resources.push(Resource::Alpha { fill, stroke });
                index
            })
    }
}

fn set_color(out: &mut Operators<'_>, color: Color, stroke: bool) -> Result<(), PdfError> {
    let [r, g, b] = [color.r, color.g, color.b].map(|channel| f32::from(channel) / 255.0);
    let operator = if stroke { "RG" } else { "rg" };
    out.emit(format_args!("{r} {g} {b} {operator}\n"))
}

fn ltr_text(
    out: &mut Operators<'_>,
    text: &mut RunText<'_>,
    codes: &[u16],
    fonts: &mut FontSet<'_>,
) -> Result<(), PdfError> {
    let run = text.run;
    let (leading, gaps) = uncovered_text(run);
    let mut visible = run
        .clusters
        .iter()
        .enumerate()
        .filter(|(_, cluster)| !cluster.glyphs.is_empty())
        .peekable();
    let mut first = 0;
    while let Some((mut index, cluster)) = visible.next() {
        let start = cluster.glyphs.start as usize;
        while let Some((next, _)) =
            visible.next_if(|&(next, _)| unspaced_gap(run, &gaps, index, next))
        {
            index = next;
        }
        let end = run.clusters[index].glyphs.end as usize;
        let next = visible
            .peek()
            .map_or(run.clusters.len(), |&(index, _)| index);
        let marked = end - start > 1
            || next - first > 1
            || (first == 0 && leading.contains(char::is_whitespace))
            || gaps[index].contains(char::is_whitespace)
            || !fonts.maps_to(
                run.font,
                run.glyphs[start].id,
                codes[start],
                cluster_text(&run.text, cluster),
            );
        if marked {
            text.end_array(out)?;
            out.emit(format_args!("/Span << /ActualText <FEFF"))?;
            if first == 0 {
                out.actual_whitespace(leading)?;
            }
            for (cluster, gap) in run.clusters[first..next].iter().zip(&gaps[first..next]) {
                out.actual_text(cluster_text(&run.text, cluster))?;
                out.actual_whitespace(gap)?;
            }
            out.emit(format_args!("> >> BDC\n"))?;
        }
        text.glyphs(out, start..end, codes, fonts)?;
        if marked {
            text.end_array(out)?;
            out.emit(format_args!("EMC\n"))?;
        }
        first = next;
    }
    Ok(())
}

/// Whether the font's own table gives back all of the run's text, one glyph a
/// cluster. Viewers put such right-to-left glyphs in reading order themselves,
/// but copy replacement text letter by letter from the wrong end.
fn glyphs_name_their_text(run: &GlyphRun, codes: &[u16], fonts: &FontSet<'_>) -> bool {
    let (leading, gaps) = uncovered_text(run);
    !run.clusters.is_empty()
        && leading.is_empty()
        && gaps.iter().all(|gap| gap.is_empty())
        && run.clusters.iter().all(|cluster| {
            let glyph = cluster.glyphs.start as usize;
            let text = cluster_text(&run.text, cluster);
            cluster.glyphs.len() == 1
                && !text.is_empty()
                && fonts.maps_to(run.font, run.glyphs[glyph].id, codes[glyph], text)
        })
}

fn cluster_text<'a>(text: &'a str, cluster: &Cluster) -> &'a str {
    &text[cluster.text.start as usize..cluster.text.end as usize]
}

fn uncovered_text(run: &GlyphRun) -> (&str, Vec<&str>) {
    let mut covered: Vec<_> = run
        .clusters
        .iter()
        .enumerate()
        .filter(|(_, cluster)| !cluster.text.is_empty())
        .collect();
    covered.sort_unstable_by_key(|(_, cluster)| cluster.text.start);
    let mut cursor = run.text.len();
    let mut gaps = vec![""; run.clusters.len()];
    for (index, cluster) in covered.into_iter().rev() {
        gaps[index] = &run.text[cluster.text.end as usize..cursor];
        cursor = cluster.text.start as usize;
    }
    (&run.text[..cursor], gaps)
}

fn unspaced_gap(run: &GlyphRun, gaps: &[&str], left: usize, right: usize) -> bool {
    let cluster = &run.clusters[left];
    let next = &run.clusters[right];
    let edge = run.glyphs[cluster.glyphs.start as usize..cluster.glyphs.end as usize]
        .iter()
        .map(|glyph| f64::from(glyph.x) + f64::from(glyph.advance))
        .fold(f64::NEG_INFINITY, f64::max);
    f64::from(run.glyphs[next.glyphs.start as usize].x) - edge > f64::from(run.size) * 0.25
        && !cluster_text(&run.text, cluster).ends_with(char::is_whitespace)
        && !cluster_text(&run.text, next).starts_with(char::is_whitespace)
        && !gaps[left..right]
            .iter()
            .any(|gap| gap.contains(char::is_whitespace))
        && !run.clusters[left + 1..right]
            .iter()
            .any(|cluster| cluster_text(&run.text, cluster).contains(char::is_whitespace))
}
