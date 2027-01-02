use std::collections::{BTreeMap, BTreeSet};
use std::fmt::{self, Write};
use std::ops::Range;

use crate::font::FontSet;
use crate::page::{
    ArtifactKind, Cluster, Color, ElementId, FillRule, GlyphRun, GradientStop, Language, LineCap,
    LineJoin, Op, Page, Paint, Path, PathSeg, Stroke, TextMode,
};

use super::document::{ResourceWriter, too_many_objects};
use super::gradient::{self, Geometry, GradientRef, Pattern};
use super::navigation::LinkGoal;
use super::structure::{Mark, PageMarks};
use super::validate::ordered_artifacts;
use super::{MemoryBudget, PdfError, canonical_number};

const TJ_ADJUSTMENT_SCALE: f64 = 100.0;
const MAX_TJ_ADJUSTMENT: f64 = 1.0e7;
const MAX_TJ_ARRAY_ELEMENTS: usize = 4096;
const IDENTITY_MATRIX: [f64; 6] = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];

/// The uncompressed content and resources for one page.
/// A numbered marked-content sequence: the mark of the page it is a part of and, for words in
/// another language, which.
pub(super) struct Numbered {
    pub(super) number: i32,
    pub(super) mark: usize,
    /// The operation it begins with, which says where its text is read.
    pub(super) op: usize,
    pub(super) language: Option<usize>,
}

pub(super) struct PageContent {
    /// The numbered sequences by their number.
    pub(super) numbers: Vec<Numbered>,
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
    numbers: Vec<Numbered>,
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
    marks: Option<PageMarks<'_>>,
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
        numbers: Vec::new(),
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
    let links = marks.map_or(&[][..], |marks| marks.links);
    let languages = marks.map_or(&[][..], |marks| marks.languages);
    let marks = marks.map(|marks| marks.content);
    let range_count = artifact_count + marks.map_or(0, <[Mark]>::len);
    let _ranges = budget.reserve((range_count * size_of::<MarkedRange<'_>>()) as u64)?;
    let mut ranges: Vec<_> = ordered_artifacts(page)
        .into_iter()
        .map(|artifact| MarkedRange {
            ops: &artifact.ops,
            begin: Begin::Artifact(&artifact.kind),
        })
        .collect();
    let marks_by_index = marks.into_iter().flatten().enumerate();
    ranges.extend(marks_by_index.map(|(index, mark)| MarkedRange {
        ops: &mark.ops,
        begin: Begin::Content(Holder {
            mark: index,
            tag: mark.tag,
        }),
    }));
    ranges.sort_unstable_by_key(|range| range.ops.start);
    let marked = MarkedRanges {
        ranges: &ranges,
        tagged: marks.is_some(),
        links,
        languages,
        in_mark: false,
    };
    renderer.ops(&page.ops, &mut stream, budget, space, marked)?;
    Ok(PageContent {
        stream,
        resources: renderer.resources,
        unsupported: renderer.unsupported,
        bad_images: renderer.bad_images,
        numbers: renderer.numbers,
    })
}

/// A range of operations written as one marked-content sequence.
struct MarkedRange<'a> {
    ops: &'a Range<usize>,
    begin: Begin<'a>,
}

enum Begin<'a> {
    Artifact(&'a ArtifactKind),
    Content(Holder),
}

/// The mark of a page, by its index, that numbered sequences are written for.
#[derive(Clone, Copy)]
struct Holder {
    mark: usize,
    tag: &'static str,
}

/// A glyph run with its codes, cut where a reader needs to be told something.
struct PreparedRun {
    op: usize,
    codes: Vec<u16>,
    segments: Vec<Segment>,
    /// The glyphs that name the text of a run that may hold right-to-left letters, if they do. The
    /// dots around them are written behind the line.
    letters: Option<Vec<usize>>,
    /// The mark of the page that holds the run.
    holder: Option<Holder>,
    /// Whether each segment is a numbered sequence of its own.
    is_apart: bool,
}

impl PreparedRun {
    fn has_dots(&self, run: &GlyphRun) -> bool {
        let letters = self.letters.as_ref();
        letters.is_some_and(|letters| letters.len() < run.glyphs.len())
    }
}

/// A part of a run that is written in one go.
struct Segment {
    glyphs: Range<usize>,
    clusters: Range<usize>,
    /// Whether the text is written beside the glyphs, which do not give it.
    is_replaced: bool,
    /// The part in another language, by its index in the page's languages.
    language: Option<usize>,
}

/// The marked ranges of a list of operations, in order.
#[derive(Clone, Copy, Default)]
struct MarkedRanges<'a> {
    ranges: &'a [MarkedRange<'a>],
    /// The link operations that an element holds.
    links: &'a [(usize, ElementId)],
    languages: &'a [&'a Language],
    /// Whether what is painted outside the ranges is written as an artifact.
    tagged: bool,
    /// Whether these are operations of a group in a mark, which carries their text.
    in_mark: bool,
}

impl MarkedRanges<'_> {
    fn element_of(&self, link: usize) -> Option<ElementId> {
        let at = self.links.binary_search_by_key(&link, |&(op, _)| op);
        at.ok().map(|at| self.links[at].1)
    }

    /// The indexes of the languages of a glyph run.
    fn languages_of(&self, run: usize) -> Range<usize> {
        let start = self.languages.partition_point(|part| part.op < run);
        start..self.languages.partition_point(|part| part.op <= run)
    }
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

/// Whether an operation leaves something on the page.
fn paints(op: &Op) -> bool {
    matches!(
        op,
        Op::FillPath { .. }
            | Op::StrokePath { .. }
            | Op::Image { .. }
            | Op::GlyphRun(_)
            | Op::Group { .. }
    )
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
        marked: MarkedRanges<'_>,
    ) -> Result<(), PdfError> {
        let mut saved = Vec::new();
        let mut ranges = marked.ranges.iter().peekable();
        let mut open_end = None;
        let mut link_end = 0;
        // Marks stand side by side, never in one another: some readers leave a paragraph where a
        // mark inside it ends. A block with text that needs marks of its own stands apart.
        let mut holder: Option<Holder> = None;
        let mut open = None;
        let mut is_apart = false;
        let mut is_single = false;
        let mut block_end = 0;
        let mut prepared = BTreeMap::new();
        let mut line = Line::new();
        for (index, op) in ops.iter().map(Some).chain([None]).enumerate() {
            let mut out = Operators {
                text: &mut stream.text,
                budget,
            };
            let begins_artifact = match ranges.peek().filter(|range| range.ops.start == index) {
                Some(range) => matches!(range.begin, Begin::Artifact(_)),
                None => marked.tagged && open_end.is_none_or(|end| end == index),
            };
            let edge = begins_artifact || (open_end == Some(index) && holder.is_none());
            let waits = match op {
                Some(Op::GlyphRun(run)) => {
                    !edge
                        && line
                            .first()
                            .is_none_or(|(_, first)| first.origin.y == run.origin.y)
                }
                _ => false,
            };
            if !waits {
                let (resources, fonts) = (&mut stream.resources, &mut stream.fonts);
                let text = (&mut line, &mut prepared);
                self.line(&mut out, resources, fonts, text, space, marked, &mut open)?;
                if open != holder.map(|holder| holder.mark) {
                    close_mark(&mut out, &mut open)?;
                }
            }
            if std::mem::take(&mut is_single) {
                out.emit(format_args!("EMC\n"))?;
            }
            if open_end == Some(index) {
                if holder.take().is_none() {
                    out.emit(format_args!("EMC\n"))?;
                }
                // a line that waits ends the marks of its runs itself
                if !waits {
                    close_mark(&mut out, &mut open)?;
                }
                open_end = None;
            }
            if let Some(range) = ranges.next_if(|range| range.ops.start == index) {
                match range.begin {
                    Begin::Artifact(ArtifactKind::Header) => out.emit(format_args!(
                        "/Artifact << /Type /Pagination /Subtype /Header >> BDC\n"
                    ))?,
                    Begin::Artifact(ArtifactKind::Footer) => out.emit(format_args!(
                        "/Artifact << /Type /Pagination /Subtype /Footer >> BDC\n"
                    ))?,
                    Begin::Artifact(ArtifactKind::PageNumber | ArtifactKind::Other) => {
                        out.emit(format_args!("/Artifact BMC\n"))?;
                    }
                    Begin::Content(content) => {
                        holder = Some(content);
                        block_end = index;
                    }
                }
                open_end = Some(range.ops.end);
            }
            let Some(op) = op else { break };
            if let Some(holder) = holder {
                if index >= block_end {
                    block_end = end_of_block(ops, index);
                    is_apart =
                        self.prepare_block(ops, index..block_end, marked, holder, &mut prepared)?;
                    if is_apart && !waits {
                        close_mark(&mut out, &mut open)?;
                    }
                }
                // the line opens the marks of its runs
                let is_text = matches!(op, Op::GlyphRun(_));
                is_single = is_apart && paints(op) && !is_text;
                if is_single {
                    let number = self.number(holder, index, None, budget)?;
                    let mut texts = Vec::new();
                    if let (Op::Group { ops, .. }, Some(local)) = (op, space.page_to_local) {
                        group_texts(ops, local, &mut texts);
                    }
                    if texts.is_empty() {
                        out.emit(format_args!("/{} <</MCID {number}>> BDC\n", holder.tag))?;
                    } else {
                        out.emit(format_args!("/Span << /MCID {number} /ActualText <FEFF"))?;
                        for text in texts {
                            out.actual_text(text)?;
                        }
                        out.emit(format_args!("> >> BDC\n"))?;
                    }
                } else if !is_apart && !is_text {
                    self.open_mark(&mut out, &mut open, holder, index)?;
                }
            }
            if marked.tagged && open_end.is_none() && paints(op) {
                out.emit(format_args!("/Artifact BMC\n"))?;
                open_end = Some(index + 1);
            }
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
                    self.ops(
                        ops,
                        &mut child,
                        budget,
                        space.in_form(),
                        MarkedRanges {
                            in_mark: holder.is_some() || marked.in_mark,
                            ..MarkedRanges::default()
                        },
                    )?;
                    self.resources[form] = Resource::Form {
                        stream: child,
                        bbox,
                    };
                }
                Op::GlyphRun(run) => line.push((index, run)),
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
                        let element = marked.element_of(index);
                        let rects = ops[index..].iter().map_while(|op| match op {
                            Op::Link {
                                rects,
                                target: next,
                            } if next == target && marked.element_of(link_end) == element => {
                                link_end += 1;
                                Some(rects.as_slice())
                            }
                            _ => None,
                        });
                        let goal = LinkGoal { target, element };
                        self.writer.links(rects, goal, space.page_matrix)?;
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

    /// Takes the next number of the page for a part of a mark that begins with an operation.
    fn number(
        &mut self,
        holder: Holder,
        op: usize,
        language: Option<usize>,
        budget: &MemoryBudget,
    ) -> Result<i32, PdfError> {
        let number = i32::try_from(self.numbers.len()).map_err(|_| too_many_objects())?;
        budget.charge(size_of::<Numbered>() as u64)?;
        self.numbers.push(Numbered {
            number,
            mark: holder.mark,
            op,
            language,
        });
        Ok(number)
    }

    /// Begins the sequence that `holder` goes on in, unless it is open.
    fn open_mark(
        &mut self,
        out: &mut Operators<'_>,
        open: &mut Option<usize>,
        holder: Holder,
        op: usize,
    ) -> Result<(), PdfError> {
        if *open == Some(holder.mark) {
            return Ok(());
        }
        close_mark(out, open)?;
        let number = self.number(holder, op, None, out.budget)?;
        out.emit(format_args!("/{} <</MCID {number}>> BDC\n", holder.tag))?;
        *open = Some(holder.mark);
        Ok(())
    }

    /// Prepares the glyph runs of a block. Whether any of its text needs marks of its own.
    fn prepare_block(
        &mut self,
        ops: &[Op],
        block: Range<usize>,
        marked: MarkedRanges<'_>,
        holder: Holder,
        prepared: &mut BTreeMap<usize, PreparedRun>,
    ) -> Result<bool, PdfError> {
        let mut is_apart = false;
        for index in block.clone() {
            match &ops[index] {
                Op::GlyphRun(run) => {
                    let text = self.prepare(index, run, marked, marked.languages_of(index))?;
                    let needs_marks =
                        |segment: &Segment| segment.is_replaced || segment.language.is_some();
                    is_apart |= text.has_dots(run) || text.segments.iter().any(needs_marks);
                    prepared.insert(index, text);
                }
                Op::Group { .. } => is_apart = true,
                _ => {}
            }
        }
        for (_, text) in prepared.range_mut(block) {
            text.holder = Some(holder);
            text.is_apart = is_apart;
        }
        Ok(is_apart)
    }

    fn prepare(
        &mut self,
        op: usize,
        run: &GlyphRun,
        marked: MarkedRanges<'_>,
        languages: Range<usize>,
    ) -> Result<PreparedRun, PdfError> {
        let codes = if run.glyphs.is_empty() {
            Vec::new()
        } else {
            self.fonts.use_run(run)?
        };
        let falls = |pair: &[Cluster]| pair[1].text.start < pair[0].text.start;
        let is_mixed = || run.level & 1 != 0 || run.clusters.windows(2).any(falls);
        let letters = (!marked.in_mark && is_mixed())
            .then(|| naming_glyphs(run, &codes, self.fonts))
            .flatten();
        let mut segments = match &letters {
            Some(_) if run.level & 1 == 0 => by_language(run, marked.languages, languages),
            Some(_) => vec![Segment::whole(run, false)],
            None => segments(run, &codes, self.fonts, marked.languages, languages),
        };
        if marked.in_mark {
            segments
                .iter_mut()
                .for_each(|segment| segment.is_replaced = false);
        }
        Ok(PreparedRun {
            op,
            segments,
            codes,
            letters,
            holder: None,
            is_apart: false,
        })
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

    /// Writes and empties a line. Viewers put right-to-left text in reading order
    /// from where it stands, so a line that holds some is written from left to right,
    /// each run in the mark that holds it.
    #[expect(clippy::too_many_arguments)]
    fn line(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut StreamResources,
        fonts: &mut BTreeSet<u32>,
        (line, prepared): (&mut Line<'_>, &mut BTreeMap<usize, PreparedRun>),
        space: DrawSpace,
        marked: MarkedRanges<'_>,
        open: &mut Option<usize>,
    ) -> Result<(), PdfError> {
        let runs = std::mem::take(line);
        let placed = runs
            .iter()
            .any(|(_, run)| run.level & 1 != 0 && !run.glyphs.is_empty())
            .then(|| by_place(&runs))
            .flatten();
        let is_placed = placed.is_some();
        // a mark holds its text in the order it is read
        let moved = placed.filter(|runs| !runs.is_sorted_by_key(|(index, _)| *index));
        let is_moved = moved.is_some();
        let runs = moved.unwrap_or(runs);
        let count = runs.len();
        let mut dotted = Vec::new();
        let mut next = None;
        for (place, (index, run)) in runs.into_iter().enumerate() {
            if is_moved && next != Some(index) {
                close_mark(out, open)?;
            }
            next = Some(index + 1);
            let text = match prepared.remove(&index) {
                Some(text) => text,
                None => self.prepare(index, run, marked, 0..0)?,
            };
            match text.holder {
                Some(holder) if !text.is_apart => self.open_mark(out, open, holder, index)?,
                _ => close_mark(out, open)?,
            }
            self.text(out, resources, fonts, run, &text, space, false)?;
            if text.has_dots(run) {
                dotted.push((run, text));
            }
            if !dotted.is_empty() && (!is_placed || place + 1 == count) {
                close_mark(out, open)?;
                for (run, text) in dotted.drain(..) {
                    self.text(out, resources, fonts, run, &text, space, true)?;
                }
            }
        }
        if is_moved {
            close_mark(out, open)?;
        }
        Ok(())
    }

    /// Writes a run, or with `dots` what it has around its letters: a viewer starts a
    /// new line where a dot stands between two letters or two runs of a line.
    #[expect(clippy::too_many_arguments)]
    fn text(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut StreamResources,
        fonts: &mut BTreeSet<u32>,
        run: &GlyphRun,
        prepared: &PreparedRun,
        space: DrawSpace,
        dots: bool,
    ) -> Result<(), PdfError> {
        if run.glyphs.is_empty() {
            return Ok(());
        }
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
        if let (Some(letters), true) = (&prepared.letters, dots) {
            let number = match prepared.holder {
                Some(holder) => Some(self.number(holder, prepared.op, None, out.budget)?),
                None => None,
            };
            rtl_dots(out, &mut text, letters, &prepared.codes, self.fonts, number)?;
            return out.emit(format_args!("ET\nQ\n"));
        }
        let is_replaced = |segment: &Segment| segment.is_replaced;
        let uncovered = prepared
            .segments
            .iter()
            .any(is_replaced)
            .then(|| uncovered_text(run));
        for segment in &prepared.segments {
            let number = match prepared.holder {
                Some(holder) if prepared.is_apart => {
                    Some(self.number(holder, prepared.op, segment.language, out.budget)?)
                }
                _ => None,
            };
            let is_marked = segment.is_replaced || number.is_some();
            if is_marked {
                text.end_array(out)?;
                out.emit(format_args!("/Span <<"))?;
                if let Some(number) = number {
                    out.emit(format_args!(" /MCID {number}"))?;
                }
                if segment.is_replaced
                    && let Some((leading, gaps)) = &uncovered
                {
                    out.emit(format_args!(" /ActualText <FEFF"))?;
                    replacement(out, run, segment, leading, gaps)?;
                    out.emit(format_args!(">"))?;
                }
                out.emit(format_args!(" >> BDC\n"))?;
            }
            if let Some(letters) = &prepared.letters {
                let mut letters = letters[segment.clusters.clone()].to_vec();
                letters.sort_by(|&a, &b| run.glyphs[a].x.total_cmp(&run.glyphs[b].x));
                for letter in letters {
                    text.glyphs(out, letter..letter + 1, &prepared.codes, self.fonts)?;
                }
            } else {
                text.glyphs(out, segment.glyphs.clone(), &prepared.codes, self.fonts)?;
            }
            if is_marked {
                text.end_array(out)?;
                out.emit(format_args!("EMC\n"))?;
            }
        }
        text.end_array(out)?;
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

impl Segment {
    fn whole(run: &GlyphRun, is_replaced: bool) -> Self {
        Self {
            glyphs: 0..run.glyphs.len(),
            clusters: 0..run.clusters.len(),
            is_replaced,
            language: None,
        }
    }
}

/// Ends the numbered sequence that is open, if one is.
fn close_mark(out: &mut Operators<'_>, open: &mut Option<usize>) -> Result<(), PdfError> {
    match open.take() {
        Some(_) => out.emit(format_args!("EMC\n")),
        None => Ok(()),
    }
}

/// The language of a cluster, by its index, if it is not that of the text around it.
fn language_of(cluster: &Cluster, languages: &[&Language], own: &Range<usize>) -> Option<usize> {
    let parts = &languages[own.clone()];
    let at = cluster.text.start;
    let part = parts.partition_point(|part| part.text.end <= at);
    let is_foreign = parts.get(part).is_some_and(|part| part.text.start <= at);
    is_foreign.then(|| own.start + part)
}

/// The parts of a run that `naming_glyphs` has glyphs for: one for each change of the language.
fn by_language(run: &GlyphRun, languages: &[&Language], own: Range<usize>) -> Vec<Segment> {
    let mut segments: Vec<Segment> = Vec::new();
    for (index, cluster) in run.clusters.iter().enumerate() {
        let language = language_of(cluster, languages, &own);
        match segments.last_mut() {
            Some(last) if last.language == language => {
                last.glyphs.end = cluster.glyphs.end as usize;
                last.clusters.end = index + 1;
            }
            _ => segments.push(Segment {
                glyphs: cluster.glyphs.start as usize..cluster.glyphs.end as usize,
                clusters: index..index + 1,
                is_replaced: false,
                language,
            }),
        }
    }
    segments
}

/// The parts of a run that `naming_glyphs` has no glyphs for.
fn segments(
    run: &GlyphRun,
    codes: &[u16],
    fonts: &FontSet<'_>,
    languages: &[&Language],
    own_languages: Range<usize>,
) -> Vec<Segment> {
    if run.glyphs.is_empty() {
        return Vec::new();
    }
    if run.level & 1 != 0 {
        return vec![Segment::whole(run, true)];
    }
    let mut segments: Vec<Segment> = Vec::new();
    let (leading, gaps) = uncovered_text(run);
    let mut visible = run
        .clusters
        .iter()
        .enumerate()
        .filter(|(_, cluster)| !cluster.glyphs.is_empty())
        .peekable();
    let language_of = |cluster: &Cluster| language_of(cluster, languages, &own_languages);
    let mut first = 0;
    while let Some((mut index, cluster)) = visible.next() {
        let start = cluster.glyphs.start as usize;
        let language = language_of(cluster);
        while let Some((next, _)) = visible.next_if(|&(next, cluster)| {
            language_of(cluster) == language && unspaced_gap(run, &gaps, index, next)
        }) {
            index = next;
        }
        let end = run.clusters[index].glyphs.end as usize;
        let next = visible
            .peek()
            .map_or(run.clusters.len(), |&(index, _)| index);
        let is_replaced = end - start > 1
            || next - first > 1
            || (first == 0 && leading.contains(char::is_whitespace))
            || gaps[index].contains(char::is_whitespace)
            || !fonts.maps_to(
                run.font,
                run.glyphs[start].id,
                codes[start],
                cluster_text(&run.text, cluster),
            );
        match segments.last_mut() {
            Some(last) if !is_replaced && !last.is_replaced && last.language == language => {
                last.glyphs.end = end;
                last.clusters.end = next;
            }
            _ => segments.push(Segment {
                glyphs: start..end,
                clusters: first..next,
                is_replaced,
                language,
            }),
        }
        first = next;
    }
    segments
}

/// Writes the text of a segment that its glyphs do not give.
fn replacement(
    out: &mut Operators<'_>,
    run: &GlyphRun,
    segment: &Segment,
    leading: &str,
    gaps: &[&str],
) -> Result<(), PdfError> {
    if run.level & 1 != 0 {
        return out.actual_text(&run.text);
    }
    if segment.clusters.start == 0 {
        out.actual_whitespace(leading)?;
    }
    let clusters = &run.clusters[segment.clusters.clone()];
    for (cluster, gap) in clusters.iter().zip(&gaps[segment.clusters.clone()]) {
        out.actual_text(cluster_text(&run.text, cluster))?;
        out.actual_whitespace(gap)?;
    }
    Ok(())
}

/// Adds the texts that a group draws. A group in it that has no size is left out, as it is when
/// the group is written.
fn group_texts<'a>(ops: &'a [Op], mut local: PageToLocal, texts: &mut Vec<&'a str>) {
    let mut saved = Vec::new();
    let mut has_size = true;
    for op in ops {
        match op {
            Op::GlyphRun(run) if !run.text.is_empty() => texts.push(&run.text),
            Op::Group { ops, .. } if has_size => group_texts(ops, local, texts),
            Op::PushState => saved.push((local, has_size)),
            Op::PopState => (local, has_size) = saved.pop().unwrap_or((local, has_size)),
            Op::Transform(affine) => match local.after_transform(affine.0) {
                Some(next) => local = next,
                None => has_size = false,
            },
            _ => {}
        }
    }
}

/// The end of the block of operations that begins at `start`: up to the end of the graphics state
/// it opens, or that one operation.
fn end_of_block(ops: &[Op], start: usize) -> usize {
    let mut depth = 0usize;
    for (index, op) in ops.iter().enumerate().skip(start) {
        match op {
            Op::PushState => depth += 1,
            Op::PopState => depth = depth.saturating_sub(1),
            _ => {}
        }
        if depth == 0 {
            return index + 1;
        }
    }
    ops.len()
}

/// The glyph runs of a line, each with its place among the operations.
type Line<'a> = Vec<(usize, &'a GlyphRun)>;

/// The runs of a line that paint something, from left to right, unless two of them
/// overlap: then the order they came in says which one is on top.
fn by_place<'a>(line: &[(usize, &'a GlyphRun)]) -> Option<Line<'a>> {
    let mut placed: Vec<_> = line
        .iter()
        .filter(|(_, run)| !run.glyphs.is_empty())
        .map(|&(index, run)| {
            let (left, right) = run.glyphs.iter().fold(
                (f32::INFINITY, f32::NEG_INFINITY),
                |(left, right), glyph| (left.min(glyph.x), right.max(glyph.x + glyph.advance)),
            );
            (run.origin.x + left, run.origin.x + right, (index, run))
        })
        .collect();
    placed.sort_by(|a, b| a.0.total_cmp(&b.0));
    let run = |(_, _, (_, run)): &(f32, f32, (usize, &'a GlyphRun))| *run;
    let smallest = placed.iter().map(|placed| run(placed).size);
    let rounding = smallest.fold(f32::INFINITY, f32::min) * 0.001;
    // outlines of one colour may overlap
    let one_paint = placed
        .windows(2)
        .all(|pair| run(&pair[0]).paint == run(&pair[1]).paint);
    let over = |placed: &_| if one_paint { 0.0 } else { outline(run(placed)) };
    let apart = placed
        .iter()
        .all(|(left, right, _)| right - left > rounding)
        && placed
            .windows(2)
            .all(|pair| pair[0].1 + over(&pair[0]) <= pair[1].0 - over(&pair[1]) + rounding);
    apart.then(|| placed.into_iter().map(|(_, _, run)| run).collect())
}

/// How far the outlines of a run reach over its glyphs.
fn outline(run: &GlyphRun) -> f32 {
    match &run.mode {
        TextMode::Stroke(stroke) | TextMode::FillStroke(stroke) => {
            let corner = match stroke.join {
                LineJoin::Miter => stroke.miter_limit.max(1.0),
                _ => 1.0,
            };
            stroke.width / 2.0 * corner
        }
        TextMode::Fill | TextMode::Invisible => 0.0,
    }
}

/// Writes the dots and marks around the `letters` of a run as replaced by no text.
fn rtl_dots(
    out: &mut Operators<'_>,
    text: &mut RunText<'_>,
    letters: &[usize],
    codes: &[u16],
    fonts: &mut FontSet<'_>,
    number: Option<i32>,
) -> Result<(), PdfError> {
    out.emit(format_args!("/Span <<"))?;
    if let Some(number) = number {
        out.emit(format_args!(" /MCID {number}"))?;
    }
    out.emit(format_args!(" /ActualText <FEFF> >> BDC\n"))?;
    let mut next = 0;
    for &letter in letters {
        text.glyphs(out, next..letter, codes, fonts)?;
        next = letter + 1;
    }
    text.glyphs(out, next..text.run.glyphs.len(), codes, fonts)?;
    text.end_array(out)?;
    out.emit(format_args!("EMC\n"))
}

/// The glyph of each cluster that the font's own table gives all of its text, if
/// every cluster has one. Viewers put such right-to-left glyphs in reading order
/// themselves, but copy replacement text letter by letter from the wrong end.
/// A vowel mark drawn beside its letter is read after it only from such text.
fn naming_glyphs(run: &GlyphRun, codes: &[u16], fonts: &FontSet<'_>) -> Option<Vec<usize>> {
    let (leading, gaps) = uncovered_text(run);
    if run.clusters.is_empty() || !leading.is_empty() || gaps.iter().any(|gap| !gap.is_empty()) {
        return None;
    }
    let letters = run
        .clusters
        .iter()
        .map(|cluster| {
            let text = cluster_text(&run.text, cluster);
            if text.is_empty() || cluster.glyphs.len() > 1 && text.contains(is_rtl_mark) {
                return None;
            }
            (cluster.glyphs.start as usize..cluster.glyphs.end as usize)
                .find(|&glyph| fonts.maps_to(run.font, run.glyphs[glyph].id, codes[glyph], text))
        })
        .collect::<Option<Vec<_>>>()?;
    let spread = |right| unspaced_gap(run, &gaps, right - 1, right);
    (run.level & 1 != 0 || !(1..run.clusters.len()).any(spread)).then_some(letters)
}

/// The points and vowel marks of Hebrew, Arabic, Syriac, Thaana, N'Ko and Samaritan.
fn is_rtl_mark(ch: char) -> bool {
    matches!(ch, '\u{591}'..='\u{5bd}' | '\u{5bf}'..='\u{5c7}' | '\u{610}'..='\u{61a}'
        | '\u{64b}'..='\u{65f}' | '\u{670}' | '\u{6d6}'..='\u{6ed}' | '\u{711}'
        | '\u{730}'..='\u{74a}' | '\u{7a6}'..='\u{7b0}' | '\u{7eb}'..='\u{7f3}'
        | '\u{816}'..='\u{82d}' | '\u{898}'..='\u{89f}' | '\u{8ca}'..='\u{8ff}')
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
