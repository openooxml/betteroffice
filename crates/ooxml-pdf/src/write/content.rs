use std::collections::{BTreeMap, BTreeSet};
use std::fmt::{self, Write};
use std::ops::Range;

use crate::font::FontSet;
use crate::page::{
    Cluster, Color, FillRule, GlyphRun, ImageId, LineCap, LineJoin, Op, Page, Paint, Path, PathSeg,
    Stroke, TextMode,
};

use super::image::ImageRef;
use super::{MemoryBudget, PdfError, canonical_number};

const TJ_ADJUSTMENT_SCALE: f64 = 100.0;
const MAX_TJ_ADJUSTMENT: f64 = 1.0e7;
const MAX_TJ_ARRAY_ELEMENTS: usize = 4096;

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
    pub(super) resources: BTreeSet<usize>,
    pub(super) fonts: BTreeSet<u32>,
    pub(super) images: BTreeSet<i32>,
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
struct Renderer<'a, 'fonts> {
    fonts: &'a mut FontSet<'fonts>,
    image: &'a mut dyn FnMut(ImageId) -> Result<Option<ImageRef>, PdfError>,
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
pub(super) fn render(
    page: &Page,
    fonts: &mut FontSet<'_>,
    budget: &MemoryBudget,
    image: &mut impl FnMut(ImageId) -> Result<Option<ImageRef>, PdfError>,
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
        image,
        resources: Vec::new(),
        alpha_indices: BTreeMap::new(),
        page_size: [f64::from(page.width), f64::from(page.height)],
        unsupported: false,
        bad_images: BTreeSet::new(),
    };
    renderer.ops(&page.ops, &mut stream, budget, Some(PageToLocal::IDENTITY))?;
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
    const IDENTITY: Self = Self([1.0, 0.0, 0.0, 1.0, 0.0, 0.0]);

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

impl Renderer<'_, '_> {
    fn ops(
        &mut self,
        ops: &[Op],
        stream: &mut Stream,
        budget: &MemoryBudget,
        mut page_to_local: Option<PageToLocal>,
    ) -> Result<(), PdfError> {
        let mut saved = Vec::new();
        for op in ops {
            let mut out = Operators {
                text: &mut stream.text,
                budget,
            };
            match op {
                Op::PushState => {
                    saved.push(page_to_local);
                    out.emit(format_args!("q\n"))?;
                }
                Op::PopState => {
                    page_to_local = saved.pop().expect("validated PushState/PopState pairing");
                    out.emit(format_args!("Q\n"))?;
                }
                Op::Transform(affine) => {
                    page_to_local = page_to_local.and_then(|local| local.after_transform(affine.0));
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
                    if let Some(color) = self.color(paint) {
                        let fill = match rule {
                            FillRule::NonZero => "f",
                            FillRule::EvenOdd => "f*",
                        };
                        self.paint(&mut out, &mut stream.resources, color, false)?;
                        out.path(path)?;
                        out.emit(format_args!("{fill}\n"))?;
                        if color.a < 255 {
                            out.emit(format_args!("Q\n"))?;
                        }
                    }
                }
                Op::StrokePath {
                    path,
                    stroke,
                    paint,
                } => {
                    if let Some(color) = self.color(paint) {
                        self.paint(&mut out, &mut stream.resources, color, true)?;
                        out.stroke(stroke)?;
                        out.path(path)?;
                        out.emit(format_args!("S\n"))?;
                        if color.a < 255 {
                            out.emit(format_args!("Q\n"))?;
                        }
                    }
                }
                Op::Group { opacity, ops } => {
                    let Some(local) = page_to_local else {
                        continue;
                    };
                    let bbox = local.bounds(self.page_size)?;
                    let alpha = self.alpha(Some(opacity.clamp(0.0, 1.0)), None);
                    let form = self.resources.len();
                    self.resources.push(Resource::Form {
                        stream: Stream::default(),
                        bbox,
                    });
                    stream.resources.extend([alpha, form]);
                    let alpha_name = self.resources[alpha].name(alpha);
                    let form_name = self.resources[form].name(form);
                    out.emit(format_args!("q\n/{alpha_name} gs\n/{form_name} Do\nQ\n"))?;
                    let mut child = Stream::default();
                    let reset = self.alpha(Some(1.0), Some(1.0));
                    child.resources.insert(reset);
                    let reset_name = self.resources[reset].name(reset);
                    Operators {
                        text: &mut child.text,
                        budget,
                    }
                    .emit(format_args!("/{reset_name} gs\n"))?;
                    self.ops(ops, &mut child, budget, page_to_local)?;
                    self.resources[form] = Resource::Form {
                        stream: child,
                        bbox,
                    };
                }
                Op::GlyphRun(run) => {
                    self.text(&mut out, &mut stream.resources, &mut stream.fonts, run)?;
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
                        || page_to_local.is_none()
                    {
                        continue;
                    }
                    let [x, y, width, height] =
                        [rect.x, rect.y, rect.width, rect.height].map(canonical_number);
                    out.emit(format_args!("q\n"))?;
                    if *opacity < 1.0 {
                        self.set_alpha(&mut out, &mut stream.resources, Some(*opacity), None)?;
                    }
                    if let Some(reference) = (self.image)(*image)? {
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
                Op::Link { .. } | Op::Dest { .. } => {
                    self.unsupported = true;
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

    fn text(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut BTreeSet<usize>,
        fonts: &mut BTreeSet<u32>,
        run: &GlyphRun,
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
            let color = self.color(&run.paint).unwrap_or(Color {
                r: 0,
                g: 0,
                b: 0,
                a: 0,
            });
            if color.a < 255 {
                let alpha = f32::from(color.a) / 255.0;
                self.set_alpha(out, resources, fill.then_some(alpha), stroke.map(|_| alpha))?;
            }
            if fill {
                set_color(out, color, false)?;
            }
            if let Some(stroke) = stroke {
                set_color(out, color, true)?;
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
            out.emit(format_args!("/Span << /ActualText <FEFF"))?;
            out.actual_text(&run.text)?;
            out.emit(format_args!("> >> BDC\n"))?;
            text.glyphs(out, 0..run.glyphs.len(), &codes, self.fonts)?;
            text.end_array(out)?;
            out.emit(format_args!("EMC\n"))?;
        } else {
            ltr_text(out, &mut text, &codes, self.fonts)?;
            text.end_array(out)?;
        }
        out.emit(format_args!("ET\nQ\n"))
    }

    fn color(&mut self, paint: &Paint) -> Option<Color> {
        let stops = match paint {
            Paint::Solid(color) => return Some(*color),
            Paint::Linear(gradient) => &gradient.stops,
            Paint::Radial(gradient) => &gradient.stops,
        };
        self.unsupported = true;
        stops.first().map(|stop| stop.color)
    }

    fn paint(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut BTreeSet<usize>,
        color: Color,
        stroke: bool,
    ) -> Result<(), PdfError> {
        if color.a < 255 {
            let value = f32::from(color.a) / 255.0;
            out.emit(format_args!("q\n"))?;
            self.set_alpha(
                out,
                resources,
                (!stroke).then_some(value),
                stroke.then_some(value),
            )?;
        }
        set_color(out, color, stroke)
    }

    fn set_alpha(
        &mut self,
        out: &mut Operators<'_>,
        resources: &mut BTreeSet<usize>,
        fill: Option<f32>,
        stroke: Option<f32>,
    ) -> Result<(), PdfError> {
        let index = self.alpha(fill, stroke);
        let name = self.resources[index].name(index);
        resources.insert(index);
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
