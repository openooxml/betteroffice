use std::cell::Cell;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::{self, Write};

use crate::page::{Color, FillRule, LineCap, LineJoin, Op, Page, Paint, Path, PathSeg, Stroke};

use super::PdfError;

/// The uncompressed content and resources for one page.
pub(super) struct PageContent {
    pub(super) stream: Stream,
    pub(super) resources: Vec<Resource>,
    pub(super) unsupported: bool,
}

/// A page or form stream and the resources it references directly.
#[derive(Default)]
pub(super) struct Stream {
    pub(super) text: String,
    pub(super) resources: BTreeSet<usize>,
}

/// A numbered resource in order of first use on the page.
pub(super) enum Resource {
    Alpha { stroke: bool, value: f32 },
    Form(Stream),
}

impl Resource {
    /// Returns the resource name used by content operators and dictionaries.
    pub(super) fn name(&self, index: usize) -> String {
        let prefix = match self {
            Self::Alpha { .. } => "GS",
            Self::Form(_) => "Fm",
        };
        format!("{prefix}{}", index + 1)
    }
}

/// Accumulates resource references and warnings for a page.
#[derive(Default)]
struct Renderer {
    resources: Vec<Resource>,
    alpha_indices: BTreeMap<(bool, u32), usize>,
    unsupported: bool,
}

/// Charges all uncompressed streams retained for one page.
struct Scratch {
    used: Cell<u64>,
    limit: Option<u64>,
}

/// A stream sink that enforces the shared scratch budget as operators are written.
struct Operators<'a> {
    text: &'a mut String,
    scratch: &'a Scratch,
}

impl Write for Operators<'_> {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        let used = self.scratch.used.get().saturating_add(text.len() as u64);
        if self.scratch.limit.is_some_and(|limit| used > limit) {
            return Err(fmt::Error);
        }
        self.scratch.used.set(used);
        self.text.push_str(text);
        Ok(())
    }
}

impl Operators<'_> {
    fn emit(&mut self, args: fmt::Arguments<'_>) -> Result<(), PdfError> {
        self.write_fmt(args)
            .map_err(|_| PdfError::MemoryBudgetExceeded {
                limit: self
                    .scratch
                    .limit
                    .expect("only the scratch budget can reject an operator"),
            })
    }

    fn path(&mut self, path: &Path) -> Result<(), PdfError> {
        for segment in &path.0 {
            match *segment {
                PathSeg::MoveTo(p) => self.emit(format_args!("{} {} m\n", p.x, p.y))?,
                PathSeg::LineTo(p) => self.emit(format_args!("{} {} l\n", p.x, p.y))?,
                PathSeg::CubicTo(a, b, p) => self.emit(format_args!(
                    "{} {} {} {} {} {} c\n",
                    a.x, a.y, b.x, b.y, p.x, p.y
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
            stroke.width, stroke.miter_limit
        ))?;
        if let Some(dash) = &stroke.dash {
            let mut separator = "";
            for length in &dash.array {
                self.emit(format_args!("{separator}{length}"))?;
                separator = " ";
            }
            self.emit(format_args!("] {} d\n", dash.offset))
        } else {
            self.emit(format_args!("] 0 d\n"))
        }
    }
}

/// Encodes one page in model coordinates and collects its resources.
pub(super) fn render(page: &Page, limit: Option<u64>) -> Result<PageContent, PdfError> {
    let scratch = Scratch {
        used: Cell::new(0),
        limit,
    };
    let mut stream = Stream::default();
    Operators {
        text: &mut stream.text,
        scratch: &scratch,
    }
    .emit(format_args!("1 0 0 -1 0 {} cm\n", page.height))?;
    let mut renderer = Renderer::default();
    renderer.ops(&page.ops, &mut stream, &scratch)?;
    Ok(PageContent {
        stream,
        resources: renderer.resources,
        unsupported: renderer.unsupported,
    })
}

impl Renderer {
    fn ops(&mut self, ops: &[Op], stream: &mut Stream, scratch: &Scratch) -> Result<(), PdfError> {
        let mut depth = 0usize;
        for op in ops {
            let mut out = Operators {
                text: &mut stream.text,
                scratch,
            };
            match op {
                Op::PushState => {
                    depth += 1;
                    out.emit(format_args!("q\n"))?;
                }
                Op::PopState => {
                    depth -= 1;
                    out.emit(format_args!("Q\n"))?;
                }
                Op::Transform(affine) => {
                    let [a, b, c, d, e, f] = affine.0;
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
                    let alpha = self.alpha(false, opacity.clamp(0.0, 1.0));
                    let form = self.resources.len();
                    self.resources.push(Resource::Form(Stream::default()));
                    stream.resources.extend([alpha, form]);
                    let alpha_name = self.resources[alpha].name(alpha);
                    let form_name = self.resources[form].name(form);
                    out.emit(format_args!("q\n/{alpha_name} gs\n/{form_name} Do\nQ\n"))?;
                    let mut child = Stream::default();
                    self.ops(ops, &mut child, scratch)?;
                    self.resources[form] = Resource::Form(child);
                }
                Op::GlyphRun(_) | Op::Image { .. } | Op::Link { .. } | Op::Dest { .. } => {
                    self.unsupported = true;
                }
            }
        }
        let mut out = Operators {
            text: &mut stream.text,
            scratch,
        };
        for _ in 0..depth {
            out.emit(format_args!("Q\n"))?;
        }
        Ok(())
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
            let index = self.alpha(stroke, f32::from(color.a) / 255.0);
            let name = self.resources[index].name(index);
            resources.insert(index);
            out.emit(format_args!("q\n/{name} gs\n"))?;
        }
        let [r, g, b] = [color.r, color.g, color.b].map(|channel| f32::from(channel) / 255.0);
        let operator = if stroke { "RG" } else { "rg" };
        out.emit(format_args!("{r} {g} {b} {operator}\n"))
    }

    fn alpha(&mut self, stroke: bool, value: f32) -> usize {
        *self
            .alpha_indices
            .entry((stroke, value.to_bits()))
            .or_insert_with(|| {
                let index = self.resources.len();
                self.resources.push(Resource::Alpha { stroke, value });
                index
            })
    }
}
