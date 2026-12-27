use std::borrow::Cow;
use std::collections::{HashMap, HashSet};

use betteroffice_pptx::{
    DisplayTextParagraph, Error, ExportRun, ExportRunKind, ExportShape, PositionedTextLine,
    PptxAnchor, PptxExportOptions, Primitive, RenderedPng, RenderedSlide, ShapeKind, ShapeSnapshot,
    ShapeTarget, SlideSnapshot, Transform,
};

use super::{Anchor, PptxAgentPresentation};
use crate::check::{
    CheckRequest, CheckResult, Findings, Problem, ProblemKind, Severity, State, attribute, pt, tags,
};
use crate::{DocumentToolError, Rect, Result};

/// A picture is decoded in full at any scale, so a tiny slide shows whether it can be drawn.
const SKETCH_SCALE: f32 = 0.05;
/// Click actions that need no target in the file.
const TARGETLESS: [&str; 6] = [
    "hlinkshowjump",
    "customshow",
    "noaction",
    "macro",
    "media",
    "ole",
];
/// The upper limits of a structured export.
const MAX_BLOCKS: u32 = 1_000_000;
const MAX_BYTES: u32 = 67_108_864;

impl PptxAgentPresentation {
    /// Lists what looks wrong on the slides: text that does not fit its box or was shrunk below
    /// [`min_font_pt`](crate::CheckOptions::min_font_pt), shapes that reach off the slide or over
    /// the title, pictures and objects that cannot be drawn, links on text to slides that are
    /// gone, substituted fonts, and, against an earlier check, a changed number of slides.
    pub fn check(&self, request: &CheckRequest<Anchor>) -> Result<CheckResult<Anchor>> {
        let mut found = Findings::new(request)?;
        let deck = self.presentation.snapshot()?;
        let selected = selected(&deck.slides, request.anchors.as_deref())?;
        let mut slides = Vec::new();
        for (index, slide) in deck.slides.iter().enumerate() {
            let wanted = match &selected {
                Some(selected) => match selected.get(slide.id.as_str()) {
                    Some(shapes) => Some(shapes),
                    None => continue,
                },
                None => None,
            };
            let mut own = HashSet::new();
            collect(&slide.shapes, &mut own);
            let mut pictures = HashMap::<_, Vec<_>>::new();
            let mut pending: Vec<_> = slide.shapes.iter().collect();
            while let Some(shape) = pending.pop() {
                pending.extend(&shape.children);
                if shape.kind == ShapeKind::Picture {
                    let ids = pictures.entry(shape.source_id).or_default();
                    ids.push(shape.id.as_str());
                }
            }
            let mut state = State::new();
            state.add(&(&slide.id, &slide.shapes, &slide.layout));
            let slide = Slide {
                id: &slide.id,
                page: index as u32 + 1,
                own,
                pictures,
                wanted,
                state,
            };
            let checked = self.presentation.with_rendered_slide(
                index,
                |rendered, paint| -> std::result::Result<(), Error> {
                    slide.text(rendered, request, &mut found);
                    slide.places(rendered, request, &mut found);
                    slide.pictures(rendered, paint, &|asset| self.media(asset), &mut found);
                    slide.fonts(rendered, &mut found);
                    Ok(())
                },
            );
            if let Err(error) = checked {
                found.incomplete(format!("Slide {} was not checked: {error}", slide.page));
            }
            slides.push((index, slide));
        }
        self.links(&deck.slides, &slides, &mut found)?;
        let version = self.presentation.version().as_str().to_owned();
        Ok(found.finish(version, Some(deck.slides.len() as u32)))
    }

    fn media(&self, asset: &str) -> Option<Cow<'_, [u8]>> {
        let mut media = self.presentation.media().iter();
        match media.find(|part| part.part_path == asset) {
            Some(part) => Some(Cow::Borrowed(&part.bytes)),
            None => self.presentation.media_bytes(asset).ok().map(Cow::Owned),
        }
    }

    fn links(
        &self,
        deck: &[SlideSnapshot],
        slides: &[(usize, Slide<'_>)],
        found: &mut Findings<'_, Anchor>,
    ) -> Result<()> {
        let current: HashSet<_> = deck
            .iter()
            .filter_map(|slide| slide.source_part_path.as_deref())
            .collect();
        let package = self.presentation.package();
        let relationships = &package.relationships;
        for (index, slide) in slides {
            let Some(part) = deck[*index].source_part_path.as_deref() else {
                continue;
            };
            let xml = String::from_utf8_lossy(package.part_bytes(part).unwrap_or_default());
            let lost = tags(&xml, "hlinkClick").any(|link| {
                let id = attribute(link, "id").unwrap_or_default();
                let mut known = relationships.get(part).into_iter().flatten();
                let action = attribute(link, "action").unwrap_or_default();
                let own = |it: &&str| action.contains(*it);
                let needed = !action.is_empty() && !TARGETLESS.iter().any(own);
                (needed || !id.is_empty()) && !known.any(|it| it.id == id)
            });
            if lost {
                let slide = format!("slide {}", slide.page);
                found.skip("links whose target is missing from the file", slide);
            }
        }
        let lost = |part: Option<&str>| -> HashSet<&str> {
            part.and_then(|part| relationships.get(part))
                .into_iter()
                .flatten()
                .filter(|relationship| relationship.has_type("/slide"))
                .map(|relationship| {
                    let resolved = relationship.resolved_target.as_deref();
                    resolved.unwrap_or(&relationship.target)
                })
                .filter(|target| !current.contains(target))
                .collect()
        };
        let gone: Vec<_> = slides
            .iter()
            .map(|(index, _)| lost(deck[*index].source_part_path.as_deref()))
            .collect();
        if slides.iter().all(|(_, slide)| slide.wanted.is_none()) {
            for part in relationships.keys() {
                let shared = part.contains("/slideLayouts/") || part.contains("/slideMasters/");
                if shared && !lost(Some(part)).is_empty() {
                    found.skip("links on slide layouts to deleted slides", part.clone());
                }
            }
        }
        if gone.iter().all(HashSet::is_empty) {
            return Ok(());
        }
        let content = self
            .presentation
            .export_structured(&PptxExportOptions {
                include_hidden_slides: Some(true),
                include_notes: Some(false),
                include_comments: Some(false),
                include_formatting: Some(true),
                max_blocks: Some(MAX_BLOCKS),
                max_bytes: Some(MAX_BYTES),
                ..PptxExportOptions::default()
            })?
            .map_err(|refusal| Error::from(refusal.failure))?
            .content;
        if content.truncated {
            found.incomplete("The presentation is too large to check all its links.");
        }
        for ((index, slide), gone) in slides.iter().zip(&gone) {
            let export = content.slides.iter().find(|it| it.index as usize == *index);
            let mut unnamed = gone.clone();
            let mut pending: Vec<&ExportShape> =
                export.into_iter().flat_map(|it| &it.shapes).collect();
            while let Some(shape) = pending.pop() {
                pending.extend(&shape.children);
                let PptxAnchor::Shape { shape_id, .. } = &shape.anchor else {
                    continue;
                };
                for run in runs(shape) {
                    let link = run.link.as_ref().filter(|link| !link.external);
                    if let Some(link) = link
                        && gone.contains(link.href.as_str())
                    {
                        if slide.covers(shape_id) {
                            unnamed.remove(link.href.as_str());
                        }
                        let text = match &run.content {
                            ExportRunKind::Text { text, .. }
                            | ExportRunKind::Field { text, .. } => text,
                            _ => "",
                        };
                        let detail = format!("the link on {text:?} leads to a slide that is gone");
                        let problem =
                            Problem::new(ProblemKind::BrokenLink, Severity::Warning, detail);
                        slide.report(found, shape_id, problem);
                    }
                }
            }
            if !unnamed.is_empty() {
                found.warn(format!(
                    "Not checked: slide {} still points to a deleted slide, perhaps from a click \
                     on a shape or picture.",
                    slide.page
                ));
            }
        }
        Ok(())
    }
}

fn runs(shape: &ExportShape) -> impl Iterator<Item = &ExportRun> {
    let cells = shape.table.iter().flat_map(|table| &table.rows);
    let cells = cells.flat_map(|row| &row.cells);
    let stories = cells.filter_map(|cell| cell.story.as_ref());
    let stories = shape.stories.iter().chain(stories);
    stories.flat_map(|story| {
        story
            .paragraphs
            .iter()
            .flat_map(|paragraph| &paragraph.runs)
    })
}

fn collect<'a>(shapes: &'a [ShapeSnapshot], ids: &mut HashSet<&'a str>) {
    for shape in shapes {
        ids.insert(&shape.id);
        collect(&shape.children, ids);
    }
}

/// The shapes that `anchors` name, by slide; a group stands for its members too.
fn selected<'a>(
    slides: &'a [SlideSnapshot],
    anchors: Option<&[Anchor]>,
) -> Result<Option<HashMap<&'a str, HashSet<&'a str>>>> {
    let Some(anchors) = anchors else {
        return Ok(None);
    };
    let mut selected = HashMap::<_, HashSet<_>>::new();
    for anchor in anchors {
        let (slide_id, shape_id) = match anchor {
            Anchor::Shape(target) => (&target.slide_id, &target.shape_id),
            Anchor::Text(range) => (&range.slide_id, &range.shape_id),
        };
        let slide = slides.iter().find(|slide| slide.id == *slide_id);
        let slide = slide.ok_or_else(|| {
            DocumentToolError::new("UNKNOWN_SLIDE", format!("slide {slide_id} does not exist"))
        })?;
        let mut pending: Vec<_> = slide.shapes.iter().collect();
        let shape = loop {
            match pending.pop() {
                Some(shape) if shape.id == *shape_id => break shape,
                Some(shape) => pending.extend(&shape.children),
                None => {
                    return Err(DocumentToolError::new(
                        "UNKNOWN_SHAPE",
                        format!("shape {shape_id} does not exist on slide {slide_id}"),
                    ));
                }
            }
        };
        let shapes = selected.entry(slide.id.as_str()).or_default();
        collect(std::slice::from_ref(shape), shapes);
    }
    Ok(Some(selected))
}

struct Slide<'a> {
    id: &'a str,
    page: u32,
    /// The slide's own shapes; the others are its layout's.
    own: HashSet<&'a str>,
    /// The slide's own pictures by the ids in the file.
    pictures: HashMap<u32, Vec<&'a str>>,
    wanted: Option<&'a HashSet<&'a str>>,
    state: State,
}

impl Slide<'_> {
    fn covers(&self, shape_id: &str) -> bool {
        match self.wanted {
            Some(wanted) => wanted.contains(shape_id),
            None => self.own.contains(shape_id),
        }
    }

    fn report(&self, found: &mut Findings<'_, Anchor>, shape_id: &str, problem: Problem<Anchor>) {
        if self.covers(shape_id) {
            let anchor = Anchor::Shape(ShapeTarget {
                slide_id: self.id.to_owned(),
                shape_id: shape_id.to_owned(),
            });
            found.push(problem.page(self.page).at(shape_id, anchor), self.state);
        } else if self.wanted.is_none() {
            let slide = format!("slide {}", self.page);
            found.skip(
                "what looks wrong in SmartArt and in shapes of the slide layouts",
                slide,
            );
        }
    }

    fn text(
        &self,
        rendered: &RenderedSlide,
        request: &CheckRequest<Anchor>,
        found: &mut Findings<'_, Anchor>,
    ) {
        for primitive in &rendered.display_list.primitives {
            self.cells(primitive, request.options.tolerance_px(), found);
            let Primitive::TextBox {
                shape_id: Some(id),
                story_id,
                x,
                y,
                w,
                h,
                paragraphs,
                lines,
                ..
            } = primitive
            else {
                continue;
            };
            let Some((_, frame)) = painted(primitive) else {
                continue;
            };
            let fit = story_id.as_deref();
            let Some([needed, room, scale]) = fit.and_then(|story| rendered.text_fit(story)) else {
                if self.covers(id) {
                    found.skip(
                        "whether some text fits its box",
                        format!("slide {}", self.page),
                    );
                }
                continue;
            };
            let sizes = visible(paragraphs).map(|run| f64::from(run.font_size_pt));
            let smallest = sizes.fold(f64::INFINITY, f64::min);
            if scale < 1.0 && smallest < request.options.min_font_pt {
                let detail = format!("the text was shrunk to {smallest:.0} pt to fit its box");
                let kind = ProblemKind::TextShrunkBelow;
                let problem = Problem::new(kind, Severity::Warning, detail);
                self.report(found, id, problem.bounds(frame));
            }
            // Text that only uses up the margins of its box still looks right.
            let [beside, below] = past([*x, *y, *w, *h], lines);
            let tolerance = request.options.tolerance_px();
            let detail = if below > tolerance {
                format!(
                    "the text needs {} of height, its box leaves {}",
                    pt(needed.into()),
                    pt(room.into())
                )
            } else if beside > tolerance {
                format!("the text reaches {} past the side of its box", pt(beside))
            } else {
                continue;
            };
            let problem = Problem::new(ProblemKind::TextOverflow, Severity::Warning, detail);
            self.report(found, id, problem.bounds(frame));
        }
    }

    /// The text of a table's cells.
    fn cells(&self, primitive: &Primitive, tolerance: f64, found: &mut Findings<'_, Anchor>) {
        let Primitive::Table {
            primitives,
            transform,
            grid: Some(grid),
            ..
        } = primitive
        else {
            return;
        };
        let Some((id, table)) = painted(primitive) else {
            return;
        };
        for cell in &grid.cells {
            let [first, end] = cell.primitives.map(|at| at as usize);
            for text in &primitives[first..end] {
                let Primitive::TextBox {
                    x, y, w, h, lines, ..
                } = text
                else {
                    continue;
                };
                let [beside, below] = past([*x, *y, *w, *h], lines);
                if beside.max(below) <= tolerance {
                    continue;
                }
                let detail = format!(
                    "the text in row {}, column {} of the table reaches {} past its cell",
                    cell.row + 1,
                    cell.column + 1,
                    pt(beside.max(below))
                );
                let problem = Problem::new(ProblemKind::TextOverflow, Severity::Warning, detail);
                let own = painted(text).filter(|_| transform.is_identity());
                self.report(found, id, problem.bounds(own.map_or(table, |it| it.1)));
            }
        }
    }

    /// The shapes a primitive belongs to and their frames. A picture that is drawn as shapes does
    /// not say so there, only by its id in the file; one of the layout gets no name.
    fn placed<'s>(
        &'s self,
        rendered: &RenderedSlide,
        primitive: &'s Primitive,
    ) -> Vec<(&'s str, Rect)> {
        if let Some(shape) = painted(primitive) {
            return vec![shape];
        }
        let Primitive::Shape {
            shape_id: None,
            clip: Some(_),
            object_id,
            x,
            y,
            w,
            h,
            transform,
            ..
        } = primitive
        else {
            return Vec::new();
        };
        let frame = turned([*x, *y, *w, *h], transform);
        let ids = self.pictures.get(object_id).into_iter().flatten();
        let own = ids.filter(|id| {
            rendered.shape_bounds(id).is_some_and(|[x, y, w, h]| {
                let sides = [
                    f64::from(x) - frame.x,
                    f64::from(y) - frame.y,
                    f64::from(w) - frame.width,
                    f64::from(h) - frame.height,
                ];
                sides.iter().all(|side| side.abs() < 0.5)
            })
        });
        let own: Vec<_> = own.map(|id| (*id, frame)).collect();
        if own.is_empty() {
            return vec![("", frame)];
        }
        own
    }

    fn places(
        &self,
        rendered: &RenderedSlide,
        request: &CheckRequest<Anchor>,
        found: &mut Findings<'_, Anchor>,
    ) {
        let list = &rendered.display_list;
        let (width, height) = (f64::from(list.width), f64::from(list.height));
        let tolerance = request.options.tolerance_px();
        let title = list.title_shape.as_deref().and_then(|title| {
            let position = list.primitives.iter().position(|primitive| {
                matches!(primitive, Primitive::TextBox { .. })
                    && painted(primitive).is_some_and(|(id, _)| id == title)
            })?;
            let primitive = &list.primitives[position];
            let (_, frame) = painted(primitive)?;
            Some((title, position, ink(rendered, primitive, frame)))
        });
        let placed = list.primitives.iter().enumerate();
        let placed = placed.flat_map(|(position, primitive)| {
            let shapes = self.placed(rendered, primitive).into_iter();
            shapes.map(move |(id, frame)| (position, primitive, id, frame))
        });
        for (position, primitive, id, frame) in placed {
            let past = (-frame.x)
                .max(-frame.y)
                .max(frame.x + frame.width - width)
                .max(frame.y + frame.height - height);
            if past > tolerance {
                let detail = format!("the shape reaches {} off the slide", pt(past));
                let problem = Problem::new(ProblemKind::ShapeOffSlide, Severity::Warning, detail);
                self.report(found, id, problem.bounds(frame));
            }
            let Some((title, title_position, title_ink)) = &title else {
                continue;
            };
            // What lies under the title is its background.
            let text = matches!(primitive, Primitive::TextBox { .. });
            if id == *title || !text && position < *title_position {
                continue;
            }
            let least = (request.options.title_overlap_pt / 0.75).max(f64::EPSILON);
            let ink = ink(rendered, primitive, frame);
            let covered = title_ink.iter().any(|line| {
                ink.iter().any(|other| {
                    let across =
                        (line.x + line.width).min(other.x + other.width) - line.x.max(other.x);
                    let down =
                        (line.y + line.height).min(other.y + other.height) - line.y.max(other.y);
                    across >= least && down >= least
                })
            });
            // A shape without a fill hides only what its outline crosses.
            if let Primitive::Shape {
                fill: None,
                geometry,
                transform,
                stroke,
                ..
            } = primitive
            {
                let line = stroke.as_ref().map_or(0.0, |it| f64::from(it.width) / 2.0);
                let inside = title_ink.iter().all(|text| {
                    text.x >= frame.x + line
                        && text.y >= frame.y + line
                        && text.x + text.width <= frame.x + frame.width - line
                        && text.y + text.height <= frame.y + frame.height - line
                });
                let clear = inside && geometry == "rect" && transform.is_identity();
                if covered && !clear && (self.wanted.is_none() || self.covers(id)) {
                    let slide = format!("slide {}", self.page);
                    found.skip("whether outlines without a fill cross the title", slide);
                }
            } else if covered {
                let detail = "the shape lies over the text of the title";
                let problem = Problem::new(ProblemKind::OverlapsTitle, Severity::Warning, detail);
                self.report(found, id, problem.bounds(frame));
            }
        }
    }

    fn pictures<'m>(
        &self,
        rendered: &RenderedSlide,
        paint: &dyn Fn(f32) -> betteroffice_pptx::Result<RenderedPng>,
        media: &dyn Fn(&str) -> Option<Cow<'m, [u8]>>,
        found: &mut Findings<'_, Anchor>,
    ) {
        let undrawn =
            |detail: String| Problem::new(ProblemKind::PictureNotDrawn, Severity::Error, detail);
        let mut missing = 0;
        let mut present = Vec::new();
        let mut data = self.state;
        let mut primitives = Vec::new();
        let list = &rendered.display_list;
        let slide = [f64::from(list.width), f64::from(list.height)];
        flat(&list.primitives, None, slide, &mut primitives);
        for (primitive, shape) in primitives {
            let shape = shape.filter(|(id, _)| self.own.contains(id));
            let asset_id = match primitive {
                Primitive::Image { asset_id, .. } => asset_id,
                Primitive::Placeholder { .. } => {
                    self.picture(found, shape, undrawn("the object cannot be drawn".into()));
                    continue;
                }
                _ => continue,
            };
            if let Some(bytes) = asset_id.as_deref().and_then(media) {
                data.add(&bytes.len());
                data.add_bytes(&bytes);
                present.push(shape);
                continue;
            }
            missing += 1;
            let problem = undrawn("the file has no data for the picture".into());
            self.picture(found, shape, problem);
        }
        let covered = present.iter().filter(|shape| match shape {
            Some((id, _)) => self.covers(id),
            None => self.wanted.is_none(),
        });
        let covered = covered.count();
        if covered == 0 {
            return;
        }
        let failed = match paint(SKETCH_SCALE) {
            Ok(sketch) => sketch.skipped_images.saturating_sub(missing),
            Err(error) => {
                return found.incomplete(format!(
                    "The pictures on slide {} were not checked: {error}",
                    self.page
                ));
            }
        };
        if failed == present.len() {
            for shape in present {
                let problem = undrawn("the picture's data cannot be drawn".into());
                self.picture(found, shape, problem);
            }
        } else if failed > 0 && self.wanted.is_some() && covered < present.len() {
            let slide = format!("slide {}", self.page);
            found.skip("which pictures of a slide cannot be drawn", slide);
        } else if failed > 0 {
            // Which ones is not known, so new data can mean another one.
            let detail = format!("pictures on the slide whose data cannot be drawn: {failed}");
            found.push(undrawn(detail).page(self.page), data);
        }
    }

    /// Stand-in fonts. The painter names one shape for each, though others can use it too.
    fn fonts(&self, rendered: &RenderedSlide, found: &mut Findings<'_, Anchor>) {
        for font in &rendered.font_substitutions {
            if self.wanted.is_none() || self.covers(&font.shape_id) {
                found.font(
                    &font.requested_family,
                    &font.selected_family,
                    Some(self.page),
                );
            } else {
                let slide = format!("slide {}", self.page);
                found.skip("which text of a slide is drawn with a stand-in font", slide);
            }
        }
    }

    /// Reports a picture at its shape, or one of the layout or background at its slide.
    fn picture(
        &self,
        found: &mut Findings<'_, Anchor>,
        shape: Option<(&str, Rect)>,
        problem: Problem<Anchor>,
    ) {
        match shape {
            Some((id, frame)) => self.report(found, id, problem.bounds(frame)),
            None if self.wanted.is_none() => found.push(problem.page(self.page), self.state),
            None => {}
        }
    }
}

/// All primitives with their shapes; what a table or chart holds counts as the table or chart,
/// and is left out where that is off the slide, as the painter does.
fn flat<'a>(
    primitives: &'a [Primitive],
    outer: Option<(&'a str, Rect)>,
    slide: [f64; 2],
    out: &mut Vec<(&'a Primitive, Option<(&'a str, Rect)>)>,
) {
    for primitive in primitives {
        let shape = outer.or_else(|| painted(primitive));
        match primitive {
            Primitive::Chart { primitives, .. } | Primitive::Table { primitives, .. } => {
                let shown = shape.is_none_or(|(_, frame)| {
                    frame.x < slide[0]
                        && frame.y < slide[1]
                        && frame.x + frame.width > 0.0
                        && frame.y + frame.height > 0.0
                });
                if shown {
                    flat(primitives, shape, slide, out);
                }
            }
            _ => out.push((primitive, shape)),
        }
    }
}

/// How far text reaches past the sides of its box, and past its top or bottom.
fn past(frame: [f32; 4], lines: &[PositionedTextLine]) -> [f64; 2] {
    let [x, y, w, h] = frame;
    let (mut beside, mut below) = (0.0_f32, 0.0_f32);
    for line in lines {
        for run in &line.runs {
            if !run.text.trim().is_empty() {
                beside = beside.max(x - run.x).max(run.x + run.width - x - w);
                below = below.max(y - line.y).max(line.y + line.height - y - h);
            }
        }
    }
    [beside.into(), below.into()]
}

fn visible(
    paragraphs: &[DisplayTextParagraph],
) -> impl Iterator<Item = &betteroffice_pptx::DisplayTextRun> {
    let runs = paragraphs.iter().flat_map(|paragraph| &paragraph.runs);
    runs.filter(|run| !run.text.trim().is_empty())
}

/// The shape a primitive belongs to and the frame it fills, unless nothing of it is visible.
fn painted(primitive: &Primitive) -> Option<(&str, Rect)> {
    let (id, frame, transform) = match primitive {
        Primitive::Shape {
            fill: None,
            stroke: None,
            shadow: None,
            ..
        } => return None,
        Primitive::TextBox { paragraphs, .. } if visible(paragraphs).next().is_none() => {
            return None;
        }
        Primitive::Shape {
            shape_id,
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::TextBox {
            shape_id,
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Image {
            shape_id,
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Chart {
            shape_id,
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Table {
            shape_id,
            x,
            y,
            w,
            h,
            transform,
            ..
        }
        | Primitive::Placeholder {
            shape_id,
            x,
            y,
            w,
            h,
            transform,
            ..
        } => (shape_id.as_deref()?, [*x, *y, *w, *h], transform),
    };
    Some((id, turned(frame, transform)))
}

fn turned(frame: [f32; 4], transform: &Transform) -> Rect {
    let [x, y, w, h] = frame.map(f64::from);
    let (sin, cos) = f64::from(transform.rotation_deg).to_radians().sin_cos();
    let width = w * cos.abs() + h * sin.abs();
    let height = w * sin.abs() + h * cos.abs();
    Rect {
        x: x + (w - width) / 2.0,
        y: y + (h - height) / 2.0,
        width,
        height,
    }
}

/// Where a primitive covers what lies under it: a text box only at its lines.
fn ink(rendered: &RenderedSlide, primitive: &Primitive, frame: Rect) -> Vec<Rect> {
    match primitive {
        Primitive::TextBox {
            story_id: Some(story),
            ..
        } => rendered
            .story_bounds(story, 0, u32::MAX)
            .into_iter()
            .map(|line| turned(line, &Transform::default()))
            .collect(),
        _ => vec![frame],
    }
}
