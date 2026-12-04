use std::collections::{BTreeMap, HashMap};
use std::hash::{Hash, Hasher};

use ooxml_edit::{CheckBaseline, CheckOptions, ProblemKind, Rect, Severity};
use pptx_edit::ShapeSnapshot;
use pptx_edit::paragraph::{common_ends, source_paragraph};
use pptx_edit::structured::PptxAnchor;
use pptx_parse::ShapeNode;
use pptx_render::{Primitive, RenderedSlide, Transform};

use crate::{CheckScope, Presentation, Problem, Result};

const PX_TO_PT: f32 = 0.75;
const DEFAULT_VERTICAL_INSET_PT: f32 = 3.6;

#[derive(Clone, Copy)]
struct Bounds {
    x: f32,
    y: f32,
    w: f32,
    h: f32,
}

impl Bounds {
    fn union(self, other: Self) -> Self {
        let x = self.x.min(other.x);
        let y = self.y.min(other.y);
        Self {
            x,
            y,
            w: (self.x + self.w).max(other.x + other.w) - x,
            h: (self.y + self.h).max(other.y + other.h) - y,
        }
    }

    fn painted(x: f32, y: f32, w: f32, h: f32, transform: &Transform) -> Self {
        let turn = transform.rotation_deg.to_radians();
        if turn == 0.0 || !turn.is_finite() {
            return Self { x, y, w, h };
        }
        let (sin, cos) = (turn.sin().abs(), turn.cos().abs());
        let (width, height) = (w * cos + h * sin, w * sin + h * cos);
        Self {
            x: x + w / 2.0 - width / 2.0,
            y: y + h / 2.0 - height / 2.0,
            w: width,
            h: height,
        }
    }

    fn rect(self) -> Rect {
        Rect {
            x: self.x * PX_TO_PT,
            y: self.y * PX_TO_PT,
            w: self.w * PX_TO_PT,
            h: self.h * PX_TO_PT,
        }
    }
}

fn slide_of(anchor: &PptxAnchor) -> String {
    match anchor {
        PptxAnchor::Slide { slide_id }
        | PptxAnchor::Shape { slide_id, .. }
        | PptxAnchor::Notes { slide_id, .. }
        | PptxAnchor::Comment { slide_id, .. } => slide_id.clone(),
        PptxAnchor::Range(range) => range.slide_id.clone(),
        PptxAnchor::SourcePart { part, .. } => part.clone(),
    }
}

/// Whether a problem at `problem` lies in what `anchor` names.
fn selects(anchor: &PptxAnchor, problem: &PptxAnchor) -> bool {
    match (anchor, problem) {
        (
            PptxAnchor::Shape { shape_id, .. },
            PptxAnchor::Shape {
                shape_id: found, ..
            },
        ) => anchor_slide(anchor) == anchor_slide(problem) && shape_id == found,
        (
            PptxAnchor::Range(range),
            PptxAnchor::Shape {
                shape_id: found, ..
            },
        ) => range.slide_id == slide_of(problem) && range.shape_id == *found,
        _ => slide_of(anchor) == slide_of(problem),
    }
}

fn anchor_slide(anchor: &PptxAnchor) -> String {
    slide_of(anchor)
}

impl Presentation {
    /// Layout problems the renderer already knows: text that overflows its box or was shrunk
    /// below [`CheckOptions::min_font_pt`], shapes off the slide or over the title, substituted
    /// fonts, pictures without media and links to slides that do not exist. Read-only.
    ///
    /// `ChangedSince` compares against the problems a `check` of the same handle recorded at that
    /// version; call `check(CheckScope::All)` before editing. Unknown versions are refused with
    /// [`CheckError::UnknownVersion`](crate::CheckError).
    pub fn check(&self, scope: CheckScope) -> Result<Vec<Problem>> {
        self.check_with(scope, &CheckOptions::default())
    }

    pub fn check_with(&self, scope: CheckScope, options: &CheckOptions) -> Result<Vec<Problem>> {
        let version = self.version();
        let baseline = match &scope {
            CheckScope::ChangedSince(since) => Some(self.check_history.get(since)?),
            _ => None,
        };
        let slide_ids = self.slide_ids()?;
        let wanted: Option<Vec<usize>> = match &scope {
            CheckScope::Anchors(anchors) => Some(
                slide_ids
                    .iter()
                    .enumerate()
                    .filter(|(_, id)| anchors.iter().any(|anchor| slide_of(anchor) == **id))
                    .map(|(index, _)| index)
                    .collect(),
            ),
            _ => None,
        };
        let mut problems = Vec::new();
        let mut units = BTreeMap::new();
        for (index, slide_id) in slide_ids.iter().enumerate() {
            if wanted
                .as_ref()
                .is_some_and(|wanted| !wanted.contains(&index))
            {
                continue;
            }
            let rendered = self.render_slide(index)?;
            let mut hasher = std::collections::hash_map::DefaultHasher::new();
            format!("{:?}", rendered.display_list).hash(&mut hasher);
            units.insert(slide_id.clone(), hasher.finish());
            slide_problems(
                slide_id,
                index as u32 + 1,
                &rendered,
                options,
                &|asset| self.media_missing(asset),
                &mut problems,
            );
        }
        self.broken_links(&slide_ids, wanted.as_deref(), &mut problems)?;
        if let CheckScope::Anchors(anchors) = &scope {
            problems.retain(|problem| {
                anchors
                    .iter()
                    .any(|anchor| selects(anchor, &problem.anchor))
            });
        }
        match baseline {
            Some(baseline) => Ok(ooxml_edit::changed_since(
                &problems, &units, &baseline, slide_of,
            )),
            None => {
                if matches!(scope, CheckScope::All) {
                    self.check_history.record(CheckBaseline {
                        version,
                        problems: problems.clone(),
                        units,
                        pages: None,
                    });
                }
                Ok(problems)
            }
        }
    }
}

impl Presentation {
    fn media_missing(&self, asset: &str) -> bool {
        !self.media().iter().any(|part| part.part_path == asset) && self.media_bytes(asset).is_err()
    }

    /// Slide jumps whose relationship names a part no current slide has.
    fn broken_links(
        &self,
        slide_ids: &[String],
        wanted: Option<&[usize]>,
        out: &mut Vec<Problem>,
    ) -> Result<()> {
        let snapshot = self.snapshot()?;
        let current: Vec<&str> = snapshot
            .slides
            .iter()
            .filter_map(|slide| slide.source_part_path.as_deref())
            .collect();
        let package = self.package();
        for (index, slide) in snapshot.slides.iter().enumerate() {
            if wanted.is_some_and(|wanted| !wanted.contains(&index)) {
                continue;
            }
            let Some(model) = slide
                .source_part_path
                .as_deref()
                .and_then(|part| package.slides.iter().find(|model| model.part_path == part))
            else {
                continue;
            };
            let relationships = package.relationships.get(&model.part_path);
            let mut source: HashMap<u32, &pptx_parse::Shape> = HashMap::new();
            let mut nodes: Vec<&ShapeNode> = model.shapes.iter().collect();
            while let Some(node) = nodes.pop() {
                match node {
                    ShapeNode::Group(group) => nodes.extend(group.children.iter()),
                    ShapeNode::Shape(shape) => {
                        source.insert(shape.base.id, shape);
                    }
                    _ => {}
                }
            }
            let mut live: Vec<&ShapeSnapshot> = slide.shapes.iter().collect();
            while let Some(candidate) = live.pop() {
                live.extend(candidate.children.iter());
                let Some(text) = source
                    .get(&candidate.source_id)
                    .and_then(|shape| shape.text.as_ref())
                else {
                    continue;
                };
                let broken = candidate
                    .text_stories
                    .iter()
                    .flat_map(|story| live_runs(text, story))
                    .filter(|run| {
                        run.properties.hyperlink_action.as_deref()
                            == Some("ppaction://hlinksldjump")
                    })
                    .filter_map(|run| run.properties.hyperlink_relationship_id.as_deref())
                    .any(|id| {
                        relationships
                            .and_then(|all| all.iter().find(|found| found.id == id))
                            .and_then(|found| found.resolved_target.as_deref())
                            .is_none_or(|target| !current.contains(&target))
                    });
                if broken {
                    out.push(
                        Problem::new(
                            ProblemKind::BrokenLink,
                            PptxAnchor::Shape {
                                slide_id: slide_ids[index].clone(),
                                shape_id: candidate.id.clone(),
                            },
                            Severity::Warning,
                            "a link jumps to a slide the deck does not have",
                        )
                        .page(index as u32 + 1),
                    );
                }
            }
        }
        Ok(())
    }
}

/// Source runs of `body` that a save of `story` may still write, erring towards keeping them.
fn live_runs<'a>(
    body: &'a pptx_parse::TextBody,
    story: &pptx_edit::StorySnapshot,
) -> Vec<&'a pptx_parse::TextRun> {
    let mut kept = Vec::new();
    for paragraph in &story.paragraphs {
        let own = source_paragraph(body, &story.id, &paragraph.id);
        let sources: Vec<&pptx_parse::TextParagraph> = if paragraph.source_paragraphs.len() > 1
            || (own.is_none() && !paragraph.source_paragraphs.is_empty())
        {
            paragraph
                .source_paragraphs
                .iter()
                .filter_map(|joined| source_paragraph(body, &story.id, &joined.id))
                .collect()
        } else {
            own.into_iter().collect()
        };
        let runs: Vec<&pptx_parse::TextRun> =
            sources.iter().flat_map(|source| &source.runs).collect();
        let seeded: String = runs.iter().map(|run| run.text.as_str()).collect();
        let live: String = paragraph.runs.iter().map(|run| run.text.as_str()).collect();
        let (prefix, suffix) = common_ends(&seeded, &live);
        let tail = seeded.len() - suffix;
        let rewritten = live.len() - suffix > prefix;
        let mut start = 0;
        for run in runs {
            let end = start + run.text.len();
            let in_ends = if start == end {
                start <= prefix || start >= tail
            } else {
                start < prefix || end > tail
            };
            if rewritten || in_ends {
                kept.push(run);
            }
            start = end;
        }
    }
    kept
}

fn slide_problems(
    slide_id: &str,
    page: u32,
    rendered: &RenderedSlide,
    options: &CheckOptions,
    media_missing: &dyn Fn(&str) -> bool,
    out: &mut Vec<Problem>,
) {
    let list = &rendered.display_list;
    let shape = |shape_id: &str| PptxAnchor::Shape {
        slide_id: slide_id.to_owned(),
        shape_id: shape_id.to_owned(),
    };
    let tolerance = options.bounds_tolerance_pt / PX_TO_PT;
    let mut bounds: HashMap<&str, Bounds> = HashMap::new();
    let mut order: Vec<&str> = Vec::new();
    let mut seen: Vec<(&str, Layer)> = Vec::new();

    for primitive in &list.primitives {
        match primitive {
            Primitive::TextBox {
                shape_id: Some(id),
                story_id,
                x,
                y,
                w,
                h,
                lines,
                overflow,
                paragraphs,
                transform,
                ..
            } => {
                let this = Bounds::painted(*x, *y, *w, *h, transform);
                add_bounds(&mut bounds, &mut order, id, this);
                if lines.is_empty() {
                    continue;
                }
                seen.push((id, Layer::Text));
                if *overflow {
                    let top = lines.iter().map(|line| line.y).fold(f32::MAX, f32::min);
                    let bottom = lines
                        .iter()
                        .map(|line| line.y + line.height)
                        .fold(f32::MIN, f32::max);
                    let needs_pt = (bottom - top) * PX_TO_PT + 2.0 * DEFAULT_VERTICAL_INSET_PT;
                    let box_pt = h * PX_TO_PT;
                    let detail = if needs_pt > box_pt {
                        format!("text needs {needs_pt:.0} pt, box is {box_pt:.0} pt")
                    } else {
                        format!("text is wider than its {:.0} pt box", w * PX_TO_PT)
                    };
                    out.push(
                        Problem::new(
                            ProblemKind::TextOverflow,
                            shape(id),
                            Severity::Warning,
                            detail,
                        )
                        .page(page)
                        .bounds(this.rect()),
                    );
                }
                let scale = story_id
                    .as_deref()
                    .and_then(|story| rendered.text_font_scale(story));
                if scale.is_some_and(|scale| scale < 1.0) {
                    let smallest = paragraphs
                        .iter()
                        .flat_map(|paragraph| &paragraph.runs)
                        .filter(|run| !run.text.trim().is_empty())
                        .map(|run| run.font_size_pt)
                        .fold(f32::MAX, f32::min);
                    if smallest < options.min_font_pt {
                        out.push(
                            Problem::new(
                                ProblemKind::TextShrunkBelow {
                                    min_pt: options.min_font_pt,
                                },
                                shape(id),
                                Severity::Warning,
                                format!(
                                    "text was scaled down to {smallest:.0} pt, below {:.0} pt",
                                    options.min_font_pt
                                ),
                            )
                            .page(page)
                            .bounds(this.rect()),
                        );
                    }
                }
            }
            Primitive::Shape {
                shape_id: Some(id),
                x,
                y,
                w,
                h,
                fill,
                stroke,
                shadow,
                transform,
                ..
            } => {
                add_bounds(
                    &mut bounds,
                    &mut order,
                    id,
                    Bounds::painted(*x, *y, *w, *h, transform),
                );
                if fill.is_some() || stroke.is_some() || shadow.is_some() {
                    seen.push((id, Layer::Shape));
                }
            }
            Primitive::Image {
                shape_id: Some(id),
                x,
                y,
                w,
                h,
                asset_id,
                transform,
                ..
            } => {
                let this = Bounds::painted(*x, *y, *w, *h, transform);
                add_bounds(&mut bounds, &mut order, id, this);
                seen.push((id, Layer::Shape));
                if asset_id.as_deref().is_none_or(media_missing) {
                    out.push(
                        Problem::new(
                            ProblemKind::PictureNotDrawn,
                            shape(id),
                            Severity::Error,
                            "picture has no image data to draw",
                        )
                        .page(page)
                        .bounds(this.rect()),
                    );
                }
            }
            _ => {}
        }
    }

    for id in &order {
        let this = bounds[id];
        let off = this.x < -tolerance
            || this.y < -tolerance
            || this.x + this.w > list.width + tolerance
            || this.y + this.h > list.height + tolerance;
        if off {
            out.push(
                Problem::new(
                    ProblemKind::ShapeOffSlide,
                    shape(id),
                    Severity::Warning,
                    format!(
                        "shape spans x {:.0} to {:.0} pt, y {:.0} to {:.0} pt on a {:.0} by {:.0} pt slide",
                        this.x * PX_TO_PT,
                        (this.x + this.w) * PX_TO_PT,
                        this.y * PX_TO_PT,
                        (this.y + this.h) * PX_TO_PT,
                        list.width * PX_TO_PT,
                        list.height * PX_TO_PT
                    ),
                )
                .page(page)
                .bounds(this.rect()),
            );
        }
    }

    if let Some(title) = list.title_shape.as_deref()
        && let Some(title_bounds) = bounds.get(title)
    {
        let title_top = seen.iter().rposition(|(id, _)| *id == title).unwrap_or(0);
        let min = options.title_overlap_pt / PX_TO_PT;
        let mut reported: Vec<&str> = Vec::new();
        for (at, (id, layer)) in seen.iter().enumerate() {
            if *id == title || reported.contains(id) {
                continue;
            }
            if *layer == Layer::Shape && at < title_top {
                continue;
            }
            let other = bounds[id];
            let overlap_x = (title_bounds.x + title_bounds.w).min(other.x + other.w)
                - title_bounds.x.max(other.x);
            let overlap_y = (title_bounds.y + title_bounds.h).min(other.y + other.h)
                - title_bounds.y.max(other.y);
            if overlap_x >= min && overlap_y >= min {
                reported.push(id);
                out.push(
                    Problem::new(
                        ProblemKind::OverlapsTitle,
                        shape(id),
                        Severity::Warning,
                        format!(
                            "shape overlaps the title by {:.0} by {:.0} pt",
                            overlap_x * PX_TO_PT,
                            overlap_y * PX_TO_PT
                        ),
                    )
                    .page(page)
                    .bounds(other.rect()),
                );
            }
        }
    }

    for substitution in &rendered.font_substitutions {
        out.push(
            Problem::new(
                ProblemKind::FontSubstituted {
                    requested: substitution.requested_family.clone(),
                    used: substitution.selected_family.clone(),
                },
                shape(&substitution.shape_id),
                Severity::Info,
                format!(
                    "{} is drawn with {}",
                    substitution.requested_family, substitution.selected_family
                ),
            )
            .page(page),
        );
    }
}

#[derive(Clone, Copy, PartialEq)]
enum Layer {
    Text,
    Shape,
}

fn add_bounds<'a>(
    bounds: &mut HashMap<&'a str, Bounds>,
    order: &mut Vec<&'a str>,
    id: &'a str,
    this: Bounds,
) {
    match bounds.get_mut(id) {
        Some(held) => *held = held.union(this),
        None => {
            bounds.insert(id, this);
            order.push(id);
        }
    }
}
