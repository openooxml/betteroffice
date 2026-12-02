use std::collections::{BTreeMap, HashMap};
use std::hash::{Hash, Hasher};

use ooxml_edit::{CheckBaseline, CheckOptions, ProblemKind, Rect, Severity};
use pptx_edit::structured::PptxAnchor;
use pptx_parse::TextAutofit;
use pptx_render::{Primitive, RenderedSlide, TextLinkTarget};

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
        PptxAnchor::Range(range) => range.story_id.clone(),
        PptxAnchor::SourcePart { part, .. } => part.clone(),
    }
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
                slide_ids.len(),
                &rendered,
                options,
                &mut problems,
            );
        }
        if let CheckScope::Anchors(anchors) = &scope {
            problems.retain(|problem| {
                anchors
                    .iter()
                    .any(|anchor| match (anchor, &problem.anchor) {
                        (PptxAnchor::Shape { .. }, PptxAnchor::Shape { .. }) => {
                            anchor == &problem.anchor
                        }
                        _ => slide_of(anchor) == slide_of(&problem.anchor),
                    })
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

fn slide_problems(
    slide_id: &str,
    page: u32,
    slide_count: usize,
    rendered: &RenderedSlide,
    options: &CheckOptions,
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
    let mut texted: Vec<&str> = Vec::new();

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
                ..
            } => {
                let this = Bounds {
                    x: *x,
                    y: *y,
                    w: *w,
                    h: *h,
                };
                add_bounds(&mut bounds, &mut order, id, this);
                if lines.is_empty() {
                    continue;
                }
                texted.push(id);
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
                    .and_then(|story| rendered.text_autofit(story))
                    .and_then(|autofit| match autofit {
                        TextAutofit::Normal { font_scale, .. } => font_scale,
                        _ => None,
                    });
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
                                    "autofit shrank text to {smallest:.0} pt, below {:.0} pt",
                                    options.min_font_pt
                                ),
                            )
                            .page(page)
                            .bounds(this.rect()),
                        );
                    }
                }
                for link in paragraphs.iter().flat_map(|paragraph| &paragraph.links) {
                    if let TextLinkTarget::Slide { index } = &link.target
                        && *index as usize >= slide_count
                    {
                        out.push(
                            Problem::new(
                                ProblemKind::BrokenLink,
                                shape(id),
                                Severity::Warning,
                                format!(
                                    "link points at slide {}, the deck has {slide_count}",
                                    index + 1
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
                ..
            } => add_bounds(
                &mut bounds,
                &mut order,
                id,
                Bounds {
                    x: *x,
                    y: *y,
                    w: *w,
                    h: *h,
                },
            ),
            Primitive::Image {
                shape_id: Some(id),
                x,
                y,
                w,
                h,
                asset_id,
                ..
            } => {
                let this = Bounds {
                    x: *x,
                    y: *y,
                    w: *w,
                    h: *h,
                };
                add_bounds(&mut bounds, &mut order, id, this);
                if asset_id.is_none() {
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
        let min = options.title_overlap_pt / PX_TO_PT;
        for id in &texted {
            if *id == title {
                continue;
            }
            let other = bounds[id];
            let overlap_x = (title_bounds.x + title_bounds.w).min(other.x + other.w)
                - title_bounds.x.max(other.x);
            let overlap_y = (title_bounds.y + title_bounds.h).min(other.y + other.h)
                - title_bounds.y.max(other.y);
            if overlap_x >= min && overlap_y >= min {
                out.push(
                    Problem::new(
                        ProblemKind::OverlapsTitle,
                        shape(id),
                        Severity::Warning,
                        format!(
                            "text box overlaps the title by {:.0} by {:.0} pt",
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
