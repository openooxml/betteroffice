use std::collections::BTreeMap;
use std::hash::{Hash, Hasher};

use docx_edit::structured::{Anchor, Block, BlockKind, ExportOptions, RevisionView};
use docx_layout::display_list::{DisplayPage, DocAttrs, Primitive};
use docx_layout::skipped_effects::Region;
use ooxml_edit::{CheckBaseline, CheckOptions, ProblemKind, Rect, Severity};
use serde_json::Value;

use crate::{CheckScope, Document, Problem, Result};

const PX_TO_PT: f32 = 0.75;
const BODY: &str = "body";

fn unit_of(anchor: &Anchor) -> String {
    match anchor {
        Anchor::Paragraph { para_id, .. } => para_id.clone(),
        Anchor::Table { table_index, .. } => format!("table:{table_index}"),
        Anchor::Control { control_id, .. } => control_id.clone(),
        Anchor::Unlocated { story, .. } => story.clone(),
        Anchor::Range(range) => range.start.para_id.clone(),
        Anchor::SourcePart { part, .. } => part.clone(),
    }
}

fn hash_of(value: impl Hash) -> u64 {
    let mut hasher = std::collections::hash_map::DefaultHasher::new();
    value.hash(&mut hasher);
    hasher.finish()
}

fn bounds_pt(x: f32, y: f32, w: f32, h: f32) -> Rect {
    Rect {
        x: x * PX_TO_PT,
        y: y * PX_TO_PT,
        w: w * PX_TO_PT,
        h: h * PX_TO_PT,
    }
}

type Stories = BTreeMap<String, String>;

fn collect_stories(blocks: &[Block], stories: &mut Stories) {
    for block in blocks {
        match &block.content {
            BlockKind::Paragraph { .. }
            | BlockKind::Heading { .. }
            | BlockKind::ListItem { .. } => {
                if let Anchor::Paragraph { story, para_id } = &block.anchor {
                    stories
                        .entry(para_id.clone())
                        .or_insert_with(|| story.clone());
                }
            }
            BlockKind::Table { table } => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    collect_stories(&cell.blocks, stories);
                }
            }
            BlockKind::ContentControl { blocks, .. } => collect_stories(blocks, stories),
            _ => {}
        }
    }
}

fn paragraph_anchor(attrs: &DocAttrs, stories: &Stories) -> Anchor {
    match &attrs.para_id {
        Some(para_id) => Anchor::Paragraph {
            story: stories
                .get(para_id)
                .cloned()
                .unwrap_or_else(|| BODY.to_owned()),
            para_id: para_id.clone(),
        },
        None => Anchor::Unlocated {
            story: BODY.to_owned(),
            reason: docx_edit::structured::UnlocatedReason::ProvenanceUnavailable,
        },
    }
}

impl Document {
    /// Layout problems of the laid-out pages: tables and images wider than the text area,
    /// pictures and effects the renderer could not draw, and, under `ChangedSince`, a changed
    /// page count. Lays out the current state once per version; the document and its version
    /// stay as they are.
    ///
    /// `ChangedSince` compares against the problems and page count a `check(All)` of this
    /// handle recorded at that version, and reports the problems of tables and paragraphs whose
    /// width changed or whose problems appeared or went away, each marked `preexisting` when
    /// the baseline had it. Unknown versions are refused with
    /// [`CheckError::UnknownVersion`](crate::CheckError). A table is identified by its order
    /// among the body's tables.
    pub fn check(&self, scope: CheckScope) -> Result<Vec<Problem>> {
        self.check_with(scope, &CheckOptions::default())
    }

    pub fn check_with(&self, scope: CheckScope, options: &CheckOptions) -> Result<Vec<Problem>> {
        let baseline = match &scope {
            CheckScope::ChangedSince(since) => Some(self.check_history.get(since)?),
            _ => None,
        };
        let mut stories = Stories::new();
        if let Ok(exported) = self.export_structured(&ExportOptions::new(RevisionView::Accepted)) {
            for story in &exported.stories {
                collect_stories(&story.blocks, &mut stories);
            }
        }
        let layout = self.layout_cached()?;
        let (display_list, layout_pages, depth) =
            (&layout.display_list, &layout.pages, layout.depth);
        let tolerance = options.bounds_tolerance_pt / PX_TO_PT;
        let mut problems = Vec::new();
        let mut units = BTreeMap::new();
        let mut reported_tables = Vec::new();
        for (index, page) in layout_pages.iter().enumerate() {
            let number_of_page = index as u32 + 1;
            fragment_problems(
                page,
                number_of_page,
                tolerance,
                &mut reported_tables,
                &mut problems,
                &mut units,
            );
        }
        let skips = layout.skips(|index| {
            docx_parse::nesting::with_nesting_stack(depth, || {
                self.render_display_list_png(display_list, index)
            })
        })?;
        for (index, (page, skipped)) in display_list.pages.iter().zip(skips).enumerate() {
            let number_of_page = index as u32 + 1;
            if let Some(layout_page) = layout_pages.get(index) {
                image_problems(
                    page,
                    &stories,
                    content_width_of(layout_page),
                    number_of_page,
                    tolerance,
                    &mut problems,
                    &mut units,
                );
            }
            for picture in &skipped.pictures {
                let anchor = match picture.at.region {
                    Region::Body => page
                        .primitives
                        .get(picture.at.index)
                        .map(|primitive| paragraph_anchor(attrs_of(primitive), &stories))
                        .unwrap_or_else(|| paragraph_anchor(&DocAttrs::default(), &stories)),
                    _ => paragraph_anchor(&DocAttrs::default(), &stories),
                };
                problems.push(
                    Problem::new(
                        ProblemKind::PictureNotDrawn,
                        anchor,
                        Severity::Error,
                        format!(
                            "picture {} was not drawn: {}",
                            picture.id,
                            picture.reason.as_str()
                        ),
                    )
                    .page(number_of_page),
                );
            }
            for (name, count) in &skipped.effects {
                problems.push(
                    Problem::new(
                        ProblemKind::EffectNotDrawn { name: name.clone() },
                        paragraph_anchor(&DocAttrs::default(), &stories),
                        Severity::Info,
                        format!("{count} {name} effect(s) were not drawn"),
                    )
                    .page(number_of_page),
                );
            }
        }
        let pages = display_list.pages.len() as u32;
        if let CheckScope::Anchors(anchors) = &scope {
            problems.retain(|problem| anchors.contains(&problem.anchor));
        }
        match baseline {
            Some(baseline) => {
                let mut found = ooxml_edit::changed_since(&problems, &units, &baseline, unit_of);
                if let Some(before) = baseline.pages
                    && before != pages
                {
                    found.push(
                        Problem::new(
                            ProblemKind::PageCountChanged {
                                before,
                                after: pages,
                            },
                            Anchor::Unlocated {
                                story: BODY.to_owned(),
                                reason:
                                    docx_edit::structured::UnlocatedReason::ProvenanceUnavailable,
                            },
                            Severity::Info,
                            format!("the document went from {before} to {pages} pages"),
                        )
                        .page(pages),
                    );
                }
                Ok(found)
            }
            None => {
                if matches!(scope, CheckScope::All) {
                    self.check_history.record(CheckBaseline {
                        version: self.version(),
                        problems: problems.clone(),
                        units,
                        pages: Some(pages),
                    });
                }
                Ok(problems)
            }
        }
    }
}

fn field(value: &Value, key: &str) -> f32 {
    value[key].as_f64().unwrap_or_default() as f32
}

fn content_width_of(page: &Value) -> f32 {
    field(&page["size"], "w") - field(&page["margins"], "left") - field(&page["margins"], "right")
}

fn image_problems(
    page: &DisplayPage,
    stories: &Stories,
    content_width: f32,
    number_of_page: u32,
    tolerance: f32,
    out: &mut Vec<Problem>,
    units: &mut BTreeMap<String, u64>,
) {
    for primitive in &page.primitives {
        let Primitive::Image(image) = primitive else {
            continue;
        };
        let Some(para_id) = &image.attrs.para_id else {
            continue;
        };
        let number = |value: &serde_json::Number| value.as_f64().unwrap_or_default() as f32;
        let (x, y, width, height) = (
            number(&image.x),
            number(&image.y),
            number(&image.w),
            number(&image.h),
        );
        let width_hash = hash_of(width.round() as i64);
        units
            .entry(para_id.clone())
            .and_modify(|hash| *hash = hash_of((*hash, width_hash)))
            .or_insert(width_hash);
        let anchor = paragraph_anchor(&image.attrs, stories);
        if width > content_width + tolerance
            && !out.iter().any(|problem| {
                problem.kind == ProblemKind::ImageWiderThanPage
                    && problem.anchor == anchor
                    && problem.page == Some(number_of_page)
            })
        {
            out.push(
                Problem::new(
                    ProblemKind::ImageWiderThanPage,
                    anchor,
                    Severity::Warning,
                    format!(
                        "image is {:.0} pt wide, the text area is {:.0} pt",
                        width * PX_TO_PT,
                        content_width * PX_TO_PT
                    ),
                )
                .page(number_of_page)
                .bounds(bounds_pt(x, y, width, height)),
            );
        }
    }
}

fn fragment_problems(
    page: &Value,
    number_of_page: u32,
    tolerance: f32,
    reported_tables: &mut Vec<String>,
    out: &mut Vec<Problem>,
    units: &mut BTreeMap<String, u64>,
) {
    let page_width = field(&page["size"], "w");
    let content_width = content_width_of(page);
    let Some(fragments) = page["fragments"].as_array() else {
        return;
    };
    for fragment in fragments {
        let block_id = fragment["blockId"].as_str().unwrap_or_default();
        let (x, y, width, height) = (
            field(fragment, "x"),
            field(fragment, "y"),
            field(fragment, "width"),
            field(fragment, "height"),
        );
        match fragment["kind"].as_str() {
            Some("table") => {
                let Some(table_index) = table_index_of(block_id) else {
                    continue;
                };
                units.insert(
                    format!("table:{table_index}"),
                    hash_of(width.round() as i64),
                );
                if (width > content_width + tolerance || x + width > page_width + tolerance)
                    && !reported_tables.contains(&block_id.to_owned())
                {
                    reported_tables.push(block_id.to_owned());
                    out.push(
                        Problem::new(
                            ProblemKind::TableWiderThanPage,
                            Anchor::Table {
                                story: BODY.to_owned(),
                                table_index,
                            },
                            Severity::Error,
                            format!(
                                "table is {:.0} pt wide, the text area is {:.0} pt",
                                width * PX_TO_PT,
                                content_width * PX_TO_PT
                            ),
                        )
                        .page(number_of_page)
                        .bounds(bounds_pt(x, y, width, height)),
                    );
                }
            }
            Some("image") => {
                units.insert(block_id.to_owned(), hash_of(width.round() as i64));
                if width > content_width + tolerance {
                    out.push(
                        Problem::new(
                            ProblemKind::ImageWiderThanPage,
                            Anchor::Paragraph {
                                story: BODY.to_owned(),
                                para_id: block_id.to_owned(),
                            },
                            Severity::Warning,
                            format!(
                                "image is {:.0} pt wide, the text area is {:.0} pt",
                                width * PX_TO_PT,
                                content_width * PX_TO_PT
                            ),
                        )
                        .page(number_of_page)
                        .bounds(bounds_pt(x, y, width, height)),
                    );
                }
            }
            _ => {}
        }
    }
}

/// `body:table:body:t0:r0c0` names the first body table.
fn table_index_of(block_id: &str) -> Option<u32> {
    let rest = block_id.strip_prefix("body:table:body:t")?;
    rest.split(':').next()?.split('r').next()?.parse().ok()
}

fn attrs_of(primitive: &Primitive) -> &DocAttrs {
    match primitive {
        Primitive::Text(text) => &text.attrs,
        Primitive::GlyphRun(run) => &run.attrs,
        Primitive::Rect(rect) => &rect.attrs,
        Primitive::Line(line) => &line.attrs,
        Primitive::Image(image) => &image.attrs,
        Primitive::Shape(shape) => &shape.attrs,
        Primitive::Decoration(decoration) => &decoration.attrs,
    }
}
