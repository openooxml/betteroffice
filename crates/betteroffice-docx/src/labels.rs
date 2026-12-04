//! Labelled renders: the regions of a page, the ids drawn on them, and hit testing a pixel.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

use docx_edit::structured::{
    Anchor, Block, BlockKind, DocxLayoutMap, FragmentSlice, Inline, InlineKind, PageExportOptions,
    RevisionView, StorySelection,
};
use docx_edit::{EditTextView, TextPosition, TextRange};
use docx_layout::display_list::{DisplayList, Primitive};
use docx_layout::hit::HitRegion;
use ooxml_raster::{LabelStyle, smallest_at, word_span};
use serde::{Deserialize, Serialize};

use crate::{Error, Result};

pub use ooxml_raster::Bounds;

/// A labelled element of a rendered page, bounds in image pixels.
pub type Region = ooxml_raster::Region<Anchor>;

/// What the regions and labels of a render stand for.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum LabelLevel {
    /// One region per paragraph, labelled `p1`, `p2` and on in reading order.
    #[default]
    Paragraph,
    /// One region per table, labelled `t1`, `t2` and on.
    Table,
    /// One region per inline image, labelled `i1`, `i2` and on.
    Image,
}

/// Draws a label on each region of the render.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LabelOptions {
    pub level: LabelLevel,
    pub style: LabelStyle,
}

#[derive(Clone)]
pub(crate) struct Hit {
    level: LabelLevel,
    page: usize,
    list: Arc<DisplayList>,
    texts: HashMap<(String, String), (String, EditTextView)>,
    frags: Vec<TextFrag>,
}

/// The text of one paragraph that one run of inline fragments shows on the page.
#[derive(Clone)]
struct TextFrag {
    story: String,
    para_id: String,
    start: u32,
    end: u32,
    rects: Vec<Bounds>,
}

impl std::fmt::Debug for Hit {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Hit")
            .field("level", &self.level)
            .field("page", &self.page)
            .finish_non_exhaustive()
    }
}

pub(crate) struct PageData {
    regions: Vec<Region>,
    texts: HashMap<(String, String), (String, EditTextView)>,
    frags: Vec<TextFrag>,
}

fn paragraph_texts(blocks: &[Block], wanted: &mut HashMap<(String, String), String>) {
    fn text_of(inlines: &[Inline]) -> String {
        let mut text = String::new();
        for inline in inlines {
            match &inline.content {
                InlineKind::Text { text: run } => text.push_str(run),
                InlineKind::Tab => text.push('\t'),
                _ => text.push('\u{FFFC}'),
            }
        }
        text
    }
    for block in blocks {
        match &block.content {
            BlockKind::Paragraph { paragraph }
            | BlockKind::Heading { paragraph, .. }
            | BlockKind::ListItem { paragraph, .. } => {
                if let Anchor::Paragraph { story, para_id } = &block.anchor
                    && let Some(slot) = wanted.get_mut(&(story.clone(), para_id.clone()))
                {
                    *slot = text_of(&paragraph.inlines);
                }
            }
            BlockKind::Table { table } => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    paragraph_texts(&cell.blocks, wanted);
                }
            }
            BlockKind::ContentControl { blocks, .. } => paragraph_texts(blocks, wanted),
            _ => {}
        }
    }
}

fn image_ids(inlines: &[Inline], ids: &mut HashSet<String>) {
    for inline in inlines {
        match &inline.content {
            InlineKind::Image { .. } => {
                ids.insert(inline.id.clone());
            }
            InlineKind::ContentControl { inlines, .. } => image_ids(inlines, ids),
            _ => {}
        }
    }
}

fn collect_images(blocks: &[Block], ids: &mut HashSet<String>) {
    for block in blocks {
        match &block.content {
            BlockKind::Paragraph { paragraph }
            | BlockKind::Heading { paragraph, .. }
            | BlockKind::ListItem { paragraph, .. } => image_ids(&paragraph.inlines, ids),
            BlockKind::Table { table } => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    collect_images(&cell.blocks, ids);
                }
            }
            BlockKind::ContentControl { blocks, .. } => collect_images(blocks, ids),
            _ => {}
        }
    }
}

fn union(rects: impl Iterator<Item = Bounds>) -> Option<Bounds> {
    rects.reduce(|known, next| known.union(&next))
}

fn key(anchor: &Anchor, level: LabelLevel) -> Option<String> {
    match (level, anchor) {
        (LabelLevel::Paragraph, Anchor::Paragraph { story, para_id }) => {
            Some(format!("{story}\u{0}{para_id}"))
        }
        (LabelLevel::Table, Anchor::Table { story, table_index }) => {
            Some(format!("{story}\u{0}{table_index}"))
        }
        (LabelLevel::Image, Anchor::Range(range)) => Some(format!(
            "{}\u{0}{}\u{0}{}",
            range.story, range.start.para_id, range.start.offset
        )),
        _ => None,
    }
}

pub(crate) fn page_data(
    engine: &docx_edit::EngineSession,
    request: &str,
    page: usize,
    level: LabelLevel,
    scale: f32,
) -> Result<PageData> {
    let options = PageExportOptions {
        stories: Some(vec![
            StorySelection::Body,
            StorySelection::Headers,
            StorySelection::Footers,
            StorySelection::Footnotes,
            StorySelection::Endnotes,
        ]),
        include_geometry: Some(true),
        ..PageExportOptions::new(RevisionView::Markup)
    };
    let content = engine
        .export_structured_with_pages_for(&options, request)
        .map_err(|refusal| Error::Render(refusal.failure.message))?
        .content;
    let map: &DocxLayoutMap = &content.layout;
    let mut images = HashSet::new();
    if level == LabelLevel::Image {
        for story in &content.structured.stories {
            collect_images(&story.blocks, &mut images);
        }
    }
    let mut ordinals: BTreeMap<String, usize> = BTreeMap::new();
    let mut grouped: Vec<(String, Anchor, Vec<Bounds>)> = Vec::new();
    for fragment in &map.fragments {
        let wanted = match (&fragment.slice, level) {
            (FragmentSlice::Block, LabelLevel::Paragraph)
            | (FragmentSlice::Table { .. }, LabelLevel::Table) => true,
            (FragmentSlice::Atom { .. }, LabelLevel::Image) => images.contains(&fragment.node_id),
            _ => false,
        };
        let Some(key) = key(&fragment.anchor, level).filter(|_| wanted) else {
            continue;
        };
        let next = ordinals.len() + 1;
        ordinals.entry(key.clone()).or_insert(next);
        if fragment.page_index as usize != page {
            continue;
        }
        let Some(geometry) = &fragment.geometry else {
            continue;
        };
        let rects = geometry.rects.iter().map(|rect| {
            Bounds {
                x: rect.x as f32,
                y: rect.y as f32,
                width: rect.width as f32,
                height: rect.height as f32,
            }
            .scaled(scale)
        });
        match grouped.iter_mut().find(|(other, ..)| *other == key) {
            Some((.., known)) => known.extend(rects),
            None => grouped.push((key, fragment.anchor.clone(), rects.collect())),
        }
    }
    let prefix = match level {
        LabelLevel::Paragraph => 'p',
        LabelLevel::Table => 't',
        LabelLevel::Image => 'i',
    };
    let mut regions = Vec::new();
    for (key, anchor, rects) in grouped {
        if let Some(bounds) = union(rects.into_iter()) {
            regions.push(Region {
                label: format!("{prefix}{}", ordinals[&key]),
                anchor,
                bounds,
            });
        }
    }
    let mut frags = Vec::new();
    let mut texts: HashMap<(String, String), String> = HashMap::new();
    let mut views: HashMap<(String, String), EditTextView> = HashMap::new();
    if level == LabelLevel::Paragraph {
        for region in &regions {
            if let Anchor::Paragraph { story, para_id } = &region.anchor {
                texts.insert((story.clone(), para_id.clone()), String::new());
            }
        }
        for story in &content.structured.stories {
            paragraph_texts(&story.blocks, &mut texts);
        }
        for fragment in &map.fragments {
            let FragmentSlice::Text { range } = &fragment.slice else {
                continue;
            };
            views
                .entry((range.story.clone(), range.start.para_id.clone()))
                .or_insert(range.view);
            if fragment.page_index as usize == page
                && let Some(geometry) = &fragment.geometry
            {
                frags.push(TextFrag {
                    story: range.story.clone(),
                    para_id: range.start.para_id.clone(),
                    start: range.start.offset,
                    end: range.end.offset,
                    rects: geometry
                        .rects
                        .iter()
                        .map(|rect| Bounds {
                            x: rect.x as f32,
                            y: rect.y as f32,
                            width: rect.width as f32,
                            height: rect.height as f32,
                        })
                        .collect(),
                });
            }
        }
    }
    let texts = texts
        .into_iter()
        .map(|(key, text)| {
            let view = views.get(&key).copied().unwrap_or_default();
            (key, (text, view))
        })
        .collect();
    Ok(PageData {
        regions,
        texts,
        frags,
    })
}

impl Hit {
    pub(crate) fn new(
        level: LabelLevel,
        page: usize,
        list: DisplayList,
        data: PageData,
    ) -> (Self, Vec<Region>) {
        let hit = Self {
            level,
            page,
            list: Arc::new(list),
            texts: data.texts,
            frags: data.frags,
        };
        (hit, data.regions)
    }

    pub(crate) fn at(&self, regions: &[Region], scale: f32, x: f32, y: f32) -> Option<Anchor> {
        let region = smallest_at(regions, x, y)?;
        let Anchor::Paragraph { story, para_id } = &region.anchor else {
            return Some(region.anchor.clone());
        };
        let paragraph = || Some(region.anchor.clone());
        let (text, view) = self.texts.get(&(story.clone(), para_id.clone()))?;
        let Some(offset) =
            self.offset_at(story, para_id, f64::from(x / scale), f64::from(y / scale))
        else {
            return paragraph();
        };
        let length = text.encode_utf16().count() as u32;
        let (start, end) = word_span(text, offset.min(length));
        let position = |offset| TextPosition {
            para_id: para_id.clone(),
            offset,
        };
        Some(Anchor::Range(TextRange {
            story: story.clone(),
            start: position(start),
            end: position(end),
            view: *view,
        }))
    }

    fn offset_at(&self, story: &str, para_id: &str, x: f64, y: f64) -> Option<u32> {
        let hit = docx_layout::hit::hit_test_regions(&self.list, self.page, x, y)?;
        let pos = hit.pos?;
        let page = self.list.pages.get(self.page)?;
        let primitives: Vec<&Primitive> = match hit.region {
            HitRegion::Body => page.primitives.iter().collect(),
            HitRegion::Header => page
                .header
                .iter()
                .flat_map(|band| &band.primitives)
                .collect(),
            HitRegion::Footer => page
                .footer
                .iter()
                .flat_map(|band| &band.primitives)
                .collect(),
            HitRegion::Footnote | HitRegion::Endnote => page
                .note_areas
                .iter()
                .flat_map(|area| &area.primitives)
                .collect(),
        };
        let spans: Vec<(i64, i64, &TextFrag)> = self
            .frags
            .iter()
            .filter(|frag| frag.story == story && frag.para_id == para_id)
            .filter_map(|frag| {
                let mut span: Option<(i64, i64)> = None;
                for primitive in &primitives {
                    let (attrs, origin) = match primitive {
                        Primitive::Text(run) => {
                            (&run.attrs, (run.x.as_f64()?, run.baseline_y.as_f64()?))
                        }
                        Primitive::GlyphRun(run) => {
                            let glyph = run.glyphs.first()?;
                            (&run.attrs, (glyph.x, glyph.y))
                        }
                        _ => continue,
                    };
                    let (Some(start), Some(end)) = (attrs.doc_start, attrs.doc_end) else {
                        continue;
                    };
                    let inside = frag.rects.iter().any(|rect| {
                        origin.0 >= f64::from(rect.x) - 1.0
                            && origin.0 < f64::from(rect.x + rect.width) + 1.0
                            && origin.1 > f64::from(rect.y)
                            && origin.1 <= f64::from(rect.y + rect.height) + 1.0
                    });
                    if attrs.para_id.as_deref() == Some(para_id) && inside {
                        span = Some(
                            span.map_or((start, end), |(lo, hi)| (lo.min(start), hi.max(end))),
                        );
                    }
                }
                span.map(|(lo, hi)| (lo, hi, frag))
            })
            .collect();
        let (lo, _, frag) = spans
            .iter()
            .find(|(lo, hi, _)| *lo <= pos && pos < *hi)
            .or_else(|| spans.iter().find(|(_, hi, _)| pos == *hi))?;
        let within = u32::try_from((pos - lo).max(0)).ok()?;
        Some(frag.start + within.min(frag.end - frag.start))
    }
}
