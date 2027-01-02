use std::collections::{HashMap, HashSet};

use ooxml_pdf::{Artifact, ArtifactKind, GlyphRun, Language, LinkTarget, Op, Page};
use ooxml_text::{FontId, FontStore, SYNTHETIC_ITALIC_SHEAR};

use super::budget::MAX_IMAGE_CACHE_BYTES;
use super::geometry::{BoxPx, PT, clip, fill, line, number, optional, paint, stroke};
use super::pictures::{PagePictures, Picture, PictureKey};
use super::split_rows::{Held, Ink, LineKey, LinePiece, PageLines, Sight};
use super::tags::{LinkAt, LinkPart, LinkTo, Piece, Tree, cell_of_clip, is_neutral};
use super::{PdfAdapterError as Error, PdfWarning, PdfWarningKind, Result};
use crate::display_list::{
    DecorationPrimitive, DisplayBorderStyle, DisplayPage, DocAttrs, GlyphRunPrimitive,
    LinePrimitive, LineRole, PageBorderPrimitive, PageBorderZOrder, Primitive, TableCellRef,
};
use crate::text_placement::{FontChains, FontSpecCache};

#[doc(hidden)]
pub struct AgreementRun {
    pub baseline: f32,
    pub top: f32,
    pub bottom: f32,
    pub left: f32,
    pub right: f32,
    pub text: String,
    pub ink: Option<[i64; 5]>,
    pub cell: Option<Box<TableCellRef>>,
    pub list_marker: bool,
    pub note_ref: bool,
}

pub(super) struct Resources<'a> {
    pub document: ooxml_pdf::Document,
    pub navigation: super::Navigation,
    pub warnings: Vec<PdfWarning>,
    pub fonts: HashMap<FontId, ooxml_pdf::FontId>,
    pub pictures: HashMap<PictureKey, Picture>,
    pub image_bytes_left: u64,
    pub registered_images: Option<&'a HashMap<String, Vec<u8>>>,
    pub raster: Option<&'a mut dyn super::PictureRaster>,
    pub agreement: Vec<Vec<AgreementRun>>,
    pub text_counts: Vec<[usize; 4]>,
    pub collect_agreement: bool,
    pub unmapped_runs: usize,
    pub unmapped_pages: HashSet<u32>,
    /// The structure of the pages painted so far, unless the PDF is to have none.
    pub tree: Option<Tree>,
    /// The page painted last, which the next one may take text from.
    pub held: Option<Held>,
    pub ink: HashMap<(FontId, u16), Option<Ink>>,
    #[cfg(any(test, feature = "test-support"))]
    pub next_picture_spent: Option<(u64, u64, u64)>,
    #[cfg(any(test, feature = "test-support"))]
    pub last_picture_spent: (u64, u64, u64),
}

impl<'a> Resources<'a> {
    pub(super) fn new(
        lang: Option<String>,
        registered_images: Option<&'a HashMap<String, Vec<u8>>>,
        raster: Option<&'a mut dyn super::PictureRaster>,
    ) -> Self {
        Self {
            document: ooxml_pdf::Document {
                lang,
                ..Default::default()
            },
            navigation: super::Navigation::default(),
            warnings: Vec::new(),
            fonts: HashMap::new(),
            pictures: HashMap::new(),
            image_bytes_left: MAX_IMAGE_CACHE_BYTES,
            registered_images,
            raster,
            agreement: Vec::new(),
            text_counts: Vec::new(),
            collect_agreement: false,
            unmapped_runs: 0,
            unmapped_pages: HashSet::new(),
            tree: Some(Tree::default()),
            held: None,
            ink: HashMap::new(),
            #[cfg(any(test, feature = "test-support"))]
            next_picture_spent: None,
            #[cfg(any(test, feature = "test-support"))]
            last_picture_spent: (0, 0, 0),
        }
    }
}

#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) enum ScopeKey {
    Body,
    HeaderFooter(String),
    Notes(bool),
}

#[derive(Clone)]
struct GlyphCandidate {
    op: usize,
    doc_start: Option<i64>,
    doc_end: Option<i64>,
    source_utf16: i64,
    scope: ScopeKey,
    artifact: Option<ArtifactKind>,
    clip: Option<[f32; 4]>,
    context: Vec<Op>,
    cell: Option<Box<TableCellRef>>,
    line_index: Option<u64>,
    fragment_doc_start: Option<i64>,
    para_id: Option<String>,
    /// The language, where the structure of the PDF tells it.
    lang: Option<String>,
    is_neutral: bool,
    decorative: bool,
    blocked: bool,
    separator_before: bool,
    separator_after: bool,
    rtl: bool,
}

#[derive(Clone)]
struct GapInfo {
    text: String,
    doc_start: Option<i64>,
    doc_end: Option<i64>,
    scope: ScopeKey,
    artifact: Option<ArtifactKind>,
    clip: Option<[f32; 4]>,
    blocked: bool,
    cell: Option<Box<TableCellRef>>,
    line_index: Option<u64>,
    fragment_doc_start: Option<i64>,
    para_id: Option<String>,
    level: u8,
    rtl: bool,
    separator_before: bool,
    separator_after: bool,
}

#[derive(Clone)]
enum MergeItem {
    Glyph(usize),
    Gap(GapInfo),
}

enum MergeEvent {
    Glyph(usize),
    Gap(GapInfo),
    Barrier,
}

pub(super) struct Painter<'a, 'r> {
    pub resources: &'a mut Resources<'r>,
    pub fonts: &'a FontStore,
    pub chains: &'a FontChains,
    pub specs: FontSpecCache,
    pub ops: Vec<Op>,
    pub pictures: PagePictures,
    pub glyphs_left: u64,
    pub reading_runs: Vec<(usize, usize, usize)>,
    paths_left: u64,
    page: u32,
    rejected_links: HashSet<String>,
    warned_unmapped_text: bool,
    bounds: BoxPx,
    artifacts: Vec<Artifact>,
    glyph_candidates: Vec<GlyphCandidate>,
    merge_events: Vec<MergeEvent>,
    pieces: Vec<Piece>,
    /// The table cells that show something without a piece of their own, such as a border.
    cells: Vec<Piece>,
    languages: Vec<Language>,
    split_rows: PageLines,
}

#[derive(Clone, Copy)]
pub(super) enum Scope<'a> {
    Body,
    HeaderFooter(&'a str),
    Notes(bool),
}

/// Paints a page that no other one is compared with.
#[cfg(test)]
pub(super) fn paint_page(
    page: &DisplayPage,
    index: u32,
    fonts: &FontStore,
    chains: &FontChains,
    resources: &mut Resources<'_>,
) -> Result<Page> {
    let (page, held) = paint_held(page, index, fonts, chains, resources)?;
    resources.add_to_structure(&page, held);
    Ok(page)
}

pub(super) fn paint_held(
    page: &DisplayPage,
    index: u32,
    fonts: &FontStore,
    chains: &FontChains,
    resources: &mut Resources<'_>,
) -> Result<(Page, Held)> {
    let bounds = BoxPx::new(0.0, 0.0, number(&page.width)?, number(&page.height)?)?;
    let mut painter = Painter::new(bounds, index, fonts, chains, resources);
    painter
        .ops
        .push(fill(bounds.path(), paint("#ffffff", 1.0)?));
    if let Some(background) = &page.background {
        painter
            .ops
            .push(fill(bounds.path(), paint(background, 1.0)?));
    }
    for border in page
        .page_borders
        .iter()
        .filter(|border| border.z_order == Some(PageBorderZOrder::Back))
    {
        painter.page_border(border)?;
    }
    let watermark_count = page
        .watermark_primitive_count
        .unwrap_or(0)
        .min(page.primitives.len());
    let (watermark, body) = page.primitives.split_at(watermark_count);
    painter.region(
        watermark,
        Scope::Body,
        body.len(),
        Some(ArtifactKind::Other),
    )?;
    let mut next_index = page.primitives.len();
    for (region, kind) in [
        (&page.header, ArtifactKind::Header),
        (&page.footer, ArtifactKind::Footer),
    ] {
        if let Some(region) = region {
            painter.region(
                &region.primitives,
                Scope::HeaderFooter(&region.r_id),
                next_index,
                Some(kind),
            )?;
            next_index += region.primitives.len();
        }
    }
    painter.region(body, Scope::Body, 0, None)?;
    for area in &page.note_areas {
        let scope = Scope::Notes(area.kind.as_deref() == Some("endnote"));
        painter.region(&area.separator_primitives, scope, next_index, None)?;
        next_index += area.separator_primitives.len();
        painter.region(&area.primitives, scope, next_index, None)?;
        next_index += area.primitives.len();
    }
    for border in page
        .page_borders
        .iter()
        .filter(|border| border.z_order != Some(PageBorderZOrder::Back))
    {
        painter.page_border(border)?;
    }
    let rect = bounds.rect();
    painter.merge_glyph_runs();
    painter.assign_reading_indices()?;
    painter.pieces.append(&mut painter.cells);
    #[cfg(any(test, feature = "test-support"))]
    {
        painter.resources.last_picture_spent = painter.pictures.spent();
    }
    let held = Held {
        index,
        place: painter.resources.document.pages.len(),
        pieces: painter.pieces,
        languages: painter.languages,
        lines: painter.split_rows,
        warnings: painter.resources.warnings.len(),
    };
    let page = Page {
        width: rect.width,
        height: rect.height,
        label: page.page_label.clone(),
        ops: painter.ops,
        artifacts: painter.artifacts,
    };
    Ok((page, held))
}

/// Whether a run has an effect that the PDF leaves out or draws in another way.
fn has_effects(run: &GlyphRunPrimitive) -> bool {
    run.text_shadow.is_some()
        || run.text_outline
        || run.emphasis_mark.is_some()
        || run.text_effect.is_some()
        || run.attrs.modern_effects.is_some()
        || run.attrs.leader_glyphs.is_some()
        || !run.attrs.effects.is_empty()
}

impl Scope<'_> {
    fn key(self) -> ScopeKey {
        match self {
            Scope::Body => ScopeKey::Body,
            Scope::HeaderFooter(id) => ScopeKey::HeaderFooter(id.to_owned()),
            Scope::Notes(endnote) => ScopeKey::Notes(endnote),
        }
    }
}

fn attrs(primitive: &Primitive) -> &DocAttrs {
    match primitive {
        Primitive::Text(run) => &run.attrs,
        Primitive::GlyphRun(run) => &run.attrs,
        Primitive::Rect(rect) => &rect.attrs,
        Primitive::Line(line) => &line.attrs,
        Primitive::Image(image) => &image.attrs,
        Primitive::Shape(shape) => &shape.attrs,
        Primitive::Decoration(decoration) => &decoration.attrs,
    }
}

fn paints(op: &Op) -> bool {
    !matches!(
        op,
        Op::PushState | Op::PopState | Op::Transform(_) | Op::Clip { .. }
    )
}

impl<'a, 'r> Painter<'a, 'r> {
    pub(super) fn new(
        bounds: BoxPx,
        page: u32,
        fonts: &'a FontStore,
        chains: &'a FontChains,
        resources: &'a mut Resources<'r>,
    ) -> Self {
        if let Some(raster) = &mut resources.raster {
            raster.begin_page();
        }
        #[cfg(any(test, feature = "test-support"))]
        let preset = resources.next_picture_spent.take();
        #[cfg_attr(not(any(test, feature = "test-support")), allow(unused_mut))]
        let mut pictures = PagePictures::default();
        #[cfg(any(test, feature = "test-support"))]
        if let Some((pixels, bytes, work)) = preset {
            pictures.set_spent(pixels, bytes, work);
        }
        Self {
            resources,
            fonts,
            chains,
            specs: FontSpecCache::default(),
            page,
            rejected_links: HashSet::new(),
            warned_unmapped_text: false,
            bounds,
            ops: Vec::new(),
            pictures,
            glyphs_left: super::budget::MAX_PAGE_GLYPHS,
            reading_runs: Vec::new(),
            paths_left: super::budget::page_path_segments(bounds.w, bounds.h),
            artifacts: Vec::new(),
            glyph_candidates: Vec::new(),
            merge_events: Vec::new(),
            pieces: Vec::new(),
            cells: Vec::new(),
            languages: Vec::new(),
            split_rows: PageLines::default(),
        }
    }

    fn region(
        &mut self,
        primitives: &[Primitive],
        scope: Scope<'_>,
        offset: usize,
        artifact: Option<ArtifactKind>,
    ) -> Result<()> {
        self.merge_events.push(MergeEvent::Barrier);
        let mut next_start = i64::MAX;
        let mut order: Vec<_> = primitives
            .iter()
            .enumerate()
            .rev()
            .map(|(index, primitive)| {
                let attrs = attrs(primitive);
                if let Some(start) = attrs.doc_start {
                    next_start = start;
                }
                let start = if attrs.list_marker == Some(true) && attrs.doc_start.is_none() {
                    attrs.fragment_doc_start.unwrap_or(next_start)
                } else {
                    next_start
                };
                (start, attrs.doc_start.is_some(), attrs.logical_order, index)
            })
            .collect();
        order.sort_unstable();
        let mut ranks = vec![0; primitives.len()];
        for (rank, (_, _, _, index)) in order.into_iter().enumerate() {
            ranks[index] = offset + rank;
        }
        let mut shared: Option<[f32; 4]> = None;
        for (primitive, rank) in primitives.iter().zip(ranks) {
            let key = self.clip_key(primitive)?;
            match key {
                Some(key) if shared == Some(key) => {
                    self.primitive_shared(primitive, scope, rank, artifact.clone(), false)?;
                }
                Some(key) => {
                    if shared.is_some() {
                        self.ops.push(Op::PopState);
                    }
                    let visible = self.visible(primitive)?.unwrap_or(self.bounds);
                    self.ops.push(Op::PushState);
                    self.ops.push(clip(visible.path()));
                    shared = Some(key);
                    self.primitive_shared(primitive, scope, rank, artifact.clone(), false)?;
                }
                None => {
                    if shared.take().is_some() {
                        self.ops.push(Op::PopState);
                    }
                    self.primitive_shared(primitive, scope, rank, artifact.clone(), true)?;
                }
            }
        }
        if shared.is_some() {
            self.ops.push(Op::PopState);
        }
        Ok(())
    }

    fn visible(&self, primitive: &Primitive) -> Result<Option<BoxPx>> {
        let attrs = attrs(primitive);
        let Some(rect) = attrs
            .clip_group
            .as_deref()
            .and_then(|group| group.clip.as_ref())
        else {
            return Ok(None);
        };
        let clipped = self.bounds.intersect(BoxPx::new(
            optional(rect.x.as_ref(), 0.0)?,
            optional(rect.y.as_ref(), 0.0)?,
            optional(rect.w.as_ref(), 0.0)?.max(0.0),
            optional(rect.h.as_ref(), 0.0)?.max(0.0),
        )?);
        Ok((clipped.w != 0.0 && clipped.h != 0.0).then_some(clipped))
    }

    fn clip_key(&self, primitive: &Primitive) -> Result<Option<[f32; 4]>> {
        Ok(self
            .visible(primitive)?
            .map(|visible| [visible.x, visible.y, visible.w, visible.h]))
    }

    fn record_merge_event(
        &mut self,
        primitive: &Primitive,
        scope: Scope<'_>,
        artifact: Option<ArtifactKind>,
        start: usize,
    ) {
        let scope = scope.key();
        let Primitive::GlyphRun(run) = primitive else {
            self.merge_events.push(MergeEvent::Barrier);
            return;
        };
        let clip = self.clip_key(primitive).ok().flatten();
        let effects = has_effects(run);
        let linked_or_field = run.attrs.href.is_some()
            || run.attrs.field.is_some()
            || run.attrs.list_marker == Some(true);
        if run.glyphs.is_empty() {
            let clean = !run.text.is_empty()
                && run
                    .text
                    .chars()
                    .all(|ch| ch.is_whitespace() && !matches!(ch, '\n' | '\r' | '\t'))
                && !effects
                && !linked_or_field;
            self.merge_events.push(if clean {
                MergeEvent::Gap(GapInfo {
                    text: run.text.clone(),
                    doc_start: run.attrs.doc_start,
                    doc_end: run.attrs.doc_end,
                    scope,
                    artifact,
                    clip,
                    blocked: false,
                    cell: run.attrs.cell.clone(),
                    line_index: run.attrs.line_index,
                    fragment_doc_start: run.attrs.fragment_doc_start,
                    para_id: run.attrs.para_id.clone(),
                    level: run
                        .attrs
                        .bidi_level
                        .unwrap_or(u8::from(run.rtl == Some(true))),
                    rtl: run.rtl == Some(true),
                    separator_before: run.attrs.separator_before.is_some(),
                    separator_after: run.attrs.separator_after.is_some(),
                })
            } else {
                MergeEvent::Barrier
            });
            return;
        }
        let mut cores = (start..self.ops.len()).filter_map(|index| match &self.ops[index] {
            Op::GlyphRun(emitted) => Some((index, emitted)),
            _ => None,
        });
        let (Some((op, emitted)), None) = (cores.next(), cores.next()) else {
            self.merge_events.push(MergeEvent::Barrier);
            return;
        };
        let context: Vec<Op> = self.ops[start..op]
            .iter()
            .filter(|op| matches!(op, Op::Clip { .. } | Op::Transform(_)))
            .cloned()
            .collect();
        let transforms = context.iter().filter_map(|op| match op {
            Op::Transform(matrix) => Some(matrix.0),
            _ => None,
        });
        let shear = SYNTHETIC_ITALIC_SHEAR;
        let slant =
            run.synthetic_italic
                .then_some([1.0, 0.0, -shear, 1.0, shear * emitted.origin.y, 0.0]);
        let blocked = effects
            || linked_or_field
            || emitted.text.is_empty()
            || !transforms.eq(slant)
            || run.glyphs.iter().any(|glyph| glyph.id == 0);
        let index = self.glyph_candidates.len();
        self.glyph_candidates.push(GlyphCandidate {
            op,
            doc_start: run.attrs.doc_start,
            doc_end: run.attrs.doc_end,
            source_utf16: run.text.encode_utf16().count() as i64,
            scope,
            artifact,
            clip,
            context,
            cell: run.attrs.cell.clone(),
            line_index: run.attrs.line_index,
            fragment_doc_start: run.attrs.fragment_doc_start,
            para_id: run.attrs.para_id.clone(),
            lang: run
                .attrs
                .lang
                .clone()
                .filter(|_| self.resources.tree.is_some()),
            is_neutral: is_neutral(&run.text),
            decorative: self.resources.tree.is_some() && run.attrs.decorative == Some(true),
            blocked,
            separator_before: run.attrs.separator_before.is_some(),
            separator_after: run.attrs.separator_after.is_some(),
            rtl: run.rtl == Some(true),
        });
        self.merge_events.push(MergeEvent::Glyph(index));
    }

    fn merged_group_run(&self, items: &[MergeItem]) -> Option<GlyphRun> {
        let candidates: Vec<&GlyphCandidate> = items
            .iter()
            .filter_map(|item| match item {
                MergeItem::Glyph(index) => self.glyph_candidates.get(*index),
                MergeItem::Gap(_) => None,
            })
            .collect();
        if candidates.len() < 2
            || candidates.iter().any(|candidate| candidate.blocked)
            || candidates.iter().any(|candidate| candidate.separator_after)
        {
            return None;
        }
        let first = candidates[0];
        if first.artifact.is_some() {
            return None;
        }
        if candidates.iter().any(|candidate| {
            candidate.scope != first.scope
                || candidate.artifact != first.artifact
                || candidate.clip != first.clip
                || candidate.context != first.context
                || candidate.cell != first.cell
                || candidate.line_index != first.line_index
                || candidate.fragment_doc_start != first.fragment_doc_start
                || candidate.para_id != first.para_id
                || candidate.decorative != first.decorative
                || candidate.rtl != first.rtl
        }) {
            return None;
        }
        let runs: Vec<&GlyphRun> = candidates
            .iter()
            .map(|candidate| match &self.ops[candidate.op] {
                Op::GlyphRun(run) => Some(run),
                _ => None,
            })
            .collect::<Option<Vec<_>>>()?;
        let head = runs[0];
        if runs.iter().zip(&candidates).any(|(run, candidate)| {
            run.text.encode_utf16().count() as i64 != candidate.source_utf16
        }) {
            return None;
        }
        let rtl = head.level % 2 == 1;
        let logically_later: &[&GlyphCandidate] = if rtl {
            &candidates[..candidates.len() - 1]
        } else {
            &candidates[1..]
        };
        if logically_later
            .iter()
            .any(|candidate| candidate.separator_before)
        {
            return None;
        }
        if runs.iter().any(|run| {
            run.font != head.font
                || run.size != head.size
                || run.paint != head.paint
                || run.mode != head.mode
                || run.level != head.level
                || run.origin.y != head.origin.y
                || run.glyphs.is_empty()
                || run.text.is_empty()
        }) {
            return None;
        }
        for run in &runs {
            let mut end = 0;
            for cluster in &run.clusters {
                if cluster.glyphs.start != end
                    || cluster.glyphs.end < end
                    || cluster.text.start > cluster.text.end
                    || cluster.text.end as usize > run.text.len()
                {
                    return None;
                }
                end = cluster.glyphs.end;
            }
            if end as usize != run.glyphs.len() {
                return None;
            }
        }
        let mut pieces: Vec<(i64, i64, i64, usize)> = Vec::new();
        for (position, item) in items.iter().enumerate() {
            let (start, end, utf16, text_len) = match item {
                MergeItem::Glyph(index) => {
                    let candidate = &self.glyph_candidates[*index];
                    let run = runs[candidates
                        .iter()
                        .position(|entry| std::ptr::eq(*entry, candidate))
                        .unwrap()];
                    (
                        candidate.doc_start?,
                        candidate.doc_end?,
                        candidate.source_utf16,
                        run.text.len(),
                    )
                }
                MergeItem::Gap(gap) => {
                    if gap.blocked
                        || gap.scope != first.scope
                        || gap.artifact != first.artifact
                        || gap.clip != first.clip
                        || gap.cell != first.cell
                        || gap.line_index != first.line_index
                        || gap.fragment_doc_start != first.fragment_doc_start
                        || gap.para_id != first.para_id
                        || gap.level != head.level
                        || gap.rtl != first.rtl
                        || gap.separator_before
                        || gap.separator_after
                    {
                        return None;
                    }
                    (
                        gap.doc_start?,
                        gap.doc_end?,
                        gap.text.encode_utf16().count() as i64,
                        gap.text.len(),
                    )
                }
            };
            if end <= start || end - start != utf16 {
                return None;
            }
            pieces.push((start, end, text_len as i64, position));
        }
        let mut source_order = pieces.clone();
        if rtl {
            source_order.reverse();
        }
        source_order.sort_by_key(|piece| piece.0);
        let edges = |piece: &(i64, i64, i64, usize)| {
            let MergeItem::Glyph(index) = &items[piece.3] else {
                return None;
            };
            let Op::GlyphRun(run) = &self.ops[self.glyph_candidates[*index].op] else {
                return None;
            };
            let (first, last) = (run.glyphs.first()?, run.glyphs.last()?);
            Some((run.origin.x + first.x, run.origin.x + last.x + last.advance))
        };
        // the drawn pieces of a note mark share its one position; the texts of a repeated table
        // header do too, but do not touch
        let one_position = |left: &(i64, i64, i64, usize), right: &(i64, i64, i64, usize)| {
            (left.0, left.1) == (right.0, right.1)
                && edges(left).zip(edges(right)).is_some_and(|(left, right)| {
                    (right.0 - left.1).abs() < 0.5 || (left.0 - right.1).abs() < 0.5
                })
        };
        if source_order
            .windows(2)
            .any(|pair| pair[1].0 != pair[0].1 && !one_position(&pair[0], &pair[1]))
        {
            return None;
        }
        if source_order.iter().enumerate().any(|(index, piece)| {
            matches!(items[piece.3], MergeItem::Gap(_))
                && (index == 0 || index + 1 == source_order.len())
        }) {
            return None;
        }
        let candidate_starts: Vec<i64> = candidates
            .iter()
            .map(|candidate| candidate.doc_start.unwrap())
            .collect();
        if candidate_starts.windows(2).any(|pair| {
            if rtl {
                pair[1] > pair[0]
            } else {
                pair[1] < pair[0]
            }
        }) {
            return None;
        }
        let mut byte_offsets = vec![0usize; items.len()];
        let mut text = String::new();
        for (_, _, _, position) in &source_order {
            byte_offsets[*position] = text.len();
            match &items[*position] {
                MergeItem::Glyph(index) => {
                    let candidate = &self.glyph_candidates[*index];
                    let run = match &self.ops[candidate.op] {
                        Op::GlyphRun(run) => run,
                        _ => return None,
                    };
                    text.push_str(&run.text);
                }
                MergeItem::Gap(gap) => text.push_str(&gap.text),
            }
        }
        let mut merged = head.clone();
        merged.text = text;
        merged.glyphs = Vec::new();
        merged.clusters = Vec::new();
        let mut glyph_offset = 0u32;
        for (position, item) in items.iter().enumerate() {
            let text_offset = u32::try_from(byte_offsets[position]).ok()?;
            match item {
                MergeItem::Gap(gap) => merged.clusters.push(ooxml_pdf::Cluster {
                    glyphs: glyph_offset..glyph_offset,
                    text: text_offset..text_offset + u32::try_from(gap.text.len()).ok()?,
                }),
                MergeItem::Glyph(index) => {
                    let candidate = &self.glyph_candidates[*index];
                    let run = match &self.ops[candidate.op] {
                        Op::GlyphRun(run) => run,
                        _ => return None,
                    };
                    for glyph in &run.glyphs {
                        let mut glyph = glyph.clone();
                        glyph.x = run.origin.x + glyph.x - head.origin.x;
                        glyph.y = run.origin.y + glyph.y - head.origin.y;
                        if !glyph.x.is_finite() || !glyph.y.is_finite() {
                            return None;
                        }
                        merged.glyphs.push(glyph);
                    }
                    for cluster in &run.clusters {
                        merged.clusters.push(ooxml_pdf::Cluster {
                            glyphs: cluster.glyphs.start + glyph_offset
                                ..cluster.glyphs.end + glyph_offset,
                            text: cluster.text.start + text_offset..cluster.text.end + text_offset,
                        });
                    }
                    glyph_offset += u32::try_from(run.glyphs.len()).ok()?;
                }
            }
        }
        Some(merged)
    }

    /// The parts of a merged run that are in another language than its first one, which may name
    /// none. Blanks, digits and signs go with the words around them. The run is shaped and placed
    /// as without a structure.
    fn foreign_parts(&self, items: &[MergeItem], op: usize) -> Vec<Language> {
        let mut parts: Vec<Language> = Vec::new();
        let mut first: Option<Option<&String>> = None;
        let mut goes_on = false;
        let mut at = 0;
        for item in items {
            let (length, lang, is_neutral) = match item {
                MergeItem::Gap(gap) => (gap.text.len(), None, true),
                MergeItem::Glyph(index) => {
                    let candidate = &self.glyph_candidates[*index];
                    let Op::GlyphRun(run) = &self.ops[candidate.op] else {
                        continue;
                    };
                    let lang = candidate.lang.as_ref();
                    (run.text.len(), lang, candidate.is_neutral)
                }
            };
            let text = at..at + length as u32;
            at = text.end;
            if is_neutral {
                continue;
            }
            let around = *first.get_or_insert(lang);
            let is_foreign =
                |lang: &&String| around.is_none_or(|around| !around.eq_ignore_ascii_case(lang));
            let Some(lang) = lang.filter(is_foreign) else {
                goes_on = false;
                continue;
            };
            match parts.last_mut() {
                Some(last) if goes_on && last.lang.eq_ignore_ascii_case(lang) => {
                    last.text.end = text.end;
                }
                _ => parts.push(Language {
                    page: 0,
                    op,
                    text,
                    lang: lang.clone(),
                }),
            }
            goes_on = true;
        }
        parts
    }

    fn merge_glyph_runs(&mut self) {
        let mut merged_runs: HashMap<usize, GlyphRun> = HashMap::new();
        let mut skip: HashSet<usize> = HashSet::new();
        let mut spans = Vec::new();
        let mut runs = Vec::new();
        let mut dropped_reading_ops: HashSet<usize> = HashSet::new();
        let mut index = 0;
        while index < self.merge_events.len() {
            let MergeEvent::Glyph(first) = &self.merge_events[index] else {
                index += 1;
                continue;
            };
            let mut items = vec![MergeItem::Glyph(*first)];
            let mut end = index;
            loop {
                let mut next = end + 1;
                let mut tentative = items.clone();
                if let Some(MergeEvent::Gap(gap)) = self.merge_events.get(next) {
                    tentative.push(MergeItem::Gap(gap.clone()));
                    next += 1;
                }
                let Some(MergeEvent::Glyph(candidate)) = self.merge_events.get(next) else {
                    break;
                };
                tentative.push(MergeItem::Glyph(*candidate));
                if self.merged_group_run(&tentative).is_none() {
                    break;
                }
                items = tentative;
                end = next;
            }
            if items
                .iter()
                .filter(|item| matches!(item, MergeItem::Glyph(_)))
                .count()
                >= 2
                && let Some(merged) = self.merged_group_run(&items)
            {
                let ops: Vec<usize> = items
                    .iter()
                    .filter_map(|item| match item {
                        MergeItem::Glyph(candidate) => Some(self.glyph_candidates[*candidate].op),
                        MergeItem::Gap(_) => None,
                    })
                    .collect();
                let (first_op, last_op) = (*ops.first().unwrap(), *ops.last().unwrap());
                spans.push((first_op, last_op));
                for op in (first_op + 1)..=last_op {
                    skip.insert(op);
                }
                dropped_reading_ops.extend(ops[1..].iter().copied());
                if let Some(best) = self
                    .reading_runs
                    .iter()
                    .filter(|(_, _, op)| ops.contains(op))
                    .min()
                    .copied()
                {
                    for entry in &mut self.reading_runs {
                        if entry.2 == first_op {
                            entry.0 = best.0;
                            entry.1 = best.1;
                        }
                    }
                }
                if merged.level % 2 == 0 {
                    let parts = self.foreign_parts(&items, first_op);
                    self.languages.extend(parts);
                }
                merged_runs.insert(first_op, merged);
                runs.push(ops);
            }
            index = end + 1;
        }
        if merged_runs.is_empty() {
            return;
        }
        self.join_pieces(&spans);
        let mut kept_before = vec![0usize; self.ops.len() + 1];
        for (index, _) in self.ops.iter().enumerate() {
            kept_before[index + 1] = kept_before[index] + usize::from(!skip.contains(&index));
        }
        let mut remapped = vec![usize::MAX; self.ops.len()];
        let old_ops = std::mem::take(&mut self.ops);
        for (index, op) in old_ops.into_iter().enumerate() {
            if skip.contains(&index) {
                continue;
            }
            remapped[index] = self.ops.len();
            self.ops.push(match merged_runs.remove(&index) {
                Some(run) => Op::GlyphRun(run),
                None => op,
            });
        }
        self.artifacts.retain_mut(|artifact| {
            let range = kept_before[artifact.ops.start]..kept_before[artifact.ops.end];
            if range.is_empty() {
                false
            } else {
                artifact.ops = range;
                true
            }
        });
        self.split_rows.join(&runs);
        // a run that became part of another one stands right behind it here
        self.split_rows
            .follow(|op| kept_before[op] - usize::from(skip.contains(&op)));
        for part in &mut self.languages {
            part.op = kept_before[part.op];
        }
        for piece in &mut self.pieces {
            piece.ops = kept_before[piece.ops.start]..kept_before[piece.ops.end];
            if let Some(LinkPart {
                at: LinkAt::Op(op), ..
            }) = &mut piece.link
            {
                *op = kept_before[*op];
            }
        }
        self.reading_runs
            .retain(|(_, _, op)| !dropped_reading_ops.contains(op));
        for (_, _, op) in &mut self.reading_runs {
            if remapped[*op] != usize::MAX {
                *op = remapped[*op];
            }
        }
    }

    /// Makes one piece of those whose glyphs became one run. `spans` are the first and the last
    /// operation of each such run, in their order.
    fn join_pieces(&mut self, spans: &[(usize, usize)]) {
        let mut spans = spans.iter().peekable();
        let mut joined: Vec<Piece> = Vec::with_capacity(self.pieces.len());
        for piece in std::mem::take(&mut self.pieces) {
            let start = piece.ops.start;
            while spans.next_if(|&&(_, last)| last < start).is_some() {}
            let run = spans.peek().filter(|&&&(first, _)| first < start);
            match joined.last_mut() {
                Some(before) if run.is_some_and(|&&(first, _)| before.ops.contains(&first)) => {
                    before.absorb(piece);
                }
                _ => joined.push(piece),
            }
        }
        self.pieces = joined;
    }

    /// How many texts the page is expected to hold so far, and its text counts.
    fn texts_so_far(&self) -> (usize, [usize; 4]) {
        let (page, resources) = (self.page as usize, &self.resources);
        let counts = resources.text_counts.get(page).copied();
        let expected = resources.agreement.get(page).map_or(0, Vec::len);
        (expected, counts.unwrap_or_default())
    }

    /// Notes a piece of text of a cut table row, drawn by the operations from `start` on, or that
    /// the row holds something else.
    fn record_split_row(
        &mut self,
        primitive: &Primitive,
        (start, rank): (usize, usize),
        visible: BoxPx,
        (expected, mut counts): (usize, [usize; 4]),
        link: Option<String>,
    ) -> Result<()> {
        let attrs = attrs(primitive);
        let clip = attrs.clip_group.as_deref();
        let clip = clip.filter(|clip| clip.clip.is_some());
        let Some((table, row, column)) = clip.and_then(|clip| cell_of_clip(clip.id.as_deref()?))
        else {
            return Ok(());
        };
        let (text, slot) = match primitive {
            Primitive::Text(run) => (Some(&run.text), run.paint_clip.as_ref()),
            Primitive::GlyphRun(run) => (Some(&run.text), run.paint_clip.as_ref()),
            Primitive::Image(_) | Primitive::Shape(_) => (None, None),
            _ if attrs.chart.is_some() => (None, None),
            _ => return Ok(()),
        };
        let own = attrs.table.as_deref();
        let is_nested =
            own.is_some_and(|own| own.table_id != table || own.parent_table_id.is_some());
        // a cell that goes on in the next row is named by its first one, and only what stands in it
        // directly knows how far it goes
        let cell = attrs.cell.as_deref().filter(|_| !is_nested);
        let end = cell.map_or(u64::MAX, |cell| row.saturating_add(cell.row_span.max(1)));
        let is_plain = attrs.chart.is_none()
            && cell.is_some_and(|cell| cell.row_span <= 1 && cell.continuation != Some(true));
        let (Some(text), Some(key), true) = (text, LineKey::of(attrs), is_plain) else {
            self.split_rows.keep(table, row..end);
            return Ok(());
        };
        let mut runs = (start..self.ops.len())
            .filter(|index| matches!(self.ops[*index], Op::GlyphRun(_) | Op::Group { .. }));
        let (op, more) = (runs.next(), runs.next().is_some());
        let written = match op.map(|op| &self.ops[op]) {
            Some(Op::GlyphRun(run)) => Some(run),
            _ => None,
        };
        let sight = match (primitive, written) {
            _ if more || op.is_some() && written.is_none() => Sight::Unknown,
            _ if !super::text::has_letters(text) => Sight::Blank,
            (Primitive::GlyphRun(run), Some(written))
                if !has_effects(run) && !written.text.is_empty() =>
            {
                let visible =
                    slot.map_or(Ok(visible), |slot| super::text::in_slot(slot, visible))?;
                let context = &self.ops[start..op.unwrap_or(start)];
                let font = FontId::from_u32(run.font_id);
                self.resources
                    .sight(self.fonts, font, written, context, visible)
            }
            _ => Sight::Unknown,
        };
        // this painting may lack letters that the other one has
        let written = written.map_or_else(String::new, |run| run.text.clone());
        let (texts, now) = self.texts_so_far();
        for (count, now) in counts.iter_mut().zip(now) {
            *count = now - *count;
        }
        let piece = LinePiece {
            source: text.clone(),
            written,
            sight,
            link,
            op: op.filter(|_| !more),
            is_shared: false,
            rank,
            counts,
            expected: (texts > expected).then_some(expected),
        };
        let cell = ((table.to_owned(), row), column);
        self.split_rows.push(cell, key, piece);
        Ok(())
    }

    /// Records what `primitive` painted from the operation `start` on for the structure.
    fn record_piece(
        &mut self,
        primitive: &Primitive,
        scope: Scope<'_>,
        artifact: bool,
        rank: usize,
        start: usize,
    ) {
        let Some(tree) = &mut self.resources.tree else {
            return;
        };
        if artifact {
            return;
        }
        let attrs = attrs(primitive);
        let end = if self.ops[start..].iter().any(paints) {
            self.ops.len()
        } else {
            start
        };
        let scope_key = scope.key();
        let stand = tree.stand(attrs, &scope_key);
        let piece = Piece::new(primitive, attrs, &scope_key, stand, start..end, rank);
        match piece {
            Ok(piece) => self.pieces.push(piece),
            Err(stand) => {
                // the line a page break cuts a table with does not know what goes on from before
                let is_cut = matches!(primitive, Primitive::Line(line)
                    if line.role == Some(LineRole::TableCut));
                if !is_cut
                    && let Some(cell) = Piece::of_cell(stand, rank)
                    && !self
                        .cells
                        .last()
                        .is_some_and(|last| last.is_same_cell(&cell))
                {
                    self.cells.push(cell);
                }
            }
        }
    }

    fn assign_reading_indices(&mut self) -> Result<()> {
        self.reading_runs.sort_unstable();
        for (index, &(_, _, op)) in self.reading_runs.iter().enumerate() {
            let op = match &mut self.ops[op] {
                Op::Group { ops, .. } => &mut ops[0],
                op => op,
            };
            if let Op::GlyphRun(run) = op {
                run.reading_index = u32::try_from(index)
                    .map_err(|_| Error::ResourceLimit("too many PDF glyph runs".into()))?;
            }
        }
        Ok(())
    }

    pub(super) fn charge_paths(&mut self, segments: u64) -> Result<()> {
        self.paths_left = self
            .paths_left
            .checked_sub(segments)
            .ok_or_else(|| Error::Render("page exceeds its path segment budget".into()))?;
        Ok(())
    }

    pub(super) fn warn(&mut self, kind: PdfWarningKind) {
        self.resources.warnings.push(PdfWarning {
            page: Some(self.page),
            kind,
        });
    }

    pub(super) fn warn_unmapped_text(&mut self) {
        if !self.warned_unmapped_text {
            self.warned_unmapped_text = true;
            self.warn(PdfWarningKind::TextUnmapped);
        }
    }

    pub(super) fn add_text_counts(&mut self, counts: [usize; 4]) {
        let page = self.page as usize;
        if self.resources.text_counts.len() <= page {
            self.resources.text_counts.resize_with(page + 1, || [0; 4]);
        }
        for (total, count) in self.resources.text_counts[page].iter_mut().zip(counts) {
            *total += count;
        }
    }

    pub(super) fn count_unmapped_run(&mut self, text: &str) {
        self.add_text_counts(super::text::text_counts(text, &[]));
    }

    pub(super) fn note_unmapped_text(&mut self, is_leader: bool) {
        if is_leader {
            return;
        }
        self.resources.unmapped_runs += 1;
        self.resources.unmapped_pages.insert(self.page);
        self.warn_unmapped_text();
    }

    pub(super) fn record_agreement(
        &mut self,
        text: Option<&str>,
        frame: BoxPx,
        baseline: f32,
        inked: bool,
        attrs: &DocAttrs,
    ) {
        if !self.resources.collect_agreement {
            return;
        }
        let ink = inked.then(|| {
            let x0 = (frame.x * PT).floor().max(0.0) as i64;
            let y0 = (frame.y * PT).floor().max(0.0) as i64;
            let x1 = ((frame.x + frame.w) * PT)
                .ceil()
                .min((self.bounds.w * PT).floor()) as i64;
            let y1 = ((frame.y + frame.h) * PT)
                .ceil()
                .min((self.bounds.h * PT).floor()) as i64;
            (x1 > x0 && y1 > y0).then_some([x0, y0, x1, y1, 1])
        });
        let ink = ink.flatten();
        if text.is_none() && ink.is_none() {
            return;
        }
        let page = self.page as usize;
        if self.resources.agreement.len() <= page {
            self.resources.agreement.resize_with(page + 1, Vec::new);
        }
        self.resources.agreement[page].push(AgreementRun {
            baseline,
            top: frame.y,
            bottom: frame.y + frame.h,
            left: frame.x,
            right: frame.x + frame.w,
            text: text.unwrap_or_default().to_owned(),
            ink,
            cell: attrs.cell.clone(),
            list_marker: attrs.list_marker == Some(true),
            note_ref: attrs.note_ref.is_some(),
        });
    }

    #[cfg(test)]
    fn primitive(
        &mut self,
        primitive: &Primitive,
        scope: Scope<'_>,
        reading_index: usize,
        artifact: Option<ArtifactKind>,
    ) -> Result<()> {
        self.primitive_shared(primitive, scope, reading_index, artifact, true)
    }

    fn primitive_shared(
        &mut self,
        primitive: &Primitive,
        scope: Scope<'_>,
        reading_index: usize,
        artifact: Option<ArtifactKind>,
        emit_clip: bool,
    ) -> Result<()> {
        let attrs = attrs(primitive);
        let group = attrs.clip_group.as_deref();
        let bounds = self.bounds;
        let group_clip = group.and_then(|group| group.clip.as_ref());
        let visible = match self.visible(primitive)? {
            Some(visible) => visible,
            None if group_clip.is_some() => {
                self.merge_events.push(MergeEvent::Barrier);
                return Ok(());
            }
            None => bounds,
        };
        let (own, hidden) = match primitive {
            Primitive::Text(run) => (run.opacity.as_ref(), run.hidden),
            Primitive::GlyphRun(run) => (run.opacity.as_ref(), run.hidden),
            Primitive::Line(line) => (line.opacity.as_ref(), false),
            Primitive::Image(image) => (image.opacity.as_ref(), false),
            _ => (None, false),
        };
        let opacity = optional(own, if hidden { 0.4 } else { 1.0 })?.clamp(0.0, 1.0)
            * optional(attrs.primitive_opacity.as_ref(), 1.0)?.clamp(0.0, 1.0)
            * optional(group.and_then(|group| group.opacity.as_ref()), 1.0)?.clamp(0.0, 1.0);
        let start = self.ops.len();
        let texts = self.texts_so_far();
        self.ops.push(Op::PushState);
        if emit_clip && group_clip.is_some() {
            self.ops.push(clip(visible.path()));
        }
        let link_box = match primitive {
            Primitive::Text(run) => self.text_run(run, visible, opacity, reading_index)?,
            Primitive::GlyphRun(run) => self.glyph_run(run, visible, opacity, reading_index)?,
            Primitive::Rect(rect) => {
                let frame = BoxPx::read(&rect.x, &rect.y, &rect.w, &rect.h)?;
                self.ops
                    .push(fill(frame.path(), paint(&rect.fill, opacity)?));
                Some(frame)
            }
            Primitive::Line(line) => {
                self.rule(line, opacity)?;
                None
            }
            Primitive::Image(image) => self.image(image, scope, opacity)?,
            Primitive::Shape(shape) => self.shape(shape, scope, opacity)?,
            Primitive::Decoration(decoration) => {
                self.decoration(decoration, opacity)?;
                None
            }
        };
        self.ops.push(Op::PopState);
        self.record_merge_event(primitive, scope, artifact.clone(), start);
        self.record_piece(primitive, scope, artifact.is_some(), reading_index, start);
        let is_text = matches!(scope, Scope::Body) && artifact.is_none();
        let page_field = matches!(scope, Scope::HeaderFooter(_))
            && attrs.field.as_ref().is_some_and(|field| {
                [&field.category, &field.r#type]
                    .into_iter()
                    .flatten()
                    .any(|value| value.eq_ignore_ascii_case("PAGE"))
            });
        if let Some(kind) = if page_field {
            Some(ArtifactKind::PageNumber)
        } else {
            artifact
        } {
            self.artifacts.push(Artifact {
                ops: start..self.ops.len(),
                kind,
            });
        }
        let mut link_to = None;
        if let Some(frame) = link_box {
            let frame = frame.intersect(visible);
            let link = if let Some(href) = &attrs.href {
                self.link(href, frame)
            } else if matches!(scope, Scope::Body) && attrs.field.is_some() {
                self.resources
                    .navigation
                    .field_link(self.page, attrs, frame)
            } else {
                None
            };
            link_to = link.as_ref().map(|link| match &link.to {
                LinkTo::Uri(uri) => uri.clone(),
                LinkTo::Bookmark(bookmark) => format!("#{bookmark}"),
            });
            self.record_link(link, start);
        }
        if is_text {
            self.record_split_row(primitive, (start, reading_index), visible, texts, link_to)?;
        }
        Ok(())
    }

    /// Gives the link to the piece that the operations from `start` on make.
    fn record_link(&mut self, link: Option<LinkPart>, start: usize) {
        let last = self.pieces.last_mut();
        if let Some(piece) = last.filter(|piece| piece.ops.start == start) {
            piece.link = link;
        }
    }

    fn link(&mut self, href: &str, frame: BoxPx) -> Option<LinkPart> {
        let href = href.trim();
        if frame.w == 0.0 || frame.h == 0.0 {
            return None;
        }
        if let Some(name) = href.strip_prefix('#') {
            return Some(self.resources.navigation.link(self.page, name, frame));
        }
        let allowed = href.split_once(':').is_some_and(|(scheme, _)| {
            ["http", "https", "mailto"]
                .iter()
                .any(|allowed| scheme.eq_ignore_ascii_case(allowed))
        });
        let target = if allowed && !href.chars().any(char::is_control) {
            LinkTarget::Uri(href.to_owned())
        } else {
            // One link is drawn in many pieces.
            if self.rejected_links.insert(href.to_owned()) {
                self.warn(PdfWarningKind::LinkSchemeRejected);
            }
            return None;
        };
        self.ops.push(Op::Link {
            rects: vec![frame.rect()],
            target,
        });
        Some(LinkPart {
            to: LinkTo::Uri(href.to_owned()),
            at: LinkAt::Op(self.ops.len() - 1),
        })
    }

    fn rule(&mut self, rule: &LinePrimitive, opacity: f32) -> Result<()> {
        let dash = rule
            .dash
            .as_ref()
            .map(|array| array.iter().map(number).collect())
            .transpose()?;
        self.border(
            [
                (number(&rule.x1)?, number(&rule.y1)?),
                (number(&rule.x2)?, number(&rule.y2)?),
            ],
            number(&rule.stroke_width)?.max(0.5),
            rule.border_style.unwrap_or(DisplayBorderStyle::Solid),
            dash,
            paint(&rule.color, opacity)?,
        )
    }

    fn decoration(&mut self, deco: &DecorationPrimitive, opacity: f32) -> Result<()> {
        let frame = BoxPx::read(&deco.x, &deco.y, &deco.w, &deco.h)?;
        let paint = paint(&deco.color, opacity)?;
        let style = deco.attrs.style.unwrap_or(DisplayBorderStyle::Solid);
        if style != DisplayBorderStyle::Solid || deco.dashed || deco.dotted {
            let y = frame.y + frame.h / 2.0;
            let width = frame.h.max(1.0);
            let unit = (width * 2.0).round().max(2.0);
            let dash = (style == DisplayBorderStyle::Solid)
                .then(|| vec![if deco.dotted { width } else { unit }, unit]);
            self.border(
                [(frame.x, y), (frame.x + frame.w, y)],
                width,
                style,
                dash,
                paint,
            )
        } else {
            self.ops.push(fill(frame.path(), paint));
            Ok(())
        }
    }

    fn page_border(&mut self, border: &PageBorderPrimitive) -> Result<()> {
        let BoxPx { x, y, w, h } = BoxPx::read(&border.x, &border.y, &border.w, &border.h)?;
        for (side, points) in [
            (&border.top, [(x, y), (x + w, y)]),
            (&border.right, [(x + w, y), (x + w, y + h)]),
            (&border.bottom, [(x, y + h), (x + w, y + h)]),
            (&border.left, [(x, y), (x, y + h)]),
        ] {
            let Some(side) = side else { continue };
            let style = match side.style.as_str() {
                "solid" => DisplayBorderStyle::Solid,
                "double" => DisplayBorderStyle::Double,
                "dotted" => DisplayBorderStyle::Dotted,
                "dashed" => DisplayBorderStyle::Dashed,
                "groove" => DisplayBorderStyle::Groove,
                "ridge" => DisplayBorderStyle::Ridge,
                "inset" => DisplayBorderStyle::Inset,
                "outset" => DisplayBorderStyle::Outset,
                other => {
                    return Err(Error::Render(format!(
                        "unsupported page border style {other}"
                    )));
                }
            };
            self.border(
                points,
                number(&side.width)?.max(0.5),
                style,
                None,
                paint(&side.color, 1.0)?,
            )?;
        }
        Ok(())
    }

    fn border(
        &mut self,
        [start, end]: [(f32, f32); 2],
        width: f32,
        style: DisplayBorderStyle,
        dash: Option<Vec<f32>>,
        paint: ooxml_pdf::Paint,
    ) -> Result<()> {
        use DisplayBorderStyle::*;
        let thin = (width / 3.0).max(0.5);
        let lanes: &[(f32, f32)] = match style {
            Double => &[(-width / 2.0, thin), (width / 2.0, thin)],
            Triple => &[(-width, thin), (0.0, thin), (width, thin)],
            ThinThick => &[
                (-width * 0.45, (width * 0.25).max(0.5)),
                (width * 0.3, (width * 0.55).max(0.75)),
            ],
            ThickThin => &[
                (-width * 0.3, (width * 0.55).max(0.75)),
                (width * 0.45, (width * 0.25).max(0.5)),
            ],
            _ => &[],
        };
        if !lanes.is_empty() {
            let (dx, dy) = (end.0 - start.0, end.1 - start.1);
            let length = dx.hypot(dy);
            for &(offset, width) in lanes {
                let shift = |(x, y)| {
                    if length == 0.0 {
                        (x, y)
                    } else {
                        (x - dy / length * offset, y + dx / length * offset)
                    }
                };
                self.ops.push(Op::StrokePath {
                    path: line(shift(start), shift(end)),
                    stroke: stroke(width, None)?,
                    paint: paint.clone(),
                });
            }
            return Ok(());
        }
        if matches!(style, Wave | DoubleWave | Groove | Ridge | Inset | Outset) {
            self.warn(PdfWarningKind::EffectDropped);
        }
        let dash = dash.or_else(|| match style {
            Dotted => Some(vec![width.max(1.0), (width * 1.5).max(1.5)]),
            Dashed => Some(vec![(width * 4.0).max(2.0), (width * 2.0).max(2.0)]),
            DashDot => Some(vec![width * 4.0, width * 1.5, width, width * 1.5]),
            DashDotDot => Some(vec![
                width * 4.0,
                width * 1.5,
                width,
                width * 1.5,
                width,
                width * 1.5,
            ]),
            _ => None,
        });
        self.ops.push(Op::StrokePath {
            path: line(start, end),
            stroke: stroke(width, dash)?,
            paint,
        });
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::pdf::tests::shape;

    #[test]
    fn shapes_share_the_pages_path_budget() {
        let mut resources = Resources::new(None, None, None);
        let fonts = Default::default();
        let chains = Default::default();
        let bounds = BoxPx::new(0.0, 0.0, 96.0, 96.0).unwrap();
        let mut page = Painter::new(bounds, 0, &fonts, &chains, &mut resources);
        let primitive: Primitive = serde_json::from_value(shape(10, 10)).unwrap();
        page.charge_paths(page.paths_left - 4).unwrap();
        page.primitive(&primitive, Scope::Body, 0, None).unwrap();
        assert!(matches!(
            page.primitive(&primitive, Scope::Body, 1, None),
            Err(Error::Render(error)) if error.contains("path segment budget")
        ));
        let mut next = Painter::new(bounds, 1, &fonts, &chains, &mut resources);
        next.primitive(&primitive, Scope::Body, 0, None).unwrap();
    }
}
