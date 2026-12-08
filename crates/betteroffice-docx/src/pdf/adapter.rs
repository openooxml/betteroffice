use std::collections::{HashMap, HashSet};

use docx_layout::display_list::{
    DecorationPrimitive, DisplayBorderStyle, DisplayPage, DocAttrs, LinePrimitive,
    PageBorderPrimitive, PageBorderZOrder, Primitive,
};
use docx_layout::text_placement::{FontChains, FontSpecCache};
use ooxml_pdf::{Artifact, ArtifactKind, LinkTarget, Metadata, Op, Page};
use ooxml_text::{FontId, FontStore};

use super::budget::MAX_IMAGE_CACHE_BYTES;
use super::geometry::{BoxPx, PT, clip, fill, line, number, optional, paint, stroke};
use super::pictures::{PagePictures, Picture, PictureKey};
use super::{PdfWarning, PdfWarningKind};
use crate::{Error, Result};

pub(super) struct AgreementRun {
    pub page: u32,
    pub baseline: f32,
    pub text: String,
    pub ink: Option<[i64; 5]>,
}

pub(super) struct Resources<'a> {
    pub document: ooxml_pdf::Document,
    pub warnings: Vec<PdfWarning>,
    pub fonts: HashMap<FontId, ooxml_pdf::FontId>,
    pub pictures: HashMap<PictureKey, Picture>,
    pub image_bytes_left: u64,
    pub registered_images: Option<&'a HashMap<String, Vec<u8>>>,
    pub agreement: Vec<Vec<AgreementRun>>,
    pub collect_agreement: bool,
    pub unmapped_runs: usize,
    pub unmapped_pages: HashSet<u32>,
}

impl<'a> Resources<'a> {
    pub(super) fn new(
        lang: Option<String>,
        metadata: Option<Metadata>,
        registered_images: Option<&'a HashMap<String, Vec<u8>>>,
    ) -> Self {
        Self {
            document: ooxml_pdf::Document {
                pages: Vec::new(),
                fonts: Vec::new(),
                images: Vec::new(),
                outline: Vec::new(),
                lang,
                metadata,
            },
            warnings: Vec::new(),
            fonts: HashMap::new(),
            pictures: HashMap::new(),
            image_bytes_left: MAX_IMAGE_CACHE_BYTES,
            registered_images,
            agreement: Vec::new(),
            collect_agreement: false,
            unmapped_runs: 0,
            unmapped_pages: HashSet::new(),
        }
    }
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
    missing_destinations: HashSet<String>,
    warned_unmapped_text: bool,
    bounds: BoxPx,
    artifacts: Vec<Artifact>,
}

#[derive(Clone, Copy)]
pub(super) enum Scope<'a> {
    Body,
    HeaderFooter(&'a str),
    Notes(bool),
}

pub(super) fn paint_page(
    page: &DisplayPage,
    index: u32,
    fonts: &FontStore,
    chains: &FontChains,
    resources: &mut Resources<'_>,
) -> Result<Page> {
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
    painter.assign_reading_indices()?;
    Ok(Page {
        width: rect.width,
        height: rect.height,
        label: page.page_label.clone(),
        ops: painter.ops,
        artifacts: painter.artifacts,
    })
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

impl<'a, 'r> Painter<'a, 'r> {
    pub(super) fn new(
        bounds: BoxPx,
        page: u32,
        fonts: &'a FontStore,
        chains: &'a FontChains,
        resources: &'a mut Resources<'r>,
    ) -> Self {
        Self {
            resources,
            fonts,
            chains,
            specs: FontSpecCache::default(),
            page,
            missing_destinations: HashSet::new(),
            warned_unmapped_text: false,
            bounds,
            ops: Vec::new(),
            pictures: PagePictures::default(),
            glyphs_left: super::budget::MAX_PAGE_GLYPHS,
            reading_runs: Vec::new(),
            paths_left: super::budget::page_path_segments(bounds.w, bounds.h),
            artifacts: Vec::new(),
        }
    }

    fn region(
        &mut self,
        primitives: &[Primitive],
        scope: Scope<'_>,
        offset: usize,
        artifact: Option<ArtifactKind>,
    ) -> Result<()> {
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
            page: self.page,
            baseline,
            text: text.unwrap_or_default().to_owned(),
            ink,
        });
    }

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
            None if group_clip.is_some() => return Ok(()),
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
        if let (Some(href), Some(frame)) = (&attrs.href, link_box) {
            self.link(href, frame.intersect(visible));
        }
        Ok(())
    }

    fn link(&mut self, href: &str, frame: BoxPx) {
        let href = href.trim();
        if frame.w == 0.0 || frame.h == 0.0 {
            return;
        }
        if let Some(name) = href.strip_prefix('#') {
            if self.missing_destinations.insert(name.to_owned()) {
                self.warn(PdfWarningKind::DestinationMissing {
                    name: name.to_owned(),
                });
            }
            return;
        }
        let target = if href.split_once(':').is_some_and(|(scheme, _)| {
            ["http", "https", "mailto"]
                .iter()
                .any(|allowed| scheme.eq_ignore_ascii_case(allowed))
        }) {
            LinkTarget::Uri(href.to_owned())
        } else {
            self.warn(PdfWarningKind::LinkSchemeRejected);
            return;
        };
        self.ops.push(Op::Link {
            rects: vec![frame.rect()],
            target,
        });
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
