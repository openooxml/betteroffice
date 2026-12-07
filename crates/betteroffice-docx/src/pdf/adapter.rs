use std::collections::HashMap;

use docx_layout::display_list::{
    DecorationPrimitive, DisplayBorderStyle, DisplayPage, DocAttrs, LinePrimitive,
    PageBorderPrimitive, PageBorderZOrder, Primitive,
};
use docx_layout::text_placement::{FontChains, FontSpecCache};
use ooxml_pdf::{Artifact, ArtifactKind, LinkTarget, Metadata, Op, Page};
use ooxml_text::{FontId, FontStore};

use super::geometry::{BoxPx, clip, fill, line, number, optional, paint, stroke};
use super::pictures::{Picture, PictureKey};
use super::{PdfWarning, PdfWarningKind};
use crate::{Error, Result};

pub(super) struct Resources<'a> {
    pub document: ooxml_pdf::Document,
    pub warnings: Vec<PdfWarning>,
    pub fonts: HashMap<FontId, Option<ooxml_pdf::FontId>>,
    pub pictures: HashMap<PictureKey, Picture>,
    pub registered_images: Option<&'a HashMap<String, Vec<u8>>>,
    #[cfg(feature = "raster")]
    pub vector_budget: ooxml_metafile::ReplayBudget,
    #[cfg(feature = "raster")]
    pub vector_pixels: u64,
    #[cfg(feature = "raster")]
    pub vector_work: u64,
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
            registered_images,
            #[cfg(feature = "raster")]
            vector_budget: ooxml_metafile::ReplayBudget::default(),
            #[cfg(feature = "raster")]
            vector_pixels: docx_raster::MAX_PAGE_IMAGE_PIXELS,
            #[cfg(feature = "raster")]
            vector_work: docx_raster::MAX_PAGE_SVG_WORK,
        }
    }
}

pub(super) struct Painter<'a, 'r> {
    pub resources: &'a mut Resources<'r>,
    pub fonts: &'a FontStore,
    pub chains: &'a FontChains,
    pub specs: FontSpecCache,
    pub ops: Vec<Op>,
    page: u32,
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
    let mut painter = Painter {
        resources,
        fonts,
        chains,
        specs: FontSpecCache::default(),
        page: index,
        bounds,
        ops: vec![fill(bounds.path(), paint("#ffffff", 1.0)?)],
        artifacts: Vec::new(),
    };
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
    for (index, primitive) in watermark.iter().enumerate() {
        painter.primitive(primitive, Scope::Body, index, None)?;
    }
    let mut next_index = page.primitives.len();
    for (region, kind) in [
        (&page.header, ArtifactKind::Header),
        (&page.footer, ArtifactKind::Footer),
    ] {
        if let Some(region) = region {
            for primitive in &region.primitives {
                painter.primitive(
                    primitive,
                    Scope::HeaderFooter(&region.r_id),
                    next_index,
                    Some(kind.clone()),
                )?;
                next_index += 1;
            }
        }
    }
    let mut reading_order: Vec<_> = (0..body.len()).collect();
    reading_order.sort_by_key(|&index| attrs(&body[index]).doc_start.unwrap_or(i64::MAX));
    let mut reading_indices = vec![0; body.len()];
    for (read, index) in reading_order.into_iter().enumerate() {
        reading_indices[index] = watermark_count + read;
    }
    for (primitive, reading_index) in body.iter().zip(reading_indices) {
        painter.primitive(primitive, Scope::Body, reading_index, None)?;
    }
    for area in &page.note_areas {
        let scope = Scope::Notes(area.kind.as_deref() == Some("endnote"));
        for primitive in area.separator_primitives.iter().chain(&area.primitives) {
            painter.primitive(primitive, scope, next_index, None)?;
            next_index += 1;
        }
    }
    for border in page
        .page_borders
        .iter()
        .filter(|border| border.z_order != Some(PageBorderZOrder::Back))
    {
        painter.page_border(border)?;
    }
    let rect = bounds.rect();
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

impl Painter<'_, '_> {
    pub(super) fn warn(&mut self, kind: PdfWarningKind) {
        self.resources.warnings.push(PdfWarning {
            page: Some(self.page),
            kind,
        });
    }

    fn primitive(
        &mut self,
        primitive: &Primitive,
        scope: Scope<'_>,
        reading_index: usize,
        artifact: Option<ArtifactKind>,
    ) -> Result<()> {
        let attrs = attrs(primitive);
        let (own, hidden) = match primitive {
            Primitive::Text(run) => (run.opacity.as_ref(), run.hidden),
            Primitive::GlyphRun(run) => (run.opacity.as_ref(), run.hidden),
            Primitive::Line(line) => (line.opacity.as_ref(), false),
            Primitive::Image(image) => (image.opacity.as_ref(), false),
            _ => (None, false),
        };
        let group = attrs.clip_group.as_deref();
        let opacity = optional(own, if hidden { 0.4 } else { 1.0 })?.clamp(0.0, 1.0)
            * optional(attrs.primitive_opacity.as_ref(), 1.0)?.clamp(0.0, 1.0)
            * optional(group.and_then(|group| group.opacity.as_ref()), 1.0)?.clamp(0.0, 1.0);
        let start = self.ops.len();
        self.ops.push(Op::PushState);
        let mut visible = self.bounds;
        if let Some(rect) = group.and_then(|group| group.clip.as_ref()) {
            let frame = BoxPx::new(
                optional(rect.x.as_ref(), 0.0)?,
                optional(rect.y.as_ref(), 0.0)?,
                optional(rect.w.as_ref(), 0.0)?.max(0.0),
                optional(rect.h.as_ref(), 0.0)?.max(0.0),
            )?;
            visible = visible.intersect(frame);
            self.ops.push(clip(visible.path()));
        }
        let reading_index = u32::try_from(reading_index)
            .map_err(|_| Error::ResourceLimit("too many PDF page primitives".into()))?;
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
        let page_field = attrs.field.as_ref().is_some_and(|field| {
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
        if frame.w == 0.0 || frame.h == 0.0 {
            return;
        }
        let target = if let Some(name) = href.strip_prefix('#') {
            self.warn(PdfWarningKind::DestinationMissing {
                name: name.to_owned(),
            });
            LinkTarget::Dest(name.to_owned())
        } else if href.split_once(':').is_some_and(|(scheme, _)| {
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
