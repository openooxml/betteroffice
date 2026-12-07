use std::ops::Range;

use docx_layout::display_list::{ClipRect, GlyphRunPrimitive, TextRunPrimitive};
use docx_layout::text_placement::{
    PlacementEvent, PlacementGlyph, PreparedGlyphRun, PreparedText, place_glyph_run, place_text,
};
use ooxml_pdf::{Cluster, Embedding, Font, Glyph, GlyphRun, Op, TextMode};
use ooxml_text::embolden::EMBOLDEN_EM_PER_SIDE;
use ooxml_text::shape::shape_with_word_features;
use ooxml_text::{FontId, ShapeDirection};

use super::PdfWarningKind;
use super::adapter::Painter;
use super::geometry::{
    BoxPx, PT, clip, finite, number, optional, paint, point, stroke, transform, transformed_bounds,
    visual,
};
use crate::{Error, Result};

struct Segment {
    font: FontId,
    size: f32,
    bold: bool,
    fill: String,
    glyphs: Vec<PlacementGlyph>,
}

struct Placement {
    segments: Vec<Segment>,
    charge: u64,
    opacity: f32,
}

impl Placement {
    fn new(opacity: f32) -> Self {
        Self {
            segments: Vec::new(),
            charge: 0,
            opacity,
        }
    }

    fn emit(&mut self, event: PlacementEvent<'_>) -> std::result::Result<(), String> {
        match event {
            PlacementEvent::Charge(count) => {
                self.charge = self.charge.saturating_add(count);
                if self.charge > 1_000_000 {
                    return Err("PDF text placement exceeds the glyph budget".into());
                }
            }
            PlacementEvent::LeaderFill(color) => {
                paint(color, self.opacity).map_err(|error| error.to_string())?;
            }
            PlacementEvent::Segment(segment) => self.segments.push(Segment {
                font: segment.font,
                size: segment.size,
                bold: segment.synthetic_bold,
                fill: segment.fill.to_owned(),
                glyphs: Vec::new(),
            }),
            PlacementEvent::Glyph(glyph) => {
                if ![glyph.x, glyph.y, glyph.advance]
                    .into_iter()
                    .all(f32::is_finite)
                {
                    return Err("non-finite PDF glyph coordinate".into());
                }
                self.segments
                    .last_mut()
                    .ok_or_else(|| "PDF glyph placement requires a segment".to_owned())?
                    .glyphs
                    .push(glyph);
            }
        }
        Ok(())
    }
}

impl Painter<'_, '_> {
    pub(super) fn text_run(
        &mut self,
        run: &TextRunPrimitive,
        visible: BoxPx,
        opacity: f32,
        reading_index: u32,
    ) -> Result<Option<BoxPx>> {
        if run.text.is_empty() {
            return Ok(None);
        }
        let font = self.specs.font(&run.font).map_err(Error::Render)?;
        let size = font.size();
        let baseline = number(&run.baseline_y)?;
        let frame = BoxPx::new(
            number(&run.x)?,
            baseline - size * 0.8,
            number(&run.width)?.max(0.0),
            size * 1.2,
        )?;
        let visible = self.text_clip(run.paint_clip.as_ref(), visible)?;
        let scale = horizontal_scale(run.horizontal_scale.as_ref())?;
        let transform_value = visual(frame, run.rotation_deg.as_ref(), scale, 1.0, frame.x)?;
        transform(&mut self.ops, transform_value);
        let mut placement = Placement::new(opacity);
        let prepared =
            PreparedText::new(run, &font, |event| placement.emit(event)).map_err(Error::Render)?;
        place_text(&prepared, self.fonts, self.chains, |event| {
            placement.emit(event)
        })
        .map_err(Error::Render)?;
        self.text_warnings(
            run.text_shadow.is_some(),
            run.text_outline
                || run.emphasis_mark.is_some()
                || run.text_effect.is_some()
                || run.attrs.modern_effects.is_some(),
        );
        let leader = run
            .attrs
            .leader_glyphs
            .as_deref()
            .filter(|_| prepared.is_leader());
        let (baseline, rtl) = match leader {
            Some(leader) => (optional(leader.baseline_y.as_ref(), baseline)?, leader.rtl),
            None => (baseline, run.rtl),
        };
        let level = u8::from(rtl == Some(true));
        self.emit_text(placement, &run.text, baseline, level, reading_index)?;
        Ok(Some(
            transformed_bounds(frame, transform_value)?.intersect(visible),
        ))
    }

    pub(super) fn glyph_run(
        &mut self,
        run: &GlyphRunPrimitive,
        visible: BoxPx,
        opacity: f32,
        reading_index: u32,
    ) -> Result<Option<BoxPx>> {
        let mut placement = Placement::new(opacity);
        let Some(prepared) =
            PreparedGlyphRun::new(run, |event| placement.emit(event)).map_err(Error::Render)?
        else {
            return Ok(None);
        };
        place_glyph_run(&prepared, |event| placement.emit(event)).map_err(Error::Render)?;
        let size = run.size as f32;
        let baseline = run.glyphs[0].y as f32;
        let (mut left, mut right) = (f32::INFINITY, f32::NEG_INFINITY);
        for glyph in &placement.segments[0].glyphs {
            left = left.min(glyph.x);
            right = right.max(finite(glyph.x + glyph.advance)?);
        }
        let frame = BoxPx::new(
            left,
            baseline - size * 0.8,
            (right - left).max(0.0),
            size * 1.2,
        )?;
        let visible = self.text_clip(run.paint_clip.as_ref(), visible)?;
        let scale = horizontal_scale(run.horizontal_scale.as_ref())?;
        let transform_value = visual(frame, run.rotation_deg.as_ref(), scale, 1.0, frame.x)?;
        transform(&mut self.ops, transform_value);
        self.text_warnings(
            run.text_shadow.is_some(),
            run.text_outline
                || run.emphasis_mark.is_some()
                || run.text_effect.is_some()
                || run.attrs.modern_effects.is_some()
                || run.attrs.leader_glyphs.is_some(),
        );
        let level = u8::from(run.rtl == Some(true));
        self.emit_text(placement, &run.text, baseline, level, reading_index)?;
        Ok(Some(
            transformed_bounds(frame, transform_value)?.intersect(visible),
        ))
    }

    fn text_clip(&mut self, slot: Option<&ClipRect>, visible: BoxPx) -> Result<BoxPx> {
        let Some(slot) = slot else { return Ok(visible) };
        let x = optional(slot.x.as_ref(), 0.0)?;
        let width = optional(slot.w.as_ref(), 0.0)?.max(0.0);
        let frame = BoxPx::new(x, visible.y, width, visible.h)?.intersect(visible);
        self.ops.push(clip(frame.path()));
        Ok(frame)
    }

    fn text_warnings(&mut self, shadow: bool, effects: bool) {
        if shadow {
            self.warn(PdfWarningKind::TextShadowDropped);
        }
        if effects {
            self.warn(PdfWarningKind::EffectDropped);
        }
    }

    fn embed_font(&mut self, id: FontId) -> Result<Option<ooxml_pdf::FontId>> {
        if let Some(&known) = self.resources.fonts.get(&id) {
            return Ok(known);
        }
        let face = Font {
            data: self
                .fonts
                .font_bytes(id)
                .map_err(|error| Error::Font(error.to_string()))?
                .into(),
            index: 0,
            coords: Vec::new(),
        };
        let id_in_pdf = if ooxml_pdf::font_embedding(&face).map_err(super::pdf_error)?
            == Embedding::Forbidden
        {
            None
        } else {
            let index = u32::try_from(self.resources.document.fonts.len())
                .map_err(|_| Error::ResourceLimit("too many PDF fonts".into()))?;
            self.resources.document.fonts.push(face);
            Some(ooxml_pdf::FontId(index))
        };
        self.resources.fonts.insert(id, id_in_pdf);
        Ok(id_in_pdf)
    }

    fn emit_text(
        &mut self,
        placement: Placement,
        text: &str,
        baseline: f32,
        level: u8,
        reading_index: u32,
    ) -> Result<()> {
        let single = placement.segments.len() == 1;
        for mut segment in placement.segments {
            let Some(first) = segment.glyphs.first() else {
                continue;
            };
            let origin = point(first.x, baseline);
            let range = if single {
                0..text.len()
            } else {
                source_span(&segment)
            };
            let source = text
                .get(range.clone())
                .ok_or_else(|| Error::Render("invalid PDF segment source range".into()))?;
            let font = if let Some(font) = self.embed_font(segment.font)? {
                font
            } else {
                let font = self.substitute(&mut segment, source, range.start, baseline, level)?;
                self.warn(PdfWarningKind::FontSubstituted);
                font
            };
            let mut glyphs = Vec::with_capacity(segment.glyphs.len());
            let mut clusters: Vec<Cluster> = Vec::new();
            for glyph in segment.glyphs {
                let id = u16::try_from(glyph.id)
                    .map_err(|_| Error::Render(format!("invalid PDF glyph id {}", glyph.id)))?;
                let index = glyphs.len() as u32;
                let range = glyph.source.map_or(0..0, |source| {
                    (source.start - range.start) as u32..(source.end - range.start) as u32
                });
                if let Some(cluster) = clusters.last_mut().filter(|cluster| cluster.text == range) {
                    cluster.glyphs.end = index + 1;
                } else {
                    clusters.push(Cluster {
                        glyphs: index..index + 1,
                        text: range,
                    });
                }
                let position = point(glyph.x, glyph.y);
                glyphs.push(Glyph {
                    id,
                    x: finite(position.x - origin.x)?,
                    y: finite(position.y - origin.y)?,
                    advance: finite(glyph.advance * PT)?,
                });
            }
            let mode = if segment.bold {
                TextMode::FillStroke(stroke(segment.size * EMBOLDEN_EM_PER_SIDE * 2.0, None)?)
            } else {
                TextMode::Fill
            };
            self.ops.push(Op::GlyphRun(GlyphRun {
                font,
                size: finite(segment.size * PT)?,
                origin,
                glyphs,
                clusters,
                text: source.to_owned(),
                level,
                paint: paint(&segment.fill, placement.opacity)?,
                mode,
                reading_index,
            }));
        }
        Ok(())
    }

    fn substitute(
        &mut self,
        segment: &mut Segment,
        text: &str,
        offset: usize,
        baseline: f32,
        level: u8,
    ) -> Result<ooxml_pdf::FontId> {
        let unavailable = || {
            Error::Font(format!(
                "font {} cannot be embedded and has no PDF substitute for this text",
                segment.font.to_u32(),
            ))
        };
        let font = FontId::base_latin(
            segment.bold || self.fonts.face_is_bold(segment.font).unwrap_or(false),
            false,
        );
        if font == segment.font
            || text.is_empty()
            || !text
                .chars()
                .all(|ch| self.fonts.glyph_id(font, ch).is_ok_and(|id| id.is_some()))
        {
            return Err(unavailable());
        }
        let font_id = self.embed_font(font)?.ok_or_else(unavailable)?;
        let direction = if level % 2 == 0 {
            ShapeDirection::Ltr
        } else {
            ShapeDirection::Rtl
        };
        let shaped =
            shape_with_word_features(self.fonts, font, text, segment.size, &[], direction, None)
                .map_err(|error| Error::Font(error.to_string()))?;
        let mut boundaries: Vec<_> = shaped.iter().map(|glyph| glyph.cluster as usize).collect();
        boundaries.push(text.len());
        boundaries.sort_unstable();
        boundaries.dedup();
        let mut pen = segment.glyphs[0].x;
        segment.glyphs = shaped
            .into_iter()
            .map(|glyph| {
                let start = glyph.cluster as usize;
                let source = boundaries
                    .get(boundaries.partition_point(|&boundary| boundary <= start))
                    .map(|&end| offset + start..offset + end);
                let placed = PlacementGlyph {
                    id: glyph.glyph_id,
                    x: pen + glyph.x_offset,
                    y: baseline - glyph.y_offset,
                    advance: glyph.x_advance,
                    source,
                };
                pen += glyph.x_advance;
                placed
            })
            .collect();
        segment.bold = false;
        Ok(font_id)
    }
}

fn source_span(segment: &Segment) -> Range<usize> {
    let mut ranges = segment
        .glyphs
        .iter()
        .filter_map(|glyph| glyph.source.as_ref());
    let Some(first) = ranges.next() else {
        return 0..0;
    };
    ranges.fold(first.clone(), |span, range| {
        span.start.min(range.start)..span.end.max(range.end)
    })
}

fn horizontal_scale(scale: Option<&serde_json::Number>) -> Result<f32> {
    let scale = optional(scale, 100.0)? / 100.0;
    if scale <= 0.0 {
        return Err(Error::Render("horizontalScale must be positive".into()));
    }
    Ok(scale)
}
