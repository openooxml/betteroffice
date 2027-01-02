use std::ops::Range;

use ooxml_pdf::{Affine, Cluster, Embedding, Font, Glyph, GlyphRun, LineJoin, Op, Paint, TextMode};
use ooxml_text::embolden::EMBOLDEN_EM_PER_SIDE;
use ooxml_text::{FontId, SYNTHETIC_ITALIC_SHEAR};

use super::PdfWarningKind;
use super::adapter::Painter;
use super::geometry::{
    BoxPx, PT, clip, finite, number, optional, paint, point, rgba, stroke, transform,
    transformed_bounds, visual,
};
use super::{PdfAdapterError as Error, Result};
use crate::display_list::{ClipRect, GlyphRunPrimitive, TextRunPrimitive};
use crate::text_placement::{
    PlacementEvent, PlacementGlyph, PreparedGlyphRun, PreparedText, place_glyph_run, place_text,
};

struct Segment {
    font: FontId,
    size: f32,
    bold: bool,
    italic: bool,
    fill: String,
    glyphs: Vec<PlacementGlyph>,
}

struct EmitText<'a> {
    segments: Vec<Segment>,
    text: &'a str,
    field_levels: &'a [u8],
    baseline: f32,
    level: u8,
    is_leader: bool,
    reading_index: usize,
    opacity: f32,
}

struct Placement<'a> {
    segments: Vec<Segment>,
    glyphs_left: &'a mut u64,
    opacity: f32,
}

impl<'a> Placement<'a> {
    fn new(glyphs_left: &'a mut u64, opacity: f32) -> Self {
        Self {
            segments: Vec::new(),
            glyphs_left,
            opacity,
        }
    }

    fn emit(&mut self, event: PlacementEvent<'_>) -> std::result::Result<(), String> {
        match event {
            PlacementEvent::Charge(count) => {
                *self.glyphs_left = self.glyphs_left.checked_sub(count).ok_or_else(|| {
                    format!(
                        "page exceeds the {} painted glyph budget",
                        super::budget::MAX_PAGE_GLYPHS,
                    )
                })?;
            }
            PlacementEvent::LeaderFill(color) => {
                paint(color, self.opacity).map_err(|error| error.to_string())?;
            }
            PlacementEvent::Segment(segment) => self.segments.push(Segment {
                font: segment.font,
                size: segment.size,
                bold: segment.synthetic_bold,
                italic: segment.skew,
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
        reading_index: usize,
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
        let mut placement = Placement::new(&mut self.glyphs_left, opacity);
        let prepared =
            PreparedText::new(run, &font, |event| placement.emit(event)).map_err(Error::Render)?;
        place_text(&prepared, self.fonts, self.chains, |event| {
            placement.emit(event)
        })
        .map_err(Error::Render)?;
        let mut segments = placement.segments;
        if !prepared.field_levels.is_empty() {
            segments.sort_by_key(|segment| {
                segment
                    .glyphs
                    .first()?
                    .source
                    .as_ref()
                    .map(|range| range.start)
            });
        }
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
        let (baseline, level) = match leader {
            Some(leader) => (
                optional(leader.baseline_y.as_ref(), baseline)?,
                u8::from(leader.rtl == Some(true)),
            ),
            None => (
                baseline,
                run.attrs
                    .bidi_level
                    .unwrap_or(u8::from(run.rtl == Some(true))),
            ),
        };
        let painted = segments
            .iter()
            .any(|segment| segment.glyphs.iter().any(|glyph| glyph.id != 0));
        let unclipped = transformed_bounds(frame, transform_value)?;
        let frame = unclipped.intersect(visible);
        let height_clipped = unclipped.h - frame.h > 0.01;
        let (pdf_text, expected_text) = self.emit_text(EmitText {
            segments,
            text: &run.text,
            field_levels: &prepared.field_levels,
            baseline,
            level,
            is_leader: leader.is_some(),
            reading_index,
            opacity,
        })?;
        let drawn = match leader {
            Some(leader) => leader
                .glyph
                .as_deref()
                .is_some_and(|glyph| glyph.chars().any(|character| !character.is_whitespace())),
            None => expected_text
                .chars()
                .any(|character| !character.is_whitespace()),
        };
        self.record_agreement(
            if leader.is_some() {
                (!pdf_text.is_empty()).then_some(pdf_text.as_str())
            } else {
                Some(expected_text.as_str())
            },
            frame,
            baseline,
            painted && drawn && !height_clipped && dark_ink(&run.color, opacity),
            &run.attrs,
        );
        Ok(Some(frame))
    }

    pub(super) fn glyph_run(
        &mut self,
        run: &GlyphRunPrimitive,
        visible: BoxPx,
        opacity: f32,
        reading_index: usize,
    ) -> Result<Option<BoxPx>> {
        let mut placement = Placement::new(&mut self.glyphs_left, opacity);
        let Some(prepared) =
            PreparedGlyphRun::new(run, |event| placement.emit(event)).map_err(Error::Render)?
        else {
            if run
                .text
                .chars()
                .any(|character| !character.is_whitespace() && !is_default_ignorable(character))
            {
                self.note_unmapped_text(false);
            }
            self.count_unmapped_run(&run.text);
            return Ok(None);
        };
        place_glyph_run(&prepared, |event| placement.emit(event)).map_err(Error::Render)?;
        let segments = placement.segments;
        let size = run.size as f32;
        let baseline = run.glyphs[0].y as f32;
        let (mut left, mut right) = (f32::INFINITY, f32::NEG_INFINITY);
        for glyph in &segments[0].glyphs {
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
        let level = run
            .field_level_override()
            .or(run.attrs.bidi_level)
            .unwrap_or(u8::from(run.rtl == Some(true)));
        let painted = segments
            .iter()
            .any(|segment| segment.glyphs.iter().any(|glyph| glyph.id != 0));
        let unclipped = transformed_bounds(frame, transform_value)?;
        let frame = unclipped.intersect(visible);
        let height_clipped = unclipped.h - frame.h > 0.01;
        let (_, expected_text) = self.emit_text(EmitText {
            segments,
            text: &run.text,
            field_levels: &[],
            baseline,
            level,
            is_leader: false,
            reading_index,
            opacity,
        })?;
        self.record_agreement(
            Some(expected_text.as_str()),
            frame,
            baseline,
            painted
                && !height_clipped
                && expected_text
                    .chars()
                    .any(|character| !character.is_whitespace())
                && dark_ink(&run.color, opacity),
            &run.attrs,
        );
        Ok(Some(frame))
    }

    fn text_clip(&mut self, slot: Option<&ClipRect>, visible: BoxPx) -> Result<BoxPx> {
        let Some(slot) = slot else { return Ok(visible) };
        let frame = in_slot(slot, visible)?;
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

    fn embed_font(&mut self, id: FontId) -> Result<ooxml_pdf::FontId> {
        let owner = self
            .fonts
            .byte_owner(id)
            .map_err(|error| Error::Font(error.to_string()))?;
        if let Some(&known) = self.resources.fonts.get(&owner) {
            return Ok(known);
        }
        let face = Font {
            data: self
                .fonts
                .font_bytes(owner)
                .map_err(|error| Error::Font(error.to_string()))?
                .into(),
            index: 0,
            coords: Vec::new(),
        };
        if ooxml_pdf::font_embedding(&face).map_err(super::pdf_error)? == Embedding::Forbidden {
            return Err(Error::Font(format!(
                "font {} cannot be embedded",
                owner.to_u32()
            )));
        }
        let index = u32::try_from(self.resources.document.fonts.len())
            .map_err(|_| Error::ResourceLimit("too many PDF fonts".into()))?;
        self.resources.document.fonts.push(face);
        let id_in_pdf = ooxml_pdf::FontId(index);
        self.resources.fonts.insert(owner, id_in_pdf);
        Ok(id_in_pdf)
    }

    fn emit_text(&mut self, emit: EmitText<'_>) -> Result<(String, String)> {
        let EmitText {
            segments,
            text,
            field_levels,
            baseline,
            level,
            is_leader,
            reading_index,
            opacity,
        } = emit;
        let mut written = String::new();
        let mut expected_pieces: Vec<(usize, String)> = Vec::new();
        let mut written_spans: Vec<Range<usize>> = Vec::new();
        let mut counted_unmapped = false;
        let mut painted = false;
        let mut notdef = false;
        for segment in &segments {
            painted |= !segment.glyphs.is_empty();
            notdef |= segment.glyphs.iter().any(|glyph| glyph.id == 0);
        }
        for segment in segments {
            let Some(first) = segment.glyphs.first() else {
                continue;
            };
            let origin = point(first.x, baseline);
            let range = source_span(&segment, text).unwrap_or_default();
            let scale = self
                .fonts
                .advance_scale(segment.font)
                .map_err(|error| Error::Font(error.to_string()))?;
            let shear = if segment.italic {
                -SYNTHETIC_ITALIC_SHEAR
            } else {
                0.0
            };
            let font = self.embed_font(segment.font)?;
            let mut glyphs = Vec::with_capacity(segment.glyphs.len());
            let mut clusters: Vec<Cluster> = Vec::new();
            for glyph in segment.glyphs {
                let id = u16::try_from(glyph.id)
                    .map_err(|_| Error::Render(format!("invalid PDF glyph id {}", glyph.id)))?;
                let index = glyphs.len() as u32;
                if let (Some(source), Some(range)) = (glyph.source, &range) {
                    let start = u32::try_from(source.start - range.start)
                        .map_err(|_| Error::ResourceLimit("PDF glyph source is too long".into()))?;
                    let end = u32::try_from(source.end - range.start)
                        .map_err(|_| Error::ResourceLimit("PDF glyph source is too long".into()))?;
                    if let Some(cluster) = clusters
                        .last_mut()
                        .filter(|last| start < last.text.end && last.text.start < end)
                    {
                        cluster.glyphs.end = index + 1;
                        cluster.text.start = cluster.text.start.min(start);
                        cluster.text.end = cluster.text.end.max(end);
                    } else {
                        clusters.push(Cluster {
                            glyphs: index..index + 1,
                            text: start..end,
                        });
                    }
                }
                let position = point(glyph.x, glyph.y);
                let dy = position.y - origin.y;
                // Cancel the horizontal displacement introduced by the segment-level
                // shear anchored at `origin.y` so off-baseline glyphs (such as GPOS
                // combining marks) preserve their supplied anchor positions, matching
                // Canvas, PNG, and native output.
                glyphs.push(Glyph {
                    id,
                    x: finite((position.x - origin.x - shear * dy) / scale)?,
                    y: finite(dy)?,
                    advance: finite(glyph.advance * PT / scale)?,
                });
            }
            let glyph_count = glyphs.len() as u32;
            let (mut clusters, mut run_text, source_start) = match range {
                Some(span) => {
                    let mut text_ranges: Vec<_> =
                        clusters.iter().map(|cluster| &cluster.text).collect();
                    text_ranges.sort_unstable_by_key(|range| range.start);
                    let overlaps = text_ranges
                        .windows(2)
                        .any(|pair| pair[0].end > pair[1].start);
                    let mut end = 0;
                    let mut covered = !clusters.is_empty();
                    for cluster in &clusters {
                        if cluster.glyphs.start != end {
                            covered = false;
                            break;
                        }
                        end = cluster.glyphs.end;
                    }
                    covered = covered && end == glyph_count;
                    if overlaps || !covered {
                        let len = u32::try_from(span.end - span.start).map_err(|_| {
                            Error::ResourceLimit("PDF glyph source is too long".into())
                        })?;
                        (
                            vec![Cluster {
                                glyphs: 0..glyph_count,
                                text: 0..len,
                            }],
                            text[span.clone()].to_owned(),
                            span.start,
                        )
                    } else {
                        (clusters, text[span.clone()].to_owned(), span.start)
                    }
                }
                None => {
                    if text.chars().any(|character| {
                        !character.is_whitespace() && !is_default_ignorable(character)
                    }) {
                        counted_unmapped = true;
                        self.note_unmapped_text(is_leader);
                    }
                    (
                        vec![Cluster {
                            glyphs: 0..glyph_count,
                            text: 0..0,
                        }],
                        String::new(),
                        usize::MAX,
                    )
                }
            };
            let source_len = run_text.len();
            let level = field_levels.get(source_start).copied().unwrap_or(level);
            let is_written = source_start != usize::MAX
                && (level & 1 != 0 || !glyphs.iter().all(|glyph| glyph.id == 0));
            if run_text.contains('\u{ad}') {
                (clusters, run_text) = drop_soft_hyphens(clusters, run_text);
            }
            if is_written {
                written_spans.push(source_start..source_start + source_len);
                expected_pieces.push((source_start, run_text.clone()));
            }
            written.push_str(&run_text);
            let mut color = rgba(&segment.fill, if segment.bold { 1.0 } else { opacity })?;
            let mut group_alpha = 1.0;
            let mode = if segment.bold {
                group_alpha = opacity * f32::from(color.a) / 255.0;
                color.a = 255;
                let mut stroke = stroke(segment.size * EMBOLDEN_EM_PER_SIDE * 2.0, None)?;
                stroke.join = LineJoin::Round;
                TextMode::FillStroke(stroke)
            } else {
                TextMode::Fill
            };
            let run = Op::GlyphRun(GlyphRun {
                font,
                size: finite(segment.size * PT)?,
                origin,
                glyphs,
                clusters,
                text: run_text,
                level,
                paint: Paint::Solid(color),
                mode,
                reading_index: 0,
            });
            let needs_transform = scale != 1.0 || segment.italic;
            if needs_transform {
                let offset = finite(origin.x * (1.0 - scale) - shear * origin.y)?;
                self.ops.push(Op::PushState);
                self.ops
                    .push(Op::Transform(Affine([scale, 0.0, shear, 1.0, offset, 0.0])));
            }
            self.reading_runs
                .push((reading_index, source_start, self.ops.len()));
            self.ops.push(if group_alpha < 1.0 {
                Op::Group {
                    opacity: group_alpha,
                    ops: vec![run],
                }
            } else {
                run
            });
            if needs_transform {
                self.ops.push(Op::PopState);
            }
        }
        if !counted_unmapped
            && (!painted || notdef)
            && text
                .chars()
                .any(|character| !character.is_whitespace() && !is_default_ignorable(character))
        {
            self.note_unmapped_text(is_leader);
        }
        expected_pieces.sort_by_key(|(start, _)| *start);
        let expected = expected_pieces
            .into_iter()
            .map(|(_, text)| text)
            .collect::<String>();
        if !is_leader {
            self.add_text_counts(text_counts(text, &written_spans));
        }
        Ok((written, expected))
    }
}

pub(super) fn text_counts(text: &str, written_spans: &[Range<usize>]) -> [usize; 4] {
    let mut counts = [0; 4];
    for (start, character) in text.char_indices() {
        if character.is_whitespace() {
            continue;
        }
        if character == '\u{ad}' {
            counts[0] += 1;
            counts[2] += 1;
        } else if !is_default_ignorable(character) {
            counts[0] += 1;
            if written_spans.iter().any(|span| span.contains(&start)) {
                counts[1] += 1;
            } else {
                counts[3] += 1;
            }
        }
    }
    counts
}

fn drop_soft_hyphens(clusters: Vec<Cluster>, run_text: String) -> (Vec<Cluster>, String) {
    let mut offsets = vec![0; run_text.len() + 1];
    let mut text = String::new();
    for (start, character) in run_text.char_indices() {
        let end = start + character.len_utf8();
        let new_start = text.len();
        offsets[start] = new_start;
        if character != '\u{ad}' {
            text.push(character);
        }
        for offset in offsets.iter_mut().take(end).skip(start + 1) {
            *offset = new_start;
        }
        offsets[end] = text.len();
    }
    offsets[run_text.len()] = text.len();
    let clusters = clusters
        .into_iter()
        .map(|cluster| Cluster {
            glyphs: cluster.glyphs,
            text: offsets[cluster.text.start as usize] as u32
                ..offsets[cluster.text.end as usize] as u32,
        })
        .collect();
    (clusters, text)
}

/// What a horizontal slot leaves of what is visible.
pub(super) fn in_slot(slot: &ClipRect, visible: BoxPx) -> Result<BoxPx> {
    let x = optional(slot.x.as_ref(), 0.0)?;
    let width = optional(slot.w.as_ref(), 0.0)?.max(0.0);
    Ok(BoxPx::new(x, visible.y, width, visible.h)?.intersect(visible))
}

pub(super) fn has_letters(text: &str) -> bool {
    blanks(text) < text.chars().count()
}

/// How many characters of it show nothing.
pub(super) fn blanks(text: &str) -> usize {
    let characters = text.chars();
    let blanks = characters.filter(|one| one.is_whitespace() || is_default_ignorable(*one));
    blanks.count()
}

fn dark_ink(color: &str, opacity: f32) -> bool {
    opacity == 1.0
        && matches!(rgba(color, 1.0), Ok(value) if value.r < 100 && value.g < 100 && value.b < 100)
}

fn source_span(segment: &Segment, text: &str) -> std::result::Result<Option<Range<usize>>, ()> {
    let (mut start, mut end) = (text.len(), 0);
    let mut complete = true;
    for glyph in &segment.glyphs {
        let Some(range) = &glyph.source else {
            complete = false;
            continue;
        };
        if range.is_empty() || text.get(range.clone()).is_none() {
            return Err(());
        }
        start = start.min(range.start);
        end = end.max(range.end);
    }
    Ok(complete.then_some(start..end))
}

fn is_default_ignorable(ch: char) -> bool {
    matches!(
        ch,
        '\u{00ad}'
            | '\u{034f}'
            | '\u{061c}'
            | '\u{115f}'..='\u{1160}'
            | '\u{17b4}'..='\u{17b5}'
            | '\u{180b}'..='\u{180f}'
            | '\u{200b}'..='\u{200f}'
            | '\u{202a}'..='\u{202e}'
            | '\u{2060}'..='\u{206f}'
            | '\u{3164}'
            | '\u{fe00}'..='\u{fe0f}'
            | '\u{feff}'
            | '\u{ffa0}'
            | '\u{1bca0}'..='\u{1bca3}'
            | '\u{1d173}'..='\u{1d17a}'
            | '\u{e0000}'..='\u{e0fff}'
    )
}

fn horizontal_scale(scale: Option<&serde_json::Number>) -> Result<f32> {
    let scale = optional(scale, 100.0)? / 100.0;
    if scale <= 0.0 {
        return Err(Error::Render("horizontalScale must be positive".into()));
    }
    Ok(scale)
}
