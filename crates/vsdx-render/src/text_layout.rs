use std::ops::Range;

use ooxml_text::{
    BaseDirection, ShapeDirection, ShapedGlyph, bidi_paragraphs, shape_with_direction,
};
use skrifa::instance::{LocationRef, Size};
use skrifa::{FontRef, MetadataProvider};
use unicode_bidi::{BidiClass, bidi_class};
use unicode_properties::{GeneralCategory, GeneralCategoryGroup, UnicodeGeneralCategory};
use unicode_script::{Script, UnicodeScript};

use super::{
    CaretStop, LayoutCache, LayoutFace, PositionedGlyph, PositionedGlyphRun, PositionedLine,
    Renderer, RichParagraph, RunCursor, TextRun, UnderlineRect,
};

struct Cluster {
    start: usize,
    end: usize,
    width: f32,
    span: Option<usize>,
    glyphs: Range<usize>,
    tracking: f32,
}

struct Span<'a> {
    run: &'a TextRun,
    face: LayoutFace,
    size: f32,
    baseline: f32,
    underline: Option<(f32, f32)>,
    glyphs: Vec<ShapedGlyph>,
}

impl Renderer {
    pub(super) fn wrap_paragraph(
        &self,
        paragraph: &RichParagraph,
        available: f32,
        x: f32,
        y: f32,
        offset: u32,
        cache: &mut LayoutCache,
    ) -> Vec<PositionedLine> {
        let mut text = String::new();
        let mut clusters = Vec::new();
        let mut spans = Vec::new();
        let mut height = 0.2f32;
        for run in &paragraph.runs {
            if !run.text.is_empty() {
                height = height.max(run.size_in * 1.2);
            }
            self.collect_clusters(run, text.len(), cache, &mut clusters, &mut spans);
            text.push_str(&run.text);
        }
        resolve_tabs(&text, &paragraph.runs, &mut clusters);

        let breaks = ooxml_text::break_opportunities(&text);
        let mut breaks = breaks.iter().peekable();
        let mut lines = Vec::new();
        let mut start = 0;
        let mut cursor = 0.0;
        let mut last_break = None;
        let mut mandatory = false;
        let mut emit = |clusters| {
            let top = y + lines.len() as f32 * height;
            lines.push(line(
                &text,
                clusters,
                &spans,
                x,
                top,
                height,
                offset,
                paragraph.align,
                available,
            ));
        };
        let mut index = 0;
        for group in clusters.chunk_by(|before, after| {
            text.get(after.start..)
                .is_some_and(|rest| rest.starts_with(is_combining_mark))
                && !text.get(before.start..before.end).is_some_and(|previous| {
                    previous.ends_with(|ch: char| {
                        ch.is_control() || matches!(ch, '\u{2028}' | '\u{2029}')
                    })
                })
        }) {
            let Some(end) = group.last().map(|cluster| cluster.end) else {
                continue;
            };
            let end_index = index + group.len();
            let width = group.iter().map(|cluster| cluster.width).sum::<f32>();
            if mandatory {
                emit(clusters.get(start..index).unwrap_or_default());
                start = index;
                cursor = 0.0;
                last_break = None;
            }
            if index > start && available > 0.0 && cursor + width > available {
                let (end, width) = last_break.take().unwrap_or((index, cursor));
                emit(clusters.get(start..end).unwrap_or_default());
                start = end;
                cursor -= width;
            }
            cursor += width;
            mandatory = false;
            while let Some(point) = breaks.next_if(|point| point.byte_index <= end) {
                if point.byte_index == end {
                    mandatory = point.mandatory && end < text.len();
                    last_break = Some((end_index, cursor));
                }
            }
            index = end_index;
        }
        emit(clusters.get(start..).unwrap_or_default());
        lines
    }

    pub(super) fn add_rtl_glyph_runs(
        &self,
        paragraph: &RichParagraph,
        lines: &mut [PositionedLine],
        offset: u32,
        cache: &mut LayoutCache,
    ) {
        if self.disable_rtl_glyphs {
            return;
        }
        if let [run] = paragraph.runs.as_slice()
            && run.tab.is_none()
            && run.size_in.is_finite()
            && run.size_in > 0.0
            && !run.text.contains('\t')
            && let Some(face) = self.cached_font_for(run, cache)
        {
            for line in lines {
                if line.glyph_runs.is_empty()
                    && let Some(glyphs) = self.shape_rtl_line(run, face, line, offset)
                {
                    line.glyph_runs.push(glyphs);
                }
            }
        }
    }

    fn shape_rtl_line(
        &self,
        run: &TextRun,
        face: LayoutFace,
        line: &PositionedLine,
        offset: u32,
    ) -> Option<PositionedGlyphRun> {
        let start = line.start.checked_sub(offset)? as usize;
        let end = line.end.checked_sub(offset)? as usize;
        let source = run.text.get(start..end)?.trim_end_matches(['\r', '\n']);
        let paragraphs = bidi_paragraphs(source, BaseDirection::Auto);
        let [paragraph] = paragraphs.as_slice() else {
            return None;
        };
        let [bidi] = paragraph.runs.as_slice() else {
            return None;
        };
        if !bidi.is_rtl()
            || bidi.start != 0
            || bidi.end != source.len()
            || !has_single_script(source)
        {
            return None;
        }
        let small = run.small_caps && source.starts_with(char::is_lowercase);
        if run.small_caps
            && source
                .chars()
                .any(|ch| !is_combining_mark(ch) && ch.is_lowercase() != small)
        {
            return None;
        }
        let span = self.shape_text(run, source, face, small, ShapeDirection::Rtl)?;
        let x = super::vector::stop_x(line, line.start).unwrap_or(line.x);
        let baseline = line.y + span.baseline;
        let mut glyphs = Vec::with_capacity(span.glyphs.len());
        let mut shaped = span.glyphs.iter().peekable();
        let mut pen = 0.0;
        while let Some(glyph) = shaped.next() {
            let cluster = glyph.cluster as usize;
            if cluster >= source.len() || !source.is_char_boundary(cluster) {
                return None;
            }
            let tracking = if shaped
                .peek()
                .is_some_and(|next| next.cluster != glyph.cluster)
            {
                run.letter_spacing
            } else {
                0.0
            };
            let advance = glyph.x_advance + tracking;
            glyphs.push(PositionedGlyph {
                id: glyph.glyph_id,
                x: x + (pen + glyph.x_offset),
                y: baseline - glyph.y_offset,
                cluster: line.start + glyph.cluster,
                advance,
            });
            pen += advance;
        }
        let run = span.positioned_run(
            line.start,
            line.start + source.len() as u32,
            x,
            baseline,
            pen,
            glyphs,
        );
        (pen.is_finite() && super::glyph_run_finite(&run)).then_some(run)
    }

    fn collect_clusters<'a>(
        &self,
        run: &'a TextRun,
        start: usize,
        cache: &mut LayoutCache,
        clusters: &mut Vec<Cluster>,
        spans: &mut Vec<Span<'a>>,
    ) {
        let rtl = run.text.chars().any(is_right_to_left);
        let face = self
            .cached_font_for(run, cache)
            .filter(|_| run.size_in.is_finite() && run.size_in > 0.0 && !rtl);
        let mut chars = run.text.char_indices().peekable();
        while let Some((from, ch)) = chars.next() {
            let small = run.small_caps && ch.is_lowercase();
            let control = is_text_control(ch);
            while !control
                && chars.peek().is_some_and(|(_, next)| {
                    !is_text_control(*next)
                        && (is_combining_mark(*next)
                            || (run.small_caps && next.is_lowercase()) == small)
                })
            {
                chars.next();
            }
            let to = chars.peek().map_or(run.text.len(), |&(index, _)| index);
            if let Some(face) = face
                && !control
                && let Some(span) =
                    self.shape_span(run, from..to, face, small, start, spans.len(), clusters)
            {
                spans.push(span);
                continue;
            }
            for (relative, ch) in run.text.get(from..to).unwrap_or_default().char_indices() {
                let index = from + relative;
                let end = index + ch.len_utf8();
                let tracking = if end < run.text.len() {
                    run.letter_spacing
                } else {
                    0.0
                };
                let width = if face.is_some() && control {
                    0.0
                } else {
                    self.measure(run, ch, cache) + tracking
                };
                clusters.push(Cluster {
                    start: start + index,
                    end: start + end,
                    width,
                    span: None,
                    glyphs: 0..0,
                    tracking: 0.0,
                });
            }
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn shape_span<'a>(
        &self,
        run: &'a TextRun,
        range: Range<usize>,
        face: LayoutFace,
        small: bool,
        start: usize,
        span: usize,
        clusters: &mut Vec<Cluster>,
    ) -> Option<Span<'a>> {
        let source = run.text.get(range.clone())?;
        let shaped = self.shape_text(run, source, face, small, ShapeDirection::Auto)?;
        let mut end = source.len();
        let first = clusters.len();
        let mut at = shaped.glyphs.len();
        let groups = shaped.glyphs.chunk_by(|a, b| {
            a.cluster == b.cluster
                || source
                    .get(b.cluster as usize..)
                    .is_some_and(|rest| rest.starts_with(is_combining_mark))
        });
        for group in groups.rev() {
            let first_glyph = at.saturating_sub(group.len());
            at = first_glyph;
            let byte = group
                .first()
                .map_or(usize::MAX, |glyph| glyph.cluster as usize);
            let Some(cluster_text) = source.get(byte..end).filter(|text| !text.is_empty()) else {
                clusters.truncate(first);
                return None;
            };
            let count = cluster_text.chars().count();
            let gaps = count.saturating_sub((range.start + end == run.text.len()) as usize);
            let tracking = gaps as f32 * run.letter_spacing;
            let width = group.iter().map(|glyph| glyph.x_advance).sum::<f32>() + tracking;
            clusters.push(Cluster {
                start: start + range.start + byte,
                end: start + range.start + end,
                width,
                span: Some(span),
                glyphs: first_glyph..first_glyph + group.len(),
                tracking,
            });
            end = byte;
        }
        if end != 0 {
            clusters.truncate(first);
            return None;
        }
        clusters.get_mut(first..)?.reverse();
        Some(shaped)
    }

    fn shape_text<'a>(
        &self,
        run: &'a TextRun,
        source: &str,
        face: LayoutFace,
        small: bool,
        direction: ShapeDirection,
    ) -> Option<Span<'a>> {
        let mut size = run.size_in;
        let mut baseline = size * 0.8;
        if run.superscript || run.subscript {
            baseline += size * if run.superscript { -0.3 } else { 0.2 };
            size *= 0.65;
        }
        let mut expanded = String::new();
        let mut source_bytes = Vec::new();
        let text = if small {
            size *= 0.8;
            for (index, ch) in source.char_indices() {
                expanded.extend(ch.to_uppercase());
                source_bytes.resize(expanded.len(), index as u32);
            }
            &expanded
        } else {
            source
        };
        let mut glyphs =
            shape_with_direction(&self.fonts, face.id, text, size, &[], direction).ok()?;
        if glyphs.is_empty() || glyphs.iter().any(|glyph| glyph.glyph_id == 0) {
            return None;
        }
        if small {
            for glyph in &mut glyphs {
                glyph.cluster = *source_bytes.get(glyph.cluster as usize)?;
            }
        }
        let underline = run.underline.then(|| {
            let metrics = self
                .fonts
                .font_bytes(face.id)
                .ok()
                .and_then(underline_metrics);
            metrics.unwrap_or((-0.1, 0.05))
        });
        Some(Span {
            run,
            face,
            size,
            baseline,
            underline,
            glyphs,
        })
    }
}

fn is_text_control(ch: char) -> bool {
    matches!(ch, '\t' | '\n' | '\r')
}

fn is_combining_mark(ch: char) -> bool {
    ch.general_category_group() == GeneralCategoryGroup::Mark
}

/// Underline position and thickness as fractions of the em.
fn underline_metrics(bytes: &[u8]) -> Option<(f32, f32)> {
    let font = FontRef::new(bytes).ok()?;
    let metrics = font.metrics(Size::unscaled(), LocationRef::default());
    let em = f32::from(metrics.units_per_em);
    let decoration = metrics
        .underline
        .filter(|_| (16.0..=16_384.0).contains(&em))?;
    Some((decoration.offset / em, decoration.thickness / em))
}

fn has_single_script(text: &str) -> bool {
    let mut resolved: Option<Script> = None;
    for ch in text.chars() {
        let current = ch.script();
        if current == Script::Unknown
            && matches!(
                ch.general_category(),
                GeneralCategory::PrivateUse | GeneralCategory::Unassigned
            )
        {
            return false;
        }
        if matches!(
            current,
            Script::Common | Script::Inherited | Script::Unknown
        ) {
            continue;
        }
        if resolved
            .replace(current)
            .is_some_and(|script| script != current)
        {
            return false;
        }
    }
    resolved.is_some()
}

fn is_right_to_left(ch: char) -> bool {
    matches!(
        bidi_class(ch),
        BidiClass::R
            | BidiClass::AL
            | BidiClass::AN
            | BidiClass::RLE
            | BidiClass::RLO
            | BidiClass::RLI
    )
}

fn resolve_tabs(text: &str, runs: &[TextRun], clusters: &mut [Cluster]) {
    let mut runs = RunCursor::new(runs);
    let mut cursor = 0.0;
    for index in 0..clusters.len() {
        let start = clusters[index].start;
        if text.as_bytes().get(start) == Some(&b'\t')
            && let Some(tab) = runs.advance_to(start).and_then(|(run, _)| run.tab)
        {
            let position = tab.default_interval.map_or(tab.position, |interval| {
                ((cursor / interval).floor() + 1.0) * interval
            });
            let mut following = 0.0;
            if matches!(tab.alignment, 1..=3) {
                for cluster in clusters.get(index + 1..).unwrap_or_default() {
                    let source = text.get(cluster.start..cluster.end).unwrap_or_default();
                    if source == "\t" {
                        break;
                    }
                    if tab.alignment == 3
                        && let Some((before, _)) = source.split_once('.')
                    {
                        following += cluster.width * before.chars().count() as f32
                            / source.chars().count() as f32;
                        break;
                    }
                    following += cluster.width;
                }
            }
            let aligned = position - following * if tab.alignment == 1 { 0.5 } else { 1.0 };
            clusters[index].width = (aligned - cursor).max(0.0);
        }
        cursor += clusters[index].width;
    }
}

#[allow(clippy::too_many_arguments)]
fn line(
    text: &str,
    clusters: &[Cluster],
    spans: &[Span<'_>],
    x: f32,
    y: f32,
    height: f32,
    offset: u32,
    align: i32,
    available: f32,
) -> PositionedLine {
    let width = clusters.iter().map(|cluster| cluster.width).sum::<f32>();
    let x = x + match align {
        1 => (available - width) * 0.5,
        2 => available - width,
        _ => 0.0,
    };
    let start = offset + clusters.first().map_or(0, |cluster| cluster.start as u32);
    let end = offset + clusters.last().map_or(0, |cluster| cluster.end as u32);
    let mut caret_stops = Vec::new();
    let mut glyph_runs = Vec::new();
    let mut advance = 0.0;
    for group in clusters.chunk_by(|a, b| a.span == b.span) {
        let left = x + advance;
        for cluster in group {
            let source = text.get(cluster.start..cluster.end).unwrap_or_default();
            let step = cluster.width / source.chars().count() as f32;
            for (index, (byte, _)) in source.char_indices().enumerate() {
                caret_stops.push(CaretStop {
                    position: offset + (cluster.start + byte) as u32,
                    x: x + advance + step * index as f32,
                    y,
                });
            }
            advance += cluster.width;
        }
        let span = group
            .first()
            .and_then(|cluster| cluster.span)
            .and_then(|index| spans.get(index));
        if let Some(run) = span.and_then(|span| span.position(group, left, y, offset)) {
            glyph_runs.push(run);
        }
    }
    if !clusters.is_empty() {
        caret_stops.push(CaretStop {
            position: end,
            x: x + width,
            y,
        });
    }
    PositionedLine {
        x,
        y,
        width,
        height,
        start,
        end,
        caret_stops,
        glyph_runs,
    }
}

impl Span<'_> {
    fn position(
        &self,
        clusters: &[Cluster],
        x: f32,
        y: f32,
        offset: u32,
    ) -> Option<PositionedGlyphRun> {
        let (first, last) = (clusters.first()?, clusters.last()?);
        let mut glyphs = Vec::new();
        let baseline = y + self.baseline;
        let mut pen = 0.0;
        for cluster in clusters {
            let mut inside = 0.0;
            let shaped = self.glyphs.get(cluster.glyphs.clone())?;
            for (index, glyph) in shaped.iter().enumerate() {
                let last = index + 1 == cluster.glyphs.len();
                glyphs.push(PositionedGlyph {
                    id: glyph.glyph_id,
                    x: x + (pen + inside + glyph.x_offset),
                    y: baseline - glyph.y_offset,
                    cluster: offset + cluster.start as u32,
                    advance: glyph.x_advance + if last { cluster.tracking } else { 0.0 },
                });
                inside += glyph.x_advance;
            }
            pen += cluster.width;
        }
        Some(self.positioned_run(
            offset + first.start as u32,
            offset + last.end as u32,
            x,
            baseline,
            pen,
            glyphs,
        ))
    }

    fn positioned_run(
        &self,
        start: u32,
        end: u32,
        x: f32,
        baseline: f32,
        width: f32,
        glyphs: Vec<PositionedGlyph>,
    ) -> PositionedGlyphRun {
        let underline = self
            .underline
            .filter(|_| width > 0.0)
            .map(|(position, thickness)| {
                let height = (thickness * self.size).max(0.0);
                UnderlineRect {
                    x,
                    y: baseline - position * self.size - height / 2.0,
                    width,
                    height,
                }
            });
        PositionedGlyphRun {
            font_id: self.face.id.to_u32(),
            start,
            end,
            size_in: self.size,
            color: super::vector::rgb(&self.run.color)
                .map_or_else(|| "#000000".into(), |_| self.run.color.clone()),
            glyphs,
            synthetic_bold: self.face.synthetic_bold,
            synthetic_italic: self.face.synthetic_italic,
            underline,
        }
    }
}
