use std::collections::HashMap;
use std::ops::Range;
use std::rc::Rc;

use ooxml_text::shape::{shape_with_properties, shape_with_word_features};
use ooxml_text::{FontId, FontStore, ShapeDirection, ShapeFeature, ShapedGlyph};
use serde_json::Number;

use crate::display_list::{
    GlyphRunPrimitive, LeaderGlyphMetadata, TextRunPrimitive, docx_paint_features,
};

/// Layout font chains keyed as `"<family lowercase>|<bold>|<italic>"`.
pub type FontChains = HashMap<String, Vec<FontId>>;

#[derive(Clone)]
struct FontSpec {
    family: String,
    size: f32,
    bold: bool,
    italic: bool,
    small_caps: bool,
}

/// A parsed shorthand and its font-chain key.
pub struct ParsedFont {
    spec: FontSpec,
    chain_key: String,
}

const MAX_CACHED_FONT_SPECS: usize = 256;
const MAX_FONT_SPEC_KEY_BYTES: usize = 65_536;

/// Parsed font shorthands keyed by the raw display-list string.
#[derive(Default)]
pub struct FontSpecCache {
    entries: HashMap<Box<str>, Rc<ParsedFont>>,
    key_bytes: usize,
}

impl FontSpecCache {
    pub fn font(&mut self, font: &str) -> Result<Rc<ParsedFont>, String> {
        if let Some(parsed) = self.entries.get(font) {
            return Ok(parsed.clone());
        }
        let spec = parse_font(font)?;
        let parsed = Rc::new(ParsedFont {
            chain_key: chain_key(&spec),
            spec,
        });
        self.remember(font, &parsed);
        Ok(parsed)
    }

    fn remember(&mut self, font: &str, parsed: &Rc<ParsedFont>) {
        if self.entries.len() >= MAX_CACHED_FONT_SPECS
            || self.key_bytes + font.len() > MAX_FONT_SPEC_KEY_BYTES
        {
            return;
        }
        self.key_bytes += font.len();
        self.entries.insert(font.into(), parsed.clone());
    }
}

fn backstop_chain(spec: &FontSpec, key: &str) -> Result<[FontId; 1], String> {
    if spec
        .family
        .eq_ignore_ascii_case(ooxml_text::BASE_LATIN_FAMILY)
    {
        Ok([FontId::base_latin(spec.bold, spec.italic)])
    } else {
        Err(format!("missing font chain for `{key}`"))
    }
}

fn chain_key(spec: &FontSpec) -> String {
    format!(
        "{}|{}|{}",
        spec.family.to_lowercase(),
        u8::from(spec.bold),
        u8::from(spec.italic)
    )
}

struct FontSegment {
    start: usize,
    end: usize,
    font: FontId,
}

fn painted_chars(run: &TextRunPrimitive) -> u64 {
    if run.all_caps {
        run.text
            .chars()
            .map(|character| character.to_uppercase().count() as u64)
            .sum()
    } else {
        run.text.chars().count() as u64
    }
}

fn active_leader(leader: Option<&LeaderGlyphMetadata>) -> Option<&LeaderGlyphMetadata> {
    leader.filter(|leader| {
        leader
            .glyph
            .as_deref()
            .is_some_and(|glyph| !glyph.is_empty())
            && leader.count.unwrap_or(0) > 0
    })
}

fn synthetic_bold(fonts: &FontStore, font: FontId, bold: bool) -> bool {
    bold && !fonts.face_is_bold(font).unwrap_or(false)
}

fn synthetic_italic(fonts: &FontStore, font: FontId, italic: bool) -> bool {
    italic && !fonts.face_is_italic(font).unwrap_or(false)
}

fn font_segments(
    fonts: &FontStore,
    chain: &[FontId],
    text: &str,
    bold: bool,
    italic: bool,
    family: &str,
) -> Result<Vec<FontSegment>, String> {
    let mut segments: Vec<FontSegment> = Vec::new();
    for (start, character) in text.char_indices() {
        let end = start + character.len_utf8();
        let font = fonts
            .resolve_with_family(chain, character, bold, italic, family)
            .ok_or_else(|| "font chain is empty".to_string())?;
        if let Some(last) = segments.last_mut()
            && last.font == font
        {
            last.end = end;
        } else {
            segments.push(FontSegment { start, end, font });
        }
    }
    Ok(segments)
}

fn parse_font(font: &str) -> Result<FontSpec, String> {
    let mut size_match = None;
    let mut cursor = 0usize;
    for token in font.split_whitespace() {
        let relative = font[cursor..]
            .find(token)
            .ok_or_else(|| format!("unsupported CSS font shorthand: {font}"))?;
        let index = cursor + relative;
        cursor = index + token.len();
        if token.strip_suffix("px").is_some() {
            size_match = Some((index, token));
            break;
        }
    }
    let (size_index, size_token) =
        size_match.ok_or_else(|| format!("unsupported CSS font shorthand: {font}"))?;
    let size = size_token
        .strip_suffix("px")
        .and_then(|value| value.parse::<f32>().ok())
        .filter(|value| value.is_finite() && *value > 0.0)
        .ok_or_else(|| format!("unsupported CSS font size: {size_token}"))?;
    let mut bold = false;
    let mut italic = false;
    let mut small_caps = false;
    for token in font[..size_index].split_whitespace() {
        match token {
            "normal" => {}
            "italic" | "oblique" => italic = true,
            "small-caps" => small_caps = true,
            "bold" | "bolder" => bold = true,
            value => {
                let weight = value
                    .parse::<u16>()
                    .map_err(|_| format!("unsupported CSS font token: {value}"))?;
                if !(1..=1000).contains(&weight) {
                    return Err(format!("unsupported CSS font weight: {value}"));
                }
                bold = weight >= 600;
            }
        }
    }
    let family_start = size_index + size_token.len();
    let family_list = font[family_start..].trim();
    let family = crate::measure_blocks::css_primary_family(family_list).to_string();
    if family.is_empty() {
        return Err(format!("CSS font shorthand has no family: {font}"));
    }
    Ok(FontSpec {
        family,
        size,
        bold,
        italic,
        small_caps,
    })
}

impl ParsedFont {
    pub fn size(&self) -> f32 {
        self.spec.size
    }

    pub fn italic(&self) -> bool {
        self.spec.italic
    }
}

pub enum PlacementEvent<'a> {
    Charge(u64),
    /// Validate an override before shaping the stamp.
    LeaderFill(&'a str),
    Segment(PlacementSegment<'a>),
    Glyph(PlacementGlyph),
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct PlacementSegment<'a> {
    pub font: FontId,
    pub size: f32,
    pub synthetic_bold: bool,
    pub skew: bool,
    pub fill: &'a str,
}

#[derive(Clone, Debug, PartialEq)]
pub struct PlacementGlyph {
    pub id: u32,
    pub x: f32,
    pub y: f32,
    pub advance: f32,
    /// UTF-8 bytes in the original run.
    pub source: Option<Range<usize>>,
}

pub struct PreparedText<'a> {
    run: &'a TextRunPrimitive,
    font: &'a ParsedFont,
    kind: TextKind<'a>,
    pub(crate) field_levels: Vec<u8>,
}

enum TextKind<'a> {
    Empty,
    Leader(&'a LeaderGlyphMetadata),
    Shape(TextShape<'a>),
}

struct TextShape<'a> {
    upper: Option<CaseSegment>,
    x: f32,
    baseline: f32,
    letter_spacing: f32,
    word_spacing: f32,
    rtl: bool,
    language: Option<&'a str>,
    features: Vec<ShapeFeature>,
}

impl<'a> PreparedText<'a> {
    /// Charges ordinary text once before any paint passes.
    pub fn new(
        run: &'a TextRunPrimitive,
        font: &'a ParsedFont,
        mut emit: impl FnMut(PlacementEvent<'_>) -> Result<(), String>,
    ) -> Result<Self, String> {
        let mut field_levels = Vec::new();
        let kind = if run.text.is_empty() {
            TextKind::Empty
        } else if let Some(leader) = active_leader(run.attrs.leader_glyphs.as_deref()) {
            TextKind::Leader(leader)
        } else {
            emit(PlacementEvent::Charge(painted_chars(run)))?;
            // Native placement and PDF source ranges both index the original UTF-8 bytes.
            for (level, ch) in run.field_levels().into_iter().zip(run.text.chars()) {
                field_levels.extend(std::iter::repeat_n(level, ch.len_utf8()));
            }
            let upper = (run.all_caps && field_levels.is_empty()).then(|| {
                let mut segment = CaseSegment::default();
                for (start, ch) in run.text.char_indices() {
                    segment.push(start..start + ch.len_utf8(), ch.to_uppercase());
                }
                segment
            });
            let letter_spacing = run
                .letter_spacing
                .as_ref()
                .map(number_f32)
                .transpose()?
                .unwrap_or(0.0);
            let word_spacing = run
                .word_spacing
                .as_ref()
                .map(number_f32)
                .transpose()?
                .unwrap_or(0.0);
            let x = number_f32(&run.x)?;
            let baseline = number_f32(&run.baseline_y)?;
            let features =
                docx_paint_features(run.attrs.font_features.as_deref().map(Vec::as_slice));
            TextKind::Shape(TextShape {
                upper,
                x,
                baseline,
                letter_spacing,
                word_spacing,
                rtl: run.rtl == Some(true),
                language: run.attrs.lang.as_deref(),
                features,
            })
        };
        Ok(Self {
            run,
            font,
            kind,
            field_levels,
        })
    }

    pub fn is_leader(&self) -> bool {
        matches!(self.kind, TextKind::Leader(_))
    }
}

/// Streams a single pass in paint order.
pub fn place_text(
    run: &PreparedText<'_>,
    fonts: &FontStore,
    chains: &FontChains,
    emit: impl FnMut(PlacementEvent<'_>) -> Result<(), String>,
) -> Result<(), String> {
    let mut placement = Placement {
        fonts,
        chains,
        emit,
    };
    match &run.kind {
        TextKind::Empty => Ok(()),
        TextKind::Leader(leader) => placement.place_leader(run.run, leader, run.font),
        TextKind::Shape(shape) => placement.place_cased_text(run, shape).map(|_| ()),
    }
}

pub struct PreparedGlyphRun<'a> {
    run: &'a GlyphRunPrimitive,
    size: f64,
}

impl<'a> PreparedGlyphRun<'a> {
    pub fn new(
        run: &'a GlyphRunPrimitive,
        mut emit: impl FnMut(PlacementEvent<'_>) -> Result<(), String>,
    ) -> Result<Option<Self>, String> {
        emit(PlacementEvent::Charge(run.glyphs.len() as u64))?;
        if run.glyphs.is_empty() {
            return Ok(None);
        }
        let size = run.small_caps_scale.map_or(run.size, |percentage| {
            run.size * f64::from(percentage.get()) / 100.0
        });
        if !size.is_finite() || size <= 0.0 || size > f32::MAX as f64 {
            return Err("glyph run size must be finite and positive".to_string());
        }
        Ok(Some(Self { run, size }))
    }
}

pub fn place_glyph_run(
    run: &PreparedGlyphRun<'_>,
    mut emit: impl FnMut(PlacementEvent<'_>) -> Result<(), String>,
) -> Result<(), String> {
    let PreparedGlyphRun { run, size } = *run;
    let bounds = cluster_bounds(&run.text, run.glyphs.iter().map(|glyph| glyph.cluster));
    emit(PlacementEvent::Segment(PlacementSegment {
        font: FontId::from_u32(run.font_id),
        size: size as f32,
        synthetic_bold: run.synthetic_bold,
        skew: run.synthetic_italic,
        fill: &run.color,
    }))?;
    for glyph in &run.glyphs {
        emit(PlacementEvent::Glyph(PlacementGlyph {
            id: glyph.id,
            x: glyph.x as f32,
            y: glyph.y as f32,
            advance: glyph.advance as f32,
            source: cluster_range(&bounds, glyph.cluster),
        }))?;
    }
    Ok(())
}

fn number_f32(number: &Number) -> Result<f32, String> {
    let value = number
        .as_f64()
        .ok_or_else(|| "display-list number is not finite".to_string())? as f32;
    value
        .is_finite()
        .then_some(value)
        .ok_or_else(|| "display-list number is outside the raster coordinate range".to_string())
}

#[derive(Default)]
struct CaseSegment {
    text: String,
    source: Vec<(usize, Range<usize>)>,
    level: u8,
    small: bool,
    expanded: bool,
}

impl CaseSegment {
    fn push(&mut self, source: Range<usize>, chars: impl IntoIterator<Item = char>) {
        for ch in chars {
            self.source.push((self.text.len(), source.clone()));
            self.text.push(ch);
        }
    }
}

fn cased_source(source: &[(usize, Range<usize>)], range: Range<usize>) -> Range<usize> {
    let first = source.partition_point(|(offset, _)| *offset <= range.start) - 1;
    let last = source.partition_point(|(offset, _)| *offset < range.end) - 1;
    source[first].1.start..source[last].1.end
}

fn cluster_bounds(text: &str, clusters: impl Iterator<Item = u32>) -> Vec<usize> {
    let mut bounds: Vec<_> = clusters
        .map(|cluster| cluster as usize)
        .filter(|&start| start < text.len() && text.is_char_boundary(start))
        .collect();
    bounds.sort_unstable();
    bounds.dedup();
    bounds.push(text.len());
    bounds
}

fn cluster_range(bounds: &[usize], cluster: u32) -> Option<Range<usize>> {
    let start = cluster as usize;
    let index = bounds.binary_search(&start).ok()?;
    Some(start..*bounds.get(index + 1)?)
}

fn direction(rtl: bool) -> ShapeDirection {
    if rtl {
        ShapeDirection::Rtl
    } else {
        ShapeDirection::Ltr
    }
}

struct Placement<'a, E> {
    fonts: &'a FontStore,
    chains: &'a FontChains,
    emit: E,
}

impl<E> Placement<'_, E>
where
    E: FnMut(PlacementEvent<'_>) -> Result<(), String>,
{
    fn place_cased_text(
        &mut self,
        prepared: &PreparedText<'_>,
        shape: &TextShape<'_>,
    ) -> Result<f32, String> {
        let run = prepared.run;
        let font = prepared.font;
        let spec = &font.spec;
        let small_caps = (run.small_caps || spec.small_caps) && !run.all_caps;
        if !small_caps && prepared.field_levels.is_empty() {
            let (text, source) = match &shape.upper {
                Some(upper) => (upper.text.as_str(), Some(upper.source.as_slice())),
                None => (run.text.as_str(), None),
            };
            return self.place_resolved_text(
                text,
                source,
                shape.x,
                spec,
                &font.chain_key,
                shape,
                shape.rtl,
                shape.letter_spacing,
                &run.color,
            );
        }

        let mut segments: Vec<CaseSegment> = Vec::new();
        for (start, ch) in run.text.char_indices() {
            let source = start..start + ch.len_utf8();
            let level = prepared
                .field_levels
                .get(start)
                .copied()
                .unwrap_or(u8::from(shape.rtl));
            if !small_caps || !ch.is_lowercase() {
                if segments
                    .last()
                    .is_none_or(|segment| segment.small || segment.level != level)
                {
                    segments.push(CaseSegment {
                        level,
                        ..CaseSegment::default()
                    });
                }
                let segment = segments.last_mut().unwrap();
                if run.all_caps {
                    segment.push(source, ch.to_uppercase());
                } else {
                    segment.push(source, [ch]);
                }
                continue;
            }
            let upper = ooxml_text::uppercase_for_language(ch, shape.language);
            let expanded = upper.len() > 1;
            if expanded
                || segments.last().is_none_or(|segment| {
                    !segment.small || segment.expanded || segment.level != level
                })
            {
                segments.push(CaseSegment {
                    level,
                    small: true,
                    expanded,
                    ..CaseSegment::default()
                });
            }
            segments.last_mut().unwrap().push(source, upper);
        }
        if !prepared.field_levels.is_empty() {
            let levels: Vec<_> = segments.iter().map(|segment| segment.level).collect();
            segments = ooxml_text::visual_order_for_levels(&levels)
                .into_iter()
                .map(|index| std::mem::take(&mut segments[index]))
                .collect();
        } else if shape.rtl {
            segments.reverse();
        }
        let small_spec = FontSpec {
            size: spec.size * ooxml_text::BROWSER_SMALL_CAPS_ADVANCE_SCALE,
            ..spec.clone()
        };
        let mut pen = shape.x;
        let count = segments.len();
        for (index, segment) in segments.into_iter().enumerate() {
            let spacing = if segment.expanded {
                0.0
            } else {
                shape.letter_spacing
            };
            pen += self.place_resolved_text(
                &segment.text,
                Some(&segment.source),
                pen,
                if segment.small { &small_spec } else { spec },
                &font.chain_key,
                shape,
                ooxml_text::level_is_rtl(segment.level),
                spacing,
                &run.color,
            )?;
            if index + 1 < count {
                pen += shape.letter_spacing;
            }
        }
        Ok(pen - shape.x)
    }

    #[allow(clippy::too_many_arguments)]
    fn place_resolved_text(
        &mut self,
        text: &str,
        source: Option<&[(usize, Range<usize>)]>,
        x: f32,
        spec: &FontSpec,
        key: &str,
        shape: &TextShape<'_>,
        rtl: bool,
        letter_spacing: f32,
        fill: &str,
    ) -> Result<f32, String> {
        let segments = self.resolve_segments(text, spec, key)?;
        let mut pen = x;
        let direction = direction(rtl);
        for index in 0..segments.len() {
            let segment_index = if rtl {
                segments.len() - 1 - index
            } else {
                index
            };
            let segment = &segments[segment_index];
            let segment_text = &text[segment.start..segment.end];
            let synthetic_bold = synthetic_bold(self.fonts, segment.font, spec.bold);
            let skew = synthetic_italic(self.fonts, segment.font, spec.italic);
            let glyphs = shape_with_word_features(
                self.fonts,
                segment.font,
                segment_text,
                spec.size,
                &shape.features,
                direction,
                shape.language,
            )
            .map_err(|error| error.to_string())?;
            let charged = segment_text.chars().count() as u64;
            (self.emit)(PlacementEvent::Charge(
                (glyphs.len() as u64).saturating_sub(charged),
            ))?;
            (self.emit)(PlacementEvent::Segment(PlacementSegment {
                font: segment.font,
                size: spec.size,
                synthetic_bold,
                skew,
                fill,
            }))?;
            let bounds = cluster_bounds(segment_text, glyphs.iter().map(|glyph| glyph.cluster));
            for (glyph_index, glyph) in glyphs.iter().enumerate() {
                let glyph_source = cluster_range(&bounds, glyph.cluster).map(|range| {
                    let range = segment.start + range.start..segment.start + range.end;
                    match source {
                        Some(source) => cased_source(source, range),
                        None => range,
                    }
                });
                self.emit_glyph(glyph, pen, shape.baseline, glyph_source)?;
                pen += glyph.x_advance;
                let cluster_ends = glyphs
                    .get(glyph_index + 1)
                    .is_none_or(|next| next.cluster != glyph.cluster);
                if cluster_ends {
                    let source = segment_text
                        .get(glyph.cluster as usize..)
                        .and_then(|tail| tail.chars().next());
                    if source == Some(' ') {
                        pen += shape.word_spacing;
                    }
                    let has_more = glyph_index + 1 < glyphs.len()
                        || if rtl {
                            segment_index > 0
                        } else {
                            segment_index + 1 < segments.len()
                        };
                    if has_more {
                        pen += letter_spacing;
                    }
                }
            }
        }
        Ok(pen - x)
    }

    fn emit_glyph(
        &mut self,
        glyph: &ShapedGlyph,
        pen: f32,
        baseline: f32,
        source: Option<Range<usize>>,
    ) -> Result<(), String> {
        (self.emit)(PlacementEvent::Glyph(PlacementGlyph {
            id: glyph.glyph_id,
            x: pen + glyph.x_offset,
            y: baseline - glyph.y_offset,
            advance: glyph.x_advance,
            source,
        }))
    }

    fn resolve_segments(
        &self,
        text: &str,
        spec: &FontSpec,
        key: &str,
    ) -> Result<Vec<FontSegment>, String> {
        let backstop;
        let chain: &[FontId] = match self.chains.get(key) {
            Some(chain) => chain.as_slice(),
            None => {
                backstop = backstop_chain(spec, key)?;
                &backstop
            }
        };
        if chain.is_empty() {
            return Err(format!("font chain `{key}` is empty"));
        }
        font_segments(
            self.fonts,
            chain,
            text,
            spec.bold,
            spec.italic,
            &spec.family,
        )
    }
}

struct ShapedSegment {
    segment: FontSegment,
    glyphs: Vec<ShapedGlyph>,
    bounds: Vec<usize>,
}

impl<E> Placement<'_, E>
where
    E: FnMut(PlacementEvent<'_>) -> Result<(), String>,
{
    fn place_leader(
        &mut self,
        run: &TextRunPrimitive,
        leader: &LeaderGlyphMetadata,
        run_font: &ParsedFont,
    ) -> Result<(), String> {
        let count = usize::try_from(leader.count.unwrap_or(0))
            .map_err(|_| "leader glyph count is too large".to_string())?;
        let glyph = leader
            .glyph
            .as_deref()
            .ok_or_else(|| "leader glyph is missing".to_string())?;
        (self.emit)(PlacementEvent::Charge(
            (count as u64).saturating_mul(glyph.chars().count() as u64),
        ))?;
        let advance = leader
            .advance
            .as_ref()
            .map(number_f32)
            .transpose()?
            .unwrap_or(0.0);
        if advance <= 0.0 {
            return Ok(());
        }
        let x = leader
            .x
            .as_ref()
            .map(number_f32)
            .transpose()?
            .unwrap_or(number_f32(&run.x)?);
        let baseline = leader
            .baseline_y
            .as_ref()
            .map(number_f32)
            .transpose()?
            .unwrap_or(number_f32(&run.baseline_y)?);
        let mut spec = run_font.spec.clone();
        if let Some(font) = leader.font.as_deref() {
            match parse_font(font) {
                Ok(parsed) => {
                    spec.family = parsed.family;
                    spec.bold = parsed.bold;
                    spec.italic = parsed.italic;
                }
                Err(_) => spec.family = font.to_string(),
            }
        }
        if let Some(size) = &leader.size {
            spec.size = number_f32(size)?;
            if spec.size <= 0.0 {
                return Err("leader glyph size must be positive".to_string());
            }
        }
        let key = match leader.font.as_deref() {
            Some(_) => chain_key(&spec),
            None => run_font.chain_key.clone(),
        };
        let fill = match leader.color.as_deref() {
            Some(fill) => {
                (self.emit)(PlacementEvent::LeaderFill(fill))?;
                fill
            }
            None => &run.color,
        };
        let rtl = leader.rtl == Some(true);
        let stamp = self.shape_stamp(glyph, &spec, &key, direction(rtl), count, leader.font_id)?;
        let source = LeaderSource::new(run, glyph);
        for index in 0..count {
            let visual_index = if rtl { count - 1 - index } else { index };
            let origin = x + visual_index as f32 * advance;
            let source_offset = source.offset(&run.text, index);
            let mut pen = origin;
            for shaped in &stamp {
                let segment = &shaped.segment;
                let synthetic_bold = synthetic_bold(self.fonts, segment.font, spec.bold);
                let skew = synthetic_italic(self.fonts, segment.font, spec.italic);
                (self.emit)(PlacementEvent::Segment(PlacementSegment {
                    font: segment.font,
                    size: spec.size,
                    synthetic_bold,
                    skew,
                    fill,
                }))?;
                for glyph in &shaped.glyphs {
                    let glyph_source = source_offset.and_then(|offset| {
                        cluster_range(&shaped.bounds, glyph.cluster).map(|range| {
                            let range = segment.start + range.start..segment.start + range.end;
                            let range = match &source.replacement {
                                Some(replacement) => cased_source(replacement, range),
                                None => range,
                            };
                            offset + range.start..offset + range.end
                        })
                    });
                    self.emit_glyph(glyph, pen, baseline, glyph_source)?;
                    pen += glyph.x_advance;
                }
            }
        }
        Ok(())
    }

    fn shape_stamp(
        &mut self,
        text: &str,
        spec: &FontSpec,
        key: &str,
        direction: ShapeDirection,
        count: usize,
        font_id: Option<u32>,
    ) -> Result<Vec<ShapedSegment>, String> {
        let segments = if let Some(raw) = font_id {
            vec![FontSegment {
                start: 0,
                end: text.len(),
                font: FontId::from_u32(raw),
            }]
        } else {
            self.resolve_segments(text, spec, key)?
        };
        let mut stamp = Vec::new();
        let mut excess = 0u64;
        for segment in segments {
            let segment_text = &text[segment.start..segment.end];
            let glyphs = shape_with_properties(
                self.fonts,
                segment.font,
                segment_text,
                spec.size,
                &[],
                direction,
                None,
            )
            .map_err(|error| error.to_string())?;
            excess = excess.saturating_add(
                (glyphs.len() as u64).saturating_sub(segment_text.chars().count() as u64),
            );
            stamp.push(ShapedSegment {
                segment,
                glyphs,
                bounds: Vec::new(),
            });
        }
        if direction == ShapeDirection::Rtl {
            stamp.reverse();
        }
        (self.emit)(PlacementEvent::Charge(excess.saturating_mul(count as u64)))?;
        for shaped in &mut stamp {
            let text = &text[shaped.segment.start..shaped.segment.end];
            shaped.bounds = cluster_bounds(text, shaped.glyphs.iter().map(|glyph| glyph.cluster));
        }
        Ok(stamp)
    }
}

struct LeaderSource<'a> {
    stamp: &'a str,
    replacement: Option<Vec<(usize, Range<usize>)>>,
}

impl<'a> LeaderSource<'a> {
    fn new(run: &'a TextRunPrimitive, glyph: &'a str) -> Self {
        if run.text.starts_with(glyph) {
            return Self {
                stamp: glyph,
                replacement: None,
            };
        }
        if run
            .paint_text
            .as_deref()
            .is_some_and(|text| text.starts_with(glyph))
        {
            let mut mapping = Vec::new();
            for ((offset, _), (start, ch)) in glyph.char_indices().zip(run.text.char_indices()) {
                mapping.push((offset, start..start + ch.len_utf8()));
            }
            if mapping.len() == glyph.chars().count() {
                let end = mapping.last().map_or(0, |(_, range)| range.end);
                return Self {
                    stamp: &run.text[..end],
                    replacement: Some(mapping),
                };
            }
        }
        Self {
            stamp: glyph,
            replacement: None,
        }
    }

    fn offset(&self, text: &str, logical_index: usize) -> Option<usize> {
        let offset = logical_index.checked_mul(self.stamp.len())?;
        text.get(offset..)?
            .starts_with(self.stamp)
            .then_some(offset)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    fn fonts() -> (FontStore, FontId, FontChains) {
        let mut fonts = FontStore::new();
        let id = fonts
            .register(
                include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf").to_vec(),
            )
            .unwrap();
        let chains = FontChains::from([("liberation sans|0|0".to_string(), vec![id])]);
        (fonts, id, chains)
    }

    fn text_run(text: &str) -> TextRunPrimitive {
        serde_json::from_value(json!({
            "text": text, "x": 2.25, "baselineY": 30, "width": 100,
            "font": "16px Liberation Sans", "color": "#000000"
        }))
        .unwrap()
    }

    fn glyphs(
        run: &TextRunPrimitive,
        fonts: &FontStore,
        chains: &FontChains,
    ) -> Vec<PlacementGlyph> {
        let font = FontSpecCache::default().font(&run.font).unwrap();
        let prepared = PreparedText::new(run, &font, |_| Ok(())).unwrap();
        let mut glyphs = Vec::new();
        place_text(&prepared, fonts, chains, |event| {
            if let PlacementEvent::Glyph(glyph) = event {
                glyphs.push(glyph);
            }
            Ok(())
        })
        .unwrap();
        glyphs
    }

    fn advance(run: &TextRunPrimitive, fonts: &FontStore, chains: &FontChains) -> f32 {
        let font = FontSpecCache::default().font(&run.font).unwrap();
        let prepared = PreparedText::new(run, &font, |_| Ok(())).unwrap();
        let TextKind::Shape(shape) = &prepared.kind else {
            panic!("expected shaped text");
        };
        Placement {
            fonts,
            chains,
            emit: |_: PlacementEvent<'_>| Ok(()),
        }
        .place_cased_text(&prepared, shape)
        .unwrap()
    }

    fn id_of(fonts: &FontStore, id: FontId, ch: char) -> u32 {
        u32::from(fonts.glyph_id(id, ch).unwrap().unwrap())
    }

    fn mono_fonts() -> (FontStore, FontId, FontChains) {
        let mut fonts = FontStore::new();
        let bytes = include_bytes!("../../../packages/fonts/assets/LiberationMono-Regular.ttf");
        let id = fonts.register_slice(bytes).unwrap();
        let chains = FontChains::from([("liberation mono|0|0".to_string(), vec![id])]);
        (fonts, id, chains)
    }

    #[test]
    fn undirected_text_paints_in_canvas_order() {
        let (fonts, id, chains) = mono_fonts();
        let kern = |value| {
            Some(Box::new(vec![ShapeFeature {
                tag: *b"kern",
                value,
            }]))
        };
        for features in [None, kern(1), kern(0)] {
            let mut caps = text_run("aאבz");
            caps.all_caps = true;
            let mut small = text_run("aאבz");
            small.small_caps = true;
            let mut ltr = text_run("אב");
            ltr.rtl = Some(false);
            for (mut run, painted) in [
                (text_run("AאבZ"), "AבאZ"),
                (text_run("אב 12"), "12 בא"),
                (text_run("a א ב z"), "a ב א z"),
                (text_run("\u{202d}אב\u{202c}"), "אב"),
                (text_run("\u{202e}AZ\u{202c}"), "ZA"),
                (text_run("AV 12"), "AV 12"),
                (text_run("a (אב) b"), "a (בא) b"),
                (caps, "AבאZ"),
                (small, "AבאZ"),
                (ltr, "אב"),
            ] {
                run.font = "16px Liberation Mono".to_string();
                run.attrs.font_features = features.clone();
                let painted: Vec<_> = painted.chars().map(|ch| id_of(&fonts, id, ch)).collect();
                let placed = glyphs(&run, &fonts, &chains);
                let mut pen = 2.25;
                for glyph in &placed {
                    assert!((glyph.x - pen).abs() < 0.01, "{:?}", run.text);
                    pen += glyph.advance;
                }
                let drawn: Vec<_> = placed
                    .iter()
                    .filter(|glyph| glyph.advance > 0.0)
                    .map(|glyph| glyph.id)
                    .collect();
                assert_eq!(drawn, painted, "{run:?}");
            }
        }
    }

    fn paragraph_runs(text: &str, attrs: serde_json::Value) -> Vec<TextRunPrimitive> {
        use crate::display_list::{Primitive, build_display_list};

        let len = text.encode_utf16().count();
        let input = serde_json::from_value(json!({
            "measured": [{
                "block": {"kind": "paragraph", "id": 0, "attrs": attrs, "runs": [{
                    "kind": "text", "text": text, "fontFamily": "Liberation Sans",
                    "fontSize": 12, "smallCaps": true, "kerningMinPt": 8,
                    "pmStart": 1, "pmEnd": len + 1
                }]},
                "measure": {"kind": "paragraph", "totalHeight": 20, "lines": [{
                    "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": len,
                    "width": 80, "ascent": 16, "descent": 4, "lineHeight": 20
                }]}
            }],
            "options": {},
            "layout": {"pages": [{"size": {"w": 300, "h": 200}, "fragments": [{
                "kind": "paragraph", "blockId": 0, "width": 300, "height": 20, "toLine": 1
            }]}]}
        }))
        .unwrap();
        build_display_list(&input, &FontStore::new())
            .pages
            .remove(0)
            .primitives
            .into_iter()
            .filter_map(|primitive| match primitive {
                Primitive::Text(run) => Some(run),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn small_caps_keep_the_paragraph_direction_override() {
        let (fonts, id, chains) = fonts();
        let runs = paragraph_runs("\u{202d}אב\u{202c}", json!({}));
        let hebrew = runs.iter().find(|run| run.text.contains("אב")).unwrap();
        assert_eq!(hebrew.rtl, Some(false));
        let drawn: Vec<_> = glyphs(hebrew, &fonts, &chains)
            .into_iter()
            .filter(|glyph| glyph.advance > 0.0)
            .map(|glyph| glyph.id)
            .collect();
        assert_eq!(drawn, ['א', 'ב'].map(|ch| id_of(&fonts, id, ch)));

        for text in ["Latin", "١٢", "a\u{5b0}"] {
            let runs = paragraph_runs(text, json!({}));
            assert!(!runs.is_empty());
            assert!(runs.iter().all(|run| run.rtl.is_none()), "{text:?}");
        }
    }

    #[test]
    fn a_hebrew_equation_chart_title_and_watermark_paint_right_to_left() {
        use crate::display_list::{Primitive, build_display_list};

        let input = serde_json::from_value(json!({
            "measured": [{
                "block": {"kind": "paragraph", "id": 0, "runs": [{
                    "kind": "image", "src": "", "width": 30, "height": 16, "pmStart": 1, "pmEnd": 2,
                    "inlineMath": {"width": 30, "ascent": 12, "depth": 4, "items": [{
                        "kind": "glyph", "text": "אב1", "x": 0, "y": 0, "size": 16, "width": 30,
                        "italic": false, "bold": false
                    }]}
                }]},
                "measure": {"kind": "paragraph", "totalHeight": 20, "lines": [{
                    "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                    "width": 30, "ascent": 16, "descent": 4, "lineHeight": 20
                }]}
            }, {
                "block": {
                    "kind": "chart", "id": 1, "width": 260, "height": 180,
                    "chart": {
                        "type": "chart", "chartType": "column", "title": "גד2",
                        "series": [{"name": "A", "categories": ["B"], "values": [1]}]
                    }
                },
                "measure": {"kind": "chart", "width": 260, "height": 180}
            }],
            "options": {},
            "headersFooters": {"variants": [], "watermark": {
                "kind": "text", "text": "הו3", "font": "Calibri", "color": "#C0C0C0",
                "semitransparent": true, "layout": "diagonal"
            }},
            "layout": {"pages": [{"number": 1, "size": {"w": 400, "h": 500}, "margins": {},
                "fragments": [
                    {"kind": "paragraph", "blockId": 0, "width": 300, "height": 20, "toLine": 1},
                    {"kind": "chart", "blockId": 1, "y": 40, "width": 260, "height": 180}
                ]
            }]}
        }))
        .unwrap();
        let mut page = build_display_list(&input, &FontStore::new())
            .pages
            .remove(0);
        let (fonts, id, chains) = mono_fonts();
        for (text, painted) in [
            ("אב1", ['1', 'ב', 'א']),
            ("גד2", ['2', 'ד', 'ג']),
            ("הו3", ['3', 'ו', 'ה']),
        ] {
            let run = page
                .primitives
                .iter_mut()
                .find_map(|primitive| match primitive {
                    Primitive::Text(run) if run.text == text => Some(run),
                    _ => None,
                });
            let run = run.unwrap_or_else(|| panic!("no {text}"));
            run.font = "16px Liberation Mono".to_string();
            let drawn: Vec<_> = glyphs(run, &fonts, &chains).iter().map(|g| g.id).collect();
            assert_eq!(drawn, painted.map(|ch| id_of(&fonts, id, ch)), "{text}");
        }
    }

    #[test]
    fn an_unmarked_hanging_label_paints_right_to_left() {
        let (fonts, id, chains) = mono_fonts();
        let attrs = json!({
            "listMarker": "אבג", "listMarkerFontFamily": "Liberation Mono",
            "listMarkerFontSize": 12, "indent": {"left": 72, "hanging": 72}
        });
        let runs = paragraph_runs("Item", attrs);
        let label = runs
            .iter()
            .find(|run| run.attrs.list_marker == Some(true))
            .unwrap();
        assert_eq!(label.text, "אבג");
        assert!(label.paint_text.is_none());
        let drawn: Vec<_> = glyphs(label, &fonts, &chains)
            .iter()
            .map(|g| g.id)
            .collect();
        assert_eq!(drawn, ['ג', 'ב', 'א'].map(|ch| id_of(&fonts, id, ch)));
    }

    #[test]
    fn text_order_and_spacing_follow_the_paint_pen() {
        let (fonts, id, chains) = fonts();
        let mut run = text_run("A V");
        run.letter_spacing = Number::from_f64(1.75);
        run.word_spacing = Number::from_f64(2.5);
        for (rtl, chars, ranges) in [
            (false, ['A', ' ', 'V'], [0..1, 1..2, 2..3]),
            (true, ['V', ' ', 'A'], [2..3, 1..2, 0..1]),
        ] {
            run.rtl = Some(rtl);
            let glyphs = glyphs(&run, &fonts, &chains);
            assert_eq!(glyphs.len(), 3);
            let shaped = shape_with_word_features(
                &fonts,
                id,
                &run.text,
                16.0,
                &docx_paint_features(None),
                direction(rtl),
                None,
            )
            .unwrap();
            let mut pen = 2.25;
            for (index, ((glyph, shaped), (ch, source))) in glyphs
                .iter()
                .zip(shaped)
                .zip(chars.into_iter().zip(ranges))
                .enumerate()
            {
                assert_eq!(glyph.id, id_of(&fonts, id, ch));
                assert_eq!(glyph.source, Some(source));
                assert_eq!(glyph.x.to_bits(), (pen + shaped.x_offset).to_bits());
                assert_eq!(glyph.y.to_bits(), (30.0 - shaped.y_offset).to_bits());
                pen += shaped.x_advance;
                if ch == ' ' {
                    pen += 2.5;
                }
                if index + 1 < glyphs.len() {
                    pen += 1.75;
                }
            }
        }
    }

    #[test]
    fn small_caps_expansion_shares_source_and_has_no_internal_letter_spacing() {
        let (fonts, id, chains) = fonts();
        let mut run = text_run("Aßa");
        run.small_caps = true;
        run.attrs.lang = Some("de-DE".to_string());
        run.letter_spacing = Number::from_f64(2.0);
        let glyphs = glyphs(&run, &fonts, &chains);
        assert_eq!(glyphs.len(), 4);
        for (glyph, (ch, range)) in
            glyphs
                .iter()
                .zip([('A', 0..1), ('S', 1..3), ('S', 1..3), ('A', 3..4)])
        {
            assert_eq!(glyph.id, id_of(&fonts, id, ch));
            assert_eq!(glyph.source, Some(range));
        }
        let features = docx_paint_features(None);
        let shape = |text, size| {
            shape_with_word_features(
                &fonts,
                id,
                text,
                size,
                &features,
                ShapeDirection::Ltr,
                Some("de-DE"),
            )
            .unwrap()
        };
        let small_size = 16.0 * ooxml_text::BROWSER_SMALL_CAPS_ADVANCE_SCALE;
        let a = shape("A", 16.0)[0];
        let sharp = shape("SS", small_size);
        let start = 2.25;
        let mut pen = start;
        let segment_pen = start + a.x_advance;
        pen += segment_pen - start;
        pen += 2.0;
        let mut segment_pen = pen;
        for (glyph, shaped) in glyphs[1..3].iter().zip(sharp) {
            assert_eq!(glyph.x.to_bits(), (segment_pen + shaped.x_offset).to_bits());
            segment_pen += shaped.x_advance;
        }
        pen += segment_pen - pen;
        pen += 2.0;
        assert_eq!(
            glyphs[3].x.to_bits(),
            (pen + shape("A", small_size)[0].x_offset).to_bits()
        );
    }

    #[test]
    fn case_mapping_respects_the_language_only_for_small_caps() {
        let (fonts, id, chains) = fonts();
        let mut run = text_run("iß");
        run.all_caps = true;
        run.small_caps = true;
        run.attrs.lang = Some("tr-TR".to_string());
        let all_caps = glyphs(&run, &fonts, &chains);
        assert_eq!(all_caps.len(), 3);
        assert_eq!(all_caps[0].id, id_of(&fonts, id, 'I'));
        assert_eq!(all_caps[0].source, Some(0..1));
        assert!(all_caps[1..].iter().all(|glyph| glyph.source == Some(1..3)));
        run.all_caps = false;
        let small_caps = glyphs(&run, &fonts, &chains);
        assert_eq!(small_caps[0].id, id_of(&fonts, id, 'İ'));
    }

    #[test]
    fn leader_repeats_start_at_fresh_origins_in_both_directions() {
        let (fonts, id, chains) = fonts();
        let stamp = ".-";
        let mut run = text_run(&stamp.repeat(3));
        let font = FontSpecCache::default().font(&run.font).unwrap();
        for rtl in [false, true] {
            run.attrs.leader_glyphs = Some(Box::new(LeaderGlyphMetadata {
                glyph: Some(stamp.to_string()),
                count: Some(3),
                x: Number::from_f64(3.125),
                baseline_y: Number::from_f64(40.0),
                advance: Number::from_f64(12.2),
                size: Number::from_f64(12.0),
                font_id: Some(id.to_u32()),
                color: Some("#123456".to_string()),
                rtl: Some(rtl),
                ..LeaderGlyphMetadata::default()
            }));
            let prepared =
                PreparedText::new(&run, &font, |_| panic!("leader charges in its pass")).unwrap();
            let mut costs = Vec::new();
            let mut glyphs = Vec::new();
            let mut fills = 0;
            place_text(&prepared, &fonts, &chains, |event| {
                match event {
                    PlacementEvent::Charge(cost) => costs.push(cost),
                    PlacementEvent::LeaderFill(fill) => assert_eq!(fill, "#123456"),
                    PlacementEvent::Segment(segment) => {
                        assert_eq!(segment.fill, "#123456");
                        assert_eq!(segment.size, 12.0);
                        fills += 1;
                    }
                    PlacementEvent::Glyph(glyph) => glyphs.push(glyph),
                }
                Ok(())
            })
            .unwrap();
            assert_eq!(costs, [6, 0]);
            assert_eq!(fills, 3);
            assert_eq!(glyphs.len(), 6);
            let shaped =
                shape_with_properties(&fonts, id, stamp, 12.0, &[], direction(rtl), None).unwrap();
            for (index, repeat) in glyphs.as_chunks::<2>().0.iter().enumerate() {
                let visual_index = if rtl { 2 - index } else { index };
                let mut pen = 3.125 + visual_index as f32 * 12.2;
                for (glyph, shaped) in repeat.iter().zip(&shaped) {
                    assert_eq!(glyph.id, shaped.glyph_id);
                    assert_eq!(glyph.x.to_bits(), (pen + shaped.x_offset).to_bits());
                    assert_eq!(glyph.y.to_bits(), (40.0 - shaped.y_offset).to_bits());
                    let start = index * 2 + shaped.cluster as usize;
                    assert_eq!(glyph.source, Some(start..start + 1));
                    pen += shaped.x_advance;
                }
            }
        }
    }

    fn leader_sources_left_to_right(text: &str, rtl: bool) -> Vec<Option<Range<usize>>> {
        let (fonts, id, chains) = fonts();
        let mut run = text_run(text);
        run.attrs.leader_glyphs = Some(Box::new(LeaderGlyphMetadata {
            glyph: Some(".-".to_string()),
            count: Some(3),
            advance: Number::from_f64(20.0),
            font_id: Some(id.to_u32()),
            rtl: Some(rtl),
            ..LeaderGlyphMetadata::default()
        }));
        let mut glyphs = glyphs(&run, &fonts, &chains);
        glyphs.sort_by(|left, right| left.x.total_cmp(&right.x));
        glyphs.into_iter().map(|glyph| glyph.source).collect()
    }

    #[test]
    fn rtl_leader_sources_descend_from_left_to_right() {
        assert_eq!(
            leader_sources_left_to_right(".-.-.-", true),
            [
                Some(5..6),
                Some(4..5),
                Some(3..4),
                Some(2..3),
                Some(1..2),
                Some(0..1),
            ]
        );
    }

    #[test]
    fn leader_sources_cover_only_existing_repeats() {
        assert_eq!(
            leader_sources_left_to_right(".-.-", false),
            [Some(0..1), Some(1..2), Some(2..3), Some(3..4), None, None]
        );
        assert_eq!(
            leader_sources_left_to_right(".-.-", true),
            [None, None, Some(3..4), Some(2..3), Some(1..2), Some(0..1)]
        );
    }

    #[test]
    fn supplied_glyphs_keep_positions_ids_and_bold_even_with_malformed_clusters() {
        let run = serde_json::from_value(json!({
            "fontId": 123, "size": 12.5, "color": "#123456", "text": "éA",
            "rtl": true, "allCaps": true, "smallCaps": true, "wordSpacing": 50,
            "leaderGlyphs": {"glyph": ".", "count": 100, "advance": 5},
            "syntheticBold": true,
            "glyphs": [
                {"id": 80, "x": 38.25, "y": 17.5, "cluster": 2, "advance": 8.5},
                {"id": 22, "x": 21.75, "y": 15.25, "cluster": 0, "advance": -1},
                {"id": 91, "x": 12.5, "y": 19.0, "cluster": 1, "advance": 0}
            ]
        }))
        .unwrap();
        let prepared = PreparedGlyphRun::new(&run, |event| {
            assert!(matches!(event, PlacementEvent::Charge(3)));
            Ok(())
        })
        .unwrap()
        .unwrap();
        let mut glyphs = Vec::new();
        place_glyph_run(&prepared, |event| {
            match event {
                PlacementEvent::Segment(segment) => {
                    assert_eq!(segment.font, FontId::from_u32(123));
                    assert!(segment.synthetic_bold);
                    assert!(!segment.skew);
                }
                PlacementEvent::Glyph(glyph) => glyphs.push(glyph),
                _ => panic!("unexpected placement event"),
            }
            Ok(())
        })
        .unwrap();
        assert_eq!(glyphs.len(), run.glyphs.len());
        for ((glyph, supplied), source) in
            glyphs
                .iter()
                .zip(run.glyphs)
                .zip([Some(2..3), Some(0..2), None])
        {
            assert_eq!(glyph.id, supplied.id);
            assert_eq!(glyph.x, supplied.x as f32);
            assert_eq!(glyph.y, supplied.y as f32);
            assert_eq!(glyph.advance, supplied.advance as f32);
            assert_eq!(glyph.source, source);
        }
    }

    #[test]
    fn text_primitive_kerning_advances_match_measurement() {
        let (fonts, id, chains) = fonts();
        let mut advances = Vec::new();
        for threshold in [None, Some(8.0)] {
            let kern = ooxml_text::kern_enabled(24, if threshold.is_some() { 16 } else { 0 });
            let mut run = text_run("AV");
            run.attrs.font_features = kern.then(|| {
                Box::new(vec![ShapeFeature {
                    tag: *b"kern",
                    value: 1,
                }])
            });
            let placed = advance(&run, &fonts, &chains);
            let measured: serde_json::Value = serde_json::from_str(
                &ooxml_text::measure_paragraph_json(
                    &fonts,
                    &json!({
                        "block": {"kind": "paragraph", "runs": [{
                            "kind": "text", "text": "AV", "kerningMinPt": threshold,
                            "wordFeatures": ooxml_text::ligature_features(None, None),
                        }]},
                        "maxWidth": 1000, "fontChains": {"liberation sans|0|0": [id.to_u32()]},
                        "defaults": {"fontSize": 12, "fontFamily": "Liberation Sans"},
                        "authoritativeShaping": true,
                    })
                    .to_string(),
                )
                .unwrap(),
            )
            .unwrap();
            let measured = measured["lines"][0]["width"].as_f64().unwrap() as f32;
            assert!(
                (placed - measured).abs() < 0.001,
                "{placed} against {measured}"
            );
            advances.push(placed);
        }
        let width = |text| {
            ooxml_text::shape(&fonts, id, text, 16.0, &[])
                .unwrap()
                .iter()
                .map(|glyph| glyph.x_advance)
                .sum::<f32>()
        };
        assert!((advances[0] - (width("A") + width("V"))).abs() < 0.001);
        assert!(advances[1] < advances[0]);
    }

    #[test]
    fn small_caps_advance_matches_synthesized_measure() {
        let (fonts, id, chains) = fonts();
        let mut run = text_run("Small Caps");
        run.small_caps = true;
        let features = docx_paint_features(None);
        let measure = |text| {
            shape_with_word_features(&fonts, id, text, 16.0, &features, ShapeDirection::Ltr, None)
                .unwrap()
                .iter()
                .map(|glyph| glyph.x_advance)
                .sum::<f32>()
        };
        let scale = ooxml_text::BROWSER_SMALL_CAPS_ADVANCE_SCALE;
        let expected =
            measure("S") + measure("MALL") * scale + measure(" C") + measure("APS") * scale;
        let placed = advance(&run, &fonts, &chains);
        assert!(
            (placed - expected).abs() < 0.01,
            "{placed} against {expected}"
        );
        assert!(placed < measure("SMALL CAPS"));
    }

    #[test]
    fn parses_layout_font_shorthands() {
        let regular = parse_font("400 16px Liberation Sans, sans-serif").unwrap();
        assert_eq!(regular.family, "Liberation Sans");
        assert_eq!(regular.size, 16.0);
        assert!(!regular.bold);
        assert!(!regular.italic);

        let styled =
            parse_font("italic small-caps 700 12.5px \"Aptos Display\", sans-serif").unwrap();
        assert_eq!(styled.family, "Aptos Display");
        assert_eq!(styled.size, 12.5);
        assert!(styled.bold);
        assert!(styled.italic);
        assert!(styled.small_caps);
    }

    #[test]
    fn spec_cache_reuses_one_parse_per_raw_string() {
        let mut cache = FontSpecCache::default();
        let first = cache
            .font("400 16px Liberation Sans, sans-serif")
            .expect("parse");
        let second = cache
            .font("400 16px Liberation Sans, sans-serif")
            .expect("parse");
        assert!(Rc::ptr_eq(&first, &second));
        assert_eq!(first.spec.family, "Liberation Sans");
        assert_eq!(first.chain_key, "liberation sans|0|0");
        assert_eq!(cache.entries.len(), 1);

        let bold = cache
            .font("700 16px Liberation Sans, sans-serif")
            .expect("parse");
        assert!(!Rc::ptr_eq(&bold, &first));
        assert!(bold.spec.bold && !bold.spec.italic);
        assert_ne!(bold.chain_key, first.chain_key);

        let italic = cache
            .font("italic 16px Liberation Sans, sans-serif")
            .expect("parse");
        assert!(italic.spec.italic && !italic.spec.bold);
        assert_ne!(italic.chain_key, bold.chain_key);
        assert_eq!(cache.entries.len(), 3);

        assert!(cache.font("16 Liberation Sans").is_err());
        assert!(cache.font("px").is_err());
        assert_eq!(cache.entries.len(), 3);
    }

    #[test]
    fn the_spec_cache_stops_keeping_shorthands_past_its_budgets() {
        let mut counted = FontSpecCache::default();
        for index in 0..MAX_CACHED_FONT_SPECS + 8 {
            let font = format!("400 {}12px Carlito, sans-serif", " ".repeat(index));
            assert_eq!(counted.font(&font).expect("parse").spec.family, "Carlito");
        }
        assert_eq!(counted.entries.len(), MAX_CACHED_FONT_SPECS);
        assert!(counted.key_bytes <= MAX_FONT_SPEC_KEY_BYTES);

        let mut oversized = FontSpecCache::default();
        let padding = " ".repeat(MAX_FONT_SPEC_KEY_BYTES);
        for index in 0..4 {
            let font = format!("400 {padding}{}12px Carlito, sans-serif", " ".repeat(index));
            assert_eq!(oversized.font(&font).expect("parse").spec.family, "Carlito");
        }
        assert!(oversized.entries.is_empty());
        assert_eq!(oversized.key_bytes, 0);
    }

    #[test]
    fn glyphs_are_placed_at_their_share_of_the_text_size() {
        for (scale, expected) in [(None, 16.0), (Some(80), 12.8)] {
            let run = serde_json::from_value(serde_json::json!({
                "fontId": 0, "size": 16.0, "color": "#000000", "text": "b", "smallCapsScale": scale,
                "glyphs": [{ "id": 1, "x": 0.0, "y": 0.0, "cluster": 0, "advance": 8.0 }]
            }))
            .unwrap();
            let prepared = PreparedGlyphRun::new(&run, |_| Ok(())).unwrap().unwrap();
            let mut size = 0.0;
            place_glyph_run(&prepared, |event| {
                if let PlacementEvent::Segment(segment) = event {
                    size = segment.size;
                }
                Ok(())
            })
            .unwrap();
            assert!((size - expected).abs() < 0.001, "{size}");
        }
    }

    #[test]
    fn supplied_glyph_run_propagates_synthetic_italic_to_segment_skew() {
        let run = serde_json::from_value(json!({
            "fontId": 7, "size": 16, "color": "#000000", "text": "楷",
            "syntheticItalic": true,
            "glyphs": [{"id": 1, "x": 10, "y": 20, "cluster": 0, "advance": 16}]
        }))
        .unwrap();
        let prepared = PreparedGlyphRun::new(&run, |_| Ok(())).unwrap().unwrap();
        let mut skew = None;
        place_glyph_run(&prepared, |event| {
            if let PlacementEvent::Segment(segment) = event {
                skew = Some(segment.skew);
            }
            Ok(())
        })
        .unwrap();
        assert_eq!(skew, Some(true));
    }

    #[test]
    fn text_placement_skews_only_upright_faces_when_italic_is_requested() {
        let mut fonts = FontStore::new();
        let regular = fonts
            .register(
                include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf").to_vec(),
            )
            .unwrap();
        let italic = fonts
            .register(
                include_bytes!("../../../packages/fonts/assets/LiberationSans-Italic.ttf").to_vec(),
            )
            .unwrap();
        let chains = FontChains::from([
            ("upright|0|1".to_string(), vec![regular]),
            ("slanted|0|1".to_string(), vec![italic]),
        ]);
        for (family, expected) in [("Upright", true), ("Slanted", false)] {
            let mut run = text_run("Ab");
            run.font = format!("italic 400 16px {family}, sans-serif");
            let font = FontSpecCache::default().font(&run.font).unwrap();
            let prepared = PreparedText::new(&run, &font, |_| Ok(())).unwrap();
            let mut skew = None;
            place_text(&prepared, &fonts, &chains, |event| {
                if let PlacementEvent::Segment(segment) = event {
                    skew = Some(segment.skew);
                }
                Ok(())
            })
            .unwrap();
            assert_eq!(skew, Some(expected), "{family}");
        }
    }
}
