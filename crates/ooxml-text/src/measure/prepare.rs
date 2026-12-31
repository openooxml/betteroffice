//! Run preparation: validate each run, resolve its font chain, segment it
//! into same-font subranges, shape each subrange, and fold the shaped
//! advances back onto the run's *original* characters with UTF-16 offsets.
//!
//! Everything downstream (the line filler) works on the per-character
//! advance tables built here, so all UTF-8 ↔ UTF-16 and shaped-cluster ↔
//! character conversion happens in exactly one place.
//!
//! The decisions this module owns:
//!
//! - **Which face each character gets.** The run's `w:rFonts` slots are
//!   applied per character — complex script, East Asian, ASCII, high ANSI —
//!   with combining marks inheriting the previous character's slot. The
//!   complex slot also swaps in `w:bCs`, `w:iCs`, `w:szCs` and the `w:lang`
//!   bidi tag. One OOXML run can therefore legitimately span Latin, East
//!   Asian and complex faces without splitting its source positions.
//! - **What is shaped in place of what.** `w:caps` uppercases before shaping,
//!   honouring the Turkish and Azerbaijani dotted-I rules, and may expand one
//!   character into several (ß → SS). `w:smallCaps` prefers a real `smcp`
//!   substitution and otherwise synthesizes uppercase at a scaled advance.
//!   `w:w` multiplies every advance and `w:kern` gates pair kerning.
//! - **Where shaping segments.** A segment continues while font, advance
//!   scale, UBA level, size, baseline shift, language and feature list all
//!   hold, so kerning and ligatures survive inside it. Splitting at a level
//!   boundary keeps every segment a single directional run, which is what
//!   lets the resolved direction be passed to the shaper explicitly.
//! - **Where lines may break.** UAX-14 opportunities over the original text,
//!   translated to cluster indices. The trivial end-of-text opportunity is
//!   dropped; interior mandatory breaks cannot occur, because control
//!   characters are refused up front.
//! - **How images flow.** An anchored floating image is skipped, a
//!   `topAndBottom` or block image takes its own line, everything else is
//!   inline. A dimensionless image is zero-size, never a refusal.

use crate::auto_space::AutoSpace;
use crate::caps::{
    BROWSER_SMALL_CAPS_ADVANCE_SCALE, WORD_SMALL_CAPS_ADVANCE_SCALE, uppercase_for_language,
};
use crate::font_store::{FontId, FontStore, covered_character};
use crate::line_break::word_break_opportunities;
use crate::scripts::is_joining_or_indic;
use crate::shape::{
    ShapeContext, ShapeDirection, ShapeFeature, is_nonspacing_mark, shape_in_context,
    shape_with_direction,
};
use crate::word_metrics::{kern_enabled, kern_features};

use super::font_slots::{FontSlot, char_slot};
use super::input::{DefaultsIn, FontChains, MeasureRequest, RunIn, validate_pt_size};
use super::packed_glyphs::MeasuredGlyph;
use super::{MAX_RUN_TEXT_BYTES, MeasureError, needs_glyph, pt_to_px, symbol_character};

/// Longest fallback chain a run keeps resolved per slot. Chains past it are
/// rebuilt per character instead, so keeping them can never cost more memory
/// than resolving them did. Not a limit on input: nothing is refused.
const MAX_KEPT_CHAIN_IDS: usize = 64;

#[derive(Debug, Clone, Copy)]
pub(super) struct TextContent {
    pub(super) only_plain_spaces: bool,
    pub(super) has_nbsp: bool,
    pub(super) has_other_whitespace: bool,
    pub(super) has_visible_text: bool,
}

impl TextContent {
    pub(super) fn from_chars(chars: impl Iterator<Item = char>) -> Self {
        let mut content = Self {
            only_plain_spaces: true,
            has_nbsp: false,
            has_other_whitespace: false,
            has_visible_text: false,
        };
        for ch in chars {
            content.only_plain_spaces &= ch == ' ';
            match ch {
                ' ' => {}
                '\u{a0}' | '\u{2007}' | '\u{202f}' => content.has_nbsp = true,
                ch if ch.is_whitespace() => content.has_other_whitespace = true,
                ch if needs_glyph(ch) => content.has_visible_text = true,
                _ => {}
            }
        }
        content
    }
}

/// One indivisible shaped cluster of a run. A cluster may cover several
/// source characters (ligature or combining sequence), so every downstream
/// wrap/hit boundary is cluster-safe by construction.
#[derive(Debug, Clone, Copy)]
pub(super) struct CharAdv {
    /// UTF-16 code-unit offset of this cluster in the original text.
    pub utf16_offset: u32,
    /// UTF-16 code units covered by the complete shaped cluster.
    pub utf16_len: u32,
    pub source_chars: u32,
    pub advance: f32,
    pub is_space: bool,
    /// ASCII space or U+3000: trailing instances ignore wrap fit, never justify-compressed.
    pub is_fit_space: bool,
    pub(super) content: TextContent,
    pub level: u8,
    pub logical_order: u32,
    pub font_size_pt: f32,
    pub metrics_font: FontId,
    pub baseline_shift_px: f32,
}

impl CharAdv {
    pub fn advance_with_spacing(&self, spacing: f32) -> f32 {
        self.advance + spacing * self.source_chars as f32
    }
}

/// One shaping call of a run: the face that shaped `utf16_start..utf16_end`
/// at `level`, as [`FontStore::canonical_face`] names it, and its glyphs in
/// [`MeasuredShaping::glyphs`].
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct ShapedSegment {
    pub font: FontId,
    pub utf16_start: u32,
    pub utf16_end: u32,
    pub glyph_start: u32,
    pub glyph_end: u32,
    pub level: u8,
    pub small_caps: bool,
}

/// The glyphs a run was measured with, kept only under `authoritativeShaping`.
/// Segments ascend in logical order and do not overlap.
#[derive(Debug, Clone, Default)]
pub(super) struct MeasuredShaping {
    pub segments: Vec<ShapedSegment>,
    pub glyphs: Vec<MeasuredGlyph>,
}

impl MeasuredShaping {
    /// The segment that shaped the cluster starting at UTF-16 offset `at`.
    pub fn segment_at(&self, at: u32) -> Option<&ShapedSegment> {
        let index = self
            .segments
            .partition_point(|segment| segment.utf16_end <= at);
        self.segments
            .get(index)
            .filter(|segment| segment.utf16_start <= at)
    }

    /// The glyphs of `segment` whose clusters start in `start..end`, in visual
    /// order. Shaped clusters are monotonic in visual order, ascending left to
    /// right and descending right to left, so a cut at cluster boundaries
    /// needs no reshaping.
    pub fn glyphs_in(&self, segment: &ShapedSegment, start: u32, end: u32) -> &[MeasuredGlyph] {
        let glyphs = self
            .glyphs
            .get(segment.glyph_start as usize..segment.glyph_end as usize)
            .unwrap_or(&[]);
        let (from, to) = if crate::bidi::level_is_rtl(segment.level) {
            (
                glyphs.partition_point(|glyph| glyph.cluster >= end),
                glyphs.partition_point(|glyph| glyph.cluster >= start),
            )
        } else {
            (
                glyphs.partition_point(|glyph| glyph.cluster < start),
                glyphs.partition_point(|glyph| glyph.cluster < end),
            )
        };
        &glyphs[from..to.max(from)]
    }
}

/// A text run ready for line filling.
#[derive(Debug, Clone)]
pub(super) struct PreparedText {
    pub chars: Vec<CharAdv>,
    pub shaped: MeasuredShaping,
    /// Total UTF-16 length of the original text.
    pub utf16_len: u32,
    /// Character indices (into `chars`) where a line may break — i.e. the
    /// next line would start at that character. UAX-14 opportunities,
    /// excluding the trivial end-of-text one.
    pub breaks: Vec<usize>,
    pub letter_spacing: f32,
    /// Points used for line-metric bookkeeping.
    pub font_size_pt: f32,
    /// Font whose tables drive this run's line metrics.
    pub metrics_font: FontId,
    pub baseline_shift_px: f32,
}

/// Tab run prepared for grid placement and line metrics. Its width is not
/// known until fill time — it depends on the line's current x — but its font
/// already contributes to line metrics.
#[derive(Debug, Clone, Copy)]
pub(super) struct PreparedTab {
    /// Points, for line-metrics bookkeeping.
    pub font_size_pt: f32,
    /// Head of the run's fallback chain (metrics source).
    pub metrics_font: FontId,
    pub bidi_level: u8,
}

/// Field run measured from its cached display text; the live value is
/// substituted at paint time.
#[derive(Debug, Clone, Copy)]
pub(super) struct PreparedField {
    pub width: f32,
    /// Points, for line-metrics bookkeeping.
    pub font_size_pt: f32,
    /// Head of the run's fallback chain (metrics source).
    pub metrics_font: FontId,
    pub baseline_shift_px: f32,
    pub bidi_level: u8,
}

/// Image dimensions and wrap distances.
#[derive(Debug, Clone, Copy)]
pub(super) struct PreparedImage {
    pub width: f32,
    pub height: f32,
    pub dist_top: f32,
    pub dist_bottom: f32,
    pub depth: Option<f32>,
    pub bidi_level: u8,
}

#[derive(Debug, Clone)]
pub(super) enum PreparedRun {
    Text(PreparedText),
    LineBreak,
    Tab(PreparedTab),
    Field(PreparedField),
    InlineImage(PreparedImage),
    /// Authored-size image occupying its own line.
    OwnLineImage(PreparedImage),
    /// Anchored floating image: the host positions it, so it contributes no
    /// width and no line growth — but its declared width still counts toward
    /// the following-runs width after a tab.
    SkippedImage {
        width: f32,
        bidi_level: u8,
    },
    /// Hidden text retains its logical span but has no layout footprint.
    Hidden {
        utf16_len: u32,
    },
}

/// Characters that UAX-14 treats as mandatory breaks (plus tab, which DOCX
/// represents as a `TabRun`). Their appearance inside a text run means the
/// block needs the host fallback.
fn is_disallowed_control(c: char) -> bool {
    matches!(
        c,
        '\n' | '\r' | '\t' | '\u{000b}' | '\u{000c}' | '\u{0085}' | '\u{2028}' | '\u{2029}'
    )
}

/// Per-char UBA embedding level for `text` under `base`, in logical order.
/// Levels drive shaping segmentation and direction (a shaped segment must be
/// a single directional run); line
/// breaking, spans, and widths all stay in logical order.
fn char_levels(text: &str, base: crate::bidi::BaseDirection) -> Vec<u8> {
    if text.is_empty() {
        return Vec::new();
    }
    let paras = crate::bidi::bidi_paragraphs(text, base);
    let mut runs = paras.iter().flat_map(|p| p.runs.iter());
    let mut cur = runs.next();
    let mut levels = Vec::new();
    for (byte, _) in text.char_indices() {
        while let Some(r) = cur {
            if byte < r.end {
                break;
            }
            cur = runs.next();
        }
        levels.push(cur.map_or(0, |r| r.level));
    }
    levels
}

fn shape_direction(level: u8) -> ShapeDirection {
    if crate::bidi::level_is_rtl(level) {
        ShapeDirection::Rtl
    } else {
        ShapeDirection::Ltr
    }
}

/// UBA base direction for a run's text: Word's `w:bidi` paragraph property
/// and the run-level `w:rtl` flag both force an RTL base; otherwise LTR
/// (a Word paragraph is LTR unless `bidi` is set — never first-strong).
/// The base only affects neutral characters' levels, i.e. segmentation,
/// never advance sums.
fn base_direction(run_rtl: bool, input: &MeasureRequest<'_>) -> crate::bidi::BaseDirection {
    if run_rtl || input.block.attrs.as_ref().is_some_and(|a| a.bidi) {
        crate::bidi::BaseDirection::Rtl
    } else {
        crate::bidi::BaseDirection::Ltr
    }
}

/// Rejects a chain naming an id the store does not hold. Unlike a missing
/// chain this is [`MeasureError::Invalid`] — the host contradicted itself
/// rather than merely omitting something.
pub(super) fn validate_chain(store: &FontStore, chain: &[FontId]) -> Result<(), MeasureError> {
    for &id in chain {
        store.metrics(id).map_err(|_| {
            MeasureError::Invalid(format!("unknown font id {} in chain", id.to_u32()))
        })?;
    }
    Ok(())
}

/// Prepares every run of the block, preserving run indices one-to-one so the
/// filler's spans address the input directly. Bidi levels are resolved across
/// the whole paragraph first, since a run's neutrals depend on its neighbours.
/// An unrecognized `kind` is refused.
pub(super) fn prepare_runs(
    store: &FontStore,
    input: &MeasureRequest<'_>,
) -> Result<Vec<PreparedRun>, MeasureError> {
    let result = prepare_runs_inner(store, input);
    if matches!(&result, Err(MeasureError::Unsupported(reason)) if reason == "uncovered character")
    {
        scan_base_latin_coverage(store, input);
    }
    result
}

fn prepare_runs_inner(
    store: &FontStore,
    input: &MeasureRequest<'_>,
) -> Result<Vec<PreparedRun>, MeasureError> {
    let bidi_levels = paragraph_run_levels(input);
    let mut prepared = Vec::with_capacity(input.block.runs.len());
    for (run_index, run) in input.block.runs.iter().enumerate() {
        let levels = bidi_levels.get(run_index).map(Vec::as_slice).unwrap_or(&[]);
        let object_level = levels.first().copied().unwrap_or(0);
        match run.kind.as_str() {
            "lineBreak" => prepared.push(PreparedRun::LineBreak),
            "text" if run.hidden => prepared.push(PreparedRun::Hidden {
                utf16_len: run
                    .text
                    .as_deref()
                    .unwrap_or("")
                    .chars()
                    .map(|c| c.len_utf16() as u32)
                    .sum(),
            }),
            "text" => prepared.push(PreparedRun::Text(prepare_text_run(
                store,
                input,
                run,
                levels,
                run_shape_context(input, &bidi_levels, run_index),
            )?)),
            "tab" => prepared.push(PreparedRun::Tab(prepare_tab_run(
                store,
                input,
                run,
                object_level,
            )?)),
            "image" => prepared.push(prepare_image_run(run, object_level)?),
            "horizontalRule" if run.hidden => prepared.push(PreparedRun::Hidden { utf16_len: 1 }),
            "horizontalRule" => {
                let mut rule = prepare_field_run(store, input, run, object_level)?;
                rule.width = validate_image_dim(run.width.unwrap_or(0.0), "run.width")?;
                prepared.push(PreparedRun::Field(rule));
            }
            "field" => prepared.push(PreparedRun::Field(prepare_field_run(
                store,
                input,
                run,
                object_level,
            )?)),
            other => {
                return Err(MeasureError::Unsupported(format!("run kind {other:?}")));
            }
        }
    }
    apply_auto_space(input, &mut prepared);
    Ok(prepared)
}

/// How many characters of a neighbouring run the shaper can look at.
const SHAPE_CONTEXT_CHARS: usize = 5;

/// The neighbouring text a run's edges shape against: a word split across
/// adjacent text runs joins when both sides would shape alike. Only authoritative
/// shaping takes it, since paint then draws the same glyphs; a host that reshapes
/// runs on its own would disagree with the measured widths.
fn run_shape_context<'a>(
    input: &'a MeasureRequest<'_>,
    levels: &[Vec<u8>],
    run_index: usize,
) -> ShapeContext<'a> {
    if !input.authoritative_shaping {
        return ShapeContext::default();
    }
    let runs = &input.block.runs;
    let before = adjacent_text_run((0..run_index).rev().map(|index| (index, &runs[index])))
        .filter(|&(index, _)| edges_shape_alike(input, levels, index, run_index))
        .map_or("", |(_, text)| {
            let start = text
                .char_indices()
                .rev()
                .nth(SHAPE_CONTEXT_CHARS - 1)
                .map_or(0, |(byte, _)| byte);
            &text[start..]
        });
    let after = adjacent_text_run(runs.iter().enumerate().skip(run_index + 1))
        .filter(|&(index, _)| edges_shape_alike(input, levels, run_index, index))
        .map_or("", |(_, text)| {
            let end = text
                .char_indices()
                .nth(SHAPE_CONTEXT_CHARS)
                .map_or(text.len(), |(byte, _)| byte);
            &text[..end]
        });
    ShapeContext { before, after }
}

/// The first run with text in `runs`, unless anything but an empty text run
/// comes before it.
fn adjacent_text_run<'a>(
    runs: impl Iterator<Item = (usize, &'a RunIn)>,
) -> Option<(usize, &'a str)> {
    for (index, run) in runs {
        if run.kind != "text" || run.hidden {
            return None;
        }
        let text = run.text.as_deref().unwrap_or("");
        if !text.is_empty() {
            return Some((index, text));
        }
    }
    None
}

/// Whether the end of run `left` and the start of run `right` are joining or
/// Indic text at one bidi level, with every property shaping takes from their
/// `w:rFonts` slot equal. Differences outside that slot, such as an ASCII font
/// or a colour, do not count.
fn edges_shape_alike(
    input: &MeasureRequest<'_>,
    levels: &[Vec<u8>],
    left: usize,
    right: usize,
) -> bool {
    let runs = &input.block.runs;
    let (left_run, right_run) = (&runs[left], &runs[right]);
    let base = |ch: &char| !is_nonspacing_mark(*ch);
    let (Some(left_char), Some(right_char)) = (
        left_run
            .text
            .as_deref()
            .and_then(|t| t.chars().rev().find(base)),
        right_run.text.as_deref().and_then(|t| t.chars().find(base)),
    ) else {
        return false;
    };
    if !is_joining_or_indic(left_char) || !is_joining_or_indic(right_char) {
        return false;
    }
    let edge_level = |index: usize, level: fn(&[u8]) -> Option<&u8>| {
        levels.get(index).and_then(|levels| level(levels)).copied()
    };
    let (left_level, right_level) = (
        edge_level(left, <[u8]>::last),
        edge_level(right, <[u8]>::first),
    );
    if left_level.is_none() || left_level != right_level {
        return false;
    }
    let (left_family, left_style, left_size, left_language) =
        edge_shaping(input, left_run, left_char);
    let (right_family, right_style, right_size, right_language) =
        edge_shaping(input, right_run, right_char);
    left_family.eq_ignore_ascii_case(right_family)
        && left_style == right_style
        && left_size == right_size
        && left_language == right_language
}

/// What shaping takes from `run` for `ch`: family, weight and slant, size and
/// baseline shift, language, all from `ch`'s `w:rFonts` slot.
fn edge_shaping<'a>(
    input: &'a MeasureRequest<'_>,
    run: &'a RunIn,
    ch: char,
) -> (&'a str, (bool, bool), (f32, f32), Option<&'a str>) {
    let hint = run
        .font_slots
        .as_ref()
        .and_then(|slots| slots.hint.as_deref());
    let slot = char_slot(
        ch,
        run.complex_script,
        hint == Some("eastAsia"),
        FontSlot::HAnsi,
    );
    let default_size = run.font_size.unwrap_or(input.defaults.font_size);
    let (bold, italic, size) = if slot == FontSlot::Cs {
        (
            run.bold_cs.unwrap_or(run.bold),
            run.italic_cs.unwrap_or(run.italic),
            run.font_size_cs.unwrap_or(default_size),
        )
    } else {
        (run.bold, run.italic, default_size)
    };
    (
        family_for_slot(run, slot, &input.defaults.font_family),
        (bold, italic),
        script_metrics(size, run),
        language_for_slot(run, slot),
    )
}

/// Widens the cluster before each East Asian / Latin boundary by the
/// paragraph's auto-space (`w:autoSpaceDE` / `w:autoSpaceDN`). Boundaries
/// straddle runs, so this walks the prepared paragraph once; anything that is
/// not adjacent text — a tab, image, field, line break or hidden run — ends
/// the adjacency rather than spacing across it.
fn apply_auto_space(input: &MeasureRequest<'_>, prepared: &mut [PreparedRun]) {
    let attrs = input.block.attrs.as_ref();
    let auto = AutoSpace::from_options(
        attrs.and_then(|a| a.auto_space_de),
        attrs.and_then(|a| a.auto_space_dn),
    );
    if !auto.any() {
        return;
    }
    let mut widen: Vec<(usize, usize, f32)> = Vec::new();
    let mut previous: Option<(usize, usize, char, f32)> = None;
    for (run_index, run) in prepared.iter().enumerate() {
        let PreparedRun::Text(text) = run else {
            previous = None;
            continue;
        };
        let Some(source) = input
            .block
            .runs
            .get(run_index)
            .and_then(|run| run.text.as_deref())
        else {
            previous = None;
            continue;
        };
        let offsets = utf16_chars(source);
        let mut order: Vec<usize> = (0..text.chars.len()).collect();
        order.sort_by_key(|&index| text.chars[index].utf16_offset);
        for index in order {
            let cluster = &text.chars[index];
            let size_px = pt_to_px(cluster.font_size_pt);
            let Some(first) = char_at(&offsets, cluster.utf16_offset) else {
                previous = None;
                continue;
            };
            let last =
                char_before(&offsets, cluster.utf16_offset + cluster.utf16_len).unwrap_or(first);
            if let Some((prev_run, prev_index, prev_char, prev_px)) = previous {
                let extra = auto.extra_px(prev_char, first, prev_px, size_px);
                if extra > 0.0 {
                    widen.push((prev_run, prev_index, extra));
                }
            }
            previous = Some((run_index, index, last, size_px));
        }
    }
    for (run_index, cluster_index, extra) in widen {
        if let Some(PreparedRun::Text(text)) = prepared.get_mut(run_index)
            && let Some(cluster) = text.chars.get_mut(cluster_index)
        {
            cluster.advance += extra;
        }
    }
}

/// `(utf16 offset, char)` for every character of a run, ascending.
/// Each glyph's advance summed onto the segment character its cluster starts
/// at, in the order the characters are first reached. `byte_to_char` maps byte
/// offsets in the shaped text to character indices in
/// `seg_start..seg_start + seg_len`.
fn cluster_advances(
    glyphs: impl Iterator<Item = (usize, f32)>,
    byte_to_char: &[(usize, usize)],
    seg_start: usize,
    seg_len: usize,
) -> Vec<(usize, f32)> {
    let mut slots: Vec<Option<usize>> = vec![None; seg_len];
    let mut clusters: Vec<(usize, f32)> = Vec::new();
    for (cluster, advance) in glyphs {
        // last mapped shaped-char at or before this cluster byte
        let slot = byte_to_char.partition_point(|&(byte, _)| byte <= cluster);
        let Some(&(_, char_index)) = slot.checked_sub(1).and_then(|i| byte_to_char.get(i)) else {
            continue;
        };
        let known = match char_index
            .checked_sub(seg_start)
            .and_then(|offset| slots.get(offset))
        {
            Some(known) => *known,
            None => clusters.iter().position(|(start, _)| *start == char_index),
        };
        match known {
            Some(index) => clusters[index].1 += advance,
            None => {
                if let Some(entry) = char_index
                    .checked_sub(seg_start)
                    .and_then(|offset| slots.get_mut(offset))
                {
                    *entry = Some(clusters.len());
                }
                clusters.push((char_index, advance));
            }
        }
    }
    clusters
}

/// For each source character index below `char_count`, the first cluster whose
/// logical order is that index.
fn first_cluster_by_char(chars: &[CharAdv], char_count: usize) -> Vec<Option<usize>> {
    let mut first = vec![None; char_count];
    for (index, cluster) in chars.iter().enumerate() {
        if let Some(entry) = first.get_mut(cluster.logical_order as usize)
            && entry.is_none()
        {
            *entry = Some(index);
        }
    }
    first
}

fn utf16_chars(text: &str) -> Vec<(u32, char)> {
    let mut offset = 0u32;
    text.chars()
        .map(|ch| {
            let at = offset;
            offset += ch.len_utf16() as u32;
            (at, ch)
        })
        .collect()
}

fn char_at(offsets: &[(u32, char)], offset: u32) -> Option<char> {
    offsets
        .binary_search_by_key(&offset, |entry| entry.0)
        .ok()
        .map(|index| offsets[index].1)
}

fn char_before(offsets: &[(u32, char)], end: u32) -> Option<char> {
    let index = offsets.partition_point(|entry| entry.0 < end);
    index.checked_sub(1).map(|index| offsets[index].1)
}

/// Per-character UBA levels for every run, resolved over the paragraph's
/// concatenated text so neutrals see their real context. Non-text runs stand
/// in as one object-replacement character each. A run carrying `w:rtl`
/// re-resolves on its own text under an RTL base instead.
fn paragraph_run_levels(input: &MeasureRequest<'_>) -> Vec<Vec<u8>> {
    let mut combined = String::new();
    let mut spans = Vec::with_capacity(input.block.runs.len());
    let mut char_cursor = 0usize;
    for run in &input.block.runs {
        let start = char_cursor;
        if run.kind == "text" {
            let text = run.text.as_deref().unwrap_or("");
            combined.push_str(text);
            char_cursor += text.chars().count();
        } else {
            // UBA object replacement preserves neutral inline objects in the
            // surrounding paragraph context instead of defaulting level 0.
            combined.push('\u{fffc}');
            char_cursor += 1;
        }
        spans.push((start, char_cursor));
    }
    let base = if input.block.attrs.as_ref().is_some_and(|attrs| attrs.bidi) {
        crate::bidi::BaseDirection::Rtl
    } else {
        crate::bidi::BaseDirection::Ltr
    };
    let combined_levels = char_levels(&combined, base);
    input
        .block
        .runs
        .iter()
        .zip(spans)
        .map(|(run, (start, end))| {
            if run.kind == "text" && run.rtl {
                char_levels(
                    run.text.as_deref().unwrap_or(""),
                    crate::bidi::BaseDirection::Rtl,
                )
            } else {
                combined_levels.get(start..end).unwrap_or(&[]).to_vec()
            }
        })
        .collect()
}

/// Resolves a tab run's font for line metrics.
fn prepare_tab_run(
    store: &FontStore,
    input: &MeasureRequest<'_>,
    run: &RunIn,
    bidi_level: u8,
) -> Result<PreparedTab, MeasureError> {
    let font_size_pt = run.font_size.unwrap_or(input.defaults.font_size);
    validate_pt_size(font_size_pt, "run.fontSize")?;
    let family = run
        .font_family
        .as_deref()
        .unwrap_or(&input.defaults.font_family);
    let chain = input.chain_for(family, run.bold, run.italic)?;
    validate_chain(store, &chain)?;
    Ok(PreparedTab {
        font_size_pt,
        metrics_font: chain[0],
        bidi_level,
    })
}

/// Security clamp for file-derived image dimensions: finite, non-negative,
/// bounded (never fed raw into line math).
fn validate_image_dim(v: f32, name: &str) -> Result<f32, MeasureError> {
    if v.is_finite() && (0.0..=100_000.0).contains(&v) {
        Ok(v)
    } else {
        Err(MeasureError::Unsupported(format!("{name} out of range")))
    }
}

/// Wrap distances may be authored negative in theory; clamp magnitude only.
fn validate_image_dist(v: f32, name: &str) -> Result<f32, MeasureError> {
    if v.is_finite() && v.abs() <= 100_000.0 {
        Ok(v)
    } else {
        Err(MeasureError::Unsupported(format!("{name} out of range")))
    }
}

/// Classifies an image run, in order: anchored and floating (`position` set
/// plus a float display mode or a text-wrapping wrap type) → skipped;
/// `topAndBottom` or block display → own-line; everything else → inline.
/// Rotation bounds, where present, replace the declared width and height as
/// the layout footprint. Missing dimensions mean zero size, never a refusal.
fn prepare_image_run(run: &RunIn, bidi_level: u8) -> Result<PreparedRun, MeasureError> {
    let wrap = run.wrap_type.as_deref();
    let display = run.display_mode.as_deref();
    // Square, tight, and through wrapping are floating.
    let is_floating =
        display == Some("float") || matches!(wrap, Some("square" | "tight" | "through"));
    if run.position.is_some() && is_floating {
        // Missing floating-image widths count as zero after tabs.
        let width = validate_image_dim(
            run.rotation_bounds
                .as_ref()
                .and_then(|b| b.width)
                .or(run.width)
                .unwrap_or(0.0),
            "run.rotationBounds.width",
        )?;
        return Ok(PreparedRun::SkippedImage { width, bidi_level });
    }

    // Own-line wrap distances default to six pixels.
    if wrap == Some("topAndBottom") || display == Some("block") {
        return Ok(PreparedRun::OwnLineImage(PreparedImage {
            width: validate_image_dim(
                run.rotation_bounds
                    .as_ref()
                    .and_then(|b| b.width)
                    .or(run.width)
                    .unwrap_or(0.0),
                "run.rotationBounds.width",
            )?,
            height: validate_image_dim(
                run.rotation_bounds
                    .as_ref()
                    .and_then(|b| b.height)
                    .or(run.height)
                    .unwrap_or(0.0),
                "run.rotationBounds.height",
            )?,
            dist_top: validate_image_dist(run.dist_top.unwrap_or(6.0), "run.distTop")?,
            dist_bottom: validate_image_dist(run.dist_bottom.unwrap_or(6.0), "run.distBottom")?,
            depth: None,
            bidi_level,
        }));
    }

    Ok(PreparedRun::InlineImage(PreparedImage {
        width: validate_image_dim(
            run.rotation_bounds
                .as_ref()
                .and_then(|b| b.width)
                .or(run.width)
                .unwrap_or(0.0),
            "run.rotationBounds.width",
        )?,
        height: validate_image_dim(
            run.rotation_bounds
                .as_ref()
                .and_then(|b| b.height)
                .or(run.height)
                .unwrap_or(0.0),
            "run.rotationBounds.height",
        )?,
        dist_top: validate_image_dist(run.dist_top.unwrap_or(0.0), "run.distTop")?,
        dist_bottom: validate_image_dist(run.dist_bottom.unwrap_or(0.0), "run.distBottom")?,
        depth: run.baseline_depth.filter(|d| d.is_finite() && *d >= 0.0),
        bidi_level,
    }))
}

/// Measures a field at `fallback` (`"1"` when absent or empty) with the run's
/// family, size, bold and italic. Caps flags and letter spacing do not apply
/// to fields; super/subscript scaling does.
fn prepare_field_run(
    store: &FontStore,
    input: &MeasureRequest<'_>,
    run: &RunIn,
    bidi_level: u8,
) -> Result<PreparedField, MeasureError> {
    let base_size_pt = run.font_size.unwrap_or(input.defaults.font_size);
    validate_pt_size(base_size_pt, "run.fontSize")?;
    let (font_size_pt, _) = script_metrics(base_size_pt, run);
    let family = run
        .font_family
        .as_deref()
        .unwrap_or(&input.defaults.font_family);
    let chain = input.chain_for(family, run.bold, run.italic)?;
    validate_chain(store, &chain)?;
    // Missing and empty field fallbacks measure as `"1"`.
    let fallback = match run.fallback.as_deref() {
        Some(t) if !t.is_empty() => t,
        _ => "1",
    };
    let width = measure_plain_text(
        store,
        &chain,
        fallback,
        pt_to_px(font_size_pt),
        base_direction(run.rtl, input),
        input.font_chains,
        (run.bold, run.italic, family),
        &run.word_features,
        |_, _, _, _| {},
    )?;
    Ok(PreparedField {
        width,
        font_size_pt: base_size_pt,
        metrics_font: chain[0],
        baseline_shift_px: 0.0,
        bidi_level,
    })
}

/// Size and baseline shift for `w:vertAlign`: both scripts shape at 0.75 of
/// the run's size, superscript raised 0.4em and subscript lowered 0.2em.
fn script_metrics(base_size_pt: f32, run: &RunIn) -> (f32, f32) {
    let base_px = pt_to_px(base_size_pt);
    if run.superscript {
        (base_size_pt * 0.75, base_px * 0.4)
    } else if run.subscript {
        (base_size_pt * 0.75, -base_px * 0.2)
    } else {
        (base_size_pt, 0.0)
    }
}

#[derive(Clone, Copy)]
struct FontResolver {
    coverage_only: bool,
    symbols_shape: bool,
    bold: bool,
    italic: bool,
}

impl FontResolver {
    fn resolve(
        self,
        store: &FontStore,
        chain: &[FontId],
        ch: char,
        family: &str,
        track: bool,
    ) -> Option<FontId> {
        if !self.coverage_only || (self.symbols_shape && symbol_character(ch)) {
            return store.resolve_with_family_tracking(
                chain,
                ch,
                self.bold,
                self.italic,
                family,
                track,
            );
        }
        if !needs_glyph(ch) {
            return chain.iter().copied().find(|&id| store.metrics(id).is_ok());
        }
        store
            .resolve_with_family_tracking(chain, ch, self.bold, self.italic, family, track)
            .filter(|&id| covered_character(store, id, ch).ok().flatten().is_some())
    }
}

#[cfg(test)]
fn font_resolver(coverage_only: bool) -> FontResolver {
    styled_font_resolver(coverage_only, false, false, false)
}

fn styled_font_resolver(
    coverage_only: bool,
    symbols_shape: bool,
    bold: bool,
    italic: bool,
) -> FontResolver {
    FontResolver {
        coverage_only,
        symbols_shape,
        bold,
        italic,
    }
}

/// Width of `text` shaped plainly through `chain` — no caps, letter spacing
/// or horizontal scale — for field fallbacks and list markers. Segments split
/// at font and UBA level boundaries under `base`.
#[allow(clippy::too_many_arguments)]
pub(super) fn measure_plain_text(
    store: &FontStore,
    chain: &[FontId],
    text: &str,
    size_px: f32,
    base: crate::bidi::BaseDirection,
    font_chains: FontChains<'_>,
    style: (bool, bool, &str),
    features: &[ShapeFeature],
    mut shaped_run: impl FnMut(&str, FontId, u8, Vec<crate::ShapedGlyph>),
) -> Result<f32, MeasureError> {
    if text.len() > MAX_RUN_TEXT_BYTES {
        return Err(MeasureError::Unsupported(format!(
            "text too long ({} bytes)",
            text.len()
        )));
    }
    if let Some(c) = text.chars().find(|&c| is_disallowed_control(c)) {
        return Err(MeasureError::Unsupported(format!(
            "control character U+{:04X} in text",
            c as u32
        )));
    }

    let levels = char_levels(text, base);
    let mut plan = Vec::new();
    let resolve = styled_font_resolver(
        font_chains.coverage_only(chain),
        font_chains.symbols_shape(),
        style.0,
        style.1,
    );
    for (i, (byte, ch)) in text.char_indices().enumerate() {
        let Some(font) = resolve.resolve(store, chain, ch, style.2, true) else {
            return Err(MeasureError::Unsupported("uncovered character".to_string()));
        };
        let shaped = if ch == '\u{2011}' {
            covered_character(store, font, ch)
                .map_err(|e| MeasureError::Invalid(format!("glyph coverage failed: {e}")))?
                .unwrap_or(ch)
        } else {
            ch
        };
        plan.push((shaped, font, levels[i], byte));
    }

    // shape maximal same-font single-level subranges and sum advances
    let mut width = 0.0f32;
    let mut seg_start = 0;
    while seg_start < plan.len() {
        let (_, font, level, start_byte) = plan[seg_start];
        let mut seg_end = seg_start + 1;
        while seg_end < plan.len() && plan[seg_end].1 == font && plan[seg_end].2 == level {
            seg_end += 1;
        }
        let seg_text: String = plan[seg_start..seg_end].iter().map(|&(c, ..)| c).collect();
        let glyphs = if features.is_empty() {
            shape_with_direction(
                store,
                font,
                &seg_text,
                size_px,
                features,
                shape_direction(level),
            )
        } else {
            crate::shape::shape_with_word_features(
                store,
                font,
                &seg_text,
                size_px,
                features,
                shape_direction(level),
                None,
            )
        }
        .map_err(|e| MeasureError::Invalid(format!("shaping failed: {e}")))?;
        width += glyphs.iter().map(|g| g.x_advance).sum::<f32>();
        let end_byte = plan.get(seg_end).map_or(text.len(), |run| run.3);
        shaped_run(&text[start_byte..end_byte], font, level, glyphs);
        seg_start = seg_end;
    }
    Ok(width)
}

/// The faces measurement gives each character of `text` typed alone into `run`, as it
/// resolves a run's characters: the face the character shapes with, the face its line metrics
/// come from (the head of its `w:rFonts` slot's chain), and whether that slot is the East Asian
/// one (which shapes with the run's East Asian language). `None` for a run measurement
/// transforms as a whole (caps, small caps, `w:cs`), and per character for one in the
/// complex-script slot, a combining mark, or one no face of its chain takes.
pub fn run_character_faces(
    store: &FontStore,
    font_chains: FontChains<'_>,
    defaults: &DefaultsIn,
    run: &RunIn,
    text: &str,
) -> Option<Vec<Option<(FontId, FontId, bool)>>> {
    if run.all_caps || run.small_caps || run.complex_script {
        return None;
    }
    let east_asia_hint =
        run.font_slots.as_ref().and_then(|s| s.hint.as_deref()) == Some("eastAsia");
    let mut chains: [Option<Option<(Vec<FontId>, FontResolver)>>; 4] = [None, None, None, None];
    let mut faces = Vec::with_capacity(text.len());
    for ch in text.chars() {
        // a character typed alone follows no slot it could keep
        let slot = char_slot(ch, false, east_asia_hint, FontSlot::HAnsi);
        if slot == FontSlot::Cs || crate::shape::is_nonspacing_mark(ch) {
            faces.push(None);
            continue;
        }
        let family = family_for_slot(run, slot, &defaults.font_family);
        let entry = chains[slot.index()].get_or_insert_with(|| {
            let style = (run.bold, run.italic);
            let resolved = if slot == FontSlot::EastAsia {
                // as measurement: text can reach a script slot after its fonts were collected
                let base = family_for_slot(run, FontSlot::HAnsi, &defaults.font_family);
                font_chains.script_chain_for(family, base, style, style)
            } else {
                font_chains.chain_for(family, run.bold, run.italic)
            }
            .ok()?;
            validate_chain(store, &resolved).ok()?;
            let resolver = styled_font_resolver(
                font_chains.coverage_only(&resolved),
                font_chains.symbols_shape(),
                run.bold,
                run.italic,
            );
            Some((resolved, resolver))
        });
        faces.push(entry.as_ref().and_then(|(chain, resolver)| {
            resolver
                .resolve(store, chain, ch, family, false)
                .map(|font| (font, chain[0], slot == FontSlot::EastAsia))
        }));
    }
    Some(faces)
}

fn family_for_slot<'a>(run: &'a RunIn, slot: FontSlot, fallback: &'a str) -> &'a str {
    let slots = run.font_slots.as_ref();
    let selected = match slot {
        FontSlot::Ascii => slots.and_then(|s| s.ascii.as_deref()),
        FontSlot::HAnsi => slots.and_then(|s| s.h_ansi.as_deref()),
        FontSlot::EastAsia => slots.and_then(|s| s.east_asia.as_deref()),
        FontSlot::Cs => slots.and_then(|s| s.cs.as_deref()),
    };
    selected
        .or_else(|| slots.and_then(|s| s.h_ansi.as_deref()))
        .or_else(|| slots.and_then(|s| s.ascii.as_deref()))
        .or(run.font_family.as_deref())
        .unwrap_or(fallback)
}

fn language_for_slot(run: &RunIn, slot: FontSlot) -> Option<&str> {
    let language = run.language.as_ref()?;
    match slot {
        FontSlot::EastAsia => language.east_asia.as_deref().or(language.latin.as_deref()),
        FontSlot::Cs => language.bidi.as_deref().or(language.latin.as_deref()),
        FontSlot::Ascii | FontSlot::HAnsi => language.latin.as_deref(),
    }
}

fn scan_base_latin_coverage(store: &FontStore, input: &MeasureRequest<'_>) {
    for run in &input.block.runs {
        if run.kind != "text" || run.hidden {
            continue;
        }
        let mut seen = [[0u32; 64]; 4];
        let mut previous = FontSlot::HAnsi;
        let hint = run
            .font_slots
            .as_ref()
            .and_then(|slots| slots.hint.as_deref())
            == Some("eastAsia");
        let mut chains: [Option<Vec<FontId>>; 4] = [None, None, None, None];
        for ch in run.text.as_deref().unwrap_or("").chars() {
            let slot = char_slot(ch, run.complex_script, hint, previous);
            previous = slot;
            let caps = run.all_caps || (run.small_caps && ch.is_lowercase());
            if !caps && crate::font_store::base_latin_character_index(ch).is_none() {
                continue;
            }
            let family = family_for_slot(run, slot, &input.defaults.font_family);
            let bold = if slot == FontSlot::Cs {
                run.bold_cs.unwrap_or(run.bold)
            } else {
                run.bold
            };
            let italic = if slot == FontSlot::Cs {
                run.italic_cs.unwrap_or(run.italic)
            } else {
                run.italic
            };
            let chain = chains[slot.index()].get_or_insert_with(|| {
                match input.chain_for(family, bold, italic) {
                    Err(_) if matches!(slot, FontSlot::EastAsia | FontSlot::Cs) => {
                        let base =
                            family_for_slot(run, FontSlot::HAnsi, &input.defaults.font_family);
                        input
                            .chain_for(base, bold, italic)
                            .or_else(|_| input.chain_for(base, run.bold, run.italic))
                            .or_else(|_| input.chain_for(base, false, false))
                            .unwrap_or_default()
                    }
                    chain => chain.unwrap_or_default(),
                }
            });
            if chain.len() > MAX_KEPT_CHAIN_IDS {
                continue;
            }
            let characters = if caps {
                uppercase_for_language(ch, language_for_slot(run, slot))
            } else {
                Vec::new()
            };
            let characters: &[char] = if caps {
                &characters
            } else {
                std::slice::from_ref(&ch)
            };
            for &character in characters {
                let Some(index) = crate::font_store::base_latin_character_index(character) else {
                    continue;
                };
                let word = &mut seen[slot.index()][index / 32];
                if *word & (1 << (index % 32)) != 0 {
                    continue;
                }
                *word |= 1 << (index % 32);
                let _ = store
                    .resolve_with_family_tracking(chain, character, bold, italic, family, true);
            }
        }
    }
}

/// Builds a text run's cluster advance table: validate and clamp the run's
/// numbers, plan every character's face and casing, shape the resulting
/// same-style subranges, fold glyph advances back onto original characters,
/// and record the UAX-14 break opportunities.
fn prepare_text_run(
    store: &FontStore,
    input: &MeasureRequest<'_>,
    run: &RunIn,
    resolved_levels: &[u8],
    context: ShapeContext<'_>,
) -> Result<PreparedText, MeasureError> {
    let text = run.text.as_deref().unwrap_or("");
    if text.len() > MAX_RUN_TEXT_BYTES {
        return Err(MeasureError::Unsupported(format!(
            "run text too long ({} bytes)",
            text.len()
        )));
    }
    if let Some(c) = text.chars().find(|&c| is_disallowed_control(c)) {
        return Err(MeasureError::Unsupported(format!(
            "control character U+{:04X} in run text",
            c as u32
        )));
    }

    let default_size_pt = run.font_size.unwrap_or(input.defaults.font_size);
    validate_pt_size(default_size_pt, "run.fontSize")?;
    if let Some(size) = run.font_size_cs {
        validate_pt_size(size, "run.fontSizeCs")?;
    }

    let letter_spacing = run.letter_spacing.unwrap_or(0.0);
    if !(letter_spacing.is_finite() && letter_spacing.abs() <= 1000.0) {
        return Err(MeasureError::Unsupported(
            "letterSpacing out of range".to_string(),
        ));
    }

    // w:w is 1–600 percent; refuse anything outside rather than scale by it.
    let scale = match run.horizontal_scale {
        None => 1.0,
        Some(pct) => {
            if !(pct.is_finite() && pct > 0.0 && pct <= 600.0) {
                return Err(MeasureError::Unsupported(
                    "horizontalScale out of range".to_string(),
                ));
            }
            pct / 100.0
        }
    };

    if let Some(threshold) = run.kerning_min_pt
        && !(threshold.is_finite() && (0.0..=1638.0).contains(&threshold))
    {
        return Err(MeasureError::Unsupported(
            "kerningMinPt out of range".to_string(),
        ));
    }

    // Per-character plan. Font slot, complex-script weight/size and language
    // are resolved before shaping; this lets one OOXML run legitimately use
    // Latin, East Asian and complex-script faces without splitting its source
    // positions or losing cross-character shaping inside a same-style slice.
    struct PlanChar<'a> {
        source: char,
        source_index: usize,
        utf16_offset: u32,
        utf16_len: u32,
        shaped: ShapedChars,
        font: FontId,
        metrics_font: FontId,
        font_size_pt: f32,
        line_font_size_pt: f32,
        baseline_shift_px: f32,
        /// 1.0, or `SMALL_CAPS_ADVANCE_SCALE` for a synthesized small cap.
        advance_scale: f32,
        /// UBA embedding level (odd = RTL) — segmentation only.
        level: u8,
        /// Borrows the tag resolved for this font slot for the life of the plan
        /// instead of owning a copy per character.
        language: Option<&'a str>,
        features: Vec<ShapeFeature>,
    }
    enum ShapedChars {
        One(char),
        // w:caps expansions like ß → SS
        Many(Vec<char>),
    }

    impl ShapedChars {
        /// A one-character expansion is a plain character: space checks
        /// match `One` only.
        fn from_chars(chars: Vec<char>) -> Self {
            match chars.as_slice() {
                [ch] => Self::One(*ch),
                _ => Self::Many(chars),
            }
        }

        /// The character a resolved font is asked to cover. Multi-char
        /// expansions are resolved by their first character, which is what the
        /// font chain had to cover before this plan existed.
        fn first(&self) -> char {
            match self {
                Self::One(ch) => *ch,
                Self::Many(chars) => chars[0],
            }
        }

        fn as_mut_slice(&mut self) -> &mut [char] {
            match self {
                Self::One(ch) => std::slice::from_mut(ch),
                Self::Many(chars) => chars.as_mut_slice(),
            }
        }
    }

    fn supports_smcp(store: &FontStore, font: FontId, ch: char, size_px: f32, level: u8) -> bool {
        let text = ch.to_string();
        let plain = shape_with_direction(store, font, &text, size_px, &[], shape_direction(level));
        let featured = shape_with_direction(
            store,
            font,
            &text,
            size_px,
            &[ShapeFeature {
                tag: *b"smcp",
                value: 1,
            }],
            shape_direction(level),
        );
        matches!((plain, featured), (Ok(a), Ok(b)) if a.iter().map(|g| g.glyph_id).collect::<Vec<_>>() != b.iter().map(|g| g.glyph_id).collect::<Vec<_>>())
    }

    let owned_levels;
    let levels = if resolved_levels.len() == text.chars().count() {
        resolved_levels
    } else {
        owned_levels = char_levels(text, base_direction(run.rtl, input));
        &owned_levels
    };
    let mut plan: Vec<PlanChar<'_>> = Vec::new();
    let mut utf16_offset: u32 = 0;
    let mut previous_slot = FontSlot::HAnsi;
    let east_asia_hint =
        run.font_slots.as_ref().and_then(|s| s.hint.as_deref()) == Some("eastAsia");
    // Family and style are fixed per slot within a run, so each of the four
    // resolves at most once instead of once per character. Keeping a chain
    // trades memory for the next character's lookup, so a chain too large for
    // that trade is rebuilt per character into `oversized` instead, one at a
    // time — never more resident than resolving it per character already was.
    let mut slot_chains: [Option<Vec<FontId>>; 4] = [None, None, None, None];
    let mut slot_resolvers: [Option<FontResolver>; 4] = [None, None, None, None];
    let mut oversized: Vec<FontId> = Vec::new();
    let typography =
        (!run.word_features.is_empty()).then(|| crate::word_metrics::word_typography_mask(text));
    for (char_index, ch) in text.chars().enumerate() {
        let slot = char_slot(ch, run.complex_script, east_asia_hint, previous_slot);
        previous_slot = slot;
        let language = language_for_slot(run, slot);
        let (mut shaped, mut advance_scale): (ShapedChars, f32) = if run.all_caps {
            (
                ShapedChars::from_chars(uppercase_for_language(ch, language)),
                1.0,
            )
        } else if run.small_caps && ch.is_lowercase() {
            (
                ShapedChars::from_chars(uppercase_for_language(ch, language)),
                if input.authoritative_shaping {
                    WORD_SMALL_CAPS_ADVANCE_SCALE
                } else {
                    BROWSER_SMALL_CAPS_ADVANCE_SCALE
                },
            )
        } else {
            (ShapedChars::One(ch), 1.0)
        };
        let complex = slot == FontSlot::Cs;
        let bold = if complex {
            run.bold_cs.unwrap_or(run.bold)
        } else {
            run.bold
        };
        let italic = if complex {
            run.italic_cs.unwrap_or(run.italic)
        } else {
            run.italic
        };
        let base_size_pt = if complex {
            run.font_size_cs.unwrap_or(default_size_pt)
        } else {
            default_size_pt
        };
        let (font_size_pt, baseline_shift_px) = script_metrics(base_size_pt, run);
        let index = slot.index();
        let family = family_for_slot(run, slot, &input.defaults.font_family);
        if slot_chains[index].is_none() {
            // Release the previous rebuilt chain before allocating the next, so
            // a run never holds two of them at once.
            oversized = Vec::new();
            let resolved = if matches!(slot, FontSlot::EastAsia | FontSlot::Cs) {
                // Text can reach a script slot after its fonts were collected
                // (a resident edit); it measures with the run's own family.
                let base = family_for_slot(run, FontSlot::HAnsi, &input.defaults.font_family);
                let (style, run_style) = ((bold, italic), (run.bold, run.italic));
                input
                    .font_chains
                    .script_chain_for(family, base, style, run_style)
            } else {
                input.chain_for(family, bold, italic)
            }?;
            validate_chain(store, &resolved)?;
            slot_resolvers[index].get_or_insert_with(|| {
                styled_font_resolver(
                    input.font_chains.coverage_only(&resolved),
                    input.font_chains.symbols_shape(),
                    bold,
                    italic,
                )
            });
            if resolved.len() <= MAX_KEPT_CHAIN_IDS {
                slot_chains[index] = Some(resolved);
            } else {
                oversized = resolved;
            }
        }
        let chain = slot_chains[index].as_deref().unwrap_or(&oversized);
        let resolve = slot_resolvers[index].expect("slot resolver");
        let first = shaped.first();
        let Some(mut font) = resolve.resolve(store, chain, first, family, true) else {
            return Err(MeasureError::Unsupported("uncovered character".to_string()));
        };
        let mut features = kern_features(run.kerning_min_pt.is_some_and(|threshold| {
            kern_enabled(
                (font_size_pt * 2.0).round() as u32,
                (threshold * 2.0).round() as u32,
            )
        }));
        if typography.as_ref().is_some_and(|mask| mask[char_index]) {
            features.extend_from_slice(&run.word_features);
        }
        if input.authoritative_shaping
            && run.small_caps
            && !run.all_caps
            && ch.is_lowercase()
            && let Some(original_font) = resolve.resolve(store, chain, ch, family, false)
            && supports_smcp(
                store,
                original_font,
                ch,
                pt_to_px(font_size_pt),
                levels[char_index],
            )
        {
            // A real small-cap glyph is already designed at the correct
            // advance/ink size. Only synthesize uppercase at 0.8 when the
            // selected face has no smcp substitution.
            shaped = ShapedChars::One(ch);
            advance_scale = 1.0;
            font = original_font;
            features.push(ShapeFeature {
                tag: *b"smcp",
                value: 1,
            });
        }
        for ch in shaped
            .as_mut_slice()
            .iter_mut()
            .filter(|ch| **ch == '\u{2011}')
        {
            *ch = covered_character(store, font, *ch)
                .map_err(|e| MeasureError::Invalid(format!("glyph coverage failed: {e}")))?
                .unwrap_or(*ch);
        }
        // Chars a resolved font doesn't cover (e.g. a rare char in a multi-char
        // uppercase expansion) shape as that font's `.notdef` — a real box-glyph
        // advance — rather than routing the block to browser measurement.
        let utf16_len = ch.len_utf16() as u32;
        plan.push(PlanChar {
            source: ch,
            source_index: char_index,
            utf16_offset,
            utf16_len,
            shaped,
            font,
            metrics_font: chain[0],
            font_size_pt,
            line_font_size_pt: base_size_pt,
            baseline_shift_px,
            advance_scale,
            level: levels[char_index],
            language,
            features,
        });
        utf16_offset += utf16_len;
    }
    let utf16_total = utf16_offset;

    // Same-style directional ranges preserve kerning and ligatures.
    let mut chars: Vec<CharAdv> = Vec::new();
    let mut measured = MeasuredShaping::default();
    let mut seg_start = 0;
    while seg_start < plan.len() {
        let first_plan = &plan[seg_start];
        let font = first_plan.font;
        let seg_scale = first_plan.advance_scale;
        let seg_level = first_plan.level;
        let mut seg_end = seg_start + 1;
        while seg_end < plan.len()
            && plan[seg_end].font == font
            && plan[seg_end].advance_scale == seg_scale
            && plan[seg_end].level == seg_level
            && plan[seg_end].font_size_pt == first_plan.font_size_pt
            && plan[seg_end].baseline_shift_px == first_plan.baseline_shift_px
            && plan[seg_end].language == first_plan.language
            && plan[seg_end].features == first_plan.features
        {
            seg_end += 1;
        }

        let mut shaped_text = String::new();
        // (byte offset in shaped_text, original char index) per shaped char
        let mut byte_to_char: Vec<(usize, usize)> = Vec::new();
        for (char_index, pc) in plan.iter().enumerate().take(seg_end).skip(seg_start) {
            match &pc.shaped {
                ShapedChars::One(c) => {
                    byte_to_char.push((shaped_text.len(), char_index));
                    shaped_text.push(*c);
                }
                ShapedChars::Many(cs) => {
                    for &c in cs {
                        byte_to_char.push((shaped_text.len(), char_index));
                        shaped_text.push(c);
                    }
                }
            }
        }

        let glyphs = shape_in_context(
            store,
            font,
            &shaped_text,
            pt_to_px(first_plan.font_size_pt),
            &first_plan.features,
            shape_direction(seg_level),
            first_plan.language,
            ShapeContext {
                before: if seg_start == 0 { context.before } else { "" },
                after: if seg_end == plan.len() {
                    context.after
                } else {
                    ""
                },
            },
        )
        .map_err(|e| MeasureError::Invalid(format!("shaping failed: {e}")))?;
        if input.authoritative_shaping {
            let horizontal = seg_scale * scale;
            let glyph_start = measured.glyphs.len() as u32;
            measured.glyphs.reserve(glyphs.len());
            measured.glyphs.extend(glyphs.iter().filter_map(|glyph| {
                let slot =
                    byte_to_char.partition_point(|&(byte, _)| byte <= glyph.cluster as usize);
                let &(_, char_index) = byte_to_char.get(slot.checked_sub(1)?)?;
                Some(MeasuredGlyph {
                    id: glyph.glyph_id,
                    cluster: plan[char_index].utf16_offset,
                    advance: glyph.x_advance * horizontal,
                    dx: glyph.x_offset * horizontal,
                    dy: glyph.y_offset * seg_scale,
                })
            }));
            let last = &plan[seg_end - 1];
            measured.segments.push(ShapedSegment {
                font: store.canonical_face(font),
                utf16_start: first_plan.utf16_offset,
                utf16_end: last.utf16_offset + last.utf16_len,
                glyph_start,
                glyph_end: measured.glyphs.len() as u32,
                level: seg_level,
                small_caps: seg_scale < 1.0,
            });
        }
        let mut glyph_clusters = cluster_advances(
            glyphs.iter().map(|g| (g.cluster as usize, g.x_advance)),
            &byte_to_char,
            seg_start,
            seg_end - seg_start,
        );
        glyph_clusters.sort_by_key(|&(start, _)| start);
        if glyph_clusters
            .first()
            .is_none_or(|&(start, _)| start != seg_start)
        {
            glyph_clusters.insert(0, (seg_start, 0.0));
        }
        for cluster_index in 0..glyph_clusters.len() {
            let (start, advance) = glyph_clusters[cluster_index];
            let end = glyph_clusters
                .get(cluster_index + 1)
                .map_or(seg_end, |&(next, _)| next);
            let pc = &plan[start];
            let utf16_len = plan[start..end].iter().map(|c| c.utf16_len).sum();
            chars.push(CharAdv {
                utf16_offset: pc.utf16_offset,
                utf16_len,
                source_chars: (end - start) as u32,
                advance: advance * pc.advance_scale * scale,
                is_space: plan[start..end]
                    .iter()
                    .all(|item| matches!(item.shaped, ShapedChars::One(' '))),
                is_fit_space: plan[start..end].iter().all(|item| {
                    matches!(
                        item.shaped,
                        ShapedChars::One(' ') | ShapedChars::One('\u{3000}')
                    )
                }),
                content: TextContent::from_chars(plan[start..end].iter().map(|item| item.source)),
                level: pc.level,
                logical_order: pc.source_index as u32,
                font_size_pt: pc.line_font_size_pt,
                metrics_font: pc.metrics_font,
                baseline_shift_px: 0.0,
            });
        }

        seg_start = seg_end;
    }

    // UAX-14 opportunities on the original text, translated from byte
    // offsets to char indices. The final mandatory opportunity at
    // `text.len()` is the trivial end-of-text one — the filler already ends
    // words at the run boundary, so it is dropped here. Interior mandatory
    // breaks cannot occur (control characters were refused above).
    let byte_offsets: Vec<usize> = text.char_indices().map(|(b, _)| b).collect();
    let mut breaks: Vec<usize> = Vec::new();
    if !text.is_empty() {
        let first_cluster = first_cluster_by_char(&chars, byte_offsets.len());
        for bo in word_break_opportunities(text) {
            if bo.byte_index == 0 || bo.byte_index >= text.len() {
                continue;
            }
            // opportunities are always char boundaries (line_break.rs)
            if let Ok(char_index) = byte_offsets.binary_search(&bo.byte_index)
                && let Some(cluster_index) = first_cluster[char_index]
            {
                breaks.push(cluster_index);
            }
        }
    }

    let first_font_size = chars.first().map_or(default_size_pt, |c| c.font_size_pt);
    let first_metrics_font = chars.first().map_or_else(
        || {
            let family = run
                .font_family
                .as_deref()
                .unwrap_or(&input.defaults.font_family);
            let own = input
                .chain_for(family, run.bold, run.italic)
                .map(|chain| chain[0]);
            if !own.as_ref().is_ok_and(|id| store.metrics(*id).is_ok())
                && let Some(font) = input.empty_run_fallback(store)
            {
                return font;
            }
            own.unwrap_or(FontId(0))
        },
        |c| c.metrics_font,
    );
    let first_baseline_shift = chars.first().map_or(0.0, |c| c.baseline_shift_px);
    Ok(PreparedText {
        chars,
        shaped: measured,
        utf16_len: utf16_total,
        breaks,
        letter_spacing,
        font_size_pt: first_font_size,
        metrics_font: first_metrics_font,
        baseline_shift_px: first_baseline_shift,
    })
}

#[cfg(test)]
mod tests {
    use super::super::input::MeasureInput;
    use super::*;
    use crate::font_store::FontStore;

    const FIXTURE: &[u8] = include_bytes!("../../tests/fonts/LiberationSans-Regular.ttf");

    struct Rng(u64);

    impl Rng {
        fn below(&mut self, bound: usize) -> usize {
            self.0 ^= self.0 << 13;
            self.0 ^= self.0 >> 7;
            self.0 ^= self.0 << 17;
            (self.0 % bound.max(1) as u64) as usize
        }
    }

    fn old_cluster_advances(
        glyphs: &[(usize, f32)],
        byte_to_char: &[(usize, usize)],
    ) -> Vec<(usize, f32)> {
        let mut glyph_clusters: Vec<(usize, f32)> = Vec::new();
        for &(cluster, x_advance) in glyphs {
            let slot = byte_to_char.partition_point(|&(byte, _)| byte <= cluster);
            let Some(&(_, char_index)) = slot.checked_sub(1).and_then(|i| byte_to_char.get(i))
            else {
                continue;
            };
            if let Some((_, advance)) = glyph_clusters
                .iter_mut()
                .find(|(start, _)| *start == char_index)
            {
                *advance += x_advance;
            } else {
                glyph_clusters.push((char_index, x_advance));
            }
        }
        glyph_clusters
    }

    #[test]
    fn cluster_advances_match_a_search_of_the_clusters_seen_so_far() {
        let mut rng = Rng(0x5eed_cafe);
        for _ in 0..3000 {
            let seg_start = rng.below(6);
            let seg_len = 1 + rng.below(80);
            // shaped chars per source char (1 plain, 2-3 for expansions), 1-4 bytes each
            let mut byte_to_char = Vec::new();
            let mut starts = Vec::new();
            let mut byte = 0usize;
            for char_index in seg_start..seg_start + seg_len {
                starts.push(byte);
                for _ in 0..1 + rng.below(3) {
                    byte_to_char.push((byte, char_index));
                    byte += 1 + rng.below(4);
                }
            }
            // glyphs: ligatures (one glyph for several chars), combining marks (several
            // glyphs on one cluster), right-to-left order, and cluster bytes inside a char
            let mut glyphs: Vec<(usize, f32)> = Vec::new();
            let mut index = 0;
            while index < starts.len() {
                let span = 1 + rng.below(3);
                for _ in 0..1 + rng.below(3) {
                    let jitter = if rng.below(5) == 0 { rng.below(3) } else { 0 };
                    glyphs.push((starts[index] + jitter, (rng.below(2000) as f32) / 7.0));
                }
                index += span;
            }
            if rng.below(2) == 0 {
                glyphs.reverse();
            }
            if rng.below(4) == 0 {
                let a = rng.below(glyphs.len());
                let b = rng.below(glyphs.len());
                glyphs.swap(a, b);
            }
            let expected = old_cluster_advances(&glyphs, &byte_to_char);
            let actual =
                cluster_advances(glyphs.iter().copied(), &byte_to_char, seg_start, seg_len);
            assert_eq!(actual.len(), expected.len());
            for (a, e) in actual.iter().zip(&expected) {
                assert_eq!(a.0, e.0);
                assert_eq!(a.1.to_bits(), e.1.to_bits());
            }
        }
    }

    #[test]
    fn preparing_one_long_run_takes_time_proportional_to_its_length() {
        let fastest = |repeats: usize| {
            (0..3)
                .map(|_| {
                    let mut store = FontStore::new();
                    store.register_slice(FIXTURE).unwrap();
                    let text =
                        "A great many more words at the start of this page. ".repeat(repeats);
                    let input = input_with(serde_json::json!([{ "kind": "text", "text": text }]));
                    let started = std::time::Instant::now();
                    prepare_runs(&store, &input.as_request()).unwrap();
                    started.elapsed().as_secs_f64()
                })
                .fold(f64::INFINITY, f64::min)
        };
        let short = fastest(300);
        let long = fastest(1200);
        // Four times the text: about 4x when linear, about 16x when every glyph or
        // break opportunity searched the clusters already prepared.
        assert!(long / short < 8.0, "{long} / {short}");
    }

    #[test]
    fn first_cluster_by_char_matches_a_search_from_the_start() {
        let mut rng = Rng(0xfeed_beef);
        for _ in 0..3000 {
            let char_count = rng.below(90);
            let clusters: Vec<CharAdv> = (0..rng.below(100))
                .map(|_| CharAdv {
                    utf16_offset: 0,
                    utf16_len: 1,
                    source_chars: 1,
                    advance: 1.0,
                    is_space: false,
                    is_fit_space: false,
                    content: TextContent::from_chars("x".chars()),
                    level: 0,
                    logical_order: rng.below(char_count + 5) as u32,
                    font_size_pt: 11.0,
                    metrics_font: FontId(0),
                    baseline_shift_px: 0.0,
                })
                .collect();
            let first = first_cluster_by_char(&clusters, char_count);
            for (char_index, found) in first.iter().enumerate() {
                let expected = clusters
                    .iter()
                    .position(|cluster| cluster.logical_order as usize == char_index);
                assert_eq!(*found, expected, "char {char_index}");
            }
        }
    }

    fn input_with(runs: serde_json::Value) -> MeasureInput {
        serde_json::from_value(serde_json::json!({
            "block": { "kind": "paragraph", "runs": runs },
            "maxWidth": 1000.0,
            "fontChains": { "liberation sans|0|0": [0] },
            "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" }
        }))
        .unwrap()
    }

    #[test]
    fn a_stand_in_leaves_letters_it_lacks_to_the_runs_own_family() {
        macro_rules! face {
            ($name:literal) => {
                include_bytes!(concat!("../../../../packages/fonts/assets/", $name)).as_slice()
            };
        }
        let korean = include_bytes!("../../tests/fonts/NotoSansKR-Subset.otf").as_slice();
        let mut store = FontStore::new();
        let [latin, arabic, korean, hebrew] = [
            face!("Selawik-Bold.ttf"),
            face!("NotoSansArabic-Bold.ttf"),
            korean,
            face!("NotoSansHebrew-Regular.ttf"),
        ]
        .map(|bytes| store.register(bytes.to_vec()).unwrap());
        let slots = serde_json::json!({ "eastAsia": "Second", "cs": "Second" });
        let mut input = input_with(serde_json::json!([{
            "kind": "text", "text": "a\u{5d0}\u{633}\u{ac00}", "bold": true,
            "fontFamily": "First", "fontSlots": slots
        }]));
        input.authoritative_shaping = true;
        let own = [latin, arabic, korean].map(FontId::to_u32).to_vec();
        let mut faces = |chains: &[(&str, Vec<u32>)]| {
            input.font_chains = chains
                .iter()
                .map(|(key, ids)| (key.to_string(), ids.clone()))
                .collect();
            let request = input.as_request();
            let prepared = prepare_runs(&store, &request).unwrap();
            let [PreparedRun::Text(text)] = prepared.as_slice() else {
                panic!("one text run");
            };
            let shaped = [0, 1, 2, 3].map(|at| text.shaped.segment_at(at).unwrap().font);
            let run = &input.block.runs[0];
            let typed = run_character_faces(
                &store,
                request.font_chains,
                request.defaults,
                run,
                "\u{ac00}",
            );
            (shaped, typed.unwrap()[0].unwrap().0)
        };
        let loaded = vec![("first|1|0", own), ("second|0|0", vec![hebrew.to_u32()])];
        let ([.., arabic_face, korean_face], typed) = faces(&loaded);
        assert_eq!((arabic_face, korean_face, typed), (arabic, korean, korean));

        let stand_in = ("second|1|0", vec![hebrew.to_u32()]);
        let marked = [
            loaded.clone(),
            vec![stand_in.clone(), ("second|1|0|stand-in", vec![])],
        ]
        .concat();
        assert_eq!(faces(&marked), ([latin, hebrew, arabic, korean], korean));

        let real = [loaded, vec![stand_in]].concat();
        assert_eq!(faces(&real), ([latin, hebrew, hebrew, hebrew], hebrew));
    }

    #[test]
    fn a_typed_letter_previews_in_the_face_it_measures_with_beside_letters_a_stand_in_lacks() {
        let mut store = FontStore::new();
        let bold = include_bytes!("../../../../packages/fonts/assets/Selawik-Bold.ttf").as_slice();
        let korean = include_bytes!("../../tests/fonts/NotoSansKR-Subset.otf").as_slice();
        let [bold, korean, lent] =
            [bold, korean, FIXTURE].map(|bytes| store.register(bytes.to_vec()).unwrap());
        let mut input = input_with(serde_json::json!([{
            "kind": "text", "text": "\u{201c}", "bold": true, "fontFamily": "First",
            "fontSlots": { "eastAsia": "Second", "hint": "eastAsia" }
        }]));
        input.authoritative_shaping = true;
        input.font_chains = [
            ("first|1|0", vec![bold.to_u32(), korean.to_u32()]),
            ("second|0|0", vec![lent.to_u32()]),
            ("second|1|0", vec![lent.to_u32()]),
            ("second|1|0|stand-in", vec![]),
        ]
        .map(|(key, ids)| (key.to_string(), ids))
        .into();
        let request = input.as_request();
        let prepared = prepare_runs(&store, &request).unwrap();
        let [PreparedRun::Text(text)] = prepared.as_slice() else {
            panic!("one text run");
        };
        assert_eq!(text.shaped.segment_at(0).unwrap().font, lent);
        let typed = run_character_faces(
            &store,
            request.font_chains,
            request.defaults,
            &input.block.runs[0],
            "\u{201c}\u{ac00}",
        );
        let faces: Vec<_> = typed.unwrap().iter().map(|face| face.unwrap().0).collect();
        assert_eq!(faces, [lent, korean]);
    }

    #[test]
    fn unsupported_paragraphs_do_not_shape_the_remaining_text() {
        for combined in [false, true] {
            let mut store = FontStore::new();
            let font = store.register_slice(FIXTURE).unwrap();
            let tail = "remaining latin ".repeat(1000);
            let runs = if combined {
                serde_json::json!([{"kind": "text", "text": format!("😀{tail}"), "smallCaps": true}])
            } else {
                serde_json::json!([
                    {"kind": "text", "text": "😀"},
                    {"kind": "text", "text": tail, "smallCaps": true}
                ])
            };
            let mut input = input_with(runs);
            input.font_chains.insert(
                "@betteroffice/fonts/coverage".to_owned(),
                vec![font.to_u32()],
            );
            assert!(prepare_runs(&store, &input.as_request()).is_err());
            assert_eq!(store.shape_cache_len(), 0);
        }
    }

    #[test]
    fn implicit_nonbreaking_hyphen_keeps_measured_glyphs() {
        let mut store = FontStore::new();
        let font = store.register_slice(FIXTURE).unwrap();
        assert!(!store.covers(font, '\u{2011}').unwrap());
        assert!(
            covered_character(&store, font, '\u{2011}')
                .unwrap()
                .is_some()
        );
        let mut input = input_with(serde_json::json!([{
            "kind": "text", "text": "co\u{2011}operate"
        }]));
        let expected = prepare_runs(&store, &input.as_request()).unwrap();
        input.font_chains.insert(
            "@betteroffice/fonts/coverage".to_owned(),
            vec![font.to_u32()],
        );
        let actual = prepare_runs(&store, &input.as_request()).unwrap();
        assert_eq!(format!("{actual:?}"), format!("{expected:?}"));
    }

    #[test]
    fn implicit_non_visible_characters_do_not_require_cmap_entries() {
        let mut bytes = FIXTURE.to_vec();
        let count = u16::from_be_bytes(bytes[4..6].try_into().unwrap()) as usize;
        let entry = bytes[12..]
            .as_chunks::<16>()
            .0
            .iter()
            .take(count)
            .find(|entry| &entry[..4] == b"cmap")
            .unwrap();
        let cmap = u32::from_be_bytes(entry[8..12].try_into().unwrap()) as usize;
        bytes[cmap + 2..cmap + 4].copy_from_slice(&0u16.to_be_bytes());

        let mut store = FontStore::new();
        let font = store.register(bytes).unwrap();
        let fallback = store.register(FIXTURE.to_vec()).unwrap();
        let chain = [font, fallback];
        let configured = std::collections::HashMap::new();
        let implicit = std::collections::HashMap::from([(
            "@betteroffice/fonts/coverage".to_owned(),
            vec![fallback.to_u32()],
        )]);
        let unrelated = std::collections::HashMap::from([(
            "@betteroffice/fonts/coverage".to_owned(),
            vec![font.to_u32()],
        )]);
        for ch in [
            '\t', '\u{0013}', '\u{0014}', '\u{0015}', '\u{00a0}', '\u{00ad}', '\u{200b}',
            '\u{200d}', '\u{202f}', '\u{2060}', '\u{fe0f}', '\u{feff}',
        ] {
            assert!(!needs_glyph(ch), "U+{:04X}", ch as u32);
            assert_eq!(store.glyph_id(font, ch).unwrap(), None);
            assert!(!store.covers(font, ch).unwrap(), "U+{:04X}", ch as u32);
            assert_eq!(store.resolve(&[font], ch), None);
            assert_eq!(store.resolve(&chain, ch), store.resolve(&[fallback], ch));
            for chains in [&configured, &unrelated] {
                assert_eq!(
                    font_resolver(FontChains::Hash(chains).coverage_only(&chain))
                        .resolve(&store, &chain, ch, "", false),
                    Some(fallback)
                );
            }
            assert_eq!(
                font_resolver(FontChains::Hash(&implicit).coverage_only(&chain))
                    .resolve(&store, &chain, ch, "", false),
                Some(font)
            );
        }
        assert!(needs_glyph('€'));
        assert!(store.covers(fallback, '€').unwrap());
        assert!(needs_glyph('\u{0939}'));
        assert_eq!(
            font_resolver(FontChains::Hash(&implicit).coverage_only(&chain))
                .resolve(&store, &chain, '\u{0939}', "", false),
            None
        );
        let unknown = FontId::from_u32(u32::MAX);
        assert!(store.covers(unknown, '\t').is_err());
        #[cfg(not(feature = "base-latin"))]
        {
            let mut input = input_with(serde_json::json!([
                { "kind": "text", "text": "\u{0939}" },
                { "kind": "text", "text": "A" }
            ]));
            input.font_chains.insert(
                "@betteroffice/fonts/coverage".to_owned(),
                vec![font.to_u32()],
            );
            assert!(prepare_runs(&store, &input.as_request()).is_err());
            assert!(store.take_base_latin_miss());
            input.block.runs[1].text = Some(format!("{}B", "A".repeat(1000)));
            assert!(prepare_runs(&store, &input.as_request()).is_err());
            assert!(store.take_base_latin_miss());
            assert!(prepare_runs(&store, &input.as_request()).is_err());
            assert!(!store.take_base_latin_miss());
        }
    }

    /// Offsets are UTF-16 code units, not UTF-8 bytes: 'é' is 2 bytes but
    /// 1 unit. (Non-BMP offsets are covered by the line-filler tests — the
    /// fixture font is BMP-only, so an emoji cannot reach this builder.)
    #[test]
    fn utf16_offsets_count_code_units_not_bytes() {
        let mut store = FontStore::new();
        store.register(FIXTURE.to_vec()).unwrap();
        // 'é' is 2 UTF-8 bytes but 1 UTF-16 unit: byte offsets [0, 2, 3],
        // UTF-16 offsets must be [0, 1, 2].
        let input = input_with(serde_json::json!([{ "kind": "text", "text": "éab" }]));
        let prepared = prepare_runs(&store, &input.as_request()).unwrap();
        let PreparedRun::Text(t) = &prepared[0] else {
            panic!("expected text run");
        };
        let offsets: Vec<u32> = t.chars.iter().map(|c| c.utf16_offset).collect();
        assert_eq!(offsets, vec![0, 1, 2]);
        assert_eq!(t.utf16_len, 3);
    }

    /// An uncovered non-BMP char (fixture cmap is format 4/6, BMP-only)
    /// refuses measurement instead of guessing a width.
    #[test]
    fn uncovered_char_falls_back_to_the_terminal_font_notdef() {
        // A char no font in the chain covers (emoji, with a BMP-only fixture)
        // must NOT bail to browser measurement — it shapes as the chain's
        // terminal font's `.notdef`, so preparation succeeds with a real width.
        let mut store = FontStore::new();
        store.register(FIXTURE.to_vec()).unwrap();
        let input = input_with(serde_json::json!([{ "kind": "text", "text": "a😀b" }]));
        let prepared =
            prepare_runs(&store, &input.as_request()).expect("uncovered char no longer bails");
        assert!(!prepared.is_empty());
    }

    #[test]
    fn authoritative_clusters_do_not_split_combining_sequences_or_ligatures() {
        let mut store = FontStore::new();
        store.register(FIXTURE.to_vec()).unwrap();
        let mut input = input_with(serde_json::json!([{
            "kind": "text",
            "text": "e\u{301} ffi",
            "letterSpacing": 2.0
        }]));
        input.authoritative_shaping = true;
        let prepared = prepare_runs(&store, &input.as_request()).unwrap();
        let PreparedRun::Text(text) = &prepared[0] else {
            panic!("expected text run");
        };
        assert_eq!(text.chars[0].utf16_offset, 0);
        assert_eq!(text.chars[0].utf16_len, 2, "combining mark stays with base");
        assert!(
            text.chars.iter().any(|cluster| cluster.utf16_len > 1),
            "fixture exposes at least one multi-character shaped cluster"
        );
    }
}
