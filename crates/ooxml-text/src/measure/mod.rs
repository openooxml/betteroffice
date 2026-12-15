//! Paragraph measurement: one `paragraph` block and a font set in, a
//! `{ kind: "paragraph", lines, totalHeight }` extent out.
//!
//! [`measure_paragraph`] is pure and panic-free on untrusted input. Anything
//! it will not measure comes back as a [`MeasureError`], never a panic, and
//! [`MeasureError::Unsupported`] stringifies as `"UNSUPPORTED: <reason>"` —
//! the signal for the host to measure that one block with the browser.
//!
//! # Line spans
//!
//! A [`TypesetRowOut`] addresses its text as `headRun..=tailRun` (inclusive
//! run indices) and `headChar..tailChar` — `headChar` inclusive, `tailChar`
//! exclusive. Character positions are **UTF-16 code-unit** offsets into the
//! run's original string, the indexing the wire format uses. Rust text is
//! UTF-8, so every emitted index is a sum of `char::len_utf16` and always
//! lands on a `char` boundary: a split surrogate is unrepresentable.
//! [`TypesetRowSegmentOut`] and the advance metadata index the same way.
//!
//! # What is refused
//!
//! Four categories, all of them rules:
//!
//! - **Resource clamps** on file-derived numbers and counts — font size,
//!   letter spacing, horizontal scale, spacing, indents, image dimensions,
//!   tab-stop / zone / segment / run / line counts, over-long run text.
//!   Degenerate values are refused rather than fed into layout arithmetic.
//! - **Host-contract misses** — no chain, or an empty chain, registered for
//!   a `(family, bold, italic)` key the block uses. Resolving a family to
//!   font bytes is the host's job; measurement never guesses a face.
//! - **Malformed runs** — a mandatory-break control character (`\n`, `\r`,
//!   `\t`, `\v`, `\f`, `U+0085`, `U+2028`, `U+2029`) inside a `text` or
//!   `field` run's string. A well-formed DOCX carries those as `lineBreak`
//!   and `tab` runs, so this fires only on corrupt or hostile input. An
//!   unrecognized `run.kind` is refused the same way.
//! - **Non-paragraph blocks** — `block.kind != "paragraph"`. Tables, block
//!   images, text boxes and breaks are measured by other code paths and are
//!   never routed here.
//!
//! Uncovered characters use a covering backstop face, then the chain's
//! terminal font's `.notdef`.
//!
//! # Measurement rules
//!
//! - **Metrics come from font tables**: ascent and descent are
//!   `size_px × usWinAscent/upem` and `size_px × usWinDescent/upem`, and the
//!   single-line basis is their sum plus GDI external leading
//!   ([`crate::word_metrics`]).
//! - **Wrapping is greedy** with a floating-point tolerance: a line takes the
//!   last break opportunity that fits. Opportunities are UAX-14
//!   ([`crate::line_break`]), so consecutive spaces collapse into a single
//!   opportunity and a soft hyphen permits a break.
//! - **An overlong unbreakable word** fills the room left on the current
//!   line and then hard-breaks, at least one shaped cluster per line.
//! - **Trailing whitespace stays** on the line it ends, and its advance is
//!   included in that line's `width`, while wrapping ignores trailing spaces.
//! - **Widths come from shaping whole same-style subranges**, so kerning and
//!   ligature advances straddling a hard-break cut are attributed to the
//!   line before the cut.
//! - **`allCaps` uppercases before shaping**, `smallCaps` shapes lowercase
//!   as small capitals, and `horizontalScale` multiplies glyph advances:
//!   measurement reflects what a painter draws.
//! - **Line height** follows `spacing.lineRule` (`exact` / `atLeast` /
//!   `auto`) and `lineUnit` (`multiplier` / `px`), defaulting to single
//!   spacing. An empty paragraph floors at 1.15 × the font size under the
//!   `auto` and `atLeast` rules, except a run-less paragraph in single-spaced
//!   Vijaya with no document grid.
//! - **`totalHeight`** sums line heights and float skips, plus
//!   `spacing.before` and `spacing.after`.
//!
//! # Tabs, fields, images, list markers
//!
//! Tab widths resolve against the `w:defaultTabStop` grid (defaulting to
//! 720 twips) overlaid with the paragraph's declared stops; `end` and `center`
//! stops subtract the width of the runs that follow the tab. Field runs measure
//! their `fallback`
//! text (`"1"` when absent or empty) at the run's family, size, bold and
//! italic, with no caps and no letter spacing.
//!
//! An inline image adds its declared width to the line advance and grows the
//! line box by its declared height, ignoring wrap distances. One wider than the
//! column keeps that height, overflows the margin the way Word's own rasters
//! do, and never wraps off an empty line. Alone on a line its box is exactly
//! the image; flowing with text it seats on the baseline. A
//! `topAndBottom` or block image takes its own line at its declared height plus
//! wrap distances (default 6px), adds no width, and opens a fresh line after
//! it. An anchored floating image is positioned by the host, so it contributes
//! neither width nor height — but its declared width still counts toward the
//! following-runs width after a tab, and a line left carrying only floats
//! keeps the paragraph mark's own line height.
//!
//! A visible list marker narrows the first line by its footprint, and only
//! when the paragraph's hanging indent is exactly zero.
//!
//! # Float exclusion zones
//!
//! `floatingZones` and `paragraphYOffset` place the paragraph in the float
//! group's coordinate space; `paragraphYOffset` is the paragraph's top, so
//! `spacing.before` lies inside that space and is tested with the first line.
//! Intersecting zones are resolved per line at the
//! running Y with a fixed probe height of `pt_to_px(defaults.fontSize)` —
//! never the line's own fonts, which are unknown until the line closes. That
//! running Y advances by each finalized line's *text* height, so image
//! growth reaches `totalHeight` but not the next line's zone probe.
//!
//! Lines beside a zone shrink by its margins and report `leftOffset` /
//! `rightOffset`. When the room left is under `MIN_WRAP_SEGMENT_WIDTH`, the
//! line hops below the obstruction and the skipped pixels are reported as
//! `floatSkipBefore`. Zones that split a line into strips emit `segments`;
//! a two-way split applies only to a single-text-run line, and any other
//! line emits no segments at all.
//!
//! # Bidirectional text
//!
//! Text is split into UBA level runs ([`crate::bidi`]) before shaping, so
//! every shaped segment is a single directional run with an explicit
//! direction. Everything else stays in logical order: break opportunities,
//! `headChar`/`tailChar` spans, and widths — a line's width is the
//! direction-independent sum of its segment advances. `w:bidi` on the
//! paragraph and `w:rtl` on a run only force the UBA base direction, which
//! changes how neutral characters segment, never the sums.

mod floats;
mod font_slots;
mod input;
mod intrinsic;
mod line_filler;
mod list_marker;
mod packed_glyphs;
mod prepare;
mod tabs;

pub use font_slots::{FontSlotUse, font_slot_characters, font_slot_use};
pub use input::{
    AttrsIn, BlockIn, CompatIn, DefaultsIn, FloatSegmentIn, FloatZoneIn, FontChainDependencies,
    FontChains, IndentIn, MeasureInput, MeasureRequest, RotationBoundsIn, RunFontSlotsIn, RunIn,
    RunLanguageSlotsIn, SpacingIn, TabStopIn,
};
pub use intrinsic::measure_intrinsic_widths;
pub use list_marker::{
    InlineListMarker, InlineListMarkerRun, InlineListMarkerShape, inline_list_marker,
};
pub use packed_glyphs::{
    GlyphRunHead, GlyphRunWriter, MeasuredGlyph, MeasuredGlyphRun, pack_glyph_runs,
    unpack_glyph_runs,
};
pub use prepare::run_character_faces;

use crate::font_store::{FontId, FontStore};

/// Private-use, symbol and math characters, which belong to no writing system.
#[doc(hidden)]
pub fn symbol_character(ch: char) -> bool {
    matches!(
        ch,
        '\u{2100}'..='\u{214f}'
            | '\u{2190}'..='\u{23ff}'
            | '\u{25a0}'..='\u{27bf}'
            | '\u{27c0}'..='\u{27ef}'
            | '\u{2980}'..='\u{2aff}'
            | '\u{e000}'..='\u{f8ff}'
            | '\u{1d400}'..='\u{1d7ff}'
            | '\u{f0000}'..='\u{10ffff}'
    )
}

#[doc(hidden)]
pub fn needs_glyph(ch: char) -> bool {
    !ch.is_whitespace() && !ch.is_control() && !crate::shape::is_default_ignorable(ch)
}

/// Why measurement refused an input.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum MeasureError {
    /// Outside what this engine measures: a resource clamp, a missing font
    /// chain, a malformed run, or a non-paragraph block. Displays as
    /// `"UNSUPPORTED: <reason>"`; the host measures the block with the
    /// browser instead.
    Unsupported(String),
    /// The request itself is unusable — unparseable JSON, a font id absent
    /// from the store, a shaping failure.
    Invalid(String),
}

impl std::fmt::Display for MeasureError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            MeasureError::Unsupported(reason) => write!(f, "UNSUPPORTED: {reason}"),
            MeasureError::Invalid(reason) => write!(f, "invalid: {reason}"),
        }
    }
}

impl std::error::Error for MeasureError {}

/// One typeset line. `headRun`/`tailRun` are inclusive run indices;
/// `headChar` is inclusive and `tailChar` exclusive, both UTF-16 code-unit
/// offsets (see module docs). Unset optional fields are omitted from the
/// JSON rather than serialized as null or zero.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TypesetRowOut {
    pub head_run: u32,
    pub head_char: u32,
    pub tail_run: u32,
    pub tail_char: u32,
    pub width: f32,
    pub ascent: f32,
    pub descent: f32,
    pub line_height: f32,
    /// Px from the content left edge (floats); `Some` only when > 0.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left_offset: Option<f32>,
    /// Px from the content right edge (floats); `Some` only when > 0.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right_offset: Option<f32>,
    /// Split strips for centered floating exclusions.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub segments: Option<Vec<TypesetRowSegmentOut>>,
    /// Vertical px inserted before this line to skip past obstructing
    /// floats; painters render it as top margin, `totalHeight` includes it.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub float_skip_before: Option<f32>,
    /// Extra first-line px after a marker overruns its hanging indent.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub marker_tab_offset: Option<f32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inline_list_marker: Option<InlineListMarker<f32>>,
    /// Exact advances for run slices, emitted in visual paint order.
    /// `Some` only under `authoritativeShaping`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub run_advances: Option<Vec<TypesetRunAdvanceOut>>,
    /// Exact shaped cluster advances and visual x offsets.
    /// `Some` only under `authoritativeShaping`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cluster_advances: Option<Vec<TypesetClusterAdvanceOut>>,
    /// Bidi slices keep logical identity separate from visual paint order.
    /// `Some` only under `authoritativeShaping`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bidi_slices: Option<Vec<TypesetBidiSliceOut>>,
    /// The glyph runs measurement shaped the line's text with, in visual paint
    /// order, as [`pack_glyph_runs`] packs them. A line break inside a shaped
    /// segment cuts its glyphs at a cluster boundary rather than reshaping them.
    /// `Some` only under `authoritativeShaping`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub glyph_runs: Option<String>,
}

/// Advance of one run's slice of a line. A run split by direction yields one
/// entry per visual piece; `logical_order` recovers logical sequence.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TypesetRunAdvanceOut {
    pub run_index: u32,
    pub start_char: u32,
    pub end_char: u32,
    pub advance: f32,
    pub logical_order: u32,
}

/// One shaped cluster: its advance and its visual x from the line start.
/// Clusters are indivisible, so a cluster may span several characters.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TypesetClusterAdvanceOut {
    pub run_index: u32,
    pub start_char: u32,
    pub end_char: u32,
    pub advance: f32,
    pub x_offset: f32,
    pub bidi_level: u8,
    pub logical_order: u32,
}

/// Every line contribution — text clusters and atomic runs alike — with both
/// orderings, so a painter can lay out visually without losing logical
/// identity. Odd `bidi_level` is RTL.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TypesetBidiSliceOut {
    pub run_index: u32,
    pub start_char: u32,
    pub end_char: u32,
    pub advance: f32,
    pub bidi_level: u8,
    pub visual_order: u32,
    pub logical_order: u32,
}

/// One strip of a line split by a segmenting float zone. Spans index exactly
/// as [`TypesetRowOut`]; offsets and widths are pixels.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TypesetRowSegmentOut {
    pub head_run: u32,
    pub head_char: u32,
    pub tail_run: u32,
    pub tail_char: u32,
    pub left_offset: f32,
    pub available_width: f32,
    pub width: f32,
}

/// Measured paragraph envelope.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphExtentOut {
    /// Always `"paragraph"`.
    pub kind: &'static str,
    pub lines: Vec<TypesetRowOut>,
    pub total_height: f32,
}

/// Resource limits on file-derived counts. Exceeding any of them is
/// `UNSUPPORTED`, so a hostile document costs a browser fallback rather than
/// unbounded work.
pub(crate) const MAX_RUNS: usize = 10_000;
pub(crate) const MAX_RUN_TEXT_BYTES: usize = 1_000_000;
pub(crate) const MAX_LINES: usize = 100_000;
pub(crate) const MAX_TAB_STOPS: usize = 1_000;
pub(crate) const MAX_FLOAT_ZONES: usize = 200;
pub(crate) const MAX_ZONE_SEGMENTS: usize = 100;

/// Converts points to CSS pixels (1pt = 96/72px).
pub(crate) fn pt_to_px(pt: f32) -> f32 {
    pt * 96.0 / 72.0
}

/// Measure one paragraph block against `input.maxWidth`.
///
/// Pure and panic-free on untrusted input; every validation failure or
/// refused feature comes back as a [`MeasureError`], never a panic.
///
/// A paragraph with no runs, or with a single whitespace-only text run,
/// short-circuits to one zero-width line at the resolved line height, always
/// measured with the regular (`|0|0`) face of the resolved family.
/// `suppressEmptyParagraphHeight` makes that line zero-height instead.
pub fn measure_paragraph(
    store: &FontStore,
    input: &MeasureInput,
) -> Result<ParagraphExtentOut, MeasureError> {
    measure_paragraph_typed(store, &input.as_request())
}

/// Typed boundary: a borrowed [`MeasureRequest`] in, a [`ParagraphExtentOut`]
/// out — no JSON round trip on either side. Semantics are identical to
/// [`measure_paragraph_json`]; an `Err` starting with `"UNSUPPORTED"` means
/// the host must measure this block with the browser.
pub fn measure_paragraph_typed(
    store: &FontStore,
    request: &MeasureRequest<'_>,
) -> Result<ParagraphExtentOut, MeasureError> {
    if request.block.kind != "paragraph" {
        return Err(MeasureError::Unsupported(format!(
            "block kind {:?}",
            request.block.kind
        )));
    }
    if !request.max_width.is_finite() {
        return Err(MeasureError::Unsupported("non-finite maxWidth".to_string()));
    }
    input::validate_pt_size(request.defaults.font_size, "defaults.fontSize")?;

    let space_shrink_limit = request.compat.space_shrink_limit.unwrap_or(0.25);
    if !(space_shrink_limit.is_finite() && (0.0..=0.25).contains(&space_shrink_limit)) {
        return Err(MeasureError::Unsupported(
            "spaceShrinkLimit out of range".to_owned(),
        ));
    }

    let runs = &request.block.runs;
    if runs.len() > MAX_RUNS {
        return Err(MeasureError::Unsupported(format!(
            "too many runs ({} > {MAX_RUNS})",
            runs.len()
        )));
    }

    let attrs = request.block.attrs.as_ref();
    let spacing = attrs.and_then(|a| a.spacing.as_ref());
    if let Some(sp) = spacing {
        sp.validate()?;
    }
    if let Some(ind) = attrs.and_then(|a| a.indent.as_ref()) {
        ind.validate()?;
    }
    if let Some(tabs) = attrs.and_then(|a| a.tabs.as_deref()) {
        input::validate_tabs(tabs)?;
    }
    let zones = request.floating_zones.unwrap_or(&[]);
    let paragraph_y_offset = request.paragraph_y_offset.unwrap_or(0.0);
    input::validate_float_context(zones, paragraph_y_offset)?;

    // Snap-to-grid (§17.6.5 rule 4): the host gates the pitch to an
    // activating grid type; the paragraph opts out with `w:snapToGrid`.
    // An invalid pitch silently disables snapping rather than refusing the
    // paragraph. Run-level opt-outs are resolved per line in the filler,
    // which additionally snaps only `auto`-ruled lines (pinned
    // `exact`/`atLeast` heights never snap).
    let snap_pitch_px = attrs
        .and_then(|a| a.doc_grid_pitch_px)
        .filter(|pitch| pitch.is_finite() && *pitch > 0.0 && *pitch <= 100_000.0)
        .filter(|_| attrs.and_then(|a| a.snap_to_grid) != Some(false));
    let run_snaps: Vec<bool> = runs
        .iter()
        .map(|run| run.snap_to_grid != Some(false))
        .collect();
    let with_inline_marker = |mut extent: ParagraphExtentOut| {
        if let Some(line) = extent.lines.first_mut() {
            line.inline_list_marker =
                list_marker::measure_inline_list_marker(store, request, request.max_width, true)?;
        }
        Ok(extent)
    };
    let marker_ascent = || list_marker::marker_ascent(store, request);

    if runs.is_empty() {
        if attrs.is_some_and(|a| a.suppress_empty_paragraph_height) {
            return Ok(ParagraphExtentOut {
                kind: "paragraph",
                lines: vec![zero_row()],
                total_height: 0.0,
            });
        }
        let size_pt = attrs
            .and_then(|a| a.default_font_size)
            .unwrap_or(request.defaults.font_size);
        input::validate_pt_size(size_pt, "attrs.defaultFontSize")?;
        let family = attrs
            .and_then(|a| a.default_font_family.as_deref())
            .unwrap_or(&request.defaults.font_family);
        // Empty paragraphs use the regular face.
        let font = regular_chain_head(store, request, family)?;
        return line_filler::empty_paragraph_extent(
            store,
            (
                font,
                size_pt,
                empty_line_skips_floor(family)
                    && attrs.is_none_or(|a| a.doc_grid_pitch_px.is_none()),
            ),
            spacing,
            &request.compat,
            snap_pitch_px,
            (zones, paragraph_y_offset),
            marker_ascent(),
        )
        .and_then(with_inline_marker);
    }

    // ---- single whitespace-only text run measures like an empty paragraph ----
    if runs.len() == 1 && runs[0].kind == "text" && is_whitespace_only(&runs[0]) {
        let run = &runs[0];
        let size_pt = run
            .font_size
            .or_else(|| attrs.and_then(|a| a.default_font_size))
            .unwrap_or(request.defaults.font_size);
        input::validate_pt_size(size_pt, "run.fontSize")?;
        let family = run
            .font_family
            .as_deref()
            .or_else(|| attrs.and_then(|a| a.default_font_family.as_deref()))
            .unwrap_or(&request.defaults.font_family);
        let font = regular_chain_head(store, request, family)?;
        return line_filler::empty_paragraph_extent(
            store,
            (font, size_pt, false),
            spacing,
            &request.compat,
            snap_pitch_px,
            (zones, paragraph_y_offset),
            marker_ascent(),
        )
        .and_then(with_inline_marker);
    }

    let insets = line_insets(store, request, request.max_width)?;
    let prepared = prepare::prepare_runs(store, request)?;

    // The paragraph mark sizes any line that ends up with no font-bearing
    // run — a float-only line, a trailing break, a hidden-only run.
    let mark_size_pt = attrs
        .and_then(|a| a.default_font_size)
        .unwrap_or(request.defaults.font_size);
    let mark_font = input::validate_pt_size(mark_size_pt, "attrs.defaultFontSize")
        .ok()
        .and_then(|()| {
            let family = attrs
                .and_then(|a| a.default_font_family.as_deref())
                .unwrap_or(&request.defaults.font_family);
            regular_chain_head(store, request, family).ok()
        })
        .map(|font| (font, mark_size_pt));

    let body_width = (request.max_width - insets.left - insets.right).max(1.0);
    let marker_advance = insets
        .inline_list_marker
        .as_ref()
        .map_or(0.0, |marker| marker.advance);
    let first_line_width = (body_width - insets.first_line_offset - marker_advance).max(1.0);

    let mut extent = line_filler::fill(line_filler::FillParams {
        space_shrink_limit,
        justify: attrs.and_then(|attrs| attrs.alignment.as_deref()) == Some("justify"),
        store,
        prepared: &prepared,
        runs: &request.block.runs,
        spacing,
        body_width,
        first_line_width,
        default_font_size_pt: request.defaults.font_size,
        mark_font,
        has_list_marker: insets.has_list_marker,
        in_table_cell: request.in_table_cell,
        marker_ascent: marker_ascent(),
        compat: &request.compat,
        tabs: attrs.and_then(|a| a.tabs.as_deref()).unwrap_or(&[]),
        default_tab_twips: if request.authoritative_shaping {
            tabs::default_interval_twips(attrs.and_then(|a| a.default_tab_stop_twips))
        } else {
            tabs::DEFAULT_TAB_INTERVAL_TWIPS
        },
        indent_left_px: insets.left,
        first_line_offset_px: insets.first_line_offset + marker_advance,
        zones,
        paragraph_y_offset,
        authoritative_shaping: request.authoritative_shaping,
        snap_pitch_px,
        run_snaps: &run_snaps,
    })?;
    if let Some(line) = extent.lines.first_mut() {
        if insets.marker_tab_overrun > 0.0 {
            line.marker_tab_offset = Some(insets.marker_tab_overrun);
        }
        line.inline_list_marker = insets.inline_list_marker;
    }
    Ok(extent)
}

/// Horizontal room a paragraph's indents and list marker take from its lines.
struct LineInsets {
    left: f32,
    right: f32,
    /// Offset of the first line's text from the left indent.
    first_line_offset: f32,
    inline_list_marker: Option<InlineListMarker<f32>>,
    marker_tab_overrun: f32,
    has_list_marker: bool,
}

fn line_insets(
    store: &FontStore,
    request: &MeasureRequest<'_>,
    max_width: f32,
) -> Result<LineInsets, MeasureError> {
    let attrs = request.block.attrs.as_ref();
    let indent = attrs.and_then(|a| a.indent.as_ref());
    let hanging = indent.and_then(|i| i.hanging).unwrap_or(0.0);
    let inline_list_marker =
        list_marker::measure_inline_list_marker(store, request, max_width, false)?;
    let has_list_marker = attrs.is_some_and(|a| {
        !a.list_marker_hidden
            && a.list_marker
                .as_ref()
                .is_some_and(|marker| !marker.is_empty())
    });
    let marker_tab_overrun = match attrs {
        Some(a) if has_list_marker && hanging > 0.0 => {
            list_marker::list_marker_tab_overrun(store, request, a)?
        }
        _ => 0.0,
    };
    let first_line_offset = if has_list_marker && hanging > 0.0 {
        marker_tab_overrun
    } else {
        indent.and_then(|i| i.first_line).unwrap_or(0.0) - hanging
    };
    Ok(LineInsets {
        left: indent.and_then(|i| i.left).unwrap_or(0.0),
        right: indent.and_then(|i| i.right).unwrap_or(0.0),
        first_line_offset,
        inline_list_marker,
        marker_tab_overrun,
        has_list_marker,
    })
}

/// The narrowest `maxWidth` at which [`measure_paragraph_typed`] lays the
/// paragraph out without breaking a line inside a word, a field or an inline
/// image: its widest such span plus the indents beside it, and for the first
/// span also the first-line indent and an inline list marker. Zero for a
/// paragraph with no text.
pub fn min_content_width_typed(
    store: &FontStore,
    request: &MeasureRequest<'_>,
) -> Result<f32, MeasureError> {
    if request.block.kind != "paragraph" {
        return Err(MeasureError::Unsupported(format!(
            "block kind {:?}",
            request.block.kind
        )));
    }
    let runs = &request.block.runs;
    if runs.len() > MAX_RUNS {
        return Err(MeasureError::Unsupported(format!(
            "too many runs ({} > {MAX_RUNS})",
            runs.len()
        )));
    }
    if runs.is_empty()
        || (runs.len() == 1 && runs[0].kind == "text" && is_whitespace_only(&runs[0]))
    {
        return Ok(0.0);
    }
    let insets = line_insets(store, request, f32::INFINITY)?;
    let prepared = prepare::prepare_runs(store, request)?;
    let (widest, first) = line_filler::unbreakable_spans(&prepared, runs);
    let marker_advance = insets
        .inline_list_marker
        .map_or(0.0, |marker| marker.advance);
    Ok(
        (insets.left
            + insets.right
            + widest.max(first + insets.first_line_offset + marker_advance))
        .max(0.0),
    )
}

/// JSON boundary: a [`MeasureInput`] envelope in, a serialized
/// [`ParagraphExtentOut`] out. An `Err` starting with `"UNSUPPORTED"` means
/// the host must measure this block with the browser; one starting with
/// `"invalid: "` means the envelope itself was unusable.
pub fn measure_paragraph_json(store: &FontStore, input: &str) -> Result<String, String> {
    let parsed: MeasureInput =
        serde_json::from_str(input).map_err(|e| format!("invalid: parse: {e}"))?;
    let extent = measure_paragraph_typed(store, &parsed.as_request()).map_err(|e| e.to_string())?;
    serde_json::to_string(&extent).map_err(|e| format!("invalid: serialize: {e}"))
}

fn zero_row() -> TypesetRowOut {
    TypesetRowOut {
        head_run: 0,
        head_char: 0,
        tail_run: 0,
        tail_char: 0,
        width: 0.0,
        ascent: 0.0,
        descent: 0.0,
        line_height: 0.0,
        left_offset: None,
        right_offset: None,
        segments: None,
        float_skip_before: None,
        marker_tab_offset: None,
        inline_list_marker: None,
        run_advances: None,
        cluster_advances: None,
        bidi_slices: None,
        glyph_runs: None,
    }
}

/// Tests for empty or whitespace-only text, including nonbreaking spaces.
fn is_whitespace_only(run: &RunIn) -> bool {
    match run.text.as_deref() {
        None => true,
        Some(t) => t.chars().all(|c| c == '\u{00a0}' || c.is_whitespace()),
    }
}

/// Families whose run-less paragraphs, single-spaced with no document grid,
/// Word sets at the height of a text line even below the empty-line floor.
fn empty_line_skips_floor(family: &str) -> bool {
    family.trim().eq_ignore_ascii_case("vijaya")
}

/// Head of the regular (`|0|0`) chain for `family` — the metrics source for
/// the empty-paragraph and list-marker paths, which never apply bold or
/// italic.
fn regular_chain_head(
    store: &FontStore,
    input: &MeasureRequest<'_>,
    family: &str,
) -> Result<FontId, MeasureError> {
    let chain = input.chain_for(family, false, false)?;
    prepare::validate_chain(store, &chain)?;
    Ok(chain[0])
}

#[cfg(test)]
mod authoritative_tests {
    use super::*;
    use crate::font_store::FontMetrics;

    const FIXTURE: &[u8] = include_bytes!("../../tests/fonts/LiberationSans-Regular.ttf");

    #[test]
    fn authoritative_json_uses_one_advance_source_for_rows_runs_clusters_and_bidi() {
        let mut store = FontStore::new();
        store.register(FIXTURE.to_vec()).unwrap();
        let input: MeasureInput = serde_json::from_value(serde_json::json!({
            "block": {
                "kind": "paragraph",
                "runs": [{
                    "kind": "text",
                    "text": "Latin e\u{301} ffi אב",
                    "letterSpacing": 1.25,
                    "allCaps": false,
                    "kerningMinPt": 14.0
                }]
            },
            "maxWidth": 1000.0,
            "fontChains": { "liberation sans|0|0": [0] },
            "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" },
            "authoritativeShaping": true
        }))
        .unwrap();
        let extent = measure_paragraph(&store, &input).unwrap();
        let line = &extent.lines[0];
        let clusters = line.cluster_advances.as_ref().unwrap();
        let runs = line.run_advances.as_ref().unwrap();
        let slices = line.bidi_slices.as_ref().unwrap();
        let cluster_sum: f32 = clusters.iter().map(|cluster| cluster.advance).sum();
        let run_sum: f32 = runs.iter().map(|run| run.advance).sum();
        let slice_sum: f32 = slices.iter().map(|slice| slice.advance).sum();
        assert!((cluster_sum - line.width).abs() < 0.001);
        assert!((run_sum - line.width).abs() < 0.001);
        assert!((slice_sum - line.width).abs() < 0.001);
        assert!(
            clusters
                .iter()
                .any(|cluster| cluster.end_char - cluster.start_char > 1)
        );
        assert!(slices.iter().any(|slice| slice.bidi_level % 2 == 1));
    }

    #[test]
    fn paragraph_input_cannot_enable_metric_experiments() {
        let mut store = FontStore::new();
        store.register(FIXTURE.to_vec()).unwrap();
        let input: MeasureInput = serde_json::from_value(serde_json::json!({
            "block": {
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": "text" }]
            },
            "maxWidth": 1000.0,
            "fontChains": { "liberation sans|0|0": [0] },
            "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" },
            "compat": { "gdiLineMetrics": true, "typoLineSpacing": true }
        }))
        .unwrap();

        assert!(!input.compat.gdi_line_metrics);
        assert!(!input.compat.typo_line_spacing);
        let extent = measure_paragraph(&store, &input).unwrap();
        assert_eq!(extent.lines[0].line_height, 18.398_438);
    }

    #[test]
    fn paragraph_measurement_preserves_tamil_sangam_negative_leading() {
        let mut store = FontStore::new();
        let id = store.register(FIXTURE.to_vec()).unwrap();
        let metrics = FontMetrics {
            units_per_em: 2048,
            os2_typo_ascender: 1550,
            os2_typo_descender: -717,
            os2_typo_line_gap: -210,
            os2_fs_selection: 0x00c0,
            os2_version: 4,
            os2_code_page_range1: 0,
            ..*store.metrics(id).unwrap()
        };
        store.replace_metrics_for_test(id, metrics).unwrap();

        let mut input: MeasureInput = serde_json::from_value(serde_json::json!({
            "block": {
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": "Tamil Sangam MN" }]
            },
            "maxWidth": 1000.0,
            "fontChains": { "liberation sans|0|0": [0] },
            "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" }
        }))
        .unwrap();
        input.compat.gdi_line_metrics = true;
        input.compat.typo_line_spacing = true;

        let extent = measure_paragraph(&store, &input).unwrap();
        assert_eq!(extent.lines.len(), 1);
        assert_eq!(extent.lines[0].ascent, 12.0);
        assert_eq!(extent.lines[0].descent, 6.0);
        assert_eq!(extent.lines[0].line_height, 16.0);
        assert_eq!(extent.total_height, 16.0);
    }

    #[test]
    fn line_metric_experiments_measure_a_substitute_in_its_own_em() {
        let mut store = FontStore::new();
        let base = store
            .register(include_bytes!("../../tests/fonts/NotoSansKR-Subset.otf").to_vec())
            .unwrap();
        let requested = crate::word_fonts::requested_line_metrics("Cambria").unwrap();
        let view = store.register_substitute(base, requested).unwrap();
        let mut input: MeasureInput = serde_json::from_value(serde_json::json!({
            "block": {
                "kind": "paragraph",
                "runs": [{ "kind": "text", "text": "Cambria" }]
            },
            "maxWidth": 1000.0,
            "fontChains": { "cambria|0|0": [view.to_u32()] },
            "defaults": { "fontSize": 11.0, "fontFamily": "Cambria" }
        }))
        .unwrap();
        input.compat.gdi_line_metrics = true;
        input.compat.typo_line_spacing = true;
        let flags = crate::word_metrics::CompatFlags {
            gdi_line_metrics: true,
            typo_line_spacing: true,
            ..crate::word_metrics::CompatFlags::default()
        };
        let expected = crate::word_metrics::single_line_box(
            store.metrics(view).unwrap(),
            pt_to_px(11.0),
            &flags,
        );

        let line = &measure_paragraph(&store, &input).unwrap().lines[0];
        assert_eq!(line.ascent, expected.ascent);
        assert_eq!(line.line_height, expected.height());
    }

    #[test]
    fn rotated_inline_image_uses_transformed_footprint_for_flow() {
        let store = FontStore::new();
        let input: MeasureInput = serde_json::from_value(serde_json::json!({
            "block": {
                "kind": "paragraph",
                "runs": [{
                    "kind": "image",
                    "width": 80.0,
                    "height": 20.0,
                    "rotationBounds": { "width": 20.0, "height": 80.0 }
                }]
            },
            "maxWidth": 200.0,
            "defaults": { "fontSize": 12.0, "fontFamily": "Fallback" },
            "authoritativeShaping": true
        }))
        .unwrap();
        let extent = measure_paragraph(&store, &input).unwrap();
        assert!((extent.lines[0].width - 20.0).abs() < 0.001);
        assert!(extent.lines[0].line_height >= 80.0);
    }

    #[test]
    fn an_inline_image_wider_than_the_column_keeps_its_declared_box() {
        let store = FontStore::new();
        let measure = |max_width: f64| {
            let input: MeasureInput = serde_json::from_value(serde_json::json!({
                "block": {
                    "kind": "paragraph",
                    "runs": [{ "kind": "image", "width": 220.0, "height": 400.0 }]
                },
                "maxWidth": max_width,
                "defaults": { "fontSize": 12.0, "fontFamily": "Fallback" }
            }))
            .unwrap();
            measure_paragraph(&store, &input).unwrap()
        };

        let over_wide = measure(200.0);
        let fits = measure(300.0);

        assert_eq!(over_wide.lines.len(), 1);
        assert!((over_wide.lines[0].width - 220.0).abs() < 0.001);
        assert_eq!(over_wide.lines[0].line_height, fits.lines[0].line_height);
        assert_eq!(over_wide.total_height, fits.total_height);
        assert!(over_wide.lines[0].line_height >= 400.0);
    }
}

#[cfg(test)]
mod min_content_tests {
    use super::*;

    const FIXTURE: &[u8] = include_bytes!("../../tests/fonts/LiberationSans-Regular.ttf");
    /// Advance of '0' at 12pt (16px): 1139/128.
    const W0: f32 = 1139.0 / 128.0;

    fn input(block: serde_json::Value, max_width: f32) -> MeasureInput {
        serde_json::from_value(serde_json::json!({
            "block": block,
            "maxWidth": max_width,
            "fontChains": { "liberation sans|0|0": [0] },
            "defaults": { "fontSize": 12.0, "fontFamily": "Liberation Sans" }
        }))
        .unwrap()
    }

    fn store() -> FontStore {
        let mut store = FontStore::new();
        store.register(FIXTURE.to_vec()).unwrap();
        store
    }

    fn min_content(block: serde_json::Value) -> f32 {
        min_content_width_typed(&store(), &input(block, 1000.0).as_request()).unwrap()
    }

    fn line_starts(block: serde_json::Value, max_width: f32) -> Vec<u32> {
        measure_paragraph(&store(), &input(block, max_width))
            .unwrap()
            .lines
            .iter()
            .map(|line| line.head_char)
            .collect()
    }

    fn line_heads(block: serde_json::Value, max_width: f32) -> Vec<(u32, u32)> {
        measure_paragraph(&store(), &input(block, max_width))
            .unwrap()
            .lines
            .iter()
            .map(|line| (line.head_run, line.head_char))
            .collect()
    }

    #[test]
    fn a_word_split_across_runs_wraps_whole() {
        let block = serde_json::json!({ "kind": "paragraph", "runs": [
            { "kind": "text", "text": "0000 00" },
            { "kind": "text", "text": "00 0" }
        ]});
        assert_eq!(line_heads(block, 7.0 * W0), vec![(0, 0), (0, 5)]);
    }

    #[test]
    fn the_narrowest_width_that_cuts_no_word_is_the_widest_word() {
        let block = serde_json::json!({ "kind": "paragraph", "runs": [
            { "kind": "text", "text": "00 0000 0" }
        ]});
        let width = min_content(block.clone());
        assert_eq!(width, 4.0 * W0);
        assert_eq!(line_starts(block.clone(), width), vec![0, 3, 8]);
        assert_eq!(line_starts(block, width - 1.0)[1], 4);
    }

    #[test]
    fn a_word_split_across_runs_counts_whole() {
        let joined = serde_json::json!({ "kind": "paragraph", "runs": [
            { "kind": "text", "text": "00 00" },
            { "kind": "text", "text": "00 0" }
        ]});
        assert_eq!(min_content(joined), 4.0 * W0);
        let apart = serde_json::json!({ "kind": "paragraph", "runs": [
            { "kind": "text", "text": "00 00 " },
            { "kind": "text", "text": "000" }
        ]});
        assert_eq!(min_content(apart), 3.0 * W0);
    }

    #[test]
    fn indents_widen_every_word_and_the_first_line_indent_the_first() {
        let block = serde_json::json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0000 00000" }],
            "attrs": { "indent": { "left": 10.0, "right": 5.0, "firstLine": 30.0 } }
        });
        assert_eq!(min_content(block), 15.0 + 4.0 * W0 + 30.0);
        let hanging = serde_json::json!({
            "kind": "paragraph",
            "runs": [{ "kind": "text", "text": "0000 00000" }],
            "attrs": { "indent": { "left": 10.0, "right": 5.0, "hanging": 30.0 } }
        });
        assert_eq!(min_content(hanging), 15.0 + 5.0 * W0);
    }

    #[test]
    fn a_paragraph_without_text_needs_no_width() {
        assert_eq!(
            min_content(serde_json::json!({ "kind": "paragraph", "runs": [] })),
            0.0
        );
        assert_eq!(
            min_content(serde_json::json!({ "kind": "paragraph", "runs": [
                { "kind": "text", "text": "   " }
            ]})),
            0.0
        );
    }
}
