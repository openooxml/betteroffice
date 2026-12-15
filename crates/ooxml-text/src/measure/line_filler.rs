//! Greedy line filling over the per-cluster advance tables built by
//! [`super::prepare`].
//!
//! This module owns every wrap decision and all vertical arithmetic: where a
//! line breaks, how tall its box is, how floats narrow or displace it, and
//! which [`TypesetRowOut`] fields come out. The rules it enforces:
//!
//! - Trailing spaces retain their advance but do not force a word to wrap.
//!   [`WRAP_SLACK_PX`] absorbs floating-point rounding at the line edge.
//! - A word too wide for a whole line is chopped: the current line takes what
//!   fits, then each following line takes the longest cluster prefix that
//!   fits, with a forced minimum of one cluster so filling always terminates.
//!   Cuts land on cluster boundaries, so no ligature, combining sequence or
//!   surrogate pair is ever split.
//! - Line metrics follow the largest font on the line: the first
//!   font-bearing contribution claims it, and only a strictly larger size
//!   displaces it. Ascent, descent and leading are per-contribution maxima,
//!   so even a text run with no characters raises the line box. A line with
//!   no font-bearing run at all takes the paragraph mark's face, as Word
//!   does, and only without one falls back to a 0.8/0.2 em ascent/descent
//!   split on a [`DEFAULT_SINGLE_LINE_RATIO`] basis.
//! - The emitted `ascent`/`descent` are the *spacing-ruled* pair, not the raw
//!   content metrics, so `ascent + descent <= lineHeight` always holds: an
//!   `exact`, floored `atLeast` or sub-single box moves the pair rather than
//!   overflowing the box. An image-grown line overrides both and the
//!   identity still holds.
//! - A tall inline image sits on the baseline with text descent below it;
//!   alone on its line it takes the image's own height plus only the room a
//!   multiple (`auto`) rule adds to the paragraph mark's line.
//!   Block images retain a descent buffer above and below their footprint.
//! - Float geometry is probed per line at the running Y with a fixed
//!   default-font-size estimate, then re-tested against `fullWidthBlock` bands
//!   once the line closes and its box is known. That running Y advances by each
//!   line's *text* height, so image growth never shifts the next probe; float
//!   skips do, since they move the line itself. The first line's box reaches up
//!   to the paragraph top, so `spacing.before` is tested with it and spent
//!   again below whatever the line clears.
//! - `totalHeight` is Σ (line height + `floatSkipBefore`) plus
//!   `spacing.before` and `spacing.after`.

use crate::font_store::FontId;

use super::floats;
use super::input::{CompatIn, FloatSegmentIn, FloatZoneIn, RunIn, SpacingIn, TabStopIn};
use super::prepare::{
    CharAdv, PreparedField, PreparedImage, PreparedRun, PreparedTab, PreparedText, ShapedSegment,
    TextContent,
};
use super::{
    GlyphRunHead, GlyphRunWriter, MAX_LINES, MeasureError, ParagraphExtentOut, TypesetBidiSliceOut,
    TypesetClusterAdvanceOut, TypesetRowOut, TypesetRowSegmentOut, TypesetRunAdvanceOut, pt_to_px,
};
use crate::word_metrics as wm;

use super::tabs;

/// Floating-point tolerance at the line edge.
const WRAP_SLACK_PX: f32 = 1e-3;
/// Empty-paragraph line height floor, as a multiple of the font size; applies
/// under the `auto` and `atLeast` rules only.
const WORD_SINGLE_LINE_FLOOR: f32 = 1.15;
/// Single-line basis for a line carrying no font-bearing run.
const DEFAULT_SINGLE_LINE_RATIO: f32 = 1.15;

/// Everything the filler needs that is fixed for the whole paragraph.
pub(super) struct FillParams<'a> {
    pub justify: bool,
    pub space_shrink_limit: f32,
    pub store: &'a crate::font_store::FontStore,
    pub prepared: &'a [PreparedRun],
    /// The paragraph's runs, index-aligned with `prepared`.
    pub runs: &'a [RunIn],
    pub spacing: Option<&'a SpacingIn>,
    /// Content width for every line after the first (indents applied).
    pub body_width: f32,
    /// Content width for the first line (first-line/hanging offset applied).
    pub first_line_width: f32,
    /// Default font size used to seed line metrics.
    pub default_font_size_pt: f32,
    /// The paragraph mark's own face and size, used for a line that ends up
    /// carrying no font-bearing run. `None` falls back to a synthetic box.
    pub mark_font: Option<(FontId, f32)>,
    pub(super) has_list_marker: bool,
    pub(super) in_table_cell: bool,
    pub(super) marker_ascent: Option<f32>,
    pub compat: &'a CompatIn,
    /// Custom tab stops (`attrs.tabs`), positions in twips.
    pub tabs: &'a [TabStopIn],
    /// Default tab stop interval (`w:defaultTabStop`) in twips.
    pub default_tab_twips: f32,
    /// `indent.left` in px — tab stops are content-area-relative, so the
    /// indent is added back when converting line x to grid coordinates.
    pub indent_left_px: f32,
    /// `firstLine − hanging` in px, applied to grid x on the first line only.
    pub first_line_offset_px: f32,
    /// Validated float exclusion zones.
    pub zones: &'a [FloatZoneIn],
    /// Paragraph Y in the floating-zone coordinate space.
    pub paragraph_y_offset: f32,
    pub authoritative_shaping: bool,
    /// Grid pitch in px for snap-to-grid (`w:docGrid w:linePitch`), already
    /// gated to an activating grid type AND the paragraph opt-out (`None`
    /// disables snapping). The filler additionally requires an `auto`
    /// spacing rule. Per-line run opt-outs in `run_snaps` can still
    /// disable individual lines.
    pub snap_pitch_px: Option<f32>,
    /// Per prepared run (index-aligned with `prepared`): whether the run
    /// allows grid snapping (`w:snapToGrid`, default on). A line containing
    /// any disallowing run does not snap.
    pub run_snaps: &'a [bool],
}

/// The line currently being filled. Reset wholesale by `start_new_line`.
struct LineState {
    head_run: u32,
    head_char: u32,
    tail_run: u32,
    tail_char: u32,
    width: f32,
    space_width: f32,
    /// The room R measured where a word continuing into the next run began.
    word_room: Option<f32>,
    max_font_size_pt: f32,
    max_font: Option<FontId>,
    font_extents: FontExtents,
    max_plain_space_start_size_pt: f32,
    max_visible_size_pt: f32,
    /// Tallest inline-image footprint on the line.
    max_image_height_px: f32,
    math_ascent_px: f32,
    math_depth_px: f32,
    available: f32,
    /// Float margin from the content left edge.
    left_offset: f32,
    /// Float margin from the content right edge.
    right_offset: f32,
    /// Split strips from centered floating exclusions.
    segment_zones: Option<Vec<FloatSegmentIn>>,
    contributions: Vec<LineContribution>,
}

#[derive(Default)]
struct FontExtents {
    ascent: f32,
    descent: f32,
    below_baseline: f32,
}

impl FontExtents {
    fn include(&mut self, line: wm::LineBox, shift: f32) {
        self.ascent = self.ascent.max((line.ascent + shift).max(0.0));
        self.descent = self.descent.max((line.descent - shift).max(0.0));
        self.below_baseline = self
            .below_baseline
            .max((line.descent + line.leading - shift).max(0.0));
    }

    fn line_box(&self) -> wm::LineBox {
        wm::LineBox {
            ascent: self.ascent,
            descent: self.descent,
            leading: self.below_baseline - self.descent,
        }
    }
}

/// One advance-bearing piece of the current line, recorded in logical order.
/// `logical_order` is `run_index × 1_000_000 + position within the run`, so a
/// single key orders the whole paragraph. `shaped_cluster` distinguishes text
/// clusters (which reach `clusterAdvances`) from atomic runs such as tabs,
/// fields and images (which do not).
#[derive(Debug, Clone, Copy)]
struct LineContribution {
    run_index: u32,
    start_char: u32,
    end_char: u32,
    advance: f32,
    level: u8,
    logical_order: u32,
    shaped_cluster: bool,
    is_space: bool,
    is_fit_space: bool,
}

/// Fill state: the paragraph's finished lines, the line in progress, and the
/// vertical position driving float probes.
struct Filler<'a> {
    p: &'a FillParams<'a>,
    rule: wm::LineSpacingRule,
    compat: wm::CompatFlags,
    lines: Vec<TypesetRowOut>,
    cur: LineState,
    /// Running text-height Y within the paragraph.
    cumulative_height: f32,
    /// Float skip attached to the next finalized line.
    pending_float_skip: f32,
    /// Per prepared run, the width of the text after it that continues the
    /// word it ends in; see [`word_continuations`].
    continuations: Vec<f32>,
}

/// Paragraph space-before in px, floored at zero.
fn space_before(p: &FillParams) -> f32 {
    p.spacing
        .and_then(|spacing| spacing.before)
        .unwrap_or(0.0)
        .max(0.0)
}

/// Absolute top of the box a line is tested against. `cumulative` counts from
/// the paragraph's text top, so space-before is added back; `lead` is the part
/// of that space the box reclaims, which is all of it for the first line.
fn float_probe_top(p: &FillParams, cumulative: f32, lead: f32) -> f32 {
    p.paragraph_y_offset + cumulative + space_before(p) - lead
}

/// Hops the running Y past any float leaving less than
/// [`floats::MIN_WRAP_SEGMENT_WIDTH`] of usable room. `lead` extends the probe
/// box up to the paragraph top for the first line: Word tests space-before
/// together with that line and spends it again below whatever the line clears.
/// The skipped pixels are added to both the running Y and the pending
/// `floatSkipBefore`. Returns the line's resolved top, which callers resolve
/// margins at — derived from the hop, not re-added, so a line landing on a
/// zone edge does not round back inside it.
fn skip_obstructing_floats(
    p: &FillParams,
    line_height: f32,
    lead: f32,
    line_max_width: f32,
    cumulative: &mut f32,
    pending: &mut f32,
) -> f32 {
    if p.zones.is_empty() {
        return float_probe_top(p, *cumulative, 0.0);
    }
    let absolute_y = float_probe_top(p, *cumulative, lead);
    let clear = floats::find_clear_line_y(
        absolute_y,
        line_height + lead,
        p.zones,
        line_max_width,
        floats::MIN_WRAP_SEGMENT_WIDTH,
    );
    if clear <= absolute_y {
        return float_probe_top(p, *cumulative, 0.0);
    }
    *cumulative += clear - absolute_y;
    *pending += clear - absolute_y;
    clear + lead
}

/// Probe height for zone intersection tests: the default font size in px,
/// never the line's own metrics, which are unknown until the line closes.
fn estimated_line_height(p: &FillParams) -> f32 {
    pt_to_px(p.default_font_size_pt)
}

/// Wraps the prepared runs into lines and totals the paragraph height.
///
/// The first line's float context is resolved before any content is placed:
/// probe at the paragraph top, hop past obstructions, then take the margins
/// at the Y actually reached.
pub(super) fn fill(p: FillParams) -> Result<ParagraphExtentOut, MeasureError> {
    let rule = rule_from_spacing(p.spacing);
    let compat = to_flags(p.compat);

    // Probe initial float margins with the default-font height.
    let mut cumulative_height = 0.0f32;
    let mut pending_float_skip = 0.0f32;
    let estimated = estimated_line_height(&p);
    let first_top = skip_obstructing_floats(
        &p,
        estimated,
        space_before(&p),
        p.first_line_width,
        &mut cumulative_height,
        &mut pending_float_skip,
    );
    let first_margins = floats::floating_margins(
        first_top - p.paragraph_y_offset,
        estimated,
        p.zones,
        p.paragraph_y_offset,
        p.first_line_width,
    );
    let first_available = floats::available_width(&first_margins, p.first_line_width).max(1.0);

    let mut filler = Filler {
        cur: LineState {
            head_run: 0,
            head_char: 0,
            tail_run: 0,
            tail_char: 0,
            width: 0.0,
            space_width: 0.0,
            word_room: None,
            max_font_size_pt: p.default_font_size_pt,
            max_font: None,
            font_extents: FontExtents::default(),
            max_plain_space_start_size_pt: 0.0,
            max_visible_size_pt: 0.0,
            max_image_height_px: 0.0,
            math_ascent_px: 0.0,
            math_depth_px: 0.0,
            available: first_available,
            left_offset: first_margins.text_left(),
            right_offset: first_margins.right,
            segment_zones: first_margins.segments,
            contributions: Vec::new(),
        },
        p: &p,
        rule,
        compat,
        lines: Vec::new(),
        cumulative_height,
        pending_float_skip,
        continuations: word_continuations(p.prepared, p.runs),
    };
    filler.run()?;

    // Total height includes line skips and paragraph spacing.
    let mut total: f32 = filler
        .lines
        .iter()
        .map(|l| l.line_height + l.float_skip_before.unwrap_or(0.0))
        .sum();
    if let Some(sp) = p.spacing {
        total += sp.before.unwrap_or(0.0) + sp.after.unwrap_or(0.0);
    }
    Ok(ParagraphExtentOut {
        kind: "paragraph",
        lines: filler.lines,
        total_height: total,
    })
}

fn center_grid_line(mut line: wm::LineBox, grid_surplus: f32) -> wm::LineBox {
    let shift = (grid_surplus / 2.0).min(line.leading).max(0.0);
    line.ascent += shift;
    line.leading -= shift;
    line
}

fn marker_ascent_raise(
    marker_ascent: Option<f32>,
    content: wm::LineBox,
    rule: wm::LineSpacingRule,
    line_height: f32,
) -> f32 {
    let Some(ascent) = marker_ascent.filter(|&ascent| ascent > content.ascent) else {
        return 0.0;
    };
    match rule {
        wm::LineSpacingRule::Auto { .. } => ascent - content.ascent,
        wm::LineSpacingRule::AtLeast { .. } => {
            (wm::LineBox { ascent, ..content }.height() - line_height).max(0.0)
        }
        wm::LineSpacingRule::Exact { .. } => 0.0,
    }
}

/// Measures an empty or whitespace-only paragraph as one zero-width line at
/// the ruled height of `font` at `size_pt`, floored at
/// [`WORD_SINGLE_LINE_FLOOR`] × the font size under every rule but `exact`.
/// `unfloored_single` lifts that floor for single spacing off the grid.
/// When `snap_pitch_px` is set and the rule is `auto`, the content box is
/// first rounded up to a whole number of grid rows, so the rule's multiple
/// scales the quantized pitch (a pinned `exact`/`atLeast` height never
/// snaps). After spacing, the baseline shifts by up to half the grid surplus.
///
/// `floats` carries the zone list and the paragraph's absolute Y. The line has
/// no width to narrow, so only a `fullWidthBlock` band moves it, and it drops
/// below any band its box reaches.
pub(super) fn empty_paragraph_extent(
    store: &crate::font_store::FontStore,
    (font, size_pt, unfloored_single): (FontId, f32, bool),
    spacing: Option<&SpacingIn>,
    compat: &CompatIn,
    snap_pitch_px: Option<f32>,
    floats: (&[FloatZoneIn], f32),
    marker_ascent: Option<f32>,
) -> Result<ParagraphExtentOut, MeasureError> {
    let flags = to_flags(compat);
    let metrics = store
        .line_metrics(font, &flags)
        .map_err(|e| MeasureError::Invalid(e.to_string()))?;
    let size_px = pt_to_px(size_pt);
    let content = wm::single_line_box(metrics, size_px, &flags);
    let rule = rule_from_spacing(spacing);
    // Pinned boxes (`exact` fixed, `atLeast` author-floored) never snap;
    // only automatically-determined heights do.
    let snap_pitch_px = snap_pitch_px.filter(|_| matches!(rule, wm::LineSpacingRule::Auto { .. }));
    let snapped = match snap_pitch_px {
        Some(pitch) if exact_metrics(&flags) => wm::snap_exact_line_box(content, pitch),
        Some(pitch) => wm::snap_line_box(content, pitch),
        None => content,
    };
    let mut ruled = wm::apply_spacing_rule(snapped, &rule);
    let ruled_height = ruled.height();
    let unfloored = unfloored_single
        && snap_pitch_px.is_none()
        && rule == wm::LineSpacingRule::Auto { line_240ths: 240 };
    let mut line_height = if floor_applies(&rule) && !unfloored {
        ruled_height.max(size_px * WORD_SINGLE_LINE_FLOOR)
    } else {
        ruled_height
    };
    ruled.leading += line_height - ruled_height;
    let mut ruled = center_grid_line(ruled, snapped.height() - content.height());
    if snap_pitch_px.is_none() {
        let raise = marker_ascent_raise(marker_ascent, content, rule, ruled_height);
        ruled.ascent += raise;
        line_height = line_height.max(ruled_height + raise);
    }

    let (zones, paragraph_y_offset) = floats;
    // Space-before is part of the box Word tests, and is spent again below.
    let before = spacing
        .and_then(|value| value.before)
        .unwrap_or(0.0)
        .max(0.0);
    let skip = floats::clear_full_width_band_y(paragraph_y_offset, before + line_height, zones)
        - paragraph_y_offset;
    let float_skip_before = (skip > 0.0).then_some(skip);

    let mut total = line_height + float_skip_before.unwrap_or(0.0);
    if let Some(sp) = spacing {
        total += sp.before.unwrap_or(0.0) + sp.after.unwrap_or(0.0);
    }
    Ok(ParagraphExtentOut {
        kind: "paragraph",
        lines: vec![TypesetRowOut {
            head_run: 0,
            head_char: 0,
            tail_run: 0,
            tail_char: 0,
            width: 0.0,
            ascent: ruled.ascent,
            descent: ruled.descent,
            line_height,
            left_offset: None,
            right_offset: None,
            segments: None,
            float_skip_before,
            marker_tab_offset: None,
            inline_list_marker: None,
            run_advances: None,
            cluster_advances: None,
            bidi_slices: None,
            glyph_runs: None,
        }],
        total_height: total,
    })
}

impl Filler<'_> {
    /// Places every prepared run in order, then closes the last line. A
    /// paragraph therefore always emits at least one line.
    fn run(&mut self) -> Result<(), MeasureError> {
        for (run_index, prun) in self.p.prepared.iter().enumerate() {
            let ri = run_index as u32;
            match prun {
                PreparedRun::LineBreak => {
                    // A soft return closes before its run and reopens after it.
                    self.cur.tail_run = ri;
                    self.cur.tail_char = 0;
                    self.start_new_line(ri + 1, 0)?;
                }
                PreparedRun::Text(t) => self.fill_text_run(ri, t)?,
                PreparedRun::Tab(t) => self.fill_tab_run(run_index, *t)?,
                PreparedRun::Field(f) => self.fill_field_run(ri, *f)?,
                PreparedRun::InlineImage(img) => self.fill_inline_image(ri, *img)?,
                PreparedRun::OwnLineImage(img) => self.fill_own_line_image(ri, *img)?,
                PreparedRun::SkippedImage { bidi_level, .. } => {
                    // Floating images advance the logical span without width.
                    self.cur.tail_run = ri;
                    self.cur.tail_char = 1;
                    self.record_atomic(ri, 0, 1, 0.0, *bidi_level);
                }
                PreparedRun::Hidden { utf16_len } => {
                    self.cur.tail_run = ri;
                    self.cur.tail_char = *utf16_len;
                }
            }
        }
        self.finalize_line()
    }

    /// Place an inline image at its declared extent.
    fn fill_inline_image(&mut self, ri: u32, img: PreparedImage) -> Result<(), MeasureError> {
        if self.cur.width > 0.0 && self.cur.width + img.width > self.cur.available + WRAP_SLACK_PX {
            self.start_new_line(ri, 0)?;
        }
        if let Some(depth) = img.depth {
            self.cur.math_ascent_px = self.cur.math_ascent_px.max(img.height - depth);
            self.cur.math_depth_px = self.cur.math_depth_px.max(depth);
        } else if img.height > self.cur.max_image_height_px {
            self.cur.max_image_height_px = img.height;
        }
        self.record_atomic(ri, 0, 1, img.width, img.bidi_level);
        self.cur.width += img.width;
        self.cur.tail_run = ri;
        self.cur.tail_char = 1;
        Ok(())
    }

    /// Gives a block or `topAndBottom` image its own line: finish any line
    /// already carrying content, take the image's *declared* height plus wrap
    /// distances as the whole box (no column fit), add no width, and open a
    /// fresh line. When the image is the paragraph's last run that fresh line
    /// closes empty.
    fn fill_own_line_image(&mut self, ri: u32, img: PreparedImage) -> Result<(), MeasureError> {
        if self.cur.width > 0.0 {
            self.start_new_line(ri, 0)?;
        }
        self.cur.tail_run = ri;
        self.cur.tail_char = 1;
        self.cur.max_image_height_px = img.height + img.dist_top + img.dist_bottom;
        self.record_atomic(ri, 0, 1, 0.0, img.bidi_level);
        self.start_new_line(ri + 1, 0)?;
        Ok(())
    }

    /// Places a premeasured field as one unbreakable unit: it wraps whole to
    /// the next line rather than splitting, but never off an empty line.
    fn fill_field_run(&mut self, ri: u32, f: PreparedField) -> Result<(), MeasureError> {
        if self.cur.width > 0.0 && self.cur.width + f.width > self.cur.available + WRAP_SLACK_PX {
            self.start_new_line(ri, 0)?;
        }
        self.update_max_font(f.font_size_pt, f.metrics_font, f.baseline_shift_px);
        self.record_atomic(ri, 0, 1, f.width, f.bidi_level);
        self.cur.width += f.width;
        self.cur.tail_run = ri;
        self.cur.tail_char = 1;
        Ok(())
    }

    /// Places a tab against the stop grid, recomputing its width after wrapping.
    ///
    /// A `start` stop that leaves the word after it no room takes the tab to
    /// the next line with it — Word never strands that word at the paragraph
    /// indent while its tab sits on the line above. Content too wide for a
    /// whole line cannot be stranded, so the tab keeps its line for that.
    fn fill_tab_run(&mut self, run_index: usize, t: PreparedTab) -> Result<(), MeasureError> {
        let ri = run_index as u32;
        let following = self.following_width_after(run_index);
        let mut tab = self.tab_width(following);
        let word = if tab.reserves_following {
            0.0
        } else {
            self.first_word_after(run_index)
        };
        let overflows = self.cur.width + tab.width > self.cur.available + WRAP_SLACK_PX;
        let strands_word = self.cur.width > 0.0
            && word > 0.0
            && word <= self.cur.available + WRAP_SLACK_PX
            && self.cur.width + tab.width + word > self.cur.available + WRAP_SLACK_PX;
        if overflows || strands_word {
            self.start_new_line(ri, 0)?;
            tab = self.tab_width(following);
        }

        self.update_max_font(t.font_size_pt, t.metrics_font, 0.0);
        self.record_atomic(ri, 0, 1, tab.width, t.bidi_level);
        self.cur.width += tab.width;
        self.cur.tail_run = ri;
        self.cur.tail_char = 1;
        Ok(())
    }

    /// Width of what the tab has to fit beside it on this line: the span up to
    /// the first break opportunity, which can run past the end of one text run.
    /// Unlike [`Self::following_width_after`], which sums declared width for an
    /// `end` stop to anchor on, this counts only content that shares the line —
    /// an own-line image never does, and a floating one carries no line width.
    fn first_word_after(&self, tab_index: usize) -> f32 {
        let mut width = 0.0f32;
        for prun in &self.p.prepared[tab_index + 1..] {
            match prun {
                PreparedRun::Tab(_) | PreparedRun::LineBreak | PreparedRun::OwnLineImage(_) => {
                    break;
                }
                PreparedRun::Text(t) => {
                    if t.chars.is_empty() {
                        continue;
                    }
                    let end = t.breaks.first().copied().unwrap_or(t.chars.len());
                    width += visible_span_width(&t.chars[..end], t.letter_spacing);
                    if !t.breaks.is_empty() {
                        break;
                    }
                }
                PreparedRun::Field(f) => {
                    width += f.width;
                    break;
                }
                PreparedRun::InlineImage(img) => {
                    width += img.width;
                    break;
                }
                PreparedRun::SkippedImage { .. } | PreparedRun::Hidden { .. } => {}
            }
        }
        width
    }

    fn tab_width(&self, following: f32) -> tabs::TabAdvance {
        let line_x = self.cur.width + self.cur.left_offset;
        let is_first_line = self.lines.is_empty();
        let content_x = self.p.indent_left_px
            + if is_first_line {
                self.p.first_line_offset_px
            } else {
                0.0
            }
            + line_x;
        let full_width = if is_first_line {
            self.p.first_line_width
        } else {
            self.p.body_width
        };
        let line_edge_is_paragraph_edge = self.cur.left_offset == 0.0
            && self.cur.right_offset == 0.0
            && self.cur.available == full_width
            && self.cur.segment_zones.as_deref().is_none_or(
                |segments| matches!(segments, [segment] if segment.available_width == full_width),
            );
        tabs::calculate_line_tab_width(
            content_x,
            self.p.tabs,
            tabs::px_to_twips(self.p.indent_left_px),
            following,
            self.cur.available - self.cur.width,
            line_edge_is_paragraph_edge,
            self.p.default_tab_twips,
        )
    }

    /// Sums inline widths until the next tab or line break — what `end` and
    /// `center` stops anchor on. Every image kind contributes its declared
    /// width here, floating and own-line images included, even though neither
    /// adds width to the line advance itself.
    fn following_width_after(&self, tab_index: usize) -> f32 {
        let mut width = 0.0f32;
        for prun in &self.p.prepared[tab_index + 1..] {
            match prun {
                PreparedRun::Tab(_) | PreparedRun::LineBreak => break,
                PreparedRun::Text(t) => width += span_width(&t.chars, t.letter_spacing),
                PreparedRun::Field(f) => width += f.width,
                // Every image kind contributes declared width after a tab.
                PreparedRun::InlineImage(img) => width += img.width,
                PreparedRun::OwnLineImage(img) => width += img.width,
                PreparedRun::SkippedImage { width: w, .. } => width += w,
                PreparedRun::Hidden { .. } => {}
            }
        }
        width
    }

    /// Fills a text run word by word, a word being the span up to the next
    /// UAX-14 break opportunity and so including its trailing space. Words
    /// wider than a whole line are chopped at cluster boundaries with a
    /// forced minimum of one cluster per line.
    fn fill_text_run(&mut self, ri: u32, t: &PreparedText) -> Result<(), MeasureError> {
        if t.chars.is_empty() {
            self.update_max_font(t.font_size_pt, t.metrics_font, t.baseline_shift_px);
            self.cur.tail_run = ri;
            self.cur.tail_char = 0;
            return Ok(());
        }

        let mut char_idx = 0usize;
        let mut break_cursor = 0usize;
        while char_idx < t.chars.len() {
            while break_cursor < t.breaks.len() && t.breaks[break_cursor] <= char_idx {
                break_cursor += 1;
            }
            let next_break = t.breaks.get(break_cursor).copied().unwrap_or(t.chars.len());

            // The word includes its trailing space; its full width lands on
            // the line it ends (TypesetRow.width keeps trailing spaces).
            let word = &t.chars[char_idx..next_break];
            let word_width = span_width(word, t.letter_spacing);
            let fitting_width = visible_span_width(word, t.letter_spacing);
            let joined_width = if next_break == t.chars.len() {
                fitting_width + self.continuations.get(ri as usize).copied().unwrap_or(0.0)
            } else {
                fitting_width
            };
            let wrap_width = if joined_width <= self.p.body_width + WRAP_SLACK_PX {
                joined_width
            } else {
                fitting_width
            };
            let carried_room = self.cur.word_room.take();

            if fitting_width > self.cur.available + WRAP_SLACK_PX {
                // Overlong unbreakable word: fill the remaining space on the
                // current line, then hard-break with at least one character.
                let mut chunk_start = 0usize;
                while chunk_start < word.len() {
                    let space_left = self.cur.available - self.cur.width + WRAP_SLACK_PX;
                    let remaining = &word[chunk_start..];
                    let mut best = if visible_span_width(remaining, t.letter_spacing) <= space_left
                    {
                        remaining.len()
                    } else {
                        max_fitting(remaining, t.letter_spacing, space_left)
                    };
                    if best == 0 {
                        if self.cur.width > 0.0
                            || (t.letter_spacing < 0.0 && !self.cur.contributions.is_empty())
                        {
                            self.start_new_line(ri, utf16_at(t, char_idx + chunk_start))?;
                            continue;
                        }
                        best = 1;
                    }
                    let chunk = &remaining[..best];
                    let chunk_width = span_width(chunk, t.letter_spacing);
                    self.record_text_clusters(ri, chunk, t.letter_spacing);
                    self.cur.width += chunk_width;
                    self.cur.tail_run = ri;
                    self.cur.tail_char = utf16_at(t, char_idx + chunk_start + best);
                    chunk_start += best;
                    if chunk_start < word.len() {
                        self.start_new_line(ri, utf16_at(t, char_idx + chunk_start))?;
                    }
                }
                char_idx = next_break;
                continue;
            }

            let moves_down = self.cur.width > 0.0
                && ((t.letter_spacing < 0.0
                    && self.cur.width > self.cur.available + WRAP_SLACK_PX)
                    || (fitting_width > 0.0 && !self.keeps_word(wrap_width, carried_room)));
            if moves_down {
                self.start_new_line(ri, utf16_at(t, char_idx))?;
            }
            if next_break == t.chars.len() && wrap_width > fitting_width {
                self.cur.word_room = Some(match carried_room {
                    Some(room) if !moves_down => room,
                    _ => self.room(),
                });
            }
            self.record_text_clusters(ri, word, t.letter_spacing);
            self.cur.width += word_width;
            self.cur.tail_run = ri;
            self.cur.tail_char = utf16_at(t, next_break);
            char_idx = next_break;
        }
        Ok(())
    }

    /// The room R the line would be stretched by if the next word moved down:
    /// the available width less the line's width without its trailing spaces.
    fn room(&self) -> f32 {
        let trailing_spaces: f32 = self
            .cur
            .contributions
            .iter()
            .rev()
            .take_while(|part| part.is_fit_space)
            .map(|part| part.advance)
            .sum();
        self.cur.available - (self.cur.width - trailing_spaces)
    }

    /// Whether a word of visible width `wrap_width` stays on the current line.
    /// It fits at natural spacing, or the line is justified and Word keeps it
    /// by compressing the spaces: the overflow O must stay within the shrink
    /// limit and at most half of R. A word continuing from the previous run
    /// keeps the R measured where it began.
    fn keeps_word(&self, wrap_width: f32, carried_room: Option<f32>) -> bool {
        if self.cur.width + wrap_width <= self.cur.available + WRAP_SLACK_PX {
            return true;
        }
        if !self.p.justify
            || self.cur.width + wrap_width - self.cur.space_width * self.p.space_shrink_limit
                > self.cur.available + WRAP_SLACK_PX
        {
            return false;
        }
        let o = self.cur.width + wrap_width - self.cur.available;
        let r = carried_room.unwrap_or_else(|| self.room());
        o <= r / 2.0 + WRAP_SLACK_PX
    }

    /// Accumulates each run's extents above and below the shared baseline.
    fn update_max_font(&mut self, font_size_pt: f32, font: FontId, baseline_shift_px: f32) {
        if self.cur.max_font.is_none() || font_size_pt > self.cur.max_font_size_pt {
            self.cur.max_font_size_pt = font_size_pt;
            self.cur.max_font = Some(font);
        }
        if let Some(line) = self.font_box(font_size_pt, font) {
            self.cur.font_extents.include(line, baseline_shift_px);
        }
    }

    fn font_box(&self, size_pt: f32, font: FontId) -> Option<wm::LineBox> {
        let metrics = self.p.store.line_metrics(font, &self.compat).ok()?;
        Some(wm::single_line_box(
            metrics,
            pt_to_px(size_pt),
            &self.compat,
        ))
    }

    /// Records an unbreakable run (tab, field, image) as a single
    /// contribution spanning one index unit.
    fn record_atomic(
        &mut self,
        run_index: u32,
        start_char: u32,
        end_char: u32,
        advance: f32,
        level: u8,
    ) {
        self.cur.contributions.push(LineContribution {
            run_index,
            start_char,
            end_char,
            advance,
            level,
            logical_order: run_index.saturating_mul(1_000_000),
            shaped_cluster: false,
            is_space: false,
            is_fit_space: false,
        });
    }

    fn record_text_clusters(&mut self, run_index: u32, chars: &[CharAdv], spacing: f32) {
        // Plain spaces within one run share a font size.
        if let Some(first) = chars.first()
            && first.content.only_plain_spaces
            && self
                .cur
                .contributions
                .last()
                .is_none_or(|part| part.run_index != run_index)
        {
            self.cur.max_plain_space_start_size_pt = self
                .cur
                .max_plain_space_start_size_pt
                .max(first.font_size_pt);
        }
        for cluster in chars {
            if cluster.content.has_visible_text
                && cluster.font_size_pt > self.cur.max_visible_size_pt
            {
                self.cur.max_visible_size_pt = cluster.font_size_pt;
            }
            if cluster.is_space {
                self.cur.space_width += cluster.advance_with_spacing(spacing).max(0.0);
            }
            self.update_max_font(
                cluster.font_size_pt,
                cluster.metrics_font,
                cluster.baseline_shift_px,
            );
            self.cur.contributions.push(LineContribution {
                run_index,
                start_char: cluster.utf16_offset,
                end_char: cluster.utf16_offset + cluster.utf16_len,
                advance: cluster.advance_with_spacing(spacing),
                level: cluster.level,
                logical_order: run_index
                    .saturating_mul(1_000_000)
                    .saturating_add(cluster.logical_order),
                shaped_cluster: true,
                is_space: cluster.is_space,
                is_fit_space: cluster.is_fit_space,
            });
        }
    }

    fn line_runs(&self) -> impl Iterator<Item = (usize, &PreparedRun)> {
        let first = self.cur.head_run as usize;
        let last = self.cur.tail_run as usize;
        self.p.prepared[first..self.p.prepared.len().min(last + 1)]
            .iter()
            .enumerate()
            .map(move |(offset, run)| (first + offset, run))
    }

    fn line_clusters<'a>(&self, index: usize, text: &'a PreparedText) -> &'a [CharAdv] {
        let clusters = &text.chars;
        let start = if index == self.cur.head_run as usize {
            clusters.partition_point(|c| c.utf16_offset < self.cur.head_char)
        } else {
            0
        };
        let end = if index == self.cur.tail_run as usize {
            clusters.partition_point(|c| c.utf16_offset < self.cur.tail_char)
        } else {
            clusters.len()
        };
        &clusters[start..end]
    }

    fn visible_size_for_space_filter(&self) -> Option<f32> {
        let mut visible_height = 0.0_f32;
        let mut whitespace_height = 0.0_f32;
        let mut observe = |content: TextContent, size_pt, font| {
            if content.has_nbsp {
                return false;
            }
            if content.has_visible_text || content.has_other_whitespace {
                let height = self
                    .font_box(size_pt, font)
                    .map_or(0.0, |line| line.height());
                if content.has_visible_text {
                    visible_height = visible_height.max(height);
                }
                if content.has_other_whitespace {
                    whitespace_height = whitespace_height.max(height);
                }
            }
            true
        };
        for (index, run) in self.line_runs() {
            match run {
                PreparedRun::Text(text) => {
                    for c in self.line_clusters(index, text) {
                        if !observe(c.content, c.font_size_pt, c.metrics_font) {
                            return None;
                        }
                    }
                }
                PreparedRun::Hidden { .. } => {}
                PreparedRun::LineBreak
                | PreparedRun::Field(_)
                | PreparedRun::Tab(_)
                | PreparedRun::InlineImage(_)
                | PreparedRun::OwnLineImage(_)
                | PreparedRun::SkippedImage { .. } => return None,
            }
        }
        (whitespace_height <= visible_height).then_some(self.cur.max_visible_size_pt)
    }

    fn filtered_content_box(&self) -> Option<wm::LineBox> {
        if self.p.in_table_cell
            || (self.lines.is_empty() && self.p.has_list_marker)
            || !matches!(self.rule, wm::LineSpacingRule::Auto { .. })
            || self.cur.max_visible_size_pt == 0.0
            || self.cur.max_plain_space_start_size_pt <= self.cur.max_visible_size_pt
        {
            return None;
        }
        let visible_size = self.visible_size_for_space_filter()?;
        let mut extents = FontExtents::default();
        let mut include = |size_pt, font, shift| {
            if let Some(line) = self.font_box(size_pt, font) {
                extents.include(line, shift);
            }
        };
        for (index, run) in self.line_runs() {
            match run {
                PreparedRun::Text(text) if text.chars.is_empty() => {
                    include(text.font_size_pt, text.metrics_font, text.baseline_shift_px);
                }
                PreparedRun::Text(text) => {
                    let clusters = self.line_clusters(index, text);
                    if clusters.iter().all(|c| c.content.only_plain_spaces)
                        && clusters.iter().any(|c| c.font_size_pt > visible_size)
                    {
                        continue;
                    }
                    for c in clusters {
                        include(c.font_size_pt, c.metrics_font, c.baseline_shift_px);
                    }
                }
                _ => {}
            }
        }
        Some(extents.line_box())
    }

    /// Whether the current line may snap: the paragraph carries an active
    /// grid pitch, the spacing rule leaves the height automatic (`auto` —
    /// a pinned `exact` box is fixed regardless of content and an `atLeast`
    /// floor is author-set, so Word snaps neither), and no contributing
    /// run opts out. Lines with no recorded contributions (e.g. only
    /// hidden runs) defer to the paragraph.
    fn line_may_snap(&self) -> bool {
        if self.p.snap_pitch_px.is_none() {
            return false;
        }
        if !matches!(self.rule, wm::LineSpacingRule::Auto { .. }) {
            return false;
        }
        self.cur.contributions.iter().all(|part| {
            self.p
                .run_snaps
                .get(part.run_index as usize)
                .copied()
                .unwrap_or(true)
        })
    }

    /// Round the content box up to a whole number of grid rows, before the
    /// spacing rule scales it.
    fn snap_content_box(&self, content: wm::LineBox) -> wm::LineBox {
        match (self.p.snap_pitch_px, self.line_may_snap()) {
            (Some(pitch), true) if exact_metrics(&self.compat) => {
                wm::snap_exact_line_box(content, pitch)
            }
            (Some(pitch), true) => wm::snap_line_box(content, pitch),
            _ => content,
        }
    }

    /// Snap a final (possibly image-grown) line box. Ascent/descent stay
    /// put; the caller grows only the box.
    fn snap_line_height(&self, height: f32) -> f32 {
        match (self.p.snap_pitch_px, self.line_may_snap()) {
            (Some(pitch), true) if exact_metrics(&self.compat) => {
                wm::snap_exact_line_height(height, pitch)
            }
            (Some(pitch), true) => wm::snap_line_height(height, pitch),
            _ => height,
        }
    }

    /// Word sizes a line with no font-bearing run from the paragraph mark.
    fn markless_box(&self, size_px: f32) -> wm::LineBox {
        if let Some((font, size_pt)) = self.p.mark_font
            && let Ok(metrics) = self.p.store.line_metrics(font, &self.compat)
        {
            return wm::single_line_box(metrics, pt_to_px(size_pt), &self.compat);
        }
        wm::LineBox {
            ascent: size_px * 0.8,
            descent: size_px * 0.2,
            leading: size_px * (DEFAULT_SINGLE_LINE_RATIO - 1.0),
        }
    }

    /// Closes the current line: resolve typography from its largest font,
    /// apply the spacing rule, let any taller image grow the box, attach
    /// float offsets, segments and skip, and push the row. Advances the
    /// running Y by the *text* height only, so image growth never moves the
    /// next line's float probe.
    fn finalize_line(&mut self) -> Result<(), MeasureError> {
        if self.p.justify {
            let end = self
                .cur
                .contributions
                .iter()
                .rposition(|part| !part.is_fit_space)
                .map_or(0, |i| i + 1);
            let parts = &mut self.cur.contributions[..end];
            let visible_width = parts.iter().map(|part| part.advance).sum::<f32>();
            let space_width = parts
                .iter()
                .filter(|part| part.is_space)
                .map(|part| part.advance.max(0.0))
                .sum::<f32>();
            if visible_width > self.cur.available && space_width > 0.0 {
                let compression = (visible_width - self.cur.available)
                    .min(space_width * self.p.space_shrink_limit);
                for part in parts.iter_mut().filter(|part| part.is_space) {
                    part.advance -= part.advance.max(0.0) / space_width * compression;
                }
                self.cur.width -= compression;
            }
        }
        if self.lines.len() >= MAX_LINES {
            return Err(MeasureError::Unsupported(format!(
                "too many lines (> {MAX_LINES})"
            )));
        }
        let size_px = pt_to_px(self.cur.max_font_size_pt);
        let mut content = match self.cur.max_font {
            Some(_) => self
                .filtered_content_box()
                .unwrap_or_else(|| self.cur.font_extents.line_box()),
            None => self.markless_box(size_px),
        };
        if self.cur.math_ascent_px > content.ascent {
            content.ascent = self.cur.math_ascent_px;
        }
        if self.cur.math_depth_px > content.descent {
            content.descent = self.cur.math_depth_px;
        }
        let snapped = self.snap_content_box(content);
        let ruled = wm::apply_spacing_rule(snapped, &self.rule);
        let mut text_line_height = ruled.height();
        let ruled = center_grid_line(ruled, snapped.height() - content.height());
        let mut ascent = ruled.ascent;
        let mut descent = ruled.descent;
        let mut line_height = text_line_height;

        // An image dictates the whole box, so it buffers from the content
        // descent and reports that as the row descent; the spacing rule no
        // longer describes this line.
        if self.cur.max_image_height_px > line_height {
            let image_h = self.cur.max_image_height_px;
            let buffer = content.descent;
            descent = buffer;
            if self.cur.head_run == self.cur.tail_run
                && matches!(
                    self.p.prepared.get(self.cur.head_run as usize),
                    Some(PreparedRun::OwnLineImage(_))
                )
            {
                line_height = image_h + buffer * 2.0;
                ascent = image_h + buffer;
            } else if self.cur.max_font.is_none() {
                // Word's box for an inline image alone on its line is the
                // image: the paragraph mark buys no descent under it, only the
                // room a multiple (`auto`) rule adds to the mark's line, below.
                let added = if matches!(self.rule, wm::LineSpacingRule::Auto { .. }) {
                    (text_line_height - snapped.height()).max(0.0)
                } else {
                    0.0
                };
                descent = self.cur.math_depth_px;
                line_height = image_h + descent + added;
                ascent = image_h;
            } else {
                line_height = image_h + buffer;
                ascent = image_h;
            }
            content.ascent = content.ascent.max(ascent);
            content.descent = descent;
            content.leading = 0.0;
            // The grid snaps the final box of an `auto`-ruled line,
            // whatever grew it (`line_may_snap` still gates pinned rules
            // out). Ascent/descent stay put so the extra lands below the
            // descent.
            line_height = self.snap_line_height(line_height);
        }

        if self.lines.is_empty() && !self.line_may_snap() {
            content.ascent = content.ascent.max(self.cur.max_image_height_px);
            let raise = marker_ascent_raise(self.p.marker_ascent, content, self.rule, line_height);
            if raise > 0.0 {
                ascent += raise;
                line_height += raise;
                text_line_height += raise;
            }
        }

        self.clear_full_width_bands(line_height);

        // Float fields are omitted when unset.
        let segments = match self.cur.segment_zones.as_deref() {
            Some(zones) if !zones.is_empty() => self.create_line_segments(zones),
            _ => None,
        };
        let float_skip_before = (self.pending_float_skip > 0.0).then_some(self.pending_float_skip);
        self.pending_float_skip = 0.0;
        let metadata = if self.p.authoritative_shaping {
            advance_metadata(&self.cur.contributions, self.p.prepared)
        } else {
            AdvanceMetadata::default()
        };

        self.lines.push(TypesetRowOut {
            head_run: self.cur.head_run,
            head_char: self.cur.head_char,
            tail_run: self.cur.tail_run,
            tail_char: self.cur.tail_char,
            width: self.cur.width,
            ascent,
            descent,
            line_height,
            left_offset: (self.cur.left_offset > 0.0).then_some(self.cur.left_offset),
            right_offset: (self.cur.right_offset > 0.0).then_some(self.cur.right_offset),
            segments,
            float_skip_before,
            marker_tab_offset: None,
            inline_list_marker: None,
            run_advances: metadata.run_advances,
            cluster_advances: metadata.cluster_advances,
            bidi_slices: metadata.bidi_slices,
            glyph_runs: metadata.glyph_runs,
        });

        // Float probes advance by text height, excluding image growth.
        self.cumulative_height += text_line_height;
        Ok(())
    }

    /// Drops the closed line below any band its box reaches, taking the
    /// margins it lands in. Narrower room declines: the fill would overflow.
    fn clear_full_width_bands(&mut self, line_height: f32) {
        if self.p.zones.is_empty() {
            return;
        }
        let lead = if self.lines.is_empty() {
            space_before(self.p)
        } else {
            0.0
        };
        let top = float_probe_top(self.p, self.cumulative_height, lead);
        let clear = floats::clear_full_width_band_y(top, line_height + lead, self.p.zones);
        if clear <= top {
            return;
        }
        let skip = clear - top;
        let full = if self.lines.is_empty() {
            self.p.first_line_width
        } else {
            self.p.body_width
        };
        let margins = floats::floating_margins(
            clear + lead - self.p.paragraph_y_offset,
            line_height,
            self.p.zones,
            self.p.paragraph_y_offset,
            full,
        );
        let available = floats::available_width(&margins, full).max(1.0);
        if available + WRAP_SLACK_PX < self.cur.available {
            return;
        }
        self.cumulative_height += skip;
        self.pending_float_skip += skip;
        self.cur.available = available;
        self.cur.left_offset = margins.text_left();
        self.cur.right_offset = margins.right;
        self.cur.segment_zones = margins.segments;
    }

    /// Splits the just-closed line across the zone's strips. One strip — or a
    /// line that fits the first strip within the wrap slack — yields a single
    /// segment covering the whole line. A two-way split needs a line made of
    /// exactly one text run; the cut is the longest cluster prefix fitting the
    /// first strip. Anything else (multiple runs, a non-text run, a degenerate
    /// cut) returns `None` and the line carries no segments.
    fn create_line_segments(
        &self,
        segment_zones: &[FloatSegmentIn],
    ) -> Option<Vec<TypesetRowSegmentOut>> {
        let cur = &self.cur;
        let first = segment_zones.first()?;
        let second = segment_zones.get(1);

        if second.is_none() || cur.width <= first.available_width + WRAP_SLACK_PX {
            return Some(vec![TypesetRowSegmentOut {
                head_run: cur.head_run,
                head_char: cur.head_char,
                tail_run: cur.tail_run,
                tail_char: cur.tail_char,
                left_offset: first.left_offset,
                available_width: first.available_width,
                width: cur.width,
            }]);
        }
        let second = second?;

        if cur.head_run != cur.tail_run {
            return None;
        }
        let PreparedRun::Text(t) = self.p.prepared.get(cur.head_run as usize)? else {
            return None;
        };

        // Character offsets are absolute within the run.
        let start = t.chars.partition_point(|c| c.utf16_offset < cur.head_char);
        let end = t.chars.partition_point(|c| c.utf16_offset < cur.tail_char);
        let chars = &t.chars[start..end];

        let best = max_fitting(chars, t.letter_spacing, first.available_width);
        if best == 0 || best >= chars.len() {
            return None;
        }
        let split_char = chars[best].utf16_offset;

        Some(vec![
            TypesetRowSegmentOut {
                head_run: cur.head_run,
                head_char: cur.head_char,
                tail_run: cur.tail_run,
                tail_char: split_char,
                left_offset: first.left_offset,
                available_width: first.available_width,
                width: span_width(&chars[..best], t.letter_spacing),
            },
            TypesetRowSegmentOut {
                head_run: cur.head_run,
                head_char: split_char,
                tail_run: cur.tail_run,
                tail_char: cur.tail_char,
                left_offset: second.left_offset,
                available_width: second.available_width,
                width: span_width(&chars[best..], t.letter_spacing),
            },
        ])
    }

    /// Closes the current line and opens a fresh one at `(run, char_utf16)`,
    /// hopped past and narrowed by whatever float zones sit at the new Y.
    /// Font tracking resets, so the new line's metrics start from scratch.
    fn start_new_line(&mut self, run: u32, char_utf16: u32) -> Result<(), MeasureError> {
        self.finalize_line()?;
        let estimated = estimated_line_height(self.p);
        let line_top = skip_obstructing_floats(
            self.p,
            estimated,
            0.0,
            self.p.body_width,
            &mut self.cumulative_height,
            &mut self.pending_float_skip,
        );
        let margins = floats::floating_margins(
            line_top - self.p.paragraph_y_offset,
            estimated,
            self.p.zones,
            self.p.paragraph_y_offset,
            self.p.body_width,
        );
        let available = floats::available_width(&margins, self.p.body_width).max(1.0);
        self.cur = LineState {
            head_run: run,
            head_char: char_utf16,
            tail_run: run,
            tail_char: char_utf16,
            width: 0.0,
            space_width: 0.0,
            word_room: None,
            max_font_size_pt: self.p.default_font_size_pt,
            max_font: None,
            font_extents: FontExtents::default(),
            max_plain_space_start_size_pt: 0.0,
            max_visible_size_pt: 0.0,
            max_image_height_px: 0.0,
            math_ascent_px: 0.0,
            math_depth_px: 0.0,
            available,
            left_offset: margins.text_left(),
            right_offset: margins.right,
            segment_zones: margins.segments,
            contributions: Vec::new(),
        };
        Ok(())
    }
}

#[derive(Default)]
struct AdvanceMetadata {
    run_advances: Option<Vec<TypesetRunAdvanceOut>>,
    cluster_advances: Option<Vec<TypesetClusterAdvanceOut>>,
    bidi_slices: Option<Vec<TypesetBidiSliceOut>>,
    glyph_runs: Option<String>,
}

/// The visual slice of one shaped segment the line walk is inside.
struct OpenGlyphRun<'a> {
    text: &'a PreparedText,
    segment: &'a ShapedSegment,
    run_index: u32,
    start_char: u32,
    end_char: u32,
    x_offset: f32,
    advance: f32,
}

impl<'a> OpenGlyphRun<'a> {
    fn open(
        c: &LineContribution,
        (text, segment): (&'a PreparedText, &'a ShapedSegment),
        x_offset: f32,
    ) -> Self {
        Self {
            text,
            segment,
            run_index: c.run_index,
            start_char: c.start_char,
            end_char: c.end_char,
            x_offset,
            advance: c.advance,
        }
    }

    /// Whether `c`, next in visual order, is the following cluster of the
    /// same segment.
    fn continues(&self, c: &LineContribution, segment: &ShapedSegment) -> bool {
        let adjacent = if crate::bidi::level_is_rtl(segment.level) {
            c.end_char == self.start_char
        } else {
            c.start_char == self.end_char
        };
        adjacent && c.run_index == self.run_index && std::ptr::eq(self.segment, segment)
    }

    /// Whether `c` is a cluster of the open run's segment, which spares the
    /// segment search for all but the first cluster of a slice.
    fn covers(&self, c: &LineContribution) -> bool {
        c.shaped_cluster
            && c.run_index == self.run_index
            && (self.segment.utf16_start..self.segment.utf16_end).contains(&c.start_char)
    }

    fn extend(&mut self, c: &LineContribution) {
        self.start_char = self.start_char.min(c.start_char);
        self.end_char = self.end_char.max(c.end_char);
        self.advance += c.advance;
    }

    fn close(self, writer: &mut GlyphRunWriter) {
        writer.push(
            GlyphRunHead {
                run_index: self.run_index,
                start_char: self.start_char,
                end_char: self.end_char,
                font_id: self.segment.font.to_u32(),
                bidi_level: self.segment.level,
                x_offset: self.x_offset,
                advance: self.advance,
            },
            self.text
                .shaped
                .glyphs_in(self.segment, self.start_char, self.end_char),
        );
    }
}

/// The text run and shaped segment a text cluster contribution came from.
fn shaped_segment<'a>(
    prepared: &'a [PreparedRun],
    c: &LineContribution,
) -> Option<(&'a PreparedText, &'a ShapedSegment)> {
    match prepared.get(c.run_index as usize)? {
        PreparedRun::Text(text) if c.shaped_cluster => {
            Some((text, text.shaped.segment_at(c.start_char)?))
        }
        _ => None,
    }
}

/// Reorders a line's contributions visually and derives the advance tables
/// and glyph runs. Cluster, slice and glyph-run x offsets accumulate in
/// visual order; run advances merge contributions that are adjacent
/// *visually* and share a run index, so a run cut by a direction change
/// appears once per visual piece. Glyph runs merge visually adjacent
/// clusters of one shaped segment and carry its measured glyphs.
fn advance_metadata(
    contributions: &[LineContribution],
    prepared: &[PreparedRun],
) -> AdvanceMetadata {
    if contributions.is_empty() {
        return AdvanceMetadata::default();
    }
    let levels: Vec<u8> = contributions.iter().map(|c| c.level).collect();
    let visual = crate::bidi::visual_order_for_levels(&levels);
    let mut runs: Vec<TypesetRunAdvanceOut> = Vec::new();
    let mut clusters = Vec::new();
    let mut slices = Vec::new();
    let mut glyph_runs = GlyphRunWriter::default();
    let mut open: Option<OpenGlyphRun> = None;
    let mut x = 0.0f32;

    for (visual_order, &logical_index) in visual.iter().enumerate() {
        let c = contributions[logical_index];
        let shaped = open
            .as_ref()
            .filter(|run| run.covers(&c))
            .map(|run| (run.text, run.segment))
            .or_else(|| shaped_segment(prepared, &c));
        match open.as_mut() {
            Some(run) if shaped.is_some_and(|(_, segment)| run.continues(&c, segment)) => {
                run.extend(&c)
            }
            _ => {
                if let Some(run) = open.take() {
                    run.close(&mut glyph_runs);
                }
                open = shaped.map(|shaped| OpenGlyphRun::open(&c, shaped, x));
            }
        }
        if c.shaped_cluster {
            clusters.push(TypesetClusterAdvanceOut {
                run_index: c.run_index,
                start_char: c.start_char,
                end_char: c.end_char,
                advance: c.advance,
                x_offset: x,
                bidi_level: c.level,
                logical_order: c.logical_order,
            });
        }
        slices.push(TypesetBidiSliceOut {
            run_index: c.run_index,
            start_char: c.start_char,
            end_char: c.end_char,
            advance: c.advance,
            bidi_level: c.level,
            visual_order: visual_order as u32,
            logical_order: c.logical_order,
        });
        if let Some(last) = runs.last_mut().filter(|last| last.run_index == c.run_index) {
            last.start_char = last.start_char.min(c.start_char);
            last.end_char = last.end_char.max(c.end_char);
            last.advance += c.advance;
            last.logical_order = last.logical_order.min(c.logical_order);
        } else {
            runs.push(TypesetRunAdvanceOut {
                run_index: c.run_index,
                start_char: c.start_char,
                end_char: c.end_char,
                advance: c.advance,
                logical_order: c.logical_order,
            });
        }
        x += c.advance;
    }
    if let Some(run) = open {
        run.close(&mut glyph_runs);
    }

    AdvanceMetadata {
        run_advances: (!runs.is_empty()).then_some(runs),
        cluster_advances: (!clusters.is_empty()).then_some(clusters),
        bidi_slices: (!slices.is_empty()).then_some(slices),
        glyph_runs: glyph_runs.finish(),
    }
}

/// UTF-16 offset of char index `i` (or the run's total length past the end).
/// The widest span no line may break inside, and the paragraph's first span,
/// which always opens the first line. Text splits into words at the same
/// opportunities the filler wraps at, except that a word carries on into the
/// next text run when the two runs meet with no opportunity between them.
/// Fields and images are spans of their own; tabs and line breaks end a span.
pub(super) fn unbreakable_spans(prepared: &[PreparedRun], runs: &[RunIn]) -> (f32, f32) {
    let mut widest = 0.0_f32;
    let mut first: Option<f32> = None;
    let mut close = |width: f32| {
        if width > 0.0 {
            widest = widest.max(width);
            first.get_or_insert(width);
        }
    };
    let mut open: Option<(f32, usize)> = None;
    for (index, run) in prepared.iter().enumerate() {
        let atomic = match run {
            PreparedRun::Text(t) if !t.chars.is_empty() => {
                let carried = match open.take() {
                    Some((width, from)) if runs_join(runs, from, index) => width,
                    Some((width, _)) => {
                        close(width);
                        0.0
                    }
                    None => 0.0,
                };
                let mut start = 0usize;
                for end in t
                    .breaks
                    .iter()
                    .copied()
                    .chain(std::iter::once(t.chars.len()))
                {
                    if end <= start {
                        continue;
                    }
                    let word = &t.chars[start..end];
                    let width = visible_span_width(word, t.letter_spacing)
                        + if start == 0 { carried } else { 0.0 };
                    if end == t.chars.len() && !word.last().is_some_and(|c| c.is_space) {
                        open = Some((width, index));
                    } else {
                        close(width);
                    }
                    start = end;
                }
                continue;
            }
            PreparedRun::Text(_)
            | PreparedRun::Hidden { .. }
            | PreparedRun::SkippedImage { .. } => {
                continue;
            }
            PreparedRun::Field(field) => field.width,
            PreparedRun::InlineImage(image) | PreparedRun::OwnLineImage(image) => image.width,
            PreparedRun::Tab(_) | PreparedRun::LineBreak => 0.0,
        };
        if let Some((width, _)) = open.take() {
            close(width);
        }
        close(atomic);
    }
    if let Some((width, _)) = open {
        close(width);
    }
    (widest, first.unwrap_or(0.0))
}

/// Per prepared run, the visible width of the text after it that continues
/// the word it ends in, up to the next break opportunity, so a word split
/// across runs wraps whole. Empty, hidden and floating-image runs pass
/// through; any other run ends the word.
fn word_continuations(prepared: &[PreparedRun], runs: &[RunIn]) -> Vec<f32> {
    let mut continuations = vec![0.0; prepared.len()];
    let mut next: Option<(usize, f32)> = None;
    for (index, run) in prepared.iter().enumerate().rev() {
        match run {
            PreparedRun::Text(t) if !t.chars.is_empty() => {
                if let Some((after, width)) = next
                    && runs_join(runs, index, after)
                {
                    continuations[index] = width;
                }
                let end = t.breaks.first().copied().unwrap_or(t.chars.len());
                let lead = visible_span_width(&t.chars[..end], t.letter_spacing);
                let carried = if end == t.chars.len() {
                    continuations[index]
                } else {
                    0.0
                };
                next = Some((index, lead + carried));
            }
            PreparedRun::Text(_)
            | PreparedRun::Hidden { .. }
            | PreparedRun::SkippedImage { .. } => {}
            _ => next = None,
        }
    }
    continuations
}

/// Whether text run `after` continues the word text run `before` ends in.
fn runs_join(runs: &[RunIn], before: usize, after: usize) -> bool {
    let last = runs
        .get(before)
        .and_then(|run| run.text.as_deref())
        .and_then(|text| text.chars().next_back());
    let next = runs
        .get(after)
        .and_then(|run| run.text.as_deref())
        .and_then(|text| text.chars().next());
    matches!((last, next), (Some(last), Some(next)) if !crate::line_break::break_allowed_between(last, next))
}

fn utf16_at(t: &PreparedText, i: usize) -> u32 {
    t.chars.get(i).map_or(t.utf16_len, |c| c.utf16_offset)
}

pub(super) fn visible_span_width(chars: &[CharAdv], letter_spacing: f32) -> f32 {
    let end = chars
        .iter()
        .rposition(|cluster| !cluster.is_fit_space)
        .map_or(0, |i| i + 1);
    span_width(&chars[..end], letter_spacing)
}

pub(super) fn span_width(chars: &[CharAdv], letter_spacing: f32) -> f32 {
    chars
        .iter()
        .map(|cluster| cluster.advance_with_spacing(letter_spacing))
        .sum()
}

/// Longest cluster prefix whose width stays within `max_width`, in clusters.
/// The early exit assumes width grows monotonically, which holds for
/// non-negative letter spacing; negative spacing scans the whole span.
fn max_fitting(chars: &[CharAdv], letter_spacing: f32, max_width: f32) -> usize {
    let mut best = 0usize;
    let mut advance = 0.0f32;
    let mut visible = 0.0f32;
    for (k, c) in chars.iter().enumerate() {
        advance += c.advance_with_spacing(letter_spacing);
        if !c.is_fit_space {
            visible = advance;
        }
        if advance <= max_width && visible <= max_width {
            best = k + 1;
        } else if letter_spacing >= 0.0 {
            break;
        }
    }
    best
}

/// Whether line boxes come from exact metrics, which the line-metric
/// experiments do not read.
fn exact_metrics(compat: &wm::CompatFlags) -> bool {
    !compat.gdi_line_metrics && !compat.typo_line_spacing
}

fn to_flags(compat: &CompatIn) -> wm::CompatFlags {
    wm::CompatFlags {
        no_leading: compat.no_leading,
        do_not_expand_shift_return: compat.do_not_expand_shift_return,
        gdi_line_metrics: {
            #[cfg(test)]
            {
                compat.gdi_line_metrics
            }
            #[cfg(not(test))]
            {
                false
            }
        },
        typo_line_spacing: {
            #[cfg(test)]
            {
                compat.typo_line_spacing
            }
            #[cfg(not(test))]
            {
                false
            }
        },
    }
}

/// Maps `w:spacing` onto a line rule, in precedence order: `exact`,
/// `atLeast` (both needing a `line` value), then `lineUnit` `multiplier`,
/// then `px`, else single spacing. A `line` with no recognized unit or rule
/// is ignored, and values are clamped non-negative.
fn rule_from_spacing(spacing: Option<&SpacingIn>) -> wm::LineSpacingRule {
    let single = wm::LineSpacingRule::Auto { line_240ths: 240 };
    let Some(sp) = spacing else {
        return single;
    };
    match (sp.line_rule.as_deref(), sp.line, sp.line_unit.as_deref()) {
        (Some("exact"), Some(l), _) => wm::LineSpacingRule::Exact { px: l.max(0.0) },
        (Some("atLeast"), Some(l), _) => wm::LineSpacingRule::AtLeast { px: l.max(0.0) },
        (_, Some(l), Some("multiplier")) => wm::LineSpacingRule::Auto {
            // DOCX multipliers are w:line/240 (240ths round-trip exactly)
            line_240ths: (f64::from(l) * 240.0).round().clamp(0.0, 24_000_000.0) as u32,
        },
        (_, Some(l), Some("px")) => wm::LineSpacingRule::Exact { px: l.max(0.0) },
        _ => single,
    }
}

/// Tests whether the empty-paragraph line-height floor applies. It reads the
/// *resolved* rule, not the raw `lineRule` string, so `lineUnit: "px"` — which
/// resolves to `exact` — is not floored above the box it asked for.
fn floor_applies(rule: &wm::LineSpacingRule) -> bool {
    !matches!(rule, wm::LineSpacingRule::Exact { .. })
}

#[cfg(test)]
mod tests {
    //! Non-BMP index safety, proven on the production line filler (the code
    //! that emits `headChar`/`tailChar`). The vendored fixture font is
    //! BMP-only (cmap formats 4/6), so a covered emoji cannot flow through
    //! the full pipeline; these tests drive `fill` with a prepared "a😀b"
    //! run — offsets exactly as `prepare` builds them — and assert the
    //! emitted indices count UTF-16 code units and never land inside the
    //! surrogate pair.

    use super::*;
    use crate::font_store::FontStore;

    const FIXTURE: &[u8] = include_bytes!("../../tests/fonts/LiberationSans-Regular.ttf");

    /// "a😀b" with 10px per char: offsets 0/1/3, total UTF-16 length 4.
    fn emoji_run(store: &mut FontStore) -> (PreparedRun, FontId) {
        let id = store.register(FIXTURE.to_vec()).unwrap();
        let t = PreparedText {
            chars: vec![
                CharAdv {
                    utf16_offset: 0,
                    utf16_len: 1,
                    source_chars: 1,
                    advance: 10.0,
                    is_space: false,
                    is_fit_space: false,
                    content: TextContent::from_chars("a".chars()),
                    level: 0,
                    logical_order: 0,
                    font_size_pt: 12.0,
                    metrics_font: id,
                    baseline_shift_px: 0.0,
                },
                CharAdv {
                    utf16_offset: 1,
                    utf16_len: 2,
                    source_chars: 1,
                    advance: 10.0,
                    is_space: false,
                    is_fit_space: false,
                    content: TextContent::from_chars("😀".chars()),
                    level: 0,
                    logical_order: 1,
                    font_size_pt: 12.0,
                    metrics_font: id,
                    baseline_shift_px: 0.0,
                },
                CharAdv {
                    utf16_offset: 3,
                    utf16_len: 1,
                    source_chars: 1,
                    advance: 10.0,
                    is_space: false,
                    is_fit_space: false,
                    content: TextContent::from_chars("b".chars()),
                    level: 0,
                    logical_order: 2,
                    font_size_pt: 12.0,
                    metrics_font: id,
                    baseline_shift_px: 0.0,
                },
            ],
            shaped: Default::default(),
            utf16_len: 4,
            breaks: vec![],
            letter_spacing: 0.0,
            font_size_pt: 12.0,
            metrics_font: id,
            baseline_shift_px: 0.0,
        };
        (PreparedRun::Text(t), id)
    }

    fn fill_at(width: f32, prepared: &[PreparedRun]) -> Vec<TypesetRowOut> {
        let compat = CompatIn::default();
        let run_snaps = vec![true; prepared.len()];
        fill(FillParams {
            justify: false,
            space_shrink_limit: 0.25,
            store: &{
                let mut s = FontStore::new();
                s.register(FIXTURE.to_vec()).unwrap();
                s
            },
            prepared,
            runs: &[],
            spacing: None,
            body_width: width,
            first_line_width: width,
            default_font_size_pt: 12.0,
            mark_font: None,
            has_list_marker: false,
            in_table_cell: false,
            marker_ascent: None,
            compat: &compat,
            tabs: &[],
            default_tab_twips: tabs::DEFAULT_TAB_INTERVAL_TWIPS,
            indent_left_px: 0.0,
            first_line_offset_px: 0.0,
            zones: &[],
            paragraph_y_offset: 0.0,
            authoritative_shaping: false,
            snap_pitch_px: None,
            run_snaps: &run_snaps,
        })
        .unwrap()
        .lines
    }

    fn spaced_run(parts: &[(&str, f32)], spacing: f32, font: FontId) -> PreparedRun {
        let mut offset = 0;
        let chars: Vec<_> = parts
            .iter()
            .enumerate()
            .map(|(index, &(text, advance))| {
                let utf16_len = text.encode_utf16().count() as u32;
                let cluster = CharAdv {
                    utf16_offset: offset,
                    utf16_len,
                    source_chars: text.chars().count() as u32,
                    advance,
                    is_space: text == " ",
                    is_fit_space: text == " ",
                    content: TextContent::from_chars(text.chars()),
                    level: 0,
                    logical_order: index as u32,
                    font_size_pt: 12.0,
                    metrics_font: font,
                    baseline_shift_px: 0.0,
                };
                offset += utf16_len;
                cluster
            })
            .collect();
        let source: String = parts.iter().map(|(text, _)| *text).collect();
        let breaks = crate::line_break::break_opportunities(&source)
            .into_iter()
            .filter(|boundary| boundary.byte_index > 0 && boundary.byte_index < source.len())
            .filter_map(|boundary| {
                let utf16 = source[..boundary.byte_index].encode_utf16().count() as u32;
                chars
                    .iter()
                    .position(|cluster| cluster.utf16_offset == utf16)
            })
            .collect();
        PreparedRun::Text(PreparedText {
            chars,
            shaped: Default::default(),
            utf16_len: offset,
            breaks,
            letter_spacing: spacing,
            font_size_pt: 12.0,
            metrics_font: font,
            baseline_shift_px: 0.0,
        })
    }

    #[test]
    fn spaced_lines_fit_visible_width_and_place_each_source_character_once() {
        let mut store = FontStore::new();
        let font = store.register(FIXTURE.to_vec()).unwrap();
        let cases: &[&[(&str, f32)]] = &[
            &[("W", 10.0), (" ", 1.0)],
            &[("W", 10.0), ("i", 1.0), (" ", 1.0), (" ", 1.0)],
            &[("W", 10.0), ("\u{200b}", 0.0), ("i", 1.0), (" ", 1.0)],
            &[("W", 10.0), ("i\u{301}", 1.0), ("W", 10.0), (" ", 1.0)],
            &[("\u{200b}", 0.0), ("i\u{301}", 1.0), ("W", 10.0)],
            &[("W", 10.0), (" ", 1.0), ("i\u{301}", 1.0), (" ", 1.0)],
            &[("W", 10.0), (" ", 1.0), ("\u{200b}", 0.0), ("W", 10.0)],
        ];
        for parts in cases {
            for spacing in [-3.0, -2.0, -1.0, 0.0, 1.0, 2.0, 3.0] {
                for available in [1.0, 2.0, 5.0, 7.0, 10.0, 13.0, 20.0] {
                    let run = spaced_run(parts, spacing, font);
                    let PreparedRun::Text(text) = &run else {
                        unreachable!()
                    };
                    let lines = fill_at(available, std::slice::from_ref(&run));
                    let mut next = 0;
                    for line in lines {
                        assert_eq!((line.head_run, line.tail_run), (0, 0));
                        assert_eq!(line.head_char, next);
                        let start = text
                            .chars
                            .partition_point(|c| c.utf16_offset < line.head_char);
                        let end = text
                            .chars
                            .partition_point(|c| c.utf16_offset < line.tail_char);
                        let clusters = &text.chars[start..end];
                        assert!(!clusters.is_empty());
                        assert_eq!(clusters[0].utf16_offset, line.head_char);
                        let last = clusters.last().unwrap();
                        assert_eq!(last.utf16_offset + last.utf16_len, line.tail_char);
                        let visible = visible_span_width(clusters, spacing);
                        assert!(
                            visible <= available + WRAP_SLACK_PX || clusters.len() == 1,
                            "{parts:?}, spacing {spacing}, available {available}, visible {visible}"
                        );
                        next = line.tail_char;
                    }
                    assert_eq!(next, text.utf16_len);
                }
            }
        }
    }

    #[test]
    fn nonpositive_word_wraps_after_an_indivisible_overflow() {
        let mut store = FontStore::new();
        let font = store.register(FIXTURE.to_vec()).unwrap();
        let runs = [
            spaced_run(&[("W", 10.0)], 0.0, font),
            spaced_run(&[("\u{200b}", 0.0)], 0.0, font),
        ];
        assert_eq!(fill_at(5.0, &runs).len(), 1);
        for spacing in [-3.0, -1.0] {
            let runs = [
                spaced_run(&[("W", 10.0)], spacing, font),
                spaced_run(&[("\u{200b}", 0.0)], spacing, font),
            ];
            let lines = fill_at(5.0, &runs);
            assert_eq!(lines.len(), 2);
            assert_eq!((lines[0].head_run, lines[0].tail_run), (0, 0));
            assert_eq!((lines[1].head_run, lines[1].tail_run), (1, 1));
            assert_eq!((lines[0].head_char, lines[0].tail_char), (0, 1));
            assert_eq!((lines[1].head_char, lines[1].tail_char), (0, 1));
        }
    }

    #[test]
    fn hard_break_never_splits_a_surrogate_pair() {
        let mut store = FontStore::new();
        let (run, _) = emoji_run(&mut store);
        // 12px per line: one char each. Cut points must be 1 and 3 — a
        // UTF-16-blind splitter would emit 2 (inside the surrogate pair).
        let lines = fill_at(12.0, std::slice::from_ref(&run));
        let spans: Vec<(u32, u32)> = lines.iter().map(|l| (l.head_char, l.tail_char)).collect();
        assert_eq!(spans, vec![(0, 1), (1, 3), (3, 4)]);
    }

    #[test]
    fn tail_char_counts_utf16_units_not_chars() {
        let mut store = FontStore::new();
        let (run, _) = emoji_run(&mut store);
        // 25px fits two glyphs: the cut after "a😀" is UTF-16 offset 3, not
        // char count 2.
        let lines = fill_at(25.0, std::slice::from_ref(&run));
        let spans: Vec<(u32, u32)> = lines.iter().map(|l| (l.head_char, l.tail_char)).collect();
        assert_eq!(spans, vec![(0, 3), (3, 4)]);
    }

    #[test]
    fn forced_minimum_one_char_takes_the_whole_pair() {
        let mut store = FontStore::new();
        let (run, _) = emoji_run(&mut store);
        // Nothing fits (5px < any glyph): min-1-char lines, and the forced
        // char is the whole emoji (span 1..3), never half of it.
        let lines = fill_at(5.0, std::slice::from_ref(&run));
        let spans: Vec<(u32, u32)> = lines.iter().map(|l| (l.head_char, l.tail_char)).collect();
        assert_eq!(spans, vec![(0, 1), (1, 3), (3, 4)]);
    }

    #[test]
    fn inline_math_and_taller_picture_preserves_equation_depth() {
        let runs = [
            PreparedRun::InlineImage(PreparedImage {
                width: 30.0,
                height: 30.0,
                dist_top: 0.0,
                dist_bottom: 0.0,
                depth: Some(12.0),
                bidi_level: 0,
            }),
            PreparedRun::InlineImage(PreparedImage {
                width: 40.0,
                height: 80.0,
                dist_top: 0.0,
                dist_bottom: 0.0,
                depth: None,
                bidi_level: 0,
            }),
        ];
        let lines = fill_at(200.0, &runs);
        assert_eq!(lines.len(), 1);
        assert_eq!(lines[0].ascent, 80.0);
        assert_eq!(lines[0].descent, 12.0);
        assert!(lines[0].line_height >= 92.0);
    }
}
