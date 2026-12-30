//! Tab-stop grid and tab-width math.
//!
//! The paragraph's declared stops are overlaid on an implicit grid spaced by
//! `w:defaultTabStop` (defaulting to 720 twips). A tab advances from the line's
//! current x — in content-area coordinates, the same origin stop positions
//! use — to the next stop past it, less whatever the stop's alignment reserves
//! for the runs that follow.
//!
//! The rules enforced here:
//!
//! - The grid interval defaults to 720 twips and follows `w:defaultTabStop`
//!   when it is finite and within `1..=31_680` twips.
//! - `decimal` stops measure like `start` stops: measurement reserves the full
//!   span, and a painter places the decimal point within it.
//! - `bar` stops draw a vertical rule and consume no horizontal space.
//! - Any `val` other than `clear`/`end`/`center`/`decimal`/`bar` behaves like
//!   `start`.
//! - A `clear` entry knocks out the grid line at that position as well as a
//!   declared stop; explicit stops within a hanging indent are retained; a positive
//!   left indent gains an implicit stop at the indent itself, so a tab on a
//!   hanging first line lands on the body text edge.
//! - A tab advances to the next stop *past* the pen; a stop the pen already
//!   rests on is spent, within the rounding whisker px coordinates carry.
//! - When the resolved span shrinks below a pixel — following content wider
//!   than an `end` stop's room — the tab gives up on the stop and takes plain
//!   default-grid spacing instead.
//! - Text after an `end`, `center` or `decimal` stop at or past the line's edge
//!   ends at that edge and stays on the line, as in Word, when it fits there.
//! - A `start` stop reserves nothing for what follows, so the caller checks
//!   the following word itself; `end`, `center` and `bar` stops already
//!   account for it, which [`TabAdvance::reserves_following`] reports.

use super::input::TabStopIn;

/// Default tab interval: 720 twips = 0.5in = 48px.
pub(super) const DEFAULT_TAB_INTERVAL_TWIPS: f32 = 720.0;
/// Maximum coincidence tolerance: two positions closer than
/// `min(STOP_COINCIDENCE_TWIPS, interval / 2)` count as the same stop.
const STOP_COINCIDENCE_TWIPS: f32 = 20.0;
const NEAR_EDGE_OVERSHOOT_TWIPS: f32 = 20.0;
/// A pen this close to a stop rests *on* it: an `end` stop parks the pen exactly
/// on itself, and the twips-px-twips round trip in f32 reads a whisker short.
/// The observed error is 1e-4 twips and authored stops are whole twips apart,
/// so this absorbs the noise without reaching a distinct stop.
const PEN_ON_STOP_TWIPS: f32 = 0.05;
/// The implicit grid is laid out to ten inches past the left indent.
const GRID_CEILING_SPAN_TWIPS: f32 = 14_400.0;

/// The paragraph's default tab interval (`w:defaultTabStop`), else 720 twips.
pub(super) fn default_interval_twips(declared: Option<f32>) -> f32 {
    declared
        .filter(|twips| twips.is_finite() && *twips >= 1.0 && *twips <= 31_680.0)
        .unwrap_or(DEFAULT_TAB_INTERVAL_TWIPS)
}

/// Converts 96-DPI pixels to twips.
pub(super) fn px_to_twips(px: f32) -> f32 {
    px / 96.0 * 1440.0
}

/// Converts twips to 96-DPI pixels.
pub(super) fn twips_to_px(twips: f32) -> f32 {
    twips / 1440.0 * 96.0
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum StopKind {
    Start,
    End,
    Center,
    Decimal,
    Bar,
}

fn stop_kind(val: &str) -> StopKind {
    match val {
        "end" | "right" => StopKind::End,
        "center" => StopKind::Center,
        "decimal" => StopKind::Decimal,
        "bar" => StopKind::Bar,
        // Unknown values use start alignment.
        _ => StopKind::Start,
    }
}

fn stop_coincidence_twips(interval: f32) -> f32 {
    STOP_COINCIDENCE_TWIPS.min(interval * 0.5)
}

fn same_stop_position(a: f32, b: f32, tolerance: f32) -> bool {
    (a - b).abs() < tolerance
}

/// First effective tab stop strictly past `min_pos` (in twips): declared stops
/// overlaid on the implicit `interval`-twip grid, with `clear` entries knocked
/// out. Work is bounded by `declared.len()`, independent of `interval`.
fn next_tab_stop(
    declared: &[TabStopIn],
    left_indent_twips: f32,
    interval: f32,
    min_pos: f32,
) -> Option<(f32, StopKind)> {
    let tolerance = stop_coincidence_twips(interval);
    let mut rightmost_kept = 0.0f32;
    let mut best: Option<(f32, StopKind)> = None;
    let mut indent_shadowed = false;
    let mut indent_cleared = false;

    for stop in declared {
        if stop.val == "clear" {
            if left_indent_twips > 0.0 && same_stop_position(stop.pos, left_indent_twips, tolerance)
            {
                indent_cleared = true;
            }
        } else {
            rightmost_kept = rightmost_kept.max(stop.pos);
            if left_indent_twips > 0.0 && same_stop_position(stop.pos, left_indent_twips, tolerance)
            {
                indent_shadowed = true;
            }
            if stop.pos > min_pos && best.is_none_or(|(pos, _)| stop.pos < pos) {
                best = Some((stop.pos, stop_kind(&stop.val)));
            }
        }
    }

    if left_indent_twips > 0.0
        && !indent_shadowed
        && !indent_cleared
        && left_indent_twips > min_pos
        && best.is_none_or(|(pos, _)| left_indent_twips < pos)
    {
        best = Some((left_indent_twips, StopKind::Start));
    }

    let grid_seed = if rightmost_kept > 0.0 {
        rightmost_kept.max(left_indent_twips)
    } else {
        left_indent_twips
    };
    let grid_ceiling = left_indent_twips + GRID_CEILING_SPAN_TWIPS;
    if min_pos >= grid_ceiling + interval {
        return best;
    }

    let interval_f64 = f64::from(interval);
    let first_k = (f64::from(grid_seed) / interval_f64).floor() + 1.0;
    let mut k = first_k.max((f64::from(min_pos) / interval_f64).floor());
    while (k * interval_f64) as f32 <= min_pos {
        k += 1.0;
    }

    let start_pos = (k * interval_f64) as f32;
    if start_pos - interval >= grid_ceiling || best.is_some_and(|(pos, _)| pos <= start_pos) {
        return best;
    }

    let upper_pos = best
        .map(|(pos, _)| pos)
        .unwrap_or(grid_ceiling + interval)
        .min(grid_ceiling + interval);
    let mut blockers: Vec<f32> = declared
        .iter()
        .map(|s| s.pos)
        .filter(|&p| p > start_pos - tolerance && p < upper_pos + tolerance)
        .collect();
    if left_indent_twips > 0.0
        && left_indent_twips > start_pos - tolerance
        && left_indent_twips < upper_pos + tolerance
    {
        blockers.push(left_indent_twips);
    }
    blockers.sort_by(f32::total_cmp);

    let mut idx = 0usize;
    loop {
        let grid_pos = (k * interval_f64) as f32;
        if grid_pos - interval >= grid_ceiling || best.is_some_and(|(pos, _)| pos <= grid_pos) {
            return best;
        }
        while idx < blockers.len() && blockers[idx] <= grid_pos - tolerance {
            idx += 1;
        }
        if idx < blockers.len() && blockers[idx] < grid_pos + tolerance {
            k += 1.0;
            continue;
        }
        return Some((grid_pos, StopKind::Start));
    }
}

/// Distance from `from_x_px` to the next default-grid line, a full stride
/// when already sitting exactly on one.
fn default_grid_advance(from_x_px: f32, interval: f32) -> f32 {
    if interval == DEFAULT_TAB_INTERVAL_TWIPS {
        let stride_px = twips_to_px(interval);
        let advance = stride_px - (from_x_px % stride_px);
        return if advance <= 0.0 { stride_px } else { advance };
    }

    let interval = f64::from(interval);
    let tolerance = f64::from(PEN_ON_STOP_TWIPS);
    let offset = (f64::from(from_x_px) * 15.0).rem_euclid(interval);
    let remaining = interval - offset;
    let advance = if offset <= tolerance {
        interval
    } else if remaining <= tolerance {
        interval + remaining
    } else {
        remaining
    };
    (advance / 15.0) as f32
}

/// What one tab resolved to: its advance, and whether the stop it landed on
/// already reserved room for the runs that follow.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct TabAdvance {
    pub width: f32,
    pub reserves_following: bool,
}

impl TabAdvance {
    fn start(width: f32) -> Self {
        Self {
            width,
            reserves_following: false,
        }
    }
}

/// What bounds the line a tab stands in on its far side.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum LineEdge {
    /// The paragraph's own edge.
    Paragraph,
    /// The paragraph's own edge, with a picture of the paragraph outside the
    /// line that text at the edge could run under.
    BesidePicture,
    /// A floating object, or the edge is not known.
    Narrowed,
}

pub(super) fn calculate_tab_width(
    current_x_px: f32,
    declared: &[TabStopIn],
    left_indent_twips: f32,
    following_width_px: f32,
    available_width_px: f32,
    interval_twips: f32,
) -> TabAdvance {
    calculate_line_tab_width(
        current_x_px,
        declared,
        left_indent_twips,
        following_width_px,
        available_width_px,
        LineEdge::Narrowed,
        interval_twips,
    )
}

/// Advance a tab occupies starting from `current_x_px`, in content-area
/// coordinates. `following_width_px` is the inline width of the runs after
/// the tab, which `end` and `center` stops anchor on.
pub(super) fn calculate_line_tab_width(
    current_x_px: f32,
    declared: &[TabStopIn],
    left_indent_twips: f32,
    following_width_px: f32,
    available_width_px: f32,
    line_edge: LineEdge,
    interval_twips: f32,
) -> TabAdvance {
    let interval = default_interval_twips(Some(interval_twips));
    let current_x_twips = px_to_twips(current_x_px);

    // past every stop in the grid: plain default-interval spacing
    let Some((pos, kind)) = next_tab_stop(
        declared,
        left_indent_twips,
        interval,
        current_x_twips + PEN_ON_STOP_TWIPS,
    ) else {
        return TabAdvance::start(default_grid_advance(current_x_px, interval));
    };

    let overshoot_twips = pos - px_to_twips(current_x_px + available_width_px);
    let clamped_width = available_width_px - following_width_px.max(0.0);
    let ends_at_edge = match line_edge {
        LineEdge::Paragraph => {
            matches!(kind, StopKind::End | StopKind::Center | StopKind::Decimal)
                && overshoot_twips >= -PEN_ON_STOP_TWIPS
        }
        LineEdge::BesidePicture => {
            matches!(kind, StopKind::End | StopKind::Decimal)
                && overshoot_twips > PEN_ON_STOP_TWIPS
                && overshoot_twips <= NEAR_EDGE_OVERSHOOT_TWIPS + PEN_ON_STOP_TWIPS
                && !declared
                    .iter()
                    .any(|stop| stop.pos > pos && stop.val != "clear")
        }
        LineEdge::Narrowed => false,
    };
    if ends_at_edge
        && clamped_width >= 1.0
        && available_width_px > twips_to_px(PEN_ON_STOP_TWIPS)
    {
        return TabAdvance {
            width: clamped_width,
            reserves_following: true,
        };
    }

    let mut width = twips_to_px(pos) - current_x_px;
    match kind {
        StopKind::Center => width -= following_width_px / 2.0,
        StopKind::End => width -= following_width_px,
        // decimal measures like start (see module docs)
        StopKind::Decimal | StopKind::Start => {}
        // a bar stop draws a vertical rule but consumes no horizontal space
        StopKind::Bar => {
            return TabAdvance {
                width: 0.0,
                reserves_following: true,
            };
        }
    }

    // following content wider than the span: give up on the stop and use the
    // default grid instead
    if width < 1.0
        && (interval == DEFAULT_TAB_INTERVAL_TWIPS
            || matches!(kind, StopKind::Center | StopKind::End))
    {
        return TabAdvance::start(default_grid_advance(current_x_px, interval));
    }
    if kind == StopKind::End && width > available_width_px + 1e-3 {
        let clamped = available_width_px - following_width_px;
        if clamped > 1.0 {
            return TabAdvance {
                width: clamped,
                reserves_following: true,
            };
        }
    }
    TabAdvance {
        width,
        reserves_following: matches!(kind, StopKind::End | StopKind::Center),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn clear_stop(pos: f32) -> TabStopIn {
        TabStopIn {
            pos,
            val: "clear".to_string(),
        }
    }

    #[test]
    fn default_grid_fallback_spends_a_stop_within_pen_tolerance() {
        let interval = 368.0;
        let stride = interval / 15.0;
        let end_stop = [TabStopIn {
            pos: 5600.0,
            val: "end".to_string(),
        }];
        for (grid_x, declared) in [(368.0, end_stop.as_slice()), (1104.0, &[][..])] {
            for offset in [-0.001, 0.0, 0.001, 0.5] {
                let pen = grid_x + offset;
                let advance = calculate_tab_width(pen, declared, 0.0, 20.0, 400.0, interval);
                assert!(!advance.reserves_following);
                if offset.abs() <= 0.001 {
                    assert!(advance.width >= stride, "pen {pen}: {advance:?}");
                }
                assert!((pen + advance.width - (grid_x + stride)).abs() < 0.002);
            }
        }
    }

    #[test]
    fn repeated_subpixel_tabs_keep_their_next_uncleared_stop() {
        for interval in [5.0, 10.0] {
            let declared = [clear_stop(4.0 * interval)];
            let mut pen = 0.0;
            for stop in [1.0, 2.0, 3.0, 5.0, 6.0, 7.0, 8.0] {
                pen += calculate_tab_width(pen, &declared, 0.0, 0.0, 400.0, interval).width;
                assert!((pen - twips_to_px(stop * interval)).abs() < 1e-4);
            }
        }
    }

    #[test]
    fn small_interval_clear_stop_does_not_knock_out_neighbor() {
        let declared = [clear_stop(10.0)];
        let adv = calculate_tab_width(0.0, &declared, 0.0, 0.0, 400.0, 10.0);
        assert!(
            (adv.width - twips_to_px(20.0)).abs() < 1e-4,
            "expected tab to land at 20 twips ({}px), got {}px",
            twips_to_px(20.0),
            adv.width
        );
    }

    #[test]
    fn small_interval_with_many_cleared_stops_stays_bounded() {
        let negative_clears: Vec<TabStopIn> =
            (1..=1_000).map(|i| clear_stop(-(i as f32))).collect();
        assert_eq!(
            next_tab_stop(&negative_clears, 0.0, 1.0, PEN_ON_STOP_TWIPS),
            Some((1.0, StopKind::Start))
        );

        let consecutive_clears: Vec<TabStopIn> =
            (1..=1_000).map(|i| clear_stop(i as f32)).collect();
        assert_eq!(
            next_tab_stop(&consecutive_clears, 0.0, 1.0, PEN_ON_STOP_TWIPS),
            Some((1001.0, StopKind::Start))
        );
    }
}
