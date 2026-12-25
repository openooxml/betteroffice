//! Draws a box and whisker chart: a box from the first to the third quartile, a line at the
//! median, whiskers to the furthest values within 1.5 box heights, and points beyond them.

use std::rc::Rc;

use hashbrown::HashMap;
use ooxml_drawingml::chart::{
    CHART_AXIS_COLOR, CHART_GRID_COLOR, CHART_TEXT_COLOR, ChartFill, ChartLine, ChartUserShape,
    ChartUserShapeAnchor, PlotFont, PlotOp, PlotRect, PlotSink, PlotTextAlign, plot_shapes_into,
};
use xlsx_model::{BoxPlot, BoxPlotSeries};

const TITLE_PX: f64 = 18.0;
const LABEL_PX: f64 = 12.0;
const MARGIN: f64 = 10.0;
const AXIS_WIDTH: f64 = 44.0;
const MAX_BOX_WIDTH: f64 = 90.0;
const MARKER: f64 = 6.0;
const OUTLINE: &str = "#404040";
/// More groups than a chart can show apart.
const MAX_GROUPS: usize = 500;

struct Summary {
    quartiles: [f64; 3],
    whiskers: [f64; 2],
    mean: f64,
    outliers: Vec<f64>,
}

/// `None` without a finite value.
fn summarize(values: impl Iterator<Item = f64>, exclusive: bool) -> Option<Summary> {
    let mut sorted: Vec<f64> = values.filter(|value| value.is_finite()).collect();
    sorted.sort_by(f64::total_cmp);
    let last = sorted.len().checked_sub(1)?;
    let quartile = |part: f64| {
        let position = if exclusive {
            part * (sorted.len() + 1) as f64 - 1.0
        } else {
            part * last as f64
        }
        .clamp(0.0, last as f64);
        let below = position.floor() as usize;
        let above = (below + 1).min(last);
        sorted[below] + (sorted[above] - sorted[below]) * (position - below as f64)
    };
    let quartiles = [quartile(0.25), quartile(0.5), quartile(0.75)];
    let reach = (quartiles[2] - quartiles[0]) * 1.5;
    let within = |value: &f64| (quartiles[0] - reach..=quartiles[2] + reach).contains(value);
    Some(Summary {
        quartiles,
        whiskers: [
            sorted
                .iter()
                .copied()
                .find(within)
                .map_or(quartiles[0], |value| value.min(quartiles[0])),
            sorted
                .iter()
                .copied()
                .rfind(within)
                .map_or(quartiles[2], |value| value.max(quartiles[2])),
        ],
        mean: sorted.iter().sum::<f64>() / sorted.len() as f64,
        outliers: sorted
            .iter()
            .copied()
            .filter(|value| !within(value))
            .collect(),
    })
}

struct Axis {
    from: f64,
    to: f64,
    step: f64,
    decimals: usize,
}

/// Round steps around `low` to `high`, from zero unless the values sit far from it.
fn axis(low: f64, high: f64) -> Option<Axis> {
    let low = if low > 0.0 && low <= high * 5.0 / 6.0 {
        0.0
    } else {
        low
    };
    let high = if high < 0.0 && high >= low * 5.0 / 6.0 {
        0.0
    } else {
        high
    };
    let span = if high > low { high - low } else { 1.0 };
    if !span.is_finite() {
        return None;
    }
    let target = span / 6.0;
    let (mut unit, mut decimals) = (1.0, 0);
    while unit * 10.0 <= target {
        unit *= 10.0;
    }
    while unit > target {
        unit /= 10.0;
        decimals += 1;
    }
    let step = [1.0, 2.0, 5.0, 10.0]
        .into_iter()
        .map(|factor| factor * unit)
        .find(|step| *step >= target)?;
    let axis = Axis {
        from: (low / step).floor() * step,
        to: ((high / step).floor() + 1.0) * step,
        step,
        decimals: decimals.min(12),
    };
    ((axis.to - axis.from).is_finite() && axis.to > axis.from && axis.from + step > axis.from)
        .then_some(axis)
}

fn font(size_px: f64) -> PlotFont {
    PlotFont {
        weight: 400,
        size_px,
        family: "Calibri".to_owned(),
        italic: false,
        letter_spacing_px: 0.0,
    }
}

fn text(
    text: &str,
    x: f64,
    baseline_y: f64,
    width: f64,
    size: f64,
    align: PlotTextAlign,
) -> PlotOp {
    PlotOp::Text {
        text: text.to_owned(),
        x,
        baseline_y,
        width,
        font: font(size),
        color: CHART_TEXT_COLOR.to_owned(),
        align,
        rotation_deg: 0.0,
    }
}

fn line(from: (f64, f64), to: (f64, f64), color: &str) -> PlotOp {
    PlotOp::Line {
        x1: from.0,
        y1: from.1,
        x2: to.0,
        y2: to.1,
        color: color.to_owned(),
        width: 1.0,
    }
}

fn outlined<S: PlotSink>(sink: &mut S, rect: PlotRect, preset: &str, fill: &str, stroke: &str) {
    let shape = ChartUserShape {
        geometry: Some(preset.to_owned()),
        fill: Some(ChartFill::Solid {
            color: fill.to_owned(),
        }),
        line: Some(ChartLine {
            none: false,
            color: Some(stroke.to_owned()),
            width_emu: Some(9_525.0),
        }),
        ..ChartUserShape::at(ChartUserShapeAnchor::Relative {
            x: 0.0,
            y: 0.0,
            to_x: 1.0,
            to_y: 1.0,
        })
    };
    plot_shapes_into(&[shape], rect, sink);
}

/// The categories of `plot` in the order they appear, and the slot of each.
fn groups(plot: &BoxPlot) -> (Vec<&str>, HashMap<&str, usize>) {
    let mut groups: Vec<&str> = Vec::new();
    let mut slots = HashMap::new();
    for category in plot.series.iter().flat_map(|series| &series.categories) {
        if !slots.contains_key(category.as_str()) {
            if groups.len() == MAX_GROUPS {
                break;
            }
            slots.insert(category.as_str(), groups.len());
            groups.push(category);
        }
    }
    (groups, slots)
}

/// The summary of `series` in each of `count` slots. Values without categories are in every slot.
fn summaries(
    series: &BoxPlotSeries,
    slots: &HashMap<&str, usize>,
    count: usize,
) -> Vec<Option<Rc<Summary>>> {
    if slots.is_empty() || series.categories.is_empty() {
        let shared = summarize(series.values.iter().copied(), series.exclusive).map(Rc::new);
        return vec![shared; count];
    }
    let mut values = vec![Vec::new(); count];
    for (value, category) in series.values.iter().zip(&series.categories) {
        if let Some(slot) = slots.get(category.as_str()) {
            values[*slot].push(*value);
        }
    }
    values
        .into_iter()
        .map(|values| summarize(values.into_iter(), series.exclusive).map(Rc::new))
        .collect()
}

pub(crate) fn plot_box_plot<S: PlotSink>(plot: &BoxPlot, rect: PlotRect, sink: &mut S) {
    outlined(sink, rect, "rect", "#FFFFFF", CHART_GRID_COLOR);
    let mut top = rect.y + MARGIN;
    if let Some(title) = &plot.title {
        sink.push_op(text(
            title,
            rect.x,
            top + TITLE_PX,
            rect.w,
            TITLE_PX,
            PlotTextAlign::Center,
        ));
        top += TITLE_PX * 1.6;
    }
    let area = PlotRect {
        x: rect.x + AXIS_WIDTH,
        y: top,
        w: rect.w - AXIS_WIDTH - MARGIN,
        h: rect.y + rect.h - top - LABEL_PX - 2.0 * MARGIN,
    };
    let (names, by_name) = groups(plot);
    let slots: Vec<Option<&str>> = if names.is_empty() {
        vec![None]
    } else {
        names.into_iter().map(Some).collect()
    };
    let boxes: Vec<(usize, usize, &BoxPlotSeries, Rc<Summary>)> = plot
        .series
        .iter()
        .enumerate()
        .flat_map(|(index, series)| {
            summaries(series, &by_name, slots.len())
                .into_iter()
                .enumerate()
                .filter_map(move |(slot, summary)| Some((slot, index, series, summary?)))
        })
        .collect();
    // The slots of a series share one summary when it has no categories.
    let distinct = || {
        let mut last = None;
        boxes.iter().filter(move |(_, _, _, summary)| {
            let summary = Rc::as_ptr(summary);
            last.replace(summary) != Some(summary)
        })
    };
    let extent = |start: f64, pick: fn(f64, f64) -> f64| {
        distinct()
            .flat_map(|(_, _, series, summary)| {
                summary
                    .whiskers
                    .iter()
                    .chain(summary.outliers.iter().filter(|_| series.outliers))
            })
            .copied()
            .fold(start, pick)
    };
    let (low, high) = (
        extent(f64::INFINITY, f64::min),
        extent(f64::NEG_INFINITY, f64::max),
    );
    if area.w <= 0.0 || area.h <= 0.0 || boxes.is_empty() {
        return;
    }
    let Some(axis) = axis(low, high) else {
        return;
    };
    let y = |value: f64| area.y + area.h * (axis.to - value) / (axis.to - axis.from);

    let mut tick = 0.0;
    loop {
        let value = axis.from + tick * axis.step;
        if value > axis.to + axis.step / 2.0 {
            break;
        }
        let at = y(value);
        sink.push_op(line((area.x, at), (area.x + area.w, at), CHART_GRID_COLOR));
        sink.push_end_aligned_text(text(
            &format!("{value:.*}", axis.decimals),
            rect.x,
            at + LABEL_PX / 3.0,
            AXIS_WIDTH - 6.0,
            LABEL_PX,
            PlotTextAlign::Start,
        ));
        tick += 1.0;
    }
    let bottom = area.y + area.h;
    sink.push_op(line(
        (area.x, bottom),
        (area.x + area.w, bottom),
        CHART_AXIS_COLOR,
    ));

    let slot_width = area.w / slots.len() as f64;
    let lane = slot_width / (plot.series.len() as f64 + 0.5);
    let lane_x = |slot: usize, index: usize| {
        area.x + slot_width * slot as f64 + lane * (index as f64 + 0.25)
    };
    let label_y = bottom + LABEL_PX * 1.4;
    for (slot, group) in slots.iter().enumerate() {
        match group {
            Some(group) => {
                let x = area.x + slot_width * slot as f64;
                sink.push_op(text(
                    group,
                    x,
                    label_y,
                    slot_width,
                    LABEL_PX,
                    PlotTextAlign::Center,
                ));
            }
            None => {
                for (index, series) in plot.series.iter().enumerate() {
                    let Some(name) = &series.name else {
                        continue;
                    };
                    let x = lane_x(slot, index);
                    sink.push_op(text(
                        name,
                        x,
                        label_y,
                        lane,
                        LABEL_PX,
                        PlotTextAlign::Center,
                    ));
                }
            }
        }
    }

    for (slot, index, series, summary) in &boxes {
        if !sink.accepts_more() {
            return;
        }
        let center = lane_x(*slot, *index) + lane / 2.0;
        let half = (lane * 0.4).min(MAX_BOX_WIDTH / 2.0);
        let [first, median, third] = summary.quartiles.map(y);
        for (from, to) in [(first, summary.whiskers[0]), (third, summary.whiskers[1])] {
            let to = y(to);
            sink.push_op(line((center, from), (center, to), OUTLINE));
            sink.push_op(line(
                (center - half / 2.0, to),
                (center + half / 2.0, to),
                OUTLINE,
            ));
        }
        let body = PlotRect {
            x: center - half,
            y: third,
            w: half * 2.0,
            h: (first - third).max(1.0),
        };
        outlined(sink, body, "rect", &series.color, OUTLINE);
        sink.push_op(line(
            (center - half, median),
            (center + half, median),
            OUTLINE,
        ));
        if series.mean_marker {
            let (at, arm) = (y(summary.mean), MARKER / 2.0);
            for side in [-arm, arm] {
                sink.push_op(line(
                    (center - arm, at - side),
                    (center + arm, at + side),
                    OUTLINE,
                ));
            }
        }
        for outlier in summary.outliers.iter().filter(|_| series.outliers) {
            let point = PlotRect {
                x: center - MARKER / 2.0,
                y: y(*outlier) - MARKER / 2.0,
                w: MARKER,
                h: MARKER,
            };
            outlined(sink, point, "ellipse", &series.color, OUTLINE);
            if !sink.accepts_more() {
                return;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn quartiles_follow_the_method_and_far_values_are_outliers() {
        let values = [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 40.0, f64::NAN];
        let exclusive = summarize(values.into_iter(), true).unwrap();
        assert_eq!(exclusive.quartiles, [2.25, 4.5, 6.75]);
        assert_eq!(exclusive.whiskers, [1.0, 7.0]);
        assert_eq!(exclusive.outliers, [40.0]);
        assert_eq!(exclusive.mean, 8.5);
        let inclusive = summarize(values.into_iter(), false).unwrap();
        assert_eq!(inclusive.quartiles, [2.75, 4.5, 6.25]);
        assert!(summarize([f64::NAN].into_iter(), true).is_none());
    }

    #[test]
    fn the_axis_has_round_steps_and_keeps_zero_near() {
        let near = axis(3.0, 47.0).unwrap();
        assert_eq!((near.from, near.to, near.step), (0.0, 50.0, 10.0));
        let far = axis(95.0, 100.0).unwrap();
        assert_eq!((far.from, far.to, far.step), (95.0, 101.0, 1.0));
        let small = axis(0.0, 0.03).unwrap();
        assert_eq!(small.decimals, 3);
        assert!(axis(f64::INFINITY, f64::NEG_INFINITY).is_none());
        assert!(axis(-1e308, 1e308).is_none());
        assert!(axis(4.0, 4.0).is_some());
    }

    #[test]
    fn a_series_without_categories_is_summarized_once_for_every_group() {
        let series = BoxPlotSeries {
            values: vec![1.0, 2.0, 3.0, 400.0],
            ..BoxPlotSeries::default()
        };
        let slots = HashMap::from([("a", 0), ("b", 1), ("c", 2)]);
        let shared: Vec<_> = summaries(&series, &slots, 3)
            .into_iter()
            .map(Option::unwrap)
            .collect();
        assert_eq!(shared.len(), 3);
        assert!(shared.iter().all(|one| Rc::ptr_eq(one, &shared[0])));
    }

    #[test]
    fn a_box_is_drawn_for_each_group_of_each_series() {
        struct Ops(Vec<PlotOp>);
        impl PlotSink for Ops {
            fn push_op(&mut self, op: PlotOp) -> bool {
                self.0.push(op);
                true
            }
        }
        let series = |color: &str| BoxPlotSeries {
            values: vec![1.0, 2.0, 3.0, 11.0, 12.0, 13.0],
            categories: ["a", "a", "a", "b", "b", "b"].map(String::from).into(),
            color: color.into(),
            ..BoxPlotSeries::default()
        };
        let plot = BoxPlot {
            title: Some("T".into()),
            series: vec![series("#111111"), series("#222222")],
        };
        let mut ops = Ops(Vec::new());
        let rect = PlotRect {
            x: 0.0,
            y: 0.0,
            w: 400.0,
            h: 300.0,
        };
        plot_box_plot(&plot, rect, &mut ops);
        for color in ["#111111", "#222222"] {
            let boxes = ops
                .0
                .iter()
                .filter(|op| matches!(op, PlotOp::Path { fill, .. } if fill == color))
                .count();
            assert_eq!(boxes, 2);
        }
        let labels = ops
            .0
            .iter()
            .filter(|op| matches!(op, PlotOp::Text { text, .. } if text == "a" || text == "b"))
            .count();
        assert_eq!(labels, 2);
    }
}
