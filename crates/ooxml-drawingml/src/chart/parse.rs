//! `c:chartSpace` parsing, generic over the host's XML element type.

use std::collections::HashSet;

mod user_shapes;

pub use user_shapes::{parse_anchored_shapes, parse_chart_user_shapes, parse_shape_label};

use super::geometry::{CHART_BACKGROUND_COLOR, EMU_PER_PIXEL, NO_FILL};
use super::model::{
    ChartAxes, ChartAxis, ChartDataLabels, ChartDisplayBlanksAs, ChartFill, ChartLabelRun,
    ChartLegend, ChartLine, ChartManualLayout, ChartMarker, ChartPlotGroup, ChartPoint,
    ChartPointLabel, ChartSeries, ChartSpace, ChartTextProperties,
};
use crate::{ColorTransform, ColorValue, resolve_color_value_alpha};

pub const DEFAULT_SERIES_COLORS: [&str; 8] = [
    "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E",
];
/// What Office titles a chart whose `c:title` holds no text and names no series.
const DEFAULT_CHART_TITLE: &str = "Chart Title";
const MAX_DEEP_DEPTH: usize = 64;
const MAX_POINTS: usize = 100_000;
const MAX_PLOT_GROUPS: usize = 64;
/// Office's `c:rotX` of a 3-D pie that sets none.
const DEFAULT_PIE_TILT: f64 = 15.0;
const MAX_AXES: usize = 128;
/// Chart-wide, so per-vector limits cannot multiply into an unbounded parse.
const MAX_CHART_SERIES: usize = 1_024;
/// Charged per cache point read. A scatter's X cache also labels its
/// categories, and the legacy flat series clone every plot group's categories
/// and values, so a chart retains at most three times this many slots.
const MAX_CHART_POINTS: usize = 200_000;
const MAX_AXIS_IDS: usize = 16;
/// Per-series `c:dLbl` overrides, charged against the chart-wide point budget.
const MAX_POINT_LABELS: usize = 4_096;
/// `a:defRPr/@spc` in hundredths of a point, matching the shape text path.
const MAX_TEXT_SPACING_HUNDREDTHS: f64 = 400_000.0;

/// What one `c:chartSpace` may still allocate, shared across its plot groups.
struct Budget {
    series: usize,
    points: usize,
    omitted_series: usize,
    omitted_points: usize,
    /// Whether a limit left cached points unread since this was last cleared.
    cut: bool,
    /// Whether what Office adds to a chart by itself stays out.
    stated_only: bool,
}

impl Budget {
    fn new() -> Self {
        Self {
            series: MAX_CHART_SERIES,
            points: MAX_CHART_POINTS,
            omitted_series: 0,
            omitted_points: 0,
            cut: false,
            stated_only: false,
        }
    }

    fn series_cap(&self) -> usize {
        self.series
    }

    fn spend_series(&mut self, used: usize) {
        self.series = self.series.saturating_sub(used);
    }

    fn point_cap(&self, requested: usize) -> usize {
        requested.min(self.points)
    }

    fn spend_points(&mut self, used: usize) {
        self.points = self.points.saturating_sub(used);
    }
}

/// Read-only XML access [`parse_chart_space`] needs. Hosts implement it for
/// their own element type, or for an adapter carrying host context such as a
/// theme, so the chart parser stays format-agnostic.
pub trait ChartXml: Sized {
    /// The local name, namespace prefix stripped: `ser` for a `<c:ser>`.
    fn local_name(&self) -> &str;
    /// The `prefix:name` attribute when `prefix` is given, falling back to the
    /// unqualified `name`; `None` looks up `name` alone.
    fn attribute(&self, prefix: Option<&str>, name: &str) -> Option<&str>;
    /// Direct child elements in document order. Text nodes never appear.
    fn child_elements(&self) -> impl Iterator<Item = &Self>;
    /// Every descendant text and CDATA node, concatenated in document order.
    fn descendant_text(&self) -> String;
    /// `#RRGGBB` for an `a:solidFill` element, resolved through the host's own
    /// theme and color modifiers.
    fn solid_fill_hex(&self) -> Option<String>;
    /// Whether [`Self::solid_fill_hex`] resolves theme colours through the document's own theme.
    fn knows_theme(&self) -> bool {
        true
    }
    /// `#RRGGBB` for a theme slot such as `accent1`. `None` where the host has
    /// no theme, which falls the series palette back to Office's defaults.
    fn theme_color_hex(&self, _slot: &str) -> Option<String> {
        None
    }
    /// The equation an `a14:m` element holds, laid out at `size_pt`. `None`
    /// where the host lays out no equations.
    fn formula(&self, _size_pt: f64) -> Option<super::ShapeFormula> {
        None
    }
}

/// Parse a `c:chartSpace` root. `None` when it carries no recognized plot.
pub fn parse_chart_space<E: ChartXml>(chart_space: &E) -> Option<ChartSpace> {
    read_chart_space(chart_space, Budget::new())
}

/// [`parse_chart_space`] without the title Office makes up and without the points of x values
/// that are text. A shared Word document holds the chart as it was read, so two versions have
/// to read the same from one part.
#[doc(hidden)]
pub fn parse_stated_chart_space<E: ChartXml>(chart_space: &E) -> Option<ChartSpace> {
    let budget = Budget {
        stated_only: true,
        ..Budget::new()
    };
    read_chart_space(chart_space, budget)
}

fn read_chart_space<E: ChartXml>(chart_space: &E, mut budget: Budget) -> Option<ChartSpace> {
    let plot_area = first_deep(chart_space, "plotArea", 0)?;
    let mut plots = plot_area
        .child_elements()
        .filter(|child| plot_type_for(*child).is_some());
    let chart_elements = plots.by_ref().take(MAX_PLOT_GROUPS).collect::<Vec<_>>();
    if chart_elements.is_empty() {
        return None;
    }
    let plot_layout = parse_plot_layout(plot_area);
    let budget = &mut budget;
    for chart in plots {
        for series in children(chart, "ser") {
            budget.omit_series(series);
        }
    }
    let mut plot_groups = chart_elements
        .iter()
        .map(|chart| {
            let mut group = parse_plot_group(*chart, budget);
            if chart.local_name() == "pie3DChart" {
                let view = |angle: &str| {
                    let view = child(child(chart_space, "chart")?, "view3D")?;
                    parse_number(val_attr(child(view, angle)))
                };
                group.pie_tilt = Some(view("rotX").unwrap_or(DEFAULT_PIE_TILT));
                group.first_slice_angle = view("rotY");
            }
            group
        })
        .collect::<Vec<_>>();
    // Colours come last, from what the data left of the budget, so varying
    // them can never cost a later group its values.
    for (chart, group) in chart_elements.iter().zip(&mut plot_groups) {
        if !paints_points(*chart) {
            continue;
        }
        for (element, series) in children(*chart, "ser").zip(&mut group.series) {
            if explicit_fill(*chart, element).is_none() {
                vary_point_colors(*chart, series, budget);
            }
        }
    }
    // a 3-D area chart stands at zero there as at a blank
    if shows_not_available_as_blank(chart_space) || child(plot_area, "area3DChart").is_some() {
        for series in plot_groups.iter_mut().flat_map(|group| &mut group.series) {
            series.not_available_indices.clear();
        }
    }
    let first_type = plot_groups[0].chart_type.as_deref();
    let chart_type = match first_type {
        Some("bar" | "column" | "line" | "pie" | "doughnut") => first_type.unwrap().to_owned(),
        Some("ofPie") => "pie".to_owned(),
        _ => "line".to_owned(),
    };
    // Pinned normalization: legacy series deliberately discard every detailed
    // field except name/categories/values/color.
    let series = plot_groups
        .iter()
        .flat_map(|group| group.series.iter())
        .map(|series| ChartSeries {
            name: series.name.clone(),
            categories: series.categories.clone(),
            values: series.values.clone(),
            color: series.color.clone(),
            index: None,
            order: None,
            category_formula: None,
            value_formula: None,
            value_format: None,
            axis_ids: None,
            points: None,
            grouping: None,
            marker: None,
            smooth: None,
            x_values: None,
            bubble_sizes: None,
            not_available_indices: Vec::new(),
            error_indices: Vec::new(),
            data_labels: None,
            line: None,
        })
        .collect::<Vec<_>>();
    let axis_list = plot_area
        .child_elements()
        .filter(|child| matches!(child.local_name(), "catAx" | "dateAx" | "valAx" | "serAx"))
        .take(MAX_AXES)
        .map(|element| {
            let mut axis = parse_axis(element);
            if let Some(code) = linked_value_format(element, &axis, &plot_groups) {
                axis.number_format = Some(code);
            }
            axis
        })
        .collect::<Vec<_>>();
    let axes = parse_axes(plot_area, series.first());
    let title = outside_plot_area(chart_space, "title", 0);
    let text = parse_text_properties(child(chart_space, "txPr"));
    Some(ChartSpace {
        chart_type,
        title: text_from_rich_text(title).or_else(|| {
            automatic_title(chart_space, title, &plot_groups).filter(|_| !budget.stated_only)
        }),
        legend: parse_legend(chart_space),
        series,
        axes,
        plot_groups,
        axis_list: (!axis_list.is_empty()).then_some(axis_list),
        title_text: title.and_then(|title| {
            let mut style = parse_title_text(title).unwrap_or_default();
            style.size_pt = style
                .size_pt
                .or_else(|| plain_title_size(title, text.as_ref()));
            (!style.is_empty()).then_some(style)
        }),
        text,
        fill: parse_fill(child(chart_space, "spPr")),
        plot_layout,
        user_shapes: Vec::new(),
        display_blanks_as: parse_display_blanks_as(chart_space, plot_area),
        omitted_series: budget.omitted_series,
        omitted_points: budget.omitted_points,
    })
}

/// The first `local` in document order outside every `plotArea`: axis titles
/// live in the plot area and never name the chart.
fn outside_plot_area<'a, E: ChartXml>(element: &'a E, local: &str, depth: usize) -> Option<&'a E> {
    if depth > MAX_DEEP_DEPTH {
        return None;
    }
    match element.local_name() {
        "plotArea" => None,
        name if name == local => Some(element),
        _ => element
            .child_elements()
            .find_map(|node| outside_plot_area(node, local, depth + 1)),
    }
}

/// The title Office writes for a `c:title` without text: the name of the only
/// series, or a placeholder where that series has no name or several share the
/// chart. Without a `c:title`, `c:autoTitleDeleted` set to false still shows the
/// name of the only series.
fn automatic_title<E: ChartXml>(
    chart_space: &E,
    title: Option<&E>,
    groups: &[ChartPlotGroup],
) -> Option<String> {
    match title {
        Some(title) if child(title, "tx").is_some() => return None,
        Some(_) => {}
        None => {
            let kept = outside_plot_area(chart_space, "autoTitleDeleted", 0)
                .is_some_and(|flag| matches!(val_attr(Some(flag)), Some("0" | "false")));
            if !kept {
                return None;
            }
        }
    }
    let name = match groups {
        [group] => match (group.chart_type.as_deref(), group.series.as_slice()) {
            (_, [series]) | (Some("pie" | "ofPie"), [series, ..]) => {
                if series.name.is_none() && names_a_blank_cell(chart_space) {
                    return None;
                }
                series.name.clone()
            }
            _ => None,
        },
        _ => None,
    };
    name.or_else(|| title.map(|_| DEFAULT_CHART_TITLE.to_owned()))
}

/// Whether the first series takes its name from a cell. Office shows no title where that
/// cell is blank.
fn names_a_blank_cell<E: ChartXml>(chart_space: &E) -> bool {
    first_deep(chart_space, "ser", 0)
        .and_then(|series| child(series, "tx"))
        .is_some_and(|name| child(name, "strRef").is_some())
}

/// The size of a typed title that has none and no paragraph defaults: that of the chart's
/// text, where Office makes every other title larger.
fn plain_title_size<E: ChartXml>(title: &E, text: Option<&ChartTextProperties>) -> Option<f64> {
    let rich = first_deep(title, "rich", 0)?;
    let plain = first_deep(rich, "defRPr", 0).is_none() && child(title, "txPr").is_none();
    text.filter(|_| plain)?.size_pt
}

/// `c:plotArea/c:layout/c:manualLayout`, read only when it places the inner
/// plot from the frame edges — the mode PowerPoint writes and the one this
/// layout can honour without re-deriving the axis gutters.
fn parse_plot_layout<E: ChartXml>(plot_area: &E) -> Option<ChartManualLayout> {
    let manual = child(child(plot_area, "layout")?, "manualLayout")?;
    if val_attr(child(manual, "layoutTarget")) != Some("inner") {
        return None;
    }
    for mode in ["xMode", "yMode"] {
        if val_attr(child(manual, mode)) != Some("edge") {
            return None;
        }
    }
    let read = |name: &str| {
        val_attr(child(manual, name))
            .and_then(|value| value.parse::<f64>().ok())
            .filter(|value| value.is_finite())
    };
    let (x, y, w, h) = (read("x")?, read("y")?, read("w")?, read("h")?);
    (w > 0.0 && h > 0.0 && (0.0..=1.0).contains(&x) && (0.0..=1.0).contains(&y))
        .then_some(ChartManualLayout { x, y, w, h })
}

fn child<'a, E: ChartXml>(parent: &'a E, local: &str) -> Option<&'a E> {
    parent
        .child_elements()
        .find(|node| node.local_name() == local)
}

fn children<'a, E: ChartXml>(parent: &'a E, local: &'a str) -> impl Iterator<Item = &'a E> {
    parent
        .child_elements()
        .filter(move |node| node.local_name() == local)
}

fn first_deep<'a, E: ChartXml>(root: &'a E, local: &str, depth: usize) -> Option<&'a E> {
    if depth > MAX_DEEP_DEPTH {
        return None;
    }
    if root.local_name() == local {
        return Some(root);
    }
    root.child_elements()
        .find_map(|node| first_deep(node, local, depth + 1))
}

fn all_deep<'a, E: ChartXml>(root: &'a E, local: &str, depth: usize, output: &mut Vec<&'a E>) {
    if depth > MAX_DEEP_DEPTH || output.len() >= MAX_POINTS {
        return;
    }
    if root.local_name() == local {
        output.push(root);
    }
    for node in root.child_elements() {
        all_deep(node, local, depth + 1, output);
        if output.len() >= MAX_POINTS {
            break;
        }
    }
}

fn val_attr<E: ChartXml>(element: Option<&E>) -> Option<&str> {
    let element = element?;
    element
        .attribute(None, "val")
        .or_else(|| element.attribute(Some("c"), "val"))
}

fn text_from_rich_text<E: ChartXml>(parent: Option<&E>) -> Option<String> {
    let parent = parent?;
    if let Some(rich) = first_deep(parent, "rich", 0) {
        let mut elements = Vec::new();
        all_deep(rich, "t", 0, &mut elements);
        let text = elements
            .into_iter()
            .map(E::descendant_text)
            .collect::<String>();
        let trimmed = text.trim();
        if !trimmed.is_empty() {
            return Some(trimmed.to_owned());
        }
    }
    let text = first_deep(parent, "v", 0)
        .map(|value| decode_xstring(&value.descendant_text()))
        .unwrap_or_default();
    nonempty_trimmed(&text)
}

/// `c:tx` as the runs it is made of, once it holds an `a:fld`: PowerPoint
/// recomputes a field from the point it labels and only caches the text it
/// last drew, so `[VALUE]` in the file is a stale snapshot, not the label.
fn label_runs<E: ChartXml>(parent: Option<&E>) -> Option<Vec<ChartLabelRun>> {
    let rich = first_deep(parent?, "rich", 0)?;
    let mut runs = Vec::new();
    let mut fields = false;
    for paragraph in children(rich, "p") {
        if !runs.is_empty() {
            runs.push(ChartLabelRun::Text("\n".to_owned()));
        }
        for node in paragraph.child_elements() {
            match node.local_name() {
                "fld" => {
                    fields = true;
                    runs.push(ChartLabelRun::Field(
                        node.attribute(None, "type").unwrap_or_default().to_owned(),
                    ));
                }
                "r" => runs.push(ChartLabelRun::Text(node.descendant_text())),
                _ => {}
            }
        }
    }
    fields.then_some(runs)
}

fn parse_number(raw: Option<&str>) -> Option<f64> {
    let value = raw?.trim();
    if value.is_empty() {
        return None;
    }
    let parsed = if let Some(hex) = value
        .strip_prefix("0x")
        .or_else(|| value.strip_prefix("0X"))
    {
        u64::from_str_radix(hex, 16).ok().map(|value| value as f64)
    } else if let Some(binary) = value
        .strip_prefix("0b")
        .or_else(|| value.strip_prefix("0B"))
    {
        u64::from_str_radix(binary, 2)
            .ok()
            .map(|value| value as f64)
    } else if let Some(octal) = value
        .strip_prefix("0o")
        .or_else(|| value.strip_prefix("0O"))
    {
        u64::from_str_radix(octal, 8).ok().map(|value| value as f64)
    } else {
        value.parse::<f64>().ok()
    }?;
    parsed.is_finite().then_some(parsed)
}

/// A schema `xsd:unsignedInt` index: decimal digits in `u32` range. Signed,
/// fractional, exponent and radix-prefixed forms are not indexes, so they never
/// reach a host's `as usize`.
fn parse_index(raw: Option<&str>) -> Option<f64> {
    let value = raw?.trim();
    if value.is_empty() || !value.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    value.parse::<u32>().ok().map(f64::from)
}

/// Places cache points at their `c:pt/@idx`. A cache is sparse — the sheet's
/// empty cells simply have no `c:pt` — so reading them in document order slid
/// every later category up against the wrong value. The cache spans no more
/// than its `c:ptCount`, and every gap slot is charged like a point, so an
/// outlying index cannot allocate past the chart's budget.
fn place_points<E: ChartXml, T: Clone>(
    cache: &E,
    entries: Vec<(usize, T)>,
    blank: &T,
    budget: &mut Budget,
) -> Vec<T> {
    let declared = parse_index(val_attr(child(cache, "ptCount"))).map(|count| count as usize);
    let Some(last) = entries
        .iter()
        .map(|(index, _)| *index)
        .filter(|index| declared.is_none_or(|count| *index < count))
        .max()
    else {
        return Vec::new();
    };
    let length = last
        .saturating_add(1)
        .min(entries.len() + budget.point_cap(MAX_POINTS))
        .min(MAX_POINTS);
    budget.cut |= length <= last;
    budget.spend_points(length.saturating_sub(entries.len()));
    let mut placed = vec![blank.clone(); length];
    for (index, value) in entries {
        if let Some(slot) = placed.get_mut(index) {
            *slot = value;
        }
    }
    placed
}

/// `c:pt/@idx`, falling back to the point's position when the deck omits it.
fn point_index_attr<E: ChartXml>(point: &E, position: usize) -> usize {
    point
        .attribute(None, "idx")
        .and_then(|value| value.trim().parse::<usize>().ok())
        .unwrap_or(position)
}

/// Reads at most the remaining point budget from `elements`, charging every
/// child it examines so malformed ones cost as much as parsed ones.
fn take_points<'a, E: ChartXml + 'a, T>(
    mut elements: impl Iterator<Item = &'a E>,
    budget: &mut Budget,
    mut parse: impl FnMut(&'a E) -> Option<T>,
) -> Vec<T> {
    let mut examined = 0;
    let values = elements
        .by_ref()
        .take(budget.point_cap(MAX_POINTS))
        .filter_map(|element| {
            examined += 1;
            parse(element)
        })
        .collect::<Vec<_>>();
    budget.spend_points(examined);
    budget.cut |= elements.next().is_some();
    values
}

fn string_cache<E: ChartXml>(parent: &E) -> Option<&E> {
    first_deep(parent, "strCache", 0)
        .or_else(|| first_deep(parent, "multiLvlStrCache", 0))
        .or_else(|| first_deep(parent, "numCache", 0))
        .or_else(|| first_deep(parent, "strLit", 0))
        .or_else(|| first_deep(parent, "numLit", 0))
}

fn has_text_cache<E: ChartXml>(parent: &E) -> bool {
    string_cache(parent).is_some_and(|cache| !matches!(cache.local_name(), "numCache" | "numLit"))
}

fn cache_points<E: ChartXml>(cache: &E) -> &E {
    // A multi-level cache keeps its points in `c:lvl`, innermost level first.
    if cache.local_name() == "multiLvlStrCache" {
        child(cache, "lvl")
            .filter(|level| child(*level, "pt").is_some())
            .unwrap_or(cache)
    } else {
        cache
    }
}

fn parse_string_cache<E: ChartXml>(parent: Option<&E>, budget: &mut Budget) -> Vec<String> {
    let Some(cache) = parent.and_then(string_cache) else {
        return Vec::new();
    };
    let points = cache_points(cache);
    let mut next = 0;
    let entries = take_points(children(points, "pt"), budget, |point| {
        let text = child(point, "v")
            .map(|value| decode_xstring(&value.descendant_text()))
            .unwrap_or_default()
            .trim()
            .to_owned();
        let index = point_index_attr(point, next);
        next = index.saturating_add(1);
        Some((index, text))
    });
    place_points(cache, entries, &String::new(), budget)
}

fn parse_num_cache<E: ChartXml>(parent: Option<&E>, budget: &mut Budget) -> Vec<f64> {
    parse_values(parent, budget).numbers
}

/// What a cache of numbers holds. The positions are ascending.
#[derive(Default)]
struct CachedValues {
    numbers: Vec<f64>,
    not_available: Vec<usize>,
    errors: Vec<usize>,
}

fn parse_values<E: ChartXml>(parent: Option<&E>, budget: &mut Budget) -> CachedValues {
    let mut values = CachedValues::default();
    let Some(cache) = parent.and_then(|parent| {
        first_deep(parent, "numCache", 0).or_else(|| first_deep(parent, "numLit", 0))
    }) else {
        return values;
    };
    let mut next = 0;
    let entries = take_points(children(cache, "pt"), budget, |point| {
        let text = decode_xstring(&child(point, "v")?.descendant_text());
        let index = point_index_attr(point, next);
        let text = text.trim();
        let number = parse_number(Some(text));
        if number.is_some() || text == "#N/A" {
            next = index.saturating_add(1);
        }
        match (number, text) {
            (Some(_), _) | (None, "") => {}
            (None, "#N/A") => values.not_available.push(index),
            (None, _) => values.errors.push(index),
        }
        Some((index, number?))
    });
    for positions in [&mut values.not_available, &mut values.errors] {
        positions.sort_unstable();
        positions.dedup();
    }
    values.numbers = place_points(cache, entries, &f64::NAN, budget);
    values
}

/// `c:dispBlanksAs`, whose `val` defaults to zero. A 3-D area chart supports
/// nothing else.
fn parse_display_blanks_as<E: ChartXml>(
    chart_space: &E,
    plot_area: &E,
) -> Option<ChartDisplayBlanksAs> {
    let element = child(child(chart_space, "chart")?, "dispBlanksAs")?;
    if child(plot_area, "area3DChart").is_some() {
        return None;
    }
    match val_attr(Some(element)) {
        Some("gap") => Some(ChartDisplayBlanksAs::Gap),
        Some("span") => Some(ChartDisplayBlanksAs::Span),
        _ => Some(ChartDisplayBlanksAs::Zero),
    }
}

/// `c16r3:dispNaAsBlank`: whether the chart shows `#N/A` as an empty cell.
fn shows_not_available_as_blank<E: ChartXml>(chart_space: &E) -> bool {
    child(chart_space, "chart")
        .and_then(|chart| child(chart, "extLst"))
        .and_then(|extensions| first_deep(extensions, "dispNaAsBlank", 0))
        // `CT_Boolean` defaults to true
        .is_some_and(|switch| !matches!(val_attr(Some(switch)), Some("0" | "false")))
}

fn parse_num_cache_with_strings<E: ChartXml>(
    parent: Option<&E>,
    budget: &mut Budget,
) -> (Vec<String>, Vec<f64>) {
    let Some(parent) = parent else {
        return (Vec::new(), Vec::new());
    };
    let Some(cache) = first_deep(parent, "numCache", 0).or_else(|| first_deep(parent, "numLit", 0))
    else {
        let texts = (!budget.stated_only).then_some(parent);
        return (parse_string_cache(texts, budget), Vec::new());
    };
    let mut next = 0;
    let entries = take_points(children(cache, "pt"), budget, |point| {
        let text = child(point, "v")
            .map(|value| decode_xstring(&value.descendant_text()))
            .unwrap_or_default()
            .trim()
            .to_owned();
        let number = parse_number(Some(&text)).unwrap_or(f64::NAN);
        let index = point_index_attr(point, next);
        next = index.saturating_add(1);
        Some((index, (text, number)))
    });
    let placed = place_points(cache, entries, &(String::new(), f64::NAN), budget);
    let mut strings = Vec::with_capacity(placed.len());
    let mut numbers = Vec::with_capacity(placed.len());
    for (string, number) in placed {
        strings.push(string);
        numbers.push(number);
    }
    (strings, numbers)
}

fn parse_series_name<E: ChartXml>(series: &E) -> Option<String> {
    text_from_rich_text(child(series, "tx"))
}

fn explicit_fill<E: ChartXml>(chart: &E, element: &E) -> Option<String> {
    let properties = child(element, "spPr")?;
    if !draws_shapes(chart) {
        return first_deep(properties, "solidFill", 0)?.solid_fill_hex();
    }
    if child(properties, "noFill").is_some() {
        return Some(NO_FILL.to_owned());
    }
    child(properties, "solidFill")?.solid_fill_hex()
}

/// Whether a chart's points are closed shapes, each with an outline, which never fills them.
fn draws_shapes<E: ChartXml>(chart: &E) -> bool {
    matches!(
        chart.local_name(),
        "pieChart" | "pie3DChart" | "ofPieChart" | "doughnutChart" | "bubbleChart"
    )
}

/// No fill, or a clear one: a point with a fill of its own is seen all the same.
fn is_unseen(fill: &str) -> bool {
    fill == NO_FILL || (fill.len() == 9 && fill.ends_with("00"))
}

/// Whether a point has a fill of its own, also one that is not a single colour.
fn is_filled<E: ChartXml>(point: &E) -> bool {
    child(point, "spPr").is_some_and(|properties| {
        ["solidFill", "gradFill", "pattFill", "blipFill"]
            .iter()
            .any(|fill| child(properties, fill).is_some())
    })
}

/// A series or point the deck gives no `c:spPr` is drawn in the theme's
/// accents, cycled in order — the deck's own palette, not Office's current
/// default one.
fn accent_color<E: ChartXml>(element: &E, index: usize) -> String {
    element
        .theme_color_hex(&format!("accent{}", index % 6 + 1))
        .unwrap_or_else(|| DEFAULT_SERIES_COLORS[index % DEFAULT_SERIES_COLORS.len()].to_owned())
}

/// Office varies colors unless `c:varyColors` says `0`, including when the
/// element is missing.
fn varies_by_point<E: ChartXml>(chart: &E) -> bool {
    !matches!(val_attr(child(chart, "varyColors")), Some("0" | "false"))
}

/// Whether each point takes its own accent: every pie, and a bar group's
/// only series.
fn paints_points<E: ChartXml>(chart: &E) -> bool {
    let kind = chart.local_name().replace("3DChart", "Chart");
    varies_by_point(chart)
        && match kind.as_str() {
            "pieChart" | "doughnutChart" | "ofPieChart" => true,
            "barChart" => children(chart, "ser").take(2).count() == 1,
            _ => false,
        }
}

/// Adds an accent point for every plotted value a varied series' `c:dPt`s leave
/// out, each charged to the chart's point budget.
fn vary_point_colors<E: ChartXml>(chart: &E, series: &mut ChartSeries, budget: &mut Budget) {
    let plotted: Vec<usize> = series
        .values
        .iter()
        .enumerate()
        .filter(|(_, value)| value.is_finite())
        .map(|(index, _)| index)
        .collect();
    let points = series.points.get_or_insert_with(Vec::new);
    if points.iter().any(|point| point.index.is_none()) {
        return;
    }
    let painted: HashSet<usize> = points
        .iter()
        .filter_map(|point| point.index)
        .map(|index| index as usize)
        .collect();
    let before = points.len();
    let room = budget.point_cap(plotted.len());
    points.extend(
        plotted
            .into_iter()
            .filter(|index| !painted.contains(index))
            .take(room)
            .map(|index| ChartPoint {
                index: Some(index as f64),
                explosion: None,
                color: accent_color(chart, index),
                line: None,
            }),
    );
    budget.spend_points(points.len() - before);
    if points.is_empty() {
        series.points = None;
    }
}

impl Budget {
    fn omit_series<E: ChartXml>(&mut self, series: &E) {
        self.omitted_series += 1;
        self.omitted_points += omitted_points(series, [0; 4]);
    }
}

/// Merge the omitted suffixes by point index without allocating for discarded data.
fn omitted_points<E: ChartXml>(series: &E, kept: [usize; 4]) -> usize {
    let sources = [
        child(series, "cat"),
        child(series, "val").or_else(|| child(series, "yVal")),
        child(series, "xVal"),
        child(series, "bubbleSize"),
    ];
    let mut caches = sources
        .into_iter()
        .zip(kept)
        .filter_map(|(source, length)| {
            let cache = string_cache(source?)?;
            let declared = parse_index(val_attr(child(cache, "ptCount"))).map(|n| n as usize);
            let mut next = 0;
            Some(
                children(cache_points(cache), "pt")
                    .filter_map(move |point| {
                        let index = point_index_attr(point, next);
                        next = index.saturating_add(1);
                        (index >= length && declared.is_none_or(|n| index < n)).then_some(index)
                    })
                    .peekable(),
            )
        })
        .collect::<Vec<_>>();
    let mut count = 0;
    while let Some(index) = caches.iter_mut().filter_map(|c| c.peek().copied()).min() {
        for cache in &mut caches {
            while cache.next_if_eq(&index).is_some() {}
        }
        count += 1;
    }
    count
}

fn parse_series<E: ChartXml>(
    chart: &E,
    grouping: Option<&str>,
    axis_ids: &[String],
    budget: &mut Budget,
) -> Vec<ChartSeries> {
    let cap = budget.series_cap();
    let varies = paints_points(chart);
    let mut elements = children(chart, "ser");
    let series = elements
        .by_ref()
        .enumerate()
        .take(cap)
        .map(|(index, series)| {
            let x_value = child(series, "xVal");
            let category = child(series, "cat");
            let value = child(series, "val").or_else(|| child(series, "yVal"));
            let marker = child(series, "marker");
            let marker_symbol =
                val_attr(marker.and_then(|value| child(value, "symbol"))).map(str::to_owned);
            let marker_size = parse_number(val_attr(marker.and_then(|value| child(value, "size"))));
            let marker_color = marker
                .and_then(|marker| child(marker, "spPr"))
                .and_then(|properties| first_deep(properties, "solidFill", 0))
                .and_then(E::solid_fill_hex);
            // Varied colours only replace automatic ones: a series that paints
            // itself lends that fill to every point without its own.
            let series_fill = explicit_fill(chart, series);
            let hollow = series_fill.as_deref() == Some(NO_FILL);
            let unseen = draws_shapes(chart) && series_fill.as_deref().is_some_and(is_unseen);
            let varied = varies && (unseen || series_fill.is_none());
            let points = take_points(children(series, "dPt"), budget, |point| {
                let point_index = match child(point, "idx") {
                    Some(idx) => Some(parse_index(val_attr(Some(idx)))?),
                    None => None,
                };
                let automatic = || match point_index {
                    Some(point_index) if varied => accent_color(point, point_index as usize),
                    _ => accent_color(point, index),
                };
                let color = explicit_fill(chart, point)
                    .or_else(|| series_fill.clone().filter(|_| !unseen || !is_filled(point)))
                    .unwrap_or_else(automatic);
                Some(ChartPoint {
                    index: point_index,
                    explosion: parse_number(val_attr(child(point, "explosion"))),
                    line: parse_shape_line(chart, point, (color == NO_FILL).then_some(automatic)),
                    color,
                })
            });
            budget.cut = false;
            let uses_x_as_category = category.is_none() && x_value.is_some();
            let (categories, mut x_values) = if uses_x_as_category {
                parse_num_cache_with_strings(x_value, budget)
            } else {
                (parse_string_cache(category, budget), Vec::new())
            };
            let CachedValues {
                numbers: values,
                not_available: not_available_indices,
                errors: error_indices,
            } = parse_values(value, budget);
            if !uses_x_as_category {
                x_values = parse_num_cache(x_value, budget);
            }
            // Office plots an x-y series whose x values are text at 1, 2, 3...
            if x_values.is_empty() && !budget.stated_only && x_value.is_some_and(has_text_cache) {
                x_values = (1..=values.len()).map(|index| index as f64).collect();
            }
            let bubble_sizes = child(series, "bubbleSize")
                .map(|element| parse_num_cache(Some(element), budget))
                .filter(|values| !values.is_empty());
            if budget.cut {
                let kept = [
                    categories.len(),
                    values.len(),
                    x_values.len(),
                    bubble_sizes.as_ref().map_or(0, Vec::len),
                ];
                budget.omitted_points += omitted_points(series, kept);
            }
            ChartSeries {
                name: parse_series_name(series),
                categories,
                values,
                color: series_fill
                    .clone()
                    .unwrap_or_else(|| accent_color(series, index)),
                index: parse_index(val_attr(child(series, "idx"))),
                order: parse_index(val_attr(child(series, "order"))),
                category_formula: child_formula(category.or(x_value)),
                value_formula: child_formula(value),
                value_format: value
                    .and_then(|element| {
                        first_deep(element, "numCache", 0)
                            .or_else(|| first_deep(element, "numLit", 0))
                    })
                    .and_then(|cache| child(cache, "formatCode"))
                    .map(|code| decode_xstring(&code.descendant_text()))
                    .filter(|code| !code.is_empty()),
                axis_ids: (!axis_ids.is_empty()).then(|| axis_ids.to_vec()),
                points: (!points.is_empty()).then_some(points),
                grouping: grouping.map(str::to_owned),
                marker: (marker_symbol.is_some()
                    || marker_size.is_some()
                    || marker_color.is_some())
                .then_some(ChartMarker {
                    symbol: marker_symbol,
                    size: marker_size,
                    color: marker_color,
                }),
                smooth: (val_attr(child(series, "smooth")) == Some("1")).then_some(true),
                x_values: (!x_values.is_empty()).then_some(x_values),
                bubble_sizes,
                not_available_indices,
                error_indices,
                data_labels: parse_data_labels(child(series, "dLbls"), budget),
                line: parse_shape_line(
                    chart,
                    series,
                    hollow.then_some(|| accent_color(series, index)),
                ),
            }
        })
        .collect::<Vec<_>>();
    budget.spend_series(series.len());
    for element in elements {
        budget.omit_series(element);
    }
    series
}

fn flag<E: ChartXml>(parent: &E, local: &str) -> Option<bool> {
    match val_attr(child(parent, local))? {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

/// The switches of one `c:dLbls` or `c:dLbl`, plus its `c:dLbl` overrides.
fn parse_data_labels<E: ChartXml>(
    labels: Option<&E>,
    budget: &mut Budget,
) -> Option<ChartDataLabels> {
    let labels = labels?;
    let points = take_points(children(labels, "dLbl"), budget, |point| {
        let index = match child(point, "idx") {
            Some(index) => Some(parse_index(val_attr(Some(index)))?),
            None => None,
        };
        Some(ChartPointLabel {
            index,
            text: text_from_rich_text(child(point, "tx")),
            runs: label_runs(child(point, "tx")),
            labels: label_switches(point),
        })
    });
    let mut parsed = label_switches(labels);
    parsed.points = (!points.is_empty()).then(|| {
        let mut points = points;
        points.truncate(MAX_POINT_LABELS);
        points
    });
    Some(parsed)
}

fn label_switches<E: ChartXml>(labels: &E) -> ChartDataLabels {
    ChartDataLabels {
        delete: flag(labels, "delete"),
        show_value: flag(labels, "showVal"),
        show_category_name: flag(labels, "showCatName"),
        show_series_name: flag(labels, "showSerName"),
        show_percent: flag(labels, "showPercent"),
        show_legend_key: flag(labels, "showLegendKey"),
        show_bubble_size: flag(labels, "showBubbleSize"),
        separator: child(labels, "separator")
            .map(E::descendant_text)
            .and_then(|value| (!value.is_empty()).then_some(value)),
        position: val_attr(child(labels, "dLblPos")).map(str::to_owned),
        number_format: child(labels, "numFmt")
            .and_then(|value| value.attribute(None, "formatCode"))
            .map(decode_xstring),
        source_linked: child(labels, "numFmt")
            .is_some_and(source_linked)
            .then_some(true),
        text: parse_text_properties(child(labels, "txPr")),
        points: None,
    }
}

/// Whether a `c:numFmt` defers to the format of the cells it plots.
fn source_linked<E: ChartXml>(format: &E) -> bool {
    matches!(format.attribute(None, "sourceLinked"), Some("1" | "true"))
}

/// The title's style: the first run of its `c:rich` over its `c:txPr`, because
/// a literal run overrides the paragraph default it sits under.
fn parse_title_text<E: ChartXml>(title: &E) -> Option<ChartTextProperties> {
    let base = parse_text_properties(child(title, "txPr"))
        .or_else(|| parse_text_properties(first_deep(title, "rich", 0)));
    let run = first_deep(title, "rich", 0)
        .and_then(|rich| first_deep(rich, "rPr", 0))
        .map(run_properties)
        .filter(|parsed| !parsed.is_empty());
    match (run, base) {
        (Some(run), Some(base)) => Some(run.over(&base)),
        (run, base) => run.or(base),
    }
}

/// Run properties off a `c:txPr` or a `c:rich`: the first `a:defRPr`, else the
/// first `a:rPr`, whichever the producer wrote.
fn parse_text_properties<E: ChartXml>(container: Option<&E>) -> Option<ChartTextProperties> {
    let container = container?;
    let run = first_deep(container, "defRPr", 0).or_else(|| first_deep(container, "rPr", 0))?;
    let parsed = run_properties(run);
    (!parsed.is_empty()).then_some(parsed)
}

fn run_properties<E: ChartXml>(run: &E) -> ChartTextProperties {
    ChartTextProperties {
        font: first_deep(run, "latin", 0)
            .and_then(|latin| latin.attribute(None, "typeface"))
            .and_then(nonempty_trimmed),
        size_pt: parse_number(run.attribute(None, "sz"))
            .filter(|size| *size > 0.0)
            .map(|size| size / 100.0),
        bold: match run.attribute(None, "b") {
            Some("1" | "true") => Some(true),
            Some("0" | "false") => Some(false),
            _ => None,
        },
        italic: match run.attribute(None, "i") {
            Some("1" | "true") => Some(true),
            Some("0" | "false") => Some(false),
            _ => None,
        },
        color: first_deep(run, "solidFill", 0).and_then(E::solid_fill_hex),
        spacing_pt: parse_number(run.attribute(None, "spc"))
            .filter(|spacing| spacing.abs() <= MAX_TEXT_SPACING_HUNDREDTHS)
            .map(|spacing| spacing / 100.0),
    }
}

fn child_formula<E: ChartXml>(parent: Option<&E>) -> Option<String> {
    let text = first_deep(parent?, "f", 0)?.descendant_text();
    nonempty_trimmed(&text)
}

fn parse_legend<E: ChartXml>(chart_space: &E) -> Option<ChartLegend> {
    let legend = first_deep(chart_space, "legend", 0)?;
    let position = match val_attr(child(legend, "legendPos")) {
        Some("l") => Some("left"),
        Some("r") => Some("right"),
        Some("t") => Some("top"),
        Some("b") => Some("bottom"),
        Some("tr") => Some("topRight"),
        _ => None,
    };
    Some(ChartLegend {
        position: position.map(str::to_owned),
        visible: true,
        // `CT_Boolean` defaults to true, so a bare `<c:overlay/>` overlays too.
        overlay: child(legend, "overlay")
            .is_some_and(|overlay| !matches!(val_attr(Some(overlay)), Some("0" | "false"))),
        text: parse_text_properties(child(legend, "txPr")),
    })
}

/// The format a source-linked value axis reads: the one its first series'
/// values were cached with. A percent-stacked axis plots shares and the x axis
/// of an x-y group plots `c:xVal`, so both keep the code they were saved with.
fn linked_value_format<E: ChartXml>(
    element: &E,
    axis: &ChartAxis,
    groups: &[ChartPlotGroup],
) -> Option<String> {
    if element.local_name() != "valAx" || !child(element, "numFmt").is_some_and(source_linked) {
        return None;
    }
    let id = axis.id.as_deref()?;
    let group = groups
        .iter()
        .find(|group| group.axis_ids.iter().any(|axis_id| axis_id == id))?;
    if group.grouping.as_deref() == Some("percentStacked")
        || (matches!(group.chart_type.as_deref(), Some("scatter" | "bubble"))
            && group.axis_ids.first().map(String::as_str) == Some(id))
    {
        return None;
    }
    group.series.first()?.value_format.clone()
}

fn parse_axis<E: ChartXml>(axis: &E) -> ChartAxis {
    let scaling = child(axis, "scaling");
    let crosses = val_attr(child(axis, "crosses"));
    ChartAxis {
        id: val_attr(child(axis, "axId")).map(str::to_owned),
        title: text_from_rich_text(child(axis, "title")),
        min: parse_number(val_attr(scaling.and_then(|value| child(value, "min")))),
        max: parse_number(val_attr(scaling.and_then(|value| child(value, "max")))),
        labels: None,
        axis_type: match axis.local_name() {
            "catAx" => "category",
            "dateAx" => "date",
            "serAx" => "series",
            _ => "value",
        }
        .to_owned(),
        position: match val_attr(child(axis, "axPos")) {
            Some("l") => Some("left"),
            Some("r") => Some("right"),
            Some("t") => Some("top"),
            Some("b") => Some("bottom"),
            _ => None,
        }
        .map(str::to_owned),
        cross_axis_id: val_attr(child(axis, "crossAx")).map(str::to_owned),
        crosses: crosses
            .filter(|value| matches!(*value, "min" | "max" | "autoZero"))
            .map(str::to_owned),
        crosses_at: parse_number(val_attr(child(axis, "crossesAt"))),
        cross_between: val_attr(child(axis, "crossBetween"))
            .filter(|value| matches!(*value, "between" | "midCat"))
            .map(str::to_owned),
        major_unit: parse_number(val_attr(child(axis, "majorUnit"))),
        minor_unit: parse_number(val_attr(child(axis, "minorUnit"))),
        logarithmic_base: parse_number(val_attr(scaling.and_then(|value| child(value, "logBase")))),
        reversed: val_attr(scaling.and_then(|value| child(value, "orientation"))) == Some("maxMin"),
        number_format: child(axis, "numFmt")
            .and_then(|value| value.attribute(None, "formatCode"))
            .map(decode_xstring),
        major_tick_mark: val_attr(child(axis, "majorTickMark")).map(str::to_owned),
        minor_tick_mark: val_attr(child(axis, "minorTickMark")).map(str::to_owned),
        tick_label_position: val_attr(child(axis, "tickLblPos")).map(str::to_owned),
        hidden: val_attr(child(axis, "delete")) == Some("1"),
        major_gridlines: child(axis, "majorGridlines").is_some(),
        minor_gridlines: child(axis, "minorGridlines").is_some(),
        major_gridline_line: parse_line(
            child(axis, "majorGridlines").and_then(|gridlines| child(gridlines, "spPr")),
        ),
        minor_gridline_line: parse_line(
            child(axis, "minorGridlines").and_then(|gridlines| child(gridlines, "spPr")),
        ),
        text: parse_text_properties(child(axis, "txPr")),
        line: parse_line(child(axis, "spPr")),
    }
}

/// The fill declared directly on a `c:spPr`, ignoring the one its `a:ln` carries.
/// A fill whose colours do not all resolve is `Unsupported`, never absent.
fn parse_fill<E: ChartXml>(properties: Option<&E>) -> Option<ChartFill> {
    let properties = properties?;
    if child(properties, "noFill").is_some() {
        return Some(ChartFill::None);
    }
    if let Some(solid) = child(properties, "solidFill") {
        return Some(
            solid
                .solid_fill_hex()
                .map_or(ChartFill::Unsupported, |color| ChartFill::Solid { color }),
        );
    }
    if let Some(gradient) = child(properties, "gradFill") {
        let colors: Option<Vec<String>> = child(gradient, "gsLst")
            .into_iter()
            .flat_map(|stops| children(stops, "gs"))
            .take(MAX_GRADIENT_STOPS)
            .map(E::solid_fill_hex)
            .collect();
        return Some(match colors {
            Some(colors) if !colors.is_empty() => ChartFill::Gradient { colors },
            _ => ChartFill::Unsupported,
        });
    }
    if let Some(pattern) = child(properties, "pattFill") {
        return Some(ChartFill::Pattern {
            foreground: child(pattern, "fgClr").and_then(E::solid_fill_hex),
            background: child(pattern, "bgClr").and_then(E::solid_fill_hex),
        });
    }
    ["blipFill", "grpFill"]
        .iter()
        .any(|fill| child(properties, fill).is_some())
        .then_some(ChartFill::Unsupported)
}

/// Stops read from one `a:gsLst`; the schema allows at most ten.
const MAX_GRADIENT_STOPS: usize = 10;

fn parse_line<E: ChartXml>(properties: Option<&E>) -> Option<ChartLine> {
    let line = child(properties?, "ln")?;
    Some(ChartLine {
        none: child(line, "noFill").is_some(),
        color: child(line, "solidFill").and_then(E::solid_fill_hex),
        width_emu: parse_number(line.attribute(None, "w")),
    })
}

/// A series' or point's line, with the colour `hollow` where nothing but a line would show the
/// shape. A host may resolve a colour without its `a:alpha`, which would paint a clear outline
/// around a shape solid.
fn parse_shape_line<E: ChartXml>(
    chart: &E,
    element: &E,
    hollow: Option<impl FnOnce() -> String>,
) -> Option<ChartLine> {
    let properties = child(element, "spPr")?;
    let mut line = parse_line(Some(properties))?;
    if !draws_shapes(chart) {
        return Some(line);
    }
    let outline = child(properties, "ln")?;
    if !names_a_color(outline) {
        let Some(automatic) = hollow else {
            return Some(ChartLine {
                none: false,
                color: Some(CHART_BACKGROUND_COLOR.to_owned()),
                width_emu: Some(EMU_PER_PIXEL),
            });
        };
        line.color = line.color.or_else(|| Some(automatic()));
    }
    if let Some(color) = line.color.as_mut().filter(|color| color.len() == 7) {
        let alpha = child(outline, "solidFill").map_or(1.0, fill_alpha);
        if alpha < 1.0 {
            color.push_str(&format!("{:02X}", (alpha * 255.0).round() as u8));
        }
    }
    Some(line)
}

/// Whether one colour stands for an outline's paint, or it leaves its paint to the series. None
/// does for a gradient, a pattern, a colour the host cannot read, or a theme colour where it does
/// not know the theme: such a shape has the thin line between slices, as one without an outline.
fn names_a_color<E: ChartXml>(outline: &E) -> bool {
    child(outline, "gradFill").is_none()
        && child(outline, "pattFill").is_none()
        && child(outline, "solidFill").is_none_or(|fill| {
            fill.solid_fill_hex().is_some()
                && (outline.knows_theme() || child(fill, "schemeClr").is_none())
        })
}

fn fill_alpha<E: ChartXml>(fill: &E) -> f64 {
    let transforms = fill
        .child_elements()
        .take(1)
        .flat_map(|color| color.child_elements())
        .filter_map(|change| ColorTransform::from_xml(change.local_name(), val_attr(Some(change))))
        .collect();
    resolve_color_value_alpha(&ColorValue {
        transforms,
        ..ColorValue::default()
    })
}

fn parse_axes<E: ChartXml>(plot_area: &E, first_series: Option<&ChartSeries>) -> Option<ChartAxes> {
    let category = child(plot_area, "catAx")
        .or_else(|| child(plot_area, "dateAx"))
        .map(parse_axis);
    let value = child(plot_area, "valAx").map(parse_axis);
    let mut category = category;
    if let (Some(axis), Some(series)) = (&mut category, first_series)
        && !series.categories.is_empty()
    {
        axis.labels = Some(series.categories.clone());
    }
    (category.is_some() || value.is_some()).then_some(ChartAxes { category, value })
}

fn plot_type_for<E: ChartXml>(chart: &E) -> Option<String> {
    let local = chart.local_name().replace("3DChart", "Chart");
    let value = match local.as_str() {
        "barChart" => {
            if val_attr(child(chart, "barDir")) == Some("bar") {
                "bar"
            } else {
                "column"
            }
        }
        "lineChart" => "line",
        "pieChart" => "pie",
        "doughnutChart" => "doughnut",
        "areaChart" => "area",
        "scatterChart" => "scatter",
        "radarChart" => "radar",
        "stockChart" => "stock",
        "bubbleChart" => "bubble",
        "ofPieChart" => "ofPie",
        "surfaceChart" => "surface",
        _ => return None,
    };
    Some(value.to_owned())
}

fn parse_grouping<E: ChartXml>(chart: &E) -> Option<String> {
    match val_attr(child(chart, "grouping")) {
        Some(value @ ("stacked" | "percentStacked" | "clustered" | "standard")) => {
            Some(value.to_owned())
        }
        _ => None,
    }
}

fn parse_plot_group<E: ChartXml>(chart: &E, budget: &mut Budget) -> ChartPlotGroup {
    let grouping = parse_grouping(chart);
    let axis_ids = children(chart, "axId")
        .filter_map(|axis| {
            val_attr(Some(axis))
                .filter(|value| !value.is_empty())
                .map(str::to_owned)
        })
        .take(MAX_AXIS_IDS)
        .collect::<Vec<_>>();
    let series = parse_series(chart, grouping.as_deref(), &axis_ids, budget);
    ChartPlotGroup {
        chart_type: plot_type_for(chart),
        grouping: grouping.clone(),
        overlap: parse_number(val_attr(child(chart, "overlap"))),
        gap_width: parse_number(val_attr(child(chart, "gapWidth"))),
        series,
        axis_ids,
        vary_colors: varies_by_point(chart),
        first_slice_angle: parse_number(val_attr(child(chart, "firstSliceAng"))),
        hole_size: parse_number(val_attr(child(chart, "holeSize"))),
        pie_tilt: None,
        show_data_labels: shows_data_labels(chart),
        scatter_style: val_attr(child(chart, "scatterStyle"))
            .filter(|style| {
                matches!(
                    *style,
                    "none" | "line" | "lineMarker" | "marker" | "smooth" | "smoothMarker"
                )
            })
            .map(str::to_owned),
        radar_style: val_attr(child(chart, "radarStyle"))
            .filter(|style| matches!(*style, "standard" | "marker" | "filled"))
            .map(str::to_owned),
        bubble_scale: parse_number(val_attr(child(chart, "bubbleScale"))),
        size_represents: val_attr(child(chart, "sizeRepresents"))
            .filter(|value| matches!(*value, "area" | "w"))
            .map(str::to_owned),
        wireframe: flag(chart, "wireframe"),
        hi_low_lines: child(chart, "hiLowLines").is_some(),
        up_down_bars: child(chart, "upDownBars").is_some(),
        marker: flag(chart, "marker"),
        data_labels: parse_data_labels(child(chart, "dLbls"), budget),
    }
}

/// `c:dLbls` may sit on the plot group, on a series, or on both, and either
/// placement can switch the labels back off with `c:delete`.
fn shows_data_labels<E: ChartXml>(chart: &E) -> bool {
    data_labels_visible(child(chart, "dLbls"))
        || children(chart, "ser")
            .take(MAX_CHART_SERIES)
            .any(|series| data_labels_visible(child(series, "dLbls")))
}

fn data_labels_visible<E: ChartXml>(labels: Option<&E>) -> bool {
    labels.is_some_and(|labels| val_attr(child(labels, "delete")) != Some("1"))
}

fn nonempty_trimmed(value: &str) -> Option<String> {
    let value = value.trim();
    (!value.is_empty()).then(|| value.to_owned())
}

/// Decode the ST_Xstring escapes a `c:v` holds: `_xHHHH_` is the character with
/// that code, and `_x005F_` escapes the underscore of a literal one.
fn decode_xstring(source: &str) -> String {
    if !source.contains("_x") && !source.contains("_X") {
        return source.to_owned();
    }
    let bytes = source.as_bytes();
    let mut out = String::with_capacity(source.len());
    let mut index = 0;
    while index < bytes.len() {
        if bytes[index] == b'_'
            && matches!(bytes.get(index + 1), Some(b'x' | b'X'))
            && bytes.get(index + 6) == Some(&b'_')
            && bytes
                .get(index + 2..index + 6)
                .is_some_and(|hex| hex.iter().all(u8::is_ascii_hexdigit))
            && let Some(decoded) = u32::from_str_radix(&source[index + 2..index + 6], 16)
                .ok()
                .and_then(char::from_u32)
        {
            out.push(decoded);
            index += 7;
            continue;
        }
        let ch = source[index..].chars().next().unwrap_or('\u{0}');
        out.push(ch);
        index += ch.len_utf8();
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::chart::{PlotChart, PlotOp, PlotRect, plot_chart};

    #[derive(Clone)]
    struct Node {
        name: String,
        attrs: Vec<(String, String)>,
        text: String,
        children: Vec<Node>,
    }

    impl Node {
        fn el(name: &str, children: Vec<Node>) -> Self {
            Self {
                name: name.to_owned(),
                attrs: Vec::new(),
                text: String::new(),
                children,
            }
        }

        fn val(name: &str, value: &str) -> Self {
            Self::el(name, Vec::new()).attr("val", value)
        }

        fn text(name: &str, value: &str) -> Self {
            Self {
                name: name.to_owned(),
                attrs: Vec::new(),
                text: value.to_owned(),
                children: Vec::new(),
            }
        }

        fn attr(mut self, key: &str, value: &str) -> Self {
            self.attrs.push((key.to_owned(), value.to_owned()));
            self
        }
    }

    impl ChartXml for Node {
        fn local_name(&self) -> &str {
            self.name
                .split_once(':')
                .map_or(self.name.as_str(), |(_, local)| local)
        }

        fn attribute(&self, prefix: Option<&str>, name: &str) -> Option<&str> {
            prefix
                .and_then(|prefix| {
                    let qualified = format!("{prefix}:{name}");
                    self.attrs.iter().find(|(key, _)| *key == qualified)
                })
                .or_else(|| self.attrs.iter().find(|(key, _)| key.as_str() == name))
                .map(|(_, value)| value.as_str())
        }

        fn child_elements(&self) -> impl Iterator<Item = &Self> {
            self.children.iter()
        }

        fn descendant_text(&self) -> String {
            let mut text = self.text.clone();
            for child in &self.children {
                text.push_str(&child.descendant_text());
            }
            text
        }

        fn solid_fill_hex(&self) -> Option<String> {
            self.children
                .first()
                .and_then(|child| child.attribute(None, "val"))
                .map(|rgb| format!("#{rgb}"))
        }
    }

    /// The same chart, with every element name qualified by `ns`.
    fn fixture(ns: &str) -> Node {
        let el = |name: &str, children: Vec<Node>| Node::el(&format!("{ns}{name}"), children);
        let val = |name: &str, value: &str| Node::val(&format!("{ns}{name}"), value);
        let text = |name: &str, value: &str| Node::text(&format!("{ns}{name}"), value);
        el(
            "chartSpace",
            vec![el(
                "chart",
                vec![
                    el("title", vec![el("rich", vec![text("t", " Sales ")])]),
                    el("legend", vec![val("legendPos", "l")]),
                    el(
                        "plotArea",
                        vec![
                            el(
                                "barChart",
                                vec![
                                    val("barDir", "bar"),
                                    val("grouping", "stacked"),
                                    el(
                                        "ser",
                                        vec![
                                            el(
                                                "tx",
                                                vec![el(
                                                    "v",
                                                    vec![text("x", "Nor"), text("x", "th")],
                                                )],
                                            ),
                                            el(
                                                "spPr",
                                                vec![el(
                                                    "solidFill",
                                                    vec![val("srgbClr", "FF0000")],
                                                )],
                                            ),
                                            el(
                                                "cat",
                                                vec![el(
                                                    "strCache",
                                                    vec![el("pt", vec![text("v", "Q1")])],
                                                )],
                                            ),
                                            el(
                                                "val",
                                                vec![el(
                                                    "numCache",
                                                    vec![el("pt", vec![text("v", "7")])],
                                                )],
                                            ),
                                        ],
                                    ),
                                    val("axId", "1"),
                                ],
                            ),
                            el("catAx", vec![val("axId", "1"), val("axPos", "b")]),
                            el(
                                "valAx",
                                vec![
                                    val("axId", "2"),
                                    el("scaling", vec![val("min", "0"), val("max", "9")]),
                                ],
                            ),
                        ],
                    ),
                ],
            )],
        )
    }

    #[test]
    fn parses_series_axes_and_legend_from_a_generic_element_tree() {
        let parsed = parse_chart_space(&fixture("")).expect("chart space parses");
        assert_eq!(parsed.chart_type, "bar");
        assert_eq!(parsed.title.as_deref(), Some("Sales"));
        assert_eq!(parsed.legend.unwrap().position.as_deref(), Some("left"));
        assert_eq!(parsed.series[0].name.as_deref(), Some("North"));
        assert_eq!(parsed.series[0].categories, ["Q1"]);
        assert_eq!(parsed.series[0].values, [7.0]);
        assert_eq!(parsed.series[0].color, "#FF0000");
        assert_eq!(parsed.plot_groups[0].grouping.as_deref(), Some("stacked"));
        assert_eq!(parsed.axis_list.as_ref().unwrap().len(), 2);
        let axes = parsed.axes.unwrap();
        assert_eq!(axes.category.unwrap().labels.unwrap(), ["Q1"]);
        assert_eq!(axes.value.unwrap().max, Some(9.0));
    }

    #[test]
    fn a_namespace_prefixed_document_parses_the_same_as_a_bare_one() {
        let bare = parse_chart_space(&fixture("")).expect("bare parses");
        let prefixed = parse_chart_space(&fixture("c:")).expect("prefixed parses");
        assert_eq!(bare, prefixed);
        assert_eq!(prefixed.series[0].name.as_deref(), Some("North"));
    }

    #[test]
    fn a_legend_overlay_reads_every_spelling_of_the_boolean() {
        let overlay = |element: Option<Node>| {
            let legend = Node::el("c:legend", element.into_iter().collect());
            let space = Node::el(
                "c:chartSpace",
                vec![Node::el(
                    "c:chart",
                    vec![
                        legend,
                        Node::el("c:plotArea", vec![Node::el("c:pieChart", Vec::new())]),
                    ],
                )],
            );
            parse_chart_space(&space).unwrap().legend.unwrap().overlay
        };
        assert!(overlay(Some(Node::val("c:overlay", "1"))));
        assert!(overlay(Some(Node::val("c:overlay", "true"))));
        assert!(overlay(Some(Node::el("c:overlay", Vec::new()))));
        assert!(!overlay(Some(Node::val("c:overlay", "0"))));
        assert!(!overlay(Some(Node::val("c:overlay", "false"))));
        assert!(!overlay(None));
    }

    #[test]
    fn a_qualified_val_attribute_resolves_through_the_prefix_fallback() {
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![
                    Node::el(
                        "c:legend",
                        vec![Node::el("c:legendPos", Vec::new()).attr("c:val", "b")],
                    ),
                    Node::el("c:plotArea", vec![Node::el("c:pieChart", Vec::new())]),
                ],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.legend.unwrap().position.as_deref(), Some("bottom"));
    }

    #[test]
    fn chart_wide_budgets_cap_series_and_axis_ids() {
        let mut bar = vec![Node::val("c:barDir", "col")];
        bar.extend((0..2_000).map(|_| {
            Node::el(
                "c:ser",
                vec![Node::el("c:tx", vec![Node::text("c:v", "S")])],
            )
        }));
        bar.extend((0..64).map(|_| Node::val("c:axId", "1")));
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el("c:plotArea", vec![Node::el("c:barChart", bar)])],
            )],
        );

        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.plot_groups[0].series.len(), MAX_CHART_SERIES);
        assert_eq!(parsed.omitted_series, 2_000 - MAX_CHART_SERIES);
        assert_eq!(parsed.omitted_points, 0);
        assert_eq!(parsed.plot_groups[0].axis_ids.len(), MAX_AXIS_IDS);
        assert!(
            parsed.plot_groups[0].series.iter().all(|series| series
                .axis_ids
                .as_ref()
                .unwrap()
                .len()
                == MAX_AXIS_IDS)
        );
    }

    #[test]
    fn out_of_schema_indexes_are_not_parsed_as_indexes() {
        assert_eq!(parse_index(Some("2")), Some(2.0));
        assert_eq!(parse_index(Some("0")), Some(0.0));
        assert_eq!(parse_index(Some("007")), Some(7.0));
        assert_eq!(parse_index(Some("4294967295")), Some(4_294_967_295.0));
        assert_eq!(parse_index(Some("4294967296")), None);
        assert_eq!(parse_index(Some("-1")), None);
        assert_eq!(parse_index(Some("+1")), None);
        assert_eq!(parse_index(Some("1.5")), None);
        assert_eq!(parse_index(Some("2.0")), None);
        assert_eq!(parse_index(Some("1e3")), None);
        assert_eq!(parse_index(Some("1e30")), None);
        assert_eq!(parse_index(Some("0x2")), None);
        assert_eq!(parse_index(Some("nonsense")), None);
    }

    /// A `c:dPt` carrying `idx`, if given, and a red fill.
    fn red_point(index: Option<&str>) -> Node {
        let mut children = index
            .map(|index| vec![Node::val("c:idx", index)])
            .unwrap_or_default();
        children.push(Node::el(
            "c:spPr",
            vec![Node::el(
                "c:solidFill",
                vec![Node::val("a:srgbClr", "FF0000")],
            )],
        ));
        Node::el("c:dPt", children)
    }

    /// A two-slice pie chart carrying `points`.
    fn pie_with(points: Vec<Node>) -> Node {
        let mut series = vec![Node::el(
            "c:val",
            vec![Node::el(
                "c:numCache",
                vec![
                    Node::el("c:pt", vec![Node::text("c:v", "3")]),
                    Node::el("c:pt", vec![Node::text("c:v", "1")]),
                ],
            )],
        )];
        series.extend(points);
        Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![Node::el(
                        "c:pieChart",
                        vec![Node::val("c:varyColors", "0"), Node::el("c:ser", series)],
                    )],
                )],
            )],
        )
    }

    fn red_wedges(space: &ChartSpace) -> usize {
        let rect = PlotRect {
            x: 0.0,
            y: 0.0,
            w: 300.0,
            h: 200.0,
        };
        plot_chart(&PlotChart::from(space), rect)
            .iter()
            .filter(|op| matches!(op, PlotOp::Path { fill, .. } if fill == "#FF0000"))
            .count()
    }

    #[test]
    fn an_invalid_point_index_is_dropped_instead_of_matching_every_slice() {
        for index in ["-1", "1.5", "1e3", "0x2", "", "nonsense"] {
            let space = parse_chart_space(&pie_with(vec![red_point(Some(index))]))
                .expect("chart space parses");
            assert!(space.plot_groups[0].series[0].points.is_none(), "{index}");
            assert_eq!(red_wedges(&space), 0, "{index}");
        }

        let space = parse_chart_space(&pie_with(vec![red_point(Some("-1")), red_point(Some("1"))]))
            .expect("chart space parses");
        let points = space.plot_groups[0].series[0].points.as_ref().unwrap();
        assert_eq!(points.len(), 1);
        assert_eq!(points[0].index, Some(1.0));
        assert_eq!(red_wedges(&space), 1);
    }

    #[test]
    fn a_slice_without_a_fill_does_not_take_an_automatic_color() {
        let color = |fill: Node| {
            let outline = Node::el(
                "a:ln",
                vec![Node::el(
                    "a:solidFill",
                    vec![Node::val("a:srgbClr", "FFFFFF")],
                )],
            );
            let slice = Node::el(
                "c:dPt",
                vec![
                    Node::val("c:idx", "1"),
                    Node::el("c:spPr", vec![fill, outline]),
                ],
            );
            let space = parse_chart_space(&pie_with(vec![slice])).unwrap();
            let points = space.plot_groups[0].series[0].points.clone().unwrap();
            (points[0].color.clone(), points[0].line.clone().unwrap())
        };
        let white = ChartLine {
            none: false,
            color: Some("#FFFFFF".to_owned()),
            width_emu: None,
        };
        let empty = Node::el("a:noFill", Vec::new());
        assert_eq!(color(empty), (NO_FILL.to_owned(), white.clone()));
        let gradient = Node::el("a:gradFill", Vec::new());
        assert_eq!(
            color(gradient),
            (DEFAULT_SERIES_COLORS[0].to_owned(), white)
        );
    }

    #[test]
    fn an_outline_without_one_color_is_the_thin_line_between_slices() {
        let thin = Some(ChartLine {
            none: false,
            color: Some(CHART_BACKGROUND_COLOR.to_owned()),
            width_emu: Some(EMU_PER_PIXEL),
        });
        for paint in ["a:gradFill", "a:pattFill", "a:solidFill"] {
            let shape = || {
                let paint = Node::el(paint, Vec::new());
                let outline = Node::el("a:ln", vec![paint]).attr("w", "38100");
                Node::el("c:spPr", vec![outline])
            };
            let slice = Node::el("c:dPt", vec![Node::val("c:idx", "0"), shape()]);
            let series = shape();
            let space = parse_chart_space(&pie_with(vec![series, slice])).unwrap();
            let series = &space.plot_groups[0].series[0];
            assert_eq!(series.line, thin);
            assert_eq!(series.points.as_ref().unwrap()[0].line, thin);
        }
    }

    #[test]
    fn a_hollow_slice_keeps_an_outline_without_one_color_in_sight() {
        for paint in ["a:gradFill", "a:solidFill"] {
            let paint = Node::el(paint, Vec::new());
            let outline = Node::el("a:ln", vec![paint]).attr("w", "38100");
            let properties = vec![Node::el("a:noFill", Vec::new()), outline];
            let slice = vec![Node::val("c:idx", "0"), Node::el("c:spPr", properties)];
            let space = parse_chart_space(&pie_with(vec![Node::el("c:dPt", slice)])).unwrap();
            let point = &space.plot_groups[0].series[0].points.as_ref().unwrap()[0];
            let line = ChartLine {
                none: false,
                color: Some(DEFAULT_SERIES_COLORS[0].to_owned()),
                width_emu: Some(38100.0),
            };
            assert_eq!(
                (point.color.as_str(), point.line.as_ref()),
                (NO_FILL, Some(&line))
            );
        }
    }

    #[test]
    fn an_outline_never_fills_a_slice() {
        let slice = |index: &str, fill: Option<Node>| {
            let mut children = vec![Node::val("c:idx", index)];
            children.extend(fill.map(|fill| Node::el("c:spPr", vec![fill])));
            Node::el("c:dPt", children)
        };
        let white = Node::el("a:solidFill", vec![Node::val("a:srgbClr", "FFFFFF")]);
        let outline = Node::el("c:spPr", vec![Node::el("a:ln", vec![white])]);
        let empty = Node::el("a:noFill", Vec::new());
        let space = pie_with(vec![outline, slice("0", None), slice("1", Some(empty))]);
        let space = parse_chart_space(&space).unwrap();
        let points = space.plot_groups[0].series[0].points.clone().unwrap();
        let colors: Vec<_> = points.iter().map(|point| point.color.as_str()).collect();
        assert_eq!(colors, [DEFAULT_SERIES_COLORS[0], NO_FILL]);
    }

    #[test]
    fn a_slice_has_its_series_fill_where_the_host_reads_a_clear_one() {
        let outline = |color: &str| {
            let color = Node::val("a:srgbClr", color);
            Node::el("a:ln", vec![Node::el("a:solidFill", vec![color])])
        };
        let slice = |index: &str, properties: Vec<Node>| {
            let properties = Node::el("c:spPr", properties);
            Node::el("c:dPt", vec![Node::val("c:idx", index), properties])
        };
        let clear = Node::el("a:solidFill", vec![Node::val("a:srgbClr", "11223300")]);
        for (fill, color) in [
            (Node::el("a:noFill", Vec::new()), NO_FILL),
            (clear, "#11223300"),
        ] {
            let gradient = Node::el("a:gradFill", Vec::new());
            let space = pie_with(vec![
                Node::el("c:spPr", vec![fill]),
                slice("0", vec![outline("FF0000")]),
                slice("1", vec![gradient, outline("FFFFFF")]),
            ]);
            let space = parse_chart_space(&space).unwrap();
            let series = &space.plot_groups[0].series[0];
            let points = series.points.iter().flatten();
            let colors: Vec<_> = points.map(|point| point.color.as_str()).collect();
            assert_eq!(colors, [color, DEFAULT_SERIES_COLORS[0]]);
            assert_eq!(series.color, color);
        }
    }

    #[test]
    fn an_absent_point_index_stays_the_intentional_wildcard() {
        let space =
            parse_chart_space(&pie_with(vec![red_point(None)])).expect("chart space parses");
        let points = space.plot_groups[0].series[0].points.as_ref().unwrap();
        assert_eq!(points[0].index, None);
        assert_eq!(red_wedges(&space), 2);
    }

    /// A three-category column chart of `series` series, each carrying `points`.
    fn columns(series: usize, vary: Option<&str>, points: Vec<Node>) -> ChartSpace {
        let cache = |values: [&str; 3]| {
            values
                .iter()
                .enumerate()
                .map(|(index, value)| {
                    Node::el("c:pt", vec![Node::text("c:v", value)]).attr("idx", &index.to_string())
                })
                .collect::<Vec<_>>()
        };
        let one = || {
            let mut children = vec![
                Node::el(
                    "c:cat",
                    vec![Node::el("c:strCache", cache(["North", "South", "East"]))],
                ),
                Node::el(
                    "c:val",
                    vec![Node::el("c:numCache", cache(["3", "1", "2"]))],
                ),
            ];
            children.extend(points.clone());
            Node::el("c:ser", children)
        };
        let mut group = vary
            .map(|value| vec![Node::val("c:varyColors", value)])
            .unwrap_or_default();
        group.extend((0..series).map(|_| one()));
        parse_chart_space(&Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![
                    Node::el("c:plotArea", vec![Node::el("c:barChart", group)]),
                    Node::el("c:legend", vec![Node::val("c:legendPos", "r")]),
                ],
            )],
        ))
        .expect("chart space parses")
    }

    fn point_colors(space: &ChartSpace, series: usize) -> Vec<String> {
        space.plot_groups[0].series[series]
            .points
            .iter()
            .flatten()
            .map(|point| point.color.clone())
            .collect()
    }

    #[test]
    fn a_gradient_or_picture_chart_area_is_still_a_fill() {
        let space = |fill: Node| {
            parse_chart_space(&Node::el(
                "c:chartSpace",
                vec![
                    Node::el(
                        "c:chart",
                        vec![Node::el(
                            "c:plotArea",
                            vec![Node::el("c:barChart", Vec::new())],
                        )],
                    ),
                    Node::el("c:spPr", vec![fill]),
                ],
            ))
            .expect("chart space parses")
            .fill
        };
        let stop = |rgb: &str| Node::el("a:gs", vec![Node::val("a:srgbClr", rgb)]);
        assert_eq!(
            space(Node::el(
                "a:gradFill",
                vec![Node::el("a:gsLst", vec![stop("FF0000"), stop("0000FF")])],
            )),
            Some(ChartFill::Gradient {
                colors: vec!["#FF0000".to_owned(), "#0000FF".to_owned()],
            })
        );
        assert_eq!(
            space(Node::el("a:blipFill", Vec::new())),
            Some(ChartFill::Unsupported)
        );
    }

    #[test]
    fn a_chart_area_fill_that_does_not_resolve_is_unsupported_not_absent() {
        let space = |fill: Node| {
            parse_chart_space(&Node::el(
                "c:chartSpace",
                vec![
                    Node::el(
                        "c:chart",
                        vec![Node::el(
                            "c:plotArea",
                            vec![Node::el("c:barChart", Vec::new())],
                        )],
                    ),
                    Node::el("c:spPr", vec![fill]),
                ],
            ))
            .expect("chart space parses")
            .fill
        };
        let unresolved = || Node::el("a:scrgbClr", Vec::new());
        let gradient = |stops: Vec<Node>| {
            Node::el(
                "a:gradFill",
                vec![Node::el(
                    "a:gsLst",
                    stops
                        .into_iter()
                        .map(|stop| Node::el("a:gs", vec![stop]))
                        .collect(),
                )],
            )
        };
        assert_eq!(
            space(Node::el("a:solidFill", vec![unresolved()])),
            Some(ChartFill::Unsupported)
        );
        assert_eq!(
            space(gradient(vec![
                Node::val("a:srgbClr", "00000000"),
                unresolved()
            ])),
            Some(ChartFill::Unsupported)
        );
        assert_eq!(space(gradient(Vec::new())), Some(ChartFill::Unsupported));
    }

    #[test]
    fn a_lone_column_series_varies_its_colors_unless_told_not_to() {
        let palette: Vec<String> = DEFAULT_SERIES_COLORS[..3]
            .iter()
            .map(|color| color.to_string())
            .collect();
        assert_eq!(point_colors(&columns(1, None, Vec::new()), 0), palette);
        assert_eq!(point_colors(&columns(1, Some("1"), Vec::new()), 0), palette);
        assert!(point_colors(&columns(1, Some("0"), Vec::new()), 0).is_empty());
        assert!(point_colors(&columns(2, None, Vec::new()), 0).is_empty());

        let painted = columns(1, None, vec![red_point(Some("1"))]);
        assert_eq!(
            point_colors(&painted, 0),
            [
                "#FF0000",
                DEFAULT_SERIES_COLORS[0],
                DEFAULT_SERIES_COLORS[2]
            ]
        );
        let green = || {
            Node::el(
                "c:spPr",
                vec![Node::el(
                    "c:solidFill",
                    vec![Node::val("a:srgbClr", "00FF00")],
                )],
            )
        };
        assert!(point_colors(&columns(1, None, vec![green()]), 0).is_empty());
        let inherited = columns(
            1,
            None,
            vec![green(), Node::el("c:dPt", vec![Node::val("c:idx", "2")])],
        );
        assert_eq!(point_colors(&inherited, 0), ["#00FF00"]);
        let bare = columns(
            1,
            None,
            vec![Node::el("c:dPt", vec![Node::val("c:idx", "2")])],
        );
        assert_eq!(
            bare.plot_groups[0].series[0].points.as_ref().unwrap()[0].color,
            DEFAULT_SERIES_COLORS[2]
        );
    }

    /// A pie of `series` series whose values sit at `indexes`, varied by default.
    fn varied_pie(series: usize, indexes: &[usize], fill: Option<&str>) -> ChartSpace {
        let one = || {
            let points = indexes
                .iter()
                .map(|index| {
                    Node::el("c:pt", vec![Node::text("c:v", "1")]).attr("idx", &index.to_string())
                })
                .collect();
            let mut children = vec![Node::el("c:val", vec![Node::el("c:numCache", points)])];
            if let Some(fill) = fill {
                children.push(Node::el(
                    "c:spPr",
                    vec![Node::el("c:solidFill", vec![Node::val("a:srgbClr", fill)])],
                ));
            }
            Node::el("c:ser", children)
        };
        parse_chart_space(&Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![Node::el("c:pieChart", (0..series).map(|_| one()).collect())],
                )],
            )],
        ))
        .expect("chart space parses")
    }

    #[test]
    fn a_pie_series_fill_outranks_varied_colors() {
        let space = varied_pie(1, &[0, 1, 2], Some("00FF00"));
        let fills: Vec<String> = plot_chart(
            &PlotChart::from(&space),
            PlotRect {
                x: 0.0,
                y: 0.0,
                w: 300.0,
                h: 200.0,
            },
        )
        .into_iter()
        .filter_map(|op| match op {
            PlotOp::Path { fill, .. } => Some(fill),
            _ => None,
        })
        .collect();
        assert_eq!(fills, ["#00FF00"; 3]);
        let varied = varied_pie(1, &[0, 1, 2], None);
        assert_eq!(point_colors(&varied, 0), &DEFAULT_SERIES_COLORS[..3]);
    }

    #[test]
    fn varied_colours_never_cost_a_later_group_its_values() {
        let cache = |count: usize| {
            Node::el(
                "c:val",
                vec![Node::el(
                    "c:numCache",
                    (0..count)
                        .map(|index| {
                            Node::el("c:pt", vec![Node::text("c:v", "1")])
                                .attr("idx", &index.to_string())
                        })
                        .collect(),
                )],
            )
        };
        let space = parse_chart_space(&Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![
                        Node::el(
                            "c:pieChart",
                            vec![Node::el("c:ser", vec![cache(MAX_POINTS)])],
                        ),
                        Node::el("c:barChart", vec![Node::el("c:ser", vec![cache(60_000)])]),
                    ],
                )],
            )],
        ))
        .expect("chart space parses");
        let later = &space.plot_groups[1].series[0].values;
        assert_eq!(later.len(), 60_000);
        assert!(later.iter().all(|value| value.is_finite()));
        let coloured = space.plot_groups[0].series[0]
            .points
            .as_ref()
            .map_or(0, Vec::len);
        assert_eq!(coloured, MAX_CHART_POINTS - MAX_POINTS - 60_000);
    }

    #[test]
    fn varied_points_are_charged_to_the_point_budget() {
        let space = varied_pie(4, &[MAX_POINTS / 4 - 1], None);
        let series = &space.plot_groups[0].series;
        let generated: usize = series
            .iter()
            .map(|series| series.points.as_ref().map_or(0, Vec::len))
            .sum();
        let placed: usize = series.iter().map(|series| series.values.len()).sum();
        assert!(
            placed + generated <= MAX_CHART_POINTS,
            "{placed} + {generated}"
        );
        assert!(generated > 0);
    }

    #[test]
    fn a_varied_column_chart_paints_each_bar_and_lists_its_categories() {
        let space = columns(1, None, Vec::new());
        let ops = plot_chart(
            &PlotChart::from(&space),
            PlotRect {
                x: 0.0,
                y: 0.0,
                w: 400.0,
                h: 300.0,
            },
        );
        let fills: HashSet<&str> = ops
            .iter()
            .filter_map(|op| match op {
                PlotOp::Rect { fill, h, .. } if *h > 10.0 => Some(fill.as_str()),
                _ => None,
            })
            .collect();
        for color in &DEFAULT_SERIES_COLORS[..3] {
            assert!(fills.contains(color), "{color} bar missing from {fills:?}");
        }
        let texts: Vec<&str> = ops
            .iter()
            .filter_map(|op| match op {
                PlotOp::Text { text, .. } => Some(text.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(texts.iter().filter(|text| **text == "South").count(), 2);
        let swatches: HashSet<&str> = ops
            .iter()
            .filter_map(|op| match op {
                PlotOp::Rect { fill, h, .. } if *h < 10.0 => Some(fill.as_str()),
                _ => None,
            })
            .collect();
        assert_eq!(swatches.len(), 3, "one swatch colour per category");
    }

    /// A three-point line chart whose value axis writes `crossBetween` as given.
    fn line_chart_crossing(cross_between: Option<&str>) -> Node {
        let points = ["1", "2", "3"]
            .iter()
            .enumerate()
            .map(|(index, value)| {
                Node::el("c:pt", vec![Node::text("c:v", value)]).attr("idx", &index.to_string())
            })
            .collect();
        let series = Node::el(
            "c:ser",
            vec![
                Node::val("c:idx", "0"),
                Node::el("c:marker", vec![Node::val("c:symbol", "diamond")]),
                Node::el(
                    "c:val",
                    vec![Node::el("c:numRef", vec![Node::el("c:numCache", points)])],
                ),
            ],
        );
        let mut value_axis = vec![Node::val("c:axId", "2"), Node::val("c:crossAx", "1")];
        value_axis.extend(cross_between.map(|value| Node::val("c:crossBetween", value)));
        Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![
                        Node::el(
                            "c:lineChart",
                            vec![series, Node::val("c:axId", "1"), Node::val("c:axId", "2")],
                        ),
                        Node::el(
                            "c:catAx",
                            vec![Node::val("c:axId", "1"), Node::val("c:crossAx", "2")],
                        ),
                        Node::el("c:valAx", value_axis),
                    ],
                )],
            )],
        )
    }

    #[test]
    fn a_line_reads_where_its_points_cross_from_the_chart_xml() {
        let markers = |cross_between| {
            let space = parse_chart_space(&line_chart_crossing(cross_between)).expect("chart");
            let rect = PlotRect {
                x: 0.0,
                y: 0.0,
                w: 300.0,
                h: 200.0,
            };
            plot_chart(&PlotChart::from(&space), rect)
                .into_iter()
                .filter_map(|op| match op {
                    PlotOp::Path { x, w, h, .. } if (w - h).abs() < 0.01 => Some(x + w / 2.0),
                    _ => None,
                })
                .collect::<Vec<f64>>()
        };
        let on_ticks = markers(Some("midCat"));
        let mid_band = markers(None);
        assert_eq!(on_ticks.len(), 3);
        assert_eq!(mid_band, markers(Some("between")));
        let (tick_step, band) = (on_ticks[1] - on_ticks[0], mid_band[1] - mid_band[0]);
        assert!(
            (band / tick_step - 2.0 / 3.0).abs() < 1e-6,
            "{on_ticks:?} {mid_band:?}"
        );
        assert!((mid_band[0] - on_ticks[0] - band / 2.0).abs() < 1e-6);
    }

    #[test]
    fn a_gridline_reads_the_line_its_sp_pr_draws() {
        let gridlines = |kind: &str, line: Node| {
            Node::el(
                kind,
                vec![Node::el("c:spPr", vec![Node::el("a:ln", vec![line])])],
            )
        };
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![
                        Node::el("c:barChart", vec![Node::val("c:axId", "1")]),
                        Node::el(
                            "c:valAx",
                            vec![
                                Node::val("c:axId", "1"),
                                gridlines("c:majorGridlines", Node::el("a:noFill", Vec::new())),
                                gridlines(
                                    "c:minorGridlines",
                                    Node::el("a:solidFill", vec![Node::val("a:srgbClr", "112233")]),
                                ),
                            ],
                        ),
                    ],
                )],
            )],
        );
        let space = parse_chart_space(&space).expect("chart space parses");
        let axis = &space.axis_list.as_ref().expect("axes")[0];
        assert!(axis.major_gridlines && axis.minor_gridlines);
        assert!(
            axis.major_gridline_line
                .as_ref()
                .is_some_and(|line| line.none)
        );
        assert!(
            axis.minor_gridline_line
                .as_ref()
                .is_some_and(|line| !line.none)
        );
    }

    #[test]
    fn a_cache_places_its_points_at_the_index_they_name() {
        let cache = Node::el(
            "c:numCache",
            vec![
                Node::el("c:pt", vec![Node::text("c:v", "7")]).attr("idx", "1"),
                Node::el("c:pt", vec![Node::text("c:v", "9")]).attr("idx", "3"),
            ],
        );
        let mut budget = Budget::new();
        let values = parse_num_cache(Some(&cache), &mut budget);
        assert_eq!(values.len(), 4);
        assert!(values[0].is_nan() && values[2].is_nan());
        assert_eq!([values[1], values[3]], [7.0, 9.0]);
    }

    #[test]
    fn cached_values_decode_st_xstring_escapes() {
        let cache = Node::el(
            "c:numCache",
            vec![
                Node::el("c:pt", vec![Node::text("c:v", "_x0031_")]).attr("idx", "0"),
                Node::el("c:pt", vec![Node::text("c:v", "_x0032_")]).attr("idx", "1"),
            ],
        );
        assert_eq!(
            parse_num_cache(Some(&cache), &mut Budget::new()),
            [1.0, 2.0]
        );
        let (_, numbers) = parse_num_cache_with_strings(Some(&cache), &mut Budget::new());
        assert_eq!(numbers, [1.0, 2.0]);
        let strings = Node::el(
            "c:strCache",
            vec![
                Node::el("c:pt", vec![Node::text("c:v", "a_x000D_b")]).attr("idx", "0"),
                Node::el("c:pt", vec![Node::text("c:v", "_x005F_x0041_")]).attr("idx", "1"),
            ],
        );
        assert_eq!(
            parse_string_cache(Some(&strings), &mut Budget::new()),
            ["a\rb", "_x0041_"]
        );
    }

    /// A chart of `kind` whose cells hold 1, nothing, `#N/A` and 4.
    fn blank_chart(kind: &str, blanks: Option<Node>, extensions: Option<Node>) -> ChartSpace {
        let point = |index: &str, value: &str| {
            Node::el("c:pt", vec![Node::text("c:v", value)]).attr("idx", index)
        };
        let cache = vec![
            Node::val("c:ptCount", "4"),
            point("0", "1"),
            point("2", "#N/A"),
            point("3", "4"),
        ];
        let values = Node::el("c:val", vec![Node::el("c:numCache", cache)]);
        let series = Node::el("c:ser", vec![values]);
        let mut chart = vec![Node::el("c:plotArea", vec![Node::el(kind, vec![series])])];
        chart.extend(blanks);
        chart.extend(extensions);
        parse_chart_space(&Node::el("c:chartSpace", vec![Node::el("c:chart", chart)])).unwrap()
    }

    #[test]
    fn a_chart_says_how_it_shows_a_blank() {
        use ChartDisplayBlanksAs::{Gap, Span, Zero};
        let says = |kind: &str, blanks| blank_chart(kind, blanks, None).display_blanks_as;
        let element = |value| Some(Node::val("c:dispBlanksAs", value));
        assert_eq!(says("c:lineChart", None), None);
        assert_eq!(says("c:lineChart", element("gap")), Some(Gap));
        assert_eq!(says("c:lineChart", element("span")), Some(Span));
        assert_eq!(says("c:lineChart", element("zero")), Some(Zero));
        let bare = Node::el("c:dispBlanksAs", Vec::new());
        assert_eq!(says("c:lineChart", Some(bare)), Some(Zero));
        assert_eq!(says("c:area3DChart", element("gap")), None);
    }

    #[test]
    fn a_not_available_point_is_told_from_a_blank_unless_the_chart_shows_it_as_one() {
        let extensions = |switch| {
            let options = Node::el("c16r3:dataDisplayOptions16", vec![switch]);
            Node::el("c:extLst", vec![Node::el("c:ext", vec![options])])
        };
        let switch = |value| Some(extensions(Node::val("c16r3:dispNaAsBlank", value)));
        let bare = Node::el("c16r3:dispNaAsBlank", Vec::new());
        for (kind, extensions, positions) in [
            ("c:lineChart", None, vec![2]),
            ("c:lineChart", switch("0"), vec![2]),
            ("c:lineChart", switch("1"), Vec::new()),
            ("c:lineChart", Some(extensions(bare)), Vec::new()),
            ("c:area3DChart", None, Vec::new()),
        ] {
            let space = blank_chart(kind, None, extensions);
            let series = &space.plot_groups[0].series[0];
            assert_eq!(series.not_available_indices, positions);
            assert!(series.values[1].is_nan() && series.values[2].is_nan());
            assert_eq!([series.values[0], series.values[3]], [1.0, 4.0]);
        }
    }

    #[test]
    fn a_point_index_at_the_top_of_its_range_does_not_overflow() {
        let top = usize::MAX.to_string();
        let cache = Node::el(
            "c:numCache",
            vec![
                Node::el("c:pt", vec![Node::text("c:v", "7")]).attr("idx", "1"),
                Node::el("c:pt", vec![Node::text("c:v", "8")]).attr("idx", &top),
                Node::el("c:pt", vec![Node::text("c:v", "9")]),
            ],
        );
        let numbers = parse_num_cache(Some(&cache), &mut Budget::new());
        let strings = parse_string_cache(Some(&cache), &mut Budget::new());
        let (_, paired) = parse_num_cache_with_strings(Some(&cache), &mut Budget::new());
        assert_eq!(
            [numbers.len(), strings.len(), paired.len()],
            [MAX_POINTS; 3]
        );
        assert_eq!((numbers[1], strings[1].as_str()), (7.0, "7"));
    }

    #[test]
    fn a_cache_spans_no_more_than_its_declared_count_and_charges_its_gaps() {
        let cache = |count: &str| {
            Node::el(
                "c:numCache",
                vec![
                    Node::val("c:ptCount", count),
                    Node::el("c:pt", vec![Node::text("c:v", "7")]).attr("idx", "1"),
                    Node::el("c:pt", vec![Node::text("c:v", "9")]).attr("idx", "4"),
                ],
            )
        };
        let mut budget = Budget::new();
        let values = parse_num_cache(Some(&cache("3")), &mut budget);
        assert_eq!(values.len(), 2);
        assert!(values[0].is_nan() && values[1] == 7.0);
        assert_eq!(budget.point_cap(MAX_CHART_POINTS), MAX_CHART_POINTS - 2);

        let mut budget = Budget::new();
        assert_eq!(parse_num_cache(Some(&cache("5")), &mut budget).len(), 5);
        assert_eq!(budget.point_cap(MAX_CHART_POINTS), MAX_CHART_POINTS - 5);

        let mut budget = Budget::new();
        budget.spend_points(MAX_CHART_POINTS - 3);
        let values = parse_num_cache(Some(&cache("5")), &mut budget);
        assert_eq!(values.len(), 3);
        assert_eq!(values[1], 7.0);
        assert_eq!(budget.point_cap(MAX_CHART_POINTS), 0);
    }

    /// A column chart of `series` series, each caching a single point at
    /// `index` under a `c:ptCount` of `count`.
    fn outlying_points(series: usize, count: &str, index: &str) -> ChartSpace {
        let cache = |name: &str, value: &str| {
            Node::el(
                name,
                vec![
                    Node::val("c:ptCount", count),
                    Node::el("c:pt", vec![Node::text("c:v", value)]).attr("idx", index),
                ],
            )
        };
        let one = || {
            Node::el(
                "c:ser",
                vec![
                    Node::el("c:cat", vec![cache("c:strCache", "x")]),
                    Node::el("c:val", vec![cache("c:numCache", "1")]),
                ],
            )
        };
        let mut group = vec![Node::val("c:varyColors", "0")];
        group.extend((0..series).map(|_| one()));
        parse_chart_space(&plot_area(Node::el("c:barChart", group))).expect("chart space parses")
    }

    #[test]
    fn limits_count_each_cut_point_once_across_category_and_value_caches() {
        let truncated = outlying_points(1, "100001", "100000");
        assert_eq!(truncated.omitted_points, 1);
        let exhausted = outlying_points(3, "100000", "99999");
        assert_eq!(exhausted.omitted_points, 2);
        let series = outlying_points(MAX_CHART_SERIES + 2, "1", "0");
        assert_eq!(series.omitted_series, 2);
        assert_eq!(series.omitted_points, 2);
    }

    #[test]
    fn an_outlying_point_index_allocates_within_the_chart_budget() {
        for (count, index) in [("100000", "99999"), ("4294967295", "4294967294")] {
            let space = outlying_points(16, count, index);
            let slots: usize = space
                .plot_groups
                .iter()
                .flat_map(|group| &group.series)
                .map(|series| series.categories.capacity() + series.values.capacity())
                .sum();
            assert!(slots <= MAX_CHART_POINTS, "{count}/{index}: {slots} slots");
            let ops = plot_chart(
                &PlotChart::from(&space),
                PlotRect {
                    x: 0.0,
                    y: 0.0,
                    w: 400.0,
                    h: 300.0,
                },
            );
            assert!(!ops.is_empty(), "{count}/{index}");
        }
    }

    #[test]
    fn a_full_scatter_x_cache_labels_its_categories_within_three_times_the_budget() {
        let cache = |name: &str| {
            Node::el(
                name,
                vec![Node::el(
                    "c:numCache",
                    vec![
                        Node::val("c:ptCount", "100000"),
                        Node::el("c:pt", vec![Node::text("c:v", "1")]).attr("idx", "99999"),
                    ],
                )],
            )
        };
        let series = (0..16).map(|_| Node::el("c:ser", vec![cache("c:xVal"), cache("c:yVal")]));
        let space = parse_chart_space(&plot_area(Node::el("c:scatterChart", series.collect())))
            .expect("chart space parses");
        let series = &space.plot_groups[0].series;
        let slots: usize = series
            .iter()
            .chain(&space.series)
            .map(|series| {
                series.categories.capacity()
                    + series.values.capacity()
                    + series.x_values.as_ref().map_or(0, Vec::capacity)
            })
            .sum();
        assert_eq!(series[0].values.len(), MAX_POINTS);
        assert_eq!(series[0].categories.len(), MAX_POINTS);
        assert!(slots <= 3 * MAX_CHART_POINTS, "{slots} slots");
    }

    #[test]
    fn a_sparse_series_draws_its_missing_point_as_an_empty_category() {
        let cache = |name: &str, points: &[(&str, &str)]| {
            let mut children = vec![Node::val("c:ptCount", "3")];
            children.extend(points.iter().map(|(index, value)| {
                Node::el("c:pt", vec![Node::text("c:v", value)]).attr("idx", index)
            }));
            Node::el(name, children)
        };
        let space = parse_chart_space(&plot_area(Node::el(
            "c:barChart",
            vec![
                Node::val("c:varyColors", "0"),
                Node::el(
                    "c:ser",
                    vec![
                        Node::el(
                            "c:cat",
                            vec![cache(
                                "c:strCache",
                                &[("0", "North"), ("1", "South"), ("2", "East")],
                            )],
                        ),
                        Node::el(
                            "c:val",
                            vec![cache("c:numCache", &[("0", "3"), ("2", "2")])],
                        ),
                    ],
                ),
            ],
        )))
        .expect("chart space parses");
        let ops = plot_chart(
            &PlotChart::from(&space),
            PlotRect {
                x: 0.0,
                y: 0.0,
                w: 400.0,
                h: 300.0,
            },
        );
        let bars = ops
            .iter()
            .filter(|op| match op {
                PlotOp::Rect { fill, h, .. } => fill == DEFAULT_SERIES_COLORS[0] && *h > 10.0,
                _ => false,
            })
            .count();
        assert_eq!(bars, 2);
        for label in ["North", "South", "East"] {
            assert!(
                ops.iter()
                    .any(|op| matches!(op, PlotOp::Text { text, .. } if text == label)),
                "{label}"
            );
        }
    }

    #[test]
    fn every_examined_point_costs_budget_even_when_it_yields_nothing() {
        let cache = Node::el(
            "c:numCache",
            vec![
                Node::el("c:pt", vec![Node::text("c:v", "nonsense")]),
                Node::el("c:pt", vec![Node::text("c:v", "1")]),
                Node::el("c:pt", Vec::new()),
            ],
        );
        let mut budget = Budget::new();
        assert_eq!(parse_num_cache(Some(&cache), &mut budget), [1.0]);
        assert_eq!(budget.point_cap(MAX_CHART_POINTS), MAX_CHART_POINTS - 3);

        let chart = Node::el(
            "c:pieChart",
            vec![Node::el(
                "c:ser",
                vec![
                    Node::el("c:dPt", vec![Node::val("c:idx", "-1")]),
                    Node::el("c:dPt", vec![Node::val("c:idx", "1")]),
                ],
            )],
        );
        let mut budget = Budget::new();
        let series = parse_series(&chart, None, &[], &mut budget);
        assert_eq!(series[0].points.as_ref().unwrap().len(), 1);
        assert_eq!(budget.point_cap(MAX_CHART_POINTS), MAX_CHART_POINTS - 2);
    }

    #[test]
    fn the_point_budget_is_shared_across_every_cache_in_one_chart() {
        let mut budget = Budget::new();
        assert_eq!(budget.point_cap(MAX_POINTS), MAX_POINTS);
        budget.spend_points(MAX_CHART_POINTS - 5);
        assert_eq!(budget.point_cap(MAX_POINTS), 5);
        budget.spend_points(9);
        assert_eq!(budget.point_cap(MAX_POINTS), 0);
    }

    #[test]
    fn data_labels_count_from_either_placement_and_deletion_switches_them_off() {
        fn shows(group_labels: Option<Node>, series_labels: Option<Node>) -> bool {
            let mut series = Vec::new();
            series.extend(series_labels);
            let mut bar = vec![Node::val("c:barDir", "col"), Node::el("c:ser", series)];
            bar.extend(group_labels);
            let space = Node::el(
                "c:chartSpace",
                vec![Node::el(
                    "c:chart",
                    vec![Node::el("c:plotArea", vec![Node::el("c:barChart", bar)])],
                )],
            );
            parse_chart_space(&space)
                .expect("chart space parses")
                .plot_groups[0]
                .show_data_labels
        }
        let shown = || Node::el("c:dLbls", vec![Node::val("c:showVal", "1")]);
        let deleted = || Node::el("c:dLbls", vec![Node::val("c:delete", "1")]);

        assert!(shows(Some(shown()), None));
        assert!(shows(None, Some(shown())));
        assert!(shows(Some(deleted()), Some(shown())));
        assert!(!shows(None, None));
        assert!(!shows(Some(deleted()), None));
        assert!(!shows(None, Some(deleted())));
    }

    #[test]
    fn data_label_cascade_stays_scoped_to_group_series_and_point() {
        let labels = Node::el(
            "c:dLbls",
            vec![
                Node::val("c:showVal", "1"),
                Node::el(
                    "c:dLbl",
                    vec![Node::val("c:idx", "1"), Node::val("c:delete", "1")],
                ),
            ],
        );
        let deleted = Node::el("c:dLbls", vec![Node::val("c:delete", "1")]);
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![Node::el(
                        "c:barChart",
                        vec![
                            Node::val("c:barDir", "col"),
                            Node::el("c:ser", vec![labels]),
                            Node::el("c:ser", Vec::new()),
                            Node::el("c:ser", vec![deleted]),
                        ],
                    )],
                )],
            )],
        );

        let group = &parse_chart_space(&space)
            .expect("chart space parses")
            .plot_groups[0];

        assert!(group.data_labels.is_none());
        let first = group.series[0].data_labels.as_ref().unwrap();
        assert_eq!(first.show_value, Some(true));
        let points = first.points.as_ref().unwrap();
        assert_eq!(points[0].index, Some(1.0));
        assert_eq!(points[0].labels.delete, Some(true));
        assert!(group.series[1].data_labels.is_none());
        assert_eq!(
            group.series[2].data_labels.as_ref().unwrap().delete,
            Some(true)
        );
    }

    #[test]
    fn group_data_labels_remain_defaults_for_an_unset_series() {
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![Node::el(
                        "c:barChart",
                        vec![
                            Node::val("c:barDir", "col"),
                            Node::el("c:ser", Vec::new()),
                            Node::el(
                                "c:dLbls",
                                vec![Node::val("c:showVal", "1"), Node::val("c:showCatName", "0")],
                            ),
                        ],
                    )],
                )],
            )],
        );

        let group = &parse_chart_space(&space)
            .expect("chart space parses")
            .plot_groups[0];

        let labels = group.data_labels.as_ref().unwrap();
        assert_eq!(labels.show_value, Some(true));
        assert_eq!(labels.show_category_name, Some(false));
        assert!(group.series[0].data_labels.is_none());
    }

    /// A numeric cache of `values` wrapped in `wrapper`.
    fn num_cache(wrapper: &str, values: &[f64]) -> Node {
        Node::el(
            wrapper,
            vec![Node::el(
                "c:numCache",
                values
                    .iter()
                    .map(|value| Node::el("c:pt", vec![Node::text("c:v", &value.to_string())]))
                    .collect(),
            )],
        )
    }

    fn plot_area(group: Node) -> Node {
        Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el("c:plotArea", vec![group])],
            )],
        )
    }

    #[test]
    fn a_pair_of_large_series_retains_all_values() {
        let values = vec![3.0; 5_001];
        let series = || Node::el("c:ser", vec![num_cache("c:val", &values)]);
        let chart = plot_area(Node::el("c:lineChart", vec![series(), series()]));
        let space = parse_chart_space(&chart).unwrap();
        assert_eq!((space.omitted_series, space.omitted_points), (0, 0));
        assert_eq!(space.plot_groups[0].series.len(), 2);
        for series in &space.plot_groups[0].series {
            assert_eq!(series.values, values);
        }
    }

    #[test]
    fn a_truncated_series_accounts_for_every_point() {
        let count = MAX_POINTS + 7;
        let series = Node::el("c:ser", vec![num_cache("c:val", &vec![1.0; count])]);
        let space = parse_chart_space(&plot_area(Node::el("c:lineChart", vec![series]))).unwrap();
        assert_eq!(space.omitted_points, 7);
        assert_eq!(space.series[0].values.len() + space.omitted_points, count);
    }

    #[test]
    fn a_blank_before_the_limit_does_not_hide_the_cut() {
        let mut values = vec![1.0; MAX_POINTS + 2];
        values[MAX_POINTS - 1] = f64::NAN;
        let series = Node::el("c:ser", vec![num_cache("c:val", &values)]);
        let space = parse_chart_space(&plot_area(Node::el("c:lineChart", vec![series]))).unwrap();
        assert_eq!(
            space.series[0].values.len() + space.omitted_points,
            values.len()
        );
    }

    #[test]
    fn scatter_counts_a_missing_coordinate_once() {
        let mut budget = Budget::new();
        budget.spend_points(MAX_CHART_POINTS - 4);
        let series = Node::el(
            "c:ser",
            vec![
                num_cache("c:xVal", &[1.0, 2.0, 3.0]),
                num_cache("c:yVal", &[4.0, 5.0, 6.0]),
            ],
        );
        let chart = Node::el("c:scatterChart", vec![series]);
        let parsed = parse_series(&chart, None, &[], &mut budget);
        assert_eq!(parsed[0].values, [4.0]);
        assert_eq!(budget.omitted_points, 2);
    }

    #[test]
    fn a_scatter_series_reads_its_x_and_y_values() {
        let space = parse_chart_space(&plot_area(Node::el(
            "c:scatterChart",
            vec![
                Node::val("c:scatterStyle", "smoothMarker"),
                Node::el(
                    "c:ser",
                    vec![
                        num_cache("c:xVal", &[1.0, 4.0]),
                        num_cache("c:yVal", &[10.0, 20.0]),
                    ],
                ),
            ],
        )))
        .expect("chart space parses");
        let group = &space.plot_groups[0];
        assert_eq!(group.chart_type.as_deref(), Some("scatter"));
        assert_eq!(group.scatter_style.as_deref(), Some("smoothMarker"));
        assert_eq!(group.series[0].values, [10.0, 20.0]);
        assert_eq!(
            group.series[0].x_values.as_deref(),
            Some([1.0, 4.0].as_ref())
        );
    }

    #[test]
    fn a_title_without_text_takes_the_name_of_the_only_series() {
        let named = |name: &str| {
            Node::el(
                "c:ser",
                vec![
                    Node::el("c:tx", vec![Node::text("c:v", name)]),
                    num_cache("c:val", &[1.0]),
                ],
            )
        };
        let title = |automatic: Option<&str>, element: Option<Node>, plots: Vec<Node>| {
            let mut nodes: Vec<Node> = element.into_iter().collect();
            nodes.extend(automatic.map(|value| Node::val("c:autoTitleDeleted", value)));
            nodes.push(Node::el("c:plotArea", plots));
            parse_chart_space(&Node::el("c:chartSpace", vec![Node::el("c:chart", nodes)]))
                .unwrap()
                .title
        };
        let empty = || Some(Node::el("c:title", vec![Node::val("c:overlay", "0")]));
        let bars =
            |names: &[&str]| Node::el("c:barChart", names.iter().map(|name| named(name)).collect());
        let sales = Some("Sales".to_owned());

        assert_eq!(title(Some("0"), empty(), vec![bars(&["Sales"])]), sales);
        assert_eq!(title(None, empty(), vec![bars(&["Sales"])]), sales);
        assert_eq!(title(Some("0"), None, vec![bars(&["Sales"])]), sales);
        assert_eq!(title(None, None, vec![bars(&["Sales"])]), None);
        assert_eq!(title(Some("1"), None, vec![bars(&["Sales"])]), None);
        assert_eq!(title(Some("0"), None, vec![bars(&["A", "B"])]), None);
        assert_eq!(
            title(Some("0"), empty(), vec![bars(&["A", "B"])]).as_deref(),
            Some("Chart Title")
        );
        assert_eq!(
            title(Some("0"), None, vec![bars(&["A"]), bars(&["B"])]),
            None
        );
        assert_eq!(
            title(Some("0"), empty(), vec![bars(&[""])]).as_deref(),
            Some("Chart Title")
        );
        assert_eq!(title(Some("0"), None, vec![bars(&[""])]), None);
        let pie = Node::el("c:pieChart", vec![named("Sales"), named("Hidden")]);
        assert_eq!(title(Some("0"), None, vec![pie]), sales);
    }

    #[test]
    fn an_empty_title_over_a_series_named_by_a_blank_cell_stays_empty() {
        let title = |name: Vec<Node>| {
            let mut series = name;
            series.push(num_cache("c:val", &[1.0]));
            let bars = Node::el("c:barChart", vec![Node::el("c:ser", series)]);
            let mut space = plot_area(bars);
            let empty = Node::el("c:title", vec![Node::val("c:overlay", "0")]);
            space.children[0].children.insert(0, empty);
            parse_chart_space(&space).unwrap().title
        };
        let blank = Node::el("c:strCache", vec![Node::val("c:ptCount", "1")]);
        let cell = Node::el("c:strRef", vec![Node::text("c:f", "Sheet1!$A$2"), blank]);
        assert_eq!(title(vec![Node::el("c:tx", vec![cell])]), None);
        assert_eq!(title(Vec::new()).as_deref(), Some("Chart Title"));
    }

    #[test]
    fn a_typed_title_without_paragraph_defaults_is_as_large_as_the_charts_text() {
        let size = |properties: Vec<Node>| {
            let mut paragraph = properties;
            paragraph.push(Node::el("a:r", vec![Node::text("a:t", "Revenue")]));
            let rich = Node::el("c:rich", vec![Node::el("a:p", paragraph)]);
            let title = Node::el("c:title", vec![Node::el("c:tx", vec![rich])]);
            let default = Node::el("a:defRPr", Vec::new()).attr("sz", "1800");
            let bars = Node::el("c:barChart", vec![Node::val("c:barDir", "col")]);
            let mut space = plot_area(bars);
            space.children[0].children.insert(0, title);
            space.children.push(Node::el("c:txPr", vec![default]));
            let title_text = parse_chart_space(&space).unwrap().title_text;
            title_text.and_then(|style| style.size_pt)
        };
        let defaults = Node::el("a:pPr", vec![Node::el("a:defRPr", Vec::new())]);
        assert_eq!(size(Vec::new()), Some(18.0));
        assert_eq!(size(vec![defaults]), None);
    }

    #[test]
    fn a_scatter_series_with_text_x_values_counts_its_points() {
        let texts = Node::el(
            "c:xVal",
            vec![Node::el(
                "c:strCache",
                vec![
                    Node::val("c:ptCount", "3"),
                    Node::el("c:pt", vec![Node::text("c:v", "1st Qtr")]).attr("idx", "0"),
                    Node::el("c:pt", vec![Node::text("c:v", "3rd Qtr")]).attr("idx", "2"),
                ],
            )],
        );
        let series = Node::el("c:ser", vec![texts, num_cache("c:yVal", &[8.0, 3.0, 1.0])]);
        let space =
            parse_chart_space(&plot_area(Node::el("c:scatterChart", vec![series]))).unwrap();
        let series = &space.plot_groups[0].series[0];
        assert_eq!(series.x_values.as_deref(), Some([1.0, 2.0, 3.0].as_ref()));
        assert_eq!(series.categories, ["1st Qtr", "", "3rd Qtr"]);
    }

    #[test]
    fn a_stated_chart_holds_neither_a_made_title_nor_points_for_text_x_values() {
        let texts = |wrap: &str| {
            let point = Node::el("c:pt", vec![Node::text("c:v", "North")]).attr("idx", "0");
            Node::el(wrap, vec![Node::el("c:strCache", vec![point])])
        };
        let ser = |mut nodes: Vec<Node>| {
            nodes.push(num_cache("c:yVal", &[8.0]));
            Node::el("c:ser", nodes)
        };
        let named = Node::el("c:tx", vec![Node::text("c:v", "Sales")]);
        for nodes in [
            vec![named.clone(), texts("c:xVal")],
            vec![named, texts("c:cat"), texts("c:xVal")],
        ] {
            let categories = nodes.len() - 2;
            let mut space = plot_area(Node::el("c:scatterChart", vec![ser(nodes)]));
            let empty = Node::el("c:title", vec![Node::val("c:overlay", "0")]);
            space.children[0].children.insert(0, empty);

            let drawn = parse_chart_space(&space).unwrap();
            assert_eq!(drawn.title.as_deref(), Some("Sales"));
            let series = &drawn.plot_groups[0].series[0];
            assert_eq!(series.x_values.as_deref(), Some([1.0].as_ref()));
            assert_eq!(series.categories, ["North"]);

            let stated = parse_stated_chart_space(&space).unwrap();
            assert_eq!(stated.title, None);
            let series = &stated.plot_groups[0].series[0];
            assert_eq!(series.x_values, None);
            assert_eq!(series.categories.len(), categories);
            assert_eq!(stated.series[0].categories.len(), categories);
        }
    }

    #[test]
    fn a_scatter_x_cache_is_charged_once_when_it_also_supplies_categories() {
        let chart = Node::el(
            "c:scatterChart",
            vec![Node::el(
                "c:ser",
                vec![
                    num_cache("c:xVal", &[1.0, 4.0]),
                    num_cache("c:yVal", &[10.0, 20.0]),
                ],
            )],
        );
        let mut budget = Budget::new();
        budget.spend_points(MAX_CHART_POINTS - 4);

        let series = parse_series(&chart, None, &[], &mut budget);

        assert_eq!(series[0].categories, ["1", "4"]);
        assert_eq!(series[0].values, [10.0, 20.0]);
        assert_eq!(series[0].x_values.as_deref(), Some([1.0, 4.0].as_ref()));
        assert_eq!(budget.point_cap(MAX_CHART_POINTS), 0);
    }

    #[test]
    fn a_bubble_series_reads_its_sizes_and_the_group_scale() {
        let space = parse_chart_space(&plot_area(Node::el(
            "c:bubbleChart",
            vec![
                Node::val("c:bubbleScale", "150"),
                Node::val("c:sizeRepresents", "w"),
                Node::el(
                    "c:ser",
                    vec![
                        num_cache("c:xVal", &[1.0, 2.0]),
                        num_cache("c:yVal", &[3.0, 4.0]),
                        num_cache("c:bubbleSize", &[5.0, 9.0]),
                    ],
                ),
            ],
        )))
        .expect("chart space parses");
        let group = &space.plot_groups[0];
        assert_eq!(group.bubble_scale, Some(150.0));
        assert_eq!(group.size_represents.as_deref(), Some("w"));
        assert_eq!(
            group.series[0].bubble_sizes.as_deref(),
            Some([5.0, 9.0].as_ref())
        );
    }

    #[test]
    fn family_switches_parse_off_their_own_plot_group() {
        let radar = parse_chart_space(&plot_area(Node::el(
            "c:radarChart",
            vec![Node::val("c:radarStyle", "filled")],
        )))
        .expect("parses");
        assert_eq!(radar.plot_groups[0].radar_style.as_deref(), Some("filled"));
        let surface = parse_chart_space(&plot_area(Node::el(
            "c:surface3DChart",
            vec![Node::val("c:wireframe", "1")],
        )))
        .expect("parses");
        assert_eq!(
            surface.plot_groups[0].chart_type.as_deref(),
            Some("surface")
        );
        assert_eq!(surface.plot_groups[0].wireframe, Some(true));
        let stock = parse_chart_space(&plot_area(Node::el(
            "c:stockChart",
            vec![
                Node::el("c:hiLowLines", Vec::new()),
                Node::el("c:upDownBars", Vec::new()),
            ],
        )))
        .expect("parses");
        assert!(stock.plot_groups[0].hi_low_lines);
        assert!(stock.plot_groups[0].up_down_bars);
    }

    #[test]
    fn data_label_switches_and_per_point_overrides_parse() {
        let labels = Node::el(
            "c:dLbls",
            vec![
                Node::el(
                    "c:dLbl",
                    vec![
                        Node::val("c:idx", "1"),
                        Node::val("c:showVal", "0"),
                        Node::val("c:showCatName", "1"),
                    ],
                ),
                Node::el("c:numFmt", Vec::new()).attr("formatCode", "0.0%"),
                Node::val("c:dLblPos", "outEnd"),
                Node::text("c:separator", "; "),
                Node::val("c:showVal", "1"),
                Node::val("c:showPercent", "1"),
                Node::val("c:showLegendKey", "0"),
            ],
        );
        let space = parse_chart_space(&plot_area(Node::el(
            "c:pieChart",
            vec![Node::el("c:ser", vec![labels])],
        )))
        .expect("chart space parses");
        let parsed = space.plot_groups[0].series[0]
            .data_labels
            .as_ref()
            .expect("labels parse");
        assert_eq!(parsed.show_value, Some(true));
        assert_eq!(parsed.show_percent, Some(true));
        assert_eq!(parsed.show_legend_key, Some(false));
        assert_eq!(parsed.show_series_name, None);
        assert_eq!(parsed.number_format.as_deref(), Some("0.0%"));
        assert_eq!(parsed.position.as_deref(), Some("outEnd"));
        assert_eq!(parsed.separator.as_deref(), Some("; "));
        let points = parsed.points.as_ref().expect("point overrides parse");
        assert_eq!(points[0].index, Some(1.0));
        assert_eq!(points[0].labels.show_value, Some(false));
        assert_eq!(points[0].labels.show_category_name, Some(true));
        assert!(points[0].labels.points.is_none());
    }

    /// Format codes are `ST_Xstring` wherever a chart holds one: the value
    /// cache's `c:formatCode` and a `c:numFmt@formatCode` on labels or an axis
    /// read decoded, and a literal escape written with `_x005F_` reads literal.
    #[test]
    fn chart_format_codes_read_their_xstring_escapes() {
        let series = Node::el(
            "c:ser",
            vec![
                Node::el(
                    "c:dLbls",
                    vec![Node::el("c:numFmt", Vec::new()).attr("formatCode", "0_x005F_x0041_0")],
                ),
                Node::el(
                    "c:val",
                    vec![Node::el(
                        "c:numRef",
                        vec![
                            Node::text("c:f", "Sheet1!$B$2:$B$3"),
                            Node::el(
                                "c:numCache",
                                vec![
                                    Node::text("c:formatCode", r"mmm\_x000a_yyyy"),
                                    Node::val("c:ptCount", "1"),
                                    Node::el("c:pt", vec![Node::text("c:v", "1")]).attr("idx", "0"),
                                ],
                            ),
                        ],
                    )],
                ),
            ],
        );
        let space = parse_chart_space(&Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![
                        Node::el("c:barChart", vec![series]),
                        Node::el(
                            "c:valAx",
                            vec![
                                Node::val("c:axId", "1"),
                                Node::el("c:numFmt", Vec::new()).attr("formatCode", "0_x0001_"),
                            ],
                        ),
                    ],
                )],
            )],
        ))
        .expect("chart space parses");
        let series = &space.plot_groups[0].series[0];
        assert_eq!(series.value_format.as_deref(), Some("mmm\\\nyyyy"));
        assert_eq!(
            series
                .data_labels
                .as_ref()
                .and_then(|labels| labels.number_format.as_deref()),
            Some("0_x0041_0")
        );
        assert_eq!(
            space.axis_list.as_ref().unwrap()[0]
                .number_format
                .as_deref(),
            Some("0\u{1}")
        );
    }

    #[test]
    fn text_properties_parse_at_chart_axis_and_legend_scope() {
        let text_properties = |size: &str| {
            Node::el(
                "c:txPr",
                vec![Node::el(
                    "a:p",
                    vec![Node::el(
                        "a:pPr",
                        vec![
                            Node::el(
                                "a:defRPr",
                                vec![
                                    Node::el("a:solidFill", vec![Node::val("a:srgbClr", "FF0000")]),
                                    Node::el("a:latin", Vec::new()).attr("typeface", "Georgia"),
                                ],
                            )
                            .attr("sz", size)
                            .attr("b", "1")
                            .attr("i", "1"),
                        ],
                    )],
                )],
            )
        };
        let space = Node::el(
            "c:chartSpace",
            vec![
                text_properties("1400"),
                Node::el(
                    "c:chart",
                    vec![
                        Node::el("c:legend", vec![text_properties("900")]),
                        Node::el(
                            "c:plotArea",
                            vec![
                                Node::el("c:barChart", vec![Node::val("c:barDir", "col")]),
                                Node::el(
                                    "c:valAx",
                                    vec![
                                        Node::val("c:axId", "1"),
                                        Node::el("c:majorGridlines", Vec::new()),
                                        text_properties("800"),
                                    ],
                                ),
                            ],
                        ),
                    ],
                ),
            ],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        let chart_text = parsed.text.expect("chart text parses");
        assert_eq!(chart_text.size_pt, Some(14.0));
        assert_eq!(chart_text.font.as_deref(), Some("Georgia"));
        assert_eq!(chart_text.bold, Some(true));
        assert_eq!(chart_text.italic, Some(true));
        assert_eq!(chart_text.color.as_deref(), Some("#FF0000"));
        assert_eq!(parsed.legend.unwrap().text.unwrap().size_pt, Some(9.0));
        let axis = &parsed.axis_list.unwrap()[0];
        assert!(axis.major_gridlines);
        assert!(!axis.minor_gridlines);
        assert_eq!(axis.text.as_ref().unwrap().size_pt, Some(8.0));
    }

    #[test]
    fn a_title_run_overrides_the_paragraph_default_it_sits_under() {
        let title = Node::el(
            "c:title",
            vec![
                Node::el(
                    "c:tx",
                    vec![Node::el(
                        "c:rich",
                        vec![Node::el(
                            "a:p",
                            vec![Node::el(
                                "a:r",
                                vec![
                                    Node::el("a:rPr", Vec::new()).attr("spc", "600"),
                                    Node::text("a:t", "Revenue"),
                                ],
                            )],
                        )],
                    )],
                ),
                Node::el(
                    "c:txPr",
                    vec![Node::el(
                        "a:p",
                        vec![Node::el(
                            "a:pPr",
                            vec![
                                Node::el(
                                    "a:defRPr",
                                    vec![
                                        Node::el("a:latin", Vec::new()).attr("typeface", "+mj-lt"),
                                    ],
                                )
                                .attr("spc", "300")
                                .attr("i", "1"),
                            ],
                        )],
                    )],
                ),
            ],
        );
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![
                    title,
                    Node::el(
                        "c:plotArea",
                        vec![Node::el("c:barChart", vec![Node::val("c:barDir", "col")])],
                    ),
                ],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title.as_deref(), Some("Revenue"));
        let text = parsed.title_text.expect("title text parses");
        assert_eq!(text.spacing_pt, Some(6.0));
        assert_eq!(text.italic, Some(true));
        assert_eq!(text.font.as_deref(), Some("+mj-lt"));
    }

    #[test]
    fn an_axis_title_is_not_taken_for_a_missing_chart_title() {
        let axis_title = Node::el(
            "c:title",
            vec![Node::el(
                "c:tx",
                vec![Node::el(
                    "c:rich",
                    vec![Node::el(
                        "a:p",
                        vec![Node::el("a:r", vec![Node::text("a:t", "Revenue ($M)")])],
                    )],
                )],
            )],
        );
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![
                    Node::val("c:autoTitleDeleted", "1"),
                    Node::el(
                        "c:plotArea",
                        vec![
                            Node::el("c:barChart", vec![Node::val("c:barDir", "col")]),
                            Node::el("c:valAx", vec![Node::val("c:axId", "2"), axis_title]),
                        ],
                    ),
                ],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title, None);
        assert!(parsed.title_text.is_none());
        assert_eq!(
            parsed.axis_list.unwrap()[0].title.as_deref(),
            Some("Revenue ($M)")
        );
    }

    fn rich_title(text: &str) -> Node {
        Node::el(
            "c:title",
            vec![Node::el("c:rich", vec![Node::text("a:t", text)])],
        )
    }

    #[test]
    fn chart_and_axis_titles_are_kept() {
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![
                    Node::el(
                        "c:plotArea",
                        vec![
                            Node::el("c:lineChart", Vec::new()),
                            Node::el(
                                "c:catAx",
                                vec![Node::val("c:axId", "1"), rich_title("Month")],
                            ),
                            Node::el(
                                "c:valAx",
                                vec![Node::val("c:axId", "2"), rich_title("Revenue")],
                            ),
                        ],
                    ),
                    rich_title("Sales"),
                ],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title.as_deref(), Some("Sales"));
        let axes = parsed.axis_list.unwrap();
        assert_eq!(axes[0].title.as_deref(), Some("Month"));
        assert_eq!(axes[1].title.as_deref(), Some("Revenue"));
    }

    #[test]
    fn chart_title_is_found_in_alternate_content() {
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![
                    Node::el(
                        "mc:AlternateContent",
                        vec![
                            Node::el("mc:Choice", vec![rich_title("Sales")]),
                            Node::el("mc:Fallback", vec![rich_title("Legacy")]),
                        ],
                    ),
                    Node::el("c:plotArea", vec![Node::el("c:lineChart", Vec::new())]),
                ],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title.as_deref(), Some("Sales"));
    }

    #[test]
    fn chart_title_is_found_in_fallback_when_choice_has_no_title() {
        let choice = Node::el("mc:Choice", vec![Node::val("c:autoTitleDeleted", "1")]);
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![
                    Node::el(
                        "mc:AlternateContent",
                        vec![choice, Node::el("mc:Fallback", vec![rich_title("Legacy")])],
                    ),
                    Node::el("c:plotArea", vec![Node::el("c:lineChart", Vec::new())]),
                ],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title.as_deref(), Some("Legacy"));
    }

    #[test]
    fn an_axis_title_in_a_wrapped_plot_area_leaves_the_chart_untitled() {
        let plot_area = Node::el(
            "c:plotArea",
            vec![
                Node::el("c:lineChart", Vec::new()),
                Node::el(
                    "c:valAx",
                    vec![Node::val("c:axId", "2"), rich_title("Revenue")],
                ),
            ],
        );
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "mc:AlternateContent",
                    vec![Node::el("mc:Choice", vec![plot_area])],
                )],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title, None);
        assert!(parsed.title_text.is_none());
        assert_eq!(
            parsed.axis_list.unwrap()[0].title.as_deref(),
            Some("Revenue")
        );
    }

    #[test]
    fn chart_title_is_found_on_a_chart_root() {
        let chart = Node::el(
            "c:chart",
            vec![
                rich_title("Sales"),
                Node::el("c:plotArea", vec![Node::el("c:lineChart", Vec::new())]),
            ],
        );
        let parsed = parse_chart_space(&chart).expect("chart root parses");
        assert_eq!(parsed.title.as_deref(), Some("Sales"));
    }

    #[test]
    fn chart_title_is_found_on_a_chart_wrapped_in_alternate_content() {
        let chart = Node::el(
            "c:chart",
            vec![
                rich_title("Sales"),
                Node::el(
                    "c:plotArea",
                    vec![Node::el("c:barChart", vec![Node::val("c:barDir", "bar")])],
                ),
            ],
        );
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "mc:AlternateContent",
                vec![Node::el("mc:Choice", vec![chart])],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title.as_deref(), Some("Sales"));
    }

    #[test]
    fn chart_title_is_found_after_an_empty_chart_sibling() {
        let space = Node::el(
            "c:chartSpace",
            vec![
                Node::el("x:chart", Vec::new()),
                Node::el(
                    "c:chart",
                    vec![
                        rich_title("Sales"),
                        Node::el("c:plotArea", vec![Node::el("c:lineChart", Vec::new())]),
                    ],
                ),
            ],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title.as_deref(), Some("Sales"));
    }

    #[test]
    fn a_title_outside_the_plot_area_is_still_read_in_document_order() {
        let title = Node::el("x:title", vec![Node::text("x:v", "Metadata")]);
        let extensions = Node::el("c:extLst", vec![Node::el("c:ext", vec![title])]);
        let chart = Node::el(
            "c:chart",
            vec![
                Node::el("c:plotArea", vec![Node::el("c:lineChart", Vec::new())]),
                Node::el("c:legend", vec![extensions]),
            ],
        );
        let parsed = parse_chart_space(&chart).expect("chart root parses");
        assert_eq!(parsed.title.as_deref(), Some("Metadata"));
    }

    #[test]
    fn a_chart_keeps_its_own_title_before_a_later_chart_sibling() {
        let plot_area = Node::el(
            "mc:AlternateContent",
            vec![Node::el(
                "mc:Choice",
                vec![Node::el(
                    "c:plotArea",
                    vec![Node::el("c:lineChart", Vec::new())],
                )],
            )],
        );
        let space = Node::el(
            "c:chartSpace",
            vec![
                Node::el("c:chart", vec![rich_title("Sales"), plot_area]),
                Node::el(
                    "x:chart",
                    vec![
                        Node::el("x:plotArea", Vec::new()),
                        Node::el("x:title", vec![Node::text("x:v", "Metadata")]),
                    ],
                ),
            ],
        )
        .attr("mc:Ignorable", "x");
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title.as_deref(), Some("Sales"));
    }

    #[test]
    fn a_named_series_and_axis_title_leave_an_untitled_chart_untitled() {
        let space = Node::el(
            "c:chartSpace",
            vec![Node::el(
                "c:chart",
                vec![Node::el(
                    "c:plotArea",
                    vec![
                        Node::el(
                            "c:lineChart",
                            vec![Node::el(
                                "c:ser",
                                vec![Node::el("c:tx", vec![Node::text("c:v", "Sales")])],
                            )],
                        ),
                        Node::el(
                            "c:valAx",
                            vec![Node::val("c:axId", "2"), rich_title("Revenue")],
                        ),
                    ],
                )],
            )],
        );
        let parsed = parse_chart_space(&space).expect("chart space parses");
        assert_eq!(parsed.title, None);
        assert!(parsed.title_text.is_none());
        assert_eq!(parsed.series.len(), 1);
        assert_eq!(parsed.series[0].name.as_deref(), Some("Sales"));
        assert_eq!(
            parsed.axis_list.unwrap()[0].title.as_deref(),
            Some("Revenue")
        );
    }

    #[test]
    fn character_spacing_parses_in_points_and_declines_an_absurd_one() {
        let space = |spacing: &str| {
            Node::el(
                "c:chartSpace",
                vec![
                    Node::el(
                        "c:txPr",
                        vec![Node::el(
                            "a:p",
                            vec![Node::el(
                                "a:pPr",
                                vec![Node::el("a:defRPr", Vec::new()).attr("spc", spacing)],
                            )],
                        )],
                    ),
                    Node::el(
                        "c:chart",
                        vec![Node::el(
                            "c:plotArea",
                            vec![Node::el("c:barChart", vec![Node::val("c:barDir", "col")])],
                        )],
                    ),
                ],
            )
        };
        let spacing = |raw: &str| {
            parse_chart_space(&space(raw))
                .expect("chart space parses")
                .text
                .and_then(|text| text.spacing_pt)
        };
        assert_eq!(spacing("300"), Some(3.0));
        assert_eq!(spacing("-150"), Some(-1.5));
        assert_eq!(spacing("400001"), None);
        assert_eq!(spacing(""), None);
    }

    #[test]
    fn a_multi_level_cache_labels_its_categories_from_the_innermost_level() {
        let points = |values: &[&str]| {
            values
                .iter()
                .enumerate()
                .map(|(index, value)| {
                    Node::el("c:pt", vec![Node::text("c:v", value)]).attr("idx", &index.to_string())
                })
                .collect::<Vec<_>>()
        };
        let level = |values: &[&str]| Node::el("c:lvl", points(values));
        let space = parse_chart_space(&plot_area(Node::el(
            "c:barChart",
            vec![Node::el(
                "c:ser",
                vec![
                    Node::el(
                        "c:cat",
                        vec![Node::el(
                            "c:multiLvlStrRef",
                            vec![Node::el(
                                "c:multiLvlStrCache",
                                vec![
                                    Node::val("c:ptCount", "3"),
                                    level(&["Jan", "Feb", "Mar"]),
                                    level(&["Q1"]),
                                ],
                            )],
                        )],
                    ),
                    Node::el(
                        "c:val",
                        vec![Node::el("c:numCache", points(&["3", "1", "2"]))],
                    ),
                ],
            )],
        )))
        .expect("chart space parses");
        assert_eq!(
            space.plot_groups[0].series[0].categories,
            ["Jan", "Feb", "Mar"]
        );
    }

    #[test]
    fn a_multi_level_cache_keeps_gaps_in_its_innermost_level() {
        let cache = Node::el(
            "c:multiLvlStrCache",
            vec![
                Node::val("c:ptCount", "4"),
                Node::el(
                    "c:lvl",
                    vec![
                        Node::el("c:pt", vec![Node::text("c:v", "A")]).attr("idx", "0"),
                        Node::el("c:pt", vec![Node::text("c:v", "C")]).attr("idx", "2"),
                        Node::el("c:pt", vec![Node::text("c:v", "D")]).attr("idx", "3"),
                    ],
                ),
                Node::el(
                    "c:lvl",
                    vec![Node::el("c:pt", vec![Node::text("c:v", "Q1")])],
                ),
            ],
        );
        assert_eq!(
            parse_string_cache(Some(&cache), &mut Budget::new()),
            ["A", "", "C", "D"]
        );
    }

    #[test]
    fn a_three_level_cache_uses_the_first_levels_labels() {
        let cache = Node::el(
            "c:multiLvlStrCache",
            vec![
                Node::val("c:ptCount", "2"),
                Node::el(
                    "c:lvl",
                    vec![
                        Node::el("c:pt", vec![Node::text("c:v", "Jan")]),
                        Node::el("c:pt", vec![Node::text("c:v", "Feb")]),
                    ],
                ),
                Node::el(
                    "c:lvl",
                    vec![Node::el("c:pt", vec![Node::text("c:v", "Q1")])],
                ),
                Node::el(
                    "c:lvl",
                    vec![Node::el("c:pt", vec![Node::text("c:v", "2026")])],
                ),
            ],
        );
        assert_eq!(
            parse_string_cache(Some(&cache), &mut Budget::new()),
            ["Jan", "Feb"]
        );
    }

    #[test]
    fn a_multi_level_cache_reads_direct_points_when_the_first_level_is_empty() {
        let cache = Node::el(
            "c:multiLvlStrCache",
            vec![
                Node::val("c:ptCount", "1"),
                Node::el("c:lvl", Vec::new()),
                Node::el(
                    "c:lvl",
                    vec![Node::el("c:pt", vec![Node::text("c:v", "Q1")])],
                ),
                Node::el("c:pt", vec![Node::text("c:v", "Jan")]).attr("idx", "0"),
            ],
        );
        assert_eq!(
            parse_string_cache(Some(&cache), &mut Budget::new()),
            ["Jan"]
        );
    }

    #[test]
    fn a_multi_level_cache_without_levels_or_points_has_no_categories() {
        let cache = Node::el("c:multiLvlStrCache", vec![Node::val("c:ptCount", "2")]);
        assert!(parse_string_cache(Some(&cache), &mut Budget::new()).is_empty());
    }

    #[test]
    fn returns_none_without_a_recognized_plot() {
        assert!(
            parse_chart_space(&Node::el(
                "c:chartSpace",
                vec![Node::el("c:chart", Vec::new())]
            ))
            .is_none()
        );
        assert!(
            parse_chart_space(&Node::el(
                "c:chartSpace",
                vec![Node::el(
                    "c:chart",
                    vec![Node::el("c:plotArea", Vec::new())]
                )]
            ))
            .is_none()
        );
    }
}
