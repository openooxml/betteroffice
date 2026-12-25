//! Form controls and box plots a sheet's drawings anchor.

use std::collections::HashMap;

use ooxml_drawingml::chart::{ChartXml, parse_shape_label};
use xlsx_model::{BoxPlot, BoxPlotSeries, SheetControl};

use crate::MAX_DEPTH;
use crate::chart::{ChartNode, NS_CHART_EX, NS_RELATIONSHIPS};
use crate::tree::Element;

const MAX_BOX_SERIES: usize = 256;
const MAX_CACHED_VALUES: usize = 100_000;

/// What a VML shape says about the control it is.
pub(crate) struct ControlState {
    radio: bool,
    checked: Option<bool>,
    link: Option<String>,
}

/// The check boxes and option buttons of a VML drawing by shape id. Read as
/// text: Excel writes VML that is not well-formed XML.
pub(crate) fn control_states(vml: &[u8]) -> HashMap<String, ControlState> {
    let text = String::from_utf8_lossy(vml);
    let mut states = HashMap::new();
    for shape in text.split("<v:shape ").skip(1) {
        let shape = shape.split("</v:shape>").next().unwrap_or(shape);
        // A shape with a name of its own keeps the number the drawing refers to in `o:spid`.
        let id = between(shape, "o:spid=\"", "\"").or_else(|| between(shape, "id=\"", "\""));
        let Some(id) = id else {
            continue;
        };
        let radio = match between(shape, "ObjectType=\"", "\"") {
            Some("Checkbox") => false,
            Some("Radio") => true,
            _ => continue,
        };
        let checked = match between(shape, "<x:Checked>", "</x:Checked>").map(str::trim) {
            Some("1") => Some(true),
            Some("2") => None,
            _ => Some(false),
        };
        let link = between(shape, "<x:FmlaLink>", "</x:FmlaLink>")
            .map(|link| link.trim().replace("&apos;", "'").replace("&amp;", "&"));
        states.insert(
            id.to_owned(),
            ControlState {
                radio,
                checked,
                link,
            },
        );
    }
    states
}

fn between<'a>(text: &'a str, start: &str, end: &str) -> Option<&'a str> {
    let (_, rest) = text.split_once(start)?;
    rest.split_once(end).map(|(found, _)| found)
}

/// The control `anchor` holds: a hidden shape that names the VML shape with
/// its state.
pub(crate) fn anchored_control(
    anchor: &ChartNode<'_>,
    states: &HashMap<String, ControlState>,
) -> Option<SheetControl> {
    let shape = anchor
        .child_elements()
        .find(|child| child.local_name() == "sp")?;
    let id = descendant(shape.element(), "compatExt", 0)?.attribute(None, "spid")?;
    let state = states.get(id)?;
    Some(SheetControl {
        radio: state.radio,
        checked: state.checked,
        link: state.link.clone(),
        label: parse_shape_label(shape),
    })
}

fn descendant<'a>(element: &'a Element, local: &str, depth: usize) -> Option<&'a Element> {
    if element.local_name() == local {
        return Some(element);
    }
    if depth >= MAX_DEPTH {
        return None;
    }
    element
        .child_elements()
        .find_map(|child| descendant(child, local, depth + 1))
}

/// The relationship of the `cx:chart` under `anchor`.
pub(crate) fn chart_ex_relationship(anchor: &Element) -> Option<&str> {
    let chart = descendant(anchor, "chart", 0)?;
    chart
        .is(NS_CHART_EX, "chart")
        .then(|| chart.attribute_ns(NS_RELATIONSHIPS, "id"))?
}

/// The box plot a `cx:chartSpace` draws; `None` for another kind of chart.
pub(crate) fn box_plot(root: &ChartNode<'_>) -> Option<BoxPlot> {
    let space = root.element();
    if !space.is(NS_CHART_EX, "chartSpace") {
        return None;
    }
    let chart = space.child("chart")?;
    let region = chart.child("plotArea")?.child("plotAreaRegion")?;
    let nodes = named(named(named(root, "chart")?, "plotArea")?, "plotAreaRegion")?;
    let data = space.child("chartData");
    let mut series = Vec::new();
    for (index, (element, node)) in region
        .child_elements()
        .zip(nodes.child_elements())
        .filter(|(element, _)| element.local_name() == "series")
        .enumerate()
        .take(MAX_BOX_SERIES)
    {
        if element.attribute(None, "layoutId") != Some("boxWhisker") {
            return None;
        }
        let id = element
            .child("dataId")
            .and_then(|id| id.attribute(None, "val"));
        let dimensions = data
            .into_iter()
            .flat_map(Element::child_elements)
            .find(|data| data.local_name() == "data" && data.attribute(None, "id") == id);
        let dimension = |local: &str| {
            dimensions
                .into_iter()
                .flat_map(Element::child_elements)
                .find(|dimension| dimension.local_name() == local)
        };
        let text = element.child("tx").and_then(|text| text.child("txData"));
        let layout = element.child("layoutPr");
        let shows = |name: &str, default: bool| {
            layout
                .and_then(|layout| layout.child("visibility"))
                .and_then(|visibility| visibility.attribute(None, name))
                .map_or(default, |value| matches!(value, "1" | "true"))
        };
        series.push(BoxPlotSeries {
            name: text
                .and_then(|text| text.child("v"))
                .map(Element::text_content),
            name_formula: text.and_then(formula),
            formula: dimension("numDim").and_then(formula),
            values: cached(dimension("numDim"))
                .iter()
                .filter_map(|value| value.trim().parse().ok())
                .collect(),
            category_formula: dimension("strDim").and_then(formula),
            categories: cached(dimension("strDim")),
            color: named(node, "spPr")
                .and_then(|properties| named(properties, "solidFill"))
                .and_then(ChartXml::solid_fill_hex)
                .or_else(|| root.theme_color_hex(&format!("accent{}", index % 6 + 1)))
                .unwrap_or_else(|| "#4472C4".to_owned()),
            exclusive: layout
                .and_then(|layout| layout.child("statistics"))
                .and_then(|statistics| statistics.attribute(None, "quartileMethod"))
                != Some("inclusive"),
            mean_marker: shows("meanMarker", true),
            outliers: shows("outliers", true),
        });
    }
    let title = chart.child("title").map(|title| {
        let mut runs = Vec::new();
        title_text(title, &mut runs, 0);
        if runs.is_empty() {
            "Chart Title".to_owned()
        } else {
            runs.concat()
        }
    });
    (!series.is_empty()).then_some(BoxPlot { title, series })
}

fn title_text(element: &Element, runs: &mut Vec<String>, depth: usize) {
    if matches!(element.local_name(), "v" | "t") {
        runs.push(element.text_content());
    } else if depth < MAX_DEPTH {
        for child in element.child_elements() {
            title_text(child, runs, depth + 1);
        }
    }
}

fn named<'a, 'b>(node: &'b ChartNode<'a>, local: &str) -> Option<&'b ChartNode<'a>> {
    node.child_elements()
        .find(|child| child.local_name() == local)
}

fn formula(element: &Element) -> Option<String> {
    element
        .child("f")
        .map(|formula| formula.text_content().trim().to_owned())
        .filter(|formula| !formula.is_empty())
}

/// The points a dimension caches, in document order.
fn cached(dimension: Option<&Element>) -> Vec<String> {
    dimension
        .and_then(|dimension| dimension.child("lvl"))
        .into_iter()
        .flat_map(Element::child_elements)
        .filter(|point| point.local_name() == "pt")
        .take(MAX_CACHED_VALUES)
        .map(Element::text_content)
        .collect()
}
