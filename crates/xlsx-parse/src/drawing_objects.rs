//! Form controls and box plots a sheet's drawings anchor.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use ooxml_drawingml::chart::{ChartXml, parse_shape_label};
use xlsx_model::{BoxPlot, BoxPlotSeries, SheetControl};

use crate::MAX_DEPTH;
use crate::chart::{ChartNode, NS_CHART_EX, NS_RELATIONSHIPS};
use crate::tree::Element;
use crate::xml::resolve_entity;

const MAX_BOX_SERIES: usize = 256;
const MAX_CACHED_VALUES: usize = 100_000;

/// What a VML shape says about the control it is.
pub(crate) struct ControlState {
    hidden: bool,
    option: Option<u32>,
    checked: Option<bool>,
    link: Option<String>,
}

#[cfg(test)]
impl ControlState {
    pub(crate) fn option_and_link(&self) -> (Option<u32>, Option<&str>) {
        (self.option, self.link.as_deref())
    }
}

/// The check boxes and option buttons of a VML drawing by shape id. Read as
/// text: Excel writes VML that is not well-formed XML. `x:FirstButton` starts a group of option
/// buttons, and the group shares the link of any of them.
pub(crate) fn control_states(vml: &[u8]) -> HashMap<String, ControlState> {
    let text = String::from_utf8_lossy(vml);
    let mut states = HashMap::new();
    let mut group: Vec<String> = Vec::new();
    let mut group_link: Option<String> = None;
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
        let tag = shape.split('>').next().unwrap_or(shape);
        let hidden = between(tag, "style='", "'")
            .or_else(|| between(tag, "style=\"", "\""))
            .is_some_and(|style| style.replace(' ', "").contains("visibility:hidden"));
        let checked = match between(shape, "<x:Checked>", "</x:Checked>").map(str::trim) {
            Some("1") => Some(true),
            Some("2") => None,
            _ => Some(false),
        };
        let mut link =
            between(shape, "<x:FmlaLink>", "</x:FmlaLink>").map(|link| unescaped(link.trim()));
        let mut option = None;
        if radio {
            let first = shape.contains("<x:FirstButton")
                && between(shape, "<x:FirstButton>", "<").map(str::trim) != Some("False");
            if first {
                share_link(&mut states, &group, &group_link);
                group.clear();
                group_link = None;
            }
            group.push(id.to_owned());
            option = u32::try_from(group.len()).ok();
            group_link = group_link.or(link.take());
        }
        states.insert(
            id.to_owned(),
            ControlState {
                hidden,
                option,
                checked,
                link,
            },
        );
    }
    share_link(&mut states, &group, &group_link);
    states
}

fn share_link(states: &mut HashMap<String, ControlState>, group: &[String], link: &Option<String>) {
    for id in group {
        if let Some(state) = states.get_mut(id) {
            state.link.clone_from(link);
        }
    }
}

fn unescaped(text: &str) -> String {
    let mut pieces = text.split('&');
    let mut out = pieces.next().unwrap_or_default().to_owned();
    for piece in pieces {
        let entity = piece.split_once(';');
        match entity.and_then(|(name, rest)| Some((resolve_entity(name).ok()?, rest))) {
            Some((decoded, rest)) => out.extend([decoded.as_str(), rest]),
            None => out.extend(["&", piece]),
        }
    }
    out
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
    let state = states.get(id).filter(|state| !state.hidden)?;
    Some(SheetControl {
        option: state.option,
        checked: state.checked,
        link: state.link.clone(),
        label: parse_shape_label(shape),
    })
}

pub(crate) fn descendant<'a>(
    element: &'a Element,
    local: &str,
    depth: usize,
) -> Option<&'a Element> {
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
        let (values, categories) = cached(dimension("numDim"), dimension("strDim"));
        series.push(BoxPlotSeries {
            name: text
                .and_then(|text| text.child("v"))
                .map(Element::text_content),
            name_formula: text.and_then(formula),
            formula: dimension("numDim").and_then(formula),
            values,
            category_formula: dimension("strDim").and_then(formula),
            categories,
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

/// The values and categories two dimensions cache, paired by the index of their points. A cache
/// leaves blank points out: an index only one of them holds is NaN or "" in the other. No
/// categories when the second dimension caches none.
fn cached(values: Option<&Element>, categories: Option<&Element>) -> (Vec<f64>, Vec<String>) {
    let values = cached_points(values);
    let mut categories = cached_points(categories);
    let number = |text: &String| text.trim().parse().unwrap_or(f64::NAN);
    if categories.is_empty() {
        return (values.values().map(number).collect(), Vec::new());
    }
    let indexes: BTreeSet<usize> = values.keys().chain(categories.keys()).copied().collect();
    indexes
        .into_iter()
        .map(|index| {
            (
                values.get(&index).map_or(f64::NAN, number),
                categories.remove(&index).unwrap_or_default(),
            )
        })
        .unzip()
}

fn cached_points(dimension: Option<&Element>) -> BTreeMap<usize, String> {
    dimension
        .and_then(|dimension| dimension.child("lvl"))
        .into_iter()
        .flat_map(Element::child_elements)
        .filter(|point| point.local_name() == "pt")
        .take(MAX_CACHED_VALUES)
        .enumerate()
        .map(|(position, point)| {
            let index = point
                .attribute(None, "idx")
                .and_then(|index| index.trim().parse().ok());
            (index.unwrap_or(position), point.text_content())
        })
        .collect()
}
