//! Chart plotting: shared plot ops translated into slide primitives.

use std::collections::{BTreeSet, HashMap};

use ooxml_drawingml::GeometryPathCommand;
use ooxml_drawingml::chart::{
    CHART_FONT_FAMILY, ChartSpace, PlotChart, PlotDataLabels, PlotFill, PlotFont, PlotOp, PlotRect,
    PlotSink, PlotTextAlign, PlotTextStyle, chart_aria_label, chart_data, chart_plots_no_points,
    plot_chart_into,
};
use ooxml_text::paragraph_scripts_with_han_fallback;

use crate::{Paint, Primitive, RenderError, Stroke, Transform};

type FontVisitor<'a> = dyn FnMut(&str, bool, bool, &[String]) + 'a;

/// The graphic frame a chart is drawn into.
pub(crate) struct ChartFrame<'a> {
    pub object_id: u32,
    pub shape_id: Option<&'a str>,
    pub name: &'a str,
    pub rect: PlotRect,
    pub transform: Transform,
}

/// One text op, for hosts to lay out with whatever fonts they have.
pub(crate) struct ChartText<'a> {
    pub object_id: u32,
    pub text: &'a str,
    pub x: f64,
    pub baseline_y: f64,
    pub width: f64,
    pub font: PlotFont,
    pub color: &'a str,
    pub align: PlotTextAlign,
    pub rotation_deg: f64,
}

/// The chart primitive for `space`, with at most `budget` parts. Chart text
/// naming no typeface inherits `default_font`.
pub(crate) fn chart_primitive<'a>(
    frame: ChartFrame<'_>,
    space: &'a ChartSpace,
    default_font: &'a str,
    budget: usize,
    text: &mut dyn FnMut(ChartText<'_>) -> Result<Primitive, RenderError>,
) -> Result<Primitive, RenderError> {
    let chart = plot_model_with_font(space, default_font);
    let mut primitives = Vec::new();
    let mut sink = ChartSink {
        primitives: &mut primitives,
        object_id: frame.object_id,
        text,
        error: None,
        remaining: budget,
    };
    plot_chart_into(&chart, frame.rect, &mut sink);
    if let Some(error) = sink.error {
        return Err(error);
    }
    Ok(Primitive::Chart {
        object_id: frame.object_id,
        shape_id: frame.shape_id.map(str::to_owned),
        name: frame.name.to_owned(),
        x: frame.rect.x as f32,
        y: frame.rect.y as f32,
        w: frame.rect.w as f32,
        h: frame.rect.h as f32,
        label: chart_aria_label(&chart),
        primitives,
        transform: frame.transform,
        data: chart_data(&chart).or_else(|| {
            chart_plots_no_points(&chart).then(ooxml_drawingml::chart::ChartData::default)
        }),
    })
}

pub(crate) fn visit_chart_fonts(
    space: &ChartSpace,
    default_font: &str,
    visit: &mut FontVisitor<'_>,
) {
    visit_chart_fonts_with_classifier(space, default_font, visit, &mut |text| {
        paragraph_scripts_with_han_fallback([text], false)
    });
}

fn visit_chart_fonts_with_classifier(
    space: &ChartSpace,
    default_font: &str,
    visit: &mut FontVisitor<'_>,
    classify: &mut dyn FnMut(&str) -> Vec<String>,
) {
    let chart = plot_model_with_font(space, default_font);
    let mut scripts = ChartScripts {
        classify,
        cache: HashMap::new(),
    };
    let mut collect = |style: PlotTextStyle<'_>, bold, scripts: &[String]| {
        let family = style
            .font
            .or(chart.text.chart.font)
            .filter(|font| !font.is_empty())
            .unwrap_or(CHART_FONT_FAMILY);
        let bold = style.bold.or(chart.text.chart.bold).unwrap_or(bold);
        let italic = style.italic.or(chart.text.chart.italic).unwrap_or(false);
        visit(family, bold, italic, scripts);
    };
    collect(PlotTextStyle::default(), false, &[]);
    if let Some(title) = chart.title.filter(|title| !title.is_empty()) {
        collect(chart.text.title, true, scripts.text(title));
    }
    let series = || {
        chart.series.iter().chain(
            chart
                .plot_groups
                .iter()
                .flat_map(|group| group.series.iter()),
        )
    };
    if chart
        .legend
        .is_some_and(|legend| legend.visible != Some(false))
    {
        collect(chart.text.legend, false, &[]);
        for name in series().filter_map(|series| series.name) {
            collect(chart.text.legend, false, scripts.text(name));
        }
    }
    for axis in &chart.axes {
        collect(axis.text, false, &[]);
        if let Some(title) = axis.title {
            collect(axis.text, false, scripts.text(title));
        }
    }
    for title in [chart.axis_titles.category, chart.axis_titles.value]
        .into_iter()
        .flatten()
    {
        collect(PlotTextStyle::default(), false, scripts.text(title));
    }
    for series in series() {
        let categories = scripts.aggregate(series.categories.iter().map(String::as_str));
        let name = scripts.aggregate(series.name);
        collect(PlotTextStyle::default(), false, &categories);
        for axis in &chart.axes {
            collect(axis.text, false, &categories);
        }
        for labels in series.labels.iter().chain(
            series
                .points
                .iter()
                .filter_map(|point| point.labels.as_ref()),
        ) {
            collect(labels.text, false, &[]);
            if labels.show_series_name {
                collect(labels.text, false, &name);
            }
            if labels.show_category_name {
                collect(labels.text, false, &categories);
            }
        }
    }
    let mut sink = ChartFontSink {
        scripts: &mut scripts,
        visit,
    };
    plot_chart_into(
        &chart,
        PlotRect {
            x: 0.0,
            y: 0.0,
            w: 960.0,
            h: 720.0,
        },
        &mut sink,
    );
}

struct ChartScripts<'a> {
    classify: &'a mut dyn FnMut(&str) -> Vec<String>,
    cache: HashMap<String, Vec<String>>,
}

impl ChartScripts<'_> {
    fn text(&mut self, text: &str) -> &[String] {
        self.cache
            .entry(text.to_owned())
            .or_insert_with(|| (self.classify)(text))
    }

    fn aggregate<'a>(&mut self, texts: impl IntoIterator<Item = &'a str>) -> Vec<String> {
        let mut scripts = BTreeSet::new();
        for text in texts {
            scripts.extend(self.text(text).iter().cloned());
        }
        scripts.into_iter().collect()
    }
}

struct ChartFontSink<'a, 'b> {
    scripts: &'a mut ChartScripts<'b>,
    visit: &'a mut FontVisitor<'a>,
}

impl ChartFontSink<'_, '_> {
    fn text(&mut self, text: &str, font: &PlotFont) {
        (self.visit)(
            &font.family,
            font.weight >= 600,
            font.italic,
            self.scripts.text(text),
        );
    }
}

impl PlotSink for ChartFontSink<'_, '_> {
    fn turns_text(&self) -> bool {
        true
    }

    fn measure_text(&mut self, text: &str, font: &PlotFont) -> Option<f64> {
        self.text(text, font);
        None
    }

    fn push_op(&mut self, op: PlotOp) -> bool {
        if let PlotOp::Text { text, font, .. } = op {
            self.text(&text, &font);
        }
        true
    }
}

fn plot_model_with_font<'a>(space: &'a ChartSpace, default_font: &'a str) -> PlotChart<'a> {
    let mut chart = plot_model(space);
    if !default_font.is_empty() {
        chart.text.chart.font.get_or_insert(default_font);
    }
    chart
}

/// Supplies value labels only for legacy charts without `c:dLbls`, and leaves
/// a chart area with no `c:spPr` unfilled, as PowerPoint draws it.
fn plot_model(space: &ChartSpace) -> PlotChart<'_> {
    let mut chart = PlotChart::from(space);
    if space.fill.is_none() {
        chart.fill = Some(PlotFill::None);
    }
    for (group, plotted) in space.plot_groups.iter().zip(chart.plot_groups.iter_mut()) {
        if !group.show_data_labels {
            continue;
        }
        for (model, series) in group.series.iter().zip(plotted.series.iter_mut()) {
            if model.data_labels.is_some() || group.data_labels.is_some() {
                continue;
            }
            series.labels = Some(PlotDataLabels {
                show_value: true,
                ..PlotDataLabels::default()
            });
        }
    }
    chart
}

/// Translates plot ops into slide primitives as they are emitted. Chart parts
/// are anonymous: the chart primitive around them carries the identity.
struct ChartSink<'a> {
    primitives: &'a mut Vec<Primitive>,
    object_id: u32,
    text: &'a mut dyn FnMut(ChartText<'_>) -> Result<Primitive, RenderError>,
    error: Option<RenderError>,
    remaining: usize,
}

impl PlotSink for ChartSink<'_> {
    fn turns_text(&self) -> bool {
        true
    }

    fn accepts_more(&mut self) -> bool {
        self.remaining > 0 && self.error.is_none()
    }

    fn measure_text(&mut self, text: &str, font: &PlotFont) -> Option<f64> {
        if !self.accepts_more() {
            return None;
        }
        match (self.text)(ChartText {
            object_id: self.object_id,
            text,
            x: 0.0,
            baseline_y: 0.0,
            width: 1.0,
            font: font.clone(),
            color: "#000000",
            align: PlotTextAlign::Start,
            rotation_deg: 0.0,
        }) {
            Ok(Primitive::TextBox {
                text_shadow: None,
                lines,
                ..
            }) => lines.first().map(|line| f64::from(line.width)),
            Ok(_) => None,
            Err(error) => {
                self.error = Some(error);
                None
            }
        }
    }

    fn push_op(&mut self, op: PlotOp) -> bool {
        if self.remaining == 0 || self.error.is_some() {
            return false;
        }
        self.remaining -= 1;
        let primitive = match op {
            PlotOp::Rect { x, y, w, h, fill } => self.shape(
                x,
                y,
                w,
                h,
                "rect",
                unit_rectangle(),
                Some(Paint::Solid { color: fill }),
                None,
            ),
            PlotOp::Line {
                x1,
                y1,
                x2,
                y2,
                color,
                width,
            } => {
                let (x, w) = (x1.min(x2), (x2 - x1).abs());
                let (y, h) = (y1.min(y2), (y2 - y1).abs());
                self.shape(
                    x,
                    y,
                    w,
                    h,
                    "line",
                    vec![
                        GeometryPathCommand::Move {
                            x: fraction(x1, x, w),
                            y: fraction(y1, y, h),
                        },
                        GeometryPathCommand::Line {
                            x: fraction(x2, x, w),
                            y: fraction(y2, y, h),
                        },
                    ],
                    None,
                    Some(Stroke {
                        join: None,
                        color,
                        width: width as f32,
                        dashed: false,
                        dash_style: None,
                        paint: None,
                        head_end: None,
                        tail_end: None,
                    }),
                )
            }
            PlotOp::Path {
                x,
                y,
                w,
                h,
                commands,
                fill,
                stroke,
            } => self.shape(
                x,
                y,
                w,
                h,
                "custom",
                commands
                    .into_iter()
                    .map(|command| normalize(command, x, y, w, h))
                    .collect(),
                Some(Paint::Solid { color: fill }),
                stroke.map(|stroke| Stroke {
                    join: None,
                    color: stroke.color,
                    width: stroke.width as f32,
                    dashed: false,
                    dash_style: None,
                    paint: None,
                    head_end: None,
                    tail_end: None,
                }),
            ),
            PlotOp::Text {
                text,
                x,
                baseline_y,
                width,
                font,
                color,
                align,
                rotation_deg,
            } => {
                let request = ChartText {
                    object_id: self.object_id,
                    text: &text,
                    x,
                    baseline_y,
                    width,
                    font,
                    color: &color,
                    align,
                    rotation_deg,
                };
                match (self.text)(request) {
                    Ok(primitive) => primitive,
                    Err(error) => {
                        self.error = Some(error);
                        return false;
                    }
                }
            }
        };
        self.primitives.push(primitive);
        true
    }
}

impl ChartSink<'_> {
    #[allow(clippy::too_many_arguments)]
    fn shape(
        &self,
        x: f64,
        y: f64,
        w: f64,
        h: f64,
        geometry: &str,
        path: Vec<GeometryPathCommand>,
        fill: Option<Paint>,
        stroke: Option<Stroke>,
    ) -> Primitive {
        Primitive::Shape {
            clip: None,
            even_odd: false,
            object_id: self.object_id,
            shape_id: None,
            name: String::new(),
            x: x as f32,
            y: y as f32,
            w: w as f32,
            h: h as f32,
            geometry: geometry.to_owned(),
            path,
            geometry_fallback: false,
            adjust_values: Default::default(),
            fill,
            stroke,
            shadow: None,
            transform: Transform::default(),
        }
    }
}

fn unit_rectangle() -> Vec<GeometryPathCommand> {
    vec![
        GeometryPathCommand::Move { x: 0.0, y: 0.0 },
        GeometryPathCommand::Line { x: 1.0, y: 0.0 },
        GeometryPathCommand::Line { x: 1.0, y: 1.0 },
        GeometryPathCommand::Line { x: 0.0, y: 1.0 },
        GeometryPathCommand::Close,
    ]
}

/// Where `value` sits inside `[origin, origin + extent]`. A zero extent has no
/// inside, and painting `origin + fraction * 0` puts every point on the edge.
fn fraction(value: f64, origin: f64, extent: f64) -> f64 {
    if extent == 0.0 {
        0.0
    } else {
        (value - origin) / extent
    }
}

fn normalize(command: GeometryPathCommand, x: f64, y: f64, w: f64, h: f64) -> GeometryPathCommand {
    let px = |value| fraction(value, x, w);
    let py = |value| fraction(value, y, h);
    match command {
        GeometryPathCommand::Move { x, y } => GeometryPathCommand::Move { x: px(x), y: py(y) },
        GeometryPathCommand::Line { x, y } => GeometryPathCommand::Line { x: px(x), y: py(y) },
        GeometryPathCommand::Quad { cpx, cpy, x, y } => GeometryPathCommand::Quad {
            cpx: px(cpx),
            cpy: py(cpy),
            x: px(x),
            y: py(y),
        },
        GeometryPathCommand::Cubic {
            cp1x,
            cp1y,
            cp2x,
            cp2y,
            x,
            y,
        } => GeometryPathCommand::Cubic {
            cp1x: px(cp1x),
            cp1y: py(cp1y),
            cp2x: px(cp2x),
            cp2y: py(cp2y),
            x: px(x),
            y: py(y),
        },
        GeometryPathCommand::Close => GeometryPathCommand::Close,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use ooxml_drawingml::chart::{ChartFill, ChartLabelRun, ChartPointLabel, ChartTextProperties};
    use pptx_parse::{
        ChartAxes, ChartAxis, ChartDataLabels, ChartLegend, ChartMarker, ChartPlotGroup,
        ChartPoint, ChartSeries,
    };

    fn series(name: &str, values: &[f64], color: &str) -> ChartSeries {
        ChartSeries {
            name: Some(name.to_owned()),
            categories: ["Q1", "Q2", "Q3"]
                .iter()
                .take(values.len())
                .map(|value| (*value).to_owned())
                .collect(),
            values: values.to_vec(),
            color: color.to_owned(),
            ..ChartSeries::default()
        }
    }

    fn group(chart_type: &str, series: Vec<ChartSeries>) -> ChartPlotGroup {
        ChartPlotGroup {
            chart_type: Some(chart_type.to_owned()),
            grouping: Some("clustered".to_owned()),
            series,
            ..ChartPlotGroup::default()
        }
    }

    fn space(chart_type: &str, groups: Vec<ChartPlotGroup>) -> ChartSpace {
        ChartSpace {
            chart_type: chart_type.to_owned(),
            title: Some("Revenue".to_owned()),
            legend: Some(ChartLegend {
                position: Some("right".to_owned()),
                visible: true,
                overlay: false,
                text: None,
            }),
            series: groups
                .iter()
                .flat_map(|group| group.series.iter())
                .cloned()
                .collect(),
            plot_groups: groups,
            ..ChartSpace::default()
        }
    }

    #[test]
    fn inherited_point_label_scripts_are_collected_in_linear_work() {
        let count = 5_000;
        let mut labelled = series("नमस्ते", &vec![7.0; count], "#112233");
        labelled.categories = (0..count).map(|index| format!("かなไทย{index}")).collect();
        labelled.points = Some(
            (0..count)
                .map(|index| ChartPoint {
                    index: Some(index as f64),
                    color: "#AABBCC".to_owned(),
                    ..ChartPoint::default()
                })
                .collect(),
        );
        labelled.data_labels = Some(ChartDataLabels {
            show_category_name: Some(true),
            show_series_name: Some(true),
            show_value: Some(true),
            text: Some(ChartTextProperties {
                font: Some("Label face".to_owned()),
                bold: Some(true),
                italic: Some(true),
                ..ChartTextProperties::default()
            }),
            ..ChartDataLabels::default()
        });
        let space = space("bar", vec![group("bar", vec![labelled])]);
        let mut classifications = 0;
        let mut visits = 0;
        let mut scripts = BTreeSet::new();
        visit_chart_fonts_with_classifier(
            &space,
            "Arial",
            &mut |family, bold, italic, collected| {
                visits += 1;
                if family == "Label face" {
                    assert!(bold && italic);
                    scripts.extend(collected.iter().cloned());
                }
            },
            &mut |text| {
                classifications += 1;
                paragraph_scripts_with_han_fallback([text], false)
            },
        );
        assert!(classifications <= 4 * count + 200, "{classifications}");
        assert!(visits <= 20 * count + 1_000, "{visits}");
        for script in ["cjk-jp", "devanagari", "thai"] {
            assert!(scripts.contains(script), "{scripts:?}");
        }
    }

    fn collected_scripts(space: &ChartSpace, family: &str) -> BTreeSet<String> {
        let mut scripts = BTreeSet::new();
        visit_chart_fonts(space, "Arial", &mut |font, _, _, collected| {
            if font == family {
                scripts.extend(collected.iter().cloned());
            }
        });
        scripts
    }

    #[test]
    fn axis_scripts_include_formatted_tick_literals() {
        let mut group = group("column", vec![series("Revenue", &[3.0, 1.0], "#112233")]);
        group.axis_ids = vec!["1".to_owned()];
        let mut space = space("column", vec![group]);
        space.axis_list = Some(vec![ChartAxis {
            id: Some("1".to_owned()),
            axis_type: "value".to_owned(),
            min: Some(0.0),
            max: Some(4.0),
            number_format: Some("0\"円\"".to_owned()),
            text: Some(ChartTextProperties {
                font: Some("Axis face".to_owned()),
                ..ChartTextProperties::default()
            }),
            ..ChartAxis::default()
        }]);
        assert!(texts(&plot(&space)).iter().any(|text| text.contains('円')));
        let expected = paragraph_scripts_with_han_fallback(["4円"], false)
            .into_iter()
            .collect::<BTreeSet<_>>();
        assert_eq!(collected_scripts(&space, "Axis face"), expected);
    }

    #[test]
    fn data_label_scripts_include_formats_fields_and_separators() {
        for field in [None, Some("VALUE"), Some("PERCENTAGE"), Some("separator")] {
            let mut labelled = series("Revenue", &[3.0, 1.0], "#112233");
            labelled.value_format = Some("0\"円\"".to_owned());
            let separator = field == Some("separator");
            labelled.data_labels = Some(ChartDataLabels {
                show_value: Some(field.is_none()),
                show_category_name: Some(separator),
                show_series_name: Some(separator),
                separator: separator.then(|| "かな".to_owned()),
                number_format: field.map(|_| "0\"円\"".to_owned()),
                text: Some(ChartTextProperties {
                    font: Some("Label face".to_owned()),
                    ..ChartTextProperties::default()
                }),
                points: field.filter(|_| !separator).map(|field| {
                    vec![ChartPointLabel {
                        index: Some(0.0),
                        runs: Some(vec![ChartLabelRun::Field(field.to_owned())]),
                        ..ChartPointLabel::default()
                    }]
                }),
                ..ChartDataLabels::default()
            });
            let space = space("column", vec![group("column", vec![labelled])]);
            let output = if separator { "RevenueかなQ1" } else { "3円" };
            let expected = paragraph_scripts_with_han_fallback([output], false)
                .into_iter()
                .collect::<BTreeSet<_>>();
            assert_eq!(
                collected_scripts(&space, "Label face"),
                expected,
                "{field:?}"
            );
        }
    }

    #[test]
    fn a_dlbls_with_every_switch_off_suppresses_the_default_labels() {
        let all_off = ChartDataLabels {
            show_value: Some(false),
            show_category_name: Some(false),
            show_series_name: Some(false),
            show_percent: Some(false),
            show_legend_key: Some(false),
            show_bubble_size: Some(false),
            ..ChartDataLabels::default()
        };
        let mut declared = group("bar", vec![series("Series 1", &[4.0, 2.0, 3.0], "#4472C4")]);
        declared.show_data_labels = true;
        declared.data_labels = Some(all_off);
        let declared_space = space("bar", vec![declared]);
        let chart = plot_model(&declared_space);
        assert!(
            chart.plot_groups[0].series[0]
                .labels
                .is_none_or(|labels| !labels.shows_anything()),
            "a declared c:dLbls that shows nothing must stay showing nothing"
        );

        let mut legacy = group("bar", vec![series("Series 1", &[4.0, 2.0, 3.0], "#4472C4")]);
        legacy.show_data_labels = true;
        let legacy_space = space("bar", vec![legacy]);
        let chart = plot_model(&legacy_space);
        assert!(
            chart.plot_groups[0].series[0]
                .labels
                .is_some_and(|labels| labels.show_value),
            "a part with no switches of its own should default to showing the value"
        );
    }

    fn frame(name: &str) -> ChartFrame<'_> {
        ChartFrame {
            object_id: 7,
            shape_id: Some("slide:1"),
            name,
            rect: PlotRect {
                x: 10.0,
                y: 20.0,
                w: 320.0,
                h: 240.0,
            },
            transform: Transform::default(),
        }
    }

    /// Plots `space` with a text callback that needs no fonts.
    fn plot(space: &ChartSpace) -> Primitive {
        chart_primitive(frame("Chart 1"), space, "", 100_000, &mut |text| {
            Ok(Primitive::TextBox {
                text_shadow: None,
                object_id: text.object_id,
                shape_id: None,
                story_id: None,
                placeholder_type: None,
                placeholder_prompt: None,
                x: text.x as f32,
                y: text.baseline_y as f32,
                w: text.width as f32,
                h: text.font.size_px as f32,
                anchor: crate::TextAnchor::Top,
                paragraphs: vec![crate::TextParagraph {
                    languages: Vec::new(),
                    links: Vec::new(),
                    align: None,
                    level: 0,
                    runs: vec![crate::TextRun {
                        text: text.text.to_owned(),
                        font_family: text.font.family.to_owned(),
                        font_size_pt: text.font.size_px as f32,
                        bold: text.font.weight >= 600,
                        italic: false,
                        underline: false,
                        color: text.color.to_owned(),
                    }],
                }],
                lines: Vec::new(),
                overflow: false,
                transform: Transform::default(),
            })
        })
        .expect("chart plots")
    }

    fn parts(chart: &Primitive) -> &[Primitive] {
        let Primitive::Chart { primitives, .. } = chart else {
            panic!("expected a chart primitive");
        };
        primitives
    }

    fn label(chart: &Primitive) -> &str {
        let Primitive::Chart { label, .. } = chart else {
            panic!("expected a chart primitive");
        };
        label
    }

    fn texts(chart: &Primitive) -> Vec<String> {
        parts(chart)
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::TextBox { paragraphs, .. } => Some(paragraphs[0].runs[0].text.clone()),
                _ => None,
            })
            .collect()
    }

    fn geometries(chart: &Primitive) -> Vec<&str> {
        parts(chart)
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::Shape { geometry, .. } => Some(geometry.as_str()),
                _ => None,
            })
            .collect()
    }

    fn fills(chart: &Primitive) -> Vec<&str> {
        parts(chart)
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::Shape {
                    fill: Some(Paint::Solid { color }),
                    ..
                } => Some(color.as_str()),
                _ => None,
            })
            .collect()
    }

    #[test]
    fn a_chart_area_without_a_fill_stays_transparent() {
        let bare = space(
            "column",
            vec![group(
                "column",
                vec![series("North", &[3.0, 1.0], "#112233")],
            )],
        );
        assert!(!fills(&plot(&bare)).contains(&"#FFFFFF"));
        let mut filled = bare.clone();
        filled.fill = Some(ChartFill::Solid {
            color: "#FFFFFF".to_owned(),
        });
        assert!(fills(&plot(&filled)).contains(&"#FFFFFF"));
        filled.fill = Some(ChartFill::Gradient {
            colors: vec!["#000000".to_owned(), "#FEFEFE".to_owned()],
        });
        assert!(fills(&plot(&filled)).contains(&"#7F7F7F"));
        filled.fill = Some(ChartFill::Gradient {
            colors: vec!["#00000000".to_owned(), "#FEFEFE00".to_owned()],
        });
        assert!(fills(&plot(&filled)).contains(&"#7F7F7F00"));
        filled.fill = Some(ChartFill::Gradient {
            colors: vec!["#00000000".to_owned(), "#FFFFFFFF".to_owned()],
        });
        assert!(fills(&plot(&filled)).contains(&"#FFFFFF7F"));
        filled.fill = Some(ChartFill::Unsupported);
        assert!(fills(&plot(&filled)).contains(&"#FFFFFF"));
    }

    #[test]
    fn every_parsed_chart_type_plots_into_primitives() {
        for chart_type in [
            "column", "bar", "line", "pie", "doughnut", "area", "scatter", "radar", "stock",
            "bubble", "surface", "ofPie",
        ] {
            let space = space(
                chart_type,
                vec![group(
                    chart_type,
                    vec![series("North", &[3.0, 1.0], "#112233")],
                )],
            );
            let chart = plot(&space);
            let parts = parts(&chart);
            assert!(!parts.is_empty(), "{chart_type} drew nothing");
            assert!(
                fills(&chart).contains(&"#112233") || geometries(&chart).contains(&"custom"),
                "{chart_type} lost its series colour"
            );
            assert!(
                texts(&chart).contains(&"Revenue".to_owned()),
                "{chart_type} lost its title"
            );
            assert!(
                texts(&chart)
                    .iter()
                    .any(|text| text == "North" || text == "Q1"),
                "{chart_type} lost its legend"
            );
        }
    }

    #[test]
    fn wedge_families_draw_closed_paths_and_flat_families_draw_rectangles() {
        for chart_type in ["pie", "doughnut", "ofPie"] {
            let space = space(
                chart_type,
                vec![group(
                    chart_type,
                    vec![series("Share", &[3.0, 1.0], "#112233")],
                )],
            );
            let paths = parts(&plot(&space))
                .iter()
                .filter(|primitive| {
                    matches!(primitive, Primitive::Shape { geometry, path, .. }
                        if geometry == "custom"
                            && matches!(path.last(), Some(GeometryPathCommand::Close)))
                })
                .count();
            assert_eq!(paths, 2, "{chart_type}");
        }
        for chart_type in ["column", "bar"] {
            let space = space(
                chart_type,
                vec![group(
                    chart_type,
                    vec![series("North", &[3.0, 1.0], "#112233")],
                )],
            );
            let chart = plot(&space);
            assert!(geometries(&chart).contains(&"rect"));
            assert!(geometries(&chart).contains(&"line"));
        }
    }

    #[test]
    fn a_legend_plots_in_every_position() {
        for position in ["left", "right", "top", "bottom"] {
            let mut space = space(
                "column",
                vec![group(
                    "column",
                    vec![series("North", &[3.0, 1.0], "#112233")],
                )],
            );
            space.legend = Some(ChartLegend {
                position: Some(position.to_owned()),
                visible: true,
                overlay: false,
                text: None,
            });
            assert!(
                texts(&plot(&space)).contains(&"North".to_owned()),
                "{position}"
            );
        }
        let mut hidden = space(
            "column",
            vec![group(
                "column",
                vec![series("North", &[3.0, 1.0], "#112233")],
            )],
        );
        hidden.legend = Some(ChartLegend {
            position: None,
            visible: false,
            overlay: false,
            text: None,
        });
        assert!(!texts(&plot(&hidden)).contains(&"North".to_owned()));
    }

    #[test]
    fn combo_groups_plot_every_group_against_the_shared_axis() {
        let mut space = space(
            "column",
            vec![
                group("column", vec![series("Revenue", &[5.0, 9.0], "#112233")]),
                group("line", vec![series("Trend", &[4.0, 8.0], "#445566")]),
            ],
        );
        space.axes = Some(ChartAxes {
            category: None,
            value: Some(ChartAxis {
                title: Some("Millions".to_owned()),
                min: Some(0.0),
                max: Some(10.0),
                axis_type: "value".to_owned(),
                position: Some("left".to_owned()),
                ..ChartAxis::default()
            }),
        });
        let chart = plot(&space);
        assert!(fills(&chart).contains(&"#112233"));
        assert!(parts(&chart).iter().any(
            |primitive| matches!(primitive, Primitive::Shape { geometry, stroke: Some(stroke), .. }
                    if geometry == "line" && stroke.color == "#445566")
        ));
        assert!(texts(&chart).contains(&"10".to_owned()));
        assert_eq!(
            label(&chart),
            "Revenue, combo chart, 2 series, 2 categories"
        );
    }

    #[test]
    fn per_point_colours_markers_and_data_labels_reach_the_primitives() {
        let mut point_series = series("North", &[3.0, 1.0, 2.0], "#112233");
        point_series.marker = Some(ChartMarker {
            symbol: Some("circle".to_owned()),
            size: Some(11.0),
            color: None,
        });
        point_series.points = Some(vec![ChartPoint {
            index: Some(1.0),
            color: "#AABBCC".to_owned(),
            ..ChartPoint::default()
        }]);
        let mut group = group("line", vec![point_series]);
        group.show_data_labels = true;
        let chart = plot(&space("line", vec![group]));

        assert!(fills(&chart).contains(&"#AABBCC"));
        assert!(
            parts(&chart).iter().any(
                |primitive| matches!(primitive, Primitive::Shape { geometry, w, .. }
                if geometry == "custom" && (*w - 11.0 * 4.0 / 3.0).abs() < 0.001)
            ),
            "a circle symbol draws its own outline at the marker size, in points"
        );
        for value in ["3", "1", "2"] {
            assert!(texts(&chart).contains(&value.to_owned()), "{value}");
        }
    }

    #[test]
    fn the_part_budget_still_bounds_a_chart_that_labels_every_point() {
        let values = (0..3_000).map(|value| value as f64).collect::<Vec<_>>();
        let mut group = group(
            "line",
            vec![
                series("First", &values, "#112233"),
                series("Second", &values, "#445566"),
            ],
        );
        group.show_data_labels = true;
        let chart = chart_primitive(
            frame("Wide"),
            &space("line", vec![group]),
            "",
            512,
            &mut |text| {
                Ok(Primitive::Placeholder {
                    object_id: text.object_id,
                    shape_id: None,
                    name: text.text.to_owned(),
                    x: 0.0,
                    y: 0.0,
                    w: 0.0,
                    h: 0.0,
                    label: None,
                    transform: Transform::default(),
                })
            },
        )
        .expect("chart plots");
        assert_eq!(parts(&chart).len(), 512);
    }

    #[test]
    fn a_series_that_switches_its_own_labels_off_draws_none() {
        let labelled = |delete: Option<bool>| {
            let mut labelled_series = series("North", &[3.0, 1.0], "#112233");
            labelled_series.data_labels = delete.map(|delete| ChartDataLabels {
                delete: Some(delete),
                show_value: Some(true),
                ..ChartDataLabels::default()
            });
            let mut group = group("line", vec![labelled_series]);
            group.show_data_labels = true;
            texts(&plot(&space("line", vec![group]))).len()
        };
        assert!(labelled(Some(true)) < labelled(Some(false)));
        assert_eq!(labelled(None), labelled(Some(false)));
    }

    #[test]
    fn label_switches_compose_the_text_the_part_asks_for() {
        let mut labelled = series("North", &[3.0, 1.0], "#112233");
        labelled.data_labels = Some(ChartDataLabels {
            show_value: Some(true),
            show_category_name: Some(true),
            show_percent: Some(true),
            separator: Some(" | ".to_owned()),
            ..ChartDataLabels::default()
        });
        let mut group = group("pie", vec![labelled]);
        group.show_data_labels = true;
        assert!(texts(&plot(&space("pie", vec![group]))).contains(&"Q1 | 3 | 75%".to_owned()));
    }

    #[test]
    fn data_labels_keep_the_colour_the_chart_part_gave_each_point() {
        let mut point_series = series("Share", &[3.0, 1.0], "#112233");
        point_series.points = Some(vec![ChartPoint {
            index: Some(0.0),
            color: "#AABBCC".to_owned(),
            ..ChartPoint::default()
        }]);
        let mut group = group("pie", vec![point_series]);
        group.show_data_labels = true;
        let chart = plot(&space("pie", vec![group]));

        assert!(fills(&chart).contains(&"#AABBCC"));
        assert!(texts(&chart).contains(&"3".to_owned()));
    }

    #[test]
    fn the_part_budget_bounds_a_chart_with_more_data_than_it_can_draw() {
        let values = (0..50_000).map(|value| value as f64).collect::<Vec<_>>();
        let space = space(
            "line",
            vec![group("line", vec![series("Wide", &values, "#112233")])],
        );
        assert_eq!(parts(&plot(&space)).len(), 100_000);
        let chart = chart_primitive(frame("Wide"), &space, "", 64, &mut |text| {
            Ok(Primitive::Placeholder {
                object_id: text.object_id,
                shape_id: None,
                name: text.text.to_owned(),
                x: 0.0,
                y: 0.0,
                w: 0.0,
                h: 0.0,
                label: None,
                transform: Transform::default(),
            })
        })
        .expect("chart plots");
        assert_eq!(parts(&chart).len(), 64);
    }

    #[test]
    fn a_degenerate_frame_keeps_every_coordinate_finite() {
        let space = space(
            "column",
            vec![group(
                "column",
                vec![series("North", &[3.0, 1.0], "#112233")],
            )],
        );
        for rect in [
            PlotRect {
                x: f64::NAN,
                y: 0.0,
                w: 300.0,
                h: 200.0,
            },
            PlotRect {
                x: 0.0,
                y: 0.0,
                w: f64::INFINITY,
                h: 0.0,
            },
            PlotRect::default(),
        ] {
            let chart = chart_primitive(
                ChartFrame {
                    rect,
                    ..frame("Degenerate")
                },
                &space,
                "",
                100_000,
                &mut |_| {
                    Ok(Primitive::Placeholder {
                        object_id: 0,
                        shape_id: None,
                        name: String::new(),
                        x: 0.0,
                        y: 0.0,
                        w: 0.0,
                        h: 0.0,
                        label: None,
                        transform: Transform::default(),
                    })
                },
            )
            .expect("chart plots");
            for primitive in parts(&chart) {
                let Primitive::Shape {
                    x, y, w, h, path, ..
                } = primitive
                else {
                    continue;
                };
                assert!(
                    x.is_finite() && y.is_finite() && w.is_finite() && h.is_finite(),
                    "{rect:?}"
                );
                for command in path {
                    let (x, y) = match command {
                        GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => {
                            (*x, *y)
                        }
                        _ => continue,
                    };
                    assert!(x.is_finite() && y.is_finite(), "{rect:?}");
                }
            }
        }
    }
}
