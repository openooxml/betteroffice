use serde::{Deserialize, Serialize};

use crate::GeometryPathCommand;

fn is_zero(value: &usize) -> bool {
    *value == 0
}

/// A parsed `c:chartSpace`, free of any host-package metadata.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartSpace {
    pub chart_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub legend: Option<ChartLegend>,
    pub series: Vec<ChartSeries>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axes: Option<ChartAxes>,
    pub plot_groups: Vec<ChartPlotGroup>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axis_list: Option<Vec<ChartAxis>>,
    /// `c:txPr` on `c:chartSpace`: the root of chart text inheritance.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<ChartTextProperties>,
    /// `c:txPr` on `c:title`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub title_text: Option<ChartTextProperties>,
    /// `c:chartSpace/c:spPr`: the chart's own background paint.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fill: Option<ChartFill>,
    /// `c:plotArea/c:layout/c:manualLayout`, when it places the inner plot.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub plot_layout: Option<ChartManualLayout>,
    /// The shapes of the `c:userShapes` part, which the chart part does not
    /// hold: the host reads that part and fills this in.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub user_shapes: Vec<ChartUserShape>,
    /// `c:dispBlanksAs`: how a line, area, radar or scatter chart shows a point
    /// without a value. Absent where the file does not say, and for a 3-D area
    /// chart, which shows zero whatever it says. The JSON of a chart leaves it
    /// out: shared documents store that, and all who have one open draw alike.
    #[serde(skip)]
    pub display_blanks_as: Option<ChartDisplayBlanksAs>,
    /// Series beyond the parser's limits.
    #[serde(default, skip_serializing_if = "is_zero")]
    pub omitted_series: usize,
    /// Cached points beyond the parser's limits, counted once per series index.
    #[serde(default, skip_serializing_if = "is_zero")]
    pub omitted_points: usize,
}

/// What a chart shows in place of a point without a value.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ChartDisplayBlanksAs {
    /// The line or area stops and goes on after the point.
    Gap,
    /// A line joins the points on either side.
    Span,
    Zero,
}

/// One shape a `c:userShapes` part lays over its chart, in paint order. A
/// group is flattened into the shapes it holds.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartUserShape {
    pub anchor: ChartUserShapeAnchor,
    /// Where a grouped shape sits in its anchor's box, as fractions of it;
    /// absent when the shape fills the box.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bounds: Option<ChartManualLayout>,
    /// `a:prstGeom/@prst`; absent draws a rectangle.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub geometry: Option<String>,
    /// Absent paints nothing.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fill: Option<ChartFill>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line: Option<ChartLine>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<ChartShapeText>,
    /// `a:avLst` guide values that replace the preset's own.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[hyperfly(via = "Guides")]
    pub adjustments: Vec<(String, f64)>,
    /// `a:custGeom` paths in fractions of the shape's box.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub path: Vec<GeometryPathCommand>,
    /// `a:xfrm/@rot`, clockwise.
    #[serde(default, skip_serializing_if = "is_zero_angle")]
    pub rotation_deg: f64,
    #[serde(default, skip_serializing_if = "is_false")]
    pub flip_h: bool,
    #[serde(default, skip_serializing_if = "is_false")]
    pub flip_v: bool,
    /// Whether the line starts and ends with an arrow head.
    #[serde(default, skip_serializing_if = "is_no_arrow")]
    pub arrows: [bool; 2],
}

impl ChartUserShape {
    /// An empty rectangle at `anchor`.
    pub fn at(anchor: ChartUserShapeAnchor) -> Self {
        Self {
            anchor,
            bounds: None,
            geometry: None,
            fill: None,
            line: None,
            text: None,
            adjustments: Vec::new(),
            path: Vec::new(),
            rotation_deg: 0.0,
            flip_h: false,
            flip_v: false,
            arrows: [false; 2],
        }
    }
}

fn is_zero_angle(value: &f64) -> bool {
    *value == 0.0
}

fn is_false(value: &bool) -> bool {
    !*value
}

fn is_no_arrow(arrows: &[bool; 2]) -> bool {
    *arrows == [false, false]
}

/// `cdr:relSizeAnchor` or `cdr:absSizeAnchor`. Positions are fractions of the
/// chart's frame.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum ChartUserShapeAnchor {
    Relative {
        x: f64,
        y: f64,
        to_x: f64,
        to_y: f64,
    },
    Absolute {
        x: f64,
        y: f64,
        cx_emu: f64,
        cy_emu: f64,
    },
}

/// A shape's `txBody`.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartShapeText {
    pub paragraphs: Vec<ChartShapeParagraph>,
    /// `a:bodyPr/@anchor`: `t`, `ctr` or `b`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub anchor: Option<String>,
    /// `a:bodyPr` left, top, right and bottom insets, in EMU.
    pub insets_emu: [f64; 4],
    /// `a:bodyPr/@wrap` is not `none`.
    pub wrap: bool,
    /// `a:bodyPr/@upright`: the text stays level when its shape is turned.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub upright: bool,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartShapeParagraph {
    /// `a:pPr/@algn`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub align: Option<String>,
    /// What an empty paragraph keeps its line height from.
    #[serde(default, skip_serializing_if = "ChartTextProperties::is_empty")]
    pub style: ChartTextProperties,
    pub runs: Vec<ChartShapeRun>,
}

/// An `a:r` or `a:fld` with its cached text, or an `a:br` as `"\n"`. The style
/// already carries the paragraph and list defaults it inherits.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartShapeRun {
    pub text: String,
    #[serde(default, skip_serializing_if = "ChartTextProperties::is_empty")]
    pub style: ChartTextProperties,
    /// An equation, which the run draws in place of its text.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub formula: Option<ShapeFormula>,
}

/// An equation already laid out, in pixels from its left edge and baseline.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ShapeFormula {
    pub width: f64,
    pub ascent: f64,
    pub depth: f64,
    pub items: Vec<ShapeFormulaItem>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum ShapeFormulaItem {
    /// `y` is the baseline.
    Text {
        text: String,
        x: f64,
        y: f64,
        size: f64,
        width: f64,
        italic: bool,
        bold: bool,
    },
    Rule {
        x: f64,
        y: f64,
        w: f64,
        h: f64,
    },
}

/// A `c:manualLayout` that places a chart part as fractions of the frame.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartManualLayout {
    pub x: f64,
    pub y: f64,
    pub w: f64,
    pub h: f64,
}

/// The fill of a `c:spPr`. Absent means the host paints its own default.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum ChartFill {
    /// `a:noFill`: nothing is painted, so whatever sits behind shows through.
    None,
    Solid {
        color: String,
    },
    /// `a:pattFill`, kept as its two colours: no host paints a hatch yet.
    Pattern {
        #[serde(default, skip_serializing_if = "Option::is_none")]
        foreground: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        background: Option<String>,
    },
    /// `a:gradFill`, kept as its stop colours.
    Gradient {
        colors: Vec<String>,
    },
    /// Another fill, such as `a:blipFill`, painted in the host's default.
    Unsupported,
}

/// The `a:ln` of a `c:spPr`.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartLine {
    /// `a:ln/a:noFill`: the outline is declared and switched off.
    #[serde(default)]
    pub none: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    /// `a:ln/@w`, in EMU.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width_emu: Option<f64>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ChartLegend {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<String>,
    pub visible: bool,
    /// `c:overlay`: the legend sits on the plot instead of taking a band of it.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub overlay: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<ChartTextProperties>,
}

/// Run properties read off a `c:txPr`, all optional so an absent one inherits.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartTextProperties {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub size_pt: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    /// `a:defRPr/@spc`, in points: tracking added after every cluster.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub spacing_pt: Option<f64>,
}

impl ChartTextProperties {
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }

    /// `self` over `base`, field by field.
    pub fn over(self, base: &Self) -> Self {
        Self {
            font: self.font.or_else(|| base.font.clone()),
            size_pt: self.size_pt.or(base.size_pt),
            bold: self.bold.or(base.bold),
            italic: self.italic.or(base.italic),
            color: self.color.or_else(|| base.color.clone()),
            spacing_pt: self.spacing_pt.or(base.spacing_pt),
        }
    }
}

/// Guide names, each with its value, as free JSON: a chart stands anywhere in a document, and the
/// page sends it as it is.
#[doc(hidden)]
#[derive(Clone, hyperfly_core::typed::Typed)]
pub struct Guides(Vec<serde_json::Value>);

impl From<Vec<(String, f64)>> for Guides {
    fn from(guides: Vec<(String, f64)>) -> Self {
        let pair = |(name, value): (String, f64)| serde_json::json!([name, value]);
        Self(guides.into_iter().map(pair).collect())
    }
}

impl TryFrom<Guides> for Vec<(String, f64)> {
    type Error = ();

    fn try_from(guides: Guides) -> Result<Self, ()> {
        let pair = |guide: serde_json::Value| match guide.as_array().map(Vec::as_slice) {
            Some([name, value]) => {
                let name = name.as_str().ok_or(())?;
                Ok((name.to_owned(), value.as_f64().ok_or(())?))
            }
            _ => Err(()),
        };
        guides.0.into_iter().map(pair).collect()
    }
}

/// A label run as its JSON holds it, an object of one entry.
#[doc(hidden)]
#[derive(Clone, hyperfly_core::typed::Typed)]
pub struct LabelRunParts {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    text: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    field: Option<String>,
}

impl ChartLabelRun {
    fn blank() -> Self {
        Self::Text(String::new())
    }
}

impl From<ChartLabelRun> for LabelRunParts {
    fn from(run: ChartLabelRun) -> Self {
        let (text, field) = match run {
            ChartLabelRun::Text(text) => (Some(text), None),
            ChartLabelRun::Field(field) => (None, Some(field)),
        };
        Self { text, field }
    }
}

impl TryFrom<LabelRunParts> for ChartLabelRun {
    type Error = ();

    fn try_from(parts: LabelRunParts) -> Result<Self, ()> {
        match (parts.text, parts.field) {
            (Some(text), None) => Ok(Self::Text(text)),
            (None, Some(field)) => Ok(Self::Field(field)),
            _ => Err(()),
        }
    }
}

/// Numbers where null stands for a blank.
#[doc(hidden)]
#[derive(Clone, hyperfly_core::typed::Typed)]
pub struct BlankNumbers(Vec<Option<f64>>);

impl From<Vec<f64>> for BlankNumbers {
    fn from(values: Vec<f64>) -> Self {
        Self(
            values
                .into_iter()
                .map(|value| value.is_finite().then_some(value))
                .collect(),
        )
    }
}

impl From<BlankNumbers> for Vec<f64> {
    fn from(values: BlankNumbers) -> Self {
        values
            .0
            .into_iter()
            .map(|value| value.unwrap_or(f64::NAN))
            .collect()
    }
}

/// A cell the sheet left blank has no number. It travels as `null`, because
/// JSON has no NaN and the plot has to keep the blank in place to line the
/// values up with their categories.
pub mod blank_numbers {
    use serde::{Deserialize, Deserializer, Serialize, Serializer};

    pub fn serialize<S: Serializer>(values: &[f64], serializer: S) -> Result<S::Ok, S::Error> {
        values
            .iter()
            .map(|value| value.is_finite().then_some(*value))
            .collect::<Vec<_>>()
            .serialize(serializer)
    }

    pub fn deserialize<'de, D: Deserializer<'de>>(deserializer: D) -> Result<Vec<f64>, D::Error> {
        Ok(Vec::<Option<f64>>::deserialize(deserializer)?
            .into_iter()
            .map(|value| value.unwrap_or(f64::NAN))
            .collect())
    }

    pub mod optional {
        use serde::{Deserialize, Deserializer, Serialize, Serializer};

        pub fn serialize<S: Serializer>(
            values: &Option<Vec<f64>>,
            serializer: S,
        ) -> Result<S::Ok, S::Error> {
            values
                .as_ref()
                .map(|values| {
                    values
                        .iter()
                        .map(|value| value.is_finite().then_some(*value))
                        .collect::<Vec<_>>()
                })
                .serialize(serializer)
        }

        pub fn deserialize<'de, D: Deserializer<'de>>(
            deserializer: D,
        ) -> Result<Option<Vec<f64>>, D::Error> {
            Ok(
                Option::<Vec<Option<f64>>>::deserialize(deserializer)?.map(|values| {
                    values
                        .into_iter()
                        .map(|value| value.unwrap_or(f64::NAN))
                        .collect()
                }),
            )
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeries {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    pub categories: Vec<String>,
    #[serde(with = "blank_numbers")]
    #[hyperfly(via = "BlankNumbers")]
    pub values: Vec<f64>,
    /// Clear for the slices or bubbles of a series without a fill.
    pub color: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub index: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub order: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub category_formula: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value_formula: Option<String>,
    /// `c:val/c:numRef/c:numCache/c:formatCode`: the format the values were
    /// cached with, which source-linked data labels read.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub value_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axis_ids: Option<Vec<String>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub points: Option<Vec<ChartPoint>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grouping: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub marker: Option<ChartMarker>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub smooth: Option<bool>,
    /// `c:xVal` of a scatter or bubble series.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        with = "blank_numbers::optional"
    )]
    #[hyperfly(via = "BlankNumbers")]
    pub x_values: Option<Vec<f64>>,
    /// `c:bubbleSize` of a bubble series.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        with = "blank_numbers::optional"
    )]
    #[hyperfly(via = "BlankNumbers")]
    pub bubble_sizes: Option<Vec<f64>>,
    /// Positions in `values` whose cell holds `#N/A`, ascending. A line passes
    /// over them. Empty where the chart shows `#N/A` as an empty cell. The JSON
    /// of a chart leaves it out.
    #[serde(skip)]
    pub not_available_indices: Vec<usize>,
    /// Positions whose cell holds another error, ascending. A line goes to zero
    /// there, whatever the chart says of blanks.
    #[doc(hidden)]
    #[serde(skip)]
    pub error_indices: Vec<usize>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub data_labels: Option<ChartDataLabels>,
    /// `c:ser/c:spPr/a:ln`: the stroke of this series' own line.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line: Option<ChartLine>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ChartMarker {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub symbol: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub size: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ChartPoint {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub index: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub explosion: Option<f64>,
    /// Clear for a slice or bubble without a fill.
    pub color: String,
    /// `c:dPt/c:spPr/a:ln`, overriding the series outline.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line: Option<ChartLine>,
}

/// A `c:dLbls`, every switch optional so an unset one inherits its parent.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartDataLabels {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub delete: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub show_value: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub show_category_name: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub show_series_name: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub show_percent: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub show_legend_key: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub show_bubble_size: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub separator: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub position: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub number_format: Option<String>,
    /// `c:numFmt/@sourceLinked`: the label reads the format its values were
    /// cached with, and `number_format` only when they cached none.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_linked: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<ChartTextProperties>,
    /// Per-point `c:dLbl` overrides; never nested further.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub points: Option<Vec<ChartPointLabel>>,
}

/// One `c:dLbl`: an index plus the switches that override the series default.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartPointLabel {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub index: Option<f64>,
    /// Literal `c:tx` text, which replaces every composed field.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,
    /// `c:tx` split at its `a:fld` boundaries, when it has any.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub runs: Option<Vec<ChartLabelRun>>,
    pub labels: ChartDataLabels,
}

/// A piece of a `c:tx` label: text the deck wrote, or a field PowerPoint
/// recomputes from the point every time it draws.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[hyperfly(via = "LabelRunParts", blank = "ChartLabelRun::blank")]
#[serde(rename_all = "camelCase")]
pub enum ChartLabelRun {
    Text(String),
    /// `a:fld/@type`, e.g. `VALUE` or `CATEGORYNAME`.
    Field(String),
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartPlotGroup {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub chart_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub grouping: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub overlap: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gap_width: Option<f64>,
    pub axis_ids: Vec<String>,
    pub series: Vec<ChartSeries>,
    pub vary_colors: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_slice_angle: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hole_size: Option<f64>,
    /// `c:view3D/c:rotX` of a 3-D pie: 90 looks straight down on it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub pie_tilt: Option<f64>,
    pub show_data_labels: bool,
    /// `c:scatterStyle`: `lineMarker`, `marker`, `smoothMarker`, `line`, `smooth`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub scatter_style: Option<String>,
    /// `c:radarStyle`: `standard`, `marker`, `filled`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub radar_style: Option<String>,
    /// `c:bubbleScale`, a percentage of the default bubble size.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bubble_scale: Option<f64>,
    /// `c:sizeRepresents`: `area` or `w`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub size_represents: Option<String>,
    /// `c:wireframe` of a surface chart.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wireframe: Option<bool>,
    /// `c:hiLowLines` of a stock or line chart.
    #[serde(default)]
    pub hi_low_lines: bool,
    /// `c:upDownBars` of a stock or line chart.
    #[serde(default)]
    pub up_down_bars: bool,
    /// `c:marker` of a line chart, which switches every series marker off.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub marker: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub data_labels: Option<ChartDataLabels>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ChartAxes {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub category: Option<ChartAxis>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value: Option<ChartAxis>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartAxis {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub min: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub labels: Option<Vec<String>>,
    pub axis_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cross_axis_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub crosses: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub crosses_at: Option<f64>,
    /// `c:crossBetween`: `midCat` puts the points on the category ticks.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cross_between: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub major_unit: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub minor_unit: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub logarithmic_base: Option<f64>,
    pub reversed: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub number_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub major_tick_mark: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub minor_tick_mark: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tick_label_position: Option<String>,
    pub hidden: bool,
    #[serde(default)]
    pub major_gridlines: bool,
    #[serde(default)]
    pub minor_gridlines: bool,
    /// `c:majorGridlines/c:spPr/a:ln`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub major_gridline_line: Option<ChartLine>,
    /// `c:minorGridlines/c:spPr/a:ln`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub minor_gridline_line: Option<ChartLine>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<ChartTextProperties>,
    /// `c:spPr/a:ln` of this axis: the rule drawn along the plot's edge.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line: Option<ChartLine>,
}
