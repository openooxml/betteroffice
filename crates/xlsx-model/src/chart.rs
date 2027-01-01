//! charts anchored to a worksheet: where the drawing pins them to the grid and
//! which ranges their `c:f` references name.

use ooxml_drawingml::chart::{ChartShapeText, ChartUserShape};
use serde::{Deserialize, Serialize};

use crate::addr::{ColId, RowId};

/// which slot a `c:f` reference came from. informational — every slot remaps
/// the same way.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum ChartRefKind {
    /// `c:ser/c:tx`, the series name.
    SeriesName,
    /// `c:ser/c:cat` or `c:ser/c:xVal`.
    Categories,
    /// `c:ser/c:val` or `c:ser/c:yVal`.
    Values,
    /// `c:ser/c:bubbleSize`.
    BubbleSize,
    /// a chart or axis title.
    Title,
    /// a data-label range.
    DataLabels,
    /// any other `c:f` in the part.
    Other,
}

/// one `c:f` in a chart part, addressed by its document order within it.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartRef {
    pub kind: ChartRefKind,
    pub formula: String,
}

/// a grid-anchored corner: a cell plus an EMU offset into it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AnchorCell {
    pub col: ColId,
    pub col_off: i64,
    pub row: RowId,
    pub row_off: i64,
}

/// an EMU size.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct AnchorExtent {
    pub cx: i64,
    pub cy: i64,
}

/// an EMU position measured from the sheet origin, independent of the grid.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct AnchorPos {
    pub x: i64,
    pub y: i64,
}

/// `xdr:twoCellAnchor/@editAs` — how the shape follows a grid edit.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum AnchorEditAs {
    /// move and size with cells; the schema default.
    #[default]
    TwoCell,
    /// move with cells, keep the size.
    OneCell,
    /// neither move nor size.
    Absolute,
}

impl AnchorEditAs {
    pub fn from_sml(value: &str) -> Option<Self> {
        match value {
            "twoCell" => Some(Self::TwoCell),
            "oneCell" => Some(Self::OneCell),
            "absolute" => Some(Self::Absolute),
            _ => None,
        }
    }

    pub fn as_sml(&self) -> &'static str {
        match self {
            Self::TwoCell => "twoCell",
            Self::OneCell => "oneCell",
            Self::Absolute => "absolute",
        }
    }
}

/// how a drawing pins a chart to the sheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum ChartAnchor {
    /// both corners ride the grid; `edit_as` decides whether the second one
    /// actually follows an edit.
    TwoCell {
        from: AnchorCell,
        to: AnchorCell,
        edit_as: AnchorEditAs,
    },
    /// the top-left corner rides the grid, the size is fixed.
    OneCell {
        from: AnchorCell,
        extent: AnchorExtent,
    },
    /// pinned to the sheet, not the grid.
    Absolute {
        pos: AnchorPos,
        extent: AnchorExtent,
    },
}

impl ChartAnchor {
    /// the grid-anchored top-left corner, absent for an absolute anchor.
    pub fn from_cell(&self) -> Option<AnchorCell> {
        match self {
            Self::TwoCell { from, .. } | Self::OneCell { from, .. } => Some(*from),
            Self::Absolute { .. } => None,
        }
    }

    /// how this anchor reacts to a grid edit.
    pub fn edit_as(&self) -> AnchorEditAs {
        match self {
            Self::TwoCell { edit_as, .. } => *edit_as,
            Self::OneCell { .. } => AnchorEditAs::OneCell,
            Self::Absolute { .. } => AnchorEditAs::Absolute,
        }
    }
}

/// a chart part hanging off a worksheet through a drawing.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetChart {
    /// package path of the `c:chartSpace` part.
    pub part: String,
    /// package path of the `xdr:wsDr` part that anchors it.
    pub drawing: String,
    /// document-order index of the anchor within that drawing part.
    pub anchor_index: usize,
    pub anchor: ChartAnchor,
    /// every `c:f` in the chart part, in document order.
    pub refs: Vec<ChartRef>,
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub raw_xml: Option<String>,
}

impl SheetChart {
    /// What addresses this frame: the drawing part and the anchor in it. The
    /// chart part cannot, because two anchors may share one.
    pub fn frame_id(&self) -> String {
        format!("{}#{}", self.drawing, self.anchor_index)
    }

    /// Whether both name the same drawing anchor.
    pub fn is_same_frame(&self, other: &Self) -> bool {
        self.drawing == other.drawing && self.anchor_index == other.anchor_index
    }

    /// Whether this is the frame an op recorded when it saw `part` at `from`.
    /// A frame id is an ordinal, and a drawing that gained, lost or reordered
    /// an anchor renumbers it, so the id alone cannot say.
    pub fn is_recorded_frame(&self, part: &str, from: ChartAnchor) -> bool {
        self.part == part && self.anchor == from
    }
}

/// `a:srcRect` insets in thousandths of a percent of the image; a negative
/// inset pads the image instead of cropping it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct PictureCrop {
    pub left: i64,
    pub top: i64,
    pub right: i64,
    pub bottom: i64,
}

/// `a:xfrm` of a picture: mirrored first, then turned clockwise about the middle of its box.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct PictureTurn {
    /// In 60,000ths of a degree, less than a full turn.
    pub rotation: u32,
    pub flip_h: bool,
    pub flip_v: bool,
}

impl PictureTurn {
    pub fn is_none(&self) -> bool {
        *self == Self::default()
    }

    /// Whether the anchor's box has the sides of the turned picture, so that before the turn its
    /// width is the box's height: as in Excel from 45 to below 135 degrees and from 225 to below
    /// 315.
    pub fn swaps_sides(&self) -> bool {
        const QUARTER: u32 = 90 * 60_000;
        (self.rotation + QUARTER / 2) / QUARTER % 2 == 1
    }
}

/// What a [`SheetPicture`] draws.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum PictureContent {
    /// `media` is the package path of the image part the blip embeds.
    Image {
        media: String,
        crop: PictureCrop,
        alt_text: Option<String>,
        turn: PictureTurn,
        /// inside `mc:AlternateContent`, so the anchor number is that of the next direct object.
        wrapped: bool,
    },
    /// An image that is a cell's value, `size` pixels wide and high.
    CellImage {
        media: String,
        size: (u32, u32),
    },
    /// Text boxes, shapes and lines, placed in fractions of the anchor's box.
    Shapes(Vec<ChartUserShape>),
    Control(SheetControl),
    BoxPlot(BoxPlot),
}

/// A form control that holds a state.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetControl {
    /// An option button's number in its group, which the linked cell holds when it is chosen;
    /// `None` is a check box.
    pub option: Option<u32>,
    /// `None` is a check box in its mixed state.
    pub checked: Option<bool>,
    /// The cell that holds the state.
    pub link: Option<String>,
    pub label: Option<ChartShapeText>,
}

/// A `cx:` box and whisker chart.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct BoxPlot {
    pub title: Option<String>,
    pub series: Vec<BoxPlotSeries>,
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct BoxPlotSeries {
    pub name: Option<String>,
    pub name_formula: Option<String>,
    pub formula: Option<String>,
    /// The cached values, for a formula that does not resolve.
    pub values: Vec<f64>,
    /// The group of each value: a box is drawn for each group.
    pub category_formula: Option<String>,
    pub categories: Vec<String>,
    /// `#rrggbb`.
    pub color: String,
    /// Quartiles leave the median out of both halves.
    pub exclusive: bool,
    pub mean_marker: bool,
    pub outliers: bool,
}

/// something a worksheet drawing anchors besides charts. Not held by the
/// sheet: read from the source package when a frame is drawn.
#[derive(Debug, Clone, PartialEq)]
pub struct SheetPicture {
    pub content: PictureContent,
    /// package path of the `xdr:wsDr` part that anchors it.
    pub drawing: String,
    /// how many of the drawing's anchors, as [`SheetChart::anchor_index`]
    /// counts them, are stacked beneath this one.
    pub anchor_index: usize,
    pub anchor: ChartAnchor,
    /// how an edit names the picture; `None` for what none can.
    pub handle: Option<PictureHandle>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PictureHandle {
    pub id: String,
    pub movable: bool,
    pub resizable: bool,
}

impl SheetPicture {
    /// package path of the image this draws, if it draws one.
    pub fn media(&self) -> Option<&str> {
        match &self.content {
            PictureContent::Image { media, .. } | PictureContent::CellImage { media, .. } => {
                Some(media)
            }
            _ => None,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "action", rename_all = "snake_case", deny_unknown_fields)]
pub enum ChartEdit {
    SetChartTitle {
        #[serde(deserialize_with = "Option::deserialize")]
        title: Option<String>,
    },
    SetSeries {
        series: usize,
        #[serde(default)]
        name: Option<ChartSeriesName>,
        #[serde(default)]
        categories: Option<String>,
        #[serde(default)]
        values: Option<String>,
    },
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(untagged, deny_unknown_fields)]
pub enum ChartSeriesName {
    Literal {
        text: String,
    },
    Reference {
        #[serde(rename = "ref")]
        reference: String,
    },
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartMetadata {
    #[serde(rename = "type")]
    pub chart_type: String,
    pub title: Option<String>,
    /// a title element without text of its own, which Excel fills in.
    pub auto_title: bool,
    pub rich_title: bool,
    pub series: Vec<ChartSeriesInfo>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartSeriesInfo {
    pub index: usize,
    pub name: Option<String>,
    pub name_ref: Option<String>,
    pub category_ref: Option<String>,
    pub value_ref: Option<String>,
}
