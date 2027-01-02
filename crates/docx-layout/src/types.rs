//! The data contracts pagination reads and writes.
//!
//! Three families live here. *Blocks* ([`LayoutBlock`]) describe document
//! content; *extents* ([`BlockExtent`]) are the measurement results paired with
//! them in a [`MeasuredBlock`]; *fragments* ([`Fragment`]) and [`Page`] are what
//! placement produces. [`Input`] is the `{ measured, options }` envelope; the
//! result is a [`Layout`].
//!
//! Serialization conventions hold across the whole module and are load-bearing
//! for the JSON boundary: every field is camelCase, an absent `Option` is
//! omitted rather than emitted as null, and unknown incoming fields are
//! ignored so a producer may send more than pagination reads. An unrecognized
//! `kind` tag on a block, run or extent deserializes to that union's
//! `Unsupported` variant, which lets the engine refuse a document deliberately
//! instead of failing to parse it.
//!
//! Numeric fields are `f64` even where a count would do, because the values
//! arrive from and return to a JavaScript host that has a single number type,
//! and intermediate arithmetic must agree with it.

use crate::display_list::{
    InlineSdtWidgetAttrs, LeaderGlyphIn, ModernEffects, PageBordersIn, StructuralRevisionKind,
    WatermarkIn,
};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::{BTreeMap, HashMap};

// ---------------------------------------------------------------------------
// shared scalars
// ---------------------------------------------------------------------------

/// A block's identity, numeric or string, passed through to fragments verbatim.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(untagged)]
pub enum BlockId {
    Num(f64),
    Str(String),
}

#[doc(hidden)]
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum BlockKey {
    Num(u64),
    Str(String),
}

impl BlockKey {
    pub(crate) fn number_bits(value: f64) -> u64 {
        if value == 0.0 { 0 } else { value.to_bits() }
    }
}

impl From<&BlockId> for BlockKey {
    fn from(id: &BlockId) -> Self {
        match id {
            BlockId::Num(value) => Self::Num(Self::number_bits(*value)),
            BlockId::Str(value) => Self::Str(value.clone()),
        }
    }
}

/// `{ w, h }` page-size pair.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Size {
    pub w: f64,
    pub h: f64,
}

/// Body margins, plus the `w:header` / `w:footer` band distances. Only the two
/// distances are optional.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PageMargins {
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
    pub left: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footer: Option<f64>,
}

/// One authored unequal-width column.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ColumnDefinition {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space: Option<f64>,
}

/// `w:cols`. `count` is `f64` because column width divides by it.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ColumnLayout {
    pub count: f64,
    pub gap: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub equal_width: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub separator: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub columns: Option<Vec<ColumnDefinition>>,
}

/// The most columns a section lays out.
pub const MAX_COLUMNS: usize = 45;

impl ColumnLayout {
    /// `count` as laid out: at least one column and at most [`MAX_COLUMNS`].
    pub fn column_count(&self) -> usize {
        (self.count as usize).clamp(1, MAX_COLUMNS)
    }

    /// This layout with `count` set to [`Self::column_count`].
    pub fn clamped(mut self) -> Self {
        self.count = self.column_count() as f64;
        self
    }
}

/// `w:type` on a section break: how the *next* section starts.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SectionBreakType {
    Continuous,
    NextPage,
    EvenPage,
    OddPage,
    NextColumn,
}

// ---------------------------------------------------------------------------
// runs
// ---------------------------------------------------------------------------

#[doc(hidden)]
#[derive(Debug, Clone, Copy, Serialize, Deserialize, PartialEq)]
#[serde(untagged)]
pub enum LayoutNumber {
    Signed(i64),
    Unsigned(u64),
    Float(f64),
}

impl LayoutNumber {
    pub(crate) fn as_f64(self) -> f64 {
        match self {
            Self::Signed(n) => n as f64,
            Self::Unsigned(n) => n as f64,
            Self::Float(n) => n,
        }
    }
}

pub(crate) fn present<'de, D: serde::Deserializer<'de>, T: Deserialize<'de>>(
    reader: D,
) -> Result<Option<Option<T>>, D::Error> {
    Option::deserialize(reader).map(Some)
}

#[doc(hidden)]
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct RevisionInfo<N = LayoutNumber> {
    pub author: Option<String>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub change_bar_only: bool,
    pub date: Option<String>,
    pub revision_id: Option<N>,
}

#[doc(hidden)]
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct CellMarker {
    pub info: RevisionInfo,
    pub kind: StructuralRevisionKind,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub v_merge: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub v_merge_orig: Option<String>,
}

struct Object<T>(std::marker::PhantomData<T>);

impl<'de, T: Deserialize<'de>> serde::de::Visitor<'de> for Object<T> {
    type Value = Option<T>;

    fn expecting(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("an object or null")
    }

    fn visit_unit<E>(self) -> Result<Self::Value, E> {
        Ok(None)
    }

    fn visit_map<A: serde::de::MapAccess<'de>>(self, map: A) -> Result<Self::Value, A::Error> {
        T::deserialize(serde::de::value::MapAccessDeserializer::new(map)).map(Some)
    }
}

macro_rules! object_fields {
    ($($name:ident => $field:literal),*) => {
        $(
            pub(crate) fn $name<'de, D: serde::Deserializer<'de>, T: Deserialize<'de>>(
                reader: D,
            ) -> Result<Option<T>, D::Error> {
                reader.deserialize_any(Object(std::marker::PhantomData)).map_err(|error| {
                    serde::de::Error::custom(format!("{}: {error}", $field))
                })
            }
        )*
    };
}

object_fields! {
    p_pr_ins => "pPrIns",
    p_pr_del => "pPrDel",
    tracked_ins => "trackedIns",
    tracked_del => "trackedDel",
    tracked_marker => "trackedMarker",
    inline_sdt_widget => "inlineSdtWidget",
    leader_glyphs => "leaderGlyphs"
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(untagged)]
pub enum UnderlineSpec {
    Flag(bool),
    Styled {
        #[serde(skip_serializing_if = "Option::is_none")]
        style: Option<String>,
        #[serde(skip_serializing_if = "Option::is_none")]
        color: Option<String>,
    },
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct HyperlinkInfo {
    pub href: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tooltip: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub no_default_style: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub target: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub history: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub doc_location: Option<String>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct RunFontSlots {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub ascii: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub h_ansi: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub east_asia: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cs: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub ascii_theme: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub h_ansi_theme: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub east_asia_theme: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cs_theme: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hint: Option<String>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct RunLanguageSlots {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub latin: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub east_asia: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bidi: Option<String>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct RunFormatting {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline: Option<UnderlineSpec>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub strike: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub highlight: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_slots: Option<RunFontSlots>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_size_cs: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold_cs: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic_cs: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub complex_script: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub language: Option<RunLanguageSlots>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub letter_spacing: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub superscript: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub subscript: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub all_caps: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub small_caps: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position_px: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horizontal_scale: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub kerning_min_pt: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub ligatures: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub contextual_alternates: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub imprint: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub emboss: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_shadow: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_outline: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub emphasis_mark: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rtl: Option<bool>,
    /// Run-level `w:snapToGrid` (§17.3.2). Absent is the OOXML default (on);
    /// `Some(false)` disables grid snapping for lines containing this run.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub snap_to_grid: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_effect: Option<String>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub modern_effects: Option<Box<ModernEffects>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink: Option<HyperlinkInfo>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnote_ref_id: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub endnote_ref_id: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub comment_ids: Option<Vec<f64>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_insertion: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_deletion: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub change_author: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub change_date: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub change_revision_id: Option<f64>,
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub revision_paint: Option<Box<RevisionPaint>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub format_change: Option<crate::display_list::Revision>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub logical_order: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bidi_level: Option<u8>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextRun {
    #[serde(flatten)]
    pub fmt: RunFormatting,
    pub text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "inline_sdt_widget"
    )]
    pub inline_sdt_widget: Option<Box<InlineSdtWidgetAttrs>>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TabRun {
    #[serde(flatten)]
    pub fmt: RunFormatting,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "leader_glyphs"
    )]
    pub leader_glyphs: Option<Box<LeaderGlyphIn>>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct AxisPosition {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub align: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pos_offset: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub relative_to: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ImageRunPosition {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horizontal: Option<AxisPosition>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vertical: Option<AxisPosition>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub use_simple_pos: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub simple_pos: Option<crate::drawing::SimplePosition>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::relative_height"
    )]
    pub relative_height: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub behind_doc: Option<bool>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ImageRun {
    pub src: String,
    /// The picture's relationship id, which names it when `src` resolves to nothing.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub relationship_id: Option<String>,
    pub width: f64,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub alt: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub transform: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<ImageRunPosition>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub display_mode: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub css_float: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_top: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_bottom: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_left: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_right: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub crop_top: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub crop_right: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub crop_bottom: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub crop_left: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub opacity: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rotation_deg: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub flip_h: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub flip_v: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::bounds",
        serialize_with = "crate::drawing::write_bounds"
    )]
    pub rotation_bounds: Option<ooxml_drawingml::ImageRotationBounds>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap_text: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub allow_overlap: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub layout_in_cell: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub no_change_aspect: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::extent",
        serialize_with = "crate::drawing::write_extent"
    )]
    pub effect_extent: Option<ooxml_drawingml::ImagePadding>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::optional_items"
    )]
    pub effects: Option<Vec<crate::drawing::DrawingEffect>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::outline"
    )]
    pub outline: Option<CellBorderSpec>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub decorative: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hyperlink: Option<HyperlinkInfo>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub inline_shape: Option<Box<ShapeBlock>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub inline_chart: Option<Box<ChartBlock>>,
    /// Laid-out OMML equation painted in place of an image; its bottom edge
    /// sits `baseline_depth` below the baseline.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub inline_math: Option<Box<ooxml_text::math::MathLayout>>,
    #[serde(skip)]
    pub deleted_math: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub baseline_depth: Option<f64>,
    /// VML `o:hr` picture: alone on its line, the line is the picture's height.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub horizontal_rule: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_insertion: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_deletion: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub change_author: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub change_date: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub change_revision_id: Option<f64>,
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub revision_paint: Option<Box<RevisionPaint>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LineBreakRun {
    #[serde(skip)]
    pub is_deletion: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FieldRun {
    #[serde(flatten)]
    pub fmt: RunFormatting,
    pub field_type: String,
    /// Raw Word field type token, kept when `field_type` collapsed it to a
    /// coarse category. Carried for announcement, and read to number SEQ
    /// fields (see [`crate::sequence_fields`]); never evaluated otherwise.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub raw_type: Option<String>,
    /// Raw field instruction text, carried for a11y announcement. Only a SEQ
    /// field's is read, to number it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub instruction: Option<String>,
    /// The result the field shows: Word's cached result, or a SEQ field's
    /// recomputed number.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fallback: Option<String>,
    /// `w:fldLock`: Word keeps the cached result when it updates fields.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub locked: bool,
    /// Sequences (lower-case names) of SEQ fields nested in this field's code
    /// or result, which the field's single run doesn't show.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub nested_sequences: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

/// The host-scoped name of a layout reservation.
#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize, Deserialize)]
pub struct ReservationRef {
    pub owner: String,
    pub id: String,
}

/// Inline space a host reserves: measured as an atom, never painted, and
/// owning no document positions (`pm_start == pm_end`).
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ReservedRun {
    pub reservation: ReservationRef,
    pub width: f64,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

/// Inline content of a paragraph. An unknown `kind` becomes `Unsupported`, and
/// a paragraph containing one cannot be placed.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "kind")]
pub enum Run {
    #[serde(rename = "text")]
    Text(TextRun),
    #[serde(rename = "tab")]
    Tab(TabRun),
    #[serde(rename = "image")]
    Image(ImageRun),
    #[serde(rename = "lineBreak")]
    LineBreak(LineBreakRun),
    #[serde(rename = "field")]
    Field(FieldRun),
    #[serde(rename = "reserved")]
    Reserved(ReservedRun),
    #[serde(other, rename = "unsupported")]
    Unsupported,
}

impl Run {
    /// Document start offset, regardless of run flavor.
    pub fn pm_start(&self) -> Option<f64> {
        match self {
            Run::Text(r) => r.pm_start,
            Run::Tab(r) => r.pm_start,
            Run::Image(r) => r.pm_start,
            Run::LineBreak(r) => r.pm_start,
            Run::Field(r) => r.pm_start,
            Run::Reserved(r) => r.pm_start,
            Run::Unsupported => None,
        }
    }

    /// Document end offset, regardless of run flavor.
    pub fn pm_end(&self) -> Option<f64> {
        match self {
            Run::Text(r) => r.pm_end,
            Run::Tab(r) => r.pm_end,
            Run::Image(r) => r.pm_end,
            Run::LineBreak(r) => r.pm_end,
            Run::Field(r) => r.pm_end,
            Run::Reserved(r) => r.pm_end,
            Run::Unsupported => None,
        }
    }
}

// ---------------------------------------------------------------------------
// paragraph attributes
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphSpacing {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_auto: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after_auto: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub before_lines: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub after_lines: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub before: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub after: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_unit: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_rule: Option<String>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
pub struct SpacingExplicit {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub before: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub after: Option<bool>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphIndent {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_line: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hanging: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct TabStop {
    pub val: String,
    pub pos: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub leader: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct BorderStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub space: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct ParagraphBorders {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top: Option<BorderStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bottom: Option<BorderStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<BorderStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<BorderStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub between: Option<BorderStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bar: Option<BorderStyle>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ListNumPr {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub num_id: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub ilvl: Option<f64>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphAttrs {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub leading_inline_box: Option<LeadingInlineBox>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub justification_mode: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub has_source_content: Option<bool>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub horizontal_rules: Vec<HorizontalRule>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub alignment: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub spacing: Option<ParagraphSpacing>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub spacing_explicit: Option<SpacingExplicit>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub indent: Option<ParagraphIndent>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub keep_next: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub keep_lines: Option<bool>,
    /// Authored false for default-on `w:widowControl`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub widow_control: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_break_before: Option<bool>,
    /// Opens with a hard `w:br w:type="page"` run rather than `w:pageBreakBefore`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_break_before_run: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub effective_style_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub contextual_spacing: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bidi: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub borders: Option<ParagraphBorders>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub shading: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tabs: Option<Vec<TabStop>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub num_pr: Option<ListNumPr>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker: Option<String>,
    /// `list_marker` as layout measures and draws it, where the two differ.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_drawn: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_is_bullet: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_hidden: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_font_family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_font_size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_bold: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_italic: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_suffix: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_marker_revision: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_tab_stop_twips: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_font_size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_font_family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub suppress_empty_paragraph_height: Option<bool>,
    /// Effective paragraph-level `w:snapToGrid` (§17.3.1) resolved from the
    /// direct pPr child AND the paragraph-mark rPr (absent is the OOXML
    /// default, on). `Some(false)` opts the whole paragraph out of
    /// document-grid snapping.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub snap_to_grid: Option<bool>,
    /// Effective `w:autoSpaceDE` (§17.3.1.11) — the space Word inserts
    /// between East Asian and Latin text. Absent is the OOXML default (on);
    /// `Some(false)` opts the paragraph out.
    #[serde(rename = "autoSpaceDE", skip_serializing_if = "Option::is_none")]
    pub auto_space_de: Option<bool>,
    /// Effective `w:autoSpaceDN` (§17.3.1.12) — the same between East Asian
    /// text and numbers.
    #[serde(rename = "autoSpaceDN", skip_serializing_if = "Option::is_none")]
    pub auto_space_dn: Option<bool>,
    /// Section grid pitch in px (`w:docGrid w:linePitch`), set by the
    /// section-grid resolve pass for the paragraph's section and already
    /// gated to an activating grid type. `None` disables snapping.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_grid_pitch_px: Option<f64>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "p_pr_ins"
    )]
    pub p_pr_ins: Option<Box<RevisionInfo>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "p_pr_del"
    )]
    pub p_pr_del: Option<Box<RevisionInfo>>,
    #[doc(hidden)]
    #[serde(
        default,
        rename = "wordParagraphChangeBar",
        skip_serializing_if = "Option::is_none"
    )]
    pub p_pr_change: Option<bool>,
}

pub(crate) use revision_paint::RevisionPaint;

mod revision_paint {
    use serde::{Deserialize, Serialize};

    #[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
    #[serde(rename_all = "camelCase")]
    pub struct RevisionPaint {
        #[serde(default, skip_serializing_if = "Option::is_none")]
        pub insertion_color: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        pub deletion_color: Option<String>,
        #[serde(default, skip_serializing_if = "std::ops::Not::not")]
        pub insertion_move: bool,
        #[serde(default, skip_serializing_if = "std::ops::Not::not")]
        pub deletion_move: bool,
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct LeadingInlineBox {
    pub width: f64,
    pub height: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct HorizontalRule {
    pub width: Option<f64>,
    pub width_percent: Option<f64>,
    pub height: f64,
    pub alignment: String,
    pub no_shade: bool,
    pub color: String,
    pub pm_start: f64,
    pub pm_end: f64,
}

impl HorizontalRule {
    pub(crate) fn rendered_width(&self, content_width: f64) -> f64 {
        self.width_percent
            .map(|percent| content_width * percent / 100.0)
            .or(self.width)
            .unwrap_or(content_width)
            .clamp(0.0, content_width.max(0.0))
    }

    pub(crate) fn advance_width(&self, content_width: f64) -> f64 {
        self.rendered_width(content_width) + 2.0
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct SdtGroup {
    pub id: String,
    pub sdt_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tag: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub alias: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub lock: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub checked: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bound: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub repeating_item: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::control_id"
    )]
    pub control_id: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub pos: Option<i64>,
}

// ---------------------------------------------------------------------------
// flow blocks
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphBlock {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub para_id: Option<String>,
    pub runs: Vec<Run>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub attrs: Option<ParagraphAttrs>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct CellBorderSpec {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style: Option<String>,
    #[serde(
        rename = "ooxmlStyle",
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ooxml_style: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct CellBorders {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top: Option<CellBorderSpec>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<CellBorderSpec>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bottom: Option<CellBorderSpec>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<CellBorderSpec>,
    /// `w:tl2br`: the diagonal from the top left to the bottom right corner.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub tl2br: Option<CellBorderSpec>,
    /// `w:tr2bl`: the diagonal from the top right to the bottom left corner.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub tr2bl: Option<CellBorderSpec>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct BoxEdges {
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
    pub left: f64,
}

/// Typed `tblW`/`tcW`/row-before/after preferred width.
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct PreferredWidth {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub value: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub r#type: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct TableCell {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_direction: Option<String>,
    pub id: BlockId,
    pub blocks: Vec<LayoutBlock>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub col_span: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub row_span: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width_value: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width_type: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub preferred_width: Option<PreferredWidth>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub grid_start: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub min_content_width: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub max_content_width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vertical_align: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub background: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub borders: Option<CellBorders>,
    /// Distance of the content from the grid lines, `spacing` included.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub padding: Option<BoxEdges>,
    /// Distance of the drawn cell from the grid lines (`w:tblCellSpacing`),
    /// set by [`crate::table_grid::space_cells`]. The borders of such a cell
    /// are its own, never shared with a neighbour.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub spacing: Option<BoxEdges>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub no_wrap: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "tracked_marker"
    )]
    pub tracked_marker: Option<Box<CellMarker>>,
    /// The source cell continues a vertical merge (`w:vMerge` without
    /// `restart`), even where layout gives it a slot of its own.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub merge_continuation: Option<bool>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct TableRow {
    pub id: BlockId,
    pub cells: Vec<TableCell>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub height: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub height_rule: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_header: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cant_split: Option<bool>,
    /// `w:trPr/w:hidden` (§17.4.20). Layout draws such a row as usual; a view
    /// that hides hidden text removes it first with
    /// [`crate::table_grid::drop_hidden_rows`] when none of its cells shows
    /// anything.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
    /// The source row held only vanished runs when the document was read. A
    /// hidden row without this mark is never removed.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hidden_content_only: Option<bool>,
    /// The row's index in the source table, set on every row kept when hidden
    /// rows were removed; display cell refs report it instead of the layout
    /// index.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source_row: Option<u64>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::grid_before"
    )]
    pub grid_before: Option<u64>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::grid_after"
    )]
    pub grid_after: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width_before: Option<PreferredWidth>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width_after: Option<PreferredWidth>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "tracked_ins"
    )]
    pub tracked_ins: Option<Box<RevisionInfo>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "tracked_del"
    )]
    pub tracked_del: Option<Box<RevisionInfo>>,
}

impl TableRow {
    /// Word's `w:trHeight w:hRule="exact"` fixed-height row: measurement treats
    /// it as a verbatim block and pagination must not split it mid-row. The
    /// `height.is_some()` conjunct mirrors measurement — an `exact` rule with
    /// no height value carries no fixed size and stays splittable.
    pub fn is_exact_height(&self) -> bool {
        self.height_rule.as_deref() == Some("exact") && self.height.is_some()
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct FloatingTablePosition {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horz_anchor: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tblp_x: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tblp_x_spec: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vert_anchor: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tblp_y: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tblp_y_spec: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top_from_text: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right_from_text: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bottom_from_text: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left_from_text: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableBlock {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    pub rows: Vec<TableRow>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_widths: Option<Vec<f64>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub grid_widths: Option<Vec<f64>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width_type: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub preferred_width: Option<PreferredWidth>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub layout_mode: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub table_layout: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width_algorithm: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background: Option<String>,
    /// The outline of a table with space between its cells.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub borders: Option<CellBorders>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub justification: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bidi: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub indent: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub floating: Option<FloatingTablePosition>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub compatibility_mode: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell_margin_left: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell_margin_right: Option<f64>,
    /// Report the cell edges without a visible border as view-only guides.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub gridlines: Option<bool>,
    /// The table's own `w:tblLook` asks for first-column formatting; with
    /// header rows, the cells of grid column 0 head their rows.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub first_column: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ImageAnchor {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_anchored: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub offset_h: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub offset_v: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub behind_doc: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub position: Option<ImageRunPosition>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::relative_height"
    )]
    pub relative_height: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub allow_overlap: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub layout_in_cell: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap_type: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap_text: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ImageBlock {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    pub src: String,
    /// The picture's relationship id, which names it when `src` resolves to nothing.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub relationship_id: Option<String>,
    pub width: f64,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub alt: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub transform: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub opacity: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rotation_deg: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub flip_h: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub flip_v: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::bounds",
        serialize_with = "crate::drawing::write_bounds"
    )]
    pub rotation_bounds: Option<ooxml_drawingml::ImageRotationBounds>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub anchor: Option<ImageAnchor>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hlink_href: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hlink_title: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub decorative: Option<bool>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::crop",
        serialize_with = "crate::drawing::write_crop"
    )]
    pub crop: Option<ooxml_drawingml::ImageCrop>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::optional_items"
    )]
    pub effects: Option<Vec<crate::drawing::DrawingEffect>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::outline"
    )]
    pub outline: Option<CellBorderSpec>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeBlock {
    #[serde(skip)]
    pub is_deletion: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    pub shape_type: String,
    #[serde(
        default,
        deserialize_with = "crate::drawing::items",
        serialize_with = "crate::drawing::block_path"
    )]
    pub geometry_path: Vec<crate::display_list::ShapePathCommand>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub fill: Option<Box<crate::drawing::ShapeFill>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub stroke: Option<Box<crate::drawing::ShapeStroke>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub transform: Option<crate::drawing::ShapeTransform>,
    pub width: f64,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub x: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub y: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_text: Option<Vec<ParagraphBlock>>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub nested_sequences: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_measures: Option<Vec<ParagraphExtent>>,
    pub children: Vec<ShapeBlock>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub scene: Option<Box<ooxml_drawingml::scene::DrawingScene>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::drawing::optional_items"
    )]
    pub effects: Option<Vec<crate::drawing::DrawingEffect>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub text_body_properties: Option<Box<ooxml_drawingml::scene::TextBodyProperties>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_distances: Option<BoxEdges>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<ImageRunPosition>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_text: Option<String>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::relative_height"
    )]
    pub relative_height: Option<u64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub behind_doc: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub decorative: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub description: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_end: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartBlock {
    #[serde(skip)]
    pub is_deletion: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    pub chart: Value,
    pub width: f64,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<ImageRunPosition>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_text: Option<String>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::relative_height"
    )]
    pub relative_height: Option<u64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub behind_doc: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_end: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct SectionBreakBlock {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    #[serde(rename = "type", skip_serializing_if = "Option::is_none")]
    pub break_type: Option<SectionBreakType>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_size: Option<Size>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub orientation: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub margins: Option<PageMargins>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub columns: Option<ColumnLayout>,
}

impl SectionBreakBlock {
    /// Whether block-SDT geometry replaces a missing caller section entry.
    pub fn is_self_describing(&self) -> bool {
        self.sdt_groups
            .as_ref()
            .is_some_and(|groups| !groups.is_empty())
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PageBreakBlock {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_mark_ineligible: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ColumnBreakBlock {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

/// Block space a host reserves beside a paragraph: unbreakable, never
/// painted, and without document positions. `width` defaults to the column.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ReservedBlock {
    pub id: BlockId,
    pub reservation: ReservationRef,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    pub height: f64,
    /// Extra height taken when the block opens a page or column, for a mark that only a
    /// continued flow shows there.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_lead: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextBoxBlock {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sdt_groups: Option<Vec<SdtGroup>>,
    pub id: BlockId,
    pub width: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub height: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline_width: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline_style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub margins: Option<BoxEdges>,
    pub content: Vec<ParagraphBlock>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub display_mode: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub css_float: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub wrap_text: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub anchor_target: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<ImageRunPosition>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_top: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_bottom: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_left: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dist_right: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
}

#[allow(clippy::large_enum_variant)]
/// A document block. An unknown `kind` becomes `Unsupported`, which placement
/// refuses rather than dropping the content.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "kind")]
pub enum LayoutBlock {
    #[serde(rename = "paragraph")]
    Paragraph(ParagraphBlock),
    #[serde(rename = "table")]
    Table(TableBlock),
    #[serde(rename = "image")]
    Image(ImageBlock),
    #[serde(rename = "shape")]
    Shape(ShapeBlock),
    #[serde(rename = "chart")]
    Chart(ChartBlock),
    #[serde(rename = "textBox")]
    TextBox(TextBoxBlock),
    #[serde(rename = "sectionBreak")]
    SectionBreak(SectionBreakBlock),
    #[serde(rename = "pageBreak")]
    PageBreak(PageBreakBlock),
    #[serde(rename = "columnBreak")]
    ColumnBreak(ColumnBreakBlock),
    #[serde(rename = "reserved")]
    Reserved(ReservedBlock),
    #[serde(other, rename = "unsupported")]
    Unsupported,
}

// ---------------------------------------------------------------------------
// structural equality
// ---------------------------------------------------------------------------
//
// Equality across the block tree masks `pm_start`, `pm_end`, `doc_start` and
// `doc_end`: those absolute document positions shift on every edit without
// changing how a block measures, and the resident layout walk reuses a retained
// measurement for every block that compares equal. So that a new field cannot
// silently escape that decision, each variant and each field is spelled out —
// adding either stops compiling until it is classified.
//
// Numbers compare as numbers, so `-0.0` equals `0.0` where the serialized
// fingerprint this replaced saw a change. Both measure identically, so the
// retained measurement stays right, but a serialized zero can keep its old sign
// until something else dirties its block.

impl PartialEq for LayoutBlock {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Paragraph(a), Self::Paragraph(b)) => a == b,
            (Self::Table(a), Self::Table(b)) => a == b,
            (Self::Image(a), Self::Image(b)) => a == b,
            (Self::Shape(a), Self::Shape(b)) => a == b,
            (Self::Chart(a), Self::Chart(b)) => a == b,
            (Self::TextBox(a), Self::TextBox(b)) => a == b,
            (Self::SectionBreak(a), Self::SectionBreak(b)) => a == b,
            (Self::PageBreak(a), Self::PageBreak(b)) => a == b,
            (Self::ColumnBreak(a), Self::ColumnBreak(b)) => a == b,
            (Self::Reserved(a), Self::Reserved(b)) => a == b,
            (Self::Unsupported, Self::Unsupported) => true,
            (Self::Paragraph(_), _)
            | (Self::Table(_), _)
            | (Self::Image(_), _)
            | (Self::Shape(_), _)
            | (Self::Chart(_), _)
            | (Self::TextBox(_), _)
            | (Self::SectionBreak(_), _)
            | (Self::PageBreak(_), _)
            | (Self::ColumnBreak(_), _)
            | (Self::Reserved(_), _)
            | (Self::Unsupported, _) => false,
        }
    }
}

impl LayoutBlock {
    /// Identity used for delta bookkeeping; every block kind that can place
    /// a fragment has one.
    pub fn block_id(&self) -> Option<&BlockId> {
        match self {
            Self::Paragraph(block) => Some(&block.id),
            Self::Table(block) => Some(&block.id),
            Self::Image(block) => Some(&block.id),
            Self::Shape(block) => Some(&block.id),
            Self::Chart(block) => Some(&block.id),
            Self::TextBox(block) => Some(&block.id),
            Self::SectionBreak(block) => Some(&block.id),
            Self::PageBreak(block) => Some(&block.id),
            Self::ColumnBreak(block) => Some(&block.id),
            Self::Reserved(block) => Some(&block.id),
            Self::Unsupported => None,
        }
    }

    /// Document start offset, regardless of block flavor.
    pub fn pm_start(&self) -> Option<f64> {
        match self {
            Self::Paragraph(block) => block.pm_start,
            Self::Table(block) => block.pm_start,
            Self::Image(block) => block.pm_start,
            Self::Shape(block) => block.pm_start,
            Self::Chart(block) => block.pm_start,
            Self::TextBox(block) => block.pm_start,
            Self::PageBreak(block) => block.pm_start,
            Self::ColumnBreak(block) => block.pm_start,
            Self::SectionBreak(_) | Self::Reserved(_) | Self::Unsupported => None,
        }
    }
}

impl PartialEq for Run {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Text(a), Self::Text(b)) => a == b,
            (Self::Tab(a), Self::Tab(b)) => a == b,
            (Self::Image(a), Self::Image(b)) => a == b,
            (Self::LineBreak(a), Self::LineBreak(b)) => a == b,
            (Self::Field(a), Self::Field(b)) => a == b,
            (Self::Reserved(a), Self::Reserved(b)) => a == b,
            (Self::Unsupported, Self::Unsupported) => true,
            (Self::Text(_), _)
            | (Self::Tab(_), _)
            | (Self::Image(_), _)
            | (Self::LineBreak(_), _)
            | (Self::Field(_), _)
            | (Self::Reserved(_), _)
            | (Self::Unsupported, _) => false,
        }
    }
}

impl PartialEq for TextRun {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            fmt: _,
            text: _,
            inline_sdt_widget: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.fmt == other.fmt
            && self.text == other.text
            && self.inline_sdt_widget == other.inline_sdt_widget
    }
}

impl PartialEq for TabRun {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            fmt: _,
            width: _,
            leader_glyphs: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.fmt == other.fmt
            && self.width == other.width
            && self.leader_glyphs == other.leader_glyphs
    }
}

impl PartialEq for ImageRun {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            src: _,
            relationship_id: _,
            width: _,
            height: _,
            alt: _,
            shape_type: _,
            transform: _,
            position: _,
            wrap_type: _,
            display_mode: _,
            css_float: _,
            dist_top: _,
            dist_bottom: _,
            dist_left: _,
            dist_right: _,
            crop_top: _,
            crop_right: _,
            crop_bottom: _,
            crop_left: _,
            opacity: _,
            rotation_deg: _,
            flip_h: _,
            flip_v: _,
            rotation_bounds: _,
            wrap_text: _,
            allow_overlap: _,
            layout_in_cell: _,
            no_change_aspect: _,
            effect_extent: _,
            effects: _,
            outline: _,
            decorative: _,
            hyperlink: _,
            inline_shape: _,
            inline_chart: _,
            inline_math: _,
            deleted_math: _,
            baseline_depth: _,
            horizontal_rule: _,
            is_insertion: _,
            is_deletion: _,
            change_author: _,
            change_date: _,
            change_revision_id: _,
            revision_paint: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.src == other.src
            && self.relationship_id == other.relationship_id
            && self.width == other.width
            && self.height == other.height
            && self.alt == other.alt
            && self.shape_type == other.shape_type
            && self.transform == other.transform
            && self.position == other.position
            && self.wrap_type == other.wrap_type
            && self.display_mode == other.display_mode
            && self.css_float == other.css_float
            && self.dist_top == other.dist_top
            && self.dist_bottom == other.dist_bottom
            && self.dist_left == other.dist_left
            && self.dist_right == other.dist_right
            && self.crop_top == other.crop_top
            && self.crop_right == other.crop_right
            && self.crop_bottom == other.crop_bottom
            && self.crop_left == other.crop_left
            && self.opacity == other.opacity
            && self.rotation_deg == other.rotation_deg
            && self.flip_h == other.flip_h
            && self.flip_v == other.flip_v
            && self.rotation_bounds == other.rotation_bounds
            && self.wrap_text == other.wrap_text
            && self.allow_overlap == other.allow_overlap
            && self.layout_in_cell == other.layout_in_cell
            && self.no_change_aspect == other.no_change_aspect
            && self.effect_extent == other.effect_extent
            && self.effects == other.effects
            && self.outline == other.outline
            && self.decorative == other.decorative
            && self.hyperlink == other.hyperlink
            && self.inline_shape == other.inline_shape
            && self.inline_chart == other.inline_chart
            && self.inline_math == other.inline_math
            && self.baseline_depth == other.baseline_depth
            && self.horizontal_rule == other.horizontal_rule
            && self.is_insertion == other.is_insertion
            && self.is_deletion == other.is_deletion
            && self.change_author == other.change_author
            && self.change_date == other.change_date
            && self.change_revision_id == other.change_revision_id
            && self.revision_paint == other.revision_paint
    }
}

impl PartialEq for ReservedRun {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            reservation: _,
            width: _,
            height: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.reservation == other.reservation
            && self.width == other.width
            && self.height == other.height
    }
}

impl PartialEq for ReservedBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            id: _,
            reservation: _,
            width: _,
            height: _,
            page_lead: _,
        } = other;
        self.id == other.id
            && self.reservation == other.reservation
            && self.width == other.width
            && self.height == other.height
            && self.page_lead == other.page_lead
    }
}

impl PartialEq for LineBreakRun {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            is_deletion: _,
            pm_start: _,
            pm_end: _,
        } = other;
        true
    }
}

impl PartialEq for FieldRun {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            fmt: _,
            field_type: _,
            raw_type: _,
            instruction: _,
            fallback: _,
            locked: _,
            nested_sequences: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.fmt == other.fmt
            && self.field_type == other.field_type
            && self.raw_type == other.raw_type
            && self.instruction == other.instruction
            && self.fallback == other.fallback
            && self.locked == other.locked
            && self.nested_sequences == other.nested_sequences
    }
}

impl PartialEq for ParagraphBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            sdt_groups: _,
            id: _,
            para_id: _,
            runs: _,
            attrs: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups
            && self.id == other.id
            && self.para_id == other.para_id
            && self.runs == other.runs
            && self.attrs == other.attrs
    }
}

impl PartialEq for TableBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            sdt_groups: _,
            id: _,
            rows: _,
            column_widths: _,
            grid_widths: _,
            width: _,
            width_type: _,
            preferred_width: _,
            layout_mode: _,
            table_layout: _,
            width_algorithm: _,
            background: _,
            borders: _,
            justification: _,
            bidi: _,
            indent: _,
            floating: _,
            compatibility_mode: _,
            cell_margin_left: _,
            cell_margin_right: _,
            gridlines: _,
            first_column: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups
            && self.id == other.id
            && self.rows == other.rows
            && self.column_widths == other.column_widths
            && self.grid_widths == other.grid_widths
            && self.width == other.width
            && self.width_type == other.width_type
            && self.preferred_width == other.preferred_width
            && self.layout_mode == other.layout_mode
            && self.table_layout == other.table_layout
            && self.width_algorithm == other.width_algorithm
            && self.background == other.background
            && self.borders == other.borders
            && self.justification == other.justification
            && self.bidi == other.bidi
            && self.indent == other.indent
            && self.floating == other.floating
            && self.compatibility_mode == other.compatibility_mode
            && self.cell_margin_left == other.cell_margin_left
            && self.cell_margin_right == other.cell_margin_right
            && self.gridlines == other.gridlines
            && self.first_column == other.first_column
    }
}

impl PartialEq for ImageBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            sdt_groups: _,
            id: _,
            src: _,
            relationship_id: _,
            width: _,
            height: _,
            alt: _,
            shape_type: _,
            transform: _,
            opacity: _,
            rotation_deg: _,
            flip_h: _,
            flip_v: _,
            rotation_bounds: _,
            anchor: _,
            hlink_href: _,
            hlink_title: _,
            decorative: _,
            crop: _,
            effects: _,
            outline: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups
            && self.id == other.id
            && self.src == other.src
            && self.relationship_id == other.relationship_id
            && self.width == other.width
            && self.height == other.height
            && self.alt == other.alt
            && self.shape_type == other.shape_type
            && self.transform == other.transform
            && self.opacity == other.opacity
            && self.rotation_deg == other.rotation_deg
            && self.flip_h == other.flip_h
            && self.flip_v == other.flip_v
            && self.rotation_bounds == other.rotation_bounds
            && self.anchor == other.anchor
            && self.hlink_href == other.hlink_href
            && self.hlink_title == other.hlink_title
            && self.decorative == other.decorative
            && self.crop == other.crop
            && self.effects == other.effects
            && self.outline == other.outline
    }
}

impl PartialEq for ShapeBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            is_deletion: _,
            sdt_groups: _,
            id: _,
            shape_type: _,
            geometry_path: _,
            fill: _,
            stroke: _,
            transform: _,
            width: _,
            height: _,
            x: _,
            y: _,
            inner_text: _,
            nested_sequences: _,
            inner_measures: _,
            children: _,
            scene: _,
            effects: _,
            text_body_properties: _,
            wrap_distances: _,
            position: _,
            wrap_type: _,
            wrap_text: _,
            relative_height: _,
            behind_doc: _,
            decorative: _,
            title: _,
            description: _,
            doc_start: _,
            doc_end: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups
            && self.id == other.id
            && self.shape_type == other.shape_type
            && self.geometry_path == other.geometry_path
            && self.fill == other.fill
            && self.stroke == other.stroke
            && self.transform == other.transform
            && self.width == other.width
            && self.height == other.height
            && self.x == other.x
            && self.y == other.y
            && self.inner_text == other.inner_text
            && self.nested_sequences == other.nested_sequences
            && self.inner_measures == other.inner_measures
            && self.children == other.children
            && self.scene == other.scene
            && self.effects == other.effects
            && self.text_body_properties == other.text_body_properties
            && self.wrap_distances == other.wrap_distances
            && self.position == other.position
            && self.wrap_type == other.wrap_type
            && self.wrap_text == other.wrap_text
            && self.relative_height == other.relative_height
            && self.behind_doc == other.behind_doc
            && self.decorative == other.decorative
            && self.title == other.title
            && self.description == other.description
    }
}

impl PartialEq for ChartBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            is_deletion: _,
            sdt_groups: _,
            id: _,
            chart: _,
            width: _,
            height: _,
            position: _,
            wrap_type: _,
            wrap_text: _,
            relative_height: _,
            behind_doc: _,
            doc_start: _,
            doc_end: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups
            && self.id == other.id
            && self.chart == other.chart
            && self.width == other.width
            && self.height == other.height
            && self.position == other.position
            && self.wrap_type == other.wrap_type
            && self.wrap_text == other.wrap_text
            && self.relative_height == other.relative_height
            && self.behind_doc == other.behind_doc
    }
}

impl PartialEq for PageBreakBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            section_mark_ineligible: _,
            sdt_groups: _,
            id: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups
            && self.id == other.id
            && self.section_mark_ineligible == other.section_mark_ineligible
    }
}

impl PartialEq for ColumnBreakBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            sdt_groups: _,
            id: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups && self.id == other.id
    }
}

impl PartialEq for TextBoxBlock {
    fn eq(&self, other: &Self) -> bool {
        let Self {
            sdt_groups: _,
            id: _,
            width: _,
            height: _,
            fill_color: _,
            outline_width: _,
            outline_color: _,
            outline_style: _,
            margins: _,
            content: _,
            display_mode: _,
            css_float: _,
            wrap_type: _,
            wrap_text: _,
            anchor_target: _,
            position: _,
            dist_top: _,
            dist_bottom: _,
            dist_left: _,
            dist_right: _,
            pm_start: _,
            pm_end: _,
        } = other;
        self.sdt_groups == other.sdt_groups
            && self.id == other.id
            && self.width == other.width
            && self.height == other.height
            && self.fill_color == other.fill_color
            && self.outline_width == other.outline_width
            && self.outline_color == other.outline_color
            && self.outline_style == other.outline_style
            && self.margins == other.margins
            && self.content == other.content
            && self.display_mode == other.display_mode
            && self.css_float == other.css_float
            && self.wrap_type == other.wrap_type
            && self.wrap_text == other.wrap_text
            && self.anchor_target == other.anchor_target
            && self.position == other.position
            && self.dist_top == other.dist_top
            && self.dist_bottom == other.dist_bottom
            && self.dist_left == other.dist_left
            && self.dist_right == other.dist_right
    }
}

// ---------------------------------------------------------------------------
// extents (measurement results)
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct TypesetRowSegment {
    pub head_run: usize,
    pub head_char: usize,
    pub tail_run: usize,
    pub tail_char: usize,
    pub left_offset: f64,
    pub available_width: f64,
    pub width: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct TypesetRunAdvance {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub run_index: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub start_char: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub end_char: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub advance: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub logical_order: Option<u64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct TypesetClusterAdvance {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub run_index: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub start_char: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub end_char: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub advance: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub x_offset: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bidi_level: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub logical_order: Option<u64>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct TypesetBidiSlice {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub run_index: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub start_char: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub end_char: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub advance: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bidi_level: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub visual_order: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub logical_order: Option<u64>,
}

/// One measured line. `head_*` / `tail_*` bound the line's run and character
/// range, `float_skip_before` is vertical room the line had to skip past a
/// float, and `left_offset` / `right_offset` are the exclusions measurement
/// already applied.
#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct TypesetRow {
    pub head_run: usize,
    pub head_char: usize,
    pub tail_run: usize,
    pub tail_char: usize,
    pub width: f64,
    pub ascent: f64,
    pub descent: f64,
    pub line_height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub synthetic_fallback: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left_offset: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right_offset: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub segments: Option<Vec<TypesetRowSegment>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub float_skip_before: Option<f64>,
    /// Extra first-line px after a marker overruns its hanging indent.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub marker_tab_offset: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inline_list_marker: Option<ooxml_text::measure::InlineListMarker<f64>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub run_advances: Option<Vec<TypesetRunAdvance>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cluster_advances: Option<Vec<TypesetClusterAdvance>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bidi_slices: Option<Vec<TypesetBidiSlice>>,
    /// The glyph runs measurement shaped the line with, in visual order, as
    /// [`ooxml_text::pack_glyph_runs`] packs them.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub glyph_runs: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphExtent {
    pub lines: Vec<TypesetRow>,
    pub total_height: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ImageExtent {
    pub width: f64,
    pub height: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeExtent {
    pub width: f64,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_measures: Option<Vec<ParagraphExtent>>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ChartExtent {
    pub width: f64,
    pub height: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableCellExtent {
    pub blocks: Vec<BlockExtent>,
    pub width: f64,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub col_span: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub row_span: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct TableRowExtent {
    pub cells: Vec<TableCellExtent>,
    pub height: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableExtent {
    pub rows: Vec<TableRowExtent>,
    pub column_widths: Vec<f64>,
    pub total_width: f64,
    pub total_height: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TextBoxExtent {
    pub width: f64,
    pub height: f64,
    pub inner_measures: Vec<ParagraphExtent>,
}

/// A block's measurement result. Break blocks measure to a bare placeholder
/// because they occupy no space of their own.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(tag = "kind")]
pub enum BlockExtent {
    #[serde(rename = "paragraph")]
    Paragraph(ParagraphExtent),
    #[serde(rename = "image")]
    Image(ImageExtent),
    #[serde(rename = "shape")]
    Shape(ShapeExtent),
    #[serde(rename = "chart")]
    Chart(ChartExtent),
    #[serde(rename = "table")]
    Table(TableExtent),
    #[serde(rename = "textBox")]
    TextBox(TextBoxExtent),
    #[serde(rename = "sectionBreak")]
    SectionBreak,
    #[serde(rename = "pageBreak")]
    PageBreak,
    #[serde(rename = "columnBreak")]
    ColumnBreak,
    #[serde(other, rename = "unsupported")]
    Unsupported,
}

/// A block paired with its measure. Placement requires the two kinds to agree;
/// a mismatch is a contract violation, not a recoverable input.
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct MeasuredBlock {
    pub block: LayoutBlock,
    pub measure: BlockExtent,
}

// ---------------------------------------------------------------------------
// layout options
// ---------------------------------------------------------------------------

pub(super) fn word_appearance<'de, D: serde::Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<String>, D::Error> {
    let value = serde_json::Value::deserialize(deserializer)?;
    Ok((value.as_str() == Some("word")).then(|| "word".to_owned()))
}

pub(super) fn mirror_margins<'de, D: serde::Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<bool>, D::Error> {
    let value = serde_json::Value::deserialize(deserializer)?;
    Ok(match value {
        serde_json::Value::Bool(value) => Some(value),
        serde_json::Value::String(value) => Some(matches!(value.as_str(), "1" | "true")),
        _ => None,
    })
}

/// Document-level pagination inputs. `footnote_reserved_heights` is keyed by
/// decimal page number, and the paginator subtracts each entry from that page's
/// content limit before body flow sees it.
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", default)]
pub struct LayoutOptions {
    #[doc(hidden)]
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "word_appearance"
    )]
    pub tracked_change_appearance: Option<String>,
    #[doc(hidden)]
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "mirror_margins"
    )]
    pub mirror_margins: Option<bool>,
    /// Whether the whole document has a footnote or endnote, even outside these blocks.
    /// When unset, empty paragraphs keep their full line height.
    #[doc(hidden)]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub document_has_notes: Option<bool>,
    #[serde(default)]
    pub contract_version: Option<u32>,
    pub page_size: Option<Size>,
    pub margins: Option<PageMargins>,
    pub final_page_size: Option<Size>,
    pub final_margins: Option<PageMargins>,
    pub columns: Option<ColumnLayout>,
    pub page_gap: Option<f64>,
    pub default_line_height: Option<f64>,
    pub title_page: Option<bool>,
    pub even_and_odd_headers: Option<bool>,
    pub footnote_reserved_heights: Option<BTreeMap<String, f64>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub note_separator_heights: Option<crate::footnotes::NoteSeparatorHeights>,
    pub body_break_type: Option<SectionBreakType>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_page_restarts: Option<Vec<Option<SectionPageRestart>>>,
    /// Per section, the body margins of the pages that show a header or
    /// footer other than the default one.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_page_margins: Option<Vec<SectionPageMargins>>,
    /// Variant body margins indexed by physical section when callers are shared.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub physical_section_page_margins: Option<Vec<SectionPageMargins>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_page_float_bands: Option<Vec<SectionPageFloatBands>>,
    #[serde(default)]
    pub sections: Option<Vec<SectionLayoutContract>>,
}

/// Body margins for a section's first page under `w:titlePg` and its even
/// pages under `w:evenAndOddHeaders`, each widened by the band that page
/// shows. `None` where the flag is off: those pages use the section margins.
/// `restart` is the section's `w:pgNumType w:start`, whose parity decides
/// which pages are even.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SectionPageMargins {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub first: Option<PageMargins>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub even: Option<PageMargins>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::page_restart"
    )]
    pub restart: Option<u64>,
}

/// A full-width float exclusion in page coordinates.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PageFloatBand {
    pub top: f64,
    pub bottom: f64,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub odd_page: Option<bool>,
}

/// Float bands for each header/footer variant a section shows.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", default)]
pub struct SectionPageFloatBands {
    pub default: Vec<PageFloatBand>,
    pub first: Option<Vec<PageFloatBand>>,
    pub even: Option<Vec<PageFloatBand>>,
    /// Authored margins for float anchors.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub anchor_margins: Option<PageMargins>,
}

#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SectionPageRestart {
    pub start: u64,
    pub align_parity: bool,
}

macro_rules! section_record {
    ($name:ident { $($field:ident: $ty:ty),* $(,)? }) => {
        #[doc(hidden)]
        #[derive(Debug, Clone, Default, Serialize, Deserialize)]
        #[serde(default, rename_all = "camelCase")]
        pub struct $name {
            $(
                #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "present")]
                pub $field: Option<Option<$ty>>,
            )*
        }
    };
}

section_record!(SectionSize {
    h: LayoutNumber,
    w: LayoutNumber,
});

section_record!(SectionMargins {
    bottom: LayoutNumber,
    footer: LayoutNumber,
    gutter: LayoutNumber,
    header: LayoutNumber,
    left: LayoutNumber,
    right: LayoutNumber,
    top: LayoutNumber,
});

section_record!(SectionHeaderFooterRefs {
    footer_default: String,
    footer_even: String,
    footer_first: String,
    header_default: String,
    header_even: String,
    header_first: String,
});

section_record!(SectionNumbering {
    chapter_separator: String,
    chapter_style: LayoutNumber,
    format: String,
    start: LayoutNumber,
});

section_record!(SectionNotes {
    endnote: SectionNote,
    footnote: SectionNote,
    footnote_columns: LayoutNumber,
});

section_record!(SectionNote {
    custom_number_format: String,
    num_fmt: String,
    num_restart: String,
    num_start: LayoutNumber,
    position: String,
    separators: Vec<SectionNoteSeparator>,
});

section_record!(SectionNoteSeparator {
    kind: String,
    note_id: LayoutNumber,
});

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SectionLayoutContract {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub section_id: Option<String>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub page_size: Option<SectionSize>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub margins: Option<SectionMargins>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub columns: Option<ColumnLayout>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub header_footer_refs: Option<SectionHeaderFooterRefs>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub page_numbering: Option<SectionNumbering>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub page_borders: Option<Box<PageBordersIn>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub watermark: Option<WatermarkIn>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub note_settings: Option<SectionNotes>,
}

/// The `{ measured, options }` envelope the engine paginates.
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct Input {
    pub measured: Vec<MeasuredBlock>,
    #[serde(default)]
    pub options: LayoutOptions,
}

impl Input {
    /// Sets every column count to [`ColumnLayout::column_count`]; counts from 1 to
    /// [`MAX_COLUMNS`] are unchanged.
    pub fn clamp_column_counts(&mut self) {
        let clamp = |columns: &mut Option<ColumnLayout>| {
            *columns = columns.take().map(ColumnLayout::clamped);
        };
        clamp(&mut self.options.columns);
        for section in self.options.sections.iter_mut().flatten() {
            clamp(&mut section.columns);
        }
        for measured in &mut self.measured {
            if let LayoutBlock::SectionBreak(block) = &mut measured.block {
                clamp(&mut block.columns);
            }
        }
    }
}

// ---------------------------------------------------------------------------
// fragments and pages (output)
// ---------------------------------------------------------------------------

use crate::resolve_lines::ResolvedLine;

#[derive(Debug, Clone, Copy, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct HorizontalFrame {
    pub margin_left: f64,
    pub content_width: f64,
    pub column_x: f64,
    pub column_width: f64,
}

/// One page's slice of a paragraph: the measured line window
/// `[from_line, to_line)`, its own document range, and the run slices those
/// lines resolve to. `carried_from_prev` / `carried_to_next` mark a split.
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphFragment {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horizontal_frame: Option<HorizontalFrame>,
    pub block_id: BlockId,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    pub from_line: usize,
    pub to_line: usize,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub carried_from_prev: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub carried_to_next: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub resolved_lines: Option<Vec<ResolvedLine>>,
}

impl ParagraphFragment {
    pub(crate) fn line_key(&self) -> (BlockKey, usize, usize) {
        (BlockKey::from(&self.block_id), self.from_line, self.to_line)
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct CellClip {
    pub row: usize,
    pub cell: usize,
    pub top: f64,
    pub bottom: f64,
}

/// One page's slice of a table: rows `[row_start, row_end)`, plus
/// `clip_top` / `clip_bottom` when the boundary cuts through a row that broke
/// mid-content, and `header_row_count` when this fragment repeats the header
/// band.
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableFragment {
    pub block_id: BlockId,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    pub row_start: usize,
    pub row_end: usize,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_floating: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub carried_from_prev: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub carried_to_next: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_row_count: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub clip_top: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub clip_bottom: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell_clips: Option<Vec<CellClip>>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ImageFragment {
    pub block_id: BlockId,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_anchored: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub z_index: Option<f64>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ShapeFragment {
    pub block_id: BlockId,
    #[serde(skip)]
    pub wrap_offset_x: Option<f64>,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_end: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_anchored: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub z_index: Option<f64>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartFragment {
    pub block_id: BlockId,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub doc_end: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_anchored: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub z_index: Option<f64>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TextBoxFragment {
    pub block_id: BlockId,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_start: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pm_end: Option<f64>,
    pub height: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub is_floating: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub z_index: Option<f64>,
}

/// The space a [`ReservedBlock`] takes on a page.
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ReservedFragment {
    pub block_id: BlockId,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
}

/// A positioned piece of a block on one page. Break blocks produce none.
#[derive(Debug, Clone, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum Fragment {
    Paragraph(ParagraphFragment),
    Table(TableFragment),
    Image(ImageFragment),
    Shape(ShapeFragment),
    Chart(ChartFragment),
    TextBox(TextBoxFragment),
    Reserved(ReservedFragment),
}

impl Fragment {
    /// Sets the placement coordinates.
    pub fn set_xy(&mut self, x: f64, y: f64) {
        match self {
            Fragment::Paragraph(f) => {
                f.x = x;
                f.y = y;
            }
            Fragment::Table(f) => {
                f.x = x;
                f.y = y;
            }
            Fragment::Image(f) => {
                f.x = x;
                f.y = y;
            }
            Fragment::Shape(f) => {
                f.x = x;
                f.y = y;
            }
            Fragment::Chart(f) => {
                f.x = x;
                f.y = y;
            }
            Fragment::TextBox(f) => {
                f.x = x;
                f.y = y;
            }
            Fragment::Reserved(f) => {
                f.x = x;
                f.y = y;
            }
        }
    }

    /// `(y, height, lead)` for a flow-placed fragment, `None` for a float.
    /// `lead` approximates the first row or line — the unit Word relocates
    /// whole — as the fragment's mean; per-row heights are not carried here.
    pub fn flow_box(&self) -> Option<(f64, f64, f64)> {
        let share = |height: f64, units: usize| height / units.max(1) as f64;
        match self {
            Fragment::Paragraph(f) => Some((
                f.y,
                f.height,
                share(f.height, f.to_line.saturating_sub(f.from_line)),
            )),
            Fragment::Table(f) => (f.is_floating != Some(true)).then(|| {
                (
                    f.y,
                    f.height,
                    share(f.height, f.row_end.saturating_sub(f.row_start)),
                )
            }),
            Fragment::Image(f) => {
                (f.is_anchored != Some(true)).then_some((f.y, f.height, f.height))
            }
            Fragment::Shape(f) => {
                (f.is_anchored != Some(true)).then_some((f.y, f.height, f.height))
            }
            Fragment::Chart(f) => {
                (f.is_anchored != Some(true)).then_some((f.y, f.height, f.height))
            }
            Fragment::TextBox(f) => {
                (f.is_floating != Some(true)).then_some((f.y, f.height, f.height))
            }
            Fragment::Reserved(f) => Some((f.y, f.height, f.height)),
        }
    }

    /// Moves the fragment down the page.
    pub fn shift_y(&mut self, delta: f64) {
        match self {
            Fragment::Paragraph(f) => f.y += delta,
            Fragment::Table(f) => f.y += delta,
            Fragment::Image(f) => f.y += delta,
            Fragment::Shape(f) => f.y += delta,
            Fragment::Chart(f) => f.y += delta,
            Fragment::TextBox(f) => f.y += delta,
            Fragment::Reserved(f) => f.y += delta,
        }
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct HeaderFooterRefs {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_default: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_first: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_even: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footer_default: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footer_first: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footer_even: Option<String>,
}

impl HeaderFooterRefs {
    /// Takes each reference a later section authors, keeping the ones it leaves unset.
    pub fn inherit(&mut self, authored: &HeaderFooterRefs) {
        for (inherited, authored) in [
            (&mut self.header_default, &authored.header_default),
            (&mut self.header_first, &authored.header_first),
            (&mut self.header_even, &authored.header_even),
            (&mut self.footer_default, &authored.footer_default),
            (&mut self.footer_first, &authored.footer_first),
            (&mut self.footer_even, &authored.footer_even),
        ] {
            if authored.is_some() {
                inherited.clone_from(authored);
            }
        }
    }
}

/// One paginated page: its geometry, the fragments placed on it in paint order,
/// and the section-derived metadata a renderer needs for page numbering, header
/// and footer selection, borders and note areas.
#[derive(Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Page {
    pub number: u32,
    pub fragments: Vec<Fragment>,
    #[serde(skip)]
    pub(crate) float_bands: Vec<PageFloatBand>,
    #[serde(skip)]
    pub(crate) unobstructed_lines: HashMap<(BlockKey, usize, usize), Vec<bool>>,
    #[serde(skip)]
    pub(crate) opening_fragment_geometry: Option<Box<crate::page_flow::OpeningFragmentGeometry>>,
    pub margins: PageMargins,
    /// Body flow margins when they differ from the anchor frame.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub body_margins: Option<PageMargins>,
    /// Effective body anchor margins before float exclusions.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub body_anchor_margins: Option<PageMargins>,
    pub size: Size,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub orientation: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_index: Option<u64>,
    #[serde(skip)]
    pub region_section_index: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_footer_refs: Option<HeaderFooterRefs>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnote_ids: Option<Vec<f64>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnote_reserved_height: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnote_columns: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub columns: Option<ColumnLayout>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_page_index: Option<u64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub section_page_number: Option<u64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_label: Option<String>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        serialize_with = "page_numbering_in_order",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub page_numbering: Option<crate::regions::PageNumbering>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_distance: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footer_distance: Option<f64>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub page_borders: Option<Box<PageBordersIn>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub watermark: Option<WatermarkIn>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vertical_align: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub note_areas: Option<Vec<NoteAreaContract>>,
    /// Automatic parity filler: suppress header/footer bands, keep the sheet.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub parity_filler: Option<bool>,
}

fn page_numbering_in_order<S: serde::Serializer>(
    numbering: &Option<crate::regions::PageNumbering>,
    serializer: S,
) -> Result<S::Ok, S::Error> {
    use serde::ser::SerializeMap;
    let mut map = serializer.serialize_map(None)?;
    if let Some(numbering) = numbering {
        if let Some(format) = &numbering.format {
            map.serialize_entry("format", format)?;
        }
        if let Some(start) = numbering.start {
            map.serialize_entry("start", &start)?;
        }
    }
    map.end()
}

impl std::fmt::Debug for Page {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let Self {
            number,
            fragments,
            float_bands,
            unobstructed_lines: _,
            opening_fragment_geometry,
            margins,
            body_margins,
            body_anchor_margins,
            size,
            orientation,
            section_index,
            region_section_index,
            header_footer_refs,
            footnote_ids,
            footnote_reserved_height,
            footnote_columns,
            columns,
            section_id,
            section_page_index,
            section_page_number,
            page_label,
            page_numbering,
            header_distance,
            footer_distance,
            page_borders,
            watermark,
            vertical_align,
            note_areas,
            parity_filler,
        } = self;
        f.debug_struct("Page")
            .field("number", number)
            .field("fragments", fragments)
            .field("float_bands", float_bands)
            .field("opening_fragment_geometry", opening_fragment_geometry)
            .field("margins", margins)
            .field("body_margins", body_margins)
            .field("body_anchor_margins", body_anchor_margins)
            .field("size", size)
            .field("orientation", orientation)
            .field("section_index", section_index)
            .field("region_section_index", region_section_index)
            .field("header_footer_refs", header_footer_refs)
            .field("footnote_ids", footnote_ids)
            .field("footnote_reserved_height", footnote_reserved_height)
            .field("footnote_columns", footnote_columns)
            .field("columns", columns)
            .field("section_id", section_id)
            .field("section_page_index", section_page_index)
            .field("section_page_number", section_page_number)
            .field("page_label", page_label)
            .field("page_numbering", page_numbering)
            .field("header_distance", header_distance)
            .field("footer_distance", footer_distance)
            .field("page_borders", page_borders)
            .field("watermark", watermark)
            .field("vertical_align", vertical_align)
            .field("note_areas", note_areas)
            .field("parity_filler", parity_filler)
            .finish()
    }
}

impl Page {
    #[doc(hidden)]
    pub fn take_line_marks(&mut self) -> HashMap<(BlockKey, usize, usize), Vec<bool>> {
        std::mem::take(&mut self.unobstructed_lines)
    }

    #[doc(hidden)]
    pub fn put_line_marks(&mut self, marks: HashMap<(BlockKey, usize, usize), Vec<bool>>) {
        self.unobstructed_lines = marks;
    }

    pub fn has_float_bands(&self) -> bool {
        !self.float_bands.is_empty()
    }
}

#[derive(Debug, Clone, Serialize)]
pub struct HeaderFooterLayout {
    pub height: f64,
    pub fragments: Vec<Fragment>,
}

/// The paginator's complete result.
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Layout {
    pub page_size: Size,
    pub pages: Vec<Page>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub columns: Option<ColumnLayout>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub headers: Option<BTreeMap<String, HeaderFooterLayout>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footers: Option<BTreeMap<String, HeaderFooterLayout>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_gap: Option<f64>,
    /// Covers only part of the document.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub partial: bool,
    /// While `partial`, NUMPAGES renders the field's cached result.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub cached_page_totals: bool,
}

// ---------------------------------------------------------------------------
// additive contracts
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteLayoutItemContract {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kind: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub id: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub display_label: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub blocks: Option<Vec<Value>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub measures: Option<Vec<Value>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub height: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub anchor_doc_start: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub anchor_doc_end: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub custom_mark_follows: Option<bool>,
    /// First block of the note this page shows; the window fields are absent when the page
    /// shows the whole note.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub block_start: Option<usize>,
    /// First line of `block_start` shown; a block other than a paragraph counts as one line.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_start: Option<usize>,
    /// Last block shown.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub block_end: Option<usize>,
    /// End of the lines shown of `block_end`, exclusive.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_end: Option<usize>,
}

/// The part of a note one page shows: blocks `block_start..=block_end`, from line `line_start`
/// of the first to line `line_end` (exclusive) of the last.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct NoteWindow {
    pub block_start: usize,
    pub line_start: usize,
    pub block_end: usize,
    pub line_end: usize,
}

impl NoteWindow {
    /// Whether a page showing `window` of a note, or all of it without one, shows the
    /// note's opening, where its label and backlink are.
    #[doc(hidden)]
    pub fn shows_start(window: Option<Self>) -> bool {
        window.is_none_or(|window| window.block_start == 0 && window.line_start == 0)
    }

    pub fn of(item: &NoteLayoutItemContract) -> Option<Self> {
        Self::from_parts(
            item.block_start,
            item.line_start,
            item.block_end,
            item.line_end,
        )
    }

    pub fn from_parts(
        block_start: Option<usize>,
        line_start: Option<usize>,
        block_end: Option<usize>,
        line_end: Option<usize>,
    ) -> Option<Self> {
        if block_start.is_none()
            && line_start.is_none()
            && block_end.is_none()
            && line_end.is_none()
        {
            return None;
        }
        Some(Self {
            block_start: block_start.unwrap_or(0),
            line_start: line_start.unwrap_or(0),
            block_end: block_end.unwrap_or(usize::MAX),
            line_end: line_end.unwrap_or(usize::MAX),
        })
    }

    /// The lines of block `index`, which has `lines` of them, inside the window, or `None`
    /// when the block lies outside it.
    pub fn lines(&self, index: usize, lines: usize) -> Option<std::ops::Range<usize>> {
        if index < self.block_start || index > self.block_end {
            return None;
        }
        let start = if index == self.block_start {
            self.line_start.min(lines)
        } else {
            0
        };
        let end = if index == self.block_end {
            self.line_end.min(lines)
        } else {
            lines
        };
        Some(start..end.max(start))
    }
}

/// The lines of block `index` a note item shows: all of them without a window.
pub fn note_window_lines(
    window: Option<&NoteWindow>,
    index: usize,
    lines: usize,
) -> Option<std::ops::Range<usize>> {
    match window {
        Some(window) => window.lines(index, lines),
        None => Some(0..lines),
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteAreaContract {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_index: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub section_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kind: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub placement: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub y: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub height: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub columns: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub separator: Option<NoteLayoutItemContract>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub notes: Option<Vec<NoteLayoutItemContract>>,
    /// The area continues notes from the previous page, under a continuation separator.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub continuation: Option<bool>,
    /// Left edge of the column the area paints in; absent, the page's text area.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub x: Option<f64>,
    /// Width of that column; absent, the page's text area.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
}

/// Comment/reviewer presentation attached to display primitives.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DisplayCommentMetadata {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub status: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub author_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub palette_index: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub selected: Option<bool>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DisplayPrimitiveMetadata {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub link_title: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub link_target: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub link_history: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub link_doc_location: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub logical_order: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bidi_level: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub lang: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub decorative: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub aria_label: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub aria_description: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hidden_object: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub group_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub comment: Option<DisplayCommentMetadata>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DisplayListBuildContractMetadata {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub contract_version: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note_areas: Option<Vec<NoteAreaContract>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub resolved_comment_ids: Option<Vec<i64>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub comment_authors: Option<Vec<DisplayCommentAuthorContract>>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DisplayCommentAuthorContract {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub palette_index: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
}

#[cfg(test)]
mod contract_tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn layout_marks_and_controls_require_named_objects() {
        fn check<T: serde::de::DeserializeOwned + Serialize>(
            mut input: Value,
            field: &str,
            valid: Value,
            invalid: &[Value],
        ) {
            let read = |input: &Value| serde_json::from_value::<T>(input.clone());
            let absent = serde_json::to_value(read(&input).unwrap()).unwrap();
            input[field] = Value::Null;
            assert_eq!(serde_json::to_value(read(&input).unwrap()).unwrap(), absent);
            input[field] = valid;
            assert!(serde_json::to_value(read(&input).unwrap()).unwrap()[field].is_object());
            for value in [json!(false), json!("mark"), json!(1), json!([])]
                .iter()
                .chain(invalid)
            {
                input[field] = value.clone();
                let Err(error) = read(&input) else {
                    panic!("accepted {field} = {value}");
                };
                assert!(
                    error.to_string().contains(field),
                    "{field} = {value}: {error}"
                );
            }
        }

        let revision = json!({"revisionId": 5.0, "author": "לי", "date": null, "future": true});
        let invalid = [
            json!({"revisionId": "5"}),
            json!({"author": []}),
            json!({"date": false}),
            json!({"changeBarOnly": null}),
        ];
        for field in ["pPrIns", "pPrDel"] {
            check::<ParagraphAttrs>(json!({}), field, revision.clone(), &invalid);
        }
        for field in ["trackedIns", "trackedDel"] {
            check::<TableRow>(
                json!({"id": 1, "cells": []}),
                field,
                revision.clone(),
                &invalid,
            );
        }
        check::<TableCell>(
            json!({"id": 1, "blocks": []}),
            "trackedMarker",
            json!({"kind": "merge", "info": revision, "vMerge": "cont"}),
            &[
                json!({"kind": "del"}),
                json!({"kind": "other", "info": {}}),
                json!({"kind": "ins", "info": {"date": 12}}),
            ],
        );
        check::<TextRun>(
            json!({"text": "x"}),
            "inlineSdtWidget",
            json!({"kind": "checkbox", "groupId": "g", "pos": 5.0, "controlId": -4.0}),
            &[
                json!({"kind": "checkbox", "pos": 1}),
                json!({"kind": "checkbox", "groupId": "g", "pos": 1.5}),
                json!({"kind": "checkbox", "groupId": "g", "pos": 1, "checked": 0}),
            ],
        );
        check::<TabRun>(
            json!({}),
            "leaderGlyphs",
            json!({"glyph": ".", "count": 4.0, "advance": 3.5}),
            &[
                json!({"count": -1}),
                json!({"count": 1.5}),
                json!({"glyph": 2}),
                json!({"advance": "3"}),
            ],
        );
    }

    #[test]
    fn layout_marks_and_controls_keep_every_field() {
        fn kept<T: serde::de::DeserializeOwned + Serialize>(value: Value) {
            let read: T = serde_json::from_value(value.clone()).unwrap();
            assert_eq!(serde_json::to_value(read).unwrap(), value);
        }
        let revision = json!({"revisionId": 5, "author": "Ann", "date": "2026-10-21T00:00:00Z", "changeBarOnly": true});
        kept::<CellMarker>(
            json!({"kind": "merge", "info": revision, "vMerge": "cont", "vMergeOrig": "rest"}),
        );
        kept::<InlineSdtWidgetAttrs>(json!({
            "kind": "checkbox", "controlKind": "richText", "groupId": "g", "pos": 5, "tag": "t", "alias": "a",
            "checked": true, "controlId": -4, "value": "v", "selectedIndex": 1,
        }));
        kept::<LeaderGlyphIn>(json!({
            "glyph": ".", "count": 4, "advance": 3.5, "font": "Arial", "fontSize": 9.5, "color": "#112233",
        }));
    }

    #[test]
    fn control_groups_keep_their_overlay_fields_and_ignore_properties() {
        let expected = json!({"id": "g", "sdtType": "date", "tag": "born", "controlId": 9});
        for properties in [json!(null), json!([]), json!({"dateFormat": "yyyy"})] {
            let mut input = expected.clone();
            input["properties"] = properties;
            let group: SdtGroup = serde_json::from_value(input).unwrap();
            assert_eq!(serde_json::to_value(group).unwrap(), expected);
        }
    }

    #[test]
    fn revision_numbers_retain_their_spelling_until_drawing() {
        for number in ["5", "5.0", "-0.0", "1e+21", "18446744073709551615"] {
            let text = format!(r#"{{"author":null,"date":null,"revisionId":{number}}}"#);
            let revision: RevisionInfo = serde_json::from_str(&text).unwrap();
            assert_eq!(serde_json::to_string(&revision).unwrap(), text);
        }
    }

    fn empty_page() -> Page {
        let mut paginator = crate::page_flow::Paginator::new(
            Size { w: 600.0, h: 600.0 },
            crate::section_breaks::resolve_page_margins(None),
            crate::prescan::default_columns(),
            None,
        )
        .unwrap();
        paginator.get_current();
        paginator.pages.pop().unwrap()
    }

    #[test]
    fn line_marks_round_trip_without_changing_page_debug() {
        let mut page = empty_page();
        let shell = format!("{page:?}");
        let key = (BlockKey::Str("p1".into()), 2, 5);
        let marks = HashMap::from([(key, vec![true, false, true])]);
        page.unobstructed_lines = marks.clone();
        let taken = page.take_line_marks();
        assert_eq!(taken, marks);
        assert!(page.unobstructed_lines.is_empty());
        assert_eq!(format!("{page:?}"), shell);
        page.put_line_marks(taken);
        assert_eq!(page.unobstructed_lines, marks);
        assert_eq!(format!("{page:?}"), shell);
    }

    #[test]
    fn page_debug_matches_derived_debug_without_unobstructed_lines() {
        let page = empty_page();
        assert!(page.unobstructed_lines.is_empty());
        let compact = format!("{page:?}");
        let pretty = format!("{page:#?}");

        macro_rules! mirror_page {
            ($($field:ident: $ty:ty,)+) => {{
                #[derive(Debug)]
                #[allow(dead_code)]
                struct Page {
                    $($field: $ty,)+
                }
                Page { $($field: page.$field,)+ }
            }};
        }

        let expected = mirror_page! {
            number: u32,
            fragments: Vec<Fragment>,
            float_bands: Vec<PageFloatBand>,
            opening_fragment_geometry: Option<Box<crate::page_flow::OpeningFragmentGeometry>>,
            margins: PageMargins,
            body_margins: Option<PageMargins>,
            body_anchor_margins: Option<PageMargins>,
            size: Size,
            orientation: Option<String>,
            section_index: Option<u64>,
            region_section_index: usize,
            header_footer_refs: Option<HeaderFooterRefs>,
            footnote_ids: Option<Vec<f64>>,
            footnote_reserved_height: Option<f64>,
            footnote_columns: Option<f64>,
            columns: Option<ColumnLayout>,
            section_id: Option<String>,
            section_page_index: Option<u64>,
            section_page_number: Option<u64>,
            page_label: Option<String>,
            page_numbering: Option<crate::regions::PageNumbering>,
            header_distance: Option<f64>,
            footer_distance: Option<f64>,
            page_borders: Option<Box<PageBordersIn>>,
            watermark: Option<WatermarkIn>,
            vertical_align: Option<String>,
            note_areas: Option<Vec<NoteAreaContract>>,
            parity_filler: Option<bool>,
        };
        assert_eq!(compact, format!("{expected:?}"));
        assert_eq!(pretty, format!("{expected:#?}"));
    }

    #[test]
    fn optional_inline_chart_round_trips_and_changes_measurement_identity() {
        let legacy: ImageRun = serde_json::from_value(json!({
            "src": "", "width": 192.0, "height": 96.0
        }))
        .unwrap();
        assert!(legacy.inline_chart.is_none());
        assert!(
            serde_json::to_value(&legacy)
                .unwrap()
                .get("inlineChart")
                .is_none()
        );
        let chart = json!({
            "id": "chart:inline", "width": 192.0, "height": 96.0,
            "chart": {
                "chartType": "column",
                "series": [{"name": "Sales", "categories": ["Q1"], "values": [2.0]}]
            }
        });
        let mut inline = legacy.clone();
        inline.inline_chart = Some(Box::new(serde_json::from_value(chart.clone()).unwrap()));
        assert_ne!(legacy, inline);
        let value = serde_json::to_value(&inline).unwrap();
        assert_eq!(value["inlineChart"], chart);
        assert_eq!(serde_json::from_value::<ImageRun>(value).unwrap(), inline);
        let mut edited = inline.clone();
        edited.inline_chart.as_mut().unwrap().chart["series"][0]["values"][0] = json!(4.0);
        assert_ne!(inline, edited);
    }

    #[test]
    fn optional_table_layout_round_trips_and_changes_measurement_identity() {
        let legacy: TableBlock = serde_json::from_value(json!({"id": 0, "rows": []})).unwrap();
        assert_eq!(legacy.table_layout, None);
        assert!(
            serde_json::to_value(&legacy)
                .unwrap()
                .get("tableLayout")
                .is_none()
        );
        let mut fixed = legacy.clone();
        fixed.table_layout = Some("fixed".to_owned());
        assert_ne!(legacy, fixed);
        let value = serde_json::to_value(&fixed).unwrap();
        assert_eq!(value["tableLayout"], "fixed");
        assert_eq!(serde_json::from_value::<TableBlock>(value).unwrap(), fixed);
        let mut autofit = fixed.clone();
        autofit.table_layout = Some("autofit".to_owned());
        assert_ne!(fixed, autofit);
    }

    #[test]
    fn old_optional_contracts_deserialize_to_noop_defaults() {
        let primitive: DisplayPrimitiveMetadata = serde_json::from_value(json!({})).unwrap();
        let build: DisplayListBuildContractMetadata = serde_json::from_value(json!({})).unwrap();
        let row: TypesetRow = serde_json::from_value(json!({
            "headRun": 0,
            "headChar": 0,
            "tailRun": 0,
            "tailChar": 0,
            "width": 0.0,
            "ascent": 0.0,
            "descent": 0.0,
            "lineHeight": 0.0
        }))
        .unwrap();

        assert_eq!(primitive, DisplayPrimitiveMetadata::default());
        assert_eq!(build, DisplayListBuildContractMetadata::default());
        assert!(row.run_advances.is_none());
        assert!(row.cluster_advances.is_none());
        assert!(row.bidi_slices.is_none());
        assert!(row.glyph_runs.is_none());
    }

    #[test]
    fn section_contract_keeps_partial_records_and_number_spelling() {
        let section = json!({
            "pageSize": {"w": 360.0},
            "margins": {"bottom": null, "gutter": 8, "header": -0.0},
            "headerFooterRefs": {"footerEven": "F", "headerFirst": null},
            "pageNumbering": {"chapterSeparator": "period", "chapterStyle": 1, "start": 2.0},
            "pageBorders": {"top": {"color": "aabbcc", "space": 0.1}},
            "watermark": {"kind": "text", "box": null, "text": "סודי"},
            "noteSettings": {"footnote": {"numStart": 1.0, "position": null,
                "separators": [{"kind": "separator", "noteId": -1}]}}
        });
        let mut input: Input = serde_json::from_value(json!({
            "measured": [], "options": {"sections": [section]}
        }))
        .unwrap();
        input.clamp_column_counts();
        let contract = &input.options.sections.as_ref().unwrap()[0];
        let written = serde_json::to_string(contract).unwrap();
        assert_eq!(serde_json::from_str::<Value>(&written).unwrap(), section);
        assert!(written.contains(r#""header":-0.0"#));
        assert!(written.contains(r#""start":2.0"#));
        assert!(written.contains(r#""noteSettings":{"footnote":{"numStart":1.0"#));
    }

    #[test]
    fn a_section_field_that_cannot_be_read_is_left_out() {
        for field in [
            "pageSize",
            "margins",
            "headerFooterRefs",
            "pageNumbering",
            "noteSettings",
        ] {
            for unread in [json!(false), json!(2), json!("bad"), json!(null)] {
                let section: SectionLayoutContract =
                    serde_json::from_value(json!({"sectionId": "one", (field): unread})).unwrap();
                assert_eq!(json!(section), json!({"sectionId": "one"}), "{field}");
            }
        }
        let section: SectionLayoutContract =
            serde_json::from_value(json!({"pageSize": {"w": "816"}, "margins": {"top": 96}}))
                .unwrap();
        assert_eq!(json!(section), json!({"margins": {"top": 96}}));
    }

    #[test]
    fn present_optional_contracts_round_trip_camel_case() {
        let value = json!({
            "contractVersion": 1,
            "noteAreas": [{
                "pageIndex": 0,
                "kind": "footnote",
                "placement": "pageBottom",
                "notes": [{ "id": 7, "displayLabel": "1" }]
            }],
            "resolvedCommentIds": [4]
        });
        let contract: DisplayListBuildContractMetadata =
            serde_json::from_value(value.clone()).unwrap();
        assert_eq!(serde_json::to_value(contract).unwrap(), value);

        let attrs_value = json!({
            "linkTitle": "ScreenTip",
            "logicalOrder": 3,
            "bidiLevel": 1,
            "decorative": true
        });
        let attrs: DisplayPrimitiveMetadata = serde_json::from_value(attrs_value.clone()).unwrap();
        assert_eq!(serde_json::to_value(attrs).unwrap(), attrs_value);
    }
}
