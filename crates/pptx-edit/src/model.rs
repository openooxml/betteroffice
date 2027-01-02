use std::collections::BTreeMap;

use base64::Engine as _;
use ooxml_drawingml::{LineEnd, ShapeFill, ShapeOutline};
use pptx_parse::{BlipEffect, GraphicFrameData, Placeholder};

pub use pptx_parse::{
    CommentFlavor, SlideTransition, TextCaps, TransitionDirection, TransitionEffect,
    TransitionMotion, TransitionOrientation, TransitionSpeed,
};
use serde::{Deserialize, Serialize};
use thiserror::Error;

#[derive(Clone, Copy, Debug, Default, Eq, Hash, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum EditOrigin {
    #[default]
    Local,
    Agent,
    Remote,
    System,
}

#[derive(Clone, Debug, Default, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct EditCtx {
    pub origin: EditOrigin,
    pub author: String,
}

impl EditCtx {
    pub fn local(author: impl Into<String>) -> Self {
        Self {
            origin: EditOrigin::Local,
            author: author.into(),
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextStyle {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub font_size_pt: Option<f64>,
    pub color: Option<String>,
    pub font_family: Option<String>,
    pub underline: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub strike: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub spacing_pt: Option<f64>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub baseline_pct: Option<f64>,
    /// `a:rPr@kern`: the smallest size, in points, the run is kerned at.
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub kern_pt: Option<f64>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub caps: Option<TextCaps>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextStylePatch {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub font_size_pt: Option<f64>,
    pub color: Option<String>,
    pub font_family: Option<String>,
    pub underline: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub strike: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub spacing_pt: Option<f64>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub baseline_pct: Option<f64>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextRunSnapshot {
    pub text: String,
    pub style: TextStyle,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphSnapshot {
    pub id: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub source_paragraphs: Vec<ParagraphSource>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub preserved_xml: Option<String>,
    pub alignment: Option<String>,
    pub level: u32,
    pub bullet_json: Option<String>,
    /// The left margin in EMU an edit gave the paragraph.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "pptx_parse::PageNumber")]
    pub margin_left: Option<i64>,
    /// The first-line indent in EMU an edit gave the paragraph.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "pptx_parse::PageNumber")]
    pub indent: Option<i64>,
    pub runs: Vec<TextRunSnapshot>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ParagraphSource {
    pub id: String,
    pub xml: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct StorySnapshot {
    pub id: String,
    pub length: u32,
    pub paragraphs: Vec<ParagraphSnapshot>,
}

impl StorySnapshot {
    pub fn plain_text(&self) -> String {
        self.paragraphs
            .iter()
            .map(|paragraph| {
                paragraph
                    .runs
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>()
            })
            .collect::<Vec<_>>()
            .join("\n")
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeSnapshot {
    pub id: String,
    pub source_id: u32,
    pub kind: ShapeKind,
    pub name: String,
    /// `cNvPr/@title`, the alternative-text title.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    /// `cNvPr/@descr`, the alternative-text description.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub description: Option<String>,
    /// True when `cNvPr` carries the a16 decorative extension.
    #[serde(default, skip_serializing_if = "is_false")]
    pub decorative: bool,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// The rectangle a group made in this session places its shapes in; it is drawn at the
    /// group's own. A group from the file keeps this in its source.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub child_frame: Option<ShapeRect>,
    /// The geometry the shape draws at, present only while it has none of
    /// its own.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub inherited: Option<InheritedGeometry>,
    /// Hides this shape and its descendants.
    #[serde(default, skip_serializing_if = "is_false")]
    pub hidden: bool,
    #[serde(default, skip_serializing_if = "is_false")]
    pub text_box: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_anchor: Option<TextVerticalAnchor>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub autofit: Option<TextAutofitMode>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_insets: Option<TextInsets>,
    #[serde(default, skip_serializing_if = "is_false")]
    pub aspect_ratio_locked: bool,
    pub geometry: String,
    pub adjust_values: BTreeMap<String, f64>,
    pub placeholder: Option<Placeholder>,
    pub fill: Option<ShapeFill>,
    pub resolved_fill_color: Option<String>,
    pub outline: Option<ShapeOutline>,
    pub resolved_outline_color: Option<String>,
    pub media_part_path: Option<String>,
    /// Image data added to this session, retained across saves.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub pending_media: Option<PendingMedia>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub blip_effects: Vec<BlipEffect>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub table_structure: Option<pptx_parse::TableStructure>,
    pub graphic: Option<GraphicFrameData>,
    pub text_stories: Vec<StorySnapshot>,
    pub children: Vec<ShapeSnapshot>,
}

/// The transform a placeholder takes from its layout or master.
#[derive(
    Clone, Copy, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub struct InheritedGeometry {
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub x: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub y: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub width: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub height: i64,
    pub rotation_deg: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

/// Image data shared by editing peers.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct PendingMedia {
    pub content_type: String,
    pub base64: String,
}

fn is_false(value: &bool) -> bool {
    !value
}

#[derive(
    Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub enum ShapeKind {
    Shape,
    Picture,
    GraphicFrame,
    Group,
}

pub use pptx_parse::HeaderFooterSettings;

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideHeaderFooterText {
    pub shape_id: String,
    pub text: String,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideDateText {
    pub shape_id: String,
    pub text: String,
    pub field: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideHeaderFooter {
    pub footer: Option<SlideHeaderFooterText>,
    pub slide_number: Option<SlideHeaderFooterText>,
    pub date: Option<SlideDateText>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideLayoutSnapshot {
    #[serde(default)]
    pub header_footer: Option<HeaderFooterSettings>,
    pub name: Option<String>,
    pub r#type: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideSnapshot {
    #[serde(default)]
    pub header_footer: Option<SlideHeaderFooter>,
    #[serde(default)]
    pub title: Option<String>,
    /// Left out of the slide show, as `read_content` reports it; elsewhere only `Some(true)`.
    #[serde(default)]
    pub hidden: Option<bool>,
    /// The visibility an edit gave the slide, where the source part has another.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hidden_edit: Option<bool>,
    #[serde(default)]
    pub layout: Option<SlideLayoutSnapshot>,
    pub id: String,
    pub source_part_path: Option<String>,
    pub layout_part_path: Option<String>,
    pub name: Option<String>,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub notes: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background: Option<ShapeFill>,
    /// An edit changed the background from what the source part declares, so
    /// `background` stands for the slide whatever `p:bg` that part holds.
    #[serde(default, skip_serializing_if = "is_false")]
    pub background_edited: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub transition: Option<Box<SlideTransition>>,
    pub shapes: Vec<ShapeSnapshot>,
}

/// One slide's snapshot plus deck geometry — the slide-scoped render input.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideScope {
    /// The slide's position in deck order.
    pub index: usize,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub slide_part_paths: Vec<Option<String>>,
    pub slide: SlideSnapshot,
    pub width_emu: i64,
    pub height_emu: i64,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct DeckSnapshot {
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub width_emu: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub height_emu: i64,
    pub slides: Vec<SlideSnapshot>,
    #[serde(default, skip_serializing_if = "legacy_comment_flavor")]
    pub comment_flavor: CommentFlavor,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub comments: Vec<CommentSnapshot>,
}

fn legacy_comment_flavor(flavor: &CommentFlavor) -> bool {
    *flavor == CommentFlavor::Legacy
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct CommentSnapshot {
    pub id: String,
    pub slide_id: String,
    pub author: String,
    pub initials: String,
    pub text: String,
    pub created: Option<String>,
    #[hyperfly(via = "pptx_parse::PageNumber")]
    pub x_emu: i64,
    #[hyperfly(via = "pptx_parse::PageNumber")]
    pub y_emu: i64,
    pub parent_id: Option<String>,
    pub resolved: bool,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct CommentReceipt {
    pub comment_id: String,
    pub slide_id: String,
    pub parent_id: Option<String>,
    pub resolved: bool,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideReceipt {
    pub slide_id: String,
    pub from_index: Option<u32>,
    pub to_index: Option<u32>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub index: u32,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeZOrderReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub from_index: u32,
    pub to_index: u32,
}

/// The width and height every slide of a deck has, in EMU.
#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(deny_unknown_fields)]
pub struct SlideSize {
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub width: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub height: i64,
}

impl SlideSize {
    /// The shortest and longest side a PPTX file may store.
    pub const RANGE: std::ops::RangeInclusive<i64> = pptx_parse::SLIDE_SIDE;

    pub(crate) fn is_valid(self) -> bool {
        Self::RANGE.contains(&self.width) && Self::RANGE.contains(&self.height)
    }
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub struct SlideSizeReceipt {
    pub before: SlideSize,
    pub after: SlideSize,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TransformReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: ShapeRect,
    pub after: ShapeRect,
}

#[derive(
    Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub struct ShapeRect {
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub x: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub y: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub width: i64,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub height: i64,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextReceipt {
    pub story_id: String,
    pub start: u32,
    pub end: u32,
    pub text: String,
}

/// Vertical text alignment (`a:bodyPr/@anchor`) for a text body.
#[derive(
    Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum TextVerticalAnchor {
    #[serde(rename = "t")]
    Top,
    #[serde(rename = "ctr")]
    Center,
    #[serde(rename = "b")]
    Bottom,
}

impl TextVerticalAnchor {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Top => "t",
            Self::Center => "ctr",
            Self::Bottom => "b",
        }
    }
}

/// Text autofit mode (`a:normAutofit` or `a:noAutofit`) for an added text box.
#[derive(
    Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "lowercase")]
pub enum TextAutofitMode {
    Normal,
    None,
}

impl TextAutofitMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Normal => "normal",
            Self::None => "none",
        }
    }
}

/// Text body margins (`a:bodyPr/@lIns`, `tIns`, `rIns`, `bIns`), in EMU.
#[derive(
    Clone, Copy, Debug, Default, Eq, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextInsets {
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub left: Option<i64>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub top: Option<i64>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub right: Option<i64>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub bottom: Option<i64>,
}

impl TextInsets {
    pub fn is_empty(&self) -> bool {
        self.left.is_none() && self.top.is_none() && self.right.is_none() && self.bottom.is_none()
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeDraft {
    pub name: String,
    pub rect: ShapeRect,
    pub text: String,
    pub style: TextStyle,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub text_anchor: Option<TextVerticalAnchor>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub autofit: Option<TextAutofitMode>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub text_insets: Option<TextInsets>,
}

#[derive(
    Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(deny_unknown_fields)]
pub struct ShapePoint {
    pub x: i64,
    pub y: i64,
}

/// The side of a box a routed connector leaves or arrives at.
#[derive(
    Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "lowercase")]
pub enum ConnectorSide {
    Top,
    Right,
    Bottom,
    Left,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct LineDraft {
    #[serde(default = "default_line_name")]
    pub name: String,
    pub from: ShapePoint,
    pub to: ShapePoint,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub geometry: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub stroke: Option<ShapeStroke>,
    /// With `to_side`, routes a bent connector; the route picks the `bentConnector` preset.
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub from_side: Option<ConnectorSide>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub to_side: Option<ConnectorSide>,
    /// How far, in EMU, a route runs past its ends when it has to turn back; at least 2,500.
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub detour: Option<i64>,
    /// Bend positions of a bent connector as fractions of its frame, replacing the computed ones.
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub adjust_values: Option<BTreeMap<String, f64>>,
}

impl Default for LineDraft {
    fn default() -> Self {
        Self {
            name: default_line_name(),
            from: ShapePoint::default(),
            to: ShapePoint::default(),
            geometry: None,
            stroke: None,
            from_side: None,
            to_side: None,
            detour: None,
            adjust_values: None,
        }
    }
}

fn default_line_name() -> String {
    "Line".to_owned()
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct PresetShapeDraft {
    pub name: String,
    pub geometry: String,
    pub rect: ShapeRect,
    pub fill: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub style: Option<TextStyle>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub text_anchor: Option<TextVerticalAnchor>,
}

/// A new table with even column widths and row heights, a header row and banded rows, in the
/// deck's default table style.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TableDraft {
    #[serde(default = "default_table_name")]
    pub name: String,
    pub rect: ShapeRect,
    /// 1 to 75, as in PowerPoint.
    pub rows: u32,
    /// 1 to 75, as in PowerPoint.
    pub columns: u32,
    /// Cell texts row by row; missing rows and cells stay empty.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub cells: Vec<Vec<String>>,
}

fn default_table_name() -> String {
    "Table".to_owned()
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct PictureDraft {
    pub name: String,
    pub rect: ShapeRect,
    pub content_type: String,
    #[serde(rename = "mediaBase64", with = "picture_media_base64")]
    #[hyperfly(via = "MediaBase64")]
    pub media_bytes: Vec<u8>,
}

/// Picture bytes as the JSON of a draft holds them.
#[derive(Clone, hyperfly_core::typed::Typed)]
pub(crate) struct MediaBase64(String);

impl From<Vec<u8>> for MediaBase64 {
    fn from(bytes: Vec<u8>) -> Self {
        Self(base64::engine::general_purpose::STANDARD.encode(bytes))
    }
}

impl TryFrom<MediaBase64> for Vec<u8> {
    type Error = base64::DecodeError;

    fn try_from(text: MediaBase64) -> Result<Self, Self::Error> {
        base64::engine::general_purpose::STANDARD.decode(text.0)
    }
}

mod picture_media_base64 {
    use base64::Engine as _;
    use serde::{Deserialize, Deserializer, Serializer};

    pub fn serialize<S: Serializer>(bytes: &[u8], serializer: S) -> Result<S::Ok, S::Error> {
        serializer.serialize_str(&base64::engine::general_purpose::STANDARD.encode(bytes))
    }

    pub fn deserialize<'de, D: Deserializer<'de>>(deserializer: D) -> Result<Vec<u8>, D::Error> {
        let encoded = String::deserialize(deserializer)?;
        base64::engine::general_purpose::STANDARD
            .decode(encoded)
            .map_err(serde::de::Error::custom)
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeStroke {
    pub color: Option<String>,
    pub width_pt: Option<f64>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub dash: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub head_end: Option<LineEnd>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub tail_end: Option<LineEnd>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeFillReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: Option<String>,
    pub after: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SlideBackgroundReceipt {
    pub slide_id: String,
    pub before: Option<ShapeFill>,
    pub after: Option<ShapeFill>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideHiddenReceipt {
    pub slide_id: String,
    /// `None` when the deck was stored before slide visibility was read.
    pub before: Option<bool>,
    pub after: bool,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideTransitionReceipt {
    /// The slides whose transition was different.
    pub changed_slides: Vec<String>,
    pub after: Option<SlideTransition>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeStrokeReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: Option<ShapeStroke>,
    pub after: Option<ShapeStroke>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct UngroupReceipt {
    pub slide_id: String,
    /// The group that is gone.
    pub shape_id: String,
    /// Its shapes in paint order, now on the slide itself.
    pub shape_ids: Vec<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeAdjustReceipt {
    pub slide_id: String,
    pub shape_id: String,
    pub before: BTreeMap<String, f64>,
    pub after: BTreeMap<String, f64>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeRotationReceipt {
    pub slide_id: String,
    pub shape_id: String,
    /// Clockwise degrees.
    pub before: f64,
    pub after: f64,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum UpdateOrigin {
    Local,
    Remote,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct UpdateEvent {
    pub update: Vec<u8>,
    pub origin: UpdateOrigin,
}

#[derive(Debug, Error)]
pub enum EditError {
    #[error("invalid client ID {0}")]
    InvalidClientId(u64),
    #[error("could not parse PPTX: {0}")]
    Parse(String),
    #[error("invalid deck state: {0}")]
    InvalidState(String),
    #[error("invalid yrs update: {0}")]
    InvalidUpdate(String),
    #[error("invalid yrs state vector: {0}")]
    InvalidStateVector(String),
    #[error("slide {0:?} was not found")]
    SlideNotFound(String),
    #[error("shape {0:?} was not found")]
    ShapeNotFound(String),
    #[error("story {0:?} was not found")]
    StoryNotFound(String),
    #[error("comment {0:?} was not found")]
    CommentNotFound(String),
    #[error("invalid comment: {0}")]
    InvalidComment(String),
    #[error("index {index} is outside length {length}")]
    OutOfBounds { index: u32, length: u32 },
    #[error("text range {start}..{end} crosses a paragraph boundary")]
    ParagraphBoundary { start: u32, end: u32 },
    #[error("invalid shape geometry: {0}")]
    InvalidGeometry(String),
    #[error("invalid slide size {width} by {height}: each side must be 914400 to 51206400 EMU")]
    InvalidSlideSize { width: i64, height: i64 },
    #[error("invalid slide transition: {0}")]
    InvalidTransition(String),
    #[error("invalid fill: {0}")]
    InvalidFill(String),
    #[error("invalid shape adjustment: {0}")]
    InvalidAdjustment(String),
    #[error("invalid table: {0}")]
    InvalidTable(String),
    #[error(
        "adding tables, changing the slide size or a transition, numbering or bulleting paragraphs, hiding a slide, grouping shapes and changing table rows or columns are unavailable in collaborative mode; edit the shapes and cell text instead, or make the change outside the shared session"
    )]
    CollaborativeStructureOperation,
    #[error("invalid text: {0}")]
    InvalidText(String),
    #[error("update observer failed: {0}")]
    Observer(String),
    #[error("JSON boundary error: {0}")]
    Json(String),
    #[error("could not write PPTX: {0}")]
    Write(String),
}

pub type EditResult<T> = Result<T, EditError>;

/// The message of a JSON error without its line and column, which say nothing about a text the
/// program wrote itself.
pub(crate) fn message_without_place(error: &serde_json::Error) -> String {
    let message = error.to_string();
    let place = format!(" at line {} column {}", error.line(), error.column());
    message
        .strip_suffix(&place)
        .map_or_else(|| message.clone(), str::to_owned)
}

/// Rejects characters XML 1.0 cannot carry, so a bad edit fails loudly
/// instead of producing an unopenable file at save time.
pub(crate) fn validate_xml_text(value: &str) -> EditResult<()> {
    match value
        .chars()
        .find(|character| !legal_xml_character(*character))
    {
        Some(character) => Err(EditError::InvalidText(format!(
            "character U+{:04X} cannot be stored in a PPTX file",
            character as u32
        ))),
        None => Ok(()),
    }
}

fn legal_xml_character(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{a}' | '\u{d}')
        || ('\u{20}'..='\u{d7ff}').contains(&character)
        || ('\u{e000}'..='\u{fffd}').contains(&character)
        || ('\u{10000}'..='\u{10ffff}').contains(&character)
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextParagraphDraft {
    pub alignment: Option<String>,
    #[serde(default = "Option::default", skip_serializing_if = "Option::is_none")]
    pub bullet: Option<bool>,
    pub runs: Vec<TextRunDraft>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct TextRunDraft {
    pub text: String,
    #[serde(default)]
    pub style: TextStyle,
}
