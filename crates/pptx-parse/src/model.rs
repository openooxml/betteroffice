use std::collections::BTreeMap;

pub use ooxml_drawingml::ShapeStyle;
use ooxml_drawingml::{
    ColorMap, ColorValue, GeometryPathCommand, ShapeEffects, ShapeFill, ShapeOutline,
    StyleReference, TableStyleList, Theme, ThemeFormatScheme,
};
use serde::{Deserialize, Serialize};

use crate::comments::{Comment, CommentAuthor, CommentFlavor};
use crate::inventory::{NotesSource, SlideSource};
use crate::relationships::Relationship;

pub use ooxml_drawingml::chart::{
    ChartAxes, ChartAxis, ChartDataLabels, ChartLegend, ChartMarker, ChartPlotGroup, ChartPoint,
    ChartPointLabel, ChartSeries, ChartSpace, ChartTextProperties,
};

/// Shape elements counted by source ordinals.
#[derive(
    Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub(crate) enum ShapeElements {
    WithConnectors,
    #[default]
    WithoutConnectors,
}

impl ShapeElements {
    fn is_legacy(&self) -> bool {
        *self == Self::WithoutConnectors
    }

    pub(crate) fn contains(self, local: &str) -> bool {
        matches!(local, "sp" | "pic" | "graphicFrame" | "grpSp")
            || (self == Self::WithConnectors && local == "cxnSp")
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct PptxPackage {
    pub presentation: Presentation,
    pub slides: Vec<Slide>,
    pub layouts: Vec<SlideLayout>,
    pub masters: Vec<SlideMaster>,
    pub themes: Vec<ThemePart>,
    /// Absent from packages serialized before charts were parsed.
    #[serde(default)]
    pub charts: Vec<ChartPart>,
    /// The drawing PowerPoint saves beside each SmartArt graphic.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub diagram_drawings: Vec<DiagramDrawing>,
    pub media: Vec<MediaPart>,
    /// Absent from packages serialized before table styles were parsed.
    #[serde(default, skip_serializing_if = "TableStyleList::is_empty")]
    pub table_styles: TableStyleList,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub comment_authors: Vec<CommentAuthor>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub comments: Vec<Comment>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub comment_flavor: Option<CommentFlavor>,
    pub relationships: BTreeMap<String, Vec<Relationship>>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub(crate) layout_custom_prompt_shapes: BTreeMap<String, Vec<u32>>,
    #[serde(skip)]
    pub(crate) parts: Vec<PackagePart>,
    /// Source bytes for verbatim member passthrough on save.
    #[serde(skip)]
    pub(crate) source_container: ooxml_opc::SourceContainer,
    #[serde(default, skip_serializing_if = "ShapeElements::is_legacy")]
    pub(crate) shape_elements: ShapeElements,
    /// Source inventories of the slide parts, by part path, found while parsing.
    #[serde(skip)]
    pub(crate) sources: BTreeMap<String, SlideSource>,
    /// Notes pages, by the part path of the slide they belong to.
    #[serde(skip)]
    pub(crate) notes_sources: BTreeMap<String, NotesSource>,
}

fn has_click(bytes: &[u8]) -> bool {
    const NAME: &[u8] = b"hlinkClick";
    bytes.windows(NAME.len()).any(|name| name == NAME)
}

impl PptxPackage {
    #[doc(hidden)]
    pub fn layout_placeholder_has_custom_prompt(&self, part_path: &str, shape_id: u32) -> bool {
        self.layout_custom_prompt_shapes
            .get(part_path)
            .is_some_and(|ids| ids.binary_search(&shape_id).is_ok())
    }

    pub fn part_bytes(&self, path: &str) -> Option<&[u8]> {
        self.parts
            .iter()
            .find(|part| part.path == path)
            .map(|part| part.bytes.as_slice())
    }

    /// Authored other-style levels, including explicitly empty levels when source is attached.
    pub fn master_other_style_levels(&self, master: &SlideMaster) -> [bool; 9] {
        let mut levels = std::array::from_fn(|index| {
            master
                .text_styles
                .other
                .get(index)
                .is_some_and(|properties| properties != &ParagraphProperties::default())
        });
        let Some(bytes) = self.part_bytes(&master.part_path) else {
            return levels;
        };
        let limits = crate::xml::ParseLimits::default();
        let mut budget = crate::xml::ParseBudget::new(&limits);
        let Ok(root) = crate::xml::parse_xml(bytes, &master.part_path, &mut budget) else {
            return levels;
        };
        let other = root
            .child("txStyles")
            .and_then(|styles| styles.child("otherStyle"));
        for (index, present) in levels.iter_mut().enumerate() {
            *present |= other
                .and_then(|style| style.child(&format!("lvl{}pPr", index + 1)))
                .is_some();
        }
        levels
    }

    /// The click targets of a part's whole shapes by shape id, read from the source bytes.
    #[doc(hidden)]
    pub fn shape_clicks(&self, path: &str) -> BTreeMap<u32, ShapeClick> {
        self.part_bytes(path)
            .filter(|bytes| has_click(bytes))
            .and_then(|bytes| {
                let limits = crate::xml::ParseLimits::default();
                let mut budget = crate::xml::ParseBudget::new(&limits);
                crate::xml::parse_xml(bytes, path, &mut budget).ok()
            })
            .map(|root| crate::drawing::shape_clicks(&root))
            .unwrap_or_default()
    }

    /// The drawing part of a diagram and its click targets by the place of a shape among the
    /// visible ones. `None` when its shapes cannot be matched and a target may be lost.
    #[doc(hidden)]
    pub fn diagram_clicks(&self, path: &str) -> Option<(String, BTreeMap<u32, ShapeClick>)> {
        self.matched_diagram_clicks(path).or_else(|| {
            let lost = self
                .parts
                .iter()
                .any(|part| part.path.contains("/diagrams/") && has_click(&part.bytes));
            (!lost).then(|| (path.to_owned(), BTreeMap::new()))
        })
    }

    fn matched_diagram_clicks(&self, path: &str) -> Option<(String, BTreeMap<u32, ShapeClick>)> {
        fn references<'a>(nodes: &'a [ShapeNode], frames: &mut Vec<(&'a str, &'a [String])>) {
            for node in nodes {
                match node {
                    ShapeNode::Group(group) => references(&group.children, frames),
                    ShapeNode::GraphicFrame(frame) => {
                        if let GraphicFrameData::Diagram {
                            drawing_part_path: Some(part),
                            relationship_ids,
                        } = &frame.data
                        {
                            frames.push((part, relationship_ids));
                        }
                    }
                    _ => {}
                }
            }
        }

        let drawing = self.diagram_drawings.iter().find(|d| d.part_path == path)?;
        if !self.has_parts() || drawing.synthesis_extent.is_some() {
            return Some((path.to_owned(), BTreeMap::new()));
        }
        let (rels, ids, single) = self.slides.iter().find_map(|slide| {
            let mut frames = Vec::new();
            references(&slide.shapes, &mut frames);
            let (_, ids) = frames.iter().find(|(part, _)| *part == path)?;
            let rels = self.relationships.get(&slide.part_path)?;
            Some((rels, *ids, frames.len() == 1))
        })?;
        let data = ids.iter().find_map(|id| {
            rels.iter()
                .find(|r| r.id == *id && r.has_type("/diagramData"))?
                .resolved_target
                .as_deref()
        })?;
        let limits = crate::xml::ParseLimits::default();
        let mut budget = crate::xml::ParseBudget::new(&limits);
        let mut related = rels.iter().filter(|r| r.has_type("/diagramDrawing"));
        let first = related.next();
        let explicit = if first.is_some()
            && let Some(bytes) = self.part_bytes(data)
        {
            let root = crate::xml::parse_xml(bytes, data, &mut budget.scratch()).ok()?;
            root.descendants_named("dataModelExt")
                .first()
                .and_then(|ext| {
                    ext.attribute("relId")
                        .or_else(|| ext.attribute_local("relId"))
                })
                .and_then(|id| {
                    rels.iter()
                        .find(|r| r.id == id && r.has_type("/diagramDrawing"))
                })
        } else {
            None
        };
        let only = first.filter(|_| single && related.next().is_none());
        let part = if let Some(rel) = explicit.or(only) {
            rel.resolved_target.clone()?
        } else if path == data {
            let (dir, name) = data.rsplit_once('/')?;
            format!("{dir}/drawing{}", name.strip_prefix("data")?)
        } else {
            path.to_owned()
        };
        let bytes = self.part_bytes(&part)?;
        if !has_click(bytes) {
            return Some((part, BTreeMap::new()));
        }
        let root = crate::xml::parse_xml(bytes, &part, &mut budget).ok()?;
        let targets = crate::drawing::diagram_clicks(&root, drawing, &mut budget)?;
        Some((part, targets))
    }

    /// False for packages recovered from a collaboration update, which carry
    /// the parsed model but not the raw part bytes.
    pub fn has_parts(&self) -> bool {
        !self.parts.is_empty()
    }

    /// Where a slide part's shapes sit in its XML and what the model leaves out; `None` for
    /// packages not parsed from file bytes.
    pub fn slide_source(&self, part_path: &str) -> Option<&SlideSource> {
        self.sources.get(part_path)
    }

    /// The notes page of the slide at `slide_part_path`, when the package was parsed with one.
    pub fn notes_source(&self, slide_part_path: &str) -> Option<&NotesSource> {
        self.notes_sources.get(slide_part_path)
    }

    /// Whether source ordinals include connectors.
    pub fn models_connectors(&self) -> bool {
        self.shape_elements == ShapeElements::WithConnectors
    }

    pub fn replace_part(&mut self, path: &str, bytes: Vec<u8>) -> bool {
        let Some(part) = self.parts.iter_mut().find(|part| part.path == path) else {
            return false;
        };
        part.bytes = bytes;
        true
    }
}

#[derive(Clone, Debug, PartialEq)]
pub(crate) struct PackagePart {
    pub path: String,
    pub bytes: Vec<u8>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct Presentation {
    pub part_path: String,
    pub width_emu: i64,
    pub height_emu: i64,
    /// `p:presentation/@firstSlideNum`.
    #[serde(
        default = "default_first_slide_num",
        skip_serializing_if = "is_default_first_slide_num"
    )]
    pub first_slide_num: i32,
    pub slides: Vec<SlideReference>,
    pub master_part_paths: Vec<String>,
    /// `p:defaultTextStyle`, one entry per list level.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub default_text_style: Vec<ParagraphProperties>,
    /// `p:defaultTextStyle/a:defPPr`, under every level.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub default_text_paragraph: Option<Box<ParagraphProperties>>,
}

fn default_first_slide_num() -> i32 {
    1
}

fn is_default_first_slide_num(value: &i32) -> bool {
    *value == default_first_slide_num()
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideReference {
    pub id: u32,
    pub relationship_id: String,
    pub part_path: String,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct Slide {
    pub part_path: String,
    pub name: Option<String>,
    pub layout_part_path: Option<String>,
    pub show_master_shapes: bool,
    pub background: Option<ShapeFill>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_picture: Option<Box<PictureFill>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_reference: Option<StyleReference>,
    /// `p:cSld` declares `p:bg`, whatever fill it holds; `false` in packages
    /// stored before it was read.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub declares_background: bool,
    pub shapes: Vec<ShapeNode>,
    /// `p:clrMapOvr/a:overrideClrMapping`; absent when the parent map applies.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color_map_override: Option<ColorMap>,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub notes: String,
    /// `p:sld/@show` negated; `None` in packages stored before slide visibility was read.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hidden: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub transition: Option<Box<crate::SlideTransition>>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct HeaderFooterSettings {
    pub slide_number: bool,
    pub footer: bool,
    pub date: bool,
    pub header: bool,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideLayout {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_footer: Option<HeaderFooterSettings>,
    pub part_path: String,
    pub name: Option<String>,
    pub layout_type: Option<String>,
    pub master_part_path: Option<String>,
    pub show_master_shapes: bool,
    pub background: Option<ShapeFill>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_picture: Option<Box<PictureFill>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_reference: Option<StyleReference>,
    pub shapes: Vec<ShapeNode>,
    /// `p:clrMapOvr/a:overrideClrMapping`; absent when the master map applies.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color_map_override: Option<ColorMap>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SlideMaster {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_footer: Option<HeaderFooterSettings>,
    pub part_path: String,
    pub name: Option<String>,
    pub theme_part_path: Option<String>,
    pub layout_part_paths: Vec<String>,
    pub background: Option<ShapeFill>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_picture: Option<Box<PictureFill>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_reference: Option<StyleReference>,
    pub shapes: Vec<ShapeNode>,
    pub text_styles: TextStyleSet,
    /// `p:clrMap`; absent from packages serialized before it was parsed.
    #[serde(default, skip_serializing_if = "ColorMap::is_identity")]
    pub color_map: ColorMap,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ThemePart {
    pub part_path: String,
    pub theme: Theme,
    /// Absent from packages serialized before `a:fmtScheme` was parsed.
    #[serde(default, skip_serializing_if = "ThemeFormatScheme::is_empty")]
    pub format_scheme: ThemeFormatScheme,
    /// `a:bgFillStyleLst` picture entries, indexed as `p:bgRef` names them.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub background_pictures: Vec<Option<PictureFill>>,
}

/// A chart part resolved against one referenced presentation theme.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ChartPart {
    pub part_path: String,
    pub theme_part_path: Option<String>,
    pub chart: ChartSpace,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct MediaPart {
    pub part_path: String,
    pub content_type: String,
    #[serde(
        serialize_with = "serialize_media_bytes",
        deserialize_with = "deserialize_media_bytes"
    )]
    #[hyperfly(via = "hyperfly_core::typed::Bytes")]
    pub bytes: Vec<u8>,
}

/// Writes base64: a JSON integer array inflates the payload about fourfold.
fn serialize_media_bytes<S>(bytes: &[u8], serializer: S) -> Result<S::Ok, S::Error>
where
    S: serde::Serializer,
{
    use base64::Engine as _;
    serializer.serialize_str(&base64::engine::general_purpose::STANDARD.encode(bytes))
}

/// Also accepts the integer arrays written before schema 2.2.
fn deserialize_media_bytes<'de, D>(deserializer: D) -> Result<Vec<u8>, D::Error>
where
    D: serde::Deserializer<'de>,
{
    use base64::Engine as _;
    use serde::de::Error as _;

    #[derive(Deserialize)]
    #[serde(untagged)]
    enum Bytes {
        Base64(String),
        Integers(Vec<u8>),
    }

    match Bytes::deserialize(deserializer)? {
        Bytes::Base64(encoded) => base64::engine::general_purpose::STANDARD
            .decode(encoded)
            .map_err(D::Error::custom),
        Bytes::Integers(bytes) => Ok(bytes),
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum ShapeNode {
    Shape(Shape),
    Picture(Picture),
    GraphicFrame(GraphicFrame),
    Group(GroupShape),
}

impl ShapeNode {
    pub fn id(&self) -> u32 {
        match self {
            Self::Shape(shape) => shape.base.id,
            Self::Picture(picture) => picture.base.id,
            Self::GraphicFrame(frame) => frame.base.id,
            Self::Group(group) => group.base.id,
        }
    }
}

#[doc(hidden)]
#[derive(Clone, Debug, PartialEq)]
pub struct ShapeClick {
    pub relationship_id: Option<String>,
    pub action: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeBase {
    pub id: u32,
    pub name: String,
    /// `cNvPr/@title`, the alternative-text title.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    pub description: Option<String>,
    /// True when `cNvPr` carries the a16 decorative extension.
    #[serde(default, skip_serializing_if = "is_false")]
    pub decorative: bool,
    pub hidden: bool,
    pub placeholder: Option<Placeholder>,
    pub transform: ShapeTransform,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ShapeTransform {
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
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub child_x: Option<i64>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub child_y: Option<i64>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub child_width: Option<i64>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub child_height: Option<i64>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct Placeholder {
    pub placeholder_type: Option<String>,
    pub index: Option<u32>,
    pub orientation: Option<String>,
    pub size: Option<String>,
}

/// A slide holds one of each of these, so they inherit by type: PowerPoint
/// writes a slide number as `idx="12"` over a master's `idx="4"` and still
/// draws it where the master put it (#797).
const SINGLETON_PLACEHOLDERS: [&str; 5] = ["title", "sldNum", "dt", "ftr", "hdr"];

impl Placeholder {
    /// Whether this placeholder and `other` fill the same slot, so one
    /// inherits from the other.
    pub fn matches(&self, other: &Placeholder) -> bool {
        let left_type = normalize_placeholder_type(self.placeholder_type.as_deref());
        let right_type = normalize_placeholder_type(other.placeholder_type.as_deref());
        if SINGLETON_PLACEHOLDERS.contains(&left_type)
            || SINGLETON_PLACEHOLDERS.contains(&right_type)
        {
            return left_type == right_type;
        }
        match (self.index, other.index) {
            (Some(left), Some(right)) => left == right,
            _ => left_type == right_type,
        }
    }
}

fn normalize_placeholder_type(value: Option<&str>) -> &str {
    match value.unwrap_or("body") {
        "ctrTitle" => "title",
        "obj" => "body",
        value => value,
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct Shape {
    #[serde(flatten)]
    pub base: ShapeBase,
    pub geometry: String,
    #[serde(
        default = "has_preset_geometry_default",
        skip_serializing_if = "is_preset_geometry"
    )]
    pub has_preset_geometry: bool,
    /// Custom paths in shape-relative coordinates.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub paths: Vec<CustomGeometryPath>,
    /// Theme formatting and text defaults.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style: Option<Box<ShapeStyle>>,
    #[serde(default)]
    pub adjust_values: BTreeMap<String, f64>,
    #[serde(default, skip_serializing_if = "is_false")]
    pub use_bg_fill: bool,
    pub fill: Option<ShapeFill>,
    /// The image behind an `a:blipFill`, when the fill is a stretched picture.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub picture_fill: Option<Box<PictureFill>>,
    pub outline: Option<ShapeOutline>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub effects: Option<ShapeEffects>,
    pub text: Option<TextBody>,
}

/// An `a:blipFill` on a shape: the image, and the box it stretches into.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct PictureFill {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub relationship_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub media_part_path: Option<String>,
    #[serde(default, skip_serializing_if = "PictureCrop::is_whole")]
    pub crop: PictureCrop,
    /// `a:stretch/a:fillRect` insets, in thousandths of a percent of the box.
    #[serde(default, skip_serializing_if = "PictureCrop::is_whole")]
    pub fill_rect: PictureCrop,
    /// `a:tile`: the picture repeats at its own size instead of stretching.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub tile: Option<PictureTile>,
    /// Bitmap effects in document order.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub effects: Vec<BlipEffect>,
}

/// `a:blipFill/a:tile`. The offset, alignment and flip it can also carry are
/// not read: every tile in the corpus starts at the top left, unflipped.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct PictureTile {
    /// `@sx` and `@sy` as a fraction, 1.0 for the picture's own size.
    pub scale_x: f64,
    pub scale_y: f64,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct CustomGeometryPath {
    pub commands: Vec<GeometryPathCommand>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub no_fill: bool,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub no_stroke: bool,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct Picture {
    #[serde(flatten)]
    pub base: ShapeBase,
    #[serde(default, skip_serializing_if = "is_false")]
    pub aspect_ratio_locked: bool,
    pub relationship_id: Option<String>,
    pub media_part_path: Option<String>,
    pub crop: PictureCrop,
    /// Bitmap effects in document order.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub effects: Vec<BlipEffect>,
    /// Mask geometry; defaults to the frame rectangle.
    #[serde(default = "rect_geometry", skip_serializing_if = "is_rect")]
    pub geometry: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub paths: Vec<CustomGeometryPath>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub adjust_values: BTreeMap<String, f64>,
    pub fill: Option<ShapeFill>,
    pub outline: Option<ShapeOutline>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shape_effects: Option<ShapeEffects>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style: Option<Box<ShapeStyle>>,
}

fn rect_geometry() -> String {
    "rect".to_owned()
}

fn is_rect(geometry: &str) -> bool {
    geometry == "rect"
}

fn has_preset_geometry_default() -> bool {
    true
}

fn is_preset_geometry(value: &bool) -> bool {
    *value
}

/// Bitmap effects with unresolved colours.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum BlipEffect {
    /// `a:biLevel`: luminance below `threshold` becomes black, the rest white.
    BiLevel { threshold: f64 },
    /// `a:grayscl`.
    Grayscale,
    /// `a:alphaModFix`: the whole bitmap drawn at `amount` opacity.
    Alpha { amount: f64 },
    /// `a:lum`: brightness and contrast, each a fraction in `-1.0..=1.0`.
    Luminance { brightness: f64, contrast: f64 },
    /// `a:duotone`: luminance interpolates between the two colours.
    Duotone {
        shadow: Option<ColorValue>,
        highlight: Option<ColorValue>,
    },
    /// Exact colour replacement.
    ColorChange {
        from: Option<ColorValue>,
        to: Option<ColorValue>,
        #[serde(
            default = "default_use_alpha",
            skip_serializing_if = "use_alpha_is_default",
            rename = "useAlpha"
        )]
        use_alpha: bool,
    },
}

fn default_use_alpha() -> bool {
    true
}

fn use_alpha_is_default(value: &bool) -> bool {
    *value
}

#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub struct PictureCrop {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}

impl PictureCrop {
    pub fn is_whole(&self) -> bool {
        *self == Self::default()
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct GraphicFrame {
    #[serde(flatten)]
    pub base: ShapeBase,
    pub data: GraphicFrameData,
}

impl GraphicFrame {
    /// The frame's width, or for an upright table the sum of its columns:
    /// PowerPoint sizes a table from `a:tblGrid` and ignores a frame that
    /// disagrees. A grid missing a column's width cannot size the table.
    #[doc(hidden)]
    pub fn laid_out_width(&self) -> i64 {
        let frame = &self.base.transform;
        let GraphicFrameData::Table(table) = &self.data else {
            return frame.width;
        };
        let columns = table.rows.iter().map(|row| row.cells.len()).max();
        let upright = frame.rotation_deg == 0.0 && !frame.flip_h && !frame.flip_v;
        let complete = columns.is_some_and(|columns| table.grid.len() >= columns)
            && table.grid.iter().all(|width| *width > 0);
        if frame.width <= 0 || !upright || !complete {
            return frame.width;
        }
        let total = table
            .grid
            .iter()
            .try_fold(0_i64, |total, width| total.checked_add(*width));
        total
            .filter(|total| (1..=crate::drawing::MAX_SAFE_EMU).contains(total))
            .unwrap_or(frame.width)
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum GraphicFrameData {
    Table(Table),
    Chart {
        relationship_id: String,
        part_path: Option<String>,
    },
    Diagram {
        relationship_ids: Vec<String>,
        /// `ppt/diagrams/drawing#.xml`, the shapes PowerPoint saves beside a
        /// SmartArt graphic so a reader that cannot lay the diagram out can
        /// still draw it.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        drawing_part_path: Option<String>,
    },
    Unknown {
        uri: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        picture: Option<Box<Picture>>,
    },
}

/// One `ppt/diagrams/drawing#.xml`: the shapes a SmartArt graphic resolves to.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct DiagramDrawing {
    pub part_path: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub synthesis_extent: Option<[i64; 2]>,
    pub shapes: Vec<ShapeNode>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct GroupShape {
    #[serde(flatten)]
    pub base: ShapeBase,
    pub children: Vec<ShapeNode>,
}

/// An `a:tbl`: its column grid, table-wide properties and rows.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct Table {
    /// `a:gridCol/@w`, in EMU.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWholes")]
    pub grid: Vec<i64>,
    #[serde(default, skip_serializing_if = "TableProperties::is_default")]
    pub properties: TableProperties,
    #[serde(
        default,
        serialize_with = "serialize_table_rows",
        deserialize_with = "deserialize_table_rows"
    )]
    #[hyperfly(via = "TableRows")]
    pub rows: Vec<TableRow>,
}

/// `a:tblPr`: which style parts apply, and the style they come from.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", default)]
pub struct TableProperties {
    pub first_row: bool,
    pub last_row: bool,
    pub first_col: bool,
    pub last_col: bool,
    pub band_row: bool,
    pub band_col: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_id: Option<String>,
}

impl TableProperties {
    pub fn is_default(&self) -> bool {
        *self == Self::default()
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TableRow {
    /// `a:tr/@h`, in EMU, a minimum rather than a fixed height.
    #[serde(default)]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub height: i64,
    pub cells: Vec<TableCell>,
}

impl TableRow {
    fn from_texts(texts: Vec<TextBody>) -> Self {
        Self {
            height: 0,
            cells: texts.into_iter().map(TableCell::from_text).collect(),
        }
    }

    fn is_text_only(&self) -> bool {
        self.height == 0 && self.cells.iter().all(TableCell::is_text_only)
    }
}

/// An `a:tc`, with its `a:tcPr` anchoring and margins folded into `text`.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TableCell {
    pub text: TextBody,
    #[serde(default = "unit_span", skip_serializing_if = "is_unit_span")]
    pub grid_span: u32,
    #[serde(default = "unit_span", skip_serializing_if = "is_unit_span")]
    pub row_span: u32,
    /// An `hMerge`/`vMerge` continuation: covered by an earlier origin cell.
    #[serde(default, skip_serializing_if = "is_false")]
    pub merged: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fill: Option<ShapeFill>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub picture_fill: Option<PictureFill>,
    #[serde(default, skip_serializing_if = "TableCellBorders::is_empty")]
    pub borders: TableCellBorders,
}

impl TableCell {
    pub fn from_text(text: TextBody) -> Self {
        Self {
            text,
            ..Self::default()
        }
    }

    /// Compared against a cell built from this text alone, so a field added
    /// later cannot be silently dropped by the released encoding.
    fn is_text_only(&self) -> bool {
        *self == Self::from_text(self.text.clone())
    }
}

impl Default for TableCell {
    fn default() -> Self {
        Self {
            text: TextBody::default(),
            grid_span: 1,
            row_span: 1,
            merged: false,
            fill: None,
            picture_fill: None,
            borders: TableCellBorders::default(),
        }
    }
}

/// `a:tcPr/a:lnL`, `a:lnT`, `a:lnR` and `a:lnB`.
#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", default)]
pub struct TableCellBorders {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<ShapeOutline>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top: Option<ShapeOutline>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<ShapeOutline>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bottom: Option<ShapeOutline>,
}

impl TableCellBorders {
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

fn unit_span() -> u32 {
    1
}

fn is_unit_span(span: &u32) -> bool {
    *span == 1
}

fn is_false(value: &bool) -> bool {
    !*value
}

/// Writes rows that hold nothing but cell text in the released encoding, so a
/// stored package keeps its bytes until a table gains geometry.
fn serialize_table_rows<S>(rows: &[TableRow], serializer: S) -> Result<S::Ok, S::Error>
where
    S: serde::Serializer,
{
    use serde::ser::SerializeSeq;

    if !rows.iter().all(TableRow::is_text_only) {
        return rows.serialize(serializer);
    }
    let mut sequence = serializer.serialize_seq(Some(rows.len()))?;
    for row in rows {
        let cells: Vec<_> = row.cells.iter().map(|cell| &cell.text).collect();
        sequence.serialize_element(&cells)?;
    }
    sequence.end()
}

/// Also accepts the released encoding's rows, which were bare `a:txBody` lists.
fn deserialize_table_rows<'de, D>(deserializer: D) -> Result<Vec<TableRow>, D::Error>
where
    D: serde::Deserializer<'de>,
{
    #[derive(Deserialize)]
    #[serde(untagged)]
    enum Row {
        Modern(TableRow),
        Legacy(Vec<TextBody>),
    }

    Ok(Vec::<Row>::deserialize(deserializer)?
        .into_iter()
        .map(|row| match row {
            Row::Modern(row) => row,
            Row::Legacy(cells) => TableRow::from_texts(cells),
        })
        .collect())
}

/// Table rows as their JSON holds them: bare lists of cell texts when no row holds more.
#[derive(Clone, hyperfly_core::typed::Typed)]
pub(crate) struct TableRows(Vec<TableRowForm>);

#[derive(Clone, hyperfly_core::typed::Typed)]
#[serde(untagged)]
enum TableRowForm {
    Texts(Vec<TextBody>),
    Row(TableRow),
}

impl From<Vec<TableRow>> for TableRows {
    fn from(rows: Vec<TableRow>) -> Self {
        let texts = rows.iter().all(TableRow::is_text_only);
        let form = |row: TableRow| match texts {
            true => TableRowForm::Texts(row.cells.into_iter().map(|cell| cell.text).collect()),
            false => TableRowForm::Row(row),
        };
        Self(rows.into_iter().map(form).collect())
    }
}

impl From<TableRows> for Vec<TableRow> {
    fn from(rows: TableRows) -> Self {
        let row = |form| match form {
            TableRowForm::Row(row) => row,
            TableRowForm::Texts(texts) => TableRow::from_texts(texts),
        };
        rows.0.into_iter().map(row).collect()
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextBody {
    pub anchor: Option<String>,
    pub vertical: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub num_col: Option<u8>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub spc_col: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rtl_col: Option<bool>,
    /// Use a 1.2 em percentage pitch.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub compat_line_spacing: Option<bool>,
    /// `a:bodyPr/@spcFirstLastPara`: honour the first paragraph's space-before
    /// and the last one's space-after.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space_first_last_para: Option<bool>,
    pub autofit: Option<TextAutofit>,
    /// `a:bodyPr/@wrap`: `false` for `none`, which lays every paragraph on one
    /// line and lets it run past the shape.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub vertical_overflow: Option<TextOverflow>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub horizontal_overflow: Option<TextOverflow>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub inset_left: Option<i64>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub inset_top: Option<i64>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub inset_right: Option<i64>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub inset_bottom: Option<i64>,
    /// List properties by outline level.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub list_style: Vec<ParagraphProperties>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub default_list_style: Option<Box<ParagraphProperties>>,
    pub paragraphs: Vec<TextParagraph>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub enum TextOverflow {
    Overflow,
    Clip,
    Ellipsis,
}

#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum TextAutofit {
    None,
    Shape,
    Normal {
        font_scale: Option<f64>,
        line_space_reduction: Option<f64>,
    },
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextParagraph {
    pub properties: ParagraphProperties,
    pub runs: Vec<TextRun>,
    pub end_properties: Option<RunProperties>,
}

/// A spacing height, as a share of the text size or in points.
#[derive(Clone, Copy, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum LineSpacing {
    Percent { value: f64 },
    Points { value: f64 },
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct ParagraphProperties {
    pub alignment: Option<String>,
    pub level: u32,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub margin_left: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub margin_right: Option<i64>,
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub indent: Option<i64>,
    pub bullet: Option<Bullet>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_spacing: Option<LineSpacing>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space_before: Option<LineSpacing>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space_after: Option<LineSpacing>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bullet_font: Option<BulletFont>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bullet_color: Option<BulletColor>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bullet_size: Option<BulletSize>,
    /// `a:pPr/@defTabSz` in EMU: the pitch of the implicit tab stops.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWhole")]
    pub default_tab_size: Option<i64>,
    /// `a:pPr/a:tabLst` positions in EMU. A declared empty list clears the
    /// stops the list style would otherwise contribute.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "ooxml_drawingml::page_whole::PageWholes")]
    pub tab_stops: Option<Vec<i64>>,
    /// `a:pPr/@rtl`: the paragraph reads right to left.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rtl: Option<bool>,
    pub default_run: Option<RunProperties>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum BulletFont {
    FollowText,
    Typeface(String),
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum BulletColor {
    FollowText,
    Color(ColorValue),
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
pub enum BulletSize {
    FollowText,
    Percent(f64),
    Points(f64),
}

fn first_number() -> u32 {
    1
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
pub enum Bullet {
    Character {
        value: String,
    },
    AutoNumber {
        scheme: String,
        #[serde(default = "first_number")]
        start_at: u32,
        #[serde(default, skip_serializing_if = "std::ops::Not::not")]
        restart: bool,
    },
    None,
}

/// The font `bullet` brings to a paragraph whose own marker is `own`; `None` keeps the font. A new
/// sign brings one too, as a symbol font would draw another in its place.
#[doc(hidden)]
pub fn changed_marker_font(own: Option<&Bullet>, bullet: &Bullet) -> Option<&'static str> {
    match (own, bullet) {
        (Some(Bullet::AutoNumber { .. }), Bullet::AutoNumber { .. }) => None,
        (_, Bullet::AutoNumber { .. }) => Some("+mj-lt"),
        (_, Bullet::Character { .. }) if own != Some(bullet) => Some("Arial"),
        _ => None,
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextRun {
    pub text: String,
    pub properties: RunProperties,
    pub field_id: Option<String>,
    pub field_type: Option<String>,
    pub line_break: bool,
}

/// `a:rPr/@cap`: how a run is cased when drawn. Display only — the stored text
/// keeps the author's casing.
#[derive(
    Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub enum TextCaps {
    None,
    Small,
    All,
}

impl TextCaps {
    pub fn from_attribute(value: &str) -> Option<Self> {
        match value {
            "none" => Some(Self::None),
            "small" => Some(Self::Small),
            "all" => Some(Self::All),
            _ => None,
        }
    }

    pub fn as_attribute(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Small => "small",
            Self::All => "all",
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct RunProperties {
    pub font_size_pt: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub spacing_pt: Option<f64>,
    /// Baseline shift as a percentage of the font size; negative is subscript.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub baseline_pct: Option<f64>,
    /// `kern`: the smallest size, in points, the text is kerned at; `0` turns
    /// kerning off.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub kern_pt: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strike: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub caps: Option<TextCaps>,
    pub font_family: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub east_asian_font_family: Option<String>,
    pub color: Option<ColorValue>,
    pub language: Option<String>,
    pub hyperlink_relationship_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hyperlink_action: Option<String>,
    /// True for `ahyp:hlinkClr val="tx"`, absent for non-links or unknown link formatting.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hyperlink_text_color: Option<bool>,
    /// `a:uFill/a:noFill`: the underline is not painted.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub underline_no_fill: bool,
    /// `a:rPr/a:effectLst`: the shadow PowerPoint draws behind the glyphs.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub effects: Option<ShapeEffects>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct TextStyleSet {
    pub title: Vec<ParagraphProperties>,
    pub body: Vec<ParagraphProperties>,
    pub other: Vec<ParagraphProperties>,
}
