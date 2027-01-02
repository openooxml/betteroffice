use hyperfly_core::typed::Typed;
use serde::{Deserialize, Deserializer, Serialize, Serializer};
use serde_json::Number;

#[derive(Deserialize)]
#[serde(untagged)]
enum Field<T> {
    Known(T),
    Other(serde::de::IgnoredAny),
}

fn field<'de, D: Deserializer<'de>, T: Deserialize<'de>>(reader: D) -> Result<Option<T>, D::Error> {
    Ok(match Field::deserialize(reader)? {
        Field::Known(value) => Some(value),
        Field::Other(_) => None,
    })
}

fn object<'de, D: Deserializer<'de>, T: Deserialize<'de>>(
    reader: D,
) -> Result<Option<T>, D::Error> {
    #[derive(Deserialize)]
    #[serde(untagged)]
    enum Record<T> {
        List(Vec<serde::de::IgnoredAny>),
        Item(T),
        Other(serde::de::IgnoredAny),
    }
    Ok(match Record::deserialize(reader)? {
        Record::Item(item) => Some(item),
        Record::List(_items) => None,
        Record::Other(_) => None,
    })
}

#[derive(Deserialize)]
#[serde(bound(deserialize = "T: Deserialize<'de>"))]
struct Item<T>(#[serde(deserialize_with = "object")] Option<T>);

fn records<'de, D: Deserializer<'de>, T: Deserialize<'de>>(
    reader: D,
) -> Result<Option<Vec<T>>, D::Error> {
    nullable_records(reader).map(Option::flatten)
}

fn nullable_records<'de, D: Deserializer<'de>, T: Deserialize<'de>>(
    reader: D,
) -> Result<Option<Option<Vec<T>>>, D::Error> {
    let list: Option<Option<Vec<Item<T>>>> = field(reader)?;
    Ok(list.map(|list| list.map(|items| items.into_iter().filter_map(|item| item.0).collect())))
}

macro_rules! scene_record {
    ($name:ident { $($(#[$attr:meta])* $field:ident: $ty:ty => $read:literal,)* }) => {
        #[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
        #[serde(default, rename_all = "camelCase")]
        pub struct $name {
            $(
                $(#[$attr])*
                #[serde(skip_serializing_if = "Option::is_none", deserialize_with = $read)]
                pub $field: Option<Option<$ty>>,
            )*
        }
    };
}

scene_record!(SceneColor {
    alpha: Number => "field",
    auto: bool => "field",
    luminance_modulation: Number => "field",
    luminance_offset: Number => "field",
    rgb: String => "field",
    saturation_modulation: Number => "field",
    theme_color: String => "field",
    theme_shade: String => "field",
    theme_tint: String => "field",
    transforms: Vec<SceneColorTransform> => "nullable_records",
});

scene_record!(SceneColorTransform {
    kind: String => "field",
    value: Number => "field",
});

scene_record!(SceneGradient {
    angle: Number => "field",
    stops: Vec<SceneStop> => "nullable_records",
    #[serde(rename = "type")]
    gradient_type: String => "field",
});

scene_record!(ScenePattern {
    bg: Box<SceneColor> => "object",
    fg: Box<SceneColor> => "object",
    preset: String => "field",
});

scene_record!(SceneFill {
    color: Box<SceneColor> => "object",
    gradient: Box<SceneGradient> => "object",
    pattern: Box<ScenePattern> => "object",
    #[serde(rename = "type")]
    fill_type: String => "field",
});

scene_record!(SceneOutline {
    cap: String => "field",
    color: Box<SceneColor> => "object",
    gradient: Box<SceneGradient> => "object",
    head_end: SceneLineEnd => "object",
    join: String => "field",
    style: String => "field",
    tail_end: SceneLineEnd => "object",
    width: Number => "field",
});

scene_record!(SceneImageEffects {
    brightness: Number => "field",
    contrast: Number => "field",
    ordered: Vec<SceneImageEffect> => "nullable_records",
    saturation: Number => "field",
});

scene_record!(SceneImageEffect {
    amount: Number => "field",
    colors: Vec<String> => "field",
    kind: String => "field",
    raw_name: String => "field",
    threshold: Number => "field",
});

scene_record!(SceneHyperlink {
    #[serde(rename = "doc_location")]
    doc_location: String => "field",
    history: bool => "field",
    href: String => "field",
    target: String => "field",
    tooltip: String => "field",
});

/// The embedded Word story belongs to the document model, including its tables and runs.
#[derive(Clone, Debug, PartialEq)]
pub struct EmbeddedStory {
    blocks: Box<str>,
}

impl<'de> Deserialize<'de> for EmbeddedStory {
    fn deserialize<D: Deserializer<'de>>(reader: D) -> Result<Self, D::Error> {
        let blocks = Vec::<serde_json::Value>::deserialize(reader)?;
        serde_json::to_string(&blocks)
            .map(|text| Self {
                blocks: text.into_boxed_str(),
            })
            .map_err(serde::de::Error::custom)
    }
}

impl Serialize for EmbeddedStory {
    fn serialize<S: Serializer>(&self, writer: S) -> Result<S::Ok, S::Error> {
        let mut reader = serde_json::Deserializer::from_str(&self.blocks);
        // The parser has bounded the depth already.
        reader.disable_recursion_limit();
        serde_json::Value::deserialize(&mut reader)
            .map_err(serde::ser::Error::custom)?
            .serialize(writer)
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(untagged)]
pub enum Vertical {
    Direction(String),
    Enabled(bool),
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct Margins {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub bottom: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub left: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub right: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub top: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct TextBodyProperties {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub anchor: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub anchor_center: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub auto_fit: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub column_spacing: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub columns: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub content: Option<Option<EmbeddedStory>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub font_scale: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub from_word_art: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub horizontal_overflow: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub line_spacing_reduction: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub margins: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub preset_text_warp: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub rotation: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub upright: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub vertical: Option<Option<Vertical>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub vertical_overflow: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub wrap: Option<Option<String>>,
}

impl TextBodyProperties {
    pub fn direction(&self) -> Option<&str> {
        match self.vertical.as_ref()?.as_ref()? {
            Vertical::Direction(direction) => Some(direction),
            Vertical::Enabled(_) => None,
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, Typed)]
#[hyperfly(only(root))]
#[serde(default, rename_all = "camelCase")]
pub struct DrawingScene {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub decorative: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub description: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub hidden: Option<Option<bool>>,
    #[hyperfly(ignore_serde)]
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub root: Option<SceneNode>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub title: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub version: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, Typed)]
#[hyperfly(only(children, shape))]
#[serde(default, rename_all = "camelCase")]
pub struct SceneNode {
    #[hyperfly(ignore_serde)]
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "records")]
    pub children: Option<Vec<SceneNode>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "records")]
    pub effects: Option<Vec<SceneEffect>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub fill: Option<Box<ScenePaint>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub kind: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub name: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub relationship_id: Option<Option<String>>,
    #[hyperfly(ignore_serde)]
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub shape: Option<Box<SceneShape>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub transform: Option<Box<SceneTransform>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct SceneTransform {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub child_height: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub child_offset_x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub child_offset_y: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub child_width: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub flip_h: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub flip_v: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub height: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub offset_x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub offset_y: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub rotation: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub width: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct SceneEffect {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub blur_radius: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub color: Option<Option<Box<SceneColor>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub direction: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub distance: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub kind: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub opacity: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub raw_name: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub size: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct SceneStop {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub color: Option<Option<Box<SceneColor>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub position: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct SceneTile {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub alignment: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub flip: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub offset_x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub offset_y: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub scale_x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub scale_y: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct ScenePaint {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub angle: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub background_color: Option<Option<Box<SceneColor>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub color: Option<Option<Box<SceneColor>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub fill_mode: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub focus_rect: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub foreground_color: Option<Option<Box<SceneColor>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub gradient_type: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub kind: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub path_shape: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub pattern_preset: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub picture: Option<Option<Box<ScenePicture>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub picture_opacity: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub rotate_with_shape: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub src_rect: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "records")]
    pub stops: Option<Vec<SceneStop>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub stretch_rect: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub theme_color: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub theme_ref_index: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub tile: Option<Option<Box<SceneTile>>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct SceneStroke {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub alignment: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub cap: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub compound: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub custom_dash: Option<Option<Vec<Number>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub dash: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub fill: Option<Option<Box<ScenePaint>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub head_end: Option<Option<SceneLineEnd>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub join: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub miter_limit: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub tail_end: Option<Option<SceneLineEnd>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub theme_ref_index: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub width: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct ScenePicture {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub allow_overlap: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub alt: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub crop: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub decorative: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub effect_extent: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub effects: Option<Option<SceneImageEffects>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub filename: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub hlink_href: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub horizontal_rule: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub hyperlink: Option<Option<SceneHyperlink>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub id: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub layout_in_cell: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub mime_type: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub name: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub no_change_aspect: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub opacity: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub original_size: Option<Option<SceneSize>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub outline: Option<Option<Box<SceneOutline>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub padding: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub position: Option<Option<Box<Position>>>,
    #[serde(
        rename = "rId",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "field"
    )]
    pub relationship_id: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub rotation_bounds: Option<Option<Box<SceneTransform>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub shape_type: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub size: Option<Option<SceneSize>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub src: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub title: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub transform: Option<Option<Box<SceneTransform>>>,
    #[serde(
        rename = "type",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "field"
    )]
    pub shape_kind: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub wrap: Option<Option<Box<Wrap>>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct Wrap {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub dist_b: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub dist_l: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub dist_r: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub dist_t: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "records")]
    pub polygon: Option<Vec<ScenePoint>>,
    #[serde(
        rename = "type",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "field"
    )]
    pub shape_kind: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub wrap_text: Option<Option<String>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct Axis {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub alignment: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub offset: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub pos_offset: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub relative_to: Option<Option<String>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct Position {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub behind_doc: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub hidden: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub horizontal: Option<Option<Box<Axis>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub locked: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub relative_height: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub simple_pos: Option<Option<ScenePoint>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub use_simple_pos: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub vertical: Option<Option<Box<Axis>>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, Typed)]
#[hyperfly(only(shape_type))]
#[serde(default, rename_all = "camelCase")]
pub struct SceneShape {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "records")]
    pub children: Option<Vec<SceneShape>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub custom_geometry: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub decorative: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub description: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub drawing_run_xml: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub drawing_xml: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub effect_extent: Option<Option<Margins>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "records")]
    pub effects: Option<Vec<SceneEffect>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub fill: Option<Option<Box<SceneFill>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub fill_paint: Option<Option<Box<ScenePaint>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "records")]
    pub geometry_path: Option<Vec<SceneCommand>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub hidden: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub id: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub name: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub offset: Option<Option<ScenePoint>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub outline: Option<Option<Box<SceneOutline>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub position: Option<Option<Box<Position>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub relative_height: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub scene: Option<Option<Box<DrawingScene>>>,
    #[hyperfly(ignore_serde)]
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub shape_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub size: Option<Option<SceneSize>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub stroke_paint: Option<Option<Box<SceneStroke>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub text_body: Option<Option<Box<TextBodyProperties>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub text_body_properties: Option<Option<Box<TextBodyProperties>>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub text_box: Option<Option<bool>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub title: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub transform: Option<Option<Box<SceneTransform>>>,
    #[serde(
        rename = "type",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "field"
    )]
    pub shape_kind: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "object")]
    pub wrap: Option<Option<Box<Wrap>>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct ScenePoint {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub y: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct SceneSize {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub height: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub width: Option<Option<Number>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct SceneLineEnd {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub length: Option<Option<String>>,
    #[serde(
        rename = "type",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "field"
    )]
    pub end_type: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub width: Option<Option<String>>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct SceneCommand {
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub cp1x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub cp1y: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub cp2x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub cp2y: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub cpx: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub cpy: Option<Option<Number>>,
    #[serde(
        rename = "type",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "field"
    )]
    pub kind: Option<Option<String>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub x: Option<Option<Number>>,
    #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "field")]
    pub y: Option<Option<Number>>,
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_story_keeps_every_level_it_was_read_with() {
        for depth in [1, 128, 260] {
            let text = format!("{}{}", "[".repeat(depth), "]".repeat(depth));
            let mut reader = serde_json::Deserializer::from_str(&text);
            reader.disable_recursion_limit();
            let story = EmbeddedStory::deserialize(&mut reader).unwrap();
            assert_eq!(serde_json::to_string(&story).unwrap(), text);
        }
    }
}
