use ooxml_drawingml::{ImageCrop, ImagePadding, ImageRotationBounds};
use serde::{Deserialize, Deserializer, Serialize};
use serde_json::Number;

use crate::display_list::{ShapePathCommand, optional_field, optional_object};
use crate::types::LayoutNumber;

pub(crate) fn block_path<S: serde::Serializer>(
    path: &[ShapePathCommand],
    writer: S,
) -> Result<S::Ok, S::Error> {
    #[derive(Serialize)]
    #[serde(untagged)]
    enum Ordered<'a> {
        Quad {
            cpx: &'a Number,
            cpy: &'a Number,
            r#type: &'static str,
            x: &'a Number,
            y: &'a Number,
        },
        Cubic {
            cp1x: &'a Number,
            cp1y: &'a Number,
            cp2x: &'a Number,
            cp2y: &'a Number,
            r#type: &'static str,
            x: &'a Number,
            y: &'a Number,
        },
        Other(&'a ShapePathCommand),
    }
    writer.collect_seq(path.iter().map(|command| match command {
        ShapePathCommand::Quad { cpx, cpy, x, y } => Ordered::Quad {
            cpx,
            cpy,
            r#type: "quad",
            x,
            y,
        },
        ShapePathCommand::Cubic {
            cp1x,
            cp1y,
            cp2x,
            cp2y,
            x,
            y,
        } => Ordered::Cubic {
            cp1x,
            cp1y,
            cp2x,
            cp2y,
            r#type: "cubic",
            x,
            y,
        },
        other => Ordered::Other(other),
    }))
}

#[derive(Deserialize)]
#[serde(bound(deserialize = "T: Deserialize<'de>"))]
struct Item<T>(#[serde(deserialize_with = "optional_object")] Option<T>);

pub(crate) fn optional_items<'de, D, T>(reader: D) -> Result<Option<Vec<T>>, D::Error>
where
    D: Deserializer<'de>,
    T: Deserialize<'de>,
{
    let items: Option<Vec<Item<T>>> = optional_field(reader)?;
    Ok(items.map(|items| items.into_iter().filter_map(|item| item.0).collect()))
}

pub(crate) fn items<'de, D, T>(reader: D) -> Result<Vec<T>, D::Error>
where
    D: Deserializer<'de>,
    T: Deserialize<'de>,
{
    Ok(optional_items(reader)?.unwrap_or_default())
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct SimplePosition {
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub x: Option<f64>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub y: Option<f64>,
}

macro_rules! ordered_dimensions {
    ($name:ident, $ty:ty, $($field:ident => $key:literal),+) => {
        pub(crate) fn $name<S: serde::Serializer>(
            value: &Option<$ty>,
            writer: S,
        ) -> Result<S::Ok, S::Error> {
            let Some(value) = value else {
                return writer.serialize_none();
            };
            writer.collect_map([$(($key, value.$field)),+].into_iter()
                .filter_map(|(key, value)| value.map(|n| (key, n))))
        }
    };
}

ordered_dimensions!(write_bounds, ImageRotationBounds,
    height => "height", offset_x => "offsetX", offset_y => "offsetY", width => "width");
ordered_dimensions!(write_crop, ImageCrop,
    bottom => "bottom", left => "left", right => "right", top => "top");
ordered_dimensions!(write_extent, ImagePadding,
    bottom => "bottom", left => "left", right => "right", top => "top");

#[derive(Deserialize, Default)]
#[serde(default, rename_all = "camelCase")]
struct Bounds {
    #[serde(deserialize_with = "optional_field")]
    width: Option<f64>,
    #[serde(deserialize_with = "optional_field")]
    height: Option<f64>,
    #[serde(deserialize_with = "optional_field")]
    offset_x: Option<f64>,
    #[serde(deserialize_with = "optional_field")]
    offset_y: Option<f64>,
}

pub(crate) fn bounds<'de, D: Deserializer<'de>>(
    reader: D,
) -> Result<Option<ImageRotationBounds>, D::Error> {
    Ok(
        optional_field(reader)?.map(|b: Bounds| ImageRotationBounds {
            width: b.width,
            height: b.height,
            offset_x: b.offset_x,
            offset_y: b.offset_y,
        }),
    )
}

#[derive(Deserialize, Default)]
#[serde(default)]
struct Sides {
    #[serde(deserialize_with = "optional_field")]
    top: Option<f64>,
    #[serde(deserialize_with = "optional_field")]
    right: Option<f64>,
    #[serde(deserialize_with = "optional_field")]
    bottom: Option<f64>,
    #[serde(deserialize_with = "optional_field")]
    left: Option<f64>,
}

pub(crate) fn crop<'de, D: Deserializer<'de>>(reader: D) -> Result<Option<ImageCrop>, D::Error> {
    Ok(optional_object(reader)?.map(|s: Sides| ImageCrop {
        top: s.top,
        right: s.right,
        bottom: s.bottom,
        left: s.left,
    }))
}

pub(crate) fn extent<'de, D: Deserializer<'de>>(
    reader: D,
) -> Result<Option<ImagePadding>, D::Error> {
    Ok(optional_object(reader)?.map(|s: Sides| ImagePadding {
        top: s.top,
        right: s.right,
        bottom: s.bottom,
        left: s.left,
    }))
}

// The page carries explicit nulls and the original number spelling in these records.
macro_rules! drawing_record {
    ($name:ident { $($field:ident: $ty:ty,)* }) => {
        #[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
        #[serde(default, rename_all = "camelCase")]
        pub struct $name {
            $(
                #[serde(skip_serializing_if = "Option::is_none", deserialize_with = "optional_field")]
                pub $field: Option<Option<$ty>>,
            )*
        }
    };
}

drawing_record!(DrawingEffect {
    amount: Number,
    blur_radius: Number,
    color: String,
    colors: Vec<String>,
    direction: Number,
    distance: Number,
    kind: String,
    opacity: Number,
    raw_name: String,
    size: Number,
    threshold: Number,
});

impl DrawingEffect {
    pub fn kind(&self) -> Option<&str> {
        self.kind.as_ref()?.as_deref()
    }
}

drawing_record!(PictureBorder {
    color: String,
    dash: Vec<Number>,
    ooxml_style: String,
    style: String,
    width: Number,
});

pub(crate) fn outline<'de, D: Deserializer<'de>>(
    reader: D,
) -> Result<Option<crate::types::CellBorderSpec>, D::Error> {
    Ok(
        optional_object(reader)?.map(|b: PictureBorder| crate::types::CellBorderSpec {
            width: b.width.flatten().and_then(|width| width.as_f64()),
            color: b.color.flatten(),
            style: b.style.flatten(),
            ooxml_style: b.ooxml_style.flatten(),
        }),
    )
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct ShapeTransform {
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub flip_h: Option<bool>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub flip_v: Option<bool>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub rotation: Option<LayoutNumber>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "bounds",
        serialize_with = "write_bounds"
    )]
    pub rotation_bounds: Option<ImageRotationBounds>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[cfg_attr(feature = "wasm-query", derive(hyperfly_core::typed::Typed))]
#[serde(default, rename_all = "camelCase")]
pub struct PaintStop {
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub color: Option<Option<String>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub position: Option<Option<Number>>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[cfg_attr(feature = "wasm-query", derive(hyperfly_core::typed::Typed))]
#[serde(default, rename_all = "camelCase")]
pub struct LineEnd {
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub length: Option<Option<String>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        rename = "type",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub end_type: Option<Option<String>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub width: Option<Option<String>>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[cfg_attr(feature = "wasm-query", derive(hyperfly_core::typed::Typed))]
#[serde(default, rename_all = "camelCase")]
pub struct PictureRect {
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub bottom: Option<Option<Number>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub left: Option<Option<Number>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub right: Option<Option<Number>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub top: Option<Option<Number>>,
}

impl PictureRect {
    pub fn sides(&self) -> [Option<&Number>; 4] {
        [&self.left, &self.top, &self.right, &self.bottom]
            .map(|side| side.as_ref().and_then(Option::as_ref))
    }
}
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[cfg_attr(feature = "wasm-query", derive(hyperfly_core::typed::Typed))]
#[serde(default, rename_all = "camelCase")]
pub struct PictureTile {
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub alignment: Option<Option<String>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub flip: Option<Option<String>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub offset_x: Option<Option<Number>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub offset_y: Option<Option<Number>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub scale_x: Option<Option<Number>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(keep_null))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub scale_y: Option<Option<Number>>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct ShapeFill {
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub background_color: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub color: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub foreground_color: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub gradient_angle: Option<LayoutNumber>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_items"
    )]
    pub gradient_stops: Option<Vec<PaintStop>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub gradient_type: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub pattern_preset: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_fill_mode: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_opacity: Option<LayoutNumber>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_rel_id: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_src: Option<String>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub picture_src_rect: Option<PictureRect>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub picture_stretch_rect: Option<PictureRect>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub picture_tile: Option<PictureTile>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub theme_ref_index: Option<LayoutNumber>,
    #[serde(
        rename = "type",
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub kind: Option<String>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[cfg_attr(feature = "wasm-query", derive(hyperfly_core::typed::Typed))]
#[serde(default, rename_all = "camelCase")]
pub struct FillPaint {
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub angle: Option<f64>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub background_color: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub color: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub foreground_color: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub gradient_type: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub kind: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub pattern_preset: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_fill_mode: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_opacity: Option<f64>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_rel_id: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub picture_src: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub picture_src_rect: Option<PictureRect>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub picture_stretch_rect: Option<PictureRect>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub picture_tile: Option<PictureTile>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_items"
    )]
    pub stops: Option<Vec<PaintStop>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub theme_ref_index: Option<u64>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[cfg_attr(feature = "wasm-query", derive(hyperfly_core::typed::Typed))]
#[serde(default, rename_all = "camelCase")]
pub struct ShapeStroke {
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub alignment: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub cap: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub color: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub compound: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub custom_dash: Option<Vec<f64>>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub dash: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub head_end: Option<LineEnd>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub join: Option<String>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub miter_limit: Option<f64>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_object"
    )]
    pub tail_end: Option<LineEnd>,
    #[cfg_attr(feature = "wasm-query", hyperfly(ignore_serde))]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub width: Option<f64>,
}

impl ShapeStroke {
    pub(crate) fn painted(&self) -> Option<(&str, f64)> {
        let width = self.width.unwrap_or(1.0);
        (width > 0.0).then_some((self.color.as_deref().unwrap_or("#000000"), width))
    }
}

#[cfg(test)]
mod tests {
    use crate::display_list::DocAttrs;
    use crate::types::{ImageBlock, ImageRun};
    use serde_json::json;

    #[test]
    fn picture_fields_keep_readable_neighbors() {
        let input = json!({
            "id": 1, "src": "pic", "width": 40, "height": 20,
            "position": {"simplePos": {"x": 4, "y": -3}},
            "rotationBounds": {"width": 43, "height": "bad", "offsetX": 1.5},
            "effectExtent": {"left": 2, "top": []},
            "crop": {"top": false, "right": 0.25},
            "effects": [false, {"kind":"brightness", "amount":{}, "threshold":null}],
            "outline": {"width": false, "color": "#123456"}
        });
        let run: ImageRun = serde_json::from_value(input.clone()).unwrap();
        let block: ImageBlock = serde_json::from_value(input).unwrap();
        let point = run.position.unwrap().simple_pos.unwrap();
        assert_eq!((point.x, point.y), (Some(4.0), Some(-3.0)));
        assert_eq!(run.rotation_bounds, block.rotation_bounds);
        let bounds = run.rotation_bounds.unwrap();
        assert_eq!(
            (bounds.width, bounds.height, bounds.offset_x),
            (Some(43.0), None, Some(1.5))
        );

        assert_eq!(block.crop.unwrap().right, Some(0.25));
        assert_eq!(run.outline, block.outline);
        assert_eq!(run.outline.unwrap().color.as_deref(), Some("#123456"));
        assert_eq!(run.effects, block.effects);
        assert_eq!(
            json!(run.effects),
            json!([{"kind":"brightness","threshold":null}])
        );
    }

    #[test]
    fn picture_dimensions_keep_layout_key_order() {
        let bounds =
            r#""rotationBounds":{"height":30.0,"offsetX":-0.0,"offsetY":0.5,"width":44.0}"#;
        let sides = r#"{"bottom":0.5,"left":0.0,"right":0.25,"top":-0.0}"#;
        let source = format!(
            r#"{{"id":1,"src":"pic","width":40,"height":20,{bounds},"crop":{sides},"effectExtent":{sides}}}"#
        );
        let run: ImageRun = serde_json::from_str(&source).unwrap();
        let block: ImageBlock = serde_json::from_str(&source).unwrap();
        let run = serde_json::to_string(&run).unwrap();
        let block = serde_json::to_string(&block).unwrap();
        assert!(run.contains(bounds) && block.contains(bounds));
        assert!(run.contains(&format!(r#""effectExtent":{sides}"#)));
        assert!(block.contains(&format!(r#""crop":{sides}"#)));
    }

    #[test]
    fn picture_extent_keeps_readable_sides() {
        let run: ImageRun = serde_json::from_value(json!({
            "src":"img", "width":33, "height":11, "effectExtent":{"left":2,"top":false},
            "position":{"simplePos":{"x":{}, "y":-3}}
        }))
        .unwrap();
        let extent = run.effect_extent.unwrap();
        assert_eq!((extent.top, extent.left), (None, Some(2.0)));
        let point = run.position.unwrap().simple_pos.unwrap();
        assert_eq!((point.x, point.y), (None, Some(-3.0)));
    }

    #[test]
    fn picture_paint_preserves_numbers_and_nulls() {
        let input = r#"{"effects":[{"amount":5.0,"kind":"brightness","threshold":null},{"amount":-0.0,"kind":"contrast"}],"border":{"color":null,"dash":[1,2.0],"width":5}}"#;
        let attrs: DocAttrs = serde_json::from_str(input).unwrap();
        assert_eq!(serde_json::to_string(&attrs).unwrap(), input);
    }

    #[test]
    fn shape_fields_keep_readable_neighbors() {
        let block: crate::types::ShapeBlock = serde_json::from_value(json!({
            "id": 7, "shapeType": "rect", "width": 30, "height": 20, "children": [],
            "geometryPath": [false, {"type":"move","x":0,"y":1}, {"type":"line","x":{}}],
            "fill": {"type":"picture","pictureTile":{"scaleX":1,"scaleY":false},
                "pictureSrcRect":{"left":0.1,"right":{}}, "pictureStretchRect": [],
                "gradientStops":[null, {"position":{}, "color":"#fff"}]},
            "stroke": {"width":1,"dash":false,"headEnd":{"type":"arrow","length":2,"width":null}},
            "transform":{"rotation":20,"flipH":"bad"},
            "scene":{"root":{"children":[false,{"shape":{"shapeType":"bentConnector3","size":{"width":4,"height":[]}}}]}},
            "textBodyProperties":{"anchor":"middle","columns":[],"margins":{"top":true,"left":3}}
        })).unwrap();
        let out = json!(block);
        assert_eq!(out["geometryPath"], json!([{"type":"move","x":0,"y":1}]));
        assert_eq!(
            out["fill"],
            json!({"type":"picture","pictureTile":{"scaleX":1},
            "pictureSrcRect":{"left":0.1},"gradientStops":[{"color":"#fff"}]})
        );
        assert_eq!(
            out["stroke"],
            json!({"width":1.0,"headEnd":{"type":"arrow","width":null}})
        );
        assert_eq!(out["transform"], json!({"rotation":20}));
        assert_eq!(
            out["scene"]["root"]["children"],
            json!([{"shape":{"shapeType":"bentConnector3","size":{"width":4}}}])
        );
        assert_eq!(
            out["textBodyProperties"],
            json!({"anchor":"middle","margins":{"left":3}})
        );
    }

    #[test]
    fn scene_paint_keeps_whole_numbers_and_absent_line_end_fields() {
        let scene = json!({"root":{"shape":{
            "outline":{"headEnd":{"type":"arrow"},"width":12700},
            "fill":{"type":"gradient","gradient":{"type":"linear","angle":90,"stops":[
                {"position":0,"color":{"rgb":"ffffff","transforms":[{"kind":"alpha","value":1}]}},
                {"position":1.0,"color":{"alpha":-0.0,"transforms":[]}}
            ]}},
            "fillPaint":{"picture":{
                "effects":{"brightness":1,"ordered":[{"amount":-1,"threshold":null}]},
                "hyperlink":{"doc_location":"p","history":null},
                "outline":{"tailEnd":{"type":"triangle","length":null},"width":9007199254740993_u64}
            }}
        }}});
        let input = json!({"drawingScene":scene}).to_string();
        let attrs: DocAttrs = serde_json::from_str(&input).unwrap();
        assert_eq!(serde_json::to_string(&attrs).unwrap(), input);
    }

    #[test]
    fn scene_paint_keeps_readable_fields_beside_malformed_values() {
        let attrs: DocAttrs = serde_json::from_value(json!({"drawingScene":{"root":{
            "fill":{"color":{"rgb":"112233","transforms":[false,{"kind":"tint","value":0.5}]},
                "picture":{"effects":{"ordered":[false,{"kind":"brightness","amount":"bad"}]},
                    "hyperlink":{"href":"#p","history":1}}},
            "shape":{"outline":{"width":false,"style":"dash"},
                "fill":{"type":"solid","color":{"rgb":"ff0000","alpha":[]}}}
        }}}))
        .unwrap();
        let root = &json!(attrs)["drawingScene"]["root"];
        assert_eq!(
            root["fill"]["color"],
            json!({"rgb":"112233","transforms":[{"kind":"tint","value":0.5}]})
        );
        assert_eq!(
            root["fill"]["picture"]["effects"]["ordered"],
            json!([{"kind":"brightness"}])
        );
        assert_eq!(root["fill"]["picture"]["hyperlink"], json!({"href":"#p"}));
        assert_eq!(root["shape"]["outline"], json!({"style":"dash"}));
        assert_eq!(root["shape"]["fill"]["color"], json!({"rgb":"ff0000"}));
    }

    #[test]
    fn scene_preserves_numbers_nulls_and_story() {
        let input = r#"{"root":{"children":[{"shape":{"geometryPath":[{"type":"move","x":1,"y":-0.0}],"size":{"height":5.0,"width":9007199254740993},"textBody":{"content":[{"rows":[{"cells":[]}],"type":"table"},{"runs":[{"text":"a"}]}],"vertical":true},"transform":{"flipH":null,"rotation":90}}}],"effects":[{"kind":"glow","size":null}],"id":"group"},"version":1}"#;
        let scene: ooxml_drawingml::scene::DrawingScene = serde_json::from_str(input).unwrap();
        assert_eq!(serde_json::to_string(&scene).unwrap(), input);
    }
}
