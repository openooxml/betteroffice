//! A shape described by a caller, checked before it reaches a document.

use std::collections::HashMap;
use std::fmt;

use serde::Deserialize;
use serde_json::{Value, json};

use crate::drawingml::{LineEnd, ShapeFill, ShapeOutline, preset_outline};
use crate::image::{ImagePosition, ImageSize, ImageWrap, PositionAxis};
use crate::scalars::ColorValue;
use crate::shape::{RelativeRect, Shape, ShapeTextBody, ShapeTextBodyProperties};
use crate::xml::is_legal_xml_character;

/// The presets a shape can be inserted with.
pub const SHAPE_PRESETS: &[&str] = &[
    "textBox",
    "line",
    "rect",
    "roundRect",
    "ellipse",
    "triangle",
    "rtTriangle",
    "diamond",
    "parallelogram",
    "trapezoid",
    "pentagon",
    "hexagon",
    "octagon",
    "star5",
    "rightArrow",
    "leftArrow",
    "upArrow",
    "downArrow",
    "leftRightArrow",
    "upDownArrow",
    "chevron",
    "homePlate",
];

/// The largest width, height or outline Word accepts: 22 inches.
const MAX_LENGTH: f64 = 20_116_800.0;
const MAX_TEXT_BYTES: usize = 32 * 1024;
/// The stacking order Word gives the first floating object.
const RELATIVE_HEIGHT: f64 = 251_658_240.0;
const SIDE_INSET: f64 = 91_440.0;
const EDGE_INSET: f64 = 45_720.0;
const SIDE_DISTANCE: f64 = 114_300.0;

/// Why a shape was refused.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ShapeDraftError(String);

impl fmt::Display for ShapeDraftError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "invalid shape: {}", self.0)
    }
}

impl std::error::Error for ShapeDraftError {}

impl ShapeDraftError {
    pub(crate) fn new(reason: impl Into<String>) -> Self {
        Self(reason.into())
    }
}

pub(crate) fn refuse<T>(reason: impl Into<String>) -> Result<T, ShapeDraftError> {
    Err(ShapeDraftError(reason.into()))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Draft {
    preset: String,
    width: f64,
    height: f64,
    #[serde(default)]
    fill: Option<String>,
    #[serde(default = "Outline::thin")]
    outline: Option<Outline>,
    #[serde(default)]
    text: Option<String>,
    #[serde(default)]
    position: Option<Position>,
    #[serde(default)]
    wrap: Option<String>,
}

#[derive(Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Outline {
    #[serde(default)]
    color: Option<String>,
    #[serde(default)]
    width: Option<f64>,
    #[serde(default)]
    dash: Option<String>,
    #[serde(default)]
    start_arrow: Option<String>,
    #[serde(default)]
    end_arrow: Option<String>,
}

impl Outline {
    fn thin() -> Option<Self> {
        Some(Self::default())
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Position {
    x: f64,
    y: f64,
    #[serde(default)]
    horizontal_from: Option<String>,
    #[serde(default)]
    vertical_from: Option<String>,
}

/// Reads a shape from JSON: `preset`, `width` and `height`, with `fill`, `outline`, `text`,
/// `position` and `wrap` optional. Lengths are in EMU; without a position the shape is inline.
pub fn parse_shape_draft(source: &str) -> Result<Shape, ShapeDraftError> {
    let draft: Draft =
        serde_json::from_str(source).map_err(|error| ShapeDraftError(error.to_string()))?;
    if !SHAPE_PRESETS.contains(&draft.preset.as_str()) {
        return refuse(format!("unknown preset {:?}", draft.preset));
    }
    let line = draft.preset == "line";
    let text_box = draft.preset == "textBox";
    let width = length("width", draft.width)?;
    let height = length("height", draft.height)?;
    if width + height == 0.0 || (!line && (width == 0.0 || height == 0.0)) {
        return refuse("width and height must be more than 0");
    }
    // A text box is a rectangle flagged as one, which is also how it is read back.
    let preset = if text_box { "rect" } else { &draft.preset };
    if preset_outline(preset, &HashMap::new(), 1.0).is_none() {
        return refuse(format!("preset {preset:?} cannot be drawn"));
    }
    if line && (draft.fill.is_some() || draft.text.is_some()) {
        return refuse("a line takes no fill and no text");
    }
    let mut shape = Shape::empty(preset.to_owned(), ImageSize { width, height });
    shape.text_box = text_box.then_some(true);
    shape.fill = Some(match draft.fill.as_deref() {
        Some(fill) => ShapeFill {
            fill_type: "solid".to_owned(),
            color: Some(color("fill", fill)?),
            gradient: None,
            pattern: None,
        },
        None => ShapeFill {
            fill_type: "none".to_owned(),
            color: None,
            gradient: None,
            pattern: None,
        },
    });
    shape.outline = draft
        .outline
        .map(|outline| lower_outline(&outline, line))
        .transpose()?;
    let anchor = if text_box { "top" } else { "middle" };
    let margins = RelativeRect {
        left: Some(SIDE_INSET),
        top: Some(EDGE_INSET),
        right: Some(SIDE_INSET),
        bottom: Some(EDGE_INSET),
    };
    shape.text_body_properties = Some(ShapeTextBodyProperties {
        wrap: Some("square".to_owned()),
        anchor: Some(anchor.to_owned()),
        auto_fit: Some("none".to_owned()),
        margins: margins.clone(),
        ..Default::default()
    });
    // Word needs the body properties even without text.
    shape.text_body = Some(ShapeTextBody {
        vertical: None,
        rotation: None,
        anchor: Some(anchor.to_owned()),
        anchor_center: None,
        auto_fit: Some("none".to_owned()),
        margins: Some(margins),
        content: paragraphs(draft.text.as_deref(), text_box)?,
    });
    match (draft.position, draft.wrap.as_deref()) {
        (Some(position), wrap) => {
            let wrap = wrap.unwrap_or("inFront");
            if !["square", "topAndBottom", "inFront", "behind"].contains(&wrap) {
                return refuse(format!("unknown wrap {wrap:?}"));
            }
            shape.position = Some(ImagePosition {
                use_simple_pos: None,
                simple_pos: None,
                relative_height: Some(RELATIVE_HEIGHT),
                behind_doc: (wrap == "behind").then_some(true),
                hidden: None,
                locked: None,
                horizontal: axis(
                    position.horizontal_from.as_deref(),
                    &["column", "margin", "page"],
                    position.x,
                )?,
                vertical: axis(
                    position.vertical_from.as_deref(),
                    &["paragraph", "margin", "page"],
                    position.y,
                )?,
            });
            shape.relative_height = Some(RELATIVE_HEIGHT);
            shape.wrap = Some(ImageWrap {
                wrap_type: wrap.to_owned(),
                wrap_text: (wrap == "square").then(|| "bothSides".to_owned()),
                dist_t: Some(0.0),
                dist_b: Some(0.0),
                dist_l: Some(SIDE_DISTANCE),
                dist_r: Some(SIDE_DISTANCE),
                polygon: None,
            });
        }
        (None, Some(_)) => return refuse("wrap needs a position"),
        (None, None) => {}
    }
    Ok(shape)
}

pub(crate) fn length(name: &str, value: f64) -> Result<f64, ShapeDraftError> {
    if !value.is_finite() || !(0.0..=MAX_LENGTH).contains(&value) {
        return refuse(format!("{name} must be between 0 and {MAX_LENGTH} EMU"));
    }
    Ok(value.round())
}

pub(crate) fn color(name: &str, value: &str) -> Result<ColorValue, ShapeDraftError> {
    let hex = value.strip_prefix('#').unwrap_or(value);
    if hex.len() != 6 || !hex.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return refuse(format!("{name} must be an RGB hex color"));
    }
    Ok(ColorValue {
        rgb: Some(hex.to_ascii_uppercase()),
        ..ColorValue::default()
    })
}

fn lower_outline(outline: &Outline, line: bool) -> Result<ShapeOutline, ShapeDraftError> {
    let width = length("outline width", outline.width.unwrap_or(9_525.0))?;
    if width == 0.0 {
        return refuse("outline width must be more than 0");
    }
    let dash = outline.dash.as_deref().unwrap_or("solid");
    if !["solid", "dash", "dot", "dashDot"].contains(&dash) {
        return refuse(format!("unknown outline dash {dash:?}"));
    }
    let arrow = |end: &Option<String>| -> Result<Option<LineEnd>, ShapeDraftError> {
        let Some(end) = end else { return Ok(None) };
        if !line {
            return refuse("only a line has arrowheads");
        }
        if !["triangle", "stealth", "arrow", "oval", "diamond"].contains(&end.as_str()) {
            return refuse(format!("unknown arrowhead {end:?}"));
        }
        Ok(Some(LineEnd {
            end_type: end.clone(),
            width: None,
            length: None,
        }))
    };
    Ok(ShapeOutline {
        width: Some(width),
        color: Some(color(
            "outline color",
            outline.color.as_deref().unwrap_or("000000"),
        )?),
        style: Some(dash.to_owned()),
        head_end: arrow(&outline.start_arrow)?,
        tail_end: arrow(&outline.end_arrow)?,
        ..ShapeOutline::default()
    })
}

fn axis(
    from: Option<&str>,
    allowed: &[&str],
    offset: f64,
) -> Result<PositionAxis, ShapeDraftError> {
    let from = from.unwrap_or(allowed[0]);
    if !allowed.contains(&from) {
        return refuse(format!("a position cannot be measured from {from:?}"));
    }
    Ok(PositionAxis {
        relative_to: from.to_owned(),
        alignment: None,
        pos_offset: Some(self::offset(offset)?),
        offset: None,
    })
}

pub(crate) fn offset(value: f64) -> Result<f64, ShapeDraftError> {
    if !value.is_finite() || value.abs() > MAX_LENGTH {
        return refuse(format!(
            "x and y must be between -{MAX_LENGTH} and {MAX_LENGTH} EMU"
        ));
    }
    Ok(value.round())
}

/// One paragraph per line; a text box always holds one.
fn paragraphs(text: Option<&str>, text_box: bool) -> Result<Vec<Value>, ShapeDraftError> {
    let text = text.unwrap_or_default().replace("\r\n", "\n");
    if text.len() > MAX_TEXT_BYTES {
        return refuse(format!("text is over {MAX_TEXT_BYTES} bytes"));
    }
    if text
        .chars()
        .any(|character| matches!(character, '\t' | '\r') || !is_legal_xml_character(character))
    {
        return refuse("text holds a control character");
    }
    if text.is_empty() && !text_box {
        return Ok(Vec::new());
    }
    let formatting = if text_box {
        json!({})
    } else {
        json!({"alignment": "center"})
    };
    Ok(text
        .split('\n')
        .map(|line| {
            let runs = if line.is_empty() {
                json!([])
            } else {
                json!([{"type": "run", "content": [{"type": "text", "text": line}]}])
            };
            json!({"type": "paragraph", "formatting": formatting, "content": runs})
        })
        .collect())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::serializer::run::serialize_shape_content;
    use crate::serializer::{SerializerContext, SerializerDeterminism};
    use crate::shape::parse_shape_from_drawing;
    use crate::xml::{ParseBudget, ParseLimits, parse_xml};

    const NAMESPACES: &str = r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#;

    fn draft(rest: &str) -> String {
        format!(r#"{{"preset":"rect","width":914400,"height":457200{rest}}}"#)
    }

    fn written(source: &str) -> (String, Shape) {
        let shape = parse_shape_draft(source).unwrap();
        let mut context = SerializerContext::new(&SerializerDeterminism {
            seed: "0".repeat(64),
            now: "2026-01-01T00:00:00.000Z".to_owned(),
        })
        .unwrap();
        let xml = serialize_shape_content(&shape, &mut context).unwrap();
        let limits = ParseLimits::default();
        let document = parse_xml(
            xml.replacen("<w:drawing", NAMESPACES, 1).as_bytes(),
            "shape.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap();
        let read = parse_shape_from_drawing(document.root().unwrap()).unwrap();
        (xml, read)
    }

    #[test]
    fn every_preset_is_drawn_and_reads_back() {
        for preset in SHAPE_PRESETS {
            let (xml, read) = written(&format!(
                r#"{{"preset":"{preset}","width":914400,"height":457200}}"#
            ));
            let kept = if *preset == "textBox" { "rect" } else { preset };
            assert_eq!(read.shape_type, kept);
            assert_eq!(read.text_box, (*preset == "textBox").then_some(true));
            assert!(preset_outline(kept, &HashMap::new(), 2.0).is_some());
            assert!(xml.contains("<wps:bodyPr "), "{xml}");
            assert_eq!(xml.contains("<w:txbxContent>"), *preset == "textBox");
        }
    }

    #[test]
    fn an_anchored_shape_keeps_its_look_and_place() {
        let source = draft(
            r##","fill":"#4472c4","outline":{"color":"FF0000","width":12700,"dash":"dash"},"text":"One\nTwo & <b>","position":{"x":-100,"y":914400,"verticalFrom":"page"},"wrap":"square""##,
        );
        let (xml, read) = written(&source);
        let drafted = parse_shape_draft(&source).unwrap();
        assert_eq!(read.size, drafted.size);
        assert_eq!(read.fill, drafted.fill);
        assert_eq!(read.wrap, drafted.wrap);
        assert_eq!(read.position, drafted.position);
        assert_eq!(read.outline.as_ref().unwrap().width, Some(12_700.0));
        assert_eq!(
            read.outline.unwrap().style.as_deref(),
            Some("dash"),
            "{xml}"
        );
        assert!(xml.contains("Two &amp; &lt;b&gt;"), "{xml}");
        assert_eq!(read.text_body.unwrap().content.len(), 2);
        let (xml, behind) = written(&draft(r#","position":{"x":0,"y":0},"wrap":"behind""#));
        assert!(xml.contains(r#"behindDoc="1""#), "{xml}");
        assert_eq!(behind.wrap.unwrap().wrap_type, "behind");
    }

    #[test]
    fn a_line_may_be_flat_and_carry_arrowheads() {
        let (xml, read) = written(
            r#"{"preset":"line","width":914400,"height":0,"outline":{"endArrow":"triangle"}}"#,
        );
        assert_eq!(read.outline.unwrap().tail_end.unwrap().end_type, "triangle");
        assert!(xml.contains(r#"cy="0""#), "{xml}");
    }

    #[test]
    fn an_outline_is_thin_and_black_unless_left_out() {
        let plain = parse_shape_draft(&draft("")).unwrap().outline.unwrap();
        assert_eq!(plain.width, Some(9_525.0));
        assert_eq!(plain.color.unwrap().rgb.as_deref(), Some("000000"));
        let (xml, _) = written(&draft(r#","outline":null,"fill":null"#));
        assert!(!xml.contains("<a:ln"), "{xml}");
    }

    #[test]
    fn refuses_what_it_cannot_write_or_draw() {
        for source in [
            "",
            "[]",
            r#"{"preset":"rect"}"#,
            r#"{"preset":"cloudy","width":1,"height":1}"#,
            r#"{"preset":"rect","width":0,"height":1}"#,
            r#"{"preset":"line","width":0,"height":0}"#,
            r#"{"preset":"line","width":1,"height":0,"text":"x"}"#,
            r#"{"preset":"rect","width":1,"height":30000000}"#,
            &draft(r#","fill":"red""#),
            &draft(r#","fill":"\"/><x"}"#),
            &draft(r#","wrap":"square""#),
            &draft(r#","position":{"x":0,"y":0},"wrap":"tight""#),
            &draft(r#","position":{"x":0,"y":0,"horizontalFrom":"line"}"#),
            &draft(r#","outline":{"endArrow":"triangle"}"#),
            &draft(r#","outline":{"dash":"wavy"}"#),
            &draft(r#","text":"a\u0001""#),
            &draft(r#","drawingXml":"<w:p/>""#),
        ] {
            let error = parse_shape_draft(source).unwrap_err().to_string();
            assert!(error.starts_with("invalid shape: "), "{source}: {error}");
        }
    }
}
