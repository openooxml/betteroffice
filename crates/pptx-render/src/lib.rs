//! PPTX display-list compiler.

mod chart;
mod display_list;
#[cfg(feature = "messages")]
mod finite_paths;
#[cfg(feature = "fitted-text")]
#[doc(hidden)]
pub mod fitted;
mod fmath;
mod geometry;
mod image_effects;
mod layout;
#[cfg(feature = "line-ends")]
#[doc(hidden)]
pub mod line_ends;
#[cfg(feature = "pdf")]
pub mod pdf;

/// Entry points for the fuzz targets in `fuzz/`; not a stable API.
#[cfg(feature = "fuzzing")]
#[doc(hidden)]
pub mod fuzzing {
    pub use ooxml_metafile::decode;
}

pub use display_list::*;
pub use image_effects::apply_image_effects;
pub use layout::*;

use ooxml_drawingml::chart::{PlotRect, PlotTextAlign};
use pptx_parse::ChartSpace;
use serde::Deserialize;
use std::collections::BTreeMap;

use crate::chart::{ChartFrame, chart_primitive};
use crate::layout::MAX_CHART_PRIMITIVES;

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct ComposedSlide {
    width_px: f32,
    height_px: f32,
    #[serde(default)]
    background: Option<Paint>,
    shapes: Vec<ComposedShape>,
}

#[derive(Debug, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
enum ComposedShape {
    Shape {
        #[serde(flatten)]
        base: ShapeBase,
        geometry: String,
        #[serde(default)]
        adjust_values: BTreeMap<String, f32>,
        #[serde(default)]
        fill: Option<Paint>,
        #[serde(default)]
        stroke: Option<ComposedStroke>,
        #[serde(default)]
        text: Option<ComposedText>,
    },
    Picture {
        #[serde(flatten)]
        base: ShapeBase,
        #[serde(default)]
        image_part_path: Option<String>,
        #[serde(default)]
        effects: Vec<ImageEffect>,
        #[serde(default)]
        crop: ImageCrop,
        #[serde(default)]
        path: Option<Vec<ooxml_drawingml::GeometryPathCommand>>,
        #[serde(default)]
        stroke: Option<ComposedStroke>,
    },
    TablePlaceholder {
        #[serde(flatten)]
        base: ShapeBase,
    },
    #[serde(rename = "chart", alias = "chartPlaceholder")]
    Chart {
        #[serde(flatten)]
        base: ShapeBase,
        /// Absent for hosts that compose a chart frame without its part.
        #[serde(default)]
        chart: Option<Box<ChartSpace>>,
    },
    Unknown {
        #[serde(flatten)]
        base: ShapeBase,
    },
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct ShapeBase {
    id: u32,
    name: String,
    rect: Rect,
    rotation_deg: f32,
    #[serde(default)]
    flip_h: bool,
    #[serde(default)]
    flip_v: bool,
}

#[derive(Debug, Deserialize)]
struct Rect {
    x: f32,
    y: f32,
    w: f32,
    h: f32,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct ComposedStroke {
    color_hex: String,
    width_px: f32,
    #[serde(default)]
    dash: bool,
    #[serde(default)]
    join: Option<String>,
}

#[derive(Debug, Deserialize)]
struct ComposedText {
    paragraphs: Vec<ComposedParagraph>,
    anchor: ComposedAnchor,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
enum ComposedAnchor {
    T,
    Ctr,
    B,
}

#[derive(Debug, Deserialize)]
struct ComposedParagraph {
    #[serde(default)]
    align: Option<ComposedAlign>,
    level: u32,
    runs: Vec<ComposedRun>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
enum ComposedAlign {
    L,
    Ctr,
    R,
    Just,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct ComposedRun {
    text: String,
    font_family: String,
    font_size_pt: f32,
    #[serde(default)]
    bold: bool,
    #[serde(default)]
    italic: bool,
    #[serde(default)]
    underline: bool,
    color_hex: String,
}

pub fn compile_json(slide_json: &str) -> Result<String, String> {
    let slide: ComposedSlide = serde_json::from_str(slide_json)
        .map_err(|error| format!("invalid composed slide: {error}"))?;
    serde_json::to_string(&compile(slide)?)
        .map_err(|error| format!("could not serialize display list: {error}"))
}

fn compile(slide: ComposedSlide) -> Result<SurfaceDisplayList, String> {
    if slide.shapes.len() > layout::MAX_RENDER_SHAPES {
        return Err("composed slide exceeds the shape limit".to_owned());
    }
    let mut primitives = Vec::with_capacity(slide.shapes.len() * 2);
    for shape in slide.shapes {
        match shape {
            ComposedShape::Shape {
                base,
                geometry,
                adjust_values,
                fill,
                stroke,
                text,
            } => {
                let transform = transform(&base);
                let (path, geometry_fallback) = geometry_path(
                    &geometry,
                    &adjust_values,
                    f64::from(base.rect.w) / f64::from(base.rect.h),
                );
                primitives.extend(
                    geometry::preset_primitives(Primitive::Shape {
                        clip: None,
                        even_odd: false,
                        object_id: base.id,
                        shape_id: None,
                        name: base.name,
                        x: base.rect.x,
                        y: base.rect.y,
                        w: base.rect.w,
                        h: base.rect.h,
                        geometry,
                        path,
                        geometry_fallback,
                        adjust_values,
                        fill,
                        stroke: stroke.map(Into::into),
                        shadow: None,
                        transform,
                    })
                    .into_iter()
                    .map(|(primitive, _)| primitive),
                );
                if let Some(text) = text {
                    primitives.push(text_primitive(base.id, base.rect, transform, text));
                }
            }
            ComposedShape::Picture {
                base,
                image_part_path,
                effects,
                crop,
                path,
                stroke,
            } => {
                let transform = transform(&base);
                let (crop, destination) =
                    crop.placement(base.rect.x, base.rect.y, base.rect.w, base.rect.h);
                primitives.push(Primitive::Image {
                    geometry_fallback: false,
                    object_id: base.id,
                    shape_id: None,
                    name: base.name,
                    x: base.rect.x,
                    y: base.rect.y,
                    w: base.rect.w,
                    h: base.rect.h,
                    asset_id: image_part_path,
                    effects,
                    crop,
                    destination,
                    tile: None,
                    path,
                    stroke: stroke.map(Into::into),
                    shadow: None,
                    transform,
                });
            }
            ComposedShape::TablePlaceholder { base } => {
                primitives.push(placeholder(base, Some("Table")))
            }
            ComposedShape::Chart { base, chart } => match chart {
                Some(chart) => primitives.push(composed_chart(base, &chart)),
                None => primitives.push(placeholder(base, Some("Chart"))),
            },
            ComposedShape::Unknown { base } => primitives.push(placeholder(base, None)),
        }
        if primitives.len() > layout::MAX_RENDER_SHAPES {
            return Err("composed slide exceeds the shape limit after expansion".to_owned());
        }
    }

    Ok(SurfaceDisplayList {
        contract_version: CONTRACT_VERSION,
        width: slide.width_px,
        height: slide.height_px,
        background: slide.background.or_else(|| {
            Some(Paint::Solid {
                color: "#ffffff".into(),
            })
        }),
        primitives,
        alt_text: BTreeMap::new(),
        title_shape: None,
    })
}

fn geometry_path(
    geometry: &str,
    adjust_values: &BTreeMap<String, f32>,
    aspect_ratio: f64,
) -> (Vec<ooxml_drawingml::GeometryPathCommand>, bool) {
    let adjustments = adjust_values
        .iter()
        .map(|(key, value)| (key.clone(), f64::from(*value)))
        .collect();
    match ooxml_drawingml::connector_geometry_for_rendering(geometry, &adjustments)
        .or_else(|| ooxml_drawingml::preset_geometry_to_path(geometry, &adjustments, aspect_ratio))
    {
        Some(path) => (path, false),
        None => (
            ooxml_drawingml::preset_geometry_to_path("rect", &Default::default(), aspect_ratio)
                .unwrap_or_default(),
            true,
        ),
    }
}

fn transform(base: &ShapeBase) -> Transform {
    Transform {
        rotation_deg: base.rotation_deg,
        flip_h: base.flip_h,
        flip_v: base.flip_v,
    }
}

/// The composed contract carries no fonts, so chart text is emitted the way
/// every other run on this path is: paragraphs the host lays out itself.
fn composed_chart(base: ShapeBase, chart: &ChartSpace) -> Primitive {
    let frame = ChartFrame {
        object_id: base.id,
        shape_id: None,
        name: &base.name,
        rect: PlotRect {
            x: f64::from(base.rect.x),
            y: f64::from(base.rect.y),
            w: f64::from(base.rect.w),
            h: f64::from(base.rect.h),
        },
        transform: transform(&base),
    };
    let plotted = chart_primitive(frame, chart, "", MAX_CHART_PRIMITIVES, &mut |text| {
        Ok(Primitive::TextBox {
            text_shadow: None,
            object_id: text.object_id,
            shape_id: None,
            story_id: None,
            placeholder_type: None,
            placeholder_prompt: None,
            x: text.x as f32,
            y: (text.baseline_y - text.font.size_px) as f32,
            w: text.width as f32,
            h: (text.font.size_px * 1.25) as f32,
            anchor: TextAnchor::Top,
            paragraphs: vec![TextParagraph {
                languages: Vec::new(),
                links: Vec::new(),
                align: Some(match text.align {
                    PlotTextAlign::Center => TextAlign::Center,
                    PlotTextAlign::Start => TextAlign::Left,
                }),
                level: 0,
                runs: vec![TextRun {
                    text: text.text.to_owned(),
                    font_family: text.font.family.to_owned(),
                    font_size_pt: (text.font.size_px * 72.0 / 96.0) as f32,
                    bold: text.font.weight >= 600,
                    italic: text.font.italic,
                    underline: false,
                    color: text.color.to_owned(),
                }],
            }],
            lines: Vec::new(),
            overflow: false,
            transform: Transform::default(),
        })
    });
    plotted.unwrap_or_else(|_| placeholder(base, Some("Chart")))
}

fn placeholder(base: ShapeBase, label: Option<&str>) -> Primitive {
    let transform = transform(&base);
    Primitive::Placeholder {
        object_id: base.id,
        shape_id: None,
        name: base.name,
        x: base.rect.x,
        y: base.rect.y,
        w: base.rect.w,
        h: base.rect.h,
        label: label.map(str::to_owned),
        transform,
    }
}

fn text_primitive(
    object_id: u32,
    rect: Rect,
    transform: Transform,
    text: ComposedText,
) -> Primitive {
    Primitive::TextBox {
        text_shadow: None,
        object_id,
        shape_id: None,
        story_id: None,
        placeholder_type: None,
        placeholder_prompt: None,
        x: rect.x,
        y: rect.y,
        w: rect.w,
        h: rect.h,
        anchor: match text.anchor {
            ComposedAnchor::T => TextAnchor::Top,
            ComposedAnchor::Ctr => TextAnchor::Center,
            ComposedAnchor::B => TextAnchor::Bottom,
        },
        paragraphs: text
            .paragraphs
            .into_iter()
            .map(|paragraph| TextParagraph {
                languages: Vec::new(),
                links: Vec::new(),
                align: paragraph.align.map(|align| match align {
                    ComposedAlign::L => TextAlign::Left,
                    ComposedAlign::Ctr => TextAlign::Center,
                    ComposedAlign::R => TextAlign::Right,
                    ComposedAlign::Just => TextAlign::Justify,
                }),
                level: paragraph.level,
                runs: paragraph
                    .runs
                    .into_iter()
                    .map(|run| TextRun {
                        text: run.text,
                        font_family: run.font_family,
                        font_size_pt: run.font_size_pt,
                        bold: run.bold,
                        italic: run.italic,
                        underline: run.underline,
                        color: run.color_hex,
                    })
                    .collect(),
            })
            .collect(),
        lines: Vec::new(),
        overflow: false,
        transform,
    }
}

impl From<ComposedStroke> for Stroke {
    fn from(stroke: ComposedStroke) -> Self {
        Self {
            color: stroke.color_hex,
            width: stroke.width_px,
            dashed: stroke.dash,
            dash_style: None,
            paint: None,
            join: stroke.join,
            head_end: None,
            tail_end: None,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn composed_slides_limit_inputs_and_expanded_paths() {
        let cube = serde_json::json!({
            "kind": "shape", "id": 1, "name": "cube", "geometry": "cube",
            "rect": { "x": 0, "y": 0, "w": 100, "h": 100 }, "rotationDeg": 0
        });
        let compose = |count| {
            let json = serde_json::json!({"widthPx": 100, "heightPx": 100, "shapes": vec![cube.clone(); count]});
            compile_json(&json.to_string())
        };
        let limit = layout::MAX_RENDER_SHAPES;
        let output: SurfaceDisplayList =
            serde_json::from_str(&compose(limit / 4).unwrap()).unwrap();
        assert_eq!(output.primitives.len(), limit);
        assert!(
            compose(limit / 4 + 1)
                .unwrap_err()
                .contains("after expansion")
        );
        assert!(compose(limit + 1).unwrap_err().contains("shape limit"));
    }

    #[test]
    fn composed_pictures_keep_their_effects() {
        let json = r#"{"widthPx":100,"heightPx":100,"shapes":[{"kind":"picture","id":7,"name":"Logo","rect":{"x":0,"y":0,"w":10,"h":10},"rotationDeg":0,"imagePartPath":"logo.png","effects":[{"kind":"biLevel","threshold":0.5}]}]}"#;
        let list: SurfaceDisplayList = serde_json::from_str(&compile_json(json).unwrap()).unwrap();
        assert!(
            matches!(&list.primitives[0], Primitive::Image { effects, .. } if effects == &[ImageEffect::BiLevel { threshold: 0.5 }])
        );
    }

    #[test]
    fn compiles_shape_and_text_in_paint_order() {
        let json = r##"{
          "widthPx":1280,"heightPx":720,
          "shapes":[{
            "kind":"shape","id":7,"name":"Title",
            "rect":{"x":10,"y":20,"w":300,"h":80},
            "rotationDeg":15,"geometry":"roundRect","adjustValues":{"adj":0.2},
            "fill":{"kind":"solid","color":"#4472c4"},
            "text":{"anchor":"ctr","paragraphs":[{"align":"ctr","level":0,"runs":[{
              "text":"Hello","fontFamily":"Aptos","fontSizePt":24,"bold":true,
              "colorHex":"#ffffff"
            }]}]}
          }]
        }"##;

        let output: serde_json::Value =
            serde_json::from_str(&compile_json(json).expect("compile")).expect("display list json");
        assert_eq!(output["contractVersion"], CONTRACT_VERSION);
        assert_eq!(output["primitives"][0]["kind"], "shape");
        let rx = output["primitives"][0]["path"][0]["x"].as_f64().unwrap();
        let ry = output["primitives"][0]["path"][2]["y"].as_f64().unwrap();
        assert!((rx * 300.0 - ry * 80.0).abs() < 1e-9);
        assert!((ry - 0.2).abs() < 1e-6);
        assert_eq!(output["primitives"][1]["kind"], "textBox");
        assert_eq!(output["primitives"][1]["objectId"], 7);
        assert_eq!(output["primitives"][1]["anchor"], "center");
    }

    #[test]
    fn composed_unknown_preset_reports_its_rectangle_fallback() {
        let json = r#"{"widthPx":100,"heightPx":100,"shapes":[{"kind":"shape","id":7,"name":"Unknown","rect":{"x":0,"y":0,"w":10,"h":10},"rotationDeg":0,"geometry":"unknownPreset"}]}"#;
        let output: serde_json::Value =
            serde_json::from_str(&compile_json(json).expect("compile")).expect("display list json");
        let shape = &output["primitives"][0];
        assert_eq!(shape["geometry"], "unknownPreset");
        assert_eq!(shape["geometryFallback"], true);
        assert_eq!(shape["path"].as_array().unwrap().len(), 5);
    }

    #[test]
    fn a_composed_chart_compiles_into_a_labelled_chart_primitive() {
        let json = r##"{
          "widthPx":320,"heightPx":180,
          "shapes":[{
            "kind":"chart","id":4,"name":"Revenue chart",
            "rect":{"x":10,"y":20,"w":300,"h":150},"rotationDeg":0,
            "chart":{
              "chartType":"column","title":"Revenue",
              "legend":{"position":"right","visible":true},
              "series":[{"name":"North","categories":["Q1","Q2"],"values":[3,1],"color":"#6254E7"}],
              "plotGroups":[{"chartType":"column","axisIds":[],"varyColors":false,
                "showDataLabels":true,
                "series":[{"name":"North","categories":["Q1","Q2"],"values":[3,1],"color":"#6254E7"}]}]
            }
          }]
        }"##;

        let output: serde_json::Value =
            serde_json::from_str(&compile_json(json).expect("compile")).expect("json");
        let chart = &output["primitives"][0];
        assert_eq!(chart["kind"], "chart");
        assert_eq!(
            chart["label"],
            "Revenue, column chart, 1 series, 2 categories"
        );
        let parts = chart["primitives"].as_array().expect("chart parts");
        assert!(parts.iter().any(|part| part["fill"]["color"] == "#6254E7"));
        assert!(
            parts
                .iter()
                .any(|part| { part["paragraphs"][0]["runs"][0]["text"] == "Revenue" })
        );
        assert!(
            parts
                .iter()
                .any(|part| { part["paragraphs"][0]["runs"][0]["text"] == "3" })
        );
    }

    #[test]
    fn a_chart_space_fill_grounds_the_chart_and_a_bare_one_stays_transparent() {
        let compile = |fill: &str| {
            let json = format!(
                r##"{{
              "widthPx":320,"heightPx":180,
              "shapes":[{{
                "kind":"chart","id":4,"name":"Revenue chart",
                "rect":{{"x":0,"y":0,"w":300,"h":150}},"rotationDeg":0,
                "chart":{{
                  "chartType":"column",{fill}
                  "series":[{{"name":"North","categories":["Q1"],"values":[3],"color":"#6254E7"}}],
                  "plotGroups":[{{"chartType":"column","axisIds":[],"varyColors":false,
                    "showDataLabels":false,
                    "series":[{{"name":"North","categories":["Q1"],"values":[3],"color":"#6254E7"}}]}}]
                }}
              }}]
            }}"##
            );
            let output: serde_json::Value =
                serde_json::from_str(&compile_json(&json).expect("compile")).expect("json");
            output["primitives"][0]["primitives"]
                .as_array()
                .expect("chart parts")
                .iter()
                .find(|part| part["w"] == 300.0 && part["h"] == 150.0)
                .map_or(serde_json::Value::Null, |part| {
                    part["fill"]["color"].clone()
                })
        };
        assert_eq!(compile(""), serde_json::Value::Null);
        assert_eq!(
            compile(r##""fill":{"kind":"solid","color":"#01BABC"},"##),
            "#01BABC"
        );
        assert_eq!(
            compile(
                r##""fill":{"kind":"pattern","foreground":"#01C4BF","background":"#01BABC"},"##
            ),
            "#01BFBD"
        );
    }

    #[test]
    fn a_composed_chart_without_its_part_keeps_the_placeholder() {
        for kind in ["chart", "chartPlaceholder"] {
            let json = format!(
                r#"{{"widthPx":320,"heightPx":180,"shapes":[{{"kind":"{kind}","id":4,
                   "name":"Chart","rect":{{"x":0,"y":0,"w":10,"h":10}},"rotationDeg":0}}]}}"#
            );
            let output: serde_json::Value =
                serde_json::from_str(&compile_json(&json).expect("compile")).expect("json");
            assert_eq!(output["primitives"][0]["kind"], "placeholder", "{kind}");
            assert_eq!(output["primitives"][0]["label"], "Chart", "{kind}");
        }
    }

    #[test]
    fn rejects_invalid_composed_json() {
        let error = compile_json("{}").expect_err("missing dimensions must fail");
        assert!(error.starts_with("invalid composed slide:"));
    }

    #[test]
    fn defaults_surface_background_to_white() {
        let output: serde_json::Value = serde_json::from_str(
            &compile_json(r#"{"widthPx":10,"heightPx":10,"shapes":[]}"#).expect("compile"),
        )
        .expect("json");
        assert_eq!(output["background"]["color"], "#ffffff");
    }

    #[test]
    fn paint_type_round_trips_through_input() {
        let input = r##"{
          "widthPx":10,"heightPx":10,
          "background":{"kind":"gradient","gradientType":"linear","angleDeg":90,
            "stops":[{"position":0,"color":"#000000"},{"position":1,"color":"#ffffff"}]},
          "shapes":[]
        }"##;
        let output: serde_json::Value =
            serde_json::from_str(&compile_json(input).expect("compile")).expect("json");
        assert_eq!(output["background"]["gradientType"], "linear");
        assert_eq!(
            output["background"]["stops"][1]["position"].as_f64(),
            Some(1.0)
        );
    }
}
