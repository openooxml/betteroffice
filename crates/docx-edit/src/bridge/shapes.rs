use std::collections::{HashMap, HashSet};
use std::f64::consts::PI;
use std::sync::Arc;

use docx_layout::display_list::ShapePathCommand;
use docx_layout::drawing::{DrawingEffect, ShapeFill, ShapeStroke, ShapeTransform};
use docx_layout::label_mark::mark_label;
use docx_layout::types::{
    AxisPosition, BlockId, BoxEdges, FieldRun, ImageRunPosition, LineBreakRun, ParagraphAttrs,
    ParagraphBlock, Run, RunFormatting, ShapeBlock, TabRun, TextRun,
};
use docx_parse::{drawingml::resolve_color_value_to_hex, scalars::ColorValue};
use ooxml_drawingml::ColorTransform;
use ooxml_drawingml::GeometryPathCommand as Command;
use serde::Deserialize;
use serde_json::{Map, Value, json};

use super::{RenderEnv, RevisionPreview};
use crate::fmath;

const EMU_PER_INCH: f64 = 914_400.0;
const PIXELS_PER_INCH: f64 = 96.0;
const MAX_SHAPE_BODY_DEPTH: usize = docx_parse::nesting::MAX_NESTING_CEILING;
const MAX_SHAPE_INLINE_DEPTH: usize = docx_parse::nesting::MAX_INLINE_WRAPPERS;

/// Package context for drawing and field payloads.
#[derive(Clone, Default)]
pub struct ShapeStyles {
    resolver: Option<Arc<crate::seed::StyleResolver>>,
    pub(super) package_depth: usize,
}

impl ShapeStyles {
    pub(super) fn new(doc: &crate::EditingDoc) -> Self {
        Self {
            resolver: doc.shape_style_resolver(),
            package_depth: doc.package_depth.get(),
        }
    }
}

impl std::fmt::Debug for ShapeStyles {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_tuple("ShapeStyles")
            .field(&self.resolver.is_some())
            .finish()
    }
}

impl PartialEq for ShapeStyles {
    fn eq(&self, other: &Self) -> bool {
        self.package_depth == other.package_depth
            && match (&self.resolver, &other.resolver) {
                (Some(left), Some(right)) => Arc::ptr_eq(left, right),
                (None, None) => true,
                _ => false,
            }
    }
}

struct ShapeRunStyles<'a> {
    env: &'a RenderEnv,
    paragraph: Option<Arc<Value>>,
    defaults: RunFormatting,
}

impl ShapeRunStyles<'_> {
    fn formatting(&self, run: &Value) -> RunFormatting {
        let mut formatting = if let Some(source) = &self.env.shape_styles.resolver {
            let attributes =
                crate::seed::payload(source.render_shape_run_attrs(run, self.paragraph.as_deref()))
                    .unwrap_or_default()
                    .into_iter()
                    .map(|(key, value)| (key.into(), value))
                    .collect();
            let mut formatting = super::lower_run_formatting(Some(&attributes), self.env);
            if let Some(color) = resolve_shape_color(
                field(run, "formatting").and_then(|value| value.get("color")),
                self.env,
            ) {
                formatting.color = Some(color);
            }
            let direct = field(run, "formatting");
            let highlighted = direct
                .and_then(|value| value.get("highlight"))
                .and_then(Value::as_str)
                .is_some_and(|value| value != "none");
            if !highlighted && direct.and_then(|value| value.get("shading")).is_some() {
                formatting.highlight = shape_shading(direct, self.env);
            }
            formatting
        } else {
            shape_run_formatting_with_shading(field(run, "formatting"), self.env)
        };
        super::apply_run_defaults(&mut formatting, &self.defaults);
        formatting
    }

    fn field_formatting(&self, formatting: Option<&Value>) -> RunFormatting {
        self.formatting(&json!({"formatting": formatting}))
    }
}

pub(super) fn lower_shape_json(
    shape: &Value,
    pm_start: u64,
    env: &RenderEnv,
) -> Option<ShapeBlock> {
    lower_shape(shape, format!("shape:{pm_start}"), env, Some(pm_start))
}

/// Whether a drawing's wrap type is `inline`, the one wrap that keeps a drawing
/// in its paragraph's flow.
pub(crate) fn inline_wrap(wrap_type: Option<&str>) -> bool {
    wrap_type == Some("inline")
}

/// A `wp:anchor` shape rather than a `wp:inline` one. A malformed anchor can
/// lose its position and keep only its wrap, so both spellings count.
pub(super) fn anchored_shape(shape: &ShapeBlock) -> bool {
    shape.position.is_some()
        || (shape.wrap_type.is_some() && !inline_wrap(shape.wrap_type.as_deref()))
}

pub(super) fn inline_native_shape(shape: &ShapeBlock) -> bool {
    if anchored_shape(shape) {
        return false;
    }
    if shape.shape_type == "textBox" {
        return false;
    }
    if !(shape.width.is_finite() && shape.height.is_finite()) {
        return false;
    }
    if !(shape.width > 0.0 && shape.height > 0.0) {
        return false;
    }
    if !shape_bbox_finite(shape) {
        return false;
    }
    shape_textless(shape)
}

fn shape_bbox_finite(shape: &ShapeBlock) -> bool {
    for child in &shape.children {
        if let Some(x) = child.x
            && !x.is_finite()
        {
            return false;
        }
        if let Some(y) = child.y
            && !y.is_finite()
        {
            return false;
        }
        if !(child.width.is_finite() && child.height.is_finite()) {
            return false;
        }
        if !shape_bbox_finite(child) {
            return false;
        }
    }
    true
}

fn shape_textless(shape: &ShapeBlock) -> bool {
    if shape.shape_type == "textBox" {
        return false;
    }
    if shape
        .inner_text
        .as_ref()
        .is_some_and(|paragraphs| !paragraphs.is_empty())
    {
        return false;
    }
    shape.children.iter().all(|child| {
        if child.shape_type == "textBox" {
            return false;
        }
        shape_textless(child)
    })
}

fn lower_shape(
    shape: &Value,
    block_id: String,
    env: &RenderEnv,
    pm_start: Option<u64>,
) -> Option<ShapeBlock> {
    let shape_type = string(shape, "shapeType")
        .filter(|value| !value.is_empty())
        .unwrap_or_else(|| "rect".to_owned());
    let geometry_path = array(shape, "geometryPath")
        .map(|path| path.iter().filter_map(read_drawing).collect::<Vec<_>>())
        .filter(|path| !path.is_empty())
        .or_else(|| {
            let path = shared_preset_geometry(&shape_type, shape)
                .or_else(|| preset_geometry(&shape_type))
                .or_else(|| object(shape, "position").and_then(|_| preset_geometry("rect")))?;
            generated_path(path, serde_json::Number::from_f64)
        })?;
    let size = object(shape, "size");
    let width = size
        .and_then(|value| number_in(value, "width"))
        .filter(|value| *value >= 0.0)
        .map(emu_to_pixels)
        .unwrap_or(100.0);
    let height = size
        .and_then(|value| number_in(value, "height"))
        .filter(|value| *value >= 0.0)
        .map(emu_to_pixels)
        .unwrap_or(80.0);
    let (width, height) = constrain_to_page(width, height, env);
    let offset = object(shape, "offset");
    let children = array(shape, "children")
        .into_iter()
        .flatten()
        .enumerate()
        .filter_map(|(index, child)| {
            lower_shape(child, format!("{block_id}:child:{index}"), env, None)
        })
        .collect();
    let (doc_start, doc_end) = pm_start
        .map(|start| (Some(start as f64), Some((start + 1) as f64)))
        .unwrap_or((None, None));
    let mut nested_sequences = Vec::new();
    let fill = shape_fill(shape, env);
    let background = fill
        .as_ref()
        .filter(|fill| fill.kind.as_deref() == Some("solid"))
        .and_then(|fill| fill.color.as_deref());
    let inner_text = shape_inner_text(shape, &block_id, &mut nested_sequences, env, background);
    let mut seen = HashSet::new();
    nested_sequences.retain(|name| seen.insert(name.clone()));
    let position = shape_position(shape);

    Some(ShapeBlock {
        is_deletion: false,
        sdt_groups: None,
        id: BlockId::Str(block_id),
        shape_type,
        geometry_path,
        fill: fill.map(Box::new),
        stroke: shape_stroke(shape, env).map(Box::new),
        transform: shape_transform(shape),
        width,
        height,
        x: offset
            .and_then(|value| number_in(value, "x"))
            .map(emu_to_pixels),
        y: offset
            .and_then(|value| number_in(value, "y"))
            .map(emu_to_pixels),
        inner_text,
        nested_sequences,
        inner_measures: None,
        children,
        scene: field(shape, "scene").and_then(read_drawing),
        effects: shape_effects(shape, env),
        text_body_properties: field(shape, "textBodyProperties")
            .or_else(|| field(shape, "textBody"))
            .and_then(|value| read_drawing(&text_body_in_pixels(value))),
        wrap_distances: field(shape, "wrap").map(|wrap| BoxEdges {
            top: field(wrap, "distT")
                .and_then(Value::as_f64)
                .map_or(0.0, emu_to_pixels),
            right: field(wrap, "distR")
                .and_then(Value::as_f64)
                .map_or(0.0, emu_to_pixels),
            bottom: field(wrap, "distB")
                .and_then(Value::as_f64)
                .map_or(0.0, emu_to_pixels),
            left: field(wrap, "distL")
                .and_then(Value::as_f64)
                .map_or(0.0, emu_to_pixels),
        }),
        wrap_type: field(shape, "wrap").and_then(|wrap| string(wrap, "type")),
        wrap_text: field(shape, "wrap").and_then(|wrap| string(wrap, "wrapText")),
        relative_height: field(shape, "relativeHeight")
            .and_then(Value::as_f64)
            .map(|height| height.max(0.0) as u64)
            .or_else(|| position.as_ref().and_then(|value| value.relative_height)),
        behind_doc: position.as_ref().and_then(|value| value.behind_doc),
        position,
        decorative: field(shape, "decorative").and_then(Value::as_bool),
        title: string(shape, "title"),
        description: string(shape, "description"),
        doc_start,
        doc_end,
        pm_start: doc_start,
        pm_end: doc_end,
    })
}

fn shape_position(shape: &Value) -> Option<ImageRunPosition> {
    let position = field(shape, "position").filter(|value| value.is_object())?;
    let axis = |name| {
        let value = field(position, name)?;
        Some(AxisPosition {
            align: string(value, "alignment").or_else(|| string(value, "align")),
            pos_offset: field(value, "posOffset")
                .or_else(|| field(value, "offset"))
                .and_then(Value::as_f64)
                .map(emu_to_pixels),
            relative_to: string(value, "relativeTo"),
        })
    };
    let simple_pos =
        object(position, "simplePos").map(|point| docx_layout::drawing::SimplePosition {
            x: number_in(point, "x").map(emu_to_pixels),
            y: number_in(point, "y").map(emu_to_pixels),
        });
    Some(ImageRunPosition {
        horizontal: axis("horizontal"),
        vertical: axis("vertical"),
        use_simple_pos: field(position, "useSimplePos").and_then(Value::as_bool),
        simple_pos,
        relative_height: field(position, "relativeHeight")
            .and_then(Value::as_f64)
            .map(|height| height.max(0.0) as u64),
        behind_doc: field(position, "behindDoc").and_then(Value::as_bool),
    })
}

fn layout_number(value: &Value) -> Option<docx_layout::types::LayoutNumber> {
    docx_layout::types::LayoutNumber::deserialize(value).ok()
}

fn read_drawing<T: serde::de::DeserializeOwned>(value: &Value) -> Option<T> {
    if !value.is_object() {
        return None;
    }
    T::deserialize(value).ok()
}

/// The text body with its insets in page pixels; the model keeps them in EMU
/// like every other length, and layout reads them alongside pixel widths.
fn text_body_in_pixels(properties: &Value) -> Value {
    let mut properties = properties.clone();
    if let Some(margins) = properties.get_mut("margins").and_then(Value::as_object_mut) {
        for side in ["left", "right", "top", "bottom"] {
            if let Some(emu) = margins.get(side).and_then(Value::as_f64) {
                margins.insert(side.to_owned(), Value::from(emu_to_pixels(emu)));
            }
        }
    }
    properties
}

fn shape_fill(shape: &Value, env: &RenderEnv) -> Option<ShapeFill> {
    if let Some(paint) = field(shape, "fillPaint")
        && let Some(kind) = paint.get("kind").and_then(Value::as_str)
    {
        let color = |key| resolve_shape_paint(field(paint, key), env);
        match kind {
            "pattern" => {
                return Some(ShapeFill {
                    kind: Some(kind.into()),
                    color: resolve_shape_paint(
                        field(paint, "foregroundColor").or_else(|| field(paint, "color")),
                        env,
                    ),
                    pattern_preset: string(paint, "patternPreset"),
                    foreground_color: color("foregroundColor"),
                    background_color: color("backgroundColor"),
                    ..ShapeFill::default()
                });
            }
            "picture" => {
                let picture = field(paint, "picture");
                let src = picture
                    .and_then(|picture| picture.get("src")?.as_str())
                    .filter(|value| {
                        value.starts_with("data:")
                            || value.starts_with("blob:")
                            || docx_parse::media::media_token_index(value).is_some()
                    });
                return Some(ShapeFill {
                    kind: Some(kind.into()),
                    color: color("color"),
                    picture_rel_id: picture.and_then(|picture| string(picture, "rId")),
                    picture_src: src
                        .map(|src| env.media.token_of(src).unwrap_or_else(|| src.to_owned())),
                    picture_src_rect: field(paint, "srcRect").and_then(read_drawing),
                    picture_fill_mode: string(paint, "fillMode"),
                    picture_tile: field(paint, "tile").and_then(read_drawing),
                    picture_stretch_rect: field(paint, "stretchRect").and_then(read_drawing),
                    picture_opacity: field(paint, "pictureOpacity").and_then(layout_number),
                    ..ShapeFill::default()
                });
            }
            "theme" => {
                return Some(ShapeFill {
                    kind: Some("solid".into()),
                    color: color("color"),
                    theme_ref_index: field(paint, "themeRefIndex").and_then(layout_number),
                    ..ShapeFill::default()
                });
            }
            _ => {}
        }
    }
    let fill = field(shape, "fill")?;
    let kind = string(fill, "type")?;
    let mut output = ShapeFill::default();
    if kind != "none" {
        output.color = resolve_shape_paint(field(fill, "color"), env);
    }
    if kind == "gradient"
        && let Some(gradient) = field(fill, "gradient")
    {
        output.gradient_type = string(gradient, "type");
        output.gradient_angle = field(gradient, "angle").and_then(layout_number);
        output.gradient_stops = array(gradient, "stops").map(|stops| {
            stops
                .iter()
                .filter_map(|stop| {
                    let mut out: docx_layout::drawing::PaintStop = read_drawing(stop)?;
                    out.color = Some(Some(
                        resolve_shape_paint(stop.get("color"), env)
                            .unwrap_or_else(|| "#000000".into()),
                    ));
                    Some(out)
                })
                .collect()
        });
    }
    output.kind = Some(kind);
    Some(output)
}

fn shape_stroke(shape: &Value, env: &RenderEnv) -> Option<ShapeStroke> {
    let outline = object(shape, "outline")?;
    let style_color = || {
        let paint = object(shape, "strokePaint")?;
        let fill = paint.get("fill")?;
        (string(fill, "kind").as_deref() == Some("theme")
            && number_in(paint, "themeRefIndex") != Some(0.0))
        .then(|| fill.get("color"))?
    };
    let end = |key: &str| {
        outline
            .get(key)
            .filter(|end| string(end, "type").is_some_and(|kind| kind != "none"))
            .and_then(read_drawing)
    };
    Some(ShapeStroke {
        color: resolve_shape_paint(
            outline
                .get("color")
                .filter(|v| !v.is_null())
                .or_else(style_color),
            env,
        ),
        width: number_in(outline, "width").map(emu_to_pixels),
        dash: string_in(outline, "style"),
        head_end: end("headEnd"),
        tail_end: end("tailEnd"),
        ..ShapeStroke::default()
    })
}

/// Effects with their lengths in page pixels and their colour resolved, as the painters read them.
fn shape_effects(shape: &Value, env: &RenderEnv) -> Option<Vec<DrawingEffect>> {
    let effects = array(shape, "effects")?;
    Some(
        effects
            .iter()
            .filter_map(|effect| {
                let mut effect = effect.clone();
                if let Some(map) = effect.as_object_mut() {
                    for key in ["blurRadius", "distance", "size"] {
                        if let Some(emu) = map.get(key).and_then(Value::as_f64) {
                            map.insert(key.to_owned(), Value::from(emu_to_pixels(emu)));
                        }
                    }
                    if map.get("color").is_some_and(Value::is_object) {
                        match resolve_shape_paint(map.get("color"), env) {
                            Some(color) => map.insert("color".to_owned(), Value::String(color)),
                            None => map.remove("color"),
                        };
                    }
                }
                read_drawing(&effect)
            })
            .collect(),
    )
}

fn shape_transform(shape: &Value) -> Option<ShapeTransform> {
    let transform = object(shape, "transform")?;
    let result = ShapeTransform {
        rotation: transform.get("rotation").and_then(layout_number),
        flip_h: bool_in(transform, "flipH").filter(|flip| *flip),
        flip_v: bool_in(transform, "flipV").filter(|flip| *flip),
        rotation_bounds: None,
    };
    (result != ShapeTransform::default()).then_some(result)
}

fn shape_inner_text(
    shape: &Value,
    block_id: &str,
    nested_sequences: &mut Vec<String>,
    env: &RenderEnv,
    background: Option<&str>,
) -> Option<Vec<ParagraphBlock>> {
    let text_body = object(shape, "textBody")?;
    let content = text_body.get("content")?.as_array()?;
    let mut blocks = Vec::new();
    for (index, block) in content.iter().enumerate() {
        push_shape_body_block(
            block,
            format!("{block_id}:p:{index}"),
            0,
            &mut blocks,
            nested_sequences,
            env,
            (None, background),
        );
    }
    if let Some(spacing) = blocks
        .first_mut()
        .and_then(|first| first.attrs.as_mut())
        .and_then(|attrs| attrs.spacing.as_mut())
        .filter(|spacing| spacing.before_auto == Some(true))
    {
        spacing.before = Some(0.0);
    }
    Some(blocks)
}

/// `ShapeBlock` renders paragraphs only, so nested tables and block SDTs
/// contribute their paragraphs in reading order instead of a grid.
fn push_shape_body_block(
    block: &Value,
    block_id: String,
    depth: usize,
    output: &mut Vec<ParagraphBlock>,
    nested_sequences: &mut Vec<String>,
    env: &RenderEnv,
    backgrounds: (Option<&str>, Option<&str>),
) {
    if depth > MAX_SHAPE_BODY_DEPTH {
        skip_deep_content(block, nested_sequences);
        return;
    }
    match string(block, "type").as_deref() {
        Some("table") => {
            for (row_index, row) in array(block, "rows").into_iter().flatten().enumerate() {
                for (cell_index, cell) in array(row, "cells").into_iter().flatten().enumerate() {
                    let cell_background = shape_shading(field(cell, "formatting"), env);
                    for (index, child) in array(cell, "content").into_iter().flatten().enumerate() {
                        push_shape_body_block(
                            child,
                            format!("{block_id}:r{row_index}c{cell_index}:p:{index}"),
                            depth + 1,
                            output,
                            nested_sequences,
                            env,
                            (cell_background.as_deref().or(backgrounds.0), backgrounds.1),
                        );
                    }
                }
            }
        }
        Some("blockSdt") => {
            for (index, child) in array(block, "content").into_iter().flatten().enumerate() {
                push_shape_body_block(
                    child,
                    format!("{block_id}:sdt:{index}"),
                    depth + 1,
                    output,
                    nested_sequences,
                    env,
                    backgrounds,
                );
            }
        }
        _ => {
            let mut paragraph = shape_paragraph(block, block_id, nested_sequences, env);
            // text box tables lower to plain paragraphs, so the cell fill paints behind them
            if let Some(cell_background) = backgrounds.0 {
                let attrs = paragraph.attrs.get_or_insert_with(Default::default);
                if attrs.shading.is_none() {
                    attrs.shading = Some(cell_background.to_owned());
                }
            }
            super::resolve_paragraph_auto_text_color(&mut paragraph, backgrounds.0, backgrounds.1);
            output.push(paragraph);
        }
    }
}

fn shape_paragraph(
    paragraph: &Value,
    block_id: String,
    nested_sequences: &mut Vec<String>,
    env: &RenderEnv,
) -> ParagraphBlock {
    let (mut values, paragraph_formatting) = if let Some(source) = &env.shape_styles.resolver {
        let (properties, formatting) = source.render_paragraph(paragraph);
        let values: std::collections::BTreeMap<String, yrs::Any> = crate::seed::payload(properties)
            .unwrap_or_default()
            .into_iter()
            .collect();
        (values, formatting)
    } else {
        let values = object(paragraph, "formatting")
            .into_iter()
            .flatten()
            .filter_map(|(key, value)| {
                Some((
                    key.clone(),
                    crate::seed::any_from_value(value.clone()).ok()?,
                ))
            })
            .collect();
        (values, None)
    };
    values.remove("numPr");
    let alignment =
        super::value_string(values.get("alignment")).and_then(|value| match value.as_str() {
            "both" => Some("justify".to_owned()),
            "left" | "center" | "right" => Some(value),
            _ => None,
        });
    let mut attrs = ParagraphAttrs {
        alignment,
        ..ParagraphAttrs::default()
    };
    super::lower_paragraph_spacing(&values, &mut attrs, env, false);
    super::lower_paragraph_indent(
        &values,
        &crate::list_marker::ListState::default(),
        &mut attrs,
    );
    super::lower_paragraph_tabs(&values, &mut attrs);
    if let Some(bullet) = object(paragraph, "bullet") {
        attrs.list_marker = string_in(bullet, "text");
        attrs.list_is_bullet = Some(true);
        attrs.list_marker_suffix = Some("tab".to_owned());
        attrs.list_marker_font_family = string_in(bullet, "fontFamily");
        attrs.list_marker_font_size = number_in(bullet, "size");
        attrs.list_marker_color = resolve_shape_color(bullet.get("color"), env);
    }
    if env.shape_styles.resolver.is_some() {
        let styled = super::lower_paragraph_attrs(
            &values,
            None,
            env,
            &mut crate::list_marker::ListState::default(),
            false,
        );
        attrs.shading = styled.shading;
        attrs.default_font_size = styled.default_font_size;
        attrs.default_font_family = styled.default_font_family;
    } else {
        attrs.shading = shape_shading(field(paragraph, "formatting"), env);
    }
    let defaults = if env.shape_styles.resolver.is_some() {
        super::paragraph_run_defaults(&values, super::paragraph_chain_size(env, &values), env)
    } else {
        RunFormatting::default()
    };
    let styles = ShapeRunStyles {
        env,
        paragraph: paragraph_formatting,
        defaults,
    };
    let mut runs: Vec<Run> = array(paragraph, "content")
        .into_iter()
        .flatten()
        .flat_map(|content| shape_content_runs(content, 0, nested_sequences, &styles))
        .collect();
    for (index, run) in runs.iter_mut().enumerate() {
        if let Run::Image(image) = run
            && let Some(chart) = image.inline_chart.as_mut()
        {
            chart.id = BlockId::Str(format!("{block_id}:chart:{index}"));
        }
    }
    runs.retain_mut(|run| {
        let formatting = match run {
            Run::Text(run) => &mut run.fmt,
            Run::Tab(run) => &mut run.fmt,
            Run::Field(field) => {
                if field.fmt.hidden == Some(true) && !env.show_hidden_text {
                    nested_sequences.extend(
                        field
                            .instruction
                            .as_deref()
                            .and_then(docx_layout::sequence_fields::sequence_name),
                    );
                    nested_sequences.extend(field.nested_sequences.iter().cloned());
                }
                &mut field.fmt
            }
            _ => return true,
        };
        if env.show_hidden_text {
            formatting.hidden = None;
            true
        } else {
            formatting.hidden != Some(true)
        }
    });
    let mut block = ParagraphBlock {
        sdt_groups: None,
        id: BlockId::Str(block_id),
        para_id: string(paragraph, "paraId"),
        runs,
        attrs: Some(attrs),
        pm_start: None,
        pm_end: None,
    };
    mark_label(&mut block);
    block
}

fn shape_content_runs(
    content: &Value,
    depth: usize,
    nested_sequences: &mut Vec<String>,
    styles: &ShapeRunStyles<'_>,
) -> Vec<Run> {
    if depth >= MAX_SHAPE_INLINE_DEPTH {
        skip_deep_content(content, nested_sequences);
        return Vec::new();
    }
    match string(content, "type").as_deref() {
        Some("run") => shape_document_runs(content, styles),
        Some("hyperlink") => {
            nested_sequences.extend(crate::seed::hyperlink_sequence_names(content));
            array(content, "structuredChildren")
                .or_else(|| array(content, "children"))
                .into_iter()
                .flatten()
                .flat_map(|child| shape_content_runs(child, depth + 1, nested_sequences, styles))
                .collect()
        }
        Some("insertion" | "moveTo") if rejected(content, styles.env) => Vec::new(),
        Some("inlineSdt" | "insertion" | "moveTo") => array(content, "content")
            .into_iter()
            .flatten()
            .flat_map(|child| shape_content_runs(child, depth + 1, nested_sequences, styles))
            .collect(),
        Some("complexField") => match projected_result(content, depth) {
            Some(result) => {
                nested_sequences.extend(
                    string(content, "instruction")
                        .as_deref()
                        .and_then(docx_layout::sequence_fields::sequence_name),
                );
                nested_sequences.extend(crate::seed::nested_sequence_names(content));
                let formatting = field(content, "formatting");
                result
                    .iter()
                    .flat_map(|child| match formatting {
                        // Result runs without their own formatting take the field's.
                        Some(formatting)
                            if string(child, "type").as_deref() == Some("run")
                                && field(child, "formatting").is_none() =>
                        {
                            let mut child = child.clone();
                            child["formatting"] = formatting.clone();
                            shape_content_runs(&child, depth + 1, nested_sequences, styles)
                        }
                        _ => shape_content_runs(child, depth + 1, nested_sequences, styles),
                    })
                    .collect()
            }
            None => vec![shape_field_run(content, styles)],
        },
        Some("simpleField") => vec![shape_field_run(content, styles)],
        _ => Vec::new(),
    }
}

/// Whether the decisions previewed reject the revision `content` wraps.
fn rejected(content: &Value, env: &RenderEnv) -> bool {
    field(content, "info")
        .and_then(|info| crate::session::args::json_to_any(&json!({"info": info})).ok())
        .is_some_and(|info| env.revision_decision(&info) == Some(RevisionPreview::Rejected))
}

/// Content too deep to lower still names its SEQ fields, so their sequences
/// keep cached results rather than numbering without them.
fn skip_deep_content(content: &Value, nested_sequences: &mut Vec<String>) {
    match string(content, "type").as_deref() {
        Some("complexField" | "simpleField") => nested_sequences.extend(
            string(content, "instruction")
                .as_deref()
                .and_then(docx_layout::sequence_fields::sequence_name),
        ),
        Some("hyperlink") => {
            nested_sequences.extend(crate::seed::hyperlink_sequence_names(content));
        }
        _ => {}
    }
    nested_sequences.extend(crate::seed::nested_sequence_names(content));
}

/// The result of a complex field that holds a hyperlink or a simple field,
/// which shows its parts, as body text does, so a nested PAGE still resolves.
/// A PAGE or NUMPAGES field stays a field, and a field too deep to lower a
/// hyperlink's runs shows its cached text.
fn projected_result(field_value: &Value, depth: usize) -> Option<&Vec<Value>> {
    if depth + 2 >= MAX_SHAPE_INLINE_DEPTH
        || matches!(
            string(field_value, "fieldType").as_deref(),
            Some("PAGE" | "NUMPAGES")
        )
    {
        return None;
    }
    let instruction = string(field_value, "instruction").unwrap_or_default();
    let result = object(field_value, "structuredResult")?
        .get("inline")?
        .as_array()?;
    (!crate::seed::numeric_field_instruction(&instruction)
        && result.iter().any(|child| {
            matches!(
                string(child, "type").as_deref(),
                Some("hyperlink" | "simpleField")
            )
        }))
    .then_some(result)
}

/// A field in shape text, lowered like one in body text: PAGE and NUMPAGES
/// resolve per page, and any other field shows its cached result.
fn shape_field_run(field_value: &Value, styles: &ShapeRunStyles<'_>) -> Run {
    let results = if string(field_value, "type").as_deref() == Some("simpleField") {
        array(field_value, "content")
    } else {
        array(field_value, "fieldResult")
    };
    let mut fallback = String::new();
    let mut formatting = None;
    let mut visible_result = false;
    let mut hidden_result = false;
    for run in results
        .into_iter()
        .flatten()
        .filter(|run| string(run, "type").as_deref() == Some("run"))
    {
        let run_formatting = field(run, "formatting").or_else(|| field(field_value, "formatting"));
        if !visible_result {
            formatting = formatting.or(run_formatting);
        }
        for content in array(run, "content").into_iter().flatten() {
            if string(content, "type").as_deref() == Some("text") {
                let text = string(content, "text").unwrap_or_default();
                if text.is_empty() {
                    continue;
                }
                if !styles.env.show_hidden_text
                    && styles.field_formatting(run_formatting).hidden == Some(true)
                {
                    hidden_result = true;
                    continue;
                }
                if !visible_result {
                    formatting = run_formatting;
                    visible_result = true;
                }
                fallback.push_str(&text);
            }
        }
    }
    let instruction = string(field_value, "instruction").filter(|value| !value.is_empty());
    // A field whose instruction is only digits shows nothing, as in body text.
    if instruction
        .as_deref()
        .is_some_and(crate::seed::numeric_field_instruction)
    {
        fallback.clear();
    }
    let raw_type = string(field_value, "fieldType").unwrap_or_else(|| "OTHER".to_owned());
    let field_type = match raw_type.as_str() {
        "PAGE" | "NUMPAGES" | "DATE" | "TIME" => raw_type.clone(),
        _ => "OTHER".to_owned(),
    };
    let mut fmt = styles.field_formatting(formatting.or_else(|| field(field_value, "formatting")));
    let mut nested_sequences = crate::seed::nested_sequence_names(field_value);
    if hidden_result {
        nested_sequences.extend(
            instruction
                .as_deref()
                .and_then(docx_layout::sequence_fields::sequence_name),
        );
        if !visible_result {
            fmt.hidden = Some(true);
        }
    }
    Run::Field(FieldRun {
        fmt,
        raw_type: (raw_type != field_type).then_some(raw_type),
        field_type,
        instruction,
        fallback: Some(fallback),
        locked: field_value.get("fldLock").and_then(Value::as_bool) == Some(true),
        nested_sequences,
        pm_start: None,
        pm_end: None,
    })
}

fn shape_document_runs(run: &Value, styles: &ShapeRunStyles<'_>) -> Vec<Run> {
    let env = styles.env;
    let formatting = styles.formatting(run);
    if !env.show_hidden_text && formatting.hidden == Some(true) {
        return Vec::new();
    }
    array(run, "content")
        .into_iter()
        .flatten()
        .filter_map(|content| match string(content, "type").as_deref() {
            Some("text") => string(content, "text")
                .filter(|text| !text.is_empty())
                .map(|text| {
                    let mut fmt = formatting.clone();
                    let text = super::symbol_display_run(&mut fmt, text);
                    Run::Text(TextRun {
                        text,
                        fmt,
                        pm_start: None,
                        pm_end: None,
                        inline_sdt_widget: None,
                    })
                }),
            Some("tab") => Some(Run::Tab(TabRun {
                fmt: formatting.clone(),
                pm_start: None,
                pm_end: None,
                width: None,
                leader_glyphs: None,
            })),
            Some("break") => Some(Run::LineBreak(LineBreakRun {
                is_deletion: formatting.is_deletion == Some(true),
                pm_start: None,
                pm_end: None,
            })),
            Some(kind @ ("drawing" | "opaqueDrawing")) => {
                let image_key = if kind == "drawing" {
                    "image"
                } else {
                    "preview"
                };
                let image = field(content, image_key)?;
                let values = crate::seed::payload(crate::seed::image_payload(image)).ok()?;
                Some(Run::Image(super::lower_image_values(
                    &values.into_iter().collect(),
                    &formatting,
                    env,
                )))
            }
            Some("chart") => {
                let chart = field(content, "chart")?;
                let payload = crate::seed::chart_payload(chart, &Default::default());
                let values = crate::seed::payload(payload).ok()?;
                let values = values.into_iter().collect();
                let chart = super::lower_chart_block(&values, None, env).ok()??;
                let mut image = super::lower_image_values(&values, &formatting, env);
                image.width = chart.width;
                image.height = chart.height;
                image.inline_chart = Some(Box::new(chart));
                Some(Run::Image(image))
            }
            _ => None,
        })
        .collect()
}

fn shape_shading(formatting: Option<&Value>, env: &RenderEnv) -> Option<String> {
    let shading = field(formatting?, "shading")?;
    let shading = crate::seed::any_from_value(shading.clone()).ok()?;
    super::resolve_paragraph_shading(&shading, env)
}

fn shape_run_formatting_with_shading(source: Option<&Value>, env: &RenderEnv) -> RunFormatting {
    let mut formatting = shape_run_formatting(source, env);
    super::apply_run_defaults(
        &mut formatting,
        &RunFormatting {
            language: env.doc_default_language.clone(),
            ..RunFormatting::default()
        },
    );
    if let Some(slots) = formatting.font_slots.as_mut() {
        super::resolve_font_slots(slots, env);
        formatting.font_family = slots
            .ascii
            .clone()
            .or_else(|| slots.h_ansi.clone())
            .or_else(|| slots.east_asia.clone())
            .or_else(|| slots.cs.clone())
            .filter(|family| !family.is_empty());
    }
    formatting.highlight = shape_shading(source, env);
    formatting
}

fn shape_run_formatting(source: Option<&Value>, env: &RenderEnv) -> RunFormatting {
    let Some(source) = source.and_then(object_value) else {
        return RunFormatting::default();
    };
    let mut output = Map::new();
    for key in ["bold", "italic", "strike", "hidden"] {
        if bool_in(source, key) == Some(true) {
            output.insert(key.to_owned(), Value::Bool(true));
        }
    }
    for (source_key, target_key) in [
        ("boldCs", "boldCs"),
        ("italicCs", "italicCs"),
        ("cs", "complexScript"),
    ] {
        insert_clone(&mut output, target_key, source.get(source_key));
    }
    if source.get("underline").is_some_and(js_truthy) {
        output.insert("underline".to_owned(), Value::Bool(true));
    }
    if let Some(color) = resolve_shape_color(source.get("color"), env) {
        output.insert("color".to_owned(), Value::String(color));
    }
    if let Some(size) = number_in(source, "fontSize") {
        output.insert(
            "fontSize".to_owned(),
            Value::from(super::font_size_pt(size)),
        );
    }
    if let Some(size) = number_in(source, "fontSizeCs") {
        output.insert(
            "fontSizeCs".to_owned(),
            Value::from(super::font_size_pt(size)),
        );
    }
    if let Some(fonts) = source.get("fontFamily").and_then(object_value) {
        output.insert("fontSlots".to_owned(), Value::Object(fonts.clone()));
        if let Some(family) = ["ascii", "hAnsi", "eastAsia", "cs"]
            .iter()
            .find_map(|key| fonts.get(*key).and_then(Value::as_str))
            .filter(|value| !value.is_empty())
        {
            output.insert("fontFamily".to_owned(), Value::String(family.to_owned()));
        }
    }
    insert_clone(&mut output, "language", source.get("language"));
    serde_json::to_string(&Value::Object(output))
        .ok()
        .and_then(|s| serde_json::from_str(&s).ok())
        .unwrap_or_default()
}

fn resolve_shape_color(value: Option<&Value>, env: &RenderEnv) -> Option<String> {
    let value = value?.as_object()?;
    let base = shape_base_color(value, env)?;
    let mut color = ColorValue {
        transforms: value
            .get("transforms")
            .and_then(|value| serde_json::from_value(value.clone()).ok())
            .unwrap_or_default(),
        theme_tint: string_in(value, "themeTint"),
        theme_shade: string_in(value, "themeShade"),
        luminance_modulation: number_in(value, "luminanceModulation"),
        luminance_offset: number_in(value, "luminanceOffset"),
        saturation_modulation: number_in(value, "saturationModulation"),
        ..ColorValue::default()
    };
    if ["rgb", "themeColor"].iter().all(|key| {
        value
            .get(*key)
            .and_then(Value::as_str)
            .is_some_and(|value| !value.is_empty())
    }) {
        color.theme_tint = None;
        color.theme_shade = None;
    }
    if color == ColorValue::default() {
        return Some(base);
    }
    color.rgb = Some(base.clone());
    resolve_color_value_to_hex(Some(&color)).or(Some(base))
}

fn shape_base_color(value: &Map<String, Value>, env: &RenderEnv) -> Option<String> {
    if let Some(rgb) = value
        .get("rgb")
        .and_then(Value::as_str)
        .filter(|value| !value.is_empty())
    {
        return Some(format!("#{rgb}"));
    }
    let slot = value
        .get("themeColor")
        .and_then(Value::as_str)
        .filter(|value| !value.is_empty())?;
    let color = super::theme_color(slot, env)?;
    Some(format!("#{}", color.trim_start_matches('#')))
}

/// A fill or line colour, with an `#RRGGBBAA` alpha byte when its transforms make it translucent.
fn resolve_shape_paint(value: Option<&Value>, env: &RenderEnv) -> Option<String> {
    let color = resolve_shape_color(value, env)?;
    let transforms: Vec<ColorTransform> = value
        .and_then(|value| value.get("transforms"))
        .and_then(|value| serde_json::from_value(value.clone()).ok())
        .unwrap_or_default();
    let alpha = transforms
        .iter()
        .fold(1.0_f64, |alpha, transform| match transform {
            ColorTransform::Alpha(value) => *value,
            ColorTransform::AlphaMod(value) => alpha * value,
            ColorTransform::AlphaOff(value) => alpha + value,
            _ => alpha,
        })
        .clamp(0.0, 1.0);
    if color.len() != 7 || alpha >= 1.0 {
        return Some(color);
    }
    Some(format!("{color}{:02X}", (alpha * 255.0).round() as u8))
}

fn insert_clone(output: &mut Map<String, Value>, key: &str, value: Option<&Value>) {
    if let Some(value) = value.filter(|value| !value.is_null()) {
        output.insert(key.to_owned(), value.clone());
    }
}

fn field<'a>(value: &'a Value, key: &str) -> Option<&'a Value> {
    value.as_object()?.get(key).filter(|value| !value.is_null())
}

fn object<'a>(value: &'a Value, key: &str) -> Option<&'a Map<String, Value>> {
    field(value, key)?.as_object()
}

fn object_value(value: &Value) -> Option<&Map<String, Value>> {
    value.as_object()
}

fn array<'a>(value: &'a Value, key: &str) -> Option<&'a Vec<Value>> {
    field(value, key)?.as_array()
}

fn string(value: &Value, key: &str) -> Option<String> {
    value.as_object().and_then(|value| string_in(value, key))
}

fn string_in(value: &Map<String, Value>, key: &str) -> Option<String> {
    value.get(key)?.as_str().map(str::to_owned)
}

fn number_in(value: &Map<String, Value>, key: &str) -> Option<f64> {
    value.get(key)?.as_f64().filter(|value| value.is_finite())
}

fn bool_in(value: &Map<String, Value>, key: &str) -> Option<bool> {
    value.get(key)?.as_bool()
}

fn js_truthy(value: &Value) -> bool {
    match value {
        Value::Null => false,
        Value::Bool(value) => *value,
        Value::Number(value) => value
            .as_f64()
            .is_some_and(|value| value != 0.0 && !value.is_nan()),
        Value::String(value) => !value.is_empty(),
        Value::Array(_) | Value::Object(_) => true,
    }
}

fn emu_to_pixels(value: f64) -> f64 {
    value / EMU_PER_INCH * PIXELS_PER_INCH
}

fn constrain_to_page(width: f64, height: f64, env: &RenderEnv) -> (f64, f64) {
    let Some(limit) = env.page_content_height.filter(|limit| *limit > 0.0) else {
        return (width, height);
    };
    if height <= limit {
        return (width, height);
    }
    ((width * (limit / height)).round(), limit)
}

fn polygon(points: &[(f64, f64)]) -> Vec<Command> {
    let Some((first, rest)) = points.split_first() else {
        return Vec::new();
    };
    let mut output = vec![Command::Move {
        x: first.0,
        y: first.1,
    }];
    output.extend(rest.iter().map(|point| Command::Line {
        x: point.0,
        y: point.1,
    }));
    output.push(Command::Close);
    output
}

fn regular_polygon(sides: usize) -> Vec<Command> {
    let points: Vec<_> = (0..sides)
        .map(|index| {
            let angle = -PI / 2.0 + index as f64 * PI * 2.0 / sides as f64;
            (0.5 + fmath::cos(angle) * 0.5, 0.5 + fmath::sin(angle) * 0.5)
        })
        .collect();
    polygon(&points)
}

fn star(points: usize) -> Vec<Command> {
    let vertices: Vec<_> = (0..points * 2)
        .map(|index| {
            let angle = -PI / 2.0 + index as f64 * PI / points as f64;
            let radius = if index % 2 == 0 { 0.5 } else { 0.225 };
            (
                0.5 + fmath::cos(angle) * radius,
                0.5 + fmath::sin(angle) * radius,
            )
        })
        .collect();
    polygon(&vertices)
}

fn arrow(direction: &str) -> Vec<Command> {
    let mut right = polygon(&[
        (0.0, 0.25),
        (0.5, 0.25),
        (0.5, 0.0),
        (1.0, 0.5),
        (0.5, 1.0),
        (0.5, 0.75),
        (0.0, 0.75),
    ]);
    for command in &mut right {
        let (Command::Move { x, y } | Command::Line { x, y }) = command else {
            continue;
        };
        (*x, *y) = match direction {
            "left" => (1.0 - *x, *y),
            "up" => (*y, 1.0 - *x),
            "down" => (*y, *x),
            _ => (*x, *y),
        };
    }
    right
}

fn curved_connector(segments: usize) -> Vec<Command> {
    let mut output = vec![Command::Move { x: 0.0, y: 0.0 }];
    for index in 0..segments - 1 {
        let start = index as f64 / (segments - 1) as f64;
        let end = (index + 1) as f64 / (segments - 1) as f64;
        let middle = start + (end - start) * 0.5;
        output.push(Command::Cubic {
            cp1x: middle,
            cp1y: start,
            cp2x: middle,
            cp2y: end,
            x: end,
            y: end,
        });
    }
    output
}

pub(super) fn legacy_preset(shape_type: &str) -> Option<Vec<ShapePathCommand>> {
    generated_path(preset_geometry(shape_type)?, |n| match n {
        0.0 => Some(0.into()),
        1.0 => Some(1.into()),
        _ => serde_json::Number::from_f64(n),
    })
}

fn generated_path(
    path: Vec<Command>,
    number: fn(f64) -> Option<serde_json::Number>,
) -> Option<Vec<ShapePathCommand>> {
    path.into_iter()
        .map(|command| {
            Some(match command {
                Command::Move { x, y } => ShapePathCommand::Move {
                    x: number(x)?,
                    y: number(y)?,
                },
                Command::Line { x, y } => ShapePathCommand::Line {
                    x: number(x)?,
                    y: number(y)?,
                },
                Command::Quad { cpx, cpy, x, y } => ShapePathCommand::Quad {
                    cpx: number(cpx)?,
                    cpy: number(cpy)?,
                    x: number(x)?,
                    y: number(y)?,
                },
                Command::Cubic {
                    cp1x,
                    cp1y,
                    cp2x,
                    cp2y,
                    x,
                    y,
                } => ShapePathCommand::Cubic {
                    cp1x: number(cp1x)?,
                    cp1y: number(cp1y)?,
                    cp2x: number(cp2x)?,
                    cp2y: number(cp2y)?,
                    x: number(x)?,
                    y: number(y)?,
                },
                Command::Close => ShapePathCommand::Close,
            })
        })
        .collect()
}

fn preset_geometry(shape_type: &str) -> Option<Vec<Command>> {
    Some(match shape_type {
        "rect"
        | "flowChartProcess"
        | "flowChartAlternateProcess"
        | "flowChartPredefinedProcess"
        | "flowChartInternalStorage"
        | "flowChartPreparation"
        | "flowChartMagneticTape"
        | "flowChartMagneticDisk"
        | "flowChartMagneticDrum"
        | "flowChartDisplay"
        | "textBox" => polygon(&[(0.0, 0.0), (1.0, 0.0), (1.0, 1.0), (0.0, 1.0)]),
        "roundRect" | "flowChartTerminator" => {
            let radius = 1.0 / 6.0;
            vec![
                Command::Move { x: radius, y: 0.0 },
                Command::Line {
                    x: 1.0 - radius,
                    y: 0.0,
                },
                Command::Quad {
                    cpx: 1.0,
                    cpy: 0.0,
                    x: 1.0,
                    y: radius,
                },
                Command::Line {
                    x: 1.0,
                    y: 1.0 - radius,
                },
                Command::Quad {
                    cpx: 1.0,
                    cpy: 1.0,
                    x: 1.0 - radius,
                    y: 1.0,
                },
                Command::Line { x: radius, y: 1.0 },
                Command::Quad {
                    cpx: 0.0,
                    cpy: 1.0,
                    x: 0.0,
                    y: 1.0 - radius,
                },
                Command::Line { x: 0.0, y: radius },
                Command::Quad {
                    cpx: 0.0,
                    cpy: 0.0,
                    x: radius,
                    y: 0.0,
                },
                Command::Close,
            ]
        }
        "ellipse" | "flowChartConnector" => {
            let kappa = 0.552_284_749_830_793_6 / 2.0;
            vec![
                Command::Move { x: 1.0, y: 0.5 },
                Command::Cubic {
                    cp1x: 1.0,
                    cp1y: 0.5 + kappa,
                    cp2x: 0.5 + kappa,
                    cp2y: 1.0,
                    x: 0.5,
                    y: 1.0,
                },
                Command::Cubic {
                    cp1x: 0.5 - kappa,
                    cp1y: 1.0,
                    cp2x: 0.0,
                    cp2y: 0.5 + kappa,
                    x: 0.0,
                    y: 0.5,
                },
                Command::Cubic {
                    cp1x: 0.0,
                    cp1y: 0.5 - kappa,
                    cp2x: 0.5 - kappa,
                    cp2y: 0.0,
                    x: 0.5,
                    y: 0.0,
                },
                Command::Cubic {
                    cp1x: 0.5 + kappa,
                    cp1y: 0.0,
                    cp2x: 1.0,
                    cp2y: 0.5 - kappa,
                    x: 1.0,
                    y: 0.5,
                },
                Command::Close,
            ]
        }
        "line" | "straightConnector1" => vec![
            Command::Move { x: 0.0, y: 0.0 },
            Command::Line { x: 1.0, y: 1.0 },
        ],
        "triangle" | "isosTriangle" => polygon(&[(0.5, 0.0), (1.0, 1.0), (0.0, 1.0)]),
        "rtTriangle" => polygon(&[(0.0, 0.0), (1.0, 1.0), (0.0, 1.0)]),
        "diamond" | "flowChartDecision" => {
            polygon(&[(0.5, 0.0), (1.0, 0.5), (0.5, 1.0), (0.0, 0.5)])
        }
        "parallelogram" | "flowChartInputOutput" | "flowChartManualInput" => {
            polygon(&[(0.25, 0.0), (1.0, 0.0), (0.75, 1.0), (0.0, 1.0)])
        }
        "trapezoid" => polygon(&[(0.2, 0.0), (0.8, 0.0), (1.0, 1.0), (0.0, 1.0)]),
        "pentagon" | "flowChartOffpageConnector" => regular_polygon(5),
        "hexagon" => regular_polygon(6),
        "heptagon" => regular_polygon(7),
        "octagon" => regular_polygon(8),
        "decagon" => regular_polygon(10),
        "dodecagon" => regular_polygon(12),
        "star4" => star(4),
        "star5" => star(5),
        "star6" => star(6),
        "star7" => star(7),
        "star8" => star(8),
        "star10" => star(10),
        "star12" => star(12),
        "star16" => star(16),
        "star24" => star(24),
        "star32" => star(32),
        "curvedConnector3" => curved_connector(3),
        "curvedConnector4" => curved_connector(4),
        "curvedConnector5" => curved_connector(5),
        "rightArrow" => arrow("right"),
        "leftArrow" => arrow("left"),
        "upArrow" => arrow("up"),
        "downArrow" => arrow("down"),
        "leftRightArrow" => polygon(&[
            (0.0, 0.5),
            (0.25, 0.0),
            (0.25, 0.25),
            (0.75, 0.25),
            (0.75, 0.0),
            (1.0, 0.5),
            (0.75, 1.0),
            (0.75, 0.75),
            (0.25, 0.75),
            (0.25, 1.0),
        ]),
        "upDownArrow" => polygon(&[
            (0.5, 0.0),
            (1.0, 0.25),
            (0.75, 0.25),
            (0.75, 0.75),
            (1.0, 0.75),
            (0.5, 1.0),
            (0.0, 0.75),
            (0.25, 0.75),
            (0.25, 0.25),
            (0.0, 0.25),
        ]),
        "chevron" => polygon(&[
            (0.0, 0.0),
            (0.65, 0.0),
            (1.0, 0.5),
            (0.65, 1.0),
            (0.0, 1.0),
            (0.35, 0.5),
        ]),
        "homePlate" => polygon(&[(0.0, 0.0), (0.75, 0.0), (1.0, 0.5), (0.75, 1.0), (0.0, 1.0)]),
        _ => return None,
    })
}

fn shared_preset_geometry(shape_type: &str, shape: &Value) -> Option<Vec<Command>> {
    let size = object(shape, "size");
    let width = size
        .and_then(|value| number_in(value, "width"))
        .unwrap_or(0.0);
    let height = size
        .and_then(|value| number_in(value, "height"))
        .unwrap_or(0.0);
    let aspect = if width.is_finite() && height.is_finite() && width > 0.0 && height > 0.0 {
        width / height
    } else {
        1.0
    };
    docx_parse::drawingml::preset_outline(shape_type, &HashMap::new(), aspect)
        .filter(|path| !path.is_empty())
}

#[cfg(test)]
#[path = "textbox_pictures_tests.rs"]
mod textbox_pictures_tests;

#[cfg(test)]
#[path = "textbox_charts_tests.rs"]
mod textbox_charts_tests;

#[cfg(test)]
#[path = "textbox_language_tests.rs"]
mod textbox_language_tests;

#[cfg(test)]
#[path = "textbox_style_tests.rs"]
mod textbox_style_tests;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_shape_run_keeps_its_own_language_and_fills_the_slots_it_leaves_unset() {
        let env = RenderEnv {
            doc_default_language: Some(docx_layout::types::RunLanguageSlots {
                latin: Some("en-US".to_owned()),
                east_asia: Some("ja-JP".to_owned()),
                bidi: None,
            }),
            ..RenderEnv::default()
        };
        let language = |source: Value| {
            let formatting = shape_run_formatting_with_shading(Some(&source), &env);
            let language = formatting.language.unwrap();
            (language.latin, language.east_asia)
        };
        let owned = |tag: &str| Some(tag.to_owned());
        assert_eq!(
            language(json!({"language": {"latin": "fr-FR", "eastAsia": "zh-TW"}})),
            (owned("fr-FR"), owned("zh-TW"))
        );
        assert_eq!(
            language(json!({"language": {"latin": "fr-FR"}})),
            (owned("fr-FR"), owned("ja-JP"))
        );
        assert_eq!(language(json!({})), (owned("en-US"), owned("ja-JP")));
    }

    #[test]
    fn shape_colors_resolve_ordered_drawingml_transforms() {
        for (color, expected) in [
            (
                json!({"rgb":"204060","transforms":[{"kind":"shade","value":0.5}]}),
                "#142C44",
            ),
            (
                json!({"themeColor":"accent4","transforms":[{"kind":"tint","value":0.4}]}),
                "#FFE8CB",
            ),
            (
                json!({"rgb":"4472C4","transforms":[{"kind":"tint","value":0.5},{"kind":"lumMod","value":0.5}]}),
                "#3F5493",
            ),
            (
                json!({"rgb":"4472C4","transforms":[{"kind":"lumMod","value":0.5},{"kind":"tint","value":0.5}]}),
                "#BDBFC6",
            ),
        ] {
            assert_eq!(
                resolve_shape_color(Some(&color), &RenderEnv::default()).as_deref(),
                Some(expected)
            );
        }
    }

    #[test]
    fn shape_color_modifiers_follow_shared_hsl_and_tint_rules() {
        for (color, expected) in [
            (
                json!({"themeColor":"accent4","luminanceModulation":0.4,"luminanceOffset":0.6}),
                "#FFE699",
            ),
            (
                json!({"rgb":"4472C4","luminanceModulation":0.6,"luminanceOffset":0.4}),
                "#8FAADC",
            ),
            (
                json!({"rgb":"4472C4","luminanceModulation":0.75}),
                "#2F5597",
            ),
            (
                json!({"rgb":"4472C4","saturationModulation":0.0}),
                "#848484",
            ),
            (json!({"rgb":"204060","themeShade":"80"}), "#102030"),
            (json!({"rgb":"204060","themeTint":"80"}), "#8F9FAF"),
            (
                json!({"rgb":"FFC000","luminanceModulation":0.0,"luminanceOffset":0.0}),
                "#000000",
            ),
            (
                json!({"rgb":"FFC000","luminanceModulation":2.0,"luminanceOffset":0.6}),
                "#FFFFFF",
            ),
            (
                json!({"rgb":"FFC000","luminanceModulation":-1.0}),
                "#FFC000",
            ),
        ] {
            assert_eq!(
                resolve_shape_color(Some(&color), &RenderEnv::default()).as_deref(),
                Some(expected)
            );
        }
    }

    #[test]
    fn shape_color_modifiers_preserve_existing_base_color_selection() {
        for (slot, expected) in [
            ("tx1", "#000000"),
            ("dark1", "#000000"),
            ("bg1", "#FFFFFF"),
            ("light1", "#FFFFFF"),
            ("tx2", "#44546A"),
            ("bg2", "#E7E6E6"),
            ("hyperlink", "#0563C1"),
            ("followedhyperlink", "#954F72"),
            ("AcCeNt4", "#FFC000"),
        ] {
            let color = json!({"themeColor":slot,"luminanceModulation":1.0});
            assert_eq!(
                resolve_shape_color(Some(&color), &RenderEnv::default()).as_deref(),
                Some(expected)
            );
        }
        for (color, expected) in [
            (json!({"themeColor":"unknown","luminanceOffset":0.6}), None),
            (
                json!({"rgb":"aabbcc","themeColor":"accent4"}),
                Some("#aabbcc"),
            ),
            (
                json!({"rgb":"FF0000","themeColor":"accent4","luminanceModulation":0.5}),
                Some("#800000"),
            ),
            (
                json!({"rgb":"aabbcc","luminanceModulation":"invalid"}),
                Some("#aabbcc"),
            ),
            (json!({"rgb":"aabbcc","alpha":0.5}), Some("#aabbcc")),
        ] {
            assert_eq!(
                resolve_shape_color(Some(&color), &RenderEnv::default()).as_deref(),
                expected
            );
        }
    }

    #[test]
    fn shape_theme_colors_follow_the_document_theme_and_fall_back_to_office() {
        let shape = |properties: &str, style: &str| {
            format!(
                r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Shape"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{properties}</wps:spPr><wps:style>{style}</wps:style><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
            )
        };
        let body = [
            shape(
                r#"<a:ln><a:round/></a:ln>"#,
                r#"<a:lnRef idx="2"><a:schemeClr val="accent2"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent2"/></a:effectRef><a:fontRef idx="minor"/>"#,
            ),
            shape(
                r#"<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill><a:ln w="12700"><a:solidFill><a:schemeClr val="bg2"/></a:solidFill></a:ln>"#,
                r#"<a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"/>"#,
            ),
        ]
        .concat();
        let doc = crate::EditingDoc::new(4401);
        crate::seed_from_docx(&doc, &crate::seed::fixture::Package::new(&body).bytes()).unwrap();
        let colors = |env: &RenderEnv| {
            super::super::yrs_doc_to_layout_blocks(&doc, "body", env)
                .unwrap()
                .into_iter()
                .flat_map(|block| match block {
                    docx_layout::types::LayoutBlock::Paragraph(paragraph) => paragraph.runs,
                    _ => Vec::new(),
                })
                .filter_map(|run| match run {
                    Run::Image(image) => image.inline_shape.map(|shape| *shape),
                    _ => None,
                })
                .map(|shape| {
                    let fill = shape.fill.unwrap().color.unwrap();
                    let stroke = shape.stroke.unwrap().color.unwrap();
                    (fill, stroke)
                })
                .collect::<Vec<_>>()
        };
        let owned = |fill: &str, stroke: &str| (fill.to_owned(), stroke.to_owned());
        let office_2007 = RenderEnv {
            theme_colors: [
                ("accent1", "4F81BD"),
                ("accent2", "C0504D"),
                ("lt2", "EEECE1"),
            ]
            .map(|(slot, hex)| (slot.to_owned(), hex.to_owned()))
            .into(),
            ..RenderEnv::default()
        };
        assert_eq!(
            colors(&office_2007),
            [owned("#C0504D", "#8C3836"), owned("#376092", "#EEECE1")]
        );
        assert_eq!(
            colors(&RenderEnv::default()),
            [owned("#ED7D31", "#AE5A21"), owned("#2F5597", "#E7E6E6")]
        );
    }

    #[test]
    fn shape_color_cached_theme_rgb_keeps_its_resolved_tint_and_shade() {
        for (color, expected) in [
            (
                json!({"rgb":"833C0B","themeColor":"accent2","themeShade":"80"}),
                "#833C0B",
            ),
            (
                json!({"rgb":"B4C7E7","themeColor":"accent1","themeTint":"66"}),
                "#B4C7E7",
            ),
            (json!({"rgb":"833C0B","themeShade":"80"}), "#421E06"),
            (json!({"themeColor":"accent2","themeShade":"80"}), "#773F19"),
            (
                json!({"rgb":"833C0B","themeColor":"accent2","themeShade":"80","luminanceModulation":0.0,"luminanceOffset":1.0}),
                "#FFFFFF",
            ),
        ] {
            assert_eq!(
                resolve_shape_color(Some(&color), &RenderEnv::default()).as_deref(),
                Some(expected)
            );
        }
    }

    #[test]
    fn a_field_result_with_a_nested_field_shows_its_parts_unless_too_deep() {
        let page = json!({"type": "simpleField", "fieldType": "PAGE", "instruction": " PAGE ",
            "content": [{"type": "run", "content": [{"type": "text", "text": "9"}]}]});
        let text = json!({"type": "run", "content": [{"type": "text", "text": "p"}]});
        let reference = json!({"type": "complexField", "fieldType": "REF", "instruction": "REF top",
            "formatting": {"bold": true}, "fieldResult": [text],
            "structuredResult": {"inline": [text, page]}});
        let runs = |content: &Value| {
            let shape = json!({"shapeType": "rect",
                "textBody": {"content": [{"type": "paragraph", "content": [content]}]}});
            let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
            block.inner_text.unwrap().remove(0).runs
        };
        let projected = runs(&reference);
        assert!(
            matches!(&projected[..], [Run::Text(text), Run::Field(page)]
                if text.text == "p" && text.fmt.bold == Some(true) && page.field_type == "PAGE"),
            "{projected:?}"
        );
        let link = json!({"type": "hyperlink", "children": [text]});
        let page_field = json!({"type": "complexField", "fieldType": "PAGE", "instruction": "PAGE",
            "fieldResult": [text], "structuredResult": {"inline": [link]}});
        let page_runs = runs(&page_field);
        assert!(
            matches!(&page_runs[..], [Run::Field(field)] if field.field_type == "PAGE"),
            "{page_runs:?}"
        );
        let nested = (0..MAX_SHAPE_INLINE_DEPTH - 2).fold(
            reference,
            |inner, _| json!({"type": "inlineSdt", "content": [inner]}),
        );
        let deep = runs(&nested);
        assert!(
            matches!(&deep[..], [Run::Field(field)] if field.fallback.as_deref() == Some("p")),
            "{deep:?}"
        );
    }

    #[test]
    fn shape_text_shows_a_tracked_insertion_until_its_rejection_is_previewed() {
        let run = json!({"type": "run", "content": [{"type": "text", "text": "new"}]});
        let shown = |kind: &str, env: &RenderEnv| {
            let info = json!({"id": 5, "info": {"id": 7}});
            let revision = json!({"type": kind, "info": info, "content": [run]});
            let shape = json!({"shapeType": "rect",
                "textBody": {"content": [{"type": "paragraph", "content": [revision]}]}});
            let shape = lower_shape_json(&shape, 1, env).unwrap();
            shape.inner_text.unwrap()[0].runs.len()
        };
        let rejected = RenderEnv::default().with_revision_preview("5", RevisionPreview::Rejected);
        for kind in ["insertion", "moveTo"] {
            assert_eq!(shown(kind, &RenderEnv::default()), 1);
            assert_eq!(shown(kind, &rejected), 0);
        }
        assert_eq!(shown("deletion", &RenderEnv::default()), 0);
    }

    #[test]
    fn a_projected_shape_field_keeps_nested_sequences_opaque() {
        use docx_layout::sequence_fields::number_sequence_fields;
        use docx_layout::types::LayoutBlock;

        let text = json!({"type": "run", "content": [{"type": "text", "text": "1"}]});
        let sequence = json!({"type": "complexField", "fieldType": "SEQ",
            "instruction": "SEQ Figure", "fieldCode": [], "fieldResult": [text]});
        let link = json!({"type": "hyperlink", "anchor": "top", "children": [text]});
        let page = json!({"type": "simpleField", "fieldType": "PAGE",
            "instruction": "PAGE", "content": [text]});
        let env = RenderEnv::default();
        let styles = ShapeRunStyles {
            env: &env,
            paragraph: None,
            defaults: RunFormatting::default(),
        };
        let text_runs = shape_document_runs(&text, &styles);
        let mut text_and_page = text_runs.clone();
        text_and_page.push(shape_field_run(&page, &styles));
        for (result, expected) in [
            (json!([link]), text_runs),
            (json!([link, page]), text_and_page),
        ] {
            let quote = json!({"type": "complexField", "fieldType": "QUOTE",
                "instruction": "QUOTE \"{ SEQ Figure }\"", "fieldCode": [], "fieldResult": [text],
                "structuredCode": {"inline": [sequence]}, "structuredResult": {"inline": result}});
            let shape = json!({"shapeType": "rect",
                "textBody": {"content": [{"type": "paragraph", "content": [quote]}]}});
            let shape = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
            assert_eq!(shape.nested_sequences, ["figure"]);
            let projected = shape.inner_text.as_ref().unwrap()[0].runs.clone();
            assert_eq!(projected, expected);
            let body = json!({"type": "paragraph", "content": [{"type": "complexField",
                "fieldType": "SEQ", "instruction": "SEQ Figure", "fieldCode": [],
                "fieldResult": [{"type": "run", "content": [{"type": "text", "text": "2"}]}]}]});
            let mut blocks = vec![
                LayoutBlock::Shape(shape),
                LayoutBlock::Paragraph(shape_paragraph(
                    &body,
                    "body:p:0".to_owned(),
                    &mut Vec::new(),
                    &RenderEnv::default(),
                )),
            ];
            number_sequence_fields(&mut blocks);
            let LayoutBlock::Shape(shape) = &blocks[0] else {
                panic!("missing shape")
            };
            assert_eq!(shape.inner_text.as_ref().unwrap()[0].runs, projected);
            let LayoutBlock::Paragraph(body) = &blocks[1] else {
                panic!("missing body paragraph")
            };
            assert!(
                matches!(&body.runs[..], [Run::Field(field)] if field.fallback.as_deref() == Some("2"))
            );
        }
    }

    #[test]
    fn projected_shape_sequences_keep_first_seen_order_across_body_blocks() {
        let projected = |name: &str| {
            json!({"type": "complexField", "fieldType": "QUOTE", "instruction": "QUOTE cached",
                "structuredCode": {"inline": [{"type": "simpleField",
                    "instruction": format!("SEQ {name}")}]},
                "structuredResult": {"inline": [{"type": "hyperlink", "children": []}]}})
        };
        let shape = json!({"shapeType": "rect", "textBody": {"content": [
            {"type": "paragraph", "content": [projected("Table")]},
            {"type": "blockSdt", "content": [{"type": "table", "rows": [{"cells": [
                {"content": [{"type": "paragraph", "content": [{"type": "inlineSdt",
                    "content": [{"type": "hyperlink",
                        "children": [projected("Figure"), projected("TABLE")]}]}]}]}
            ]}]}]},
            {"type": "paragraph", "content": [projected("Other")]}
        ]}});
        let shape = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        assert_eq!(shape.nested_sequences, ["table", "figure", "other"]);
        let paragraphs = shape.inner_text.unwrap();
        assert_eq!(paragraphs.len(), 3);
        assert!(paragraphs.iter().all(|paragraph| paragraph.runs.is_empty()));
    }

    #[test]
    fn translucent_paint_effects_and_shared_presets_lower_for_the_painters() {
        let translucent = |rgb: &str, alpha: f64| json!({"rgb": rgb, "transforms": [{"kind": "alpha", "value": alpha}]});
        let shape = json!({
            "shapeType": "round1Rect",
            "size": {"width": 1905000, "height": 952500},
            "fill": {"type": "solid", "color": translucent("44546A", 0.5)},
            "outline": {"color": translucent("FFFFFF", 1.0), "width": 12700,
                "headEnd": {"type": "none"}, "tailEnd": {"type": "triangle", "width": "sm"}},
            "effects": [{"kind": "outerShadow", "blurRadius": 38100, "distance": 19050,
                "direction": 90.0, "color": translucent("000000", 0.35)}]
        });
        let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        assert_eq!(json!(block.fill.unwrap())["color"], "#44546A80");
        let stroke = json!(block.stroke.unwrap());
        assert_eq!(stroke["color"], "#FFFFFF");
        assert_eq!(stroke.get("headEnd"), None);
        assert_eq!(
            stroke["tailEnd"],
            json!({"type": "triangle", "width": "sm"})
        );
        assert_eq!(
            json!(block.effects.unwrap()[0]),
            json!({"kind": "outerShadow", "blurRadius": 4.0, "distance": 2.0,
                "direction": 90.0, "color": "#00000059"})
        );
        assert!(block.geometry_path.len() > 5);
        let manual = json!({"shapeType": "flowChartManualOperation"});
        let block = lower_shape_json(&manual, 1, &RenderEnv::default()).unwrap();
        assert_eq!(
            json!(block.geometry_path[2]),
            json!({"type": "line", "x": 0.8, "y": 1.0})
        );
    }

    #[test]
    fn drawing_bullets_lower_to_list_markers() {
        let shape = json!({"shapeType": "rect", "textBody": {"content": [{
            "type": "paragraph",
            "formatting": {"indentLeft": 360, "indentFirstLine": 360, "hangingIndent": true},
            "bullet": {"text": "•", "size": 22.0, "fontFamily": "Arial", "color": {"rgb": "FF0000"}},
            "content": [{"type": "run", "content": [{"type": "text", "text": "one"}]}]
        }]}});
        let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        let paragraph = &block.inner_text.unwrap()[0];
        let attrs = paragraph.attrs.as_ref().unwrap();
        assert_eq!(attrs.list_marker.as_deref(), Some("•"));
        assert_eq!(attrs.list_marker_suffix.as_deref(), Some("tab"));
        assert_eq!(attrs.list_marker_font_family.as_deref(), Some("Arial"));
        assert_eq!(attrs.list_marker_font_size, Some(22.0));
        assert_eq!(attrs.list_marker_color.as_deref(), Some("#FF0000"));
        assert_eq!(paragraph.runs.len(), 1);
    }

    #[test]
    fn textbox_suppresses_only_first_paragraph_auto_before_spacing() {
        let paragraph = json!({
            "type": "paragraph",
            "formatting": {"beforeAutospacing": true, "spaceBefore": 180},
            "content": [{"type": "run", "content": [{"type": "text", "text": "Text"}]}]
        });
        let mut shape = json!({
            "shapeType": "textBox",
            "size": {"width": 914400, "height": 457200},
            "textBody": {"content": [paragraph.clone(), paragraph]}
        });
        let env = RenderEnv::default();
        let before = |shape: &Value| {
            lower_shape_json(shape, 1, &env)
                .unwrap()
                .inner_text
                .unwrap()
                .into_iter()
                .map(|paragraph| paragraph.attrs.unwrap().spacing.unwrap().before.unwrap())
                .collect::<Vec<_>>()
        };
        let auto_before = super::super::twips_to_pixels(280.0);
        assert_eq!(before(&shape), [0.0, auto_before]);

        shape["textBody"]["content"][0]["formatting"] = json!({"spaceBefore": 180});
        assert_eq!(before(&shape), [12.0, auto_before]);
    }

    #[test]
    fn shape_wrap_distances_lower_from_emu_to_pixels() {
        let shape = json!({"shapeType":"rect","wrap":{"type":"square","distT":45720,"distB":0,"distL":114300,"distR":114300}});
        let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        let distances = block.wrap_distances.unwrap();
        assert!((distances.top - 4.8).abs() < 1e-10);
        assert_eq!(
            (distances.bottom, distances.left, distances.right),
            (0.0, 12.0, 12.0)
        );
    }

    #[test]
    fn lowers_anchor_offsets_alignment_and_metadata() {
        let shape = json!({
            "type": "shape", "shapeType": "rect",
            "size": {"width": 914400, "height": 457200},
            "position": {
                "useSimplePos": true, "simplePos": {"x": 952500, "y": -95250},
                "horizontal": {"relativeTo": "margin", "alignment": "right"},
                "vertical": {"relativeTo": "page", "posOffset": 190500},
                "relativeHeight": 251658240.0, "behindDoc": true
            },
            "wrap": {"type": "none"}, "title": "Header", "description": "Decoration"
        });
        let block = lower_shape_json(&shape, 7, &RenderEnv::default()).unwrap();
        let position = block.position.unwrap();
        let point = position.simple_pos.unwrap();
        assert_eq!((point.x, point.y), (Some(100.0), Some(-10.0)));
        assert_eq!(position.horizontal.unwrap().align.as_deref(), Some("right"));
        assert_eq!(position.vertical.unwrap().pos_offset, Some(20.0));
        assert_eq!(block.relative_height, Some(251658240));
        assert_eq!(block.behind_doc, Some(true));
        assert_eq!(block.wrap_type.as_deref(), Some("none"));
        assert_eq!(block.title.as_deref(), Some("Header"));
    }

    #[test]
    fn lowers_shape_paint_text_children_and_geometry_without_layout_json() {
        let shape = json!({
            "type": "shape",
            "shapeType": "chevron",
            "size": {"width": 914400, "height": 457200},
            "offset": {"x": 91440, "y": 182880},
            "fillPaint": {
                "kind": "picture",
                "picture": {"rId": "rId5", "src": "data:image/png;base64,AA=="},
                "fillMode": "tile",
                "pictureOpacity": 0.5
            },
            "outline": {"color": {"themeColor": "accent2"}, "width": 9525, "style": "dash"},
            "transform": {"rotation": 12, "flipH": true},
            "textBody": {"content": [{
                "paraId": "p1",
                "formatting": {"alignment": "both"},
                "content": [{
                    "type": "run",
                    "formatting": {"bold": true, "fontSize": 24, "color": {"rgb": "112233"}},
                    "content": [{"type": "text", "text": "Shape"}, {"type": "tab"}]
                }]
            }]},
            "children": [{"type": "shape", "shapeType": "ellipse", "size": {"width": 91440, "height": 91440}}],
            "scene": {"version": 1},
            "effects": [{"kind": "glow"}],
            "textBodyProperties": {"anchor": "middle"}
        });

        let block = lower_shape_json(&shape, 7, &RenderEnv::default()).unwrap();

        assert_eq!(block.shape_type, "chevron");
        assert_eq!((block.width, block.height), (96.0, 48.0));
        assert!((block.x.unwrap() - 9.6).abs() < 1e-10);
        assert!((block.y.unwrap() - 19.2).abs() < 1e-10);
        assert_eq!(block.children.len(), 1);
        assert_eq!(
            block.inner_text.as_ref().unwrap()[0]
                .attrs
                .as_ref()
                .unwrap()
                .alignment
                .as_deref(),
            Some("justify")
        );
        assert_eq!(block.inner_text.as_ref().unwrap()[0].runs.len(), 2);
        assert_eq!(json!(block.fill.as_ref().unwrap())["pictureRelId"], "rId5");
        assert_eq!(json!(block.stroke.as_ref().unwrap())["color"], "#ED7D31");
        assert_eq!(json!(block.transform.as_ref().unwrap())["flipH"], true);
        assert_eq!(json!(block.scene.as_ref().unwrap())["version"], 1);
        assert_eq!(block.pm_start, Some(7.0));
    }

    /// Word writes the insets in EMU on every text box; layout reads them next
    /// to pixel widths, so a raw inset pushed the text a thousand inches off the
    /// page.
    #[test]
    fn shape_text_in_content_controls_keeps_formatting_and_body_insets() {
        let shape = json!({
            "shapeType":"rect", "size":{"width":914400,"height":457200},
            "textBody":{"margins":{"left":91440,"top":45720},"content":[{
                "type":"paragraph", "content":[{"type":"inlineSdt","content":[{
                    "type":"run", "formatting":{"fontSize":48,"color":{"rgb":"FF0000"}},
                    "content":[{"type":"text","text":"Cover title"}]
                }]}]
            }]}
        });
        let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        let Run::Text(run) = &block.inner_text.as_ref().unwrap()[0].runs[0] else {
            panic!()
        };
        assert_eq!(run.text, "Cover title");
        assert_eq!(run.fmt.font_size, Some(24.0));
        assert_eq!(run.fmt.color.as_deref(), Some("#FF0000"));
        assert!(
            (json!(block.text_body_properties.unwrap())["margins"]["left"]
                .as_f64()
                .unwrap()
                - 9.6)
                .abs()
                < 1e-10
        );
    }

    #[test]
    fn zero_extent_connectors_keep_their_authored_axis() {
        for (width, height) in [(0, 914400), (914400, 0)] {
            let shape = json!({"shapeType":"line","size":{"width":width,"height":height}});
            let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
            assert_eq!(
                (block.width, block.height),
                (emu_to_pixels(width as f64), emu_to_pixels(height as f64))
            );
        }
    }

    #[test]
    fn lowers_text_body_insets_from_emu_to_pixels() {
        let shape = json!({
            "type": "shape",
            "shapeType": "textBox",
            "size": {"width": 914400, "height": 457200},
            "textBodyProperties": {
                "anchor": "top",
                "margins": {"left": 91440, "right": 91440, "top": 45720, "bottom": 45720}
            },
            "textBody": {"content": []}
        });

        let block = lower_shape_json(&shape, 3, &RenderEnv::default()).unwrap();
        let margins = &json!(block.text_body_properties.unwrap())["margins"];

        assert_eq!(margins["left"], json!(emu_to_pixels(91440.0)));
        assert_eq!(margins["top"], json!(emu_to_pixels(45720.0)));
        assert!(margins["left"].as_f64().unwrap() < 10.0);
    }

    #[test]
    fn lowers_a_table_in_the_text_body_to_its_cell_paragraphs() {
        let shape = json!({
            "type": "shape",
            "shapeType": "textBox",
            "size": {"width": 914400, "height": 457200},
            "textBody": {"content": [{
                "type": "table",
                "rows": [{
                    "type": "tableRow",
                    "cells": [{
                        "type": "tableCell",
                        "content": [{
                            "type": "paragraph",
                            "content": [{
                                "type": "run",
                                "content": [{"type": "text", "text": "TABLE-CELL"}]
                            }]
                        }]
                    }]
                }]
            }]}
        });

        let block = lower_shape_json(&shape, 3, &RenderEnv::default()).unwrap();
        let inner = block.inner_text.as_ref().unwrap();

        assert_eq!(inner.len(), 1);
        assert_eq!(inner[0].runs.len(), 1);
        assert_eq!(
            serde_json::to_value(&inner[0].runs[0]).unwrap()["text"],
            "TABLE-CELL"
        );
    }

    #[test]
    fn rejects_unknown_preset_without_authored_geometry() {
        assert!(
            lower_shape_json(
                &json!({"shapeType": "unsupported", "size": {"width": 1, "height": 1}}),
                0,
                &RenderEnv::default()
            )
            .is_none()
        );
    }

    #[test]
    fn unknown_preset_requires_an_object_anchor_for_fallback() {
        for position in [
            Value::Null,
            json!(true),
            json!(1),
            json!("anchor"),
            json!([]),
        ] {
            let shape = json!({"shapeType": "unknown", "position": position});
            assert!(lower_shape_json(&shape, 527, &RenderEnv::default()).is_none());
        }
    }

    #[test]
    fn anchored_unknown_preset_keeps_anchor_with_rect_fallback() {
        let anchored = json!({
            "shapeType": "bracketPair",
            "size": {"width": 5715000, "height": 685800},
            "position": {
                "horizontal": {"relativeTo": "column", "posOffset": -114935},
                "vertical": {"relativeTo": "paragraph", "posOffset": 5715},
                "relativeHeight": 251659776.0
            },
            "wrap": {"type": "inFront"}
        });
        let block = lower_shape_json(&anchored, 528, &RenderEnv::default()).unwrap();
        assert_eq!(block.shape_type, "bracketPair");
        assert!((block.width - 600.0).abs() < 1e-6);
        assert!((block.height - 72.0).abs() < 1e-6);
        assert!(block.position.is_some());
        assert_eq!(block.wrap_type.as_deref(), Some("inFront"));
        let inline = json!({
            "shapeType": "rect",
            "size": {"width": 914400, "height": 685800}
        });
        let block = lower_shape_json(&inline, 529, &RenderEnv::default()).unwrap();
        assert!(block.position.is_none());
        assert!((block.height - 72.0).abs() < 1e-6);
    }

    #[test]
    fn plus_without_authored_geometry_uses_shared_default() {
        let shape = json!({
            "shapeType": "plus",
            "size": {"width": 557530, "height": 538480}
        });
        let block = lower_shape_json(&shape, 530, &RenderEnv::default()).unwrap();
        assert_eq!(block.geometry_path.len(), 13);
        assert_eq!(
            json!(block.geometry_path[0]),
            json!({"type": "move", "x": 0.0, "y": 0.25})
        );
        assert_eq!(json!(block.geometry_path[12]), json!({"type": "close"}));
    }

    #[test]
    fn authored_path_keeps_coordinate_kinds_and_curve_key_order() {
        let path = json!([
            {"type":"move","x":0,"y":1.0},
            {"type":"line","x":0.162289812,"y":-0.0},
            {"type":"quad","cpx":0,"cpy":1.0,"x":1,"y":0.5},
            {"type":"cubic","cp1x":0,"cp1y":0.125,"cp2x":1,"cp2y":1,"x":0,"y":1},
            {"type":"close"}
        ]);
        let shape = json!({"shapeType":"chevron","geometryPath":path});
        let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        let text = serde_json::to_string(&block).unwrap();
        assert!(
            text.contains(&format!(r#""geometryPath":{path}"#)),
            "{text}"
        );
    }

    #[test]
    fn authored_fill_and_rotation_keep_layout_numbers() {
        let shape = json!({
            "shapeType":"rect","transform":{"rotation":90},
            "fill":{"type":"gradient","gradient":{"type":"linear","angle":0,"stops":[]}},
            "children":[{"shapeType":"rect","fillPaint":{"kind":"picture","pictureOpacity":1}}]
        });
        let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        let text = serde_json::to_string(&block).unwrap();
        assert!(text.contains(r#""transform":{"rotation":90}"#));
        assert!(text.contains(r#""fill":{"gradientAngle":0,"gradientStops":[],"gradientType":"linear","type":"gradient"}"#));
        assert!(text.contains(r#""fill":{"pictureOpacity":1,"type":"picture"}"#));
    }

    #[test]
    fn group_theme_indices_keep_layout_numbers() {
        let shape = json!({
            "shapeType": "rect",
            "children": [
                {"shapeType":"rect","fillPaint":{"kind":"theme","themeRefIndex":1.0}},
                {"shapeType":"rect","fillPaint":{"kind":"theme","themeRefIndex":1}},
                {"shapeType":"rect","fillPaint":{"kind":"theme","themeRefIndex":9007199254740993_u64}}
            ]
        });
        let block = lower_shape_json(&shape, 1, &RenderEnv::default()).unwrap();
        let text = serde_json::to_string(&block).unwrap();
        for index in ["1.0", "1", "9007199254740993"] {
            assert!(text.contains(&format!(r#""themeRefIndex":{index},"type":"solid""#)));
        }
    }

    #[test]
    fn plus_authored_geometry_is_preserved_over_shared_default() {
        let authored = vec![
            json!({"type": "move", "x": 0.0, "y": 0.39887}),
            json!({"type": "line", "x": 0.3852, "y": 0.39887}),
        ];
        let shape = json!({
            "shapeType": "plus",
            "size": {"width": 557530, "height": 538480},
            "geometryPath": authored
        });
        let block = lower_shape_json(&shape, 531, &RenderEnv::default()).unwrap();
        assert_eq!(json!(block.geometry_path), json!(authored));
    }

    #[test]
    fn inline_textless_shape_qualifies_with_full_payload() {
        let shape = json!({
            "shapeType": "rect",
            "size": {"width": 914400, "height": 457200},
            "geometryPath": [
                {"type": "move", "x": 0.1, "y": 0.2},
                {"type": "line", "x": 0.9, "y": 0.8},
                {"type": "close"}
            ],
            "fill": {"type": "solid", "color": {"rgb": "112233"}},
            "outline": {"color": {"rgb": "445566"}, "width": 19050},
            "transform": {"rotation": 12, "flipH": true},
            "children": [
                {"shapeType": "ellipse", "size": {"width": 91440, "height": 91440}}
            ]
        });
        let block = lower_shape_json(&shape, 600, &RenderEnv::default()).unwrap();
        assert!(inline_native_shape(&block));
        assert_eq!(block.geometry_path.len(), 3);
        assert_eq!(block.children.len(), 1);
        assert!(block.fill.is_some());
        assert!(block.stroke.is_some());
    }

    #[test]
    fn anchored_text_and_textbox_shapes_stay_blocks() {
        let anchored = json!({
            "shapeType": "rect",
            "size": {"width": 914400, "height": 457200},
            "position": {
                "horizontal": {"relativeTo": "column", "posOffset": 0},
                "vertical": {"relativeTo": "paragraph", "posOffset": 0}
            },
            "wrap": {"type": "square"}
        });
        let block = lower_shape_json(&anchored, 601, &RenderEnv::default()).unwrap();
        assert!(!inline_native_shape(&block));
        let textbox = json!({
            "shapeType": "rect",
            "size": {"width": 914400, "height": 457200},
            "textBody": {"content": [{
                "paraId": "p1",
                "content": [{
                    "type": "run",
                    "content": [{"type": "text", "text": "hi"}]
                }]
            }]}
        });
        let block = lower_shape_json(&textbox, 602, &RenderEnv::default()).unwrap();
        assert!(!inline_native_shape(&block));
        let child_text = json!({
            "shapeType": "rect",
            "size": {"width": 914400, "height": 457200},
            "children": [
                {"shapeType": "ellipse", "size": {"width": 91440, "height": 91440}},
                {
                    "shapeType": "rect",
                    "size": {"width": 91440, "height": 91440},
                    "textBody": {"content": [{
                        "paraId": "p2",
                        "content": [{
                            "type": "run",
                            "content": [{"type": "text", "text": "no"}]
                        }]
                    }]}
                }
            ]
        });
        let block = lower_shape_json(&child_text, 603, &RenderEnv::default()).unwrap();
        assert!(!inline_native_shape(&block));
        let textbox_kind = json!({
            "shapeType": "textBox",
            "size": {"width": 914400, "height": 457200}
        });
        let block = lower_shape_json(&textbox_kind, 604, &RenderEnv::default()).unwrap();
        assert!(!inline_native_shape(&block));
    }

    #[test]
    fn tab_break_and_empty_paragraphs_stay_blocks() {
        for (name, content) in [
            (
                "tab",
                json!([{
                    "paraId": "p1",
                    "content": [{
                        "type": "run",
                        "content": [{"type": "tab"}]
                    }]
                }]),
            ),
            (
                "break",
                json!([{
                    "paraId": "p1",
                    "content": [{
                        "type": "run",
                        "content": [{"type": "break"}]
                    }]
                }]),
            ),
            (
                "empty",
                json!([{
                    "paraId": "p1",
                    "content": [{
                        "type": "run",
                        "content": []
                    }]
                }]),
            ),
        ] {
            let shape = json!({
                "shapeType": "rect",
                "size": {"width": 914400, "height": 457200},
                "textBody": {"content": content}
            });
            let block = lower_shape_json(&shape, 606, &RenderEnv::default()).unwrap();
            assert!(
                block
                    .inner_text
                    .as_ref()
                    .is_some_and(|text| !text.is_empty()),
                "{name} has paragraph collection"
            );
            assert!(!inline_native_shape(&block), "{name}");
        }
        let nested_textbox = json!({
            "shapeType": "rect",
            "size": {"width": 914400, "height": 457200},
            "children": [{
                "shapeType": "textBox",
                "size": {"width": 91440, "height": 91440}
            }]
        });
        let block = lower_shape_json(&nested_textbox, 607, &RenderEnv::default()).unwrap();
        assert!(!inline_native_shape(&block), "recursive textBox");
    }

    #[test]
    fn nonfinite_bbox_never_qualifies_inline() {
        let shape = json!({
            "shapeType": "rect",
            "size": {"width": 914400, "height": 457200},
            "geometryPath": [
                {"type": "move", "x": 0.0, "y": 0.0},
                {"type": "line", "x": 1.0, "y": 1.0}
            ],
            "children": [
                {"shapeType": "ellipse", "size": {"width": 91440, "height": 91440}}
            ]
        });
        let mut block = lower_shape_json(&shape, 605, &RenderEnv::default()).unwrap();
        assert!(inline_native_shape(&block));
        block.width = f64::INFINITY;
        assert!(!inline_native_shape(&block));
        block.width = 96.0;
        block.children[0].width = f64::NAN;
        assert!(!inline_native_shape(&block));
    }

    fn parse_group_drawing_value(
        xml: &str,
        mut resolve: impl FnMut(&str) -> Option<docx_parse::image::Image>,
    ) -> Value {
        let limits = docx_parse::xml::ParseLimits::default();
        let doc = docx_parse::xml::parse_xml(
            xml.as_bytes(),
            "drawing.xml",
            &mut docx_parse::xml::ParseBudget::new(&limits),
        )
        .unwrap();
        let root = doc.root().unwrap();
        let mut shape = docx_parse::shape::shape_for_rendering(root).unwrap();
        fn resolve_pictures(
            shape: &mut docx_parse::shape::Shape,
            resolve: &mut impl FnMut(&str) -> Option<docx_parse::image::Image>,
        ) {
            if let Some(picture) = shape
                .fill_paint
                .as_mut()
                .and_then(|paint| paint.picture.as_mut())
                && let Some(resolved) = resolve(&picture.relationship_id)
            {
                picture.src = resolved.src;
            }
            if let Some(children) = &mut shape.children {
                for child in children {
                    resolve_pictures(child, resolve);
                }
            }
        }
        resolve_pictures(&mut shape, &mut resolve);
        serde_json::to_value(shape).unwrap()
    }

    fn resolved_test_image(r_id: &str, src: &str) -> docx_parse::image::Image {
        let mut image = docx_parse::image::placeholder_image(r_id);
        image.src = Some(src.into());
        image
    }

    #[test]
    fn lowers_group_with_picture_and_shape_preserving_composed_geometry_and_media() {
        let shape = parse_group_drawing_value(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline><wp:extent cx="1905000" cy="952500"/><wp:docPr id="1" name="Group"/><a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/><a:chOff x="95250" y="190500"/><a:chExt cx="952500" cy="476250"/></a:xfrm></wpg:grpSpPr><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="190500" y="238125"/><a:ext cx="285750" cy="142875"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic><wps:wsp><wps:cNvPr id="3" name="RectShape"/><wps:spPr><a:xfrm><a:off x="571500" y="285750"/><a:ext cx="190500" cy="95250"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="336699"/></a:solidFill></wps:spPr></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
            |rel_id| (rel_id == "rIdPic").then(|| resolved_test_image(rel_id, "media:0")),
        );

        let block = lower_shape_json(&shape, 700, &RenderEnv::default()).unwrap();
        assert!(inline_native_shape(&block));
        assert!((block.width - 200.0).abs() < 1e-6);
        assert!((block.height - 100.0).abs() < 1e-6);
        assert_eq!(block.children.len(), 2);

        let pic_child = &block.children[0];
        assert!((pic_child.x.unwrap_or(-1.0) - 20.0).abs() < 1e-6);
        assert!((pic_child.y.unwrap_or(-1.0) - 10.0).abs() < 1e-6);
        assert!((pic_child.width - 60.0).abs() < 1e-6);
        assert!((pic_child.height - 30.0).abs() < 1e-6);
        let fill = json!(pic_child.fill.as_ref().expect("picture fill"));
        assert_eq!(fill["type"], "picture");
        assert_eq!(fill["pictureSrc"], "media:0");
        assert_eq!(fill["pictureRelId"], "rIdPic");
        assert_eq!(fill["pictureFillMode"], "stretch");

        let shape_child = &block.children[1];
        assert!((shape_child.x.unwrap_or(-1.0) - 100.0).abs() < 1e-6);
        assert!((shape_child.y.unwrap_or(-1.0) - 20.0).abs() < 1e-6);
        assert!((shape_child.width - 40.0).abs() < 1e-6);
        assert!((shape_child.height - 20.0).abs() < 1e-6);
        assert_eq!(
            json!(shape_child.fill.as_ref().unwrap())["color"],
            "#336699"
        );
    }

    #[test]
    fn lowers_nested_group_picture_with_composed_transforms() {
        let shape = parse_group_drawing_value(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline><wp:extent cx="3810000" cy="1905000"/><wp:docPr id="10" name="Outer"/><a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1905000"/><a:chOff x="0" y="0"/><a:chExt cx="1905000" cy="952500"/></a:xfrm></wpg:grpSpPr><wpg:grpSp><wpg:grpSpPr><a:xfrm><a:off x="190500" y="95250"/><a:ext cx="952500" cy="476250"/><a:chOff x="95250" y="47625"/><a:chExt cx="476250" cy="238125"/></a:xfrm></wpg:grpSpPr><pic:pic><pic:nvPicPr><pic:cNvPr id="11" name="NestedPic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdNested"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="142875" y="95250"/><a:ext cx="95250" cy="47625"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic><wps:wsp><wps:cNvPr id="12" name="NestedShape"/><wps:spPr><a:xfrm><a:off x="285750" y="142875"/><a:ext cx="47625" cy="23812.5"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr></wps:wsp></wpg:grpSp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
            |rel_id| (rel_id == "rIdNested").then(|| resolved_test_image(rel_id, "media:1")),
        );

        let block = lower_shape_json(&shape, 701, &RenderEnv::default()).unwrap();
        assert_eq!(block.children.len(), 1);
        let inner = &block.children[0];
        assert!((inner.x.unwrap_or(-1.0) - 40.0).abs() < 1e-6);
        assert!((inner.y.unwrap_or(-1.0) - 20.0).abs() < 1e-6);
        assert_eq!(inner.children.len(), 2);

        let pic = &inner.children[0];
        assert!((pic.x.unwrap_or(-1.0) - 20.0).abs() < 1e-6);
        assert!((pic.y.unwrap_or(-1.0) - 20.0).abs() < 1e-6);
        assert!((pic.width - 40.0).abs() < 1e-6);
        assert!((pic.height - 20.0).abs() < 1e-6);
        assert_eq!(json!(pic.fill.as_ref().unwrap())["pictureSrc"], "media:1");
    }

    #[test]
    fn lowers_cropped_and_rotated_group_picture_preserving_src_rect_and_transform() {
        let shape = parse_group_drawing_value(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline><wp:extent cx="1905000" cy="952500"/><wp:docPr id="20" name="Group"/><a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/><a:chOff x="0" y="0"/><a:chExt cx="952500" cy="476250"/></a:xfrm></wpg:grpSpPr><pic:pic><pic:nvPicPr><pic:cNvPr id="21" name="CroppedRot"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdCrop"/><a:srcRect l="10000" t="20000" r="15000" b="25000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm rot="5400000" flipH="1" flipV="1"><a:off x="95250" y="47625"/><a:ext cx="381000" cy="190500"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
            |rel_id| (rel_id == "rIdCrop").then(|| resolved_test_image(rel_id, "media:2")),
        );

        let block = lower_shape_json(&shape, 702, &RenderEnv::default()).unwrap();
        let pic = &block.children[0];
        assert!((pic.x.unwrap_or(-1.0) - 20.0).abs() < 1e-6);
        assert!((pic.y.unwrap_or(-1.0) - 10.0).abs() < 1e-6);
        assert!((pic.width - 80.0).abs() < 1e-6);
        assert!((pic.height - 40.0).abs() < 1e-6);

        let fill = json!(pic.fill.as_ref().expect("fill"));
        assert_eq!(fill["type"], "picture");
        assert_eq!(fill["pictureSrc"], "media:2");
        assert_eq!(
            fill["pictureSrcRect"],
            json!({"left": 0.1, "top": 0.2, "right": 0.15, "bottom": 0.25})
        );
        let transform = json!(pic.transform.as_ref().unwrap());
        assert!((transform["rotation"].as_f64().unwrap() + 90.0).abs() < 1e-6);
        assert!(transform.get("flipH").is_none());
        assert!(transform.get("flipV").is_none());
    }

    #[test]
    fn lowers_group_picture_with_missing_media_without_dropping_siblings() {
        let shape = parse_group_drawing_value(
            r#"<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:inline><wp:extent cx="952500" cy="476250"/><wp:docPr id="30" name="Group"/><a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/><a:chOff x="0" y="0"/><a:chExt cx="952500" cy="476250"/></a:xfrm></wpg:grpSpPr><pic:pic><pic:nvPicPr><pic:cNvPr id="31" name="MissingMedia"/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdMissing"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="95250" y="95250"/><a:ext cx="190500" cy="95250"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic><wps:wsp><wps:cNvPr id="32" name="SiblingShape"/><wps:spPr><a:xfrm><a:off x="381000" y="95250"/><a:ext cx="190500" cy="95250"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></wps:spPr></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>"#,
            |_| None,
        );

        let block = lower_shape_json(&shape, 703, &RenderEnv::default()).unwrap();
        assert_eq!(block.children.len(), 2);
        let missing_pic = &block.children[0];
        let fill = json!(missing_pic.fill.as_ref().expect("fill"));
        assert_eq!(fill["type"], "picture");
        assert_eq!(fill["pictureRelId"], "rIdMissing");
        assert!(fill.get("pictureSrc").is_none());

        let sibling = &block.children[1];
        assert_eq!(json!(sibling.fill.as_ref().unwrap())["color"], "#AA0000");
    }
}
