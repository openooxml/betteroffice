//! Changes the size, place and look of one shape in the XML it was read from.

use std::collections::BTreeMap;
use std::ops::Range;

use serde::{Deserialize, Deserializer};
use serde_json::{Value, json};

use crate::drawingml::{LineEnd, ShapeOutline};
use crate::image::{ImagePosition, PositionAxis};
use crate::inline::RunContent;
use crate::paragraph_identity::tags;
use crate::scalars::ColorValue;
use crate::shape::{Shape, parse_shape_from_drawing};
use crate::shape_draft::{ShapeDraftError, color, length, offset, refuse};
use crate::xml::{ParseBudget, ParseLimits, parse_xml};

use super::paragraph_patch::NamespaceScopes;
use super::paragraph_patch::lower::Xml;
use super::splice::required_prefixes;
use super::xml_writer::{escape_xml, int_attr, js_number};
use super::{SerializerContext, SerializerDeterminism};

const FILLS: &[&str] = &[
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
];
const AFTER_FILL: &[&str] = &[
    "a:ln",
    "a:effectLst",
    "a:effectDag",
    "a:scene3d",
    "a:sp3d",
    "a:extLst",
];
const DASHES: &[&str] = &["a:prstDash", "a:custDash"];
const AFTER_DASH: &[&str] = &[
    "a:round",
    "a:bevel",
    "a:miter",
    "a:headEnd",
    "a:tailEnd",
    "a:extLst",
];
const WRAPS: &[&str] = &[
    "wp:wrapNone",
    "wp:wrapSquare",
    "wp:wrapTight",
    "wp:wrapThrough",
    "wp:wrapTopAndBottom",
];
const VML_SHAPES: &[&str] = &["v:rect", "v:roundrect", "v:oval", "v:shape", "v:line"];
const FLOATING: &[(&str, &str)] = &[
    ("simplePos", "0"),
    ("relativeHeight", "251658240"),
    ("behindDoc", "0"),
    ("locked", "0"),
    ("layoutInCell", "1"),
    ("allowOverlap", "1"),
];
const WORD_VML: &str = "urn:schemas-microsoft-com:office:word";
const UNPATCHABLE_FALLBACK: &str = "the older copy that Word keeps of this shape cannot be changed";

/// What to change on a shape. Lengths are in EMU; what is left out stays as it is.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ShapeChange {
    #[serde(default)]
    width: Option<f64>,
    #[serde(default)]
    height: Option<f64>,
    #[serde(default, deserialize_with = "given")]
    position: Option<Option<PositionChange>>,
    #[serde(default)]
    wrap: Option<String>,
    #[serde(default, deserialize_with = "given")]
    fill: Option<Option<String>>,
    #[serde(default, deserialize_with = "given")]
    outline: Option<Option<OutlineChange>>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PositionChange {
    #[serde(default)]
    x: Option<f64>,
    #[serde(default)]
    y: Option<f64>,
    #[serde(default)]
    horizontal_from: Option<String>,
    #[serde(default)]
    vertical_from: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct OutlineChange {
    #[serde(default)]
    color: Option<String>,
    #[serde(default)]
    width: Option<f64>,
    #[serde(default)]
    dash: Option<String>,
    #[serde(default, deserialize_with = "given")]
    start_arrow: Option<Option<String>>,
    #[serde(default, deserialize_with = "given")]
    end_arrow: Option<Option<String>>,
}

/// Tells a `null` apart from a field that was left out.
fn given<'de, D: Deserializer<'de>, T: Deserialize<'de>>(
    source: D,
) -> Result<Option<Option<T>>, D::Error> {
    Option::deserialize(source).map(Some)
}

type Edit<T = ()> = Result<T, ShapeDraftError>;

fn unreadable<T>(_: T) -> ShapeDraftError {
    ShapeDraftError::new("its XML cannot be read")
}

/// Reads a change from JSON: any of `width`, `height`, `position`, `wrap`, `fill` and `outline`.
pub fn parse_shape_change(source: &str) -> Edit<ShapeChange> {
    let mut change: ShapeChange =
        serde_json::from_str(source).map_err(|error| ShapeDraftError::new(error.to_string()))?;
    for (name, value) in [
        ("width", change.width.as_mut()),
        ("height", change.height.as_mut()),
    ] {
        if let Some(value) = value {
            *value = length(name, *value)?;
        }
    }
    if let Some(Some(position)) = &mut change.position {
        for value in [&mut position.x, &mut position.y].into_iter().flatten() {
            *value = offset(*value)?;
        }
    }
    if let Some(Some(outline)) = &mut change.outline
        && let Some(width) = &mut outline.width
    {
        *width = length("outline width", *width)?;
        if *width == 0.0 {
            return refuse("outline width must be more than 0");
        }
    }
    Ok(change)
}

fn color_name(color: Option<&ColorValue>) -> Value {
    let Some(color) = color else {
        return Value::Null;
    };
    json!(color.theme_color.clone().or_else(|| {
        color
            .rgb
            .as_ref()
            .map(|rgb| rgb.trim_start_matches('#').to_ascii_uppercase())
    }))
}

/// The values [`parse_shape_change`] takes, as they are now, with the shape's `id` and `preset`.
pub fn shape_properties(shape: &Shape) -> Value {
    let axis = |axis: &PositionAxis, offset: &str, from: &str, align: &str| {
        let mut entries = vec![(from.to_owned(), json!(axis.relative_to))];
        if let Some(alignment) = &axis.alignment {
            entries.push((align.to_owned(), json!(alignment)));
        } else {
            let value = axis.pos_offset.or(axis.offset).unwrap_or(0.0);
            entries.push((offset.to_owned(), json!(value)));
        }
        entries
    };
    let position = shape.position.as_ref().map(|position| {
        axis(
            &position.horizontal,
            "x",
            "horizontalFrom",
            "horizontalAlign",
        )
        .into_iter()
        .chain(axis(
            &position.vertical,
            "y",
            "verticalFrom",
            "verticalAlign",
        ))
        .collect::<serde_json::Map<_, _>>()
    });
    let fill = match shape.fill.as_ref() {
        Some(fill) if fill.fill_type == "solid" => color_name(fill.color.as_ref()),
        Some(fill) if fill.fill_type != "none" => json!(fill.fill_type),
        _ => Value::Null,
    };
    let outline = shape.outline.as_ref().map(|outline| {
        let end = |end: &Option<LineEnd>| {
            end.as_ref()
                .map(|end| end.end_type.clone())
                .filter(|end| end != "none")
        };
        // Without its own color a line takes the one its style names.
        let themed = shape
            .stroke_paint
            .as_ref()
            .and_then(|paint| paint.fill.as_ref()?.color.as_ref());
        json!({
            "color": color_name(outline.color.as_ref().or(themed)),
            "width": outline.width.unwrap_or(9_525.0),
            "dash": outline.style.as_deref().unwrap_or("solid"),
            "startArrow": end(&outline.head_end),
            "endArrow": end(&outline.tail_end),
        })
    });
    json!({
        // Empty for a shape from the file that has a name only: null means inserted here.
        "id": shape.id.as_deref().or(shape.name.as_ref().map(|_| "")),
        "preset": if shape.text_box == Some(true) { "textBox" } else { &shape.shape_type },
        "width": shape.size.width,
        "height": shape.size.height,
        "position": position,
        "wrap": shape.position.as_ref().and(shape.wrap.as_ref()).map(|wrap| &wrap.wrap_type),
        "fill": fill,
        "outline": outline,
    })
}

fn is_line(shape: &Shape) -> bool {
    shape.shape_type == "line" || shape.shape_type.contains("Connector")
}

/// Whether a shape was changed here.
pub(super) fn is_kept(shape: &Shape) -> bool {
    let model = shape.drawing_model.as_ref();
    model.is_some_and(|model| model.get("shapeSource").is_some())
}

/// What the kept XML says about a shape: another edit of any of this outdates that XML.
fn digest(shape: &Shape) -> String {
    let text: Vec<_> = crate::text_box::shape_text_bodies(shape)
        .into_iter()
        .map(|body| crate::text_box::content_sha256(&body.content))
        .collect();
    crate::text_box::content_sha256(&[
        json!(text),
        json!(shape.size),
        json!(shape.position),
        json!(shape.wrap),
        json!(shape.fill),
        json!(shape.outline),
    ])
}

/// The XML a shape changed here is saved as, or `None` when it was not changed here or was
/// changed in another way since. It is not in `drawing_xml`: an earlier version takes that for a
/// diagram and cannot save a shared document with it.
pub(super) fn kept_source(shape: &Shape) -> Option<&str> {
    let model = shape.drawing_model.as_ref()?;
    let kept = model.get("shapeSource")?.as_str()?;
    model
        .get("shapeXml")?
        .as_str()
        .filter(|_| kept == digest(shape))
}

/// The XML of its own drawing that a stored shape holds.
#[doc(hidden)]
pub fn stored_drawing_xml(shape: &Value) -> Option<&str> {
    [
        &shape["drawingRunXml"],
        &shape["drawingXml"],
        &shape["drawingModel"]["shapeXml"],
    ]
    .into_iter()
    .find_map(Value::as_str)
}

/// A stored shape. It is read as the content of a run, as in a document: read on its own, from
/// text or from a value, it needs one more copy of the readers of everything it holds.
#[doc(hidden)]
pub fn shape_from_json(shape: &Value) -> serde_json::Result<Shape> {
    match serde_json::from_value(json!({"type": "shape", "shape": shape}))? {
        RunContent::Shape { shape, .. } => Ok(*shape),
        _ => Err(serde::de::Error::custom("not a shape")),
    }
}

/// [`kept_source`] for a shape that is still JSON.
#[doc(hidden)]
pub fn kept_shape_source(shape: &Value) -> Option<String> {
    shape.get("drawingModel")?.get("shapeSource")?;
    let shape = shape_from_json(shape).ok()?;
    kept_source(&shape).map(str::to_owned)
}

/// The XML of the drawings in `xml` that `shape` was read from.
#[derive(Default)]
pub struct ShapeSources {
    pub found: Vec<String>,
    /// A drawing carries the shape's ID and name but not its frame.
    pub differs: bool,
}

/// Finds the drawings `shape` can have been read from, within `range` of a part.
pub fn find_shape_sources(part: &str, range: Range<usize>, shape: &Shape) -> ShapeSources {
    let mut sources = ShapeSources::default();
    let Some(source) = part.get(range.clone()) else {
        return sources;
    };
    let mut scopes = None;
    let mut open: Option<(usize, usize)> = None;
    let mut depth = 0;
    for tag in tags(source).unwrap_or_default() {
        if tag.end {
            depth -= 1;
        }
        let start = match open {
            Some((start, at)) if tag.end && at == depth => start,
            None if !tag.end
                && !tag.empty
                && matches!(tag.name, "mc:AlternateContent" | "w:drawing") =>
            {
                open = Some((tag.range.start, depth));
                depth += 1;
                continue;
            }
            _ => {
                if !tag.end && !tag.empty {
                    depth += 1;
                }
                continue;
            }
        };
        open = None;
        let xml = &source[start..tag.range.end];
        if !xml.contains("<wps:wsp") {
            continue;
        }
        let context = scopes
            .get_or_insert_with(|| NamespaceScopes::new(part))
            .context("", range.start + start);
        let Some(xml) = closed(xml, &context.namespaces) else {
            continue;
        };
        let Some(read) = Drawing::parse(xml.clone())
            .ok()
            .and_then(|drawing| drawing.read().ok())
        else {
            continue;
        };
        if read.id != shape.id || read.name != shape.name {
            continue;
        }
        if read.shape_type == shape.shape_type
            && read.size == shape.size
            && read.position == shape.position
            && read.wrap == shape.wrap
            && read.fill == shape.fill
            && read.outline == shape.outline
            && read.transform == shape.transform
        {
            sources.found.push(xml);
        } else {
            sources.differs = true;
        }
    }
    sources
}

/// `xml` with the namespaces it takes from around it declared on its root.
fn closed(xml: &str, namespaces: &BTreeMap<String, String>) -> Option<String> {
    let mut wanted = required_prefixes(xml)?;
    if namespaces.contains_key("w10") {
        wanted.insert("w10");
    }
    let root = tags(xml)?.into_iter().next()?;
    let mut declarations = String::new();
    for prefix in wanted {
        if root
            .attributes
            .iter()
            .any(|(name, _)| name.strip_prefix("xmlns:") == Some(prefix))
        {
            continue;
        }
        let namespace = namespaces.get(prefix)?;
        declarations.push_str(&format!(" xmlns:{prefix}=\"{}\"", escape_xml(namespace)));
    }
    let at = root.range.start + 1 + root.name.len();
    Some(format!("{}{declarations}{}", &xml[..at], &xml[at..]))
}

/// `xml` without the declarations on its root that `around` already makes and `source` leaves out.
pub(super) fn opened(xml: &str, source: &str, around: &BTreeMap<String, String>) -> Option<String> {
    let drawing = Drawing::parse(xml.to_owned()).ok()?;
    let own = tags(source)?.into_iter().next()?;
    let mut output = xml.to_owned();
    for attribute in drawing.tree.nodes[0].attributes.iter().rev() {
        let Some(prefix) = attribute.name.strip_prefix("xmlns:") else {
            continue;
        };
        if around.get(prefix) == drawing.attr(0, &attribute.name).as_ref()
            && !own
                .attributes
                .iter()
                .any(|(name, _)| *name == attribute.name)
        {
            output.replace_range(attribute.token.clone(), "");
        }
    }
    Some(output)
}

/// Applies `change` to a shape's JSON. `source` is the XML it was read from; without one the
/// shape is written from its model. Returns `None` when nothing changes, and refuses, with
/// nothing changed, what cannot be written back whole.
pub fn change_shape(
    value: &Value,
    source: Option<&str>,
    change: &ShapeChange,
) -> Edit<Option<Value>> {
    let shape = shape_from_json(value).map_err(unreadable)?;
    refuse_compound(&shape)?;
    let generated;
    let kept = source.or_else(|| kept_source(&shape));
    let xml = match kept {
        Some(xml) => xml,
        None => {
            generated = written(&shape)?;
            &generated
        }
    };
    let mut drawing = Drawing::parse(xml.to_owned())?;
    if drawing.placed_in_percent() {
        return refuse("a shape placed in percent of the page cannot be changed");
    }
    let before = drawing.read()?;
    let own_width = drawing.own_line_width()?;
    drawing.apply(change, &before)?;
    let after = drawing.read()?;
    let moved = before.position != after.position || before.wrap != after.wrap;
    let resized = before.size != after.size || before.transform != after.transform;
    let filled = before.fill != after.fill || before.fill_paint != after.fill_paint;
    let outlined = before.outline != after.outline || before.stroke_paint != after.stroke_paint;
    if !(moved || resized || filled || outlined) {
        return Ok(None);
    }
    drawing.apply_to_fallback(
        &before,
        &after,
        &Touched {
            moved,
            resized,
            filled,
            outlined,
            weighted: own_width != drawing.own_line_width()?,
        },
    )?;
    if !met(change, &shape_properties(&after)) {
        return refuse("its XML cannot hold this change");
    }
    let mut result = value.clone();
    let model = serde_json::to_value(&after).map_err(unreadable)?;
    let mut copy = |keys: &[&str]| {
        let object = result.as_object_mut().expect("a shape is an object");
        for &key in keys {
            match model.get(key) {
                Some(value) => object.insert(key.to_owned(), value.clone()),
                None => object.remove(key),
            };
        }
    };
    if resized {
        copy(&["size", "transform", "geometryPath"]);
    }
    if moved {
        copy(&["position", "wrap", "relativeHeight"]);
    }
    if filled {
        copy(&["fill", "fillPaint"]);
    }
    if outlined {
        copy(&["outline", "strokePaint"]);
    }
    if kept.is_some() {
        let changed = shape_from_json(&result).map_err(unreadable)?;
        result["drawingModel"] = json!({"shapeSource": digest(&changed), "shapeXml": drawing.xml});
        let shape = result.as_object_mut().expect("a shape is an object");
        shape.remove("drawingXml");
        shape.remove("drawingRunXml");
    }
    Ok(Some(result))
}

/// Refuses a group, canvas or diagram, and a text box whose text no longer matches its XML.
fn refuse_compound(shape: &Shape) -> Edit {
    let grouped = shape.children.is_some()
        || shape
            .scene
            .as_ref()
            .is_some_and(|scene| scene.root.is_some());
    if is_kept(shape) && kept_source(shape).is_none() {
        return refuse("it was changed in another way since");
    }
    let model = shape.drawing_model.as_ref();
    let hashes = model.and_then(|model| model.get("textBoxContentSha256"));
    let foreign = (shape.drawing_xml.is_some() || shape.drawing_run_xml.is_some())
        && kept_source(shape).is_none()
        && hashes.is_none();
    if grouped || foreign {
        return refuse("a group, canvas or diagram cannot be changed");
    }
    if let Some(hashes) = hashes {
        let current: Vec<_> = crate::text_box::shape_text_bodies(shape)
            .into_iter()
            .map(|body| crate::text_box::content_sha256(&body.content))
            .collect();
        if *hashes != json!(current) {
            return refuse("its text was changed");
        }
    }
    Ok(())
}

fn written(shape: &Shape) -> Edit<String> {
    let mut context = SerializerContext::new(&SerializerDeterminism {
        seed: "0".repeat(64),
        now: "2026-01-01T00:00:00.000Z".to_owned(),
    })
    .map_err(unreadable)?;
    let xml = super::run::serialize_shape_content(shape, &mut context).map_err(unreadable)?;
    let namespaces = ["a", "r", "w", "w14", "wp", "wps"]
        .map(|prefix| (prefix.to_owned(), format!("urn:{prefix}")))
        .into();
    closed(&xml, &namespaces).ok_or_else(|| unreadable(()))
}

/// Whether `properties` holds every value that `change` asks for.
fn met(change: &ShapeChange, properties: &Value) -> bool {
    let value = |at: &str| properties.pointer(&format!("/{at}"));
    let number = |asked: Option<f64>, at: &str| {
        asked.is_none_or(|asked| value(at).and_then(Value::as_f64) == Some(asked.round()))
    };
    let text = |asked: Option<&str>, at: &str| {
        asked.is_none_or(|asked| {
            value(at)
                .and_then(Value::as_str)
                .is_some_and(|value| value.eq_ignore_ascii_case(asked.trim_start_matches('#')))
        })
    };
    let nullable = |asked: &Option<Option<String>>, at: &str| match asked {
        Some(None) => value(at).is_none_or(Value::is_null),
        Some(asked) => text(asked.as_deref(), at),
        None => true,
    };
    number(change.width, "width")
        && number(change.height, "height")
        && text(change.wrap.as_deref(), "wrap")
        && nullable(&change.fill, "fill")
        && match &change.position {
            Some(None) => properties["position"].is_null(),
            Some(Some(position)) => {
                number(position.x, "position/x")
                    && number(position.y, "position/y")
                    && text(
                        position.horizontal_from.as_deref(),
                        "position/horizontalFrom",
                    )
                    && text(position.vertical_from.as_deref(), "position/verticalFrom")
            }
            None => true,
        }
        && match &change.outline {
            Some(None) => properties["outline"].is_null(),
            Some(Some(outline)) => {
                text(outline.color.as_deref(), "outline/color")
                    && number(outline.width, "outline/width")
                    && text(outline.dash.as_deref(), "outline/dash")
                    && nullable(&outline.start_arrow, "outline/startArrow")
                    && nullable(&outline.end_arrow, "outline/endArrow")
            }
            None => true,
        }
}

struct Touched {
    moved: bool,
    resized: bool,
    filled: bool,
    outlined: bool,
    /// The outline got a width of its own, which can equal the one read for a themed line.
    weighted: bool,
}

/// One drawing with its byte ranges, read again after every edit.
struct Drawing {
    xml: String,
    tree: Xml,
}

impl Drawing {
    fn parse(xml: String) -> Edit<Self> {
        let tree = Xml::parse(&xml, &BTreeMap::new()).map_err(unreadable)?;
        Ok(Self { xml, tree })
    }

    fn splice(&mut self, range: Range<usize>, text: &str) -> Edit {
        self.xml.replace_range(range, text);
        self.tree = Xml::parse(&self.xml, &BTreeMap::new()).map_err(unreadable)?;
        Ok(())
    }

    fn name(&self, at: usize) -> &str {
        &self.tree.nodes[at].name
    }

    fn children(&self, at: usize) -> Vec<usize> {
        self.tree.nodes[at].children.clone()
    }

    fn first(&self, parent: usize, names: &[&str]) -> Option<usize> {
        self.children(parent)
            .into_iter()
            .find(|&at| names.contains(&self.name(at)))
    }

    fn child(&self, parent: usize, name: &str) -> Edit<usize> {
        self.first(parent, &[name])
            .ok_or_else(|| ShapeDraftError::new(format!("its XML has no {name}")))
    }

    fn attr(&self, at: usize, name: &str) -> Option<String> {
        self.tree.nodes[at].attr(&self.xml, name)
    }

    fn set_attr(&mut self, at: usize, name: &str, value: Option<&str>) -> Edit {
        if self.attr(at, name).as_deref() == value {
            return Ok(());
        }
        let node = &self.tree.nodes[at];
        let existing = node
            .attributes
            .iter()
            .find(|attribute| attribute.name == name);
        let (range, text) = match (existing, value) {
            (Some(attribute), Some(value)) => (attribute.value.clone(), escape_xml(value)),
            (Some(attribute), None) => (attribute.token.clone(), String::new()),
            (None, Some(value)) => {
                let end = node.open.end - if node.empty { 2 } else { 1 };
                (end..end, format!(" {name}=\"{}\"", escape_xml(value)))
            }
            (None, None) => return Ok(()),
        };
        self.splice(range, &text)
    }

    fn remove(&mut self, at: usize) -> Edit {
        self.splice(self.tree.nodes[at].span.clone(), "")
    }

    /// Puts `xml` before the first child named in `before`, or last.
    fn insert(&mut self, parent: usize, before: &[&str], xml: &str) -> Edit {
        let node = &self.tree.nodes[parent];
        if node.empty {
            let range = node.open.end - 2..node.open.end;
            let xml = format!(">{xml}</{}>", node.name);
            return self.splice(range, &xml);
        }
        let at = self
            .first(parent, before)
            .map_or(node.close.start, |child| self.tree.nodes[child].span.start);
        self.splice(at..at, xml)
    }

    /// Puts `xml` in place of the child named in `names`, or before one named in `before`.
    fn replace(&mut self, parent: usize, names: &[&str], before: &[&str], xml: &str) -> Edit {
        match self.first(parent, names) {
            Some(at) => self.splice(self.tree.nodes[at].span.clone(), xml),
            None => self.insert(parent, before, xml),
        }
    }

    /// The `w:drawing`, and the fallback next to it.
    fn branches(&self) -> Edit<(usize, Option<usize>)> {
        if self.name(0) == "w:drawing" {
            return Ok((0, None));
        }
        let mut choices = Vec::new();
        let mut fallback = None;
        for at in self.children(0) {
            match self.name(at) {
                "mc:Choice" => choices.push(at),
                "mc:Fallback" if fallback.is_none() => fallback = Some(at),
                _ => return refuse(UNPATCHABLE_FALLBACK),
            }
        }
        let [choice] = choices[..] else {
            return refuse(UNPATCHABLE_FALLBACK);
        };
        match self.children(choice)[..] {
            [drawing] if self.name(drawing) == "w:drawing" => Ok((drawing, fallback)),
            _ => refuse("only a drawing of one shape can be changed"),
        }
    }

    fn placed_in_percent(&self) -> bool {
        self.tree.nodes.iter().any(|node| {
            matches!(
                node.name.as_str(),
                "wp14:pctPosHOffset" | "wp14:pctPosVOffset"
            )
        })
    }

    fn container(&self) -> Edit<usize> {
        let (drawing, _) = self.branches()?;
        self.first(drawing, &["wp:inline", "wp:anchor"])
            .ok_or_else(|| ShapeDraftError::new("its XML has no frame"))
    }

    fn properties(&self) -> Edit<usize> {
        let data = self.child(self.child(self.container()?, "a:graphic")?, "a:graphicData")?;
        match self.children(data)[..] {
            [shape] if self.name(shape) == "wps:wsp" => self.child(shape, "wps:spPr"),
            _ => refuse("a group, canvas or chart cannot be changed"),
        }
    }

    fn read(&self) -> Edit<Shape> {
        self.properties()?;
        let limits = ParseLimits::default();
        let document = parse_xml(self.xml.as_bytes(), "shape", &mut ParseBudget::new(&limits))
            .map_err(unreadable)?;
        let root = document.root().ok_or_else(|| unreadable(()))?;
        let drawing = if root.local_name() == "drawing" {
            Some(root)
        } else {
            root.child_by_local_name("Choice")
                .and_then(|choice| choice.child_by_local_name("drawing"))
        };
        drawing
            .and_then(parse_shape_from_drawing)
            .ok_or_else(|| unreadable(()))
    }

    fn apply(&mut self, change: &ShapeChange, before: &Shape) -> Edit {
        let line = is_line(before);
        let current = shape_properties(before);
        self.resize(change.width, change.height, before, line)?;
        self.place(change, before)?;
        if let Some(fill) = &change.fill
            && json!(
                fill.as_deref()
                    .map(|fill| fill.trim_start_matches('#').to_uppercase())
            ) != current["fill"]
            && json!(fill) != current["fill"]
        {
            let xml = match fill {
                Some(_) if line => return refuse("a line takes no fill"),
                Some(fill) => solid("fill", fill)?,
                None => "<a:noFill/>".to_owned(),
            };
            let properties = self.properties()?;
            self.replace(properties, FILLS, AFTER_FILL, &xml)?;
        }
        match &change.outline {
            Some(None) if before.outline.is_some() => {
                let line = self.outline()?;
                let rest = [DASHES, AFTER_DASH].concat();
                self.replace(line, FILLS, &rest, "<a:noFill/>")?;
            }
            Some(Some(outline)) => {
                self.outline_with(outline, &current["outline"], line)?;
            }
            _ => {}
        }
        Ok(())
    }

    fn resize(
        &mut self,
        width: Option<f64>,
        height: Option<f64>,
        before: &Shape,
        line: bool,
    ) -> Edit {
        let size = &before.size;
        let next = (width.unwrap_or(size.width), height.unwrap_or(size.height));
        let sides = [
            (
                "cx",
                width.filter(|value| *value != size.width),
                "wp14:pctWidth",
            ),
            (
                "cy",
                height.filter(|value| *value != size.height),
                "wp14:pctHeight",
            ),
        ];
        if sides.iter().all(|(_, value, _)| value.is_none()) {
            return Ok(());
        }
        if next.0 + next.1 == 0.0 || (!line && (next.0 == 0.0 || next.1 == 0.0)) {
            return refuse("width and height must be more than 0");
        }
        let properties = self.properties()?;
        if self.first(properties, &["a:xfrm"]).is_none() {
            let xml = format!(
                "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm>",
                int_attr(Some(size.width)),
                int_attr(Some(size.height)),
            );
            let at = self.tree.nodes[properties].open.end;
            if self.tree.nodes[properties].empty {
                self.insert(properties, &[], &xml)?;
            } else {
                self.splice(at..at, &xml)?;
            }
        }
        for (name, value, percent) in sides {
            let Some(value) = value else { continue };
            let value = int_attr(Some(value));
            let extent = self.child(self.container()?, "wp:extent")?;
            self.set_attr(extent, name, Some(&value))?;
            let frame = self.child(self.properties()?, "a:xfrm")?;
            let extent = self.child(frame, "a:ext")?;
            self.set_attr(extent, name, Some(&value))?;
            // A size in percent of the page would win over the one in EMU.
            let relative = (0..self.tree.nodes.len()).find(|&at| self.name(at) == percent);
            if let Some(at) = relative
                && !self.tree.nodes[at].empty
            {
                let node = &self.tree.nodes[at];
                self.splice(node.open.end..node.close.start, "0")?;
            }
        }
        Ok(())
    }

    fn place(&mut self, change: &ShapeChange, before: &Shape) -> Edit {
        let wrap = change.wrap.as_deref();
        let position = match &change.position {
            Some(None) if wrap.is_some() => return refuse("wrap needs a position"),
            Some(None) => return self.make_inline(),
            Some(Some(position)) => Some(position),
            None if wrap.is_none() => return Ok(()),
            None if before.position.is_none() => return refuse("wrap needs a position"),
            None => None,
        };
        let floats = self.name(self.container()?) == "wp:anchor";
        if !floats {
            self.make_floating()?;
        }
        if let Some(position) = position {
            let current = before.position.as_ref();
            self.axis(
                "wp:positionH",
                position.horizontal_from.as_deref(),
                position.x,
                current,
            )?;
            self.axis(
                "wp:positionV",
                position.vertical_from.as_deref(),
                position.y,
                current,
            )?;
        }
        let current = before.wrap.as_ref().map(|wrap| wrap.wrap_type.as_str());
        let Some(wrap) = wrap.or((!floats).then_some("inFront")) else {
            return Ok(());
        };
        if floats && Some(wrap) == current {
            return Ok(());
        }
        let xml = match wrap {
            "square" => "<wp:wrapSquare wrapText=\"bothSides\"/>",
            "topAndBottom" => "<wp:wrapTopAndBottom/>",
            "inFront" | "behind" => "<wp:wrapNone/>",
            _ => return refuse(format!("unknown wrap {wrap:?}")),
        };
        let container = self.container()?;
        self.replace(container, WRAPS, &["wp:docPr"], xml)?;
        let behind = if wrap == "behind" { "1" } else { "0" };
        self.set_attr(self.container()?, "behindDoc", Some(behind))
    }

    /// Sets one axis; what is left out keeps its value.
    fn axis(
        &mut self,
        name: &str,
        from: Option<&str>,
        value: Option<f64>,
        current: Option<&ImagePosition>,
    ) -> Edit {
        if from.is_none() && value.is_none() {
            return Ok(());
        }
        let horizontal = name == "wp:positionH";
        let current = current.map(|position| {
            if horizontal {
                &position.horizontal
            } else {
                &position.vertical
            }
        });
        let allowed: &[&str] = if horizontal {
            &["column", "margin", "page"]
        } else {
            &["paragraph", "margin", "page"]
        };
        let now = current.map_or(allowed[0], |axis| axis.relative_to.as_str());
        let relative = from.unwrap_or(now);
        if relative != now && !allowed.contains(&relative) {
            return refuse(format!("a position cannot be measured from {relative:?}"));
        }
        let container = self.container()?;
        if self
            .attr(container, "simplePos")
            .is_some_and(|value| value == "1" || value == "true")
        {
            return refuse("its position is stored in a form that cannot be changed");
        }
        let element = self
            .first(container, &[name])
            .ok_or_else(|| unreadable(()))?;
        let Some(value) = value else {
            if relative == now {
                return Ok(());
            }
            return self.set_attr(element, "relativeFrom", Some(relative));
        };
        if relative == now && current.and_then(|axis| axis.pos_offset) == Some(value) {
            return Ok(());
        }
        let xml = format!(
            "<{name} relativeFrom=\"{relative}\"><wp:posOffset>{}</wp:posOffset></{name}>",
            js_number(value)
        );
        self.splice(self.tree.nodes[element].span.clone(), &xml)
    }

    fn rename_container(&mut self, name: &str) -> Edit {
        let node = &self.tree.nodes[self.container()?];
        let old = node.name.len();
        let (open, close) = (node.open.start + 1, node.close.start + 2);
        self.xml.replace_range(close..close + old, name);
        self.splice(open..open + old, name)
    }

    fn make_floating(&mut self) -> Edit {
        self.rename_container("wp:anchor")?;
        for (name, value) in FLOATING {
            self.set_attr(self.container()?, name, Some(value))?;
        }
        for name in ["distL", "distR"] {
            self.set_attr(self.container()?, name, Some("114300"))?;
        }
        let axis = |name: &str, from: &str| {
            format!("<{name} relativeFrom=\"{from}\"><wp:posOffset>0</wp:posOffset></{name}>")
        };
        let xml = format!(
            "<wp:simplePos x=\"0\" y=\"0\"/>{}{}",
            axis("wp:positionH", "column"),
            axis("wp:positionV", "paragraph")
        );
        self.insert(self.container()?, &["wp:extent"], &xml)
    }

    fn make_inline(&mut self) -> Edit {
        if self.name(self.container()?) == "wp:inline" {
            return Ok(());
        }
        for (name, _) in FLOATING {
            self.set_attr(self.container()?, name, None)?;
        }
        self.set_attr(self.container()?, "hidden", None)?;
        for name in ["distT", "distB", "distL", "distR"] {
            self.set_attr(self.container()?, name, Some("0"))?;
        }
        loop {
            let container = self.container()?;
            let extra = self.children(container).into_iter().find(|&at| {
                WRAPS.contains(&self.name(at))
                    || matches!(
                        self.name(at),
                        "wp:simplePos"
                            | "wp:positionH"
                            | "wp:positionV"
                            | "wp14:sizeRelH"
                            | "wp14:sizeRelV"
                            | "mc:AlternateContent"
                    )
            });
            match extra {
                Some(at) => self.remove(at)?,
                None => break,
            }
        }
        self.rename_container("wp:inline")
    }

    fn own_line_width(&self) -> Edit<Option<String>> {
        let line = self.first(self.properties()?, &["a:ln"]);
        Ok(line.and_then(|line| self.attr(line, "w")))
    }

    /// The `a:ln`, added when there is none.
    fn outline(&mut self) -> Edit<usize> {
        let properties = self.properties()?;
        if self.first(properties, &["a:ln"]).is_none() {
            self.insert(properties, &AFTER_FILL[1..], "<a:ln/>")?;
        }
        self.child(self.properties()?, "a:ln")
    }

    fn outline_with(&mut self, outline: &OutlineChange, current: &Value, line: bool) -> Edit {
        let text = |key: &str| current.get(key).and_then(Value::as_str);
        // An outline that is not there yet starts thin and black.
        let hex = outline
            .color
            .as_deref()
            .or(current.is_null().then_some("000000"));
        if let Some(hex) = hex.filter(|hex| {
            !text("color").is_some_and(|now| now.eq_ignore_ascii_case(hex.trim_start_matches('#')))
        }) {
            let xml = solid("outline color", hex)?;
            let at = self.outline()?;
            let rest = [DASHES, AFTER_DASH].concat();
            self.replace(at, FILLS, &rest, &xml)?;
        }
        if let Some(width) = outline.width {
            let at = self.outline()?;
            self.set_attr(at, "w", Some(&int_attr(Some(width))))?;
        } else if current.is_null() {
            let at = self.outline()?;
            if self.attr(at, "w").is_none() {
                self.set_attr(at, "w", Some("9525"))?;
            }
        }
        if let Some(dash) = outline.dash.as_deref()
            && dash != text("dash").unwrap_or("solid")
        {
            if !["solid", "dash", "dot", "dashDot"].contains(&dash) {
                return refuse(format!("unknown outline dash {dash:?}"));
            }
            let at = self.outline()?;
            let xml = format!("<a:prstDash val=\"{dash}\"/>");
            self.replace(at, DASHES, AFTER_DASH, &xml)?;
        }
        for (key, name, arrow, before) in [
            (
                "startArrow",
                "a:headEnd",
                &outline.start_arrow,
                &["a:tailEnd", "a:extLst"][..],
            ),
            (
                "endArrow",
                "a:tailEnd",
                &outline.end_arrow,
                &["a:extLst"][..],
            ),
        ] {
            let Some(arrow) = arrow else { continue };
            if arrow.as_deref() == text(key) {
                continue;
            }
            if let Some(end) = arrow {
                if !line {
                    return refuse("only a line has arrowheads");
                }
                if !["triangle", "stealth", "arrow", "oval", "diamond"].contains(&end.as_str()) {
                    return refuse(format!("unknown arrowhead {end:?}"));
                }
            }
            let end = arrow.as_deref().unwrap_or("none");
            let at = self.outline()?;
            match self.first(at, &[name]) {
                Some(at) => self.set_attr(at, "type", Some(end))?,
                None => self.insert(at, before, &format!("<{name} type=\"{end}\"/>"))?,
            }
        }
        Ok(())
    }

    /// The one VML shape of the fallback, or `None` when there is no fallback to keep in step.
    fn fallback(&self) -> Edit<Option<usize>> {
        let Some(fallback) = self.branches()?.1 else {
            return Ok(None);
        };
        let picture = match self.children(fallback)[..] {
            [] => return Ok(None),
            [picture] if self.name(picture) == "w:pict" => picture,
            _ => return refuse(UNPATCHABLE_FALLBACK),
        };
        let shapes: Vec<_> = self
            .children(picture)
            .into_iter()
            .filter(|&at| self.name(at) != "v:shapetype")
            .collect();
        match shapes[..] {
            [shape]
                if VML_SHAPES.contains(&self.name(shape))
                    && self.first(shape, &["v:imagedata"]).is_none() =>
            {
                Ok(Some(shape))
            }
            _ => refuse(UNPATCHABLE_FALLBACK),
        }
    }

    fn vml(&self) -> Edit<usize> {
        self.fallback()?
            .ok_or_else(|| ShapeDraftError::new(UNPATCHABLE_FALLBACK))
    }

    fn apply_to_fallback(&mut self, before: &Shape, after: &Shape, touched: &Touched) -> Edit {
        let Some(shape) = self.fallback()? else {
            return Ok(());
        };
        // An encoded copy of the drawing that Office would read instead.
        self.set_attr(shape, "o:gfxdata", None)?;
        if touched.moved || touched.resized {
            self.vml_frame(before, after, touched)?;
        }
        if touched.moved {
            self.vml_wrap(after)?;
        }
        if touched.filled {
            let shape = self.vml()?;
            if let Some(paint) = self.first(shape, &["v:fill"]) {
                self.remove(paint)?;
            }
            let fill = after.fill.as_ref().and_then(|fill| fill.color.as_ref());
            self.set_attr(shape, "fillcolor", vml_color(fill).as_deref())?;
            self.set_attr(shape, "filled", fill.is_none().then_some("f"))?;
        }
        if touched.outlined {
            let (before, after) = (before.outline.as_ref(), after.outline.as_ref());
            self.vml_outline(before, after, touched.weighted)?;
        }
        Ok(())
    }

    fn vml_frame(&mut self, before: &Shape, after: &Shape, touched: &Touched) -> Edit {
        let shape = self.vml()?;
        let mut style = Style::parse(&self.attr(shape, "style").unwrap_or_default());
        let line = self.name(shape) == "v:line";
        let size = [points(after.size.width), points(after.size.height)];
        let mut start = [0.0, 0.0];
        if line && let Some(from) = self.attr(shape, "from") {
            for (at, value) in from.split(',').take(2).enumerate() {
                start[at] = parse_points(value)
                    .ok_or_else(|| ShapeDraftError::new(UNPATCHABLE_FALLBACK))?;
            }
        }
        if touched.moved {
            match &after.position {
                Some(position) => {
                    style.float();
                    start = style.place(position, line, start);
                    let height = after.relative_height.unwrap_or(251_658_240.0);
                    let behind = position.behind_doc == Some(true);
                    let order = height - if behind { 503_316_480.0 } else { 0.0 };
                    style.set("z-index", Some(js_number(order)));
                }
                None => {
                    style.make_inline();
                    start = [0.0, 0.0];
                }
            }
        }
        if line {
            let pair = |at: [f64; 2]| format!("{}pt,{}pt", js_number(at[0]), js_number(at[1]));
            let end = [
                hundredths(start[0] + size[0]),
                hundredths(start[1] + size[1]),
            ];
            self.set_attr(shape, "from", Some(&pair(start)))?;
            self.set_attr(shape, "to", Some(&pair(end)))?;
        } else if touched.resized {
            let (old, new) = (&before.size, &after.size);
            for (name, percent, value, changed) in [
                (
                    "width",
                    "mso-width-percent",
                    size[0],
                    old.width != new.width,
                ),
                (
                    "height",
                    "mso-height-percent",
                    size[1],
                    old.height != new.height,
                ),
            ] {
                if !changed {
                    continue;
                }
                style.set(name, Some(format!("{}pt", js_number(value))));
                if style.has(percent) {
                    style.set(percent, Some("0".to_owned()));
                }
            }
        }
        self.set_attr(shape, "style", Some(&style.write()))
    }

    fn vml_wrap(&mut self, after: &Shape) -> Edit {
        let shape = self.vml()?;
        let lock = self.first(shape, &["w10:anchorlock"]);
        let inline = after.position.is_none();
        match lock {
            Some(at) if !inline => self.remove(at)?,
            None if inline => {
                let xml = format!("<w10:anchorlock{}/>", self.word_vml());
                self.insert(shape, &[], &xml)?;
            }
            _ => {}
        }
        let wrap = after.wrap.as_ref().map(|wrap| wrap.wrap_type.as_str());
        let kind = match wrap {
            Some(kind @ ("square" | "tight" | "through" | "topAndBottom")) => Some(kind),
            _ => None,
        };
        let from = |axis: fn(&ImagePosition) -> &PositionAxis| {
            after
                .position
                .as_ref()
                .map(|position| axis(position).relative_to.as_str())
                .filter(|from| matches!(*from, "margin" | "page"))
        };
        let attributes = [
            ("type", kind),
            ("anchorx", from(|position| &position.horizontal)),
            ("anchory", from(|position| &position.vertical)),
        ];
        let existing = self.first(shape, &["w10:wrap"]);
        if attributes.iter().all(|(_, value)| value.is_none()) {
            return existing.map_or(Ok(()), |at| self.remove(at));
        }
        if existing.is_none() {
            let xml = format!("<w10:wrap{}/>", self.word_vml());
            self.insert(shape, &[], &xml)?;
        }
        for (name, value) in attributes {
            let at = self.child(self.vml()?, "w10:wrap")?;
            self.set_attr(at, name, value)?;
        }
        if !matches!(kind, Some("square" | "tight" | "through")) {
            let at = self.child(self.vml()?, "w10:wrap")?;
            self.set_attr(at, "side", None)?;
        }
        Ok(())
    }

    /// The declaration a new `w10` element needs here.
    fn word_vml(&self) -> String {
        if self.attr(0, "xmlns:w10").as_deref() == Some(WORD_VML) {
            String::new()
        } else {
            format!(" xmlns:w10=\"{WORD_VML}\"")
        }
    }

    /// Removes from a `v:stroke` what it sets over the attributes of its shape.
    fn drop_stroke_attrs(&mut self, names: &[&str]) -> Edit {
        for name in names {
            if let Some(stroke) = self.first(self.vml()?, &["v:stroke"]) {
                self.set_attr(stroke, name, None)?;
            }
        }
        Ok(())
    }

    fn vml_outline(
        &mut self,
        before: Option<&ShapeOutline>,
        after: Option<&ShapeOutline>,
        weighted: bool,
    ) -> Edit {
        let shape = self.vml()?;
        self.drop_stroke_attrs(&["on"])?;
        let Some(outline) = after else {
            self.set_attr(shape, "strokecolor", None)?;
            return self.set_attr(shape, "stroked", Some("f"));
        };
        self.set_attr(shape, "stroked", None)?;
        // A theme color is never new here, and the older copy already has its value.
        if let Some(hex) = vml_color(outline.color.as_ref())
            && before.is_none_or(|before| before.color != outline.color)
        {
            self.set_attr(shape, "strokecolor", Some(&hex))?;
            self.drop_stroke_attrs(&["color", "opacity"])?;
        }
        if let Some(width) = outline
            .width
            .filter(|width| weighted || before.and_then(|before| before.width) != Some(*width))
        {
            let weight = format!("{}pt", js_number(points(width)));
            self.set_attr(shape, "strokeweight", Some(&weight))?;
            self.drop_stroke_attrs(&["weight"])?;
        }
        let dash = outline.style.as_deref().filter(|dash| *dash != "solid");
        let end = |end: &Option<LineEnd>| {
            Some(match end.as_ref()?.end_type.as_str() {
                "triangle" => "block",
                "stealth" => "classic",
                "arrow" => "open",
                "oval" => "oval",
                "diamond" => "diamond",
                _ => return None,
            })
        };
        let attributes = [
            ("dashstyle", dash.map(vml_dash)),
            ("startarrow", end(&outline.head_end)),
            ("endarrow", end(&outline.tail_end)),
        ];
        if self.first(shape, &["v:stroke"]).is_none() {
            if attributes.iter().all(|(_, value)| value.is_none()) {
                return Ok(());
            }
            let at = self.children(shape).first().copied();
            let before = at.map(|at| self.name(at).to_owned());
            let before: Vec<_> = before.iter().map(String::as_str).collect();
            self.insert(shape, &before, "<v:stroke/>")?;
        }
        for (name, value) in attributes {
            let at = self.child(self.vml()?, "v:stroke")?;
            self.set_attr(at, name, value)?;
        }
        Ok(())
    }
}

fn solid(name: &str, value: &str) -> Edit<String> {
    let hex = color(name, value)?.rgb.unwrap_or_default();
    Ok(format!(
        "<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>"
    ))
}

fn vml_color(color: Option<&ColorValue>) -> Option<String> {
    let hex = color?.rgb.as_deref()?.trim_start_matches('#');
    Some(format!("#{}", hex.to_ascii_lowercase()))
}

fn vml_dash(dash: &str) -> &str {
    match dash {
        "sysDot" => "1 1",
        "sysDash" => "3 1",
        "sysDashDot" => "3 1 1 1",
        "sysDashDotDot" => "3 1 1 1 1 1",
        "dot" => "dot",
        "dashDot" => "dashDot",
        "lgDash" => "longDash",
        "lgDashDot" => "longDashDot",
        "lgDashDotDot" => "longDashDotDot",
        _ => "dash",
    }
}

fn hundredths(value: f64) -> f64 {
    (value * 100.0).round() / 100.0
}

fn points(emu: f64) -> f64 {
    hundredths(emu / 12_700.0)
}

fn parse_points(value: &str) -> Option<f64> {
    let value = value.trim();
    let (number, scale) = if let Some(number) = value.strip_suffix("pt") {
        (number, 1.0)
    } else if let Some(number) = value.strip_suffix("in") {
        (number, 72.0)
    } else if value == "0" {
        (value, 1.0)
    } else {
        return None;
    };
    Some(number.trim().parse::<f64>().ok()? * scale)
}

/// A VML `style`, in its own order.
struct Style(Vec<(String, String)>);

impl Style {
    fn parse(source: &str) -> Self {
        Self(
            source
                .split(';')
                .filter_map(|entry| entry.split_once(':'))
                .map(|(name, value)| (name.trim().to_owned(), value.trim().to_owned()))
                .collect(),
        )
    }

    fn write(&self) -> String {
        self.0
            .iter()
            .map(|(name, value)| format!("{name}:{value}"))
            .collect::<Vec<_>>()
            .join(";")
    }

    fn has(&self, name: &str) -> bool {
        self.0.iter().any(|(key, _)| key == name)
    }

    fn set(&mut self, name: &str, value: Option<String>) {
        let Some(value) = value else {
            self.0.retain(|(key, _)| key != name);
            return;
        };
        match self.0.iter_mut().find(|(key, _)| key == name) {
            // The same length in another unit stays as it was written.
            Some((_, current))
                if parse_points(current).is_some()
                    && parse_points(current) == parse_points(&value) => {}
            Some((_, current)) => *current = value,
            None => self.0.push((name.to_owned(), value)),
        }
    }

    fn float(&mut self) {
        if !self.has("position") {
            self.0
                .insert(0, ("position".to_owned(), "absolute".to_owned()));
        }
        if self
            .0
            .iter()
            .any(|(name, value)| name == "mso-position-horizontal-relative" && value == "char")
        {
            for name in ["mso-left-percent", "mso-top-percent"] {
                self.set(name, None);
            }
        }
    }

    /// Writes both axes and returns where a line starts.
    fn place(&mut self, position: &ImagePosition, line: bool, start: [f64; 2]) -> [f64; 2] {
        let mut result = start;
        for (at, side, axis, name, percent) in [
            (
                0,
                "margin-left",
                &position.horizontal,
                "mso-position-horizontal",
                "mso-left-percent",
            ),
            (
                1,
                "margin-top",
                &position.vertical,
                "mso-position-vertical",
                "mso-top-percent",
            ),
        ] {
            if let Some(alignment) = &axis.alignment {
                self.set(name, Some(alignment.clone()));
            } else {
                result[at] = points(axis.pos_offset.unwrap_or(0.0));
                if !line {
                    self.set(side, Some(format!("{}pt", js_number(result[at]))));
                }
                self.set(name, Some("absolute".to_owned()));
                self.set(percent, None);
            }
            let from = match axis.relative_to.as_str() {
                "margin" => "margin",
                "page" => "page",
                "character" => "char",
                "line" => "line",
                "leftMargin" => "left-margin-area",
                "rightMargin" => "right-margin-area",
                "topMargin" => "top-margin-area",
                "bottomMargin" => "bottom-margin-area",
                "insideMargin" => "inner-margin-area",
                "outsideMargin" => "outer-margin-area",
                _ => "text",
            };
            self.set(&format!("{name}-relative"), Some(from.to_owned()));
        }
        result
    }

    fn make_inline(&mut self) {
        for name in [
            "position",
            "margin-left",
            "margin-top",
            "z-index",
            "mso-width-percent",
            "mso-height-percent",
        ] {
            self.set(name, None);
        }
        for (name, value) in [
            ("mso-left-percent", "-10001"),
            ("mso-top-percent", "-10001"),
            ("mso-position-horizontal", "absolute"),
            ("mso-position-horizontal-relative", "char"),
            ("mso-position-vertical", "absolute"),
            ("mso-position-vertical-relative", "line"),
        ] {
            self.set(name, Some(value.to_owned()));
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const NAMESPACES: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#;
    /// A rectangle as Word writes one: styled by its theme, with an effect, text and an older copy.
    const SHAPE: &str = r##"<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" wp14:anchorId="5C1B1F2A" wp14:editId="0A0B0C0D"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>99695</wp:posOffset></wp:positionV><wp:extent cx="1828800" cy="914400"/><wp:effectExtent l="12700" t="12700" r="12700" b="12700"/><wp:wrapNone/><wp:docPr id="4" name="Rectangle 1"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst></wps:spPr><wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style><wps:txbx><w:txbxContent><w:p><w:r><w:t>Text</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr anchor="ctr"/></wps:wsp></a:graphicData></a:graphic><wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>40000</wp14:pctWidth></wp14:sizeRelH></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect id="Rectangle 1" o:spid="_x0000_s1026" style="position:absolute;margin-left:1in;margin-top:7.85pt;width:2in;height:1in;z-index:251659264;visibility:visible;mso-width-percent:400;mso-position-horizontal:absolute;mso-position-horizontal-relative:text;v-text-anchor:middle" o:gfxdata="AAAA" fillcolor="#4472c4 [3204]" strokecolor="#1f3763 [1604]" strokeweight="1pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Text</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect></w:pict></mc:Fallback></mc:AlternateContent>"##;

    fn model(xml: &str) -> Value {
        let xml = closed(xml, &namespaces()).unwrap();
        serde_json::to_value(Drawing::parse(xml).unwrap().read().unwrap()).unwrap()
    }

    fn namespaces() -> BTreeMap<String, String> {
        let root = Drawing::parse(format!("<w:document {NAMESPACES}/>")).unwrap();
        root.tree.root_namespaces
    }

    fn part(xml: &str) -> String {
        format!(
            "<w:document {NAMESPACES}><w:body><w:p><w:r>{xml}</w:r></w:p></w:body></w:document>"
        )
    }

    /// Changes the shape in `xml` and returns its model with its XML as it lands in the part.
    fn changed(xml: &str, change: &str) -> Edit<Option<(Shape, String)>> {
        let model = model(xml);
        let part = part(xml);
        let shape = serde_json::from_value(model.clone()).unwrap();
        let sources = find_shape_sources(&part, 0..part.len(), &shape);
        assert_eq!((sources.found.len(), sources.differs), (1, false));
        let change = parse_shape_change(change)?;
        let Some(value) = change_shape(&model, Some(&sources.found[0]), &change)? else {
            return Ok(None);
        };
        let kept = opened(&kept_shape_source(&value).unwrap(), xml, &namespaces()).unwrap();
        Ok(Some((serde_json::from_value(value).unwrap(), kept)))
    }

    fn replaced(xml: &str, pairs: &[(&str, &str)]) -> String {
        pairs.iter().fold(xml.to_owned(), |xml, (from, to)| {
            assert!(xml.contains(from), "{from}");
            xml.replace(from, to)
        })
    }

    #[test]
    fn a_size_changes_both_copies_and_nothing_else() {
        let (shape, xml) = changed(SHAPE, r#"{"width":2743200}"#).unwrap().unwrap();
        assert_eq!(shape.size.width, 2_743_200.0);
        assert_eq!(
            xml,
            replaced(
                SHAPE,
                &[
                    (r#"cx="1828800""#, r#"cx="2743200""#),
                    ("<wp14:pctWidth>40000<", "<wp14:pctWidth>0<"),
                    ("width:2in", "width:216pt"),
                    ("mso-width-percent:400", "mso-width-percent:0"),
                    (r#" o:gfxdata="AAAA""#, ""),
                ]
            )
        );
    }

    #[test]
    fn a_height_leaves_a_width_in_percent_alone() {
        let (_, xml) = changed(SHAPE, r#"{"height":1371600}"#).unwrap().unwrap();
        for kept in [
            "<wp14:pctWidth>40000<",
            "width:2in",
            "mso-width-percent:400",
        ] {
            assert!(xml.contains(kept), "{kept}: {xml}");
        }
        assert!(xml.contains("height:108pt"), "{xml}");
    }

    #[test]
    fn a_size_is_whole_and_ends_the_one_in_percent_in_both_copies() {
        let (_, whole) = changed(SHAPE, r#"{"width":1828850}"#).unwrap().unwrap();
        let (_, near) = changed(SHAPE, r#"{"width":1828850.4,"position":{"x":914400.4}}"#)
            .unwrap()
            .unwrap();
        assert_eq!(near, whole);
        for part in [
            r#"cx="1828850""#,
            "<wp14:pctWidth>0<",
            "width:2in",
            "mso-width-percent:0",
        ] {
            assert!(whole.contains(part), "{part}: {whole}");
        }
        let (_, filled) = changed(SHAPE, r#"{"width":1828800.4,"fill":"FF0000"}"#)
            .unwrap()
            .unwrap();
        for part in ["<wp14:pctWidth>40000<", "mso-width-percent:400"] {
            assert!(filled.contains(part), "{part}: {filled}");
        }
        assert!(changed(SHAPE, r#"{"width":0.4}"#).is_err());
    }

    #[test]
    fn a_shape_placed_in_percent_is_refused() {
        let place = r#"<wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH>"#;
        let percent = r#"<wp:positionH relativeFrom="margin"><wp14:pctPosHOffset>20000</wp14:pctPosHOffset></wp:positionH>"#;
        let choice = format!(
            r#"<mc:AlternateContent><mc:Choice Requires="wp14">{percent}</mc:Choice><mc:Fallback>{place}</mc:Fallback></mc:AlternateContent>"#
        );
        for axis in [percent, &choice] {
            let xml = replaced(SHAPE, &[(place, axis)]);
            for change in [
                r#"{"wrap":"square"}"#,
                r#"{"position":{"y":127000}}"#,
                r#"{"position":{"x":127000}}"#,
                r#"{"fill":"FF0000"}"#,
            ] {
                let error = changed(&xml, change).err().unwrap().to_string();
                assert!(error.contains("placed in percent"), "{error}");
            }
        }
    }

    #[test]
    fn a_place_and_wrap_change_both_copies() {
        let change = r#"{"position":{"x":1270000,"horizontalFrom":"margin"},"wrap":"square"}"#;
        let (shape, xml) = changed(SHAPE, change).unwrap().unwrap();
        let position = shape.position.unwrap();
        assert_eq!(position.horizontal.relative_to, "margin");
        assert_eq!(position.vertical.pos_offset, Some(99_695.0));
        assert_eq!(shape.wrap.unwrap().wrap_type, "square");
        for part in [
            r#"<wp:positionH relativeFrom="margin"><wp:posOffset>1270000</wp:posOffset></wp:positionH>"#,
            r#"<wp:wrapSquare wrapText="bothSides"/>"#,
            "margin-left:100pt;margin-top:7.85pt;width:2in;height:1in;z-index:251659264",
            "mso-position-horizontal-relative:margin",
            r#"<w10:wrap type="square" anchorx="margin"/></v:rect>"#,
        ] {
            assert!(xml.contains(part), "{part}: {xml}");
        }
        let (_, xml) = changed(SHAPE, r#"{"wrap":"behind"}"#).unwrap().unwrap();
        assert!(xml.contains(r#"behindDoc="1""#), "{xml}");
        assert!(xml.contains("z-index:-251657216"), "{xml}");
        assert!(!xml.contains("w10:wrap"), "{xml}");
    }

    #[test]
    fn a_fill_and_outline_change_both_copies() {
        let change = r##"{"fill":"#ffc000","outline":{"width":25400,"dash":"dash"}}"##;
        let (shape, xml) = changed(SHAPE, change).unwrap().unwrap();
        assert_eq!(
            xml,
            replaced(
                SHAPE,
                &[
                    (
                        "<a:effectLst>",
                        r#"<a:solidFill><a:srgbClr val="FFC000"/></a:solidFill><a:ln w="25400"><a:prstDash val="dash"/></a:ln><a:effectLst>"#
                    ),
                    ("#4472c4 [3204]", "#ffc000"),
                    (r#"strokeweight="1pt""#, r#"strokeweight="2pt""#),
                    ("<v:textbox>", r#"<v:stroke dashstyle="dash"/><v:textbox>"#),
                    (r#" o:gfxdata="AAAA""#, ""),
                ]
            )
        );
        let read = shape_properties(&shape);
        assert_eq!(read["fill"], "FFC000");
        assert_eq!(read["outline"]["color"], "accent1");
        let (shape, xml) = changed(SHAPE, r#"{"fill":null,"outline":null}"#)
            .unwrap()
            .unwrap();
        let read = shape_properties(&shape);
        assert!(read["fill"].is_null() && read["outline"].is_null());
        assert!(xml.contains("<a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst>"));
        assert!(xml.contains(r#"filled="f" stroked="f""#), "{xml}");
    }

    #[test]
    fn a_shape_moves_into_the_line_and_back() {
        let (shape, xml) = changed(SHAPE, r#"{"position":null}"#).unwrap().unwrap();
        assert!(shape.position.is_none() && shape.wrap.is_none());
        assert!(xml.contains(r#"<wp:inline distT="0" distB="0" distL="0" distR="0" wp14:anchorId="5C1B1F2A" wp14:editId="0A0B0C0D"><wp:extent "#), "{xml}");
        assert!(
            !xml.contains("sizeRelH") && !xml.contains("wp:wrap"),
            "{xml}"
        );
        assert!(xml.contains("mso-position-horizontal-relative:char"));
        assert!(!xml.contains("mso-width-percent"), "{xml}");
        assert!(xml.contains("<w10:anchorlock/></v:rect>"), "{xml}");
        let (shape, back) = changed(&xml, r#"{"position":{"x":12700}}"#)
            .unwrap()
            .unwrap();
        assert_eq!(shape.wrap.unwrap().wrap_type, "inFront");
        assert!(!back.contains("anchorlock"), "{back}");
        assert!(back.contains("position:absolute;"), "{back}");
        assert!(back.contains("margin-left:1pt"), "{back}");
        for order in [
            "<wp:simplePos ",
            "<wp:extent ",
            "<wp:wrapNone/>",
            "<wp:docPr ",
        ]
        .map(|name| back.find(name).unwrap())
        .windows(2)
        {
            assert!(order[0] < order[1], "{back}");
        }
    }

    #[test]
    fn a_line_keeps_its_start_and_direction() {
        let line = replaced(
            SHAPE,
            &[
                (r#"prst="rect""#, r#"prst="line""#),
                ("<a:xfrm>", r#"<a:xfrm flipV="1">"#),
                ("<v:rect ", "<v:line "),
                ("</v:rect>", "</v:line>"),
                (
                    "position:absolute;margin-left:1in;margin-top:7.85pt;width:2in;height:1in",
                    "position:absolute;flip:y",
                ),
                (
                    r#" o:gfxdata="AAAA""#,
                    r#" from="1in,7.85pt" to="216pt,79.85pt""#,
                ),
            ],
        );
        let change = r#"{"height":0,"outline":{"endArrow":"triangle"}}"#;
        let (shape, xml) = changed(&line, change).unwrap().unwrap();
        assert_eq!(shape.transform.unwrap().flip_v, Some(true));
        assert!(
            xml.contains(r#"from="72pt,7.85pt" to="216pt,7.85pt""#),
            "{xml}"
        );
        assert!(xml.contains(r#"<v:stroke endarrow="block"/>"#), "{xml}");
        assert!(xml.contains(r#"<a:ln><a:tailEnd type="triangle"/></a:ln>"#));
        assert!(changed(&line, r#"{"fill":"FF0000"}"#).is_err());
    }

    #[test]
    fn the_values_it_reads_change_nothing() {
        let shape = serde_json::from_value(model(SHAPE)).unwrap();
        let mut read = shape_properties(&shape);
        assert_eq!(read["preset"], "rect");
        assert_eq!(read["fill"], "accent1");
        for key in ["id", "preset", "outline"] {
            read.as_object_mut().unwrap().remove(key);
        }
        assert!(changed(SHAPE, &read.to_string()).unwrap().is_none());
        assert!(changed(SHAPE, "{}").unwrap().is_none());
    }

    #[test]
    fn an_older_stroke_does_not_override_the_new_outline() {
        let stroke = |attributes: &str| {
            SHAPE.replace(
                "<v:textbox>",
                &format!("<v:stroke{attributes}/><v:textbox>"),
            )
        };
        let own = stroke(
            r#" on="f" color="red" opacity=".5" weight="3pt" miterlimit="4" joinstyle="miter""#,
        );
        let change = r#"{"outline":{"color":"00B050","width":25400}}"#;
        let (_, xml) = changed(&own, change).unwrap().unwrap();
        assert!(
            xml.contains(r#"<v:stroke miterlimit="4" joinstyle="miter"/>"#),
            "{xml}"
        );
        assert!(
            xml.contains(r##"strokecolor="#00b050" strokeweight="2pt""##),
            "{xml}"
        );

        let (_, xml) = changed(&own, r#"{"outline":{"dash":"dash"}}"#)
            .unwrap()
            .unwrap();
        assert!(
            xml.contains(r#"color="red" opacity=".5" weight="3pt""#),
            "{xml}"
        );

        let line = r#"<a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill></a:ln><a:effectLst>"#;
        let see_through = stroke(r#" opacity=".5""#).replacen("<a:effectLst>", line, 1);
        for (change, kept) in [
            (r#"{"outline":{"width":25400,"dash":"dash"}}"#, true),
            (r#"{"outline":{"color":"00B050"}}"#, false),
        ] {
            let (_, xml) = changed(&see_through, change).unwrap().unwrap();
            assert_eq!(xml.contains(r#"opacity=".5""#), kept, "{xml}");
            assert_eq!(xml.contains(r#"<a:alpha val="50000"/>"#), kept, "{xml}");
        }

        let (_, xml) = changed(&stroke(r#" on="t" color="red""#), r#"{"outline":null}"#)
            .unwrap()
            .unwrap();
        assert!(
            xml.contains(r#"stroked="f""#) && !xml.contains(r#"on="t""#),
            "{xml}"
        );
    }

    #[test]
    fn a_themed_outline_takes_the_width_it_reads_as() {
        assert_eq!(model(SHAPE)["outline"]["width"], 9_525.0);
        let (_, xml) = changed(SHAPE, r#"{"outline":{"width":9525}}"#)
            .unwrap()
            .unwrap();
        assert!(xml.contains(r#"<a:ln w="9525"/>"#), "{xml}");
        assert!(
            xml.contains(r#"strokeweight="0.75pt""#) || xml.contains(r#"strokeweight=".75pt""#),
            "{xml}"
        );
        assert!(xml.contains(r##"strokecolor="#1f3763 [1604]""##), "{xml}");
    }

    #[test]
    fn a_new_shape_changes_without_xml_of_its_own() {
        let shape = crate::shape_draft::parse_shape_draft(
            r#"{"preset":"rect","width":914400,"height":914400,"text":"Kept"}"#,
        )
        .unwrap();
        let value = serde_json::to_value(shape).unwrap();
        let change = parse_shape_change(r#"{"width":1000000,"position":{"y":5}}"#).unwrap();
        let next = change_shape(&value, None, &change).unwrap().unwrap();
        assert_eq!(next["size"]["width"], 1_000_000.0);
        assert_eq!(next["position"]["vertical"]["posOffset"], 5.0);
        assert_eq!(next["textBody"], value["textBody"]);
        assert!(next.get("drawingXml").is_none());
    }

    #[test]
    fn another_edit_outdates_the_kept_xml() {
        let write = |shape: &Shape| {
            let mut context = SerializerContext::new(&SerializerDeterminism {
                seed: "0".repeat(64),
                now: "2026-01-01T00:00:00.000Z".to_owned(),
            })
            .unwrap();
            super::super::run::serialize_shape_content(shape, &mut context).unwrap()
        };
        let text = |text: &str| {
            let draft = json!({"preset": "rect", "width": 1, "height": 1, "text": text});
            let draft = crate::shape_draft::parse_shape_draft(&draft.to_string()).unwrap();
            serde_json::to_value(draft).unwrap()["textBody"].take()
        };
        let mut value = model(SHAPE);
        value["textBody"] = text("Text");
        let source = closed(SHAPE, &namespaces()).unwrap();
        let change = parse_shape_change(r#"{"width":2743200}"#).unwrap();
        let value = change_shape(&value, Some(&source), &change)
            .unwrap()
            .unwrap();
        let shape: Shape = serde_json::from_value(value.clone()).unwrap();
        assert!(shape.drawing_xml.is_none());
        assert_eq!(write(&shape), kept_shape_source(&value).unwrap());

        let mut retyped = value;
        retyped["textBody"] = text("Retyped");
        let change = parse_shape_change(r#"{"width":5}"#).unwrap();
        let error = change_shape(&retyped, None, &change).unwrap_err();
        assert!(error.to_string().contains("in another way"), "{error}");
        let xml = write(&serde_json::from_value(retyped).unwrap());
        assert!(
            xml.contains(">Retyped<") && !xml.contains(">Text<"),
            "{xml}"
        );
    }

    #[test]
    fn refuses_what_it_cannot_keep_whole() {
        for change in [
            "",
            r#"{"preset":"ellipse"}"#,
            r#"{"width":0}"#,
            r#"{"width":30000000}"#,
            r#"{"fill":"red"}"#,
            r#"{"wrap":"tight"}"#,
            r#"{"position":null,"wrap":"square"}"#,
            r#"{"position":{"x":1,"horizontalFrom":"line"}}"#,
            r#"{"outline":{"endArrow":"triangle"}}"#,
            r#"{"outline":{"width":0}}"#,
        ] {
            let error = changed(SHAPE, change).expect_err(change).to_string();
            assert!(error.starts_with("invalid shape: "), "{change}: {error}");
        }
        for (from, to) in [
            ("<v:rect ", "<v:group "),
            ("</v:textbox>", "</v:textbox><v:imagedata/>"),
            ("<w:pict>", "<w:pict><v:oval/>"),
        ] {
            let xml = replaced(SHAPE, &[(from, to), ("</v:rect>", "</v:rect>")]).replace(
                if from == "<v:rect " {
                    "</v:rect>"
                } else {
                    "\0"
                },
                "</v:group>",
            );
            let error = changed(&xml, r#"{"width":5}"#).err().unwrap().to_string();
            assert!(error.contains("older copy"), "{error}");
        }
        let empty = SHAPE.split("<mc:Fallback>").next().unwrap().to_owned()
            + "<mc:Fallback/></mc:AlternateContent>";
        assert!(changed(&empty, r#"{"width":5}"#).unwrap().is_some());
    }

    #[test]
    fn a_source_must_match_the_shape() {
        let mut shape: Shape = serde_json::from_value(model(SHAPE)).unwrap();
        let part = part(&format!("{SHAPE}</w:r><w:r>{SHAPE}"));
        assert_eq!(
            find_shape_sources(&part, 0..part.len(), &shape).found.len(),
            2
        );
        shape.size.width = 1.0;
        let sources = find_shape_sources(&part, 0..part.len(), &shape);
        assert!(sources.found.is_empty() && sources.differs);
        shape.name = Some("Other".to_owned());
        let sources = find_shape_sources(&part, 0..part.len(), &shape);
        assert!(sources.found.is_empty() && !sources.differs);
    }
}
