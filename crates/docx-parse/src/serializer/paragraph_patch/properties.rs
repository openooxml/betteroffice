use std::collections::{BTreeMap, BTreeSet};

use serde_json::Value;

use crate::paragraph_identity::W14_NAMESPACE as W14;
use crate::paragraph_patch::{AttrDeltaV1, Attrs, PatchErrorCode, SlotV1};
use crate::serializer::xml_writer::{XmlWriter, escape_xml, int_attr};

use super::lower::{Node, WORD, Xml};
use super::{Failure, apply_bytes};

pub(super) const RANK_R: &[&str] = &[
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange",
    "glow",
    "shadow14",
    "reflection",
    "textOutline",
    "textFill",
    "scene3d",
    "props3d",
    "ligatures",
    "numForm",
    "numSpacing",
    "stylisticSets",
    "cntxtAlts",
];
pub(super) const RANK_P: &[&str] = &[
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
];

#[derive(Default)]
struct Change {
    remove: bool,
    attributes: BTreeMap<&'static str, Option<String>>,
    children: BTreeMap<&'static str, Change>,
}

fn normalized_run_attrs(attrs: &Attrs) -> Attrs {
    let mut result = attrs.clone();
    if let Some(value @ Value::String(_)) = result.get("highlight") {
        let value = serde_json::json!({"color": value});
        result.insert("highlight".to_owned(), value);
    }
    if let Some(Value::Object(underline)) = result.get_mut("underline")
        && let Some(value @ Value::String(_)) = underline.get("color")
    {
        let value = serde_json::json!({"rgb": value});
        underline.insert("color".to_owned(), value);
    }
    result
}

pub(super) fn restyle_run_deltas(
    source: &str,
    deltas: &[AttrDeltaV1],
    seeded: &Attrs,
    previous: &Attrs,
    next: &Attrs,
) -> Result<Vec<AttrDeltaV1>, Failure> {
    let direct = if source.is_empty() {
        serde_json::json!({})
    } else {
        super::verify::formatting(source, false)?
    };
    let mut seeded = normalized_run_attrs(seeded);
    let previous = normalized_run_attrs(previous);
    let next = normalized_run_attrs(next);
    for key in ["boldCs", "italicCs"] {
        if !seeded.contains_key(key)
            && let Some(value @ Value::Bool(_)) = direct.get(key).or_else(|| previous.get(key))
        {
            seeded.insert(key.to_owned(), value.clone());
        }
    }
    let authored = |path: &[String]| {
        let has = |key: &str| direct.get(key).is_some_and(|value| !value.is_null());
        match path.first().map(String::as_str) {
            Some("fontSize") => match path.get(1).map(String::as_str) {
                Some("size") => has("fontSize"),
                Some("sizeCs") => has("fontSizeCs"),
                _ => has("fontSize") || has("fontSizeCs"),
            },
            Some("fontFamily") if path.len() > 1 => direct
                .get("fontFamily")
                .and_then(|font| font.get(&path[1]))
                .is_some_and(|value| !value.is_null()),
            Some("characterSpacing") => match path.get(1).map(String::as_str) {
                Some(field @ ("spacing" | "position" | "scale" | "kerning")) => has(field),
                _ => ["spacing", "position", "scale", "kerning"]
                    .iter()
                    .any(|field| has(field)),
            },
            Some("textColor") => has("color"),
            Some("typography") => match path.get(1).map(String::as_str) {
                Some(field @ ("ligatures" | "contextualAlternates")) => has(field),
                _ => has("ligatures") || has("contextualAlternates"),
            },
            Some("strike" | "doubleStrike") => has("strike") || has("doubleStrike"),
            Some("superscript" | "subscript") => has("vertAlign"),
            Some("highlight") => has("highlight") || has("shading"),
            Some(key) => has(key),
            None => true,
        }
    };
    let mut direct_deltas = Vec::new();
    for delta in deltas {
        expand(delta, &mut |path, after| {
            let before = attr_at(&seeded, path);
            if authored(path) || before != attr_at(&previous, path) || after != attr_at(&next, path)
            {
                let slot = |value: Option<&Value>| {
                    value.map_or(SlotV1::Missing, |value| SlotV1::Present {
                        value: value.clone(),
                    })
                };
                direct_deltas.push(AttrDeltaV1 {
                    path: path.to_vec(),
                    before: slot(before),
                    after: slot(after),
                });
            }
            Ok(())
        })?;
    }
    Ok(direct_deltas)
}

pub(super) fn run_properties(
    source: &str,
    deltas: &[AttrDeltaV1],
    inherit: &Attrs,
    target: &Attrs,
    current: bool,
) -> Result<String, Failure> {
    if deltas.is_empty() {
        return Ok(source.to_owned());
    }
    let mut changes = Change::default();
    for delta in deltas {
        #[cfg(test)]
        super::work::add(1);
        let key = delta.path.first().map(String::as_str).unwrap_or_default();
        if matches!(key, "ins" | "del" | "insertion" | "deletion" | "hyperlink") {
            let kind = if key == "hyperlink" {
                "hyperlink"
            } else {
                "tc"
            };
            return Err(Failure::structure(format!("{kind}: live {key} mutation")));
        }
        if key == "language" {
            continue;
        }
        if !matches!(
            key,
            "bold"
                | "italic"
                | "boldCs"
                | "italicCs"
                | "underline"
                | "strike"
                | "doubleStrike"
                | "textColor"
                | "highlight"
                | "fontSize"
                | "fontFamily"
                | "characterSpacing"
                | "typography"
                | "superscript"
                | "subscript"
                | "allCaps"
                | "smallCaps"
                | "hidden"
        ) {
            return Err(unsupported(&delta.path));
        }
        expand(delta, &mut |path, after| {
            run_leaf(path, after, inherit, target, &mut changes, current)
        })?;
    }
    if changes.children.contains_key("color")
        && let Some(color) = target.get("textColor")
        && ["themeColor", "themeTint", "themeShade"]
            .iter()
            .any(|key| color.get(key).is_some_and(|value| !value.is_null()))
    {
        let value = string(color.get("rgb").filter(|value| !value.is_null()))?
            .filter(|value| !value.is_empty())
            .unwrap_or_else(|| "auto".to_owned());
        set(&mut changes, "color", "w:val", Some(value));
    }
    let highlight_changed = deltas
        .iter()
        .any(|delta| delta.path.first().is_some_and(|key| key == "highlight"));
    if highlight_changed && !hex_highlight(target) && !source.is_empty() {
        let xml = property_xml(source)?;
        if let Some(at) = xml.child(0, "shd")?
            && xml.nodes[at]
                .attr(source, "w:val")
                .is_none_or(|value| value == "clear")
        {
            set(&mut changes, "shd", "w:fill", None);
            set(&mut changes, "shd", "w:themeFill", None);
            set(&mut changes, "shd", "w:themeFillTint", None);
            set(&mut changes, "shd", "w:themeFillShade", None);
            if xml.nodes[at].attr(source, "w:val").is_none() {
                set(&mut changes, "shd", "w:val", Some("clear".to_owned()));
            }
        }
    }
    let output = write_container(source, "rPr", &changes)?;
    let slots = language_slots(deltas)?;
    if slots.is_empty() {
        return without_empty_container(output);
    }
    without_empty_container(super::language::run_language(
        &output,
        &BTreeMap::from([
            ("w".to_owned(), WORD.to_owned()),
            ("w14".to_owned(), W14.to_owned()),
        ]),
        &slots,
    )?)
}

pub(super) fn turn_off_twin(source: &str, child: &'static str, inherited: bool) -> Option<String> {
    let xml = property_xml(source).ok()?;
    if let Some(at) = xml.child(0, child).ok()? {
        let node = &xml.nodes[at];
        if !node.children.is_empty() {
            return None;
        }
        if !node.attributes.is_empty() {
            let value = node.attr(source, "w:val")?;
            if node.attributes.len() != 1 || crate::xml::parse_on_off(&value) != Some(true) {
                return None;
            }
        }
    } else if !inherited {
        return None;
    }
    let mut change = Change::default();
    change.attributes.insert("w:val", Some("0".to_owned()));
    write_child(source, "rPr", child, &change).ok()
}

pub(super) fn paragraph_properties(
    source: &str,
    deltas: &[AttrDeltaV1],
    inherit: &Attrs,
    target: &Attrs,
    seed_inherit: &Attrs,
    current: bool,
) -> Result<String, Failure> {
    if deltas.is_empty() {
        return Ok(source.to_owned());
    }
    let restyle = deltas
        .iter()
        .any(|delta| delta.path.first().is_some_and(|key| key == "pStyle"));
    let mut changes = Change::default();
    for delta in deltas {
        let key = delta.path.first().map(String::as_str).unwrap_or_default();
        if key == "language" {
            continue;
        }
        if restyle && key != "pStyle" {
            let list_indent = matches!(
                key,
                "indentLeft"
                    | "indentFirstLine"
                    | "hangingIndent"
                    | "indentLeftChars"
                    | "indentFirstLineChars"
                    | "hangingIndentChars"
            );
            if present_slot(&delta.after) == attr_at(inherit, &delta.path)
                && (present_slot(&delta.before) == attr_at(seed_inherit, &delta.path)
                    || list_indent)
            {
                continue;
            }
            return Err(unsupported(&delta.path));
        }
        if key == "pStyle" {
            if delta.path.len() != 1 {
                return Err(unsupported(&delta.path));
            }
            match slot(&delta.after) {
                Some(value) => set(&mut changes, "pStyle", "w:val", string(Some(value))?),
                None => {
                    changes.children.entry("pStyle").or_default().remove = true;
                }
            }
            continue;
        }
        if !matches!(
            key,
            "alignment"
                | "outlineLevel"
                | "spaceBefore"
                | "spaceAfter"
                | "spaceBeforeLines"
                | "spaceAfterLines"
                | "beforeAutospacing"
                | "afterAutospacing"
                | "lineSpacing"
                | "lineSpacingRule"
                | "indentLeft"
                | "indentRight"
                | "indentFirstLine"
                | "hangingIndent"
                | "indentLeftChars"
                | "indentRightChars"
                | "indentFirstLineChars"
                | "hangingIndentChars"
                | "keepNext"
                | "keepLines"
                | "widowControl"
                | "pageBreakBefore"
                | "contextualSpacing"
        ) {
            return Err(unsupported(&delta.path));
        }
        expand(delta, &mut |path, after| {
            paragraph_leaf(path, after, inherit, target, &mut changes, current)
        })?;
    }
    let output = write_container(source, "pPr", &changes)?;
    let slots = language_slots(deltas)?;
    if slots.is_empty() || (output.is_empty() && slots.values().all(Value::is_null)) {
        return Ok(output);
    }
    let source = if output.is_empty() {
        "<w:pPr></w:pPr>"
    } else {
        &output
    };
    super::language::path_language(
        source,
        &BTreeMap::from([("w".to_owned(), WORD.to_owned())]),
        &["rPr"],
        &slots,
    )
}

fn language_slots(deltas: &[AttrDeltaV1]) -> Result<serde_json::Map<String, Value>, Failure> {
    let mut slots = serde_json::Map::new();
    for delta in deltas
        .iter()
        .filter(|delta| delta.path.first().is_some_and(|key| key == "language"))
    {
        expand(delta, &mut |path, after| {
            let key = match path.get(1).map(String::as_str) {
                Some("latin" | "val") => "lang",
                Some("eastAsia") => "eastAsia",
                Some("bidi") => "bidi",
                _ => return Err(unsupported(path)),
            };
            if path.len() != 2 {
                return Err(unsupported(path));
            }
            slots.insert(key.to_owned(), after.cloned().unwrap_or(Value::Null));
            Ok(())
        })?;
    }
    Ok(slots)
}

pub(super) fn language_only(patch: &crate::paragraph_patch::ParagraphPatchV1) -> bool {
    patch.text_edits.is_empty()
        && patch
            .run_edits
            .iter()
            .flat_map(|edit| &edit.deltas)
            .chain(&patch.para_deltas)
            .all(|delta| delta.path.first().is_some_and(|key| key == "language"))
}

pub(super) fn expand(
    delta: &AttrDeltaV1,
    emit: &mut impl FnMut(&[String], Option<&Value>) -> Result<(), Failure>,
) -> Result<(), Failure> {
    fn walk(
        path: &mut Vec<String>,
        before: Option<&Value>,
        after: Option<&Value>,
        emit: &mut impl FnMut(&[String], Option<&Value>) -> Result<(), Failure>,
    ) -> Result<(), Failure> {
        if before == after {
            return Ok(());
        }
        if path.len() == 2 && path[0] == "underline" && path[1] == "color" {
            let normalize = |value: Option<&Value>| {
                value.map(|value| {
                    if value.is_string() {
                        serde_json::json!({"rgb": value})
                    } else {
                        value.clone()
                    }
                })
            };
            let before = normalize(before);
            let after = normalize(after);
            return walk_object(path, before.as_ref(), after.as_ref(), emit);
        }
        if before.is_some_and(Value::is_object) || after.is_some_and(Value::is_object) {
            walk_object(path, before, after, emit)
        } else {
            emit(path, after.filter(|value| !value.is_null()))
        }
    }
    fn walk_object(
        path: &mut Vec<String>,
        before: Option<&Value>,
        after: Option<&Value>,
        emit: &mut impl FnMut(&[String], Option<&Value>) -> Result<(), Failure>,
    ) -> Result<(), Failure> {
        let mut keys = BTreeSet::new();
        for value in [before, after].into_iter().flatten() {
            if let Some(object) = value.as_object() {
                keys.extend(object.keys());
            } else if !value.is_null() {
                return Err(conflict("object changed type"));
            }
        }
        for key in keys {
            path.push(key.clone());
            walk(
                path,
                before.and_then(|value| value.get(key)),
                after.and_then(|value| value.get(key)),
                emit,
            )?;
            path.pop();
        }
        Ok(())
    }
    if delta.path.first().is_some_and(|key| key == "highlight") && delta.path.len() == 1 {
        for value in [slot(&delta.before), slot(&delta.after)]
            .into_iter()
            .flatten()
        {
            if let Some(object) = value.as_object()
                && object.keys().any(|key| key != "color")
            {
                return Err(unsupported(&delta.path));
            }
        }
        let after = slot(&delta.after)
            .map(|value| value.get("color").unwrap_or(value))
            .filter(|value| !value.is_null());
        return emit(&["highlight".to_owned(), "color".to_owned()], after);
    }
    walk(
        &mut delta.path.clone(),
        slot(&delta.before),
        slot(&delta.after),
        emit,
    )
}

fn attr_at<'a>(attrs: &'a Attrs, path: &[String]) -> Option<&'a Value> {
    attrs
        .get(&path[0])
        .and_then(|value| {
            path[1..]
                .iter()
                .try_fold(value, |value, key| value.get(key.as_str()))
        })
        .filter(|value| !value.is_null())
}

fn present_slot(value: &SlotV1) -> Option<&Value> {
    slot(value).filter(|value| !value.is_null())
}

pub(super) fn slot(slot: &SlotV1) -> Option<&Value> {
    match slot {
        SlotV1::Missing => None,
        SlotV1::Present { value } => Some(value),
    }
}

fn conflict(detail: impl Into<String>) -> Failure {
    Failure::new(PatchErrorCode::PropertyConflict, detail)
}

fn unsupported(path: &[String]) -> Failure {
    Failure::new(
        PatchErrorCode::UnsupportedKey,
        format!("key:{} unsupported property", path.join(".")),
    )
}

fn string(value: Option<&Value>) -> Result<Option<String>, Failure> {
    value
        .map(|value| {
            value
                .as_str()
                .filter(|value| super::valid_xml_text(value))
                .map(str::to_owned)
                .ok_or_else(|| conflict("expected XML string property"))
        })
        .transpose()
}

fn number(value: Option<&Value>) -> Result<Option<String>, Failure> {
    value
        .map(|value| {
            let number = value
                .as_f64()
                .ok_or_else(|| conflict("expected number property"))?;
            if number.fract() != 0.0 {
                return Err(conflict("property needs an integer value"));
            }
            Ok(int_attr(Some(number)))
        })
        .transpose()
}

fn set(changes: &mut Change, child: &'static str, attr: &'static str, value: Option<String>) {
    changes
        .children
        .entry(child)
        .or_default()
        .attributes
        .insert(attr, value);
}

fn flag(
    changes: &mut Change,
    child: &'static str,
    value: Option<&Value>,
    inherited: Option<&Value>,
    current: bool,
) -> Result<(), Failure> {
    if value.is_some_and(|value| !value.is_boolean()) {
        return Err(conflict("expected boolean property"));
    }
    let default = flag_default(child);
    let on = value.and_then(Value::as_bool).unwrap_or(default);
    let inherited_on = inherited.and_then(Value::as_bool).unwrap_or(default);
    let change = changes.children.entry(child).or_default();
    if current && on == inherited_on {
        change.remove = true;
    } else {
        change
            .attributes
            .insert("w:val", (!on).then(|| "0".to_owned()));
    }
    Ok(())
}

/// The value an on/off property takes where neither the paragraph nor its styles set it.
fn flag_default(child: &str) -> bool {
    child == "widowControl"
}

/// Removes `child`, together with the attributes named in `attributes`, so the run takes the
/// value its styles give.
fn inherit_child(changes: &mut Change, child: &'static str, attributes: &[&'static str]) {
    let change = changes.children.entry(child).or_default();
    change.remove = true;
    for attribute in attributes {
        change.attributes.insert(attribute, None);
    }
}

fn present(value: Option<&Value>) -> Option<&Value> {
    value.filter(|value| !value.is_null())
}

fn same_value(left: Option<&Value>, right: Option<&Value>) -> bool {
    match (left, right) {
        (Some(Value::Number(left)), Some(Value::Number(right))) => left.as_f64() == right.as_f64(),
        (Some(Value::Object(left)), Some(Value::Object(right))) => left
            .keys()
            .chain(right.keys())
            .all(|key| same_value(present(left.get(key)), present(right.get(key)))),
        _ => left == right,
    }
}

/// `output` without a run-properties container that holds nothing.
fn without_empty_container(output: String) -> Result<String, Failure> {
    if output.is_empty() {
        return Ok(output);
    }
    let xml = property_xml(&output)?;
    let root = &xml.nodes[0];
    let hollow = root.empty || output[root.open.end..root.close.start].trim().is_empty();
    if root.children.is_empty() && root.attributes.is_empty() && hollow {
        Ok(String::new())
    } else {
        Ok(output)
    }
}

/// Whether `attrs` give a highlight in hex, which is written as a shading fill.
fn hex_highlight(attrs: &Attrs) -> bool {
    attrs
        .get("highlight")
        .and_then(|value| value.get("color").unwrap_or(value).as_str())
        .is_some_and(|value| value.starts_with('#'))
}

fn strike_flags(value: Option<&Value>) -> (bool, bool) {
    let double = value
        .and_then(|value| value.get("double"))
        .and_then(Value::as_bool)
        .unwrap_or(false);
    let enabled = value.is_some_and(|value| !value.is_null() && value != &Value::Bool(false));
    (enabled && !double, enabled && double)
}

fn run_leaf(
    path: &[String],
    value: Option<&Value>,
    inherit: &Attrs,
    target: &Attrs,
    changes: &mut Change,
    current: bool,
) -> Result<(), Failure> {
    let key = path.first().map(String::as_str).unwrap_or_default();
    let flag_child = match key {
        "bold" => Some("b"),
        "italic" => Some("i"),
        "boldCs" => Some("bCs"),
        "italicCs" => Some("iCs"),
        "allCaps" => Some("caps"),
        "smallCaps" => Some("smallCaps"),
        "hidden" => Some("vanish"),
        _ => None,
    };
    if let Some(child) = flag_child {
        if path.len() != 1 {
            return Err(unsupported(path));
        }
        return flag(changes, child, value, inherit.get(key), current);
    }
    let same_as_style = |key: &str| {
        if !current {
            return false;
        }
        let normalized = |attrs: &Attrs| {
            let single: Attrs = attrs
                .get(key)
                .map(|value| (key.to_owned(), value.clone()))
                .into_iter()
                .collect();
            normalized_run_attrs(&single)
                .remove(key)
                .filter(|value| !value.is_null())
        };
        same_value(normalized(target).as_ref(), normalized(inherit).as_ref())
    };
    match key {
        "textColor" if same_as_style(key) => {
            inherit_child(
                changes,
                "color",
                &["w:val", "w:themeColor", "w:themeTint", "w:themeShade"],
            );
            return Ok(());
        }
        "underline" if same_as_style(key) => {
            inherit_child(
                changes,
                "u",
                &[
                    "w:val",
                    "w:color",
                    "w:themeColor",
                    "w:themeTint",
                    "w:themeShade",
                ],
            );
            return Ok(());
        }
        "highlight" if !hex_highlight(target) && same_as_style(key) => {
            inherit_child(changes, "highlight", &["w:val"]);
            return Ok(());
        }
        _ => {}
    }
    let mut inherited_leaf = inherit.get(key);
    for field in &path[1..] {
        inherited_leaf = inherited_leaf.and_then(|value| value.get(field));
    }
    let from_style = current
        && present(value).is_some()
        && matches!(key, "fontFamily" | "fontSize" | "characterSpacing")
        && same_value(present(value), present(inherited_leaf));
    if value.is_none()
        && matches!(
            key,
            "fontFamily" | "fontSize" | "textColor" | "characterSpacing"
        )
        && present(inherited_leaf).is_some()
    {
        return Err(conflict(format!(
            "unrepresentable reset {}",
            path.join(".")
        )));
    }
    let value = if from_style { None } else { value };
    match key {
        "fontFamily" if path.len() == 2 => {
            let (attr, theme) = match path[1].as_str() {
                "ascii" => ("w:ascii", Some("w:asciiTheme")),
                "hAnsi" => ("w:hAnsi", Some("w:hAnsiTheme")),
                "eastAsia" => ("w:eastAsia", Some("w:eastAsiaTheme")),
                "cs" => ("w:cs", Some("w:cstheme")),
                "asciiTheme" => ("w:asciiTheme", None),
                "hAnsiTheme" => ("w:hAnsiTheme", None),
                "eastAsiaTheme" => ("w:eastAsiaTheme", None),
                "csTheme" => ("w:cstheme", None),
                _ => return Err(unsupported(path)),
            };
            set(changes, "rFonts", attr, string(value)?);
            if value.is_some()
                && let Some(theme) = theme
            {
                set(changes, "rFonts", theme, None);
            }
        }
        "fontSize" if path.len() == 2 => {
            let child = match path[1].as_str() {
                "size" => "sz",
                "sizeCs" => "szCs",
                _ => return Err(unsupported(path)),
            };
            set(changes, child, "w:val", number(value)?);
        }
        "characterSpacing" if path.len() == 2 => {
            let child = match path[1].as_str() {
                "spacing" => "spacing",
                "position" => "position",
                "scale" => "w",
                "kerning" => "kern",
                _ => return Err(unsupported(path)),
            };
            set(changes, child, "w:val", number(value)?);
        }
        "typography" if path.len() == 2 => {
            let (child, value) = match path[1].as_str() {
                "ligatures" => {
                    let value = string(value)?
                        .map(|value| {
                            crate::formatting::word_ligatures(&value)
                                .map(str::to_owned)
                                .ok_or_else(|| unsupported(path))
                        })
                        .transpose()?;
                    ("ligatures", value)
                }
                "contextualAlternates" => {
                    if value.is_some_and(|value| !value.is_boolean()) {
                        return Err(unsupported(path));
                    }
                    (
                        "cntxtAlts",
                        value.map(|value| {
                            let value = if value == &Value::Bool(true) {
                                "1"
                            } else {
                                "0"
                            };
                            value.to_owned()
                        }),
                    )
                }
                _ => return Err(unsupported(path)),
            };
            if value.is_none() {
                if attr_at(inherit, path).is_some() {
                    let value = if child == "ligatures" { "none" } else { "0" };
                    set(changes, child, "w14:val", Some(value.to_owned()));
                } else {
                    changes.children.entry(child).or_default().remove = true;
                }
            } else {
                set(changes, child, "w14:val", value);
            }
        }
        "textColor" if path.len() == 2 => {
            let attr = match path[1].as_str() {
                "rgb" => "w:val",
                "themeColor" => "w:themeColor",
                "themeTint" => "w:themeTint",
                "themeShade" => "w:themeShade",
                _ => return Err(unsupported(path)),
            };
            set(changes, "color", attr, string(value)?);
        }
        "underline" if path.len() >= 2 => match path[1].as_str() {
            "style" if path.len() == 2 => {
                let value = string(value)?.or_else(|| Some("none".to_owned()));
                set(changes, "u", "w:val", value);
            }
            "color" if path.len() == 2 => set(changes, "u", "w:color", string(value)?),
            "color" if path.len() == 3 => {
                let attr = match path[2].as_str() {
                    "rgb" => "w:color",
                    "themeColor" => "w:themeColor",
                    "themeTint" => "w:themeTint",
                    "themeShade" => "w:themeShade",
                    _ => return Err(unsupported(path)),
                };
                set(changes, "u", attr, string(value)?);
            }
            _ => return Err(unsupported(path)),
        },
        "strike" if path.len() == 1 || (path.len() == 2 && path[1] == "double") => {
            if value.is_some_and(|value| !value.is_boolean()) {
                return Err(unsupported(path));
            }
            let (single, double) = strike_flags(target.get("strike"));
            let (inherited_single, inherited_double) = strike_flags(inherit.get("strike"));
            flag(
                changes,
                "strike",
                Some(&Value::Bool(single)),
                Some(&Value::Bool(inherited_single)),
                current,
            )?;
            flag(
                changes,
                "dstrike",
                Some(&Value::Bool(double)),
                Some(&Value::Bool(inherited_double)),
                current,
            )?;
        }
        "doubleStrike" if path.len() == 1 => {
            flag(changes, "dstrike", value, inherit.get(key), current)?;
        }
        "superscript" | "subscript" if path.len() == 1 => {
            if value.is_some_and(|value| !value.is_boolean()) {
                return Err(unsupported(path));
            }
            let alignment = |attrs: &Attrs| match (
                attrs.get("superscript") == Some(&Value::Bool(true)),
                attrs.get("subscript") == Some(&Value::Bool(true)),
            ) {
                (true, true) => Err(conflict("conflicting vertical alignment")),
                (true, false) => Ok("superscript"),
                (false, true) => Ok("subscript"),
                (false, false) => Ok("baseline"),
            };
            let value = alignment(target)?;
            let inherited = alignment(inherit).unwrap_or("baseline");
            set(
                changes,
                "vertAlign",
                "w:val",
                (!current || value != inherited).then(|| value.to_owned()),
            );
        }
        "highlight" if path.len() == 2 && path[1] == "color" => {
            let color = string(value)?;
            if let Some(hex) = color.as_deref().and_then(|value| value.strip_prefix('#')) {
                if hex.len() != 6 || !hex.bytes().all(|byte| byte.is_ascii_hexdigit()) {
                    return Err(unsupported(path));
                }
                set(changes, "shd", "w:val", Some("clear".to_owned()));
                set(changes, "shd", "w:fill", Some(hex.to_owned()));
                set(changes, "shd", "w:themeFill", None);
                set(changes, "shd", "w:themeFillTint", None);
                set(changes, "shd", "w:themeFillShade", None);
                changes.children.entry("highlight").or_default().remove = true;
            } else {
                if let Some(color) = color.as_deref()
                    && !super::super::run::VALID_HIGHLIGHT_COLORS.contains(&color)
                    && color != "none"
                {
                    return Err(unsupported(path));
                }
                set(
                    changes,
                    "highlight",
                    "w:val",
                    color.or_else(|| Some("none".to_owned())),
                );
            }
        }
        _ => return Err(unsupported(path)),
    }
    Ok(())
}

fn paragraph_leaf(
    path: &[String],
    value: Option<&Value>,
    inherit: &Attrs,
    target: &Attrs,
    changes: &mut Change,
    current: bool,
) -> Result<(), Failure> {
    let key = path.first().map(String::as_str).unwrap_or_default();
    if path.len() == 1 {
        let child = match key {
            "keepNext" => Some("keepNext"),
            "keepLines" => Some("keepLines"),
            "widowControl" => Some("widowControl"),
            "pageBreakBefore" => Some("pageBreakBefore"),
            "contextualSpacing" => Some("contextualSpacing"),
            _ => None,
        };
        if let Some(child) = child {
            return flag(changes, child, value, inherit.get(key), current);
        }
        if matches!(
            key,
            "indentFirstLine" | "hangingIndent" | "indentFirstLineChars" | "hangingIndentChars"
        ) {
            return first_line(key, value, inherit, target, changes);
        }
        let (child, attr) = match key {
            "alignment" => ("jc", "w:val"),
            "outlineLevel" => ("outlineLvl", "w:val"),
            "spaceBefore" => ("spacing", "w:before"),
            "spaceAfter" => ("spacing", "w:after"),
            "spaceBeforeLines" => ("spacing", "w:beforeLines"),
            "spaceAfterLines" => ("spacing", "w:afterLines"),
            "beforeAutospacing" => ("spacing", "w:beforeAutospacing"),
            "afterAutospacing" => ("spacing", "w:afterAutospacing"),
            "lineSpacing" => ("spacing", "w:line"),
            "lineSpacingRule" => ("spacing", "w:lineRule"),
            "indentLeft" => ("ind", "w:left"),
            "indentRight" => ("ind", "w:right"),
            "indentLeftChars" => ("ind", "w:leftChars"),
            "indentRightChars" => ("ind", "w:rightChars"),
            _ => return Err(unsupported(path)),
        };
        let mut emitted = if matches!(key, "alignment" | "lineSpacingRule") {
            string(value)?
        } else if matches!(key, "beforeAutospacing" | "afterAutospacing") {
            value
                .map(|value| {
                    value
                        .as_bool()
                        .map(|value| if value { "1" } else { "0" }.to_owned())
                        .ok_or_else(|| conflict("expected autospacing boolean"))
                })
                .transpose()?
        } else {
            number(value)?
        };
        if emitted.is_none() && inherit.get(key).is_some_and(|value| !value.is_null()) {
            emitted = match key {
                "outlineLevel" => Some("9".to_owned()),
                "beforeAutospacing" | "afterAutospacing" => Some("0".to_owned()),
                _ => return Err(conflict(format!("unrepresentable reset {key}"))),
            };
        }
        set(changes, child, attr, emitted);
    } else {
        return Err(unsupported(path));
    }
    Ok(())
}

fn first_line(
    key: &str,
    value: Option<&Value>,
    inherit: &Attrs,
    target: &Attrs,
    changes: &mut Change,
) -> Result<(), Failure> {
    let chars = key.ends_with("Chars");
    let (amount, hanging, normal, inverse) = if chars {
        (
            "indentFirstLineChars",
            "hangingIndentChars",
            "w:firstLineChars",
            "w:hangingChars",
        )
    } else {
        (
            "indentFirstLine",
            "hangingIndent",
            "w:firstLine",
            "w:hanging",
        )
    };
    let is_hanging = target
        .get(hanging)
        .and_then(Value::as_bool)
        .unwrap_or(false);
    if let Some(number) = target.get(amount).and_then(Value::as_f64) {
        if !is_hanging && number < 0.0 {
            return Err(Failure::new(
                PatchErrorCode::AmbiguousAlignment,
                format!("ambiguous: indent kind {amount}"),
            ));
        }
        let (selected, other) = if is_hanging {
            (inverse, normal)
        } else {
            (normal, inverse)
        };
        let number = if is_hanging { number.abs() } else { number };
        set(changes, "ind", selected, Some(int_attr(Some(number))));
        set(changes, "ind", other, None);
    } else if value.is_none() {
        if is_hanging {
            return Err(conflict("hanging indent needs its amount"));
        }
        if inherit.get(amount).is_some_and(|value| !value.is_null())
            || inherit.get(hanging) == Some(&Value::Bool(true))
        {
            return Err(conflict(format!("unrepresentable reset {amount}")));
        }
        set(changes, "ind", normal, None);
        set(changes, "ind", inverse, None);
    } else {
        return Err(conflict("hanging indent needs its amount"));
    }
    Ok(())
}

fn property_xml(source: &str) -> Result<Xml, Failure> {
    Xml::parse(
        source,
        &BTreeMap::from([
            ("w".to_owned(), WORD.to_owned()),
            ("w14".to_owned(), W14.to_owned()),
        ]),
    )
}

fn write_container(source: &str, name: &'static str, change: &Change) -> Result<String, Failure> {
    let created = format!("<w:{name}></w:{name}>");
    let mut output = if source.is_empty() {
        created.clone()
    } else {
        source.to_owned()
    };
    for (&child, change) in &change.children {
        output = write_child(&output, name, child, change)?;
    }
    if source.is_empty() && output == created {
        Ok(String::new())
    } else {
        Ok(output)
    }
}

fn rank(parent: &str, child: &str) -> Option<usize> {
    let table = match parent {
        "rPr" => RANK_R,
        "pPr" => RANK_P,
        _ => return None,
    };
    table.iter().position(|name| *name == child)
}

/// The place of `child` in the schema's order of paragraph properties.
pub(in crate::serializer) fn paragraph_rank(child: &str) -> Option<usize> {
    rank("pPr", child)
}

fn boolean(child: &str) -> bool {
    matches!(
        child,
        "b" | "bCs"
            | "i"
            | "iCs"
            | "caps"
            | "smallCaps"
            | "vanish"
            | "strike"
            | "dstrike"
            | "keepNext"
            | "keepLines"
            | "widowControl"
            | "pageBreakBefore"
            | "contextualSpacing"
    )
}

fn write_child(
    source: &str,
    parent: &str,
    child: &'static str,
    change: &Change,
) -> Result<String, Failure> {
    let xml = property_xml(source)?;
    let extension = matches!(child, "ligatures" | "cntxtAlts");
    let matching: Vec<_> = xml.nodes[0]
        .children
        .iter()
        .copied()
        .filter(|at| {
            let node = &xml.nodes[*at];
            node.local == child && node.namespace == if extension { W14 } else { WORD }
        })
        .collect();
    if matching.len() > 1 {
        return Err(conflict("duplicate run property"));
    }
    if let Some(at) = matching.first().copied() {
        let node = &xml.nodes[at];
        if change.remove {
            if node.attributes.iter().any(|attribute| {
                !matches!(attribute.name.as_str(), "w:val" | "w14:val" | "xmlns:w14")
                    && !change.attributes.contains_key(attribute.name.as_str())
            }) || !node.children.is_empty()
            {
                return Err(conflict(format!("cannot remove opaque {child}")));
            }
            return apply_bytes(source, vec![(node.span.clone(), String::new())]);
        }
        if child == "rFonts"
            && !change.attributes.is_empty()
            && change.attributes.values().all(Option::is_none)
            && node.children.is_empty()
            && node.attributes.iter().all(|attribute| {
                attribute.name == "w:hint"
                    || change.attributes.contains_key(attribute.name.as_str())
            })
        {
            return apply_bytes(source, vec![(node.span.clone(), String::new())]);
        }
        if change.attributes.get("w:val") == Some(&None)
            && (matches!(
                child,
                "sz" | "szCs" | "jc" | "outlineLvl" | "vertAlign" | "highlight" | "color" | "shd"
            ) || (parent == "rPr" && matches!(child, "spacing" | "w" | "kern" | "position")))
        {
            if node.attributes.iter().any(|attribute| {
                attribute.name != "w:val"
                    && !change.attributes.contains_key(attribute.name.as_str())
            }) || !node.children.is_empty()
            {
                return Err(conflict("reset retains opaque attributes"));
            }
            if change.attributes.values().all(Option::is_none) {
                return apply_bytes(source, vec![(node.span.clone(), String::new())]);
            }
            return Err(conflict(format!(
                "reset removes required value from {child}"
            )));
        }
        let mut attributes = change.attributes.clone();
        if child == "ind" {
            for (normal, alias) in [("w:left", "w:start"), ("w:right", "w:end")] {
                if let Some(value) = attributes.get(normal).cloned()
                    && node.attr(source, alias).is_some()
                {
                    if node.attr(source, normal).is_none() {
                        attributes.remove(normal);
                    }
                    attributes.insert(alias, value);
                }
            }
        }
        let replacement = patch_attributes(source, node, &attributes)?;
        return apply_bytes(source, vec![(node.span.clone(), replacement)]);
    }
    if change.remove {
        return Ok(source.to_owned());
    }
    if change.attributes.values().all(Option::is_none)
        && !(change.attributes.contains_key("w:val") && boolean(child))
    {
        return Ok(source.to_owned());
    }
    let fragment = if extension {
        let mut writer = XmlWriter::with_capacity(128);
        writer
            .start_element(qualified(child)?)
            .attribute("xmlns:w14", W14);
        for (attr, value) in &change.attributes {
            if let Some(value) = value {
                writer.attribute(attr, value);
            }
        }
        writer.end_element();
        writer.finish()
    } else if let Some(fragment) = sparse_fragment(parent, child, &change.attributes)? {
        fragment
    } else {
        let qualified = qualified(child)?;
        let mut writer = XmlWriter::with_capacity(64);
        if change.attributes.len() == 1 && change.attributes.contains_key("w:val") {
            if let Some(value) = &change.attributes["w:val"] {
                if parent == "pPr" {
                    super::super::paragraph::empty_attr(&mut writer, qualified, "w:val", value);
                } else {
                    super::super::run::empty_attr(&mut writer, qualified, "w:val", value);
                }
            } else {
                writer.start_element(qualified).end_element();
            }
        } else {
            writer.start_element(qualified);
            let mut attributes: Vec<_> = change.attributes.iter().collect();
            crate::sort::sort_by_key(&mut attributes, &|(attr, _)| attribute_rank(child, attr));
            for (attr, value) in attributes {
                if let Some(value) = value {
                    writer.attribute(attr, value);
                }
            }
            writer.end_element();
        }
        writer.finish()
    };
    let root = &xml.nodes[0];
    let wanted = rank(parent, child).ok_or_else(|| conflict("unknown property rank"))?;
    let mut previous = None;
    let mut insertion = None;
    for &at in &root.children {
        let node = &xml.nodes[at];
        if node.namespace != WORD && node.namespace != W14 {
            continue;
        }
        let local = if node.namespace == W14 && node.local == "shadow" {
            "shadow14"
        } else {
            &node.local
        };
        if let Some(current) = rank(parent, local) {
            if previous.is_some_and(|previous| current <= previous) {
                return Err(conflict("ambiguous property order"));
            }
            previous = Some(current);
            if current > wanted && insertion.is_none() {
                insertion = Some(node.span.start);
            }
        }
    }
    if root.empty {
        let opener = source[root.open.clone()]
            .trim_end_matches('>')
            .trim_end_matches('/');
        return Ok(format!("{opener}>{fragment}</{}>", root.name));
    }
    let at = insertion.unwrap_or(root.close.start);
    apply_bytes(source, vec![(at..at, fragment)])
}

fn sparse_fragment(
    parent: &str,
    child: &str,
    attributes: &BTreeMap<&str, Option<String>>,
) -> Result<Option<String>, Failure> {
    let mut fields = serde_json::Map::new();
    let value = |name: &str| attributes.get(name).and_then(Option::as_deref);
    let scalar = |name: &str, numeric: bool| -> Result<Value, Failure> {
        match value(name) {
            Some(value) if numeric => value
                .parse::<f64>()
                .map(|value| serde_json::json!(value))
                .map_err(|_| conflict("invalid numeric property")),
            Some(value) => Ok(Value::String(value.to_owned())),
            None => Ok(Value::Null),
        }
    };
    let generated = if parent == "rPr" {
        let flag = match child {
            "b" => Some("bold"),
            "bCs" => Some("boldCs"),
            "i" => Some("italic"),
            "iCs" => Some("italicCs"),
            "caps" => Some("allCaps"),
            "smallCaps" => Some("smallCaps"),
            "vanish" => Some("hidden"),
            "strike" => Some("strike"),
            "dstrike" => Some("doubleStrike"),
            _ => None,
        };
        if let Some(flag) = flag {
            fields.insert(flag.to_owned(), Value::Bool(value("w:val") != Some("0")));
        } else {
            match child {
                "sz" | "szCs" => {
                    let key = if child == "sz" {
                        "fontSize"
                    } else {
                        "fontSizeCs"
                    };
                    fields.insert(key.to_owned(), scalar("w:val", true)?);
                }
                "vertAlign" | "highlight" => {
                    fields.insert(child.to_owned(), scalar("w:val", false)?);
                }
                "rFonts" => {
                    let mut fonts = serde_json::Map::new();
                    for (name, value) in attributes {
                        if let Some(value) = value {
                            let key = name.trim_start_matches("w:");
                            let key = if key == "cstheme" { "csTheme" } else { key };
                            fonts.insert(key.to_owned(), Value::String(value.clone()));
                        }
                    }
                    fields.insert("fontFamily".to_owned(), Value::Object(fonts));
                }
                "color" | "u" => {
                    let mut color = serde_json::Map::new();
                    for (attribute, key) in [
                        (if child == "u" { "w:color" } else { "w:val" }, "rgb"),
                        ("w:themeColor", "themeColor"),
                        ("w:themeTint", "themeTint"),
                        ("w:themeShade", "themeShade"),
                    ] {
                        if let Some(value) = value(attribute) {
                            color.insert(key.to_owned(), Value::String(value.to_owned()));
                        }
                    }
                    if child == "u" {
                        fields.insert(
                            "underline".to_owned(),
                            serde_json::json!({
                                "style": value("w:val").unwrap_or("single"), "color": color,
                            }),
                        );
                    } else {
                        fields.insert("color".to_owned(), Value::Object(color));
                    }
                }
                _ => return Ok(None),
            }
        }
        let formatting = crate::json::read_model_tree::<crate::formatting::TextFormatting>(
            &Value::Object(fields),
        )
        .map_err(|error| conflict(error.to_string()))?;
        super::super::run::serialize_text_formatting(Some(&formatting))
    } else {
        match child {
            "jc" | "outlineLvl" => {
                let key = if child == "jc" {
                    "alignment"
                } else {
                    "outlineLevel"
                };
                fields.insert(key.to_owned(), scalar("w:val", child == "outlineLvl")?);
            }
            "keepNext" | "keepLines" | "widowControl" | "pageBreakBefore" | "contextualSpacing" => {
                fields.insert(child.to_owned(), Value::Bool(value("w:val") != Some("0")));
            }
            "spacing" => {
                for (attribute, key) in [
                    ("w:before", "spaceBefore"),
                    ("w:after", "spaceAfter"),
                    ("w:beforeLines", "spaceBeforeLines"),
                    ("w:afterLines", "spaceAfterLines"),
                    ("w:line", "lineSpacing"),
                    ("w:lineRule", "lineSpacingRule"),
                    ("w:beforeAutospacing", "beforeAutospacing"),
                    ("w:afterAutospacing", "afterAutospacing"),
                ] {
                    if value(attribute).is_none() {
                        continue;
                    }
                    let emitted = if key.ends_with("Autospacing") {
                        Value::Bool(value(attribute) == Some("1"))
                    } else {
                        scalar(attribute, key != "lineSpacingRule")?
                    };
                    fields.insert(key.to_owned(), emitted);
                }
            }
            "ind" => {
                for (attribute, key) in [
                    ("w:left", "indentLeft"),
                    ("w:right", "indentRight"),
                    ("w:leftChars", "indentLeftChars"),
                    ("w:rightChars", "indentRightChars"),
                    ("w:firstLine", "indentFirstLine"),
                    ("w:hanging", "indentFirstLine"),
                    ("w:firstLineChars", "indentFirstLineChars"),
                    ("w:hangingChars", "indentFirstLineChars"),
                ] {
                    if value(attribute).is_none() {
                        continue;
                    }
                    fields.insert(key.to_owned(), scalar(attribute, true)?);
                    if attribute.starts_with("w:hanging") {
                        let flag = if attribute.ends_with("Chars") {
                            "hangingIndentChars"
                        } else {
                            "hangingIndent"
                        };
                        fields.insert(flag.to_owned(), Value::Bool(true));
                    }
                }
            }
            _ => return Ok(None),
        }
        let formatting = crate::json::read_model_tree::<crate::formatting::ParagraphFormatting>(
            &Value::Object(fields),
        )
        .map_err(|error| conflict(error.to_string()))?;
        super::super::paragraph::serialize_paragraph_formatting(
            Some(&formatting),
            None,
            None,
            None,
            true,
            None,
        )
        .map_err(|error| conflict(error.to_string()))?
    };
    if generated.is_empty() {
        return Ok(None);
    }
    let xml = property_xml(&generated)?;
    let Some(at) = xml.child(0, child)? else {
        return Ok(None);
    };
    Ok(Some(generated[xml.nodes[at].span.clone()].to_owned()))
}

fn attribute_rank(child: &str, attribute: &str) -> usize {
    let table: &[&str] = match child {
        "rFonts" => &[
            "w:ascii",
            "w:hAnsi",
            "w:eastAsia",
            "w:cs",
            "w:asciiTheme",
            "w:hAnsiTheme",
            "w:eastAsiaTheme",
            "w:cstheme",
            "w:hint",
        ],
        "spacing" => &[
            "w:before",
            "w:after",
            "w:beforeLines",
            "w:afterLines",
            "w:line",
            "w:lineRule",
            "w:beforeAutospacing",
            "w:afterAutospacing",
        ],
        "ind" => &[
            "w:left",
            "w:leftChars",
            "w:right",
            "w:rightChars",
            "w:firstLine",
            "w:hanging",
            "w:firstLineChars",
            "w:hangingChars",
        ],
        _ => &[
            "w:val",
            "w:color",
            "w:fill",
            "w:themeColor",
            "w:themeTint",
            "w:themeShade",
        ],
    };
    table
        .iter()
        .position(|name| *name == attribute)
        .unwrap_or(usize::MAX)
}

fn patch_attributes(
    source: &str,
    node: &Node,
    changes: &BTreeMap<&str, Option<String>>,
) -> Result<String, Failure> {
    let mut edits = Vec::new();
    let mut ordered: Vec<_> = changes.iter().collect();
    crate::sort::sort_by_key(&mut ordered, &|(name, _)| attribute_rank(&node.local, name));
    for (name, value) in ordered {
        let matching: Vec<_> = node
            .attributes
            .iter()
            .filter(|attribute| attribute.name == *name)
            .collect();
        if matching.len() > 1 {
            return Err(conflict("duplicate attribute"));
        }
        if let Some(attribute) = matching.first() {
            edits.push(match value {
                Some(value) => (attribute.value.clone(), escape_xml(value)),
                None => (attribute.token.clone(), String::new()),
            });
        } else if let Some(value) = value {
            let rank = attribute_rank(&node.local, name);
            let at = node
                .attributes
                .iter()
                .find(|attribute| attribute_rank(&node.local, &attribute.name) > rank)
                .map_or(
                    node.open.end - if node.empty { 2 } else { 1 },
                    |attribute| attribute.token.start,
                );
            edits.push((at..at, format!(" {name}=\"{}\"", escape_xml(value))));
        }
    }
    let whole = apply_bytes(source, edits)?;
    let end = whole.len() - (source.len() - node.span.end);
    Ok(whole[node.span.start..end].to_owned())
}

fn qualified(child: &str) -> Result<&'static str, Failure> {
    Ok(match child {
        "rPr" => "w:rPr",
        "pPr" => "w:pPr",
        "pStyle" => "w:pStyle",
        "rFonts" => "w:rFonts",
        "b" => "w:b",
        "bCs" => "w:bCs",
        "i" => "w:i",
        "iCs" => "w:iCs",
        "caps" => "w:caps",
        "smallCaps" => "w:smallCaps",
        "vanish" => "w:vanish",
        "strike" => "w:strike",
        "dstrike" => "w:dstrike",
        "color" => "w:color",
        "sz" => "w:sz",
        "szCs" => "w:szCs",
        "w" => "w:w",
        "kern" => "w:kern",
        "ligatures" => "w14:ligatures",
        "cntxtAlts" => "w14:cntxtAlts",
        "position" => "w:position",
        "u" => "w:u",
        "highlight" => "w:highlight",
        "shd" => "w:shd",
        "vertAlign" => "w:vertAlign",
        "jc" => "w:jc",
        "outlineLvl" => "w:outlineLvl",
        "spacing" => "w:spacing",
        "ind" => "w:ind",
        "keepNext" => "w:keepNext",
        "keepLines" => "w:keepLines",
        "widowControl" => "w:widowControl",
        "pageBreakBefore" => "w:pageBreakBefore",
        "contextualSpacing" => "w:contextualSpacing",
        _ => {
            return Err(Failure::new(
                PatchErrorCode::UnsupportedKey,
                format!("key:{child}"),
            ));
        }
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn typography_patches_keep_extension_order_and_opaque_effects() {
        let source = r#"<w:rPr><w:b/><w14:glow w14:rad="12700"/><w14:numForm w14:val="lining"/><w14:cntxtAlts w14:val="false"/></w:rPr>"#;
        let delta = AttrDeltaV1 {
            path: vec!["typography".to_owned(), "ligatures".to_owned()],
            before: SlotV1::Missing,
            after: SlotV1::Present {
                value: serde_json::json!("standardContextual"),
            },
        };
        let saved = run_properties(source, &[delta], &Attrs::new(), &Attrs::new(), true)
            .unwrap_or_else(|_| panic!("typography patch applies"));
        assert!(saved.contains(r#"<w14:glow w14:rad="12700"/>"#));
        assert!(saved.contains(r#"<w14:cntxtAlts w14:val="false"/>"#));
        assert!(saved.find("w14:glow").unwrap() < saved.find("w14:ligatures").unwrap());
        assert!(saved.find("w14:ligatures").unwrap() < saved.find("w14:numForm").unwrap());
        assert!(saved.find("w14:numForm").unwrap() < saved.find("w14:cntxtAlts").unwrap());
        let language = AttrDeltaV1 {
            path: vec!["language".to_owned(), "latin".to_owned()],
            before: SlotV1::Missing,
            after: SlotV1::Present {
                value: serde_json::json!("en-US"),
            },
        };
        let saved = run_properties(&saved, &[language], &Attrs::new(), &Attrs::new(), true)
            .unwrap_or_else(|_| panic!("language patch applies"));
        assert!(saved.find("w:lang").unwrap() < saved.find("w14:glow").unwrap());
    }

    #[test]
    fn restyling_keeps_a_character_spacing_change_the_source_sets_directly() {
        let attrs = |spacing: i64| -> Attrs {
            serde_json::from_value(
                serde_json::json!({ "characterSpacing": { "spacing": spacing } }),
            )
            .unwrap()
        };
        let delta = AttrDeltaV1 {
            path: vec!["characterSpacing".to_owned(), "spacing".to_owned()],
            before: SlotV1::Present {
                value: serde_json::json!(20),
            },
            after: SlotV1::Present {
                value: serde_json::json!(40),
            },
        };
        let kept = restyle_run_deltas(
            r#"<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:spacing w:val="20"/></w:rPr>"#,
            &[delta],
            &attrs(20),
            &attrs(20),
            &attrs(40),
        )
        .ok()
        .expect("restyled deltas");
        assert_eq!(kept.len(), 1);
        assert_eq!(kept[0].path, ["characterSpacing", "spacing"]);
    }

    #[test]
    fn unknown_property_elements_return_an_unsupported_error() {
        let mut changes = Change::default();
        set(
            &mut changes,
            "unsupportedProperty",
            "w:val",
            Some("1".to_owned()),
        );
        let error = write_container("", "pPr", &changes).unwrap_err();
        assert_eq!(error.code, PatchErrorCode::UnsupportedKey);
    }
}
