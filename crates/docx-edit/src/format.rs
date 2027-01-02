//! Inline formatting operations.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;
use std::sync::Arc;

use crate::reading_order::StoryText as _;
use serde_json::Value;
use yrs::types::text::{Diff, YChange};
use yrs::types::{Attrs, Delta};
use yrs::{Any, In, Map, MapRef, Out, ReadTxn, TextRef, Transact, TransactionMut};

use crate::op::{OpError, OpResult, Receipt};
use crate::{DEL, EditCtx, EditingDoc, INS, KIND_KEY, StoryRange, map_string, out_len, story_ref};

/// The hyperlink text attribute; retained by [`EditingDoc::clear_formatting`].
pub const HYPERLINK: &str = "hyperlink";

/// Attributes protected from formatting sweeps.
pub(crate) const RPR_CHANGE: &str = "rPrChange";

/// The `w:dir` and `w:bdo` elements around a run, outermost first, as the parsed run holds them.
pub(crate) const DIRECTION_SCOPES: &str = "directionScopes";

pub(crate) const PROTECTED_ATTRS: [&str; 5] = [INS, DEL, HYPERLINK, RPR_CHANGE, DIRECTION_SCOPES];

pub(crate) const STRUCTURAL_ATTRS: [&str; 1] = ["fieldResult"];

/// Word's closed highlight palette keyed by exact uppercase hex.
const HIGHLIGHT_HEX_TO_NAME: [(&str, &str); 16] = [
    ("FFFF00", "yellow"),
    ("00FF00", "green"),
    ("00FFFF", "cyan"),
    ("FF00FF", "magenta"),
    ("0000FF", "blue"),
    ("FF0000", "red"),
    ("00008B", "darkBlue"),
    ("008080", "darkCyan"),
    ("008000", "darkGreen"),
    ("800080", "darkMagenta"),
    ("8B0000", "darkRed"),
    ("808000", "darkYellow"),
    ("808080", "darkGray"),
    ("C0C0C0", "lightGray"),
    ("000000", "black"),
    ("FFFFFF", "white"),
];

/// Maps exact palette colors and preserves other values.
pub fn highlight_color_name(input: &str) -> String {
    let normalized = input.trim_start_matches('#').to_ascii_uppercase();
    HIGHLIGHT_HEX_TO_NAME
        .iter()
        .find(|(hex, _)| *hex == normalized)
        .map(|(_, name)| (*name).to_owned())
        .unwrap_or_else(|| input.to_owned())
}

/// Tri-state field patch.
#[derive(Clone, Debug, Default, PartialEq)]
pub enum Patch<T> {
    /// Leave the attribute as it is.
    #[default]
    Keep,
    /// Remove the attribute.
    Clear,
    /// Write the attribute.
    Set(T),
}

/// Six simple formatting toggles.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum SimpleFormat {
    Bold,
    Italic,
    Underline,
    Strike,
    Superscript,
    Subscript,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct UnderlinePatch {
    /// `w:u` val; `None` writes the default `"single"`.
    pub style: Option<String>,
    pub color: Option<String>,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct StrikePatch {
    pub double: bool,
}

/// Text color is rgb XOR theme by construction.
#[derive(Clone, Debug, PartialEq)]
pub enum ColorPatch {
    Rgb(String),
    Theme(String),
}

#[derive(Clone, Debug, PartialEq)]
pub struct FontFamilyPatch {
    pub ascii: String,
    /// Defaults to `ascii` when omitted (Word writes both `w:ascii` and `w:hAnsi`).
    pub h_ansi: Option<String>,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct LanguagePatch {
    pub latin: Patch<String>,
    pub east_asia: Patch<String>,
    pub bidi: Patch<String>,
}

impl LanguagePatch {
    pub(crate) fn parse(value: &Value) -> Result<Self, String> {
        let object = value.as_object().ok_or("language must be an object")?;
        if object
            .keys()
            .any(|key| !matches!(key.as_str(), "lang" | "eastAsia" | "bidi"))
        {
            return Err("unknown language slot".to_owned());
        }
        let slot = |key: &str| match object.get(key) {
            None => Ok(Patch::Keep),
            Some(Value::Null) => Ok(Patch::Clear),
            Some(Value::String(tag)) if valid_language_tag(tag) => Ok(Patch::Set(tag.clone())),
            _ => Err(format!("invalid language tag for {key}")),
        };
        Ok(Self {
            latin: slot("lang")?,
            east_asia: slot("eastAsia")?,
            bidi: slot("bidi")?,
        })
    }

    pub(crate) fn attrs(&self) -> Any {
        let mut slots = HashMap::new();
        for (key, patch) in [
            ("latin", &self.latin),
            ("eastAsia", &self.east_asia),
            ("bidi", &self.bidi),
        ] {
            match patch {
                Patch::Keep => {}
                Patch::Clear => {
                    slots.insert(key.to_owned(), Any::Null);
                }
                Patch::Set(tag) => {
                    slots.insert(key.to_owned(), Any::from(tag.as_str()));
                }
            }
        }
        Any::Map(Arc::new(slots))
    }
}

fn valid_language_tag(tag: &str) -> bool {
    let mut parts = tag.split('-');
    let first = parts.next().unwrap_or_default();
    tag.len() <= 35
        && (2..=8).contains(&first.len())
        && first.bytes().all(|c| c.is_ascii_alphabetic())
        && parts.all(|part| {
            (1..=8).contains(&part.len()) && part.bytes().all(|c| c.is_ascii_alphanumeric())
        })
}

pub(crate) fn merge_language(previous: Option<&Any>, patch: &Any) -> Any {
    let mut slots = match previous {
        Some(Any::Map(slots)) => slots.as_ref().clone(),
        _ => HashMap::new(),
    };
    if let Some(value) = slots.remove("val") {
        slots.entry("latin".to_owned()).or_insert(value);
    }
    if let Any::Map(patch) = patch {
        for (key, value) in patch.iter() {
            slots.insert(
                if key == "val" {
                    "latin".to_owned()
                } else {
                    key.clone()
                },
                value.clone(),
            );
        }
    }
    Any::Map(Arc::new(slots))
}

/// Cursor formatting text typed at the cursor takes, as Word keeps it after Ctrl+B with nothing
/// selected: what [`EditingDoc::format_range`] of the typed text with a delta would set, written
/// as the text goes in so typing stays one edit.
#[derive(Clone, Debug)]
pub(crate) struct CaretMarks {
    attrs: Attrs,
    merge_fonts: bool,
}

impl CaretMarks {
    /// The marks of `delta`; `None` where typing with them cannot be one edit that leaves what
    /// typing and then formatting would: a delta that sets nothing, or one format_range refuses.
    pub(crate) fn new(delta: &InlineFormatDelta) -> Option<Self> {
        let attrs = delta.to_attrs().ok()?;
        (!attrs.is_empty()).then_some(Self {
            attrs,
            merge_fonts: matches!(delta.font_family, Patch::Set(_))
                && !delta.other.contains_key("fontFamily"),
        })
    }

    /// The formatting patch and resulting attributes for typed text, if they change.
    pub(crate) fn over(
        &self,
        formatting: &[(String, Any)],
        text: &str,
    ) -> Option<(Attrs, Vec<(String, Any)>)> {
        let value = |name: &str| {
            formatting
                .iter()
                .find_map(|(key, value)| (key == name).then_some(value))
        };
        let fonts = self
            .attrs
            .get("fontFamily")
            .filter(|_| self.merge_fonts)
            .map(|patch| {
                merge_font_family(
                    value("fontFamily"),
                    patch,
                    self.attrs
                        .get("complexScript")
                        .or_else(|| value("complexScript")),
                    text,
                    (0, crate::ops::utf16_len(text)),
                )
            });
        let font_patch = |name: &str| {
            if name == "fontFamily" {
                fonts.as_ref()
            } else {
                None
            }
        };
        if self.attrs.iter().all(|(name, wanted)| {
            value(name).unwrap_or(&Any::Null) == font_patch(name).unwrap_or(wanted)
        }) {
            return None;
        }
        let written: Attrs = self
            .attrs
            .iter()
            .map(|(name, wanted)| {
                let wanted = match font_patch(name).unwrap_or(wanted) {
                    language @ Any::Map(_) if name.as_ref() == "language" => {
                        merge_language(value(name), language)
                    }
                    wanted => wanted.clone(),
                };
                (name.clone(), wanted)
            })
            .collect();
        let mut marked: Vec<(String, Any)> = formatting
            .iter()
            .filter(|(key, _)| !written.contains_key(key.as_str()))
            .cloned()
            .collect();
        marked.extend(
            written
                .iter()
                .filter(|(_, value)| **value != Any::Null)
                .map(|(name, value)| (name.to_string(), value.clone())),
        );
        Some((written, marked))
    }
}

#[cfg(test)]
thread_local! {
    /// Calls of [`EditingDoc::formatting_keeps_field_paragraph`], which reads the paragraph's
    /// source.
    pub(crate) static FIELD_PARAGRAPH_CHECKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

impl EditingDoc {
    /// Whether format_range of text in the paragraph `key` names keeps it unchanged because
    /// saving it rewritten would lose a field (the one paragraph case of
    /// [`Self::format_range_keeping`]).
    pub(crate) fn formatting_keeps_field_paragraph(&self, key: &str) -> bool {
        #[cfg(test)]
        FIELD_PARAGRAPH_CHECKS.with(|checks| checks.set(checks.get() + 1));
        Keeper::new(self, false).rewrite_loss(key) == Some(KeptReason::Field)
    }
}

/// The id of the paragraph of `story` that holds `at`, as format_range sees paragraphs: `None`
/// past the last paragraph mark or where the mark has no id.
pub(crate) fn paragraph_key_at<T: ReadTxn>(story: &TextRef, txn: &T, at: u32) -> Option<String> {
    let diffs = story.diff(txn, YChange::identity);
    story_paragraphs(&diffs, txn)
        .into_iter()
        .find(|paragraph| paragraph.start <= at && at < paragraph.end)
        .and_then(|paragraph| paragraph.key)
}

pub(crate) fn merge_font_family(
    previous: Option<&Any>,
    patch: &Any,
    complex_script: Option<&Any>,
    text: &str,
    part: (u32, u32),
) -> Any {
    let Any::Map(patch) = patch else {
        return patch.clone();
    };
    let mut fonts = match previous {
        Some(Any::Map(fonts)) => fonts.as_ref().clone(),
        _ => HashMap::new(),
    };
    fonts.extend(
        patch
            .iter()
            .map(|(key, value)| (key.clone(), value.clone())),
    );
    fonts.remove("asciiTheme");
    fonts.remove("hAnsiTheme");

    let flags = run_font_slot_flags(complex_script, previous);
    let used = selected_font_slots(text, flags, part);
    for (slot, theme, active) in [
        ("eastAsia", "eastAsiaTheme", used.east_asia),
        ("cs", "csTheme", used.complex_script),
    ] {
        if let Some(family) = patch.get(slot).or(patch.get("ascii").filter(|_| active)) {
            fonts.insert(slot.to_owned(), family.clone());
            fonts.remove(theme);
        }
    }
    Any::Map(Arc::new(fonts))
}

pub(crate) fn run_font_slot_flags(
    complex_script: Option<&Any>,
    fonts: Option<&Any>,
) -> (bool, bool) {
    let complex_script = match complex_script {
        Some(Any::Map(value)) => value.get("enabled") != Some(&Any::Bool(false)),
        Some(value) => *value != Any::Null && *value != Any::Bool(false),
        None => false,
    };
    let hint = matches!(fonts, Some(Any::Map(fonts))
        if matches!(fonts.get("hint"), Some(Any::String(hint)) if hint.as_ref() == "eastAsia"));
    (complex_script, hint)
}

fn selected_font_slots(
    text: &str,
    (complex_script, hint): (bool, bool),
    (from, to): (u32, u32),
) -> ooxml_text::FontSlotUse {
    let mut used = ooxml_text::FontSlotUse::default();
    if !complex_script && text.is_ascii() {
        return used;
    }
    let mut offset = 0;
    for (character, slot) in ooxml_text::font_slot_characters(text, complex_script, hint) {
        if offset >= to {
            break;
        }
        offset += character.len_utf16() as u32;
        if offset > from {
            used.east_asia |= slot == 2;
            used.complex_script |= slot == 3;
            if complex_script || (used.east_asia && used.complex_script) {
                break;
            }
        }
    }
    used
}

/// Tri-state inline formatting patch.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct InlineFormatDelta {
    pub bold: Patch<bool>,
    pub italic: Patch<bool>,
    pub underline: Patch<UnderlinePatch>,
    pub strike: Patch<StrikePatch>,
    pub color: Patch<ColorPatch>,
    /// Named highlight or hex (mapped through Word's palette; unmapped hex kept raw).
    pub highlight: Patch<String>,
    /// Points; written as half-points into both `size` and `sizeCs` (`w:sz` + `w:szCs`).
    pub font_size: Patch<f64>,
    pub font_family: Patch<FontFamilyPatch>,
    pub language: Patch<LanguagePatch>,
    pub other: BTreeMap<String, Option<Any>>,
}

impl InlineFormatDelta {
    pub fn is_empty(&self) -> bool {
        self.bold == Patch::Keep
            && self.italic == Patch::Keep
            && self.underline == Patch::Keep
            && self.strike == Patch::Keep
            && self.color == Patch::Keep
            && self.highlight == Patch::Keep
            && self.font_size == Patch::Keep
            && self.font_family == Patch::Keep
            && self.language == Patch::Keep
            && self.other.is_empty()
    }

    /// Lowers the delta to yrs formatting attributes (`Any::Null` = remove).
    pub(crate) fn to_attrs(&self) -> OpResult<Attrs> {
        let mut attrs = Attrs::new();
        let mut put = |key: &str, value: Any| {
            attrs.insert(Arc::from(key), value);
        };
        match &self.bold {
            Patch::Keep => {}
            Patch::Clear | Patch::Set(false) => put("bold", Any::Null),
            Patch::Set(true) => put("bold", Any::Bool(true)),
        }
        match &self.italic {
            Patch::Keep => {}
            Patch::Clear | Patch::Set(false) => put("italic", Any::Null),
            Patch::Set(true) => put("italic", Any::Bool(true)),
        }
        match &self.underline {
            Patch::Keep => {}
            Patch::Clear => put("underline", Any::Null),
            Patch::Set(patch) => {
                let mut value = HashMap::from([(
                    "style".into(),
                    Any::from(patch.style.clone().unwrap_or_else(|| "single".into())),
                )]);
                if let Some(color) = &patch.color {
                    value.insert("color".into(), Any::from(color.as_str()));
                }
                put("underline", Any::Map(Arc::new(value)));
            }
        }
        match &self.strike {
            Patch::Keep => {}
            Patch::Clear => put("strike", Any::Null),
            Patch::Set(patch) => put(
                "strike",
                Any::Map(Arc::new(HashMap::from([(
                    "double".into(),
                    Any::Bool(patch.double),
                )]))),
            ),
        }
        match &self.color {
            Patch::Keep => {}
            Patch::Clear => put("textColor", Any::Null),
            Patch::Set(patch) => {
                let (rgb, theme) = match patch {
                    ColorPatch::Rgb(rgb) => (Any::from(rgb.as_str()), Any::Null),
                    ColorPatch::Theme(theme) => (Any::Null, Any::from(theme.as_str())),
                };
                put(
                    "textColor",
                    Any::Map(Arc::new(HashMap::from([
                        ("rgb".into(), rgb),
                        ("themeColor".into(), theme),
                    ]))),
                );
            }
        }
        match &self.highlight {
            Patch::Keep => {}
            Patch::Clear => put("highlight", Any::Null),
            Patch::Set(color) => put(
                "highlight",
                Any::Map(Arc::new(HashMap::from([(
                    "color".into(),
                    Any::from(highlight_color_name(color)),
                )]))),
            ),
        }
        match &self.font_size {
            Patch::Keep => {}
            Patch::Clear => put("fontSize", Any::Null),
            Patch::Set(points) => {
                if !points.is_finite() || *points <= 0.0 {
                    return Err(OpError::InvalidFormatValue(format!(
                        "font size must be a positive number of points, got {points}"
                    )));
                }
                let half_points = (points * 2.0).round();
                put(
                    "fontSize",
                    Any::Map(Arc::new(HashMap::from([
                        ("size".into(), Any::Number(half_points)),
                        ("sizeCs".into(), Any::Number(half_points)),
                    ]))),
                );
            }
        }
        match &self.font_family {
            Patch::Keep => {}
            Patch::Clear => put("fontFamily", Any::Null),
            Patch::Set(patch) => {
                let fonts = HashMap::from([
                    ("ascii".into(), Any::from(patch.ascii.as_str())),
                    (
                        "hAnsi".into(),
                        Any::from(patch.h_ansi.as_deref().unwrap_or(&patch.ascii)),
                    ),
                ]);
                put("fontFamily", Any::Map(Arc::new(fonts)));
            }
        }
        match &self.language {
            Patch::Keep => {}
            Patch::Clear => put(
                "language",
                LanguagePatch {
                    latin: Patch::Clear,
                    east_asia: Patch::Clear,
                    bidi: Patch::Clear,
                }
                .attrs(),
            ),
            Patch::Set(patch) => {
                for slot in [&patch.latin, &patch.east_asia, &patch.bidi] {
                    if let Patch::Set(tag) = slot
                        && !valid_language_tag(tag)
                    {
                        return Err(OpError::InvalidFormatValue(
                            "invalid language tag".to_owned(),
                        ));
                    }
                }
                put("language", patch.attrs());
            }
        }
        for (key, value) in &self.other {
            if PROTECTED_ATTRS.contains(&key.as_str()) {
                return Err(OpError::InvalidFormatValue(format!(
                    "attribute {key:?} is not a formatting attribute"
                )));
            }
            put(key, value.clone().unwrap_or(Any::Null));
        }
        Ok(attrs)
    }
}

/// Parses the `format_range` delta JSON object. Shared by the wasm entry
/// and table-fragment paste, which lowers the result with [`InlineFormatDelta::to_attrs`].
pub(crate) fn parse_inline_format_delta(
    object: &serde_json::Map<String, Value>,
) -> Result<InlineFormatDelta, String> {
    let bool_patch = |key: &str| -> Result<Patch<bool>, String> {
        match object.get(key) {
            None => Ok(Patch::Keep),
            Some(Value::Null) => Ok(Patch::Clear),
            Some(Value::Bool(value)) => Ok(Patch::Set(*value)),
            Some(_) => Err(format!("format delta {key:?} must be a boolean or null")),
        }
    };

    let underline = match object.get("underline") {
        None => Patch::Keep,
        Some(Value::Null | Value::Bool(false)) => Patch::Clear,
        Some(Value::Bool(true)) => Patch::Set(Default::default()),
        Some(Value::Object(value)) => {
            let string = |key: &str| -> Result<Option<String>, String> {
                value
                    .get(key)
                    .map(|entry| {
                        entry
                            .as_str()
                            .map(str::to_owned)
                            .ok_or_else(|| format!("underline {key:?} must be a string"))
                    })
                    .transpose()
            };
            Patch::Set(UnderlinePatch {
                style: string("style")?,
                color: string("color")?,
            })
        }
        Some(_) => {
            return Err("format delta \"underline\" must be a boolean, object, or null".to_owned());
        }
    };

    let strike = match object.get("strike") {
        None => Patch::Keep,
        Some(Value::Null | Value::Bool(false)) => Patch::Clear,
        Some(Value::Bool(true)) => Patch::Set(StrikePatch { double: false }),
        Some(Value::Object(value)) => {
            let double = value
                .get("double")
                .map(|entry| {
                    entry
                        .as_bool()
                        .ok_or_else(|| "strike \"double\" must be a boolean".to_owned())
                })
                .transpose()?
                .unwrap_or(false);
            Patch::Set(StrikePatch { double })
        }
        Some(_) => {
            return Err("format delta \"strike\" must be a boolean, object, or null".to_owned());
        }
    };

    let color = match object.get("color") {
        None => Patch::Keep,
        Some(Value::Null) => Patch::Clear,
        Some(Value::Object(value)) => match (
            value.get("rgb").and_then(Value::as_str),
            value.get("themeColor").and_then(Value::as_str),
        ) {
            (Some(rgb), None) => Patch::Set(ColorPatch::Rgb(rgb.to_owned())),
            (None, Some(theme)) => Patch::Set(ColorPatch::Theme(theme.to_owned())),
            _ => {
                return Err(
                    "format delta \"color\" requires exactly one of \"rgb\" or \"themeColor\""
                        .to_owned(),
                );
            }
        },
        Some(_) => {
            return Err("format delta \"color\" must be an object or null".to_owned());
        }
    };

    let highlight = match object.get("highlight") {
        None => Patch::Keep,
        Some(Value::Null) => Patch::Clear,
        Some(Value::String(value)) => Patch::Set(value.clone()),
        Some(_) => {
            return Err("format delta \"highlight\" must be a string or null".to_owned());
        }
    };

    let font_size = match object.get("fontSize") {
        None => Patch::Keep,
        Some(Value::Null) => Patch::Clear,
        Some(Value::Number(value)) => Patch::Set(
            value
                .as_f64()
                .ok_or_else(|| "format delta \"fontSize\" must be finite".to_owned())?,
        ),
        Some(_) => {
            return Err("format delta \"fontSize\" must be a number or null".to_owned());
        }
    };

    let font_family = match object.get("fontFamily") {
        None => Patch::Keep,
        Some(Value::Null) => Patch::Clear,
        Some(Value::Object(value)) => {
            let ascii = value.get("ascii").and_then(Value::as_str).ok_or_else(|| {
                "format delta \"fontFamily\" requires string \"ascii\"".to_owned()
            })?;
            let h_ansi = value
                .get("hAnsi")
                .map(|entry| {
                    entry
                        .as_str()
                        .map(str::to_owned)
                        .ok_or_else(|| "fontFamily \"hAnsi\" must be a string".to_owned())
                })
                .transpose()?;
            Patch::Set(FontFamilyPatch {
                ascii: ascii.to_owned(),
                h_ansi,
            })
        }
        Some(_) => {
            return Err("format delta \"fontFamily\" must be an object or null".to_owned());
        }
    };

    let mut other = BTreeMap::new();
    if let Some(value) = object.get("other") {
        let entries = value
            .as_object()
            .ok_or_else(|| "format delta \"other\" must be an object".to_owned())?;
        for (key, value) in entries {
            other.insert(
                key.clone(),
                if value.is_null() {
                    None
                } else {
                    Some(Any::from_json(&value.to_string()).map_err(|error| {
                        format!("format delta \"other\" entry {key:?} is not JSON: {error}")
                    })?)
                },
            );
        }
    }

    Ok(InlineFormatDelta {
        bold: bool_patch("bold")?,
        italic: bool_patch("italic")?,
        underline,
        strike,
        color,
        highlight,
        font_size,
        font_family,
        language: match object.get("language") {
            None => Patch::Keep,
            Some(Value::Null) => Patch::Clear,
            Some(value) => Patch::Set(LanguagePatch::parse(value)?),
        },
        other,
    })
}

const UNDERLINE_STYLES: &[&str] = &[
    "single",
    "words",
    "double",
    "thick",
    "dotted",
    "dottedHeavy",
    "dash",
    "dashedHeavy",
    "dashLong",
    "dashLongHeavy",
    "dotDash",
    "dashDotHeavy",
    "dotDotDash",
    "dashDotDotHeavy",
    "wave",
    "wavyHeavy",
    "wavyDouble",
];

const HIGHLIGHT_NAMES: &[&str] = &[
    "black",
    "blue",
    "cyan",
    "green",
    "magenta",
    "red",
    "yellow",
    "white",
    "darkBlue",
    "darkCyan",
    "darkGreen",
    "darkMagenta",
    "darkRed",
    "darkYellow",
    "darkGray",
    "lightGray",
];

const THEME_COLORS: &[&str] = &[
    "dark1",
    "light1",
    "dark2",
    "light2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hyperlink",
    "followedHyperlink",
    "background1",
    "text1",
    "background2",
    "text2",
];

/// Lowers a host edit run's `marks` to the attributes the formatting commands write, in key
/// order; `Any::Null` removes a key. Refuses unknown marks and unsupported values.
pub(crate) fn text_marks_overlay(
    marks: &serde_json::Map<String, Value>,
) -> Result<Vec<(String, Any)>, String> {
    let flag = |key: &str, value: &Value| match value {
        Value::Bool(true) => Ok(Patch::Set(true)),
        Value::Bool(false) => Ok(Patch::Clear),
        _ => Err(format!("mark {key:?} must be a boolean")),
    };
    let mut delta = InlineFormatDelta::default();
    let mut vertical = None;
    for (key, value) in marks {
        match key.as_str() {
            "bold" => delta.bold = flag(key, value)?,
            "italic" => delta.italic = flag(key, value)?,
            "underline" => {
                delta.underline = match value {
                    Value::Bool(true) => Patch::Set(UnderlinePatch::default()),
                    Value::Bool(false) => Patch::Clear,
                    Value::String(style) if style == "none" => Patch::Clear,
                    Value::String(style) if UNDERLINE_STYLES.contains(&style.as_str()) => {
                        Patch::Set(UnderlinePatch {
                            style: Some(style.clone()),
                            color: None,
                        })
                    }
                    _ => {
                        return Err(
                            "mark \"underline\" must be a boolean or a Word underline style"
                                .to_owned(),
                        );
                    }
                }
            }
            "strike" => {
                delta.strike = match value
                    .as_bool()
                    .map(|on| if on { "sngStrike" } else { "noStrike" })
                    .or(value.as_str())
                {
                    Some("sngStrike") => Patch::Set(StrikePatch { double: false }),
                    Some("dblStrike") => Patch::Set(StrikePatch { double: true }),
                    Some("noStrike") => Patch::Clear,
                    _ => {
                        return Err("mark \"strike\" must be a boolean, \"sngStrike\", \"dblStrike\" or \"noStrike\"".to_owned());
                    }
                }
            }
            "verticalAlign" => {
                vertical = match value.as_str() {
                    Some(align @ ("superscript" | "subscript")) => Some(align),
                    Some("baseline") => {
                        return Err(
                            "mark \"verticalAlign\" \"baseline\" is not supported yet".to_owned()
                        );
                    }
                    _ => {
                        return Err(
                            "mark \"verticalAlign\" must be \"superscript\" or \"subscript\""
                                .to_owned(),
                        );
                    }
                }
            }
            "color" => {
                delta.color = match value {
                    Value::String(rgb)
                        if rgb.len() == 6 && rgb.bytes().all(|byte| byte.is_ascii_hexdigit()) =>
                    {
                        Patch::Set(ColorPatch::Rgb(rgb.clone()))
                    }
                    Value::Object(object) if object.len() == 1 => match object.get("themeColor") {
                        Some(Value::String(theme)) if THEME_COLORS.contains(&theme.as_str()) => {
                            Patch::Set(ColorPatch::Theme(theme.clone()))
                        }
                        _ => return Err("mark \"color\" has an unknown theme colour".to_owned()),
                    },
                    _ => {
                        return Err(
                            "mark \"color\" must be six hex digits or {\"themeColor\"}".to_owned()
                        );
                    }
                }
            }
            "highlight" => {
                delta.highlight = match value.as_str() {
                    Some("none") => {
                        return Err("mark \"highlight\" \"none\" is not supported yet".to_owned());
                    }
                    Some(name) if HIGHLIGHT_NAMES.contains(&name) => Patch::Set(name.to_owned()),
                    _ => {
                        return Err(
                            "mark \"highlight\" must be a Word highlight colour name".to_owned()
                        );
                    }
                }
            }
            "fontSizePt" => {
                delta.font_size = match value.as_f64() {
                    Some(points)
                        if (1.0..=1638.0).contains(&points) && (points * 2.0).fract() == 0.0 =>
                    {
                        Patch::Set(points)
                    }
                    _ => {
                        return Err(
                            "mark \"fontSizePt\" must be 1 to 1638 points in half-point steps"
                                .to_owned(),
                        );
                    }
                }
            }
            "fontFamily" => {
                delta.font_family = match value.as_str() {
                    Some(name)
                        if !name.trim().is_empty()
                            && name.chars().count() <= 255
                            && !name.chars().any(char::is_control) =>
                    {
                        Patch::Set(FontFamilyPatch {
                            ascii: name.to_owned(),
                            h_ansi: Some(name.to_owned()),
                        })
                    }
                    _ => return Err("mark \"fontFamily\" must be a font name".to_owned()),
                }
            }
            other => return Err(format!("unknown mark {other:?}")),
        }
    }
    let mut overlay: Vec<(String, Any)> = delta
        .to_attrs()
        .map_err(|error| error.to_string())?
        .into_iter()
        .map(|(key, value)| (key.to_string(), value))
        .collect();
    if let Some(align) = vertical {
        let on = |mark: &str| {
            if align == mark {
                Any::Bool(true)
            } else {
                Any::Null
            }
        };
        overlay.push(("superscript".to_owned(), on("superscript")));
        overlay.push(("subscript".to_owned(), on("subscript")));
    }
    overlay.sort_by(|(left, _), (right, _)| left.cmp(right));
    Ok(overlay)
}

/// The run attributes a host mark name stands for.
fn mark_attr_keys(mark: &str) -> Option<&'static [&'static str]> {
    Some(match mark {
        "bold" => &["bold"],
        "italic" => &["italic"],
        "underline" => &["underline"],
        "strike" => &["strike", "doubleStrike"],
        "verticalAlign" => &["superscript", "subscript", "vertAlign"],
        "color" => &["textColor", "color"],
        "highlight" => &["highlight"],
        "fontSizePt" => &["fontSize", "fontSizeCs", "sz"],
        "fontFamily" => &["fontFamily", "rFonts"],
        _ => return None,
    })
}

/// What a host `clear` returns to the styles: every character formatting attribute, or the
/// attributes of the named marks.
#[derive(Clone, Debug, PartialEq)]
pub(crate) enum ClearMarks {
    All,
    Keys(Vec<&'static str>),
}

/// Parses a host `clear`: `"all"` or a non-empty list of mark names, returned with the names.
pub(crate) fn parse_clear_marks(value: &Value) -> Result<(ClearMarks, Vec<String>), String> {
    match value {
        Value::String(all) if all == "all" => Ok((ClearMarks::All, Vec::new())),
        Value::Array(names) if !names.is_empty() => {
            let mut keys = Vec::new();
            let mut marks = Vec::new();
            for name in names {
                let name = name
                    .as_str()
                    .ok_or_else(|| "clear lists mark names".to_owned())?;
                let attrs = mark_attr_keys(name)
                    .ok_or_else(|| format!("unknown mark {name:?} in clear"))?;
                keys.extend_from_slice(attrs);
                marks.push(name.to_owned());
            }
            Ok((ClearMarks::Keys(keys), marks))
        }
        _ => Err("clear must be \"all\" or a non-empty list of mark names".to_owned()),
    }
}

/// Formatting policy for [`EditingDoc::insert_text`].
#[derive(Clone, Debug, Default, PartialEq)]
pub enum FormatPolicy {
    /// Match typing: copy the formatting attributes of the character before the insertion point
    /// (or after it at a paragraph start). Tracked-change stamps are never inherited; a hyperlink
    /// is inherited only when the insertion point is strictly inside it.
    #[default]
    Inherit,
    /// Insert with exactly these formatting attributes.
    Explicit(BTreeMap<String, Any>),
    /// Insert with no formatting attributes.
    Plain,
}

pub(crate) fn is_active(attrs: Option<&Attrs>, key: &str) -> bool {
    matches!(attrs.and_then(|attrs| attrs.get(key)), Some(value) if *value != Any::Null)
}

/// Whether suggested formatting over `chunks` would cross a field result, a content control or
/// a field, which it refuses.
fn holds_suggestion_container<T: ReadTxn>(chunks: &[crate::ops::Chunk], txn: &T) -> bool {
    chunks.iter().any(|chunk| {
        chunk.attr_active("fieldResult")
            || matches!(&chunk.kind, crate::ops::ChunkKind::Embed(Some(map))
                if crate::map_string(map, txn, crate::KIND_KEY).as_deref() == Some("sdt")
                    || (crate::map_string(map, txn, crate::KIND_KEY).as_deref() == Some("field")
                        && crate::map_string(map, txn, "modelKind").as_deref() == Some("field")
                        && !map.contains_key(txn, crate::seed::LINK_RUNS)))
    })
}

/// Whether suggested formatting over `start..end` of a story, and over the text its block embeds
/// hold, would be refused anywhere, so a refusal leaves every part of the selection unchanged.
fn refuses_suggestion<T: ReadTxn>(story: &TextRef, txn: &T, start: u32, end: u32) -> bool {
    let chunks = story_chunks(story.diff(txn, YChange::identity), txn, start..end, false);
    free_spans_in(&chunks, start, end, false)
        .into_iter()
        .any(|(at, len)| {
            holds_suggestion_container(&crate::ops::snapshot_range(story, txn, at, at + len), txn)
        })
        || block_children_in(&chunks, txn, false)
            .iter()
            .any(|(child, _)| {
                crate::story_text(txn, child).is_some_and(|text| {
                    let len = text.len(txn);
                    len > 0 && refuses_suggestion(&text, txn, 0, len)
                })
            })
}

/// The run attributes that are character formatting, the only ones clearing formatting removes:
/// weight, slant, underline, strike (single and double), raised or lowered text, colour,
/// highlight and shading, size and font (complex-script variants included), spacing, position,
/// scaling and kerning, caps, emboss, imprint, outline, shadow, hidden text, emphasis marks, text
/// effects, run style and proofing language. Script direction (`rtl`, `cs`) is kept, as clearing it
/// would reorder right-to-left text, and fields, hyperlinks, comment and bookmark anchors,
/// revisions and source bookkeeping always stay.
pub(crate) const FORMATTING_ATTRS: &[&str] = &[
    "bold",
    "italic",
    "boldCs",
    "italicCs",
    "underline",
    "strike",
    "doubleStrike",
    "superscript",
    "subscript",
    "vertAlign",
    "textColor",
    "color",
    "highlight",
    "shading",
    "fontSize",
    "fontSizeCs",
    "fontFamily",
    "rFonts",
    "sz",
    "characterSpacing",
    "typography",
    "allCaps",
    "smallCaps",
    "emboss",
    "imprint",
    "hidden",
    "textShadow",
    "textOutline",
    "textEffect",
    "modernTextEffects",
    "emphasisMark",
    "runStyle",
    "language",
    "lang",
    "snapToGrid",
];

/// The stories whose text a block embed holds: a table's cells or a block control's content. Each
/// with whether its contents are locked, when `locked` says it of the story around the embed.
fn block_child_stories<T: ReadTxn>(embed: &MapRef, txn: &T, locked: bool) -> Vec<(String, bool)> {
    let stories: Vec<String> = match map_string(embed, txn, KIND_KEY).as_deref() {
        Some("table") => match embed.get(txn, "rows") {
            Some(Out::Any(Any::Array(rows))) => {
                let mut seen = HashSet::new();
                crate::policy::cell_stories(&rows)
                    .filter(|story| seen.insert(*story))
                    .map(str::to_owned)
                    .collect()
            }
            _ => Vec::new(),
        },
        Some("blockSdt") => map_string(embed, txn, "story").into_iter().collect(),
        _ => Vec::new(),
    };
    let locked = crate::policy::locks_contents(embed, txn, locked);
    stories.into_iter().map(|story| (story, locked)).collect()
}

fn block_children_in<T: ReadTxn>(
    chunks: &[StoryChunk],
    txn: &T,
    locked: bool,
) -> Vec<(String, bool)> {
    chunks
        .iter()
        .filter_map(|chunk| chunk.block.as_ref())
        .flat_map(|embed| block_child_stories(embed, txn, locked))
        .collect()
}

/// Tests whether every text unit carries a non-null attribute, in block embeds too, but for the
/// ones that formatting keeps as they are because their contents are `locked`; `saw_text` reports
/// whether there was any.
fn text_has<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    (start, end): (u32, u32),
    key: &str,
    locked: bool,
    saw_text: &mut bool,
) -> bool {
    let mut offset = 0;
    for diff in story.diff(txn, YChange::identity) {
        let len = out_len(&diff.insert);
        let chunk_end = offset + len;
        if chunk_end.min(end) > offset.max(start) {
            match &diff.insert {
                Out::Any(Any::String(_)) if !locked => {
                    *saw_text = true;
                    if !is_active(diff.attributes.as_deref(), key) {
                        return false;
                    }
                }
                Out::YMap(embed) => {
                    for (child, locked) in block_child_stories(embed, txn, locked) {
                        if let Some(child) = crate::story_text(txn, &child)
                            && !text_has(&child, txn, (0, child.len(txn)), key, locked, saw_text)
                        {
                            return false;
                        }
                    }
                }
                _ => {}
            }
        }
        offset = chunk_end;
        if offset >= end {
            break;
        }
    }
    true
}

fn all_text_has<T: ReadTxn>(
    story: &TextRef,
    txn: &T,
    range: (u32, u32),
    key: &str,
    locked: bool,
) -> bool {
    let mut saw_text = false;
    text_has(story, txn, range, key, locked, &mut saw_text) && saw_text
}

/// Why formatting kept a paragraph as it was: a content control locks it, or saving it rewritten
/// would drop content its source holds.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub enum KeptReason {
    /// Alternate content, such as a text box or drawing with its fallback.
    AlternateContent,
    /// A page or column break.
    Break,
    /// A content control inside the paragraph.
    ContentControl,
    /// A field nested in another field's result, or field characters inside a hyperlink.
    Field,
    /// A bookmark or permission anchor inside a hyperlink.
    HyperlinkMarker,
    /// A content control around it locks its contents.
    Locked,
    /// Source XML that could not be read.
    Unreadable,
}

impl KeptReason {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::AlternateContent => "alternateContent",
            Self::Break => "break",
            Self::ContentControl => "contentControl",
            Self::Field => "field",
            Self::HyperlinkMarker => "hyperlinkMarker",
            Self::Locked => "locked",
            Self::Unreadable => "unreadable",
        }
    }
}

/// The paragraphs a formatting edit kept unchanged, counted by reason.
pub type KeptUnchanged = BTreeMap<KeptReason, u32>;

/// Whether one of `stories`, each with whether it is locked, or of those that they hold has text
/// that is open.
fn hold_open_text<T: ReadTxn>(txn: &T, mut stories: Vec<(String, bool)>) -> bool {
    while let Some((story, locked)) = stories.pop() {
        let Some(text) = crate::story_text(txn, &story) else {
            continue;
        };
        let diffs = text.diff(txn, YChange::identity);
        let chunks = story_chunks(diffs, txn, 0..text.len(txn), false);
        if !locked && chunks.iter().any(|chunk| chunk.text) {
            return true;
        }
        stories.extend(block_children_in(&chunks, txn, locked));
    }
    false
}

/// The stories of the cells and controls that `range` covers, and those in them, in document order,
/// each with whether it is locked when `locked` says it of the range's own.
pub(crate) fn stories_in<T: ReadTxn>(
    txn: &T,
    range: &StoryRange,
    locked: bool,
) -> Vec<(String, bool)> {
    let Some(text) = crate::story_text(txn, &range.story) else {
        return Vec::new();
    };
    let diffs = text.diff(txn, YChange::identity);
    let chunks = story_chunks(diffs, txn, range.start..range.end, false);
    let mut stories = Vec::new();
    for (story, locked) in block_children_in(&chunks, txn, locked) {
        let len = crate::story_text(txn, &story).map_or(0, |text| text.len(txn));
        let whole = StoryRange::new(story.clone(), 0, len);
        stories.push((story, locked));
        stories.extend(stories_in(txn, &whole, locked));
    }
    stories
}

/// The open parts of a range of `story`, in order: the range, or the open stories in a locked one.
fn open_parts_of<T: ReadTxn>(txn: &T, range: StoryRange, locked: bool) -> Vec<StoryRange> {
    if !locked {
        return vec![range];
    }
    let Some(text) = crate::story_text(txn, &range.story) else {
        return Vec::new();
    };
    let diffs = text.diff(txn, YChange::identity);
    let chunks = story_chunks(diffs, txn, range.start..range.end, false);
    block_children_in(&chunks, txn, locked)
        .into_iter()
        .flat_map(|(story, locked)| open_story(txn, story, locked))
        .collect()
}

/// The open parts of the whole `story`. Blocks can end a control behind its last paragraph, where
/// no range over paragraphs reaches: what they hold are parts of their own.
fn open_story<T: ReadTxn>(txn: &T, story: String, locked: bool) -> Vec<StoryRange> {
    let Some(text) = crate::story_text(txn, &story) else {
        return Vec::new();
    };
    let len = text.len(txn);
    if locked {
        return open_parts_of(txn, StoryRange::new(story, 0, len), locked);
    }
    let end = crate::pilcrows(&text, txn).last().map(|(index, _)| *index);
    let diffs = text.diff(txn, YChange::identity);
    let behind = story_chunks(diffs, txn, end.unwrap_or(0)..len, false);
    end.map(|end| StoryRange::new(story, 0, end))
        .into_iter()
        .chain(
            block_children_in(&behind, txn, locked)
                .into_iter()
                .flat_map(|(story, locked)| open_story(txn, story, locked)),
        )
        .collect()
}

struct Keeper<'d> {
    doc: &'d EditingDoc,
    sources: Option<Option<crate::identity::SourceParagraphs>>,
    kept: KeptUnchanged,
    /// Whether the contents of the range's own story are locked.
    around: bool,
}

impl<'d> Keeper<'d> {
    fn new(doc: &'d EditingDoc, around: bool) -> Self {
        Self {
            doc,
            sources: None,
            kept: KeptUnchanged::new(),
            around,
        }
    }

    fn rewrite_loss(&mut self, key: &str) -> Option<KeptReason> {
        let doc = self.doc;
        self.sources
            .get_or_insert_with(|| {
                doc.source_index()
                    .map(crate::identity::SourceParagraphs::new)
            })
            .as_mut()?
            .rewrite_loss(key)
    }

    fn keep(&mut self, reason: KeptReason) {
        *self.kept.entry(reason).or_default() += 1;
    }

    /// Refuses an edit of a locked range without open text in it, before anything is written. Over
    /// a range of an open story the edit goes on, and what it leaves out is counted.
    fn refuse_locked<T: ReadTxn>(&self, txn: &T, children: &[(String, bool)]) -> OpResult<()> {
        if self.around && !hold_open_text(txn, children.to_vec()) {
            return Err(OpError::LockedSdt);
        }
        Ok(())
    }
}

/// A piece of a story as one reading of it saw it. Formatting moves no offset, so the pieces stay
/// right for every paragraph a loop has yet to format.
struct StoryChunk {
    start: u32,
    end: u32,
    text: bool,
    font_text: Option<Arc<str>>,
    block: Option<MapRef>,
    pilcrow: bool,
    attrs: Option<Box<Attrs>>,
}

fn story_chunks<T: ReadTxn>(
    diffs: Vec<Diff<YChange>>,
    txn: &T,
    range: Range<u32>,
    merge_font: bool,
) -> Vec<StoryChunk> {
    let mut chunks = Vec::new();
    let mut offset = 0;
    for diff in diffs {
        if offset >= range.end {
            break;
        }
        let start = offset;
        let utf16_len = out_len(&diff.insert);
        offset += utf16_len;
        if offset <= range.start {
            continue;
        }
        let text = match &diff.insert {
            Out::Any(Any::String(_)) => true,
            Out::YMap(embed) => embed.contains_key(txn, crate::seed::LINK_RUNS),
            _ => false,
        };
        let pilcrow = matches!(&diff.insert, Out::YMap(embed) if crate::is_pilcrow(embed, txn));
        let (font_text, block) = match diff.insert {
            Out::Any(Any::String(text)) if merge_font => (Some(text), None),
            Out::YMap(embed)
                if map_string(&embed, txn, KIND_KEY)
                    .is_some_and(|kind| crate::segments::is_block_embed(&kind)) =>
            {
                (None, Some(embed))
            }
            _ => (None, None),
        };
        chunks.push(StoryChunk {
            start,
            end: offset,
            text,
            font_text,
            block,
            pilcrow,
            attrs: diff.attributes,
        });
    }
    chunks
}

fn chunks_within(chunks: &[StoryChunk], start: u32, end: u32) -> impl Iterator<Item = &StoryChunk> {
    let first = chunks.partition_point(|chunk| chunk.end <= start);
    chunks[first..]
        .iter()
        .take_while(move |chunk| chunk.start < end)
        .filter(move |chunk| chunk.end.min(end) > chunk.start.max(start))
}

/// The unprotected formatting set anywhere in `start..end`, each mapped to null.
fn clearing_attrs_in(chunks: &[StoryChunk], start: u32, end: u32) -> Attrs {
    let mut keys: BTreeMap<String, ()> = BTreeMap::new();
    for chunk in chunks_within(chunks, start, end) {
        for (key, value) in chunk.attrs.iter().flat_map(|attrs| attrs.iter()) {
            if *value != Any::Null && FORMATTING_ATTRS.contains(&key.as_ref()) {
                keys.insert(key.to_string(), ());
            }
        }
    }
    keys.into_keys()
        .map(|key| (Arc::from(key.as_str()), Any::Null))
        .collect()
}

/// Whether setting `attrs` would change any text in `start..end`.
fn changes_text_in(
    chunks: &[StoryChunk],
    start: u32,
    end: u32,
    attrs: &Attrs,
    font_merge: Option<FontMerge<'_>>,
) -> bool {
    changes_units_in(chunks, start, end, attrs, true, font_merge)
}

/// Whether setting `attrs` would change a unit in `start..end` that a pass writes: text only, or
/// with `text_only` false every unit but block embeds. A paragraph mark holds no run formatting
/// of its own, so one without a key counts as already holding what the pass writes for it.
fn changes_units_in(
    chunks: &[StoryChunk],
    start: u32,
    end: u32,
    attrs: &Attrs,
    text_only: bool,
    font_merge: Option<FontMerge<'_>>,
) -> bool {
    chunks_within(chunks, start, end)
        .filter(|chunk| {
            if text_only {
                chunk.text
            } else {
                chunk.block.is_none()
            }
        })
        .any(|chunk| {
            attrs_change_chunk(
                attrs,
                chunk.attrs.as_deref(),
                chunk.pilcrow,
                font_merge,
                chunk.font_text.as_deref().unwrap_or_default(),
                (
                    start.saturating_sub(chunk.start),
                    end.min(chunk.end) - chunk.start,
                ),
            )
        })
}

fn attrs_change_chunk(
    attrs: &Attrs,
    current: Option<&Attrs>,
    pilcrow: bool,
    font_merge: Option<FontMerge<'_>>,
    text: &str,
    part: (u32, u32),
) -> bool {
    attrs.iter().any(|(key, value)| {
        let previous = current.and_then(|current| current.get(key));
        if pilcrow && previous.is_none() {
            return false;
        }
        let previous = previous.unwrap_or(&Any::Null);
        if let Some(font_merge) = font_merge
            && key.as_ref() == "fontFamily"
        {
            let complex_script = attrs
                .get("complexScript")
                .or_else(|| current.and_then(|attrs| attrs.get("complexScript")));
            *previous
                != merge_font_family(
                    font_merge.base(Some(previous)),
                    value,
                    complex_script,
                    text,
                    part,
                )
        } else if key.as_ref() == "language" && matches!(value, Any::Map(_)) {
            *previous != merge_language(current.and_then(|attrs| attrs.get(key)), value)
        } else {
            previous != value
        }
    })
}

fn merge_chunk_format<'a>(
    patch: &mut Attrs,
    previous: impl Fn(&str) -> Option<&'a Any>,
    write_language: bool,
    font_merge: Option<FontMerge<'_>>,
    text: &str,
    part: (u32, u32),
) {
    if let Some(language @ Any::Map(_)) = patch.get_mut("language") {
        if write_language {
            *language = merge_language(previous("language"), language);
        } else {
            patch.remove("language");
        }
    }
    if let Some(merge) = font_merge
        && let Some(fonts) = patch.get("fontFamily")
    {
        let fonts = merge_font_family(
            merge.base(previous("fontFamily")),
            fonts,
            patch
                .get("complexScript")
                .or_else(|| previous("complexScript")),
            text,
            part,
        );
        patch.insert(Arc::from("fontFamily"), fonts);
    }
}

fn push_format_retain(
    deltas: &mut Vec<Delta<In>>,
    cursor: &mut u32,
    start: u32,
    end: u32,
    attrs: Attrs,
) {
    if attrs.is_empty() {
        return;
    }
    if start > *cursor {
        deltas.push(Delta::Retain(start - *cursor, None));
    }
    if let Some(Delta::Retain(len, Some(previous))) = deltas.last_mut()
        && previous.as_ref() == &attrs
    {
        *len += end - start;
    } else {
        deltas.push(Delta::Retain(end - start, Some(Box::new(attrs))));
    }
    *cursor = end;
}

fn apply_format_retains(story: &TextRef, txn: &mut TransactionMut<'_>, deltas: Vec<Delta<In>>) {
    match deltas.as_slice() {
        [] => {}
        [Delta::Retain(len, Some(attrs))] => {
            story.format(txn, 0, *len, attrs.as_ref().clone());
        }
        [Delta::Retain(at, None), Delta::Retain(len, Some(attrs))] => {
            story.format(txn, *at, *len, attrs.as_ref().clone());
        }
        _ => {
            story.apply_delta(txn, deltas);
        }
    }
}

/// The parts of `start..end` outside block embeds.
fn free_spans_in(chunks: &[StoryChunk], start: u32, end: u32, text_only: bool) -> Vec<(u32, u32)> {
    let mut spans = Vec::new();
    let mut from = start;
    for chunk in chunks_within(chunks, start, end) {
        if chunk.block.is_some() || (text_only && !chunk.text) {
            let cut = chunk.start.max(start);
            if cut > from {
                spans.push((from, cut - from));
            }
            from = chunk.end.min(end);
        }
    }
    if end > from {
        spans.push((from, end - from));
    }
    spans
}

/// A paragraph of a story: the range it spans, its own paragraph mark included, its id and its
/// paragraph style.
struct StoryParagraph {
    start: u32,
    end: u32,
    key: Option<String>,
    style: Option<String>,
}

/// The paragraphs of a story, in order.
fn story_paragraphs<T: ReadTxn>(diffs: &[Diff<YChange>], txn: &T) -> Vec<StoryParagraph> {
    let mut paragraphs = Vec::new();
    let mut start = 0;
    let mut offset = 0;
    for diff in diffs {
        let end = offset + out_len(&diff.insert);
        if let Out::YMap(embed) = &diff.insert
            && crate::is_pilcrow(embed, txn)
        {
            paragraphs.push(StoryParagraph {
                start,
                end,
                key: map_string(embed, txn, crate::PARA_ID),
                style: map_string(embed, txn, "pStyle"),
            });
            start = end;
        }
        offset = end;
    }
    if offset > start {
        paragraphs.push(StoryParagraph {
            start,
            end: offset,
            key: None,
            style: None,
        });
    }
    paragraphs
}

fn hyperlink_style_id(index: &crate::identity::SourceIndex) -> Option<String> {
    let package = ooxml_opc::RetainedPackage::from_bytes(index.bytes()).ok()?;
    let limits = docx_parse::ParseLimits::default();
    let (position, (part, _)) = package.parts().enumerate().find(|(_, (path, size))| {
        path.eq_ignore_ascii_case("word/styles.xml") && *size <= limits.max_xml_bytes as u64
    })?;
    let xml = package.read(position).ok()?;
    let definitions = docx_parse::parse_style_definitions(
        &xml,
        None,
        part,
        &mut docx_parse::ParseBudget::new(&limits),
    )
    .ok()?;
    let mut styles = definitions
        .styles
        .iter()
        .filter(|style| style.style_type == "character" && !style.style_id.is_empty());
    styles
        .clone()
        .find(|style| style.style_id.eq_ignore_ascii_case("Hyperlink"))
        .or_else(|| {
            styles.find(|style| {
                style
                    .name
                    .as_deref()
                    .is_some_and(|name| name.eq_ignore_ascii_case("Hyperlink"))
            })
        })
        .map(|style| style.style_id.clone())
}

fn hyperlink_style_delta(
    source: &crate::seed::SourceMetadata,
    story: &str,
    paragraph_style: Option<&str>,
    run_style: &Any,
    attrs: &BTreeMap<String, Any>,
) -> OpResult<Attrs> {
    if attrs
        .get(HYPERLINK)
        .is_some_and(|value| *value != Any::Null)
    {
        return Ok(Attrs::new());
    }
    let base_run_style = match attrs.get("runStyle") {
        Some(run_style @ Any::Map(style)) => match style.get("styleId") {
            Some(Any::String(id)) if id.eq_ignore_ascii_case("DefaultParagraphFont") => {
                Some(run_style)
            }
            Some(Any::String(_)) => return Ok(Attrs::new()),
            _ => None,
        },
        _ => None,
    };
    let base = styled_run_base(source, story, paragraph_style, base_run_style)?;
    let styled = styled_run_base(source, story, paragraph_style, Some(run_style))?;
    if ["superscript", "subscript"].into_iter().any(|key| {
        let inherited = base.get(key);
        styled.get(key) != inherited || attrs.get(key) != inherited
    }) {
        return Ok(Attrs::new());
    }
    let mut delta = Attrs::from([(Arc::from("runStyle"), run_style.clone())]);
    for key in styled
        .keys()
        .chain(base.keys().filter(|key| !styled.contains_key(*key)))
    {
        let key = key.as_str();
        let inherited = base.get(key);
        let value = styled.get(key);
        if key == "runStyle" || value == inherited {
            continue;
        }
        if !FORMATTING_ATTRS.contains(&key) {
            return Ok(Attrs::new());
        }
        let current = attrs.get(key);
        if current == inherited {
            delta.insert(Arc::from(key), value.cloned().unwrap_or(Any::Null));
        } else if [current, inherited, value]
            .into_iter()
            .any(|value| matches!(value, Some(Any::Map(_))))
        {
            return Ok(Attrs::new());
        }
    }
    Ok(delta)
}

/// What a formatting pass writes over a range: the given attributes, or cleared character
/// formatting. A clear with the document's source returns each run to what its paragraph style,
/// and the table style around it, give; without a source it removes the attributes.
#[derive(Clone, Copy)]
enum RunDelta<'a> {
    Set {
        attrs: &'a Attrs,
        font_merge: Option<FontMerge<'a>>,
    },
    Clear(Option<&'a crate::seed::SourceMetadata>),
}

impl<'a> RunDelta<'a> {
    fn font_merge(self) -> Option<FontMerge<'a>> {
        match self {
            Self::Set { font_merge, .. } => font_merge,
            Self::Clear(_) => None,
        }
    }
}

#[derive(Clone, Copy)]
enum FontMerge<'a> {
    Existing,
    Reset(&'a Any),
}

impl<'a> FontMerge<'a> {
    fn base(self, current: Option<&'a Any>) -> Option<&'a Any> {
        match self {
            Self::Existing => current,
            Self::Reset(reset) => Some(reset),
        }
    }
}

/// The run attributes the styles give an unformatted run of a paragraph styled `paragraph_style`
/// in `story_id`.
fn styled_run_base(
    source: &crate::seed::SourceMetadata,
    story_id: &str,
    paragraph_style: Option<&str>,
    run_style: Option<&Any>,
) -> OpResult<BTreeMap<String, Any>> {
    Ok(source
        .seeded_run_attrs(story_id, paragraph_style, run_style)
        .map_err(OpError::InvalidFormatValue)?
        .into_iter()
        .collect())
}

/// Every character-formatting attribute set back to `base`, removed where `base` has none. Only
/// [`FORMATTING_ATTRS`] are written, so script direction and every other attribute a clear keeps
/// stay as they are even where the styles give them a value.
fn reset_to(base: &BTreeMap<String, Any>) -> Attrs {
    FORMATTING_ATTRS
        .iter()
        .map(|key| {
            (
                Arc::from(*key),
                base.get(*key).cloned().unwrap_or(Any::Null),
            )
        })
        .collect()
}

/// The attributes `delta` writes over a paragraph styled `paragraph_style` in `story_id`;
/// `remove` gives the attributes a clear without the document's source removes.
fn paragraph_delta(
    delta: RunDelta<'_>,
    story_id: &str,
    paragraph_style: Option<&str>,
    remove: impl FnOnce() -> Attrs,
) -> OpResult<Attrs> {
    match delta {
        RunDelta::Set { attrs, .. } => Ok(attrs.clone()),
        RunDelta::Clear(Some(source)) => Ok(reset_to(&styled_run_base(
            source,
            story_id,
            paragraph_style,
            None,
        )?)),
        RunDelta::Clear(None) => Ok(remove()),
    }
}

impl EditingDoc {
    /// Toggles one simple format across a range.
    pub fn toggle_format(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        format: SimpleFormat,
    ) -> OpResult<Receipt> {
        self.toggle_format_keeping(ctx, range, format)
            .map(|(receipt, _)| receipt)
    }

    /// [`Self::toggle_format`], also counting the table-cell and content-control paragraphs it
    /// kept unchanged because saving them rewritten would lose content.
    pub fn toggle_format_keeping(
        &self,
        ctx: &EditCtx,
        mut range: StoryRange,
        format: SimpleFormat,
    ) -> OpResult<(Receipt, KeptUnchanged)> {
        self.refuse_cell_write(&range.story)?;
        let locked = self.contents_locked(&range.story);
        let len = range_len(&range)?;
        if len == 0 {
            return Err(OpError::EmptyRange);
        }
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &range.story)?;
        crate::check_range(&story, &txn, range.start, len)?;
        (range.start, range.end) =
            crate::ops::code_point_range(&story, &txn, range.start, range.end);
        let (key, on_value, counterpart) = match format {
            SimpleFormat::Bold => ("bold", Any::Bool(true), None),
            SimpleFormat::Italic => ("italic", Any::Bool(true), None),
            SimpleFormat::Underline => (
                "underline",
                Any::Map(Arc::new(HashMap::from([(
                    "style".into(),
                    Any::from("single"),
                )]))),
                None,
            ),
            SimpleFormat::Strike => (
                "strike",
                Any::Map(Arc::new(HashMap::from([(
                    "double".into(),
                    Any::Bool(false),
                )]))),
                None,
            ),
            SimpleFormat::Superscript => ("superscript", Any::Bool(true), Some("subscript")),
            SimpleFormat::Subscript => ("subscript", Any::Bool(true), Some("superscript")),
        };
        let turn_off = all_text_has(&story, &txn, (range.start, range.end), key, locked);
        let mut attrs =
            Attrs::from([(Arc::from(key), if turn_off { Any::Null } else { on_value })]);
        if let Some(counterpart) = counterpart
            && !turn_off
        {
            attrs.insert(Arc::from(counterpart), Any::Null);
        }
        if ctx.is_suggesting() && refuses_suggestion(&story, &txn, range.start, range.end) {
            return Err(OpError::SuggestedFormattingOverContainer);
        }
        let mut keeper = Keeper::new(self, locked);
        let revision_ids = self.apply_run_format_through(
            &mut txn,
            ctx,
            &story,
            &range,
            RunDelta::Set {
                attrs: &attrs,
                font_merge: None,
            },
            &mut keeper,
        )?;
        let loc_range =
            crate::op::loc_range_in_txn(&range.story, &story, &txn, range.start, range.end)?;
        Ok((
            Receipt {
                range: Some(loc_range),
                revision_ids,
                ..Receipt::default()
            },
            keeper.kept,
        ))
    }

    /// Applies a formatting delta across a range in one transaction.
    pub fn format_range(
        &self,
        ctx: &EditCtx,
        range: StoryRange,
        delta: &InlineFormatDelta,
    ) -> OpResult<Receipt> {
        self.format_range_keeping(ctx, range, delta)
            .map(|(receipt, _)| receipt)
    }

    /// [`Self::format_range`], also counting the table-cell and content-control paragraphs it
    /// kept unchanged because saving them rewritten would lose content.
    pub fn format_range_keeping(
        &self,
        ctx: &EditCtx,
        mut range: StoryRange,
        delta: &InlineFormatDelta,
    ) -> OpResult<(Receipt, KeptUnchanged)> {
        self.refuse_cell_write(&range.story)?;
        let locked = self.contents_locked(&range.story);
        let len = range_len(&range)?;
        if len == 0 {
            return Err(OpError::EmptyRange);
        }
        let attrs = delta.to_attrs()?;
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &range.story)?;
        crate::check_range(&story, &txn, range.start, len)?;
        (range.start, range.end) =
            crate::ops::code_point_range(&story, &txn, range.start, range.end);
        if ctx.is_suggesting() && refuses_suggestion(&story, &txn, range.start, range.end) {
            return Err(OpError::SuggestedFormattingOverContainer);
        }
        let mut keeper = Keeper::new(self, locked);
        let revision_ids = self.apply_run_format_through(
            &mut txn,
            ctx,
            &story,
            &range,
            RunDelta::Set {
                attrs: &attrs,
                font_merge: (matches!(delta.font_family, Patch::Set(_))
                    && !delta.other.contains_key("fontFamily"))
                .then_some(FontMerge::Existing),
            },
            &mut keeper,
        )?;
        let loc_range =
            crate::op::loc_range_in_txn(&range.story, &story, &txn, range.start, range.end)?;
        let receipt = Receipt {
            range: Some(loc_range),
            revision_ids,
            ..Receipt::default()
        };
        Ok((receipt, keeper.kept))
    }

    /// The attributes that return each run of `start..end` of `story_id` to what its styles give,
    /// as seeding gives a run without direct formatting under `source`'s styles: the paragraph
    /// style `paragraph_style` and, unless `clear` is [`ClearMarks::All`], the run's own character
    /// style. Keys no style supplies are removed.
    pub(crate) fn style_reset_pieces<T: ReadTxn>(
        &self,
        txn: &T,
        story: &TextRef,
        story_id: &str,
        (start, end): (u32, u32),
        clear: &ClearMarks,
        paragraph_style: Option<&str>,
        source: Option<&crate::seed::SourceMetadata>,
    ) -> OpResult<Vec<(u32, u32, Attrs)>> {
        let mut pieces = Vec::new();
        for chunk in crate::ops::snapshot_range(story, txn, start, end) {
            let (from, to) = (chunk.start.max(start), chunk.end().min(end));
            if from >= to {
                continue;
            }
            let run_style = match clear {
                ClearMarks::All => None,
                ClearMarks::Keys(_) => chunk.attrs.get("runStyle").cloned(),
            };
            let base = match source {
                Some(source) => {
                    styled_run_base(source, story_id, paragraph_style, run_style.as_ref())?
                }
                None => BTreeMap::new(),
            };
            let attrs: Attrs = match clear {
                ClearMarks::Keys(keys) => keys
                    .iter()
                    .map(|key| {
                        (
                            Arc::from(*key),
                            base.get(*key).cloned().unwrap_or(Any::Null),
                        )
                    })
                    .collect(),
                ClearMarks::All => reset_to(&base),
            };
            match pieces.last_mut() {
                Some((_, last_end, last)) if *last_end == from && *last == attrs => *last_end = to,
                _ => pieces.push((from, to, attrs)),
            }
        }
        Ok(pieces)
    }

    /// A host `formatText` over one non-empty range in one transaction: `clear` returns the
    /// named marks to the styles, then `set` writes its attributes. Returns the revision ids and
    /// the paragraphs kept unchanged because saving them rewritten would lose content.
    pub(crate) fn format_for_batch(
        &self,
        ctx: &EditCtx,
        mut range: StoryRange,
        set: &[(String, Any)],
        clear: Option<&ClearMarks>,
        paragraph_style: Option<&str>,
        source: Option<&crate::seed::SourceMetadata>,
    ) -> OpResult<(Vec<String>, KeptUnchanged)> {
        let locked = self.contents_locked(&range.story);
        let len = range_len(&range)?;
        if len == 0 {
            return Err(OpError::EmptyRange);
        }
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &range.story)?;
        crate::check_range(&story, &txn, range.start, len)?;
        (range.start, range.end) =
            crate::ops::code_point_range(&story, &txn, range.start, range.end);
        if ctx.is_suggesting() && refuses_suggestion(&story, &txn, range.start, range.end) {
            return Err(OpError::SuggestedFormattingOverContainer);
        }
        let set: Attrs = set
            .iter()
            .map(|(key, value)| (Arc::from(key.as_str()), value.clone()))
            .collect();
        let merge_font = set.contains_key("fontFamily");
        let pieces = match clear {
            Some(clear) => self.style_reset_pieces(
                &txn,
                &story,
                &range.story,
                (range.start, range.end),
                clear,
                paragraph_style,
                source,
            )?,
            None => vec![(range.start, range.end, Attrs::new())],
        };
        let mut keeper = Keeper::new(self, locked);
        let mut revision_ids: Vec<String> = Vec::new();
        for (start, end, mut attrs) in pieces {
            let reset_fonts = merge_font.then(|| attrs.remove("fontFamily")).flatten();
            let font_merge = merge_font.then(|| match &reset_fonts {
                Some(reset) => FontMerge::Reset(reset),
                None => FontMerge::Existing,
            });
            attrs.extend(set.iter().map(|(key, value)| (key.clone(), value.clone())));
            let piece = StoryRange::new(range.story.as_str(), start, end);
            for id in self.apply_run_format_through(
                &mut txn,
                ctx,
                &story,
                &piece,
                RunDelta::Set {
                    attrs: &attrs,
                    font_merge,
                },
                &mut keeper,
            )? {
                if !revision_ids.contains(&id) {
                    revision_ids.push(id);
                }
            }
        }
        Ok((revision_ids, keeper.kept))
    }

    /// Sets or clears the protected hyperlink attribute over one non-empty
    /// range. Generic formatting deliberately cannot touch hyperlinks;
    /// hyperlink editing uses this explicit operation instead.
    pub fn set_hyperlink(
        &self,
        ctx: &EditCtx,
        mut range: StoryRange,
        hyperlink: Option<Any>,
    ) -> OpResult<Receipt> {
        self.refuse_content_write(&range.story)?;
        let len = range_len(&range)?;
        if len == 0 {
            return Err(OpError::EmptyRange);
        }
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &range.story)?;
        crate::check_range(&story, &txn, range.start, len)?;
        (range.start, range.end) =
            crate::ops::code_point_range(&story, &txn, range.start, range.end);
        let len = range.end - range.start;
        let style = if hyperlink.is_some()
            && let Some(source) = self.source_metadata()
            && let Some(index) = self.source_index()
            && let Some(id) = hyperlink_style_id(&index)
        {
            source.prepare_patch_table_styles(&range.story, &index);
            let run_style = Any::Map(Arc::new(HashMap::from([("styleId".into(), Any::from(id))])));
            let paragraphs = story_paragraphs(&story.diff(&txn, YChange::identity), &txn);
            Some((source, run_style, paragraphs))
        } else {
            None
        };
        let style_delta = |start, attrs: &BTreeMap<String, Any>| {
            let Some((source, run_style, paragraphs)) = &style else {
                return Ok(Attrs::new());
            };
            let paragraph_style = paragraphs
                .get(paragraphs.partition_point(|paragraph| paragraph.end <= start))
                .and_then(|paragraph| paragraph.style.as_deref());
            hyperlink_style_delta(source, &range.story, paragraph_style, run_style, attrs)
        };
        if ctx.is_suggesting() {
            let chunks = crate::ops::snapshot_range(&story, &txn, range.start, range.end);
            if holds_suggestion_container(&chunks, &txn) {
                return Err(OpError::SuggestedFormattingOverContainer);
            }
            let mut runs = Vec::new();
            let mut changed = false;
            for chunk in chunks {
                let start = chunk.start.max(range.start);
                let end = chunk.end().min(range.end);
                if start >= end {
                    continue;
                }
                if [INS, DEL, RPR_CHANGE]
                    .iter()
                    .any(|key| chunk.attr_active(key))
                {
                    return Err(OpError::OverlapsTrackedChange);
                }
                let text = match &chunk.kind {
                    crate::ops::ChunkKind::Text(text) => String::from_utf16_lossy(
                        &text.encode_utf16().collect::<Vec<_>>()
                            [(start - chunk.start) as usize..(end - chunk.start) as usize],
                    ),
                    crate::ops::ChunkKind::Embed(Some(map)) if chunk.is_run_text(&txn) => {
                        map_string(map, &txn, "displayText").unwrap_or_default()
                    }
                    _ => {
                        return Err(OpError::InvalidFormatValue(
                            "suggested hyperlinks require a text range".to_owned(),
                        ));
                    }
                };
                let mut attrs = chunk.attrs.clone();
                changed |= attrs.get(HYPERLINK) != hyperlink.as_ref();
                for (key, value) in style_delta(start, &chunk.attrs)? {
                    if value == Any::Null {
                        attrs.remove(key.as_ref());
                    } else {
                        attrs.insert(key.to_string(), value);
                    }
                }
                attrs.remove(HYPERLINK);
                if let Some(value) = &hyperlink {
                    attrs.insert(HYPERLINK.to_owned(), value.clone());
                }
                runs.push(crate::RichRun {
                    text,
                    attrs: attrs.into_iter().collect(),
                });
            }
            if !changed {
                return Ok(Receipt::default());
            }
            let written = runs
                .iter()
                .map(|run| crate::ops::utf16_len(&run.text))
                .sum();
            let (receipt, at) = self.replace_range_rich_placed_in(&mut txn, ctx, range, &runs)?;
            story.format(
                &mut txn,
                at,
                written,
                Attrs::from([(Arc::from(HYPERLINK), hyperlink.unwrap_or(Any::Null))]),
            );
            return Ok(receipt);
        }
        let mut style_updates: Vec<(u32, u32, Attrs)> = Vec::new();
        if style.is_some() {
            for chunk in crate::ops::snapshot_range(&story, &txn, range.start, range.end) {
                let start = chunk.start.max(range.start);
                let end = chunk.end().min(range.end);
                if start >= end || !chunk.is_run_text(&txn) {
                    continue;
                }
                let attrs = style_delta(start, &chunk.attrs)?;
                if attrs.is_empty() {
                    continue;
                }
                match style_updates.last_mut() {
                    Some((_, last_end, last_attrs))
                        if *last_end == start && *last_attrs == attrs =>
                    {
                        *last_end = end;
                    }
                    _ => style_updates.push((start, end, attrs)),
                }
            }
        }
        story.format(
            &mut txn,
            range.start,
            len,
            Attrs::from([(Arc::from(HYPERLINK), hyperlink.unwrap_or(Any::Null))]),
        );
        for (start, end, attrs) in style_updates {
            story.format(&mut txn, start, end - start, attrs);
        }
        let loc_range =
            crate::op::loc_range_in_txn(&range.story, &story, &txn, range.start, range.end)?;
        Ok(Receipt {
            range: Some(loc_range),
            ..Receipt::default()
        })
    }

    /// Clears character formatting while retaining tracked-change stamps and hyperlinks: each run
    /// returns to what its paragraph style, and the table style around it, give, and loses its
    /// character style. Without the opened document's styles the formatting is removed.
    pub fn clear_formatting(&self, ctx: &EditCtx, range: StoryRange) -> OpResult<Receipt> {
        self.clear_formatting_keeping(ctx, range)
            .map(|(receipt, _)| receipt)
    }

    /// [`Self::clear_formatting`], also counting the table-cell and content-control paragraphs
    /// it kept unchanged because saving them rewritten would lose content.
    pub fn clear_formatting_keeping(
        &self,
        ctx: &EditCtx,
        mut range: StoryRange,
    ) -> OpResult<(Receipt, KeptUnchanged)> {
        self.refuse_cell_write(&range.story)?;
        let locked = self.contents_locked(&range.story);
        let len = range_len(&range)?;
        if len == 0 {
            return Err(OpError::EmptyRange);
        }
        let mut txn = self.transact_for(ctx);
        let story = story_ref(&txn, &range.story)?;
        crate::check_range(&story, &txn, range.start, len)?;
        (range.start, range.end) =
            crate::ops::code_point_range(&story, &txn, range.start, range.end);
        if ctx.is_suggesting() && refuses_suggestion(&story, &txn, range.start, range.end) {
            return Err(OpError::SuggestedFormattingOverContainer);
        }
        let source = self.source_metadata();
        let mut keeper = Keeper::new(self, locked);
        let revision_ids = self.apply_run_format_through(
            &mut txn,
            ctx,
            &story,
            &range,
            RunDelta::Clear(source.as_deref()),
            &mut keeper,
        )?;
        let loc_range =
            crate::op::loc_range_in_txn(&range.story, &story, &txn, range.start, range.end)?;
        let receipt = Receipt {
            range: Some(loc_range),
            revision_ids,
            ..Receipt::default()
        };
        Ok((receipt, keeper.kept))
    }

    /// The open text that `range` covers, in itself and then in every cell and control, and whether
    /// it covers locked text too.
    pub(crate) fn paragraph_parts(&self, range: StoryRange) -> (Vec<StoryRange>, bool) {
        let around = self.contents_locked(&range.story);
        let txn = self.yrs_doc().transact();
        let mut covered = stories_in(&txn, &range, around);
        let locked = around || covered.iter().any(|(_, locked)| *locked);
        covered.retain(|(_, locked)| !locked);
        let whole = covered.into_iter().filter_map(|(story, _)| {
            let text = crate::story_text(&txn, &story)?;
            let (end, _) = crate::pilcrows(&text, &txn).pop()?;
            Some(StoryRange::new(story, 0, end))
        });
        let own = (!around).then_some(range);
        (own.into_iter().chain(whole).collect(), locked)
    }

    /// The parts of `range` that no content control locks: the range itself, or where one locks it
    /// the open controls and cells that it covers.
    pub(crate) fn open_parts(&self, range: StoryRange) -> Vec<StoryRange> {
        let locked = self.contents_locked(&range.story);
        open_parts_of(&self.yrs_doc().transact(), range, locked)
    }

    /// Formats `range`, leaving block embeds unmarked and formatting the
    /// text they hold, so a selection across a table formats its cells and not the table. Text
    /// that a content control locks keeps its form and is counted in `keeper`. A
    /// paragraph inside a block, or one of several the range spans, that saving rewritten would
    /// lose content of stays unchanged and is counted in `keeper`, as does a single paragraph
    /// whose fields saving rewritten would flatten.
    fn apply_run_format_through(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        story: &TextRef,
        range: &StoryRange,
        delta: RunDelta<'_>,
        keeper: &mut Keeper<'_>,
    ) -> OpResult<Vec<String>> {
        self.prepare_table_styles(delta, &range.story);
        let diffs = story.diff(txn, YChange::identity);
        let paragraphs: Vec<_> = story_paragraphs(&diffs, txn)
            .into_iter()
            .filter(|paragraph| paragraph.end > range.start && paragraph.start < range.end)
            .collect();
        let font_merge = delta.font_merge();
        let chunks = story_chunks(diffs, txn, range.start..range.end, font_merge.is_some());
        let mut formatted = Vec::new();
        let locked = keeper.around;
        let children = block_children_in(&chunks, txn, locked);
        keeper.refuse_locked(txn, &children)?;
        if locked {
            for paragraph in &paragraphs {
                let (from, to) = (
                    paragraph.start.max(range.start),
                    paragraph.end.min(range.end),
                );
                let attrs =
                    paragraph_delta(delta, &range.story, paragraph.style.as_deref(), || {
                        clearing_attrs_in(&chunks, from, to)
                    })?;
                if changes_text_in(&chunks, from, to, &attrs, font_merge) {
                    keeper.keep(KeptReason::Locked);
                }
            }
        } else if paragraphs.len() > 1 {
            for paragraph in paragraphs {
                let (from, to) = (
                    paragraph.start.max(range.start),
                    paragraph.end.min(range.end),
                );
                let attrs =
                    paragraph_delta(delta, &range.story, paragraph.style.as_deref(), || {
                        clearing_attrs_in(&chunks, from, to)
                    })?;
                if attrs.is_empty()
                    || (matches!(delta, RunDelta::Clear(_))
                        && !changes_units_in(&chunks, from, to, &attrs, false, None))
                {
                    continue;
                }
                if changes_text_in(&chunks, from, to, &attrs, font_merge)
                    && let Some(reason) = paragraph
                        .key
                        .as_deref()
                        .and_then(|key| keeper.rewrite_loss(key))
                {
                    keeper.keep(reason);
                    continue;
                }
                for (at, len) in free_spans_in(&chunks, from, to, false) {
                    formatted.push((at, len, attrs.clone()));
                }
            }
        } else {
            let paragraph = paragraphs.first();
            let attrs = paragraph_delta(
                delta,
                &range.story,
                paragraph.and_then(|paragraph| paragraph.style.as_deref()),
                || clearing_attrs_in(&chunks, range.start, range.end),
            )?;
            let unchanged = matches!(delta, RunDelta::Clear(_))
                && !changes_units_in(&chunks, range.start, range.end, &attrs, false, None);
            if let Some(key) = paragraph.and_then(|paragraph| paragraph.key.as_deref())
                && changes_text_in(&chunks, range.start, range.end, &attrs, font_merge)
                && keeper.rewrite_loss(key) == Some(KeptReason::Field)
            {
                keeper.keep(KeptReason::Field);
            } else if !unchanged {
                for (at, len) in free_spans_in(&chunks, range.start, range.end, false) {
                    formatted.push((at, len, attrs.clone()));
                }
            }
        }
        let mut revision_ids = self.apply_run_formats(
            txn,
            ctx,
            story,
            &range.story,
            formatted,
            (&chunks, font_merge),
        )?;
        for child in &children {
            revision_ids.extend(self.format_story_paragraphs(txn, ctx, child, delta, keeper)?);
        }
        revision_ids.dedup();
        Ok(revision_ids)
    }

    /// Formats or clears every paragraph of a cell or content-control story and of the blocks
    /// nested in it, keeping unchanged each one that is locked or that saving rewritten would lose
    /// content of.
    fn format_story_paragraphs(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        (child, locked): &(String, bool),
        delta: RunDelta<'_>,
        keeper: &mut Keeper<'_>,
    ) -> OpResult<Vec<String>> {
        let Some(text) = crate::story_text(txn, child) else {
            return Ok(Vec::new());
        };
        self.prepare_table_styles(delta, child);
        let mut revision_ids = Vec::new();
        let font_merge = delta.font_merge();
        let diffs = text.diff(txn, YChange::identity);
        let paragraphs = story_paragraphs(&diffs, txn);
        let chunks = story_chunks(diffs, txn, 0..text.len(txn), font_merge.is_some());
        let mut formatted = Vec::new();
        for StoryParagraph {
            start,
            end,
            key,
            style,
        } in paragraphs
        {
            let attrs = paragraph_delta(delta, child, style.as_deref(), || {
                clearing_attrs_in(&chunks, start, end)
            })?;
            if attrs.is_empty() || !changes_text_in(&chunks, start, end, &attrs, font_merge) {
                continue;
            }
            if *locked {
                keeper.keep(KeptReason::Locked);
                continue;
            }
            if let Some(reason) = key.as_deref().and_then(|key| keeper.rewrite_loss(key)) {
                keeper.keep(reason);
                continue;
            }
            for (at, len) in free_spans_in(&chunks, start, end, true) {
                formatted.push((at, len, attrs.clone()));
            }
        }
        revision_ids.extend(self.apply_run_formats(
            txn,
            ctx,
            &text,
            child,
            formatted,
            (&chunks, font_merge),
        )?);
        for nested in block_children_in(&chunks, txn, *locked) {
            revision_ids.extend(self.format_story_paragraphs(txn, ctx, &nested, delta, keeper)?);
        }
        Ok(revision_ids)
    }

    /// Loads the table style context of `story` when it is a table cell, before a clear computes
    /// its runs.
    fn prepare_table_styles(&self, delta: RunDelta<'_>, story: &str) {
        if let RunDelta::Clear(Some(metadata)) = delta
            && let Some(index) = self.source_index()
        {
            metadata.prepare_patch_table_styles(story, &index);
        }
    }

    /// Applies each `(at, len, attrs)` of `spans`, in document order, in one walk of `story`: a
    /// format call of its own would seek from the start of the story for every span.
    fn apply_run_formats(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        story: &TextRef,
        story_id: &str,
        spans: Vec<(u32, u32, Attrs)>,
        (chunks, font_merge): (&[StoryChunk], Option<FontMerge<'_>>),
    ) -> OpResult<Vec<String>> {
        if spans.is_empty() {
            return Ok(Vec::new());
        }
        if ctx.is_suggesting() {
            let mut revision_ids = Vec::new();
            for (at, len, attrs) in spans {
                let span = StoryRange::new(story_id.to_owned(), at, at + len);
                revision_ids
                    .extend(self.suggest_run_format(txn, ctx, story, &span, &attrs, font_merge)?);
            }
            return Ok(revision_ids);
        }
        let mut deltas: Vec<Delta<In>> = Vec::with_capacity(spans.len() * 2);
        let mut cursor = 0;
        for (at, len, attrs) in spans {
            if font_merge.is_some() || matches!(attrs.get("language"), Some(Any::Map(_))) {
                for chunk in chunks_within(chunks, at, at + len) {
                    let start = chunk.start.max(at);
                    let end = chunk.end.min(at + len);
                    let mut patch = attrs.clone();
                    merge_chunk_format(
                        &mut patch,
                        |key| chunk.attrs.as_deref().and_then(|attrs| attrs.get(key)),
                        chunk.text,
                        font_merge,
                        chunk.font_text.as_deref().unwrap_or_default(),
                        (start - chunk.start, end - chunk.start),
                    );
                    push_format_retain(&mut deltas, &mut cursor, start, end, patch);
                }
            } else {
                push_format_retain(&mut deltas, &mut cursor, at, at + len, attrs);
            }
        }
        apply_format_retains(story, txn, deltas);
        Ok(Vec::new())
    }

    fn suggest_run_format(
        &self,
        txn: &mut TransactionMut<'_>,
        ctx: &EditCtx,
        story: &TextRef,
        range: &StoryRange,
        delta: &Attrs,
        font_merge: Option<FontMerge<'_>>,
    ) -> OpResult<Vec<String>> {
        let chunks = crate::ops::snapshot_range(story, txn, range.start, range.end);
        if holds_suggestion_container(&chunks, txn) {
            return Err(OpError::SuggestedFormattingOverContainer);
        }
        let mut revision_ids = Vec::new();
        let mut new_id = None;
        let mut deltas = Vec::new();
        let mut cursor = 0;
        for chunk in chunks {
            let start = chunk.start.max(range.start);
            let end = chunk.end().min(range.end);
            if start >= end
                || matches!(chunk.kind, crate::ops::ChunkKind::Pilcrow(_))
                || matches!(&chunk.kind, crate::ops::ChunkKind::Embed(Some(map))
                    if crate::map_string(map, txn, crate::KIND_KEY).as_deref() == Some("field")
                        && crate::map_string(map, txn, "modelKind").as_deref() == Some("commentReference"))
            {
                continue;
            }
            let mut patch = delta.clone();
            let text = match &chunk.kind {
                crate::ops::ChunkKind::Text(text) => text.as_str(),
                _ => "",
            };
            merge_chunk_format(
                &mut patch,
                |key| chunk.attrs.get(key),
                true,
                font_merge,
                text,
                (start - chunk.start, end - chunk.start),
            );
            let mut current = chunk.attrs.clone();
            for (key, value) in &patch {
                if *value == Any::Null {
                    current.remove(key.as_ref());
                } else {
                    current.insert(key.to_string(), value.clone());
                }
            }
            if current == chunk.attrs {
                continue;
            }
            let mut changes = match chunk.attrs.get(RPR_CHANGE) {
                Some(Any::Array(changes)) => changes.to_vec(),
                _ => Vec::new(),
            };
            if changes.is_empty() {
                let id = new_id.get_or_insert_with(|| self.next_id(txn));
                let previous: HashMap<_, _> = chunk
                    .attrs
                    .iter()
                    .filter(|(key, _)| !matches!(key.as_str(), INS | DEL | HYPERLINK | RPR_CHANGE))
                    .map(|(key, value)| (key.clone(), value.clone()))
                    .collect();
                changes.push(Any::Map(Arc::new(HashMap::from([
                    ("type".to_owned(), Any::from("runPropertyChange")),
                    (
                        "info".to_owned(),
                        crate::revision_value(id, &ctx.revision_author()),
                    ),
                    (
                        "previousFormatting".to_owned(),
                        crate::seed::mark_run_formatting(previous.iter()).unwrap_or(Any::Null),
                    ),
                    (
                        "previousAttributes".to_owned(),
                        Any::Map(Arc::new(previous)),
                    ),
                ]))));
            }
            for change in &mut changes {
                if let Some((id, ..)) = crate::queries::revision_parts(change)
                    && !revision_ids.contains(&id)
                {
                    revision_ids.push(id);
                }
                if let Any::Map(values) = change {
                    let mut values = values.as_ref().clone();
                    values.insert(
                        "currentFormatting".to_owned(),
                        crate::seed::mark_run_formatting(current.iter()).unwrap_or(Any::Null),
                    );
                    *change = Any::Map(Arc::new(values));
                }
            }
            patch.insert(Arc::from(RPR_CHANGE), Any::Array(Arc::from(changes)));
            push_format_retain(&mut deltas, &mut cursor, start, end, patch);
        }
        apply_format_retains(story, txn, deltas);
        Ok(revision_ids)
    }
}

pub(crate) fn previous_run_properties(attrs: &BTreeMap<String, Any>, change: &Any) -> Attrs {
    let mut patch: Attrs = attrs
        .keys()
        .filter(|key| {
            !PROTECTED_ATTRS.contains(&key.as_str()) && !STRUCTURAL_ATTRS.contains(&key.as_str())
        })
        .map(|key| (Arc::from(key.as_str()), Any::Null))
        .collect();
    if let Any::Map(change) = change {
        let previous = match change.get("previousAttributes") {
            Some(Any::Map(previous)) => previous
                .iter()
                .map(|(key, value)| (key.clone(), value.clone()))
                .collect(),
            _ => change
                .get("previousFormatting")
                .map(crate::seed::mark_run_attrs)
                .unwrap_or_default(),
        };
        for (key, value) in previous {
            if !PROTECTED_ATTRS.contains(&key.as_str()) && !STRUCTURAL_ATTRS.contains(&key.as_str())
            {
                patch.insert(Arc::from(key), value);
            }
        }
    }
    patch
}

pub(crate) fn range_len(range: &StoryRange) -> OpResult<u32> {
    range
        .end
        .checked_sub(range.start)
        .ok_or(OpError::InvalidRange {
            start: range.start,
            end: range.end,
        })
}

#[cfg(test)]
#[path = "format_tests.rs"]
mod tests;
