//! Document and table styles for text in unseeded cells.

use std::collections::BTreeMap;
use std::sync::Arc;

use serde_json::{Map, Value};
use yrs::Any;
use yrs::types::Attrs;

use super::{any_json, any_map, any_str};
use crate::seed::CellTextStyle;

/// Run attributes an export reads into the run properties it writes.
const EXPORTED_RUN_ATTRS: &[&str] = &[
    "bold",
    "italic",
    "boldCs",
    "italicCs",
    "allCaps",
    "smallCaps",
    "emboss",
    "imprint",
    "textShadow",
    "textOutline",
    "hidden",
    "rtl",
    "strike",
    "underline",
    "textColor",
    "fontFamily",
    "subscript",
    "superscript",
    "fontSize",
    "characterSpacing",
    "emphasisMark",
    "textEffect",
    "runStyle",
    "highlight",
    "typography",
    "modernTextEffects",
    "language",
    "snapToGrid",
];

/// The paragraph values a new cell takes from the styles, next to the text size and font.
const SPACING_KEYS: [&str; 10] = [
    "spaceBefore",
    "spaceAfter",
    "spaceBeforeLines",
    "spaceAfterLines",
    "lineSpacing",
    "lineSpacingRule",
    "beforeAutospacing",
    "afterAutospacing",
    "spacingExplicit",
    "contextualSpacing",
];

const LIST_INDENTS: [&str; 3] = ["indentLeft", "indentFirstLine", "hangingIndent"];

fn present(value: &Any) -> bool {
    !matches!(value, Any::Null | Any::Undefined)
}

/// The style resolution of the cell story being lowered.
#[derive(Debug)]
pub(crate) struct CellText {
    pub(super) story: String,
    style: CellTextStyle,
    theme: docx_parse::Theme,
    table_styled: bool,
    opened: bool,
}

impl CellText {
    pub(super) fn new(
        style: CellTextStyle,
        theme: Option<&docx_parse::Theme>,
        table_styled: bool,
        opened: bool,
    ) -> Self {
        Self {
            story: String::new(),
            style,
            theme: theme.cloned().unwrap_or_default(),
            table_styled,
            opened,
        }
    }

    pub(super) fn enter(&mut self, story: String, cell: (Option<Value>, Option<Value>)) {
        self.story = story;
        self.style.set_cell(cell);
    }

    fn carried_wins(&self) -> bool {
        self.opened || !self.table_styled
    }
}

/// A cell paragraph with resolved text formatting.
pub(super) struct CellParagraph {
    live: BTreeMap<String, Any>,
    style: Option<String>,
    values: BTreeMap<String, Any>,
}

impl CellParagraph {
    /// `None` leaves the paragraph and its runs as the live attributes render them.
    pub(super) fn new(
        cell: &CellText,
        story_id: &str,
        live: BTreeMap<String, Any>,
    ) -> Option<Self> {
        let inherited = cell
            .style
            .exported_paragraph_inheritance(live.get("pStyle").and_then(any_str));
        let written = crate::projection::written_paragraph_formatting(story_id, &live, inherited)
            .ok()?
            .map(serde_json::to_value)
            .transpose()
            .ok()?
            .unwrap_or_else(|| Value::Object(Map::new()));
        let style = written
            .get("styleId")
            .and_then(Value::as_str)
            .map(str::to_owned);
        let written_keys: Vec<String> = written
            .as_object()
            .map(|values| values.keys().cloned().collect())
            .unwrap_or_default();
        let seeded = cell.style.paragraph_values(written).ok()?;
        let seeded_defaults = seeded.iter().find_map(|(key, value)| {
            (key.as_str() == "defaultTextFormatting").then(|| value.clone())
        });
        let numbered = crate::list_definitions::resolve_list_identity(&live).is_some();
        let resolved = |key: &str| {
            if cell.carried_wins() {
                return (SPACING_KEYS.contains(&key) || matches!(key, "pStyle" | "styleId"))
                    && !live.get(key).is_some_and(present)
                    && !written_keys.iter().any(|written| written == key);
            }
            (crate::seed::style_resolved_keys().any(|resolved| resolved == key)
                && !(numbered && LIST_INDENTS.contains(&key)))
                || matches!(key, "pStyle" | "styleId")
        };
        let mut values = live.clone();
        values.retain(|key, _| !resolved(key.as_str()));
        values.extend(seeded.into_iter().filter(|(key, _)| resolved(key.as_str())));
        if cell.carried_wins() {
            let live_defaults = live.get("defaultTextFormatting").and_then(any_map);
            if live_defaults.is_some() || !written_keys.iter().any(|key| key == "runProperties") {
                if let Some(seeded) = seeded_defaults.as_ref().and_then(any_map) {
                    let mut defaults = live_defaults.cloned().unwrap_or_default();
                    for key in ["fontSize", "fontFamily"] {
                        if !defaults.contains_key(key)
                            && let Some(value) = seeded.get(key)
                        {
                            defaults.insert(key.to_owned(), value.clone());
                        }
                    }
                    if !defaults.is_empty() {
                        values.insert(
                            "defaultTextFormatting".to_owned(),
                            Any::Map(Arc::new(defaults)),
                        );
                    }
                }
            }
        }
        Some(Self {
            live,
            style,
            values,
        })
    }

    /// The paragraph's pilcrow properties as reopening the export seeds them.
    pub(super) fn into_values(self) -> BTreeMap<String, Any> {
        self.values
    }

    /// Seeded run attributes, or in a new cell the live ones plus the seeded size and font. Kept
    /// out of `walk_story_chunks`, whose frame repeats for every nesting level.
    #[inline(never)]
    pub(super) fn run_attrs(&self, cell: &CellText, attributes: Option<&Attrs>) -> Option<Attrs> {
        if self.live.contains_key("_originalRunBoundaries") {
            return None;
        }
        let live: Map<String, Value> = attributes
            .into_iter()
            .flatten()
            .filter_map(|(key, value)| Some((key.to_string(), any_json(value)?)))
            .collect();
        let run_style = live
            .get("runStyle")
            .and_then(|style| style.get("styleId"))
            .and_then(Value::as_str);
        let mut inherited: Map<String, Value> = cell
            .style
            .exported_run_inheritance(self.live.get("pStyle").and_then(any_str), run_style)
            .into_iter()
            .collect();
        if run_style.is_some_and(|style| !style.is_empty())
            && live.get("underline").is_none_or(Value::is_null)
            && let Some(underline) = inherited
                .get_mut("underline")
                .and_then(Value::as_object_mut)
                .filter(|underline| underline.get("style") != Some(&Value::from("none")))
        {
            underline.remove("inheritedHyperlink");
        }
        let carried = |key: &str| {
            attributes
                .into_iter()
                .flatten()
                .any(|(name, value)| name.as_ref() == key && present(value))
        };
        let written =
            crate::projection::written_run_formatting(&self.live, &live, &inherited, &cell.theme)
                .ok()?
                .map(serde_json::to_value)
                .transpose()
                .ok()?
                .unwrap_or_else(|| Value::Object(Map::new()));
        let seeded = cell.style.run_attrs(self.style.as_deref(), written).ok()?;
        if cell.carried_wins() {
            let mut result: Attrs = attributes
                .into_iter()
                .flatten()
                .map(|(key, value)| (key.clone(), value.clone()))
                .collect();
            result.extend(
                seeded
                    .into_iter()
                    .filter(|(key, _)| {
                        ["fontSize", "fontFamily"].contains(&key.as_str()) && !carried(key.as_str())
                    })
                    .map(|(key, value)| (Arc::<str>::from(key), value)),
            );
            return Some(result);
        }
        let mut result: Attrs = attributes
            .into_iter()
            .flatten()
            .filter(|(key, _)| !EXPORTED_RUN_ATTRS.contains(&key.as_ref()))
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect();
        result.extend(
            seeded
                .into_iter()
                .map(|(key, value)| (Arc::<str>::from(key), value)),
        );
        Some(result)
    }
}
