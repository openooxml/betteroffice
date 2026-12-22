//! Document and table styles for text in unseeded cells.

use std::collections::BTreeMap;
use std::sync::Arc;

use serde_json::{Map, Value};
use yrs::Any;
use yrs::types::Attrs;

use super::{any_json, any_str};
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

/// These table-style attributes show in a cell added to an opened table only when the run
/// carries them; a save resets on/off and underline, or the copied fill may not suit text colour.
const CARRIED_ONLY_RUN_ATTRS: &[&str] = &[
    "bold",
    "italic",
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
        let numbered = crate::list_definitions::resolve_list_identity(&live).is_some();
        let resolved = |key: &str| {
            if cell.carried_wins()
                && (live.get(key).is_some_and(present)
                    || written_keys.iter().any(|written| written == key))
            {
                return false;
            }
            (crate::seed::style_resolved_keys().any(|resolved| resolved == key)
                && !(numbered && LIST_INDENTS.contains(&key)))
                || matches!(key, "pStyle" | "styleId")
        };
        let mut values = live.clone();
        values.retain(|key, _| !resolved(key.as_str()));
        values.extend(seeded.into_iter().filter(|(key, _)| resolved(key.as_str())));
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

    /// The attributes reopening the export seeds for a run inserted with `attributes`: its
    /// formatting as seeded, the rest as it is live.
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
        let mut seeded = cell.style.run_attrs(self.style.as_deref(), written).ok()?;
        if cell.carried_wins() {
            seeded.retain(|(key, _)| {
                !carried(key.as_str())
                    && (!cell.opened
                        || !CARRIED_ONLY_RUN_ATTRS.contains(&key.as_str())
                        || inherited.contains_key(key.as_str()))
            });
        }
        let mut result: Attrs = attributes
            .into_iter()
            .flatten()
            .filter(|(key, value)| {
                !EXPORTED_RUN_ATTRS.contains(&key.as_ref())
                    || (cell.carried_wins() && present(value))
            })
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
