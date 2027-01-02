//! Runs, fields, hyperlinks, and inline structures.
//!
//! Field instructions are parsed as inert metadata only. This module has no
//! resolver for DDE, INCLUDE*, OLE, macros, files, processes, or networks.
//! Drawing-owned children retain their source position as stable opaque atoms.

use serde::{Deserialize, Serialize};

use crate::formatting::{
    TextFill, TextFormatting, TextGlow, TextGradientStop, TextModernEffects, TextOutline,
    TextReflection, TextShadow, merge_text_formatting, parse_run_properties,
};
use crate::relationships::RelationshipMap;
use crate::styles::{DocDefaults, StyleMap, get_default_character_style};
use crate::theme::{Theme, get_theme_color, resolve_rfonts_theme_font, resolve_theme_font_ref};
use crate::xml::{ParseBudget, ParseError, XmlElement, XmlNode};

const MAX_FIELD_NESTING: usize = 32;
const MAX_HYPERLINK_CHILDREN: usize = 10_000;
const MAX_SIMPLE_FIELD_NESTING: usize = 32;
const MAX_FORM_LIST_ENTRIES: usize = 1_000;
const MAX_SDT_LIST_ITEMS: usize = 10_000;
const MAX_GRADIENT_STOPS: usize = 16;
const W14_ANGLE_UNITS_PER_DEGREE: f64 = 60_000.0;
const W14_PERCENT_SCALE: f64 = 100_000.0;

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct Run {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: RunType,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formatting: Option<TextFormatting>,
    #[serde(rename = "propertyChanges", skip_serializing_if = "Option::is_none")]
    pub property_changes: Option<Vec<RunPropertyChange>>,
    pub content: Vec<RunContent>,
    /// The `w:dir` and `w:bdo` elements around the run, outermost first.
    #[serde(
        rename = "directionScopes",
        default,
        skip_serializing_if = "Vec::is_empty"
    )]
    pub direction_scopes: Vec<DirectionScope>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum RunType {
    #[default]
    #[serde(rename = "run")]
    Run,
}

/// One `w:dir` or `w:bdo` element. Runs inside the same element share its `id`, an ordinal
/// unique within the paragraph.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct DirectionScope {
    pub kind: DirectionKind,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub val: Option<String>,
    pub id: u32,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub extra: Vec<crate::paragraph::RawAttribute>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub enum DirectionKind {
    Dir,
    Bdo,
}

impl DirectionKind {
    pub fn element(self) -> &'static str {
        match self {
            Self::Dir => "w:dir",
            Self::Bdo => "w:bdo",
        }
    }
}

pub(crate) fn direction_scope(element: &XmlElement, id: u32) -> Option<DirectionScope> {
    let kind = if element.matches_name("w", "dir") {
        DirectionKind::Dir
    } else if element.matches_name("w", "bdo") {
        DirectionKind::Bdo
    } else {
        return None;
    };
    Some(DirectionScope {
        kind,
        val: element.attribute(Some("w"), "val").map(str::to_owned),
        id,
        extra: element
            .attributes
            .iter()
            .filter(|(name, _)| !matches!(name.as_str(), "w:val" | "val"))
            .map(|(name, value)| crate::paragraph::RawAttribute {
                name: name.clone(),
                value: value.clone(),
            })
            .collect(),
    })
}

/// The characters in the `w:t`, `w:delText` and `w:instrText` descendants of `element`.
pub(crate) fn word_text_chars(element: &XmlElement) -> usize {
    element
        .child_elements()
        .map(|child| {
            if matches!(child.local_name(), "t" | "delText" | "instrText") {
                child.text_content().chars().count()
            } else {
                word_text_chars(child)
            }
        })
        .sum()
}

/// The bytes one child's copy of `scopes` costs: their values and attributes, and a fixed
/// amount per scope.
pub(crate) fn scope_copy_bytes(scopes: &[DirectionScope]) -> usize {
    scopes
        .iter()
        .map(|scope| {
            scope.extra.iter().fold(
                64usize.saturating_add(scope.val.as_ref().map_or(0, String::len)),
                |sum, attribute| {
                    sum.saturating_add(attribute.name.len())
                        .saturating_add(attribute.value.len())
                },
            )
        })
        .fold(0usize, usize::saturating_add)
}

pub(crate) fn has_word_text(element: &XmlElement) -> bool {
    element.child_elements().any(|child| {
        matches!(child.local_name(), "t" | "delText" | "instrText") || has_word_text(child)
    })
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(tag = "type")]
pub enum RunContent {
    #[serde(rename = "text")]
    Text {
        text: String,
        #[serde(rename = "preserveSpace", skip_serializing_if = "Option::is_none")]
        preserve_space: Option<bool>,
    },
    #[serde(rename = "tab")]
    Tab,
    #[serde(rename = "break")]
    Break {
        #[serde(rename = "breakType", skip_serializing_if = "Option::is_none")]
        break_type: Option<String>,
        #[serde(skip_serializing_if = "Option::is_none")]
        clear: Option<String>,
    },
    #[serde(rename = "symbol")]
    Symbol { font: String, char: String },
    #[serde(rename = "footnoteRef")]
    FootnoteRef {
        id: f64,
        #[serde(rename = "customMarkFollows", skip_serializing_if = "Option::is_none")]
        custom_mark_follows: Option<bool>,
    },
    #[serde(rename = "endnoteRef")]
    EndnoteRef {
        id: f64,
        #[serde(rename = "customMarkFollows", skip_serializing_if = "Option::is_none")]
        custom_mark_follows: Option<bool>,
    },
    #[serde(rename = "footnoteRefMark")]
    FootnoteRefMark,
    #[serde(rename = "endnoteRefMark")]
    EndnoteRefMark,
    #[serde(rename = "separator")]
    Separator,
    #[serde(rename = "continuationSeparator")]
    ContinuationSeparator,
    #[serde(rename = "commentReference")]
    CommentReference {
        #[serde(skip_serializing_if = "Option::is_none")]
        id: Option<f64>,
    },
    #[serde(rename = "fieldChar")]
    FieldChar {
        #[serde(rename = "charType")]
        char_type: String,
        #[serde(rename = "fldLock", skip_serializing_if = "Option::is_none")]
        fld_lock: Option<bool>,
        #[serde(skip_serializing_if = "Option::is_none")]
        dirty: Option<bool>,
        #[serde(rename = "formData", skip_serializing_if = "Option::is_none")]
        form_data: Option<FieldFormData>,
        #[serde(skip)]
        raw_form_data_xml: Option<String>,
    },
    #[serde(rename = "instrText")]
    InstrText { text: String },
    #[serde(rename = "softHyphen")]
    SoftHyphen,
    #[serde(rename = "noBreakHyphen")]
    NoBreakHyphen,
    #[serde(rename = "drawing")]
    Drawing {
        image: Box<crate::image::Image>,
        #[serde(rename = "drawing", default, skip_serializing_if = "Option::is_none")]
        drawing_properties: Option<crate::image::DrawingProperties>,
    },
    #[serde(rename = "shape")]
    Shape {
        shape: Box<crate::shape::Shape>,
        #[serde(rename = "drawing", default, skip_serializing_if = "Option::is_none")]
        drawing_properties: Option<crate::image::DrawingProperties>,
    },
    #[serde(rename = "horizontalRule")]
    HorizontalRule {
        rule: Box<crate::vml::HorizontalRule>,
    },
    #[serde(rename = "chart")]
    Chart {
        chart: Box<crate::chart::Chart>,
        #[serde(rename = "drawing", default, skip_serializing_if = "Option::is_none")]
        drawing_properties: Option<crate::image::DrawingProperties>,
    },
    /// A drawing the parser does not model, replayed verbatim on save.
    #[serde(rename = "opaqueDrawing")]
    OpaqueDrawing {
        kind: String,
        xml: String,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        preview: Option<Box<crate::image::Image>>,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        previews: Vec<crate::image::Image>,
        #[serde(rename = "textBox", default, skip_serializing_if = "Option::is_none")]
        text_box: Option<Box<crate::shape::Shape>>,
        #[serde(rename = "drawing", default, skip_serializing_if = "Option::is_none")]
        drawing_properties: Option<crate::image::DrawingProperties>,
    },
}

impl RunContent {
    pub fn drawing_properties(&self) -> Option<&crate::image::DrawingProperties> {
        match self {
            Self::Drawing {
                drawing_properties, ..
            }
            | Self::Shape {
                drawing_properties, ..
            }
            | Self::Chart {
                drawing_properties, ..
            }
            | Self::OpaqueDrawing {
                drawing_properties, ..
            } => drawing_properties.as_ref(),
            _ => None,
        }
    }

    pub fn set_drawing_properties(&mut self, properties: Option<crate::image::DrawingProperties>) {
        match self {
            Self::Drawing {
                drawing_properties, ..
            }
            | Self::Shape {
                drawing_properties, ..
            }
            | Self::Chart {
                drawing_properties, ..
            }
            | Self::OpaqueDrawing {
                drawing_properties, ..
            } => *drawing_properties = properties,
            _ => {}
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct FieldFormData {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub enabled: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub help_text: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub status_text: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub entry_macro: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub exit_macro: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub calculate_on_exit: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub control_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub checked: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub default_checked: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub checkbox_size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_entries: Option<Vec<String>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub selected_index: Option<f64>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct RunPropertyChange {
    #[serde(rename = "type")]
    pub node_type: RunPropertyChangeType,
    pub info: PropertyChangeInfo,
    #[serde(rename = "previousFormatting", skip_serializing_if = "Option::is_none")]
    pub previous_formatting: Option<TextFormatting>,
    #[serde(rename = "currentFormatting", skip_serializing_if = "Option::is_none")]
    pub current_formatting: Option<TextFormatting>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum RunPropertyChangeType {
    #[serde(rename = "runPropertyChange")]
    RunPropertyChange,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct PropertyChangeInfo {
    pub id: f64,
    pub author: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub date: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rsid: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct RunProjection {
    pub run: Run,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub resolved_formatting: Option<TextFormatting>,
}

pub fn parse_run(
    element: &XmlElement,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
) -> RunProjection {
    let r_pr = element.child("w", "rPr");
    let formatting = parse_inline_run_properties(r_pr, theme);
    let property_changes = parse_run_property_changes(r_pr, theme, formatting.as_ref());
    let run = Run {
        node_type: RunType::Run,
        formatting,
        property_changes,
        content: parse_run_contents(element),
        direction_scopes: Vec::new(),
    };
    let mut resolved_formatting = resolve_run_formatting(&run, styles, doc_defaults);
    if theme.is_some()
        && let Some(fonts) = resolved_formatting
            .as_mut()
            .and_then(|formatting| formatting.font_family.as_mut())
    {
        for (explicit, reference) in [
            (&mut fonts.ascii, &fonts.ascii_theme),
            (&mut fonts.h_ansi, &fonts.h_ansi_theme),
            (&mut fonts.east_asia, &fonts.east_asia_theme),
            (&mut fonts.cs, &fonts.cs_theme),
        ] {
            if let Some(reference) = reference {
                if let Some(font) = resolve_rfonts_theme_font(theme, reference) {
                    *explicit = Some(font.to_owned());
                } else if explicit.as_deref().is_none_or(str::is_empty) {
                    *explicit = Some(resolve_theme_font_ref(theme, reference));
                }
            }
        }
    }
    RunProjection {
        run,
        resolved_formatting,
    }
}

fn parse_inline_run_properties(
    r_pr: Option<&XmlElement>,
    theme: Option<&Theme>,
) -> Option<TextFormatting> {
    let r_pr = r_pr?;
    let mut formatting = parse_run_properties(Some(r_pr), theme).unwrap_or_default();
    formatting.font_family =
        parse_run_properties(Some(r_pr), None).and_then(|properties| properties.font_family);
    formatting.modern_effects = parse_modern_text_effects(r_pr, theme);
    (formatting != TextFormatting::default() || r_pr.child("w", "shd").is_some())
        .then_some(formatting)
}

fn resolve_run_formatting(
    run: &Run,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
) -> Option<TextFormatting> {
    let mut resolved = doc_defaults.and_then(|defaults| defaults.r_pr.clone());
    if let Some(styles) = styles {
        resolved = merge_text_formatting(
            resolved.as_ref(),
            get_default_character_style(styles).and_then(|style| style.r_pr.as_ref()),
        );
        if let Some(style_id) = run
            .formatting
            .as_ref()
            .and_then(|formatting| formatting.style_id.as_deref())
        {
            resolved = merge_text_formatting(
                resolved.as_ref(),
                styles.get(style_id).and_then(|style| style.r_pr.as_ref()),
            );
        }
    }
    merge_text_formatting(resolved.as_ref(), run.formatting.as_ref())
}

fn parse_run_property_changes(
    r_pr: Option<&XmlElement>,
    theme: Option<&Theme>,
    current: Option<&TextFormatting>,
) -> Option<Vec<RunPropertyChange>> {
    let changes: Vec<_> = r_pr?
        .children_named("w", "rPrChange")
        .map(|change| {
            let previous = parse_inline_run_properties(change.child("w", "rPr"), theme);
            let current = current.cloned();
            RunPropertyChange {
                node_type: RunPropertyChangeType::RunPropertyChange,
                info: parse_property_change_info(change),
                previous_formatting: previous,
                current_formatting: current,
            }
        })
        .collect();
    (!changes.is_empty()).then_some(changes)
}

fn parse_property_change_info(element: &XmlElement) -> PropertyChangeInfo {
    let id = element
        .parse_numeric_attribute(Some("w"), "id", 1.0)
        .filter(|value| {
            value.is_finite() && value.fract() == 0.0 && *value >= crate::MIN_TRACKED_CHANGE_ID
        })
        .unwrap_or(0.0);
    let author = trimmed_nonempty(element.attribute(Some("w"), "author"))
        .unwrap_or_else(|| "Unknown".to_owned());
    PropertyChangeInfo {
        id,
        author,
        date: trimmed_nonempty(element.attribute(Some("w"), "date")),
        rsid: trimmed_nonempty(element.attribute(Some("w"), "rsid")),
    }
}

fn parse_run_contents(element: &XmlElement) -> Vec<RunContent> {
    let mut output = Vec::new();
    for child in element.child_elements() {
        match child.local_name() {
            "t" => output.push(RunContent::Text {
                text: run_text_node_content(child),
                preserve_space: (child.attribute(Some("xml"), "space") == Some("preserve"))
                    .then_some(true),
            }),
            "tab" => output.push(RunContent::Tab),
            "br" => output.push(parse_break(child)),
            "sym" => output.push(RunContent::Symbol {
                font: child
                    .attribute(Some("w"), "font")
                    .unwrap_or_default()
                    .to_owned(),
                char: child
                    .attribute(Some("w"), "char")
                    .unwrap_or_default()
                    .to_owned(),
            }),
            "footnoteReference" | "endnoteReference" => {
                if let Some(reference) =
                    parse_note_reference(child, child.local_name() == "endnoteReference")
                {
                    output.push(reference);
                }
            }
            "fldChar" => output.push(parse_field_char(child)),
            "instrText" => output.push(RunContent::InstrText {
                text: text_node_content(child),
            }),
            "commentReference" => output.push(RunContent::CommentReference {
                id: child.parse_numeric_attribute(Some("w"), "id", 1.0),
            }),
            "softHyphen" => output.push(RunContent::SoftHyphen),
            "noBreakHyphen" => output.push(RunContent::NoBreakHyphen),
            "drawing" | "pict" | "object" => output.push(RunContent::OpaqueDrawing {
                kind: child.local_name().to_owned(),
                xml: child.to_raw_inline_xml(),
                preview: None,
                previews: Vec::new(),
                text_box: None,
                drawing_properties: None,
            }),
            "AlternateContent" if contains_drawing_owned_content(child) => {
                output.push(RunContent::OpaqueDrawing {
                    kind: "alternateContent".to_owned(),
                    xml: child.to_raw_inline_xml(),
                    preview: None,
                    previews: Vec::new(),
                    text_box: None,
                    drawing_properties: None,
                });
            }
            "cr" => output.push(RunContent::Break {
                break_type: Some("textWrapping".to_owned()),
                clear: None,
            }),
            "footnoteRef" => output.push(RunContent::FootnoteRefMark),
            "endnoteRef" => output.push(RunContent::EndnoteRefMark),
            "separator" => output.push(RunContent::Separator),
            "continuationSeparator" => output.push(RunContent::ContinuationSeparator),
            _ => {}
        }
    }
    output
}

fn parse_break(element: &XmlElement) -> RunContent {
    let break_type = element
        .attribute(Some("w"), "type")
        .filter(|value| matches!(*value, "page" | "column" | "textWrapping"))
        .map(str::to_owned);
    let clear = element
        .attribute(Some("w"), "clear")
        .filter(|value| matches!(*value, "none" | "left" | "right" | "all"))
        .map(str::to_owned);
    RunContent::Break { break_type, clear }
}

fn parse_note_reference(element: &XmlElement, endnote: bool) -> Option<RunContent> {
    let id = element.parse_numeric_attribute(Some("w"), "id", 1.0)?;
    let custom_mark_follows = element
        .attribute(Some("w"), "customMarkFollows")
        .filter(|raw| !matches_ci(raw, &["0", "false", "off"]))
        .map(|_| true);
    Some(if endnote {
        RunContent::EndnoteRef {
            id,
            custom_mark_follows,
        }
    } else {
        RunContent::FootnoteRef {
            id,
            custom_mark_follows,
        }
    })
}

fn parse_field_char(element: &XmlElement) -> RunContent {
    let char_type = match element.attribute(Some("w"), "fldCharType") {
        Some("separate") => "separate",
        Some("end") => "end",
        _ => "begin",
    }
    .to_owned();
    RunContent::FieldChar {
        char_type,
        fld_lock: (element.parse_boolean_attribute(Some("w"), "fldLock") == Some(true))
            .then_some(true),
        dirty: (element.parse_boolean_attribute(Some("w"), "dirty") == Some(true)).then_some(true),
        form_data: parse_field_form_data(element),
        raw_form_data_xml: element
            .child_elements()
            .find(|child| child.name == "w:ffData")
            .map(XmlElement::to_raw_inline_xml),
    }
}

fn parse_field_form_data(element: &XmlElement) -> Option<FieldFormData> {
    let data = element.child("w", "ffData")?;
    let mut value = FieldFormData::default();
    value.name = child_value(data, "name").map(|value| truncate_chars(value, 255));
    value.help_text = child_value(data, "helpText").map(|value| truncate_chars(value, 255));
    value.status_text = child_value(data, "statusText").map(|value| truncate_chars(value, 255));
    value.entry_macro = child_value(data, "entryMacro").map(|value| truncate_chars(value, 255));
    value.exit_macro = child_value(data, "exitMacro").map(|value| truncate_chars(value, 255));
    value.enabled = data
        .child("w", "enabled")
        .map(|child| child.parse_boolean("w"));
    value.calculate_on_exit = data
        .child("w", "calcOnExit")
        .map(|child| child.parse_boolean("w"));

    if let Some(text) = data.child("w", "textInput") {
        value.control_type = Some("text".to_owned());
        value.default_value =
            child_value(text, "default").map(|value| truncate_chars(value, 32_767));
        value.text_type = child_value(text, "type").map(|value| truncate_chars(value, 63));
        value.text_format = child_value(text, "format").map(|value| truncate_chars(value, 255));
    } else if let Some(checkbox) = data.child("w", "checkBox") {
        value.control_type = Some("checkbox".to_owned());
        value.checked = checkbox
            .child("w", "checked")
            .map(|child| child.parse_boolean("w"));
        value.default_checked = checkbox
            .child("w", "default")
            .map(|child| child.parse_boolean("w"));
        value.checkbox_size = child_value(checkbox, "size")
            .and_then(|raw| raw.trim().parse::<f64>().ok())
            .filter(|size| size.is_finite() && *size >= 0.0 && *size <= 3276.0);
    } else if let Some(list) = data.child("w", "ddList") {
        value.control_type = Some("dropDown".to_owned());
        let entries: Vec<_> = list
            .children_named("w", "listEntry")
            .take(MAX_FORM_LIST_ENTRIES)
            .map(|entry| truncate_chars(entry.attribute(Some("w"), "val").unwrap_or_default(), 255))
            .collect();
        value.list_entries = (!entries.is_empty()).then_some(entries);
        value.selected_index = child_value(list, "result")
            .and_then(|raw| raw.trim().parse::<f64>().ok())
            .filter(|index| {
                index.is_finite()
                    && index.fract() == 0.0
                    && *index >= 0.0
                    && *index < MAX_FORM_LIST_ENTRIES as f64
            });
    }

    (value != FieldFormData::default()).then_some(value)
}

fn child_value<'a>(parent: &'a XmlElement, local: &str) -> Option<&'a str> {
    parent.child("w", local)?.attribute(Some("w"), "val")
}

fn contains_drawing_owned_content(element: &XmlElement) -> bool {
    element.child_elements().any(|child| {
        matches!(child.local_name(), "drawing" | "pict" | "object")
            || contains_drawing_owned_content(child)
    })
}

fn text_node_content(element: &XmlElement) -> String {
    let mut output = String::new();
    append_text_node_content(element, &mut output);
    output
}

fn run_text_node_content(element: &XmlElement) -> String {
    let text = text_node_content(element);
    if !text.contains(['\r', '\n']) {
        return text;
    }
    let mut output = String::with_capacity(text.len());
    let mut characters = text.chars().peekable();
    while let Some(character) = characters.next() {
        if character == '\r' && characters.peek() == Some(&'\n') {
            characters.next();
        }
        output.push(if matches!(character, '\r' | '\n') {
            ' '
        } else {
            character
        });
    }
    output
}

fn append_text_node_content(element: &XmlElement, output: &mut String) {
    for child in &element.children {
        match child {
            XmlNode::Text(text) | XmlNode::CData(text) => output.push_str(text),
            XmlNode::Element(child) => append_text_node_content(child, output),
        }
    }
}

fn parse_modern_text_effects(
    r_pr: &XmlElement,
    theme: Option<&Theme>,
) -> Option<TextModernEffects> {
    let mut effects = TextModernEffects::default();
    if let Some(glow) = r_pr.child("w14", "glow") {
        effects.glow = Some(TextGlow {
            color: parse_w14_color(glow, theme),
            radius: numeric(glow, "rad").map(emu_to_pixels),
        });
    }
    if let Some(shadow) = r_pr.child("w14", "shadow") {
        effects.shadow = Some(TextShadow {
            color: parse_w14_color(shadow, theme),
            blur_radius: numeric(shadow, "blurRad").map(emu_to_pixels),
            distance: numeric(shadow, "dist").map(emu_to_pixels),
            direction: numeric(shadow, "dir").map(|value| value / W14_ANGLE_UNITS_PER_DEGREE),
        });
    }
    if let Some(reflection) = r_pr.child("w14", "reflection") {
        effects.reflection = Some(TextReflection {
            blur_radius: numeric(reflection, "blurRad").map(emu_to_pixels),
            start_opacity: numeric(reflection, "stA")
                .map(|value| (value / W14_PERCENT_SCALE).clamp(0.0, 1.0)),
            end_opacity: numeric(reflection, "endA")
                .map(|value| (value / W14_PERCENT_SCALE).clamp(0.0, 1.0)),
            distance: numeric(reflection, "dist").map(emu_to_pixels),
            direction: numeric(reflection, "dir").map(|value| value / W14_ANGLE_UNITS_PER_DEGREE),
        });
    }
    effects.text_fill = r_pr
        .child("w14", "textFill")
        .and_then(|fill| parse_w14_fill(fill, theme));
    if let Some(outline) = r_pr.child("w14", "textOutline") {
        let fill = parse_w14_fill(outline, theme);
        let dash = outline
            .child_by_local_name("prstDash")
            .and_then(|dash| dash.attribute(Some("w14"), "val"))
            .map(|value| truncate_chars(value, 32));
        effects.text_outline = Some(TextOutline {
            color: fill
                .as_ref()
                .filter(|fill| fill.kind.as_deref() == Some("solid"))
                .and_then(|fill| fill.color.clone()),
            width: numeric(outline, "w").map(emu_to_pixels),
            dash,
            no_fill: fill
                .as_ref()
                .filter(|fill| fill.kind.as_deref() == Some("none"))
                .map(|_| true),
        });
    }
    (effects != TextModernEffects::default()).then_some(effects)
}

fn parse_w14_fill(element: &XmlElement, theme: Option<&Theme>) -> Option<TextFill> {
    if element.child_by_local_name("noFill").is_some() {
        return Some(TextFill {
            kind: Some("none".to_owned()),
            ..TextFill::default()
        });
    }
    if let Some(solid) = element.child_by_local_name("solidFill") {
        return Some(TextFill {
            kind: Some("solid".to_owned()),
            color: parse_w14_color(solid, theme),
            ..TextFill::default()
        });
    }
    let gradient = element.child_by_local_name("gradFill")?;
    let stops: Vec<_> = gradient
        .child_by_local_name("gsLst")
        .into_iter()
        .flat_map(XmlElement::child_elements)
        .filter(|stop| stop.local_name() == "gs")
        .take(MAX_GRADIENT_STOPS)
        .map(|stop| TextGradientStop {
            position: numeric(stop, "pos").map(|value| (value / W14_PERCENT_SCALE).clamp(0.0, 1.0)),
            color: parse_w14_color(stop, theme),
        })
        .collect();
    let angle = gradient
        .child_by_local_name("lin")
        .and_then(|line| numeric(line, "ang"))
        .map(|value| value / W14_ANGLE_UNITS_PER_DEGREE);
    Some(TextFill {
        kind: Some("gradient".to_owned()),
        color: None,
        angle,
        stops: (!stops.is_empty()).then_some(stops),
    })
}

fn parse_w14_color(element: &XmlElement, theme: Option<&Theme>) -> Option<String> {
    for child in element.child_elements() {
        let Some(value) = child.attribute(Some("w14"), "val") else {
            continue;
        };
        match child.local_name() {
            "srgbClr" if value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit()) => {
                return Some(format!("#{}", value.to_ascii_lowercase()));
            }
            "schemeClr" => {
                let slot = match value {
                    "tx1" => "dk1",
                    "tx2" => "dk2",
                    "bg1" => "lt1",
                    "bg2" => "lt2",
                    "accent1" | "accent2" | "accent3" | "accent4" | "accent5" | "accent6"
                    | "dk1" | "dk2" | "lt1" | "lt2" | "hlink" | "folHlink" => value,
                    _ => continue,
                };
                return Some(format!("#{}", get_theme_color(theme, slot)));
            }
            _ => {}
        }
    }
    None
}

fn numeric(element: &XmlElement, name: &str) -> Option<f64> {
    element.parse_numeric_attribute(Some("w14"), name, 1.0)
}

fn emu_to_pixels(value: f64) -> f64 {
    (value * 96.0 / 914_400.0).round()
}

fn truncate_chars(value: &str, limit: usize) -> String {
    value.chars().take(limit).collect()
}

fn trimmed_nonempty(value: Option<&str>) -> Option<String> {
    let value = value?.trim();
    (!value.is_empty()).then(|| value.to_owned())
}

fn matches_ci(value: &str, candidates: &[&str]) -> bool {
    candidates
        .iter()
        .any(|candidate| value.eq_ignore_ascii_case(candidate))
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct FieldSwitch {
    #[serde(rename = "switch")]
    pub switch_name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ParsedFieldInstruction {
    #[serde(rename = "type")]
    pub field_type: String,
    pub raw: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub argument: Option<String>,
    pub switches: Vec<FieldSwitch>,
}

const KNOWN_FIELD_TYPES: &[&str] = &[
    "PAGE",
    "NUMPAGES",
    "NUMWORDS",
    "NUMCHARS",
    "DATE",
    "TIME",
    "CREATEDATE",
    "SAVEDATE",
    "PRINTDATE",
    "EDITTIME",
    "AUTHOR",
    "TITLE",
    "SUBJECT",
    "KEYWORDS",
    "COMMENTS",
    "FILENAME",
    "FILESIZE",
    "TEMPLATE",
    "REVNUM",
    "DOCPROPERTY",
    "DOCVARIABLE",
    "REF",
    "PAGEREF",
    "NOTEREF",
    "HYPERLINK",
    "TOC",
    "TOA",
    "INDEX",
    "SEQ",
    "STYLEREF",
    "AUTONUM",
    "AUTONUMLGL",
    "AUTONUMOUT",
    "SECTION",
    "SECTIONPAGES",
    "USERADDRESS",
    "USERNAME",
    "USERINITIALS",
    "FORMTEXT",
    "FORMCHECKBOX",
    "FORMDROPDOWN",
    "CITATION",
    "BIBLIOGRAPHY",
    "IF",
    "MERGEFIELD",
    "NEXT",
    "NEXTIF",
    "ASK",
    "SET",
    "QUOTE",
    "INCLUDETEXT",
    "INCLUDEPICTURE",
    "SYMBOL",
    "ADVANCE",
];

pub fn parse_field_type(instruction: &str) -> String {
    let mut input = instruction.trim_start();
    if input.is_empty() {
        return "UNKNOWN".to_owned();
    }
    if let Some(rest) = input.strip_prefix('\\') {
        input = rest;
    }
    let mut end = 0usize;
    for (index, character) in input.char_indices() {
        let valid = if index == 0 {
            character.is_ascii_alphabetic()
        } else {
            character.is_ascii_alphanumeric()
        };
        if !valid {
            break;
        }
        end = index + character.len_utf8();
    }
    if end == 0 {
        return "UNKNOWN".to_owned();
    }
    let field_type = input[..end].to_ascii_uppercase();
    KNOWN_FIELD_TYPES
        .contains(&field_type.as_str())
        .then_some(field_type)
        .unwrap_or_else(|| "UNKNOWN".to_owned())
}

/// Whether a field code is a formula, such as `=SUM(ABOVE)`.
pub fn is_formula(instruction: &str) -> bool {
    instruction.trim_start().starts_with('=')
}

/// Parses field instructions with bounded linear scanning.
pub fn parse_field_instruction(instruction: &str) -> ParsedFieldInstruction {
    let field_type = parse_field_type(instruction);
    let trimmed = instruction.trim();
    let field_name_end = field_name_end(trimmed);
    let remaining = trimmed[field_name_end..].trim();
    let mut switches = Vec::new();
    let mut first_switch = None;
    let mut cursor = 0usize;
    while cursor < remaining.len() {
        let Some(relative) = remaining[cursor..].find('\\') else {
            break;
        };
        let start = cursor + relative;
        let after_slash = start + 1;
        let Some(character) = remaining[after_slash..].chars().next() else {
            break;
        };
        if !matches!(character, '*' | '@' | '#' | '!') && !character.is_ascii_alphabetic() {
            cursor = after_slash;
            continue;
        }
        first_switch.get_or_insert(start);
        let mut end = after_slash + character.len_utf8();
        end = consume_whitespace(remaining, end);
        let mut value = None;
        if remaining[end..].starts_with('"') {
            let quoted_start = end + 1;
            if let Some(closing) = remaining[quoted_start..].find('"') {
                let quoted_end = quoted_start + closing;
                if quoted_end > quoted_start {
                    value = Some(remaining[quoted_start..quoted_end].to_owned());
                }
                end = quoted_end + 1;
            } else {
                let token_end = consume_non_whitespace(remaining, end);
                if token_end > end {
                    value = Some(remaining[end..token_end].to_owned());
                }
                end = token_end;
            }
        } else {
            let token_end = consume_non_whitespace(remaining, end);
            if token_end > end {
                value = Some(remaining[end..token_end].to_owned());
            }
            end = token_end;
        }
        switches.push(FieldSwitch {
            switch_name: character.to_string(),
            value,
        });
        cursor = end.max(after_slash);
    }

    let argument_source = &remaining[..first_switch.unwrap_or(remaining.len())];
    let argument_source = argument_source.trim();
    let argument = if argument_source.starts_with('"')
        && argument_source.ends_with('"')
        && argument_source.len() >= 2
    {
        Some(argument_source[1..argument_source.len() - 1].to_owned())
    } else if argument_source.is_empty() {
        None
    } else {
        Some(argument_source.to_owned())
    };
    ParsedFieldInstruction {
        field_type,
        raw: instruction.to_owned(),
        argument,
        switches,
    }
}

fn field_name_end(value: &str) -> usize {
    let base = usize::from(value.starts_with('\\'));
    let mut cursor = base;
    let mut first = true;
    for (offset, character) in value[base..].char_indices() {
        let valid = if first {
            character.is_ascii_alphabetic()
        } else {
            character.is_ascii_alphanumeric()
        };
        if !valid {
            break;
        }
        first = false;
        cursor = base + offset + character.len_utf8();
    }
    if first { 0 } else { cursor }
}

fn consume_whitespace(value: &str, mut cursor: usize) -> usize {
    while let Some(character) = value[cursor..].chars().next() {
        if !character.is_whitespace() {
            break;
        }
        cursor += character.len_utf8();
    }
    cursor
}

fn consume_non_whitespace(value: &str, mut cursor: usize) -> usize {
    while let Some(character) = value[cursor..].chars().next() {
        if character.is_whitespace() {
            break;
        }
        cursor += character.len_utf8();
    }
    cursor
}

/// An inline element the model does not type, kept as authored markup and
/// replayed verbatim on save; dropping markup the parser never read is a loss.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct RawInlineXml {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: RawInlineXmlType,
    pub xml: String,
    /// The occurrence of the first `w:p` inside `xml` in its part, when the
    /// parse records source ordinals.
    #[serde(rename = "sourceOrdinal", skip_serializing_if = "Option::is_none")]
    pub source_ordinal: Option<u32>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum RawInlineXmlType {
    #[default]
    #[serde(rename = "rawXml")]
    RawXml,
}

/// Prefixes the typed model owns; an element under any other prefix is
/// foreign markup that survives as a raw inline node.
const MODELLED_PREFIXES: [&str; 26] = [
    "w", "r", "m", "mc", "o", "v", "a", "pic", "wp", "wp14", "w10", "w14", "w15", "w16", "w16cex",
    "w16cid", "w16du", "w16sdtdh", "w16sdtfl", "w16se", "wne", "wpc", "wpg", "wpi", "wps", "xml",
];

/// [`raw_foreign_inline`] carrying the source ordinal of its first paragraph
/// when the parse records them.
pub(crate) fn raw_foreign_node(
    element: &crate::xml::XmlElement,
    budget: &crate::xml::ParseBudget<'_>,
) -> Option<RawInlineXml> {
    let InlineNode::RawXml(mut raw) = raw_foreign_inline(element)? else {
        return None;
    };
    if budget.records_source_ordinals() {
        raw.source_ordinal = element.first_paragraph_ordinal();
    }
    Some(*raw)
}

/// A `w:` inline element no walker models, kept as raw XML. One holding text is recorded for
/// the parse warnings when the model `kept` it.
pub(crate) fn unmodeled_word_node(
    element: &crate::xml::XmlElement,
    budget: &mut crate::xml::ParseBudget<'_>,
    kept: bool,
) -> Option<RawInlineXml> {
    if element.namespace_prefix() != Some("w") {
        return None;
    }
    if kept && has_word_text(element) {
        budget.record_unmodeled_inline(&element.name, word_text_chars(element));
    }
    Some(raw_inline_xml(element, budget))
}

fn raw_inline_xml(element: &XmlElement, budget: &ParseBudget<'_>) -> RawInlineXml {
    RawInlineXml {
        node_type: RawInlineXmlType::RawXml,
        xml: element.to_raw_inline_xml(),
        source_ordinal: element
            .first_paragraph_ordinal()
            .filter(|_| budget.records_source_ordinals()),
    }
}

pub(crate) fn raw_text_inline(
    element: &XmlElement,
    budget: &ParseBudget<'_>,
    in_header_footer: bool,
) -> Option<RawInlineXml> {
    let content = |node: &XmlNode| match node {
        XmlNode::Element(_) => true,
        XmlNode::Text(text) | XmlNode::CData(text) => !text.trim().is_empty(),
    };
    if element.name == "mc:AlternateContent" {
        return (element.children.iter().any(content) && !contains_drawing_owned_content(element))
            .then(|| raw_inline_xml(element, budget));
    }
    if element.name != "w:r" {
        return None;
    }
    let mut keep = false;
    for node in element.children.iter().filter(|node| content(node)) {
        let XmlNode::Element(child) = node else {
            return None;
        };
        match child.name.as_str() {
            "w:rPr" | "w:lastRenderedPageBreak" => {}
            "w:ptab" if in_header_footer => keep = true,
            "w:ruby" | "mc:AlternateContent" if !contains_drawing_owned_content(child) => {
                keep |= child.children.iter().any(content);
            }
            _ => return None,
        }
    }
    keep.then(|| raw_inline_xml(element, budget))
}

/// Whether `element` is foreign markup the model keeps as raw XML, read from its name alone.
pub(crate) fn is_foreign(element: &crate::xml::XmlElement) -> bool {
    is_foreign_name(&element.name)
}

/// As [`is_foreign`], of an element's name.
pub fn is_foreign_name(name: &str) -> bool {
    let prefix = match name.split_once(':') {
        Some((prefix, _)) => prefix,
        None => "",
    };
    !MODELLED_PREFIXES.contains(&prefix)
}

pub(crate) fn raw_foreign_inline(element: &crate::xml::XmlElement) -> Option<InlineNode> {
    if !is_foreign(element) {
        return None;
    }
    Some(InlineNode::RawXml(Box::new(RawInlineXml {
        node_type: RawInlineXmlType::RawXml,
        xml: element.to_raw_inline_xml(),
        source_ordinal: None,
    })))
}

/// The source of a run holding one or more fields one after another, each beginning and ending
/// inside it, beside only text, tabs, plain breaks and properties; its rendered page breaks are
/// left out.
pub(crate) fn field_run_source(element: &XmlElement) -> Option<String> {
    if element.name != "w:r" {
        return None;
    }
    let mut open = false;
    let mut begins = 0usize;
    for child in element.child_elements() {
        match child.name.as_str() {
            "w:fldChar" if child.child_elements().next().is_none() => {
                let kind = child.attribute(Some("w"), "fldCharType")?;
                match (kind, open) {
                    ("begin", false) => {
                        open = true;
                        begins += 1;
                    }
                    ("separate", true) => {}
                    ("end", true) => open = false,
                    _ => return None,
                }
            }
            "w:rPr" if plain_run_properties(child) => {}
            "w:br" if child.attribute(Some("w"), "type").is_none() => {}
            "w:instrText"
            | "w:t"
            | "w:tab"
            | "w:cr"
            | "w:noBreakHyphen"
            | "w:softHyphen"
            | "w:lastRenderedPageBreak" => {}
            _ => return None,
        }
    }
    if open || begins == 0 {
        return None;
    }
    let mut run = element.clone();
    run.children.retain(|node| !rendered_page_break(node));
    Some(run.to_raw_inline_xml())
}

/// Keeps `source` on `field` with the digest of the field as parsed.
pub(crate) fn keep_field_run(field: &mut ComplexField, source: String) {
    field.source_run_digest = Some(field_run_digest(field));
    field.source_run_xml = Some(source);
}

/// The digest of the model values the writer writes `field` from: its instruction, properties,
/// flags, form field data, code and result. Empty properties count as none, a flag that is not
/// set counts as off, and every zero counts as the same zero. The writer writes a field as its
/// `source_run_xml` while this equals its `source_run_digest`.
pub fn field_run_digest(field: &ComplexField) -> String {
    use sha2::{Digest, Sha256};

    let formatting = field
        .formatting
        .as_ref()
        .filter(|formatting| **formatting != TextFormatting::default());
    let mut written = serde_json::to_value((
        &field.instruction,
        formatting,
        field.fld_lock == Some(true),
        field.dirty == Some(true),
        &field.raw_form_data_xml,
        &field.field_code,
        &field.structured_code,
        &field.field_result,
        &field.structured_result,
    ))
    .expect("field model");
    unsigned_zeros(&mut written);
    format!("{:x}", Sha256::digest(written.to_string()))
}

fn unsigned_zeros(value: &mut serde_json::Value) {
    use serde_json::Value;

    if value.as_f64() == Some(0.0) {
        *value = Value::from(0);
    }
    match value {
        Value::Array(items) => items.iter_mut().for_each(unsigned_zeros),
        Value::Object(object) => object.values_mut().for_each(unsigned_zeros),
        _ => {}
    }
}

fn plain_run_properties(properties: &XmlElement) -> bool {
    properties
        .child_elements()
        .all(|property| property.name.starts_with("w:") && property.name != "w:rPrChange")
}

fn rendered_page_break(node: &XmlNode) -> bool {
    matches!(node, XmlNode::Element(child) if child.name == "w:lastRenderedPageBreak")
}

/// The inline nodes as a message names them, by the `type` they have in JSON.
#[doc(hidden)]
#[derive(Clone, hyperfly_core::typed::Typed)]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum InlineNodeByType {
    Run(Run),
    Hyperlink(Box<Hyperlink>),
    BookmarkStart(BookmarkStart),
    BookmarkEnd(BookmarkEnd),
    SimpleField(Box<SimpleField>),
    ComplexField(Box<ComplexField>),
    InlineSdt(Box<InlineSdt>),
    MathEquation(MathEquation),
    RawXml(Box<RawInlineXml>),
    Insertion(Box<crate::paragraph::TrackedInline>),
    Deletion(Box<crate::paragraph::TrackedInline>),
    MoveFrom(Box<crate::paragraph::TrackedInline>),
    MoveTo(Box<crate::paragraph::TrackedInline>),
}

impl InlineNode {
    fn blank() -> Self {
        Self::BookmarkEnd(BookmarkEnd {
            node_type: BookmarkEndType::default(),
            id: 0.0,
            position: None,
        })
    }
}

impl From<InlineNodeByType> for InlineNode {
    fn from(node: InlineNodeByType) -> Self {
        use InlineNodeByType as By;
        let (mut change, name) = match node {
            By::Run(node) => return Self::Run(node),
            By::Hyperlink(node) => return Self::Hyperlink(node),
            By::BookmarkStart(node) => return Self::BookmarkStart(node),
            By::BookmarkEnd(node) => return Self::BookmarkEnd(node),
            By::SimpleField(node) => return Self::SimpleField(node),
            By::ComplexField(node) => return Self::ComplexField(node),
            By::InlineSdt(node) => return Self::InlineSdt(node),
            By::MathEquation(node) => return Self::Math(node),
            By::RawXml(node) => return Self::RawXml(node),
            By::Insertion(change) => (change, "insertion"),
            By::Deletion(change) => (change, "deletion"),
            By::MoveFrom(change) => (change, "moveFrom"),
            By::MoveTo(change) => (change, "moveTo"),
        };
        change.node_type = name.to_owned();
        Self::Tracked(change)
    }
}

impl From<InlineNode> for InlineNodeByType {
    fn from(node: InlineNode) -> Self {
        match node {
            InlineNode::Run(node) => Self::Run(node),
            InlineNode::Hyperlink(node) => Self::Hyperlink(node),
            InlineNode::BookmarkStart(node) => Self::BookmarkStart(node),
            InlineNode::BookmarkEnd(node) => Self::BookmarkEnd(node),
            InlineNode::SimpleField(node) => Self::SimpleField(node),
            InlineNode::ComplexField(node) => Self::ComplexField(node),
            InlineNode::InlineSdt(node) => Self::InlineSdt(node),
            InlineNode::Math(node) => Self::MathEquation(node),
            InlineNode::RawXml(node) => Self::RawXml(node),
            InlineNode::Tracked(change) => match change.node_type.as_str() {
                "deletion" => Self::Deletion(change),
                "moveFrom" => Self::MoveFrom(change),
                "moveTo" => Self::MoveTo(change),
                _ => Self::Insertion(change),
            },
        }
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, hyperfly_core::typed::Typed)]
#[hyperfly(via = "InlineNodeByType", blank = "InlineNode::blank")]
#[serde(untagged)]
pub enum InlineNode {
    Run(Run),
    Hyperlink(Box<Hyperlink>),
    BookmarkStart(BookmarkStart),
    BookmarkEnd(BookmarkEnd),
    SimpleField(Box<SimpleField>),
    ComplexField(Box<ComplexField>),
    InlineSdt(Box<InlineSdt>),
    Math(MathEquation),
    RawXml(Box<RawInlineXml>),
    Tracked(Box<crate::paragraph::TrackedInline>),
}

/// Decodes what the untagged derive decoded, but tries only the variant its `type` names (then
/// `Tracked`) instead of every variant in turn, so a nested node is not decoded once per variant.
/// JSON-oriented: it buffers through `serde_json::Value`, so a duplicate key keeps its last value.
impl<'de> Deserialize<'de> for InlineNode {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: serde::Deserializer<'de>,
    {
        let value = serde_json::Value::deserialize(deserializer)?;
        let typed = match value.get("type").and_then(serde_json::Value::as_str) {
            Some(node_type) => decode_typed_inline(node_type, &value),
            None => INLINE_NODE_TYPES
                .iter()
                .find_map(|node_type| decode_typed_inline(node_type, &value)),
        };
        typed
            .or_else(|| Deserialize::deserialize(&value).ok().map(Self::Tracked))
            .ok_or_else(|| {
                serde::de::Error::custom(
                    "data did not match any variant of untagged enum InlineNode",
                )
            })
    }
}

/// The `type` of each variant but `Tracked`, in declaration order.
const INLINE_NODE_TYPES: [&str; 9] = [
    "run",
    "hyperlink",
    "bookmarkStart",
    "bookmarkEnd",
    "simpleField",
    "complexField",
    "inlineSdt",
    "mathEquation",
    "rawXml",
];

fn decode_typed_inline(node_type: &str, value: &serde_json::Value) -> Option<InlineNode> {
    let node = match node_type {
        "run" => Deserialize::deserialize(value).map(InlineNode::Run),
        "hyperlink" => Deserialize::deserialize(value).map(InlineNode::Hyperlink),
        "bookmarkStart" => Deserialize::deserialize(value).map(InlineNode::BookmarkStart),
        "bookmarkEnd" => Deserialize::deserialize(value).map(InlineNode::BookmarkEnd),
        "simpleField" => Deserialize::deserialize(value).map(InlineNode::SimpleField),
        "complexField" => Deserialize::deserialize(value).map(InlineNode::ComplexField),
        "inlineSdt" => Deserialize::deserialize(value).map(InlineNode::InlineSdt),
        "mathEquation" => Deserialize::deserialize(value).map(InlineNode::Math),
        "rawXml" => Deserialize::deserialize(value).map(InlineNode::RawXml),
        _ => return None,
    };
    node.ok()
}

impl InlineNode {
    pub(crate) fn has_tracked_control(&self, control: bool, revision: bool) -> bool {
        let (children, control, revision) = match self {
            Self::InlineSdt(sdt) => (&sdt.content, true, revision),
            Self::Tracked(change) => (&change.content, control, true),
            Self::Hyperlink(link) => (
                link.structured_children.as_ref().unwrap_or(&link.children),
                control,
                revision,
            ),
            Self::ComplexField(field) => {
                return field
                    .structured_result
                    .as_ref()
                    .and_then(|result| result.inline.as_ref())
                    .is_some_and(|children| {
                        children
                            .iter()
                            .any(|child| child.has_tracked_control(control, revision))
                    });
            }
            _ => return false,
        };
        control && revision
            || children
                .iter()
                .any(|child| child.has_tracked_control(control, revision))
    }

    pub fn node_type(&self) -> &'static str {
        match self {
            Self::Run(_) => "run",
            Self::Hyperlink(_) => "hyperlink",
            Self::BookmarkStart(_) => "bookmarkStart",
            Self::BookmarkEnd(_) => "bookmarkEnd",
            Self::SimpleField(_) => "simpleField",
            Self::ComplexField(_) => "complexField",
            Self::InlineSdt(_) => "inlineSdt",
            Self::Math(_) => "mathEquation",
            Self::RawXml(_) => "rawXml",
            Self::Tracked(change) => match change.node_type.as_str() {
                "insertion" => "insertion",
                "deletion" => "deletion",
                "moveFrom" => "moveFrom",
                "moveTo" => "moveTo",
                _ => "tracked",
            },
        }
    }
}

crate::json::only!(Runs, OneRun, Run);

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct SimpleField {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: SimpleFieldType,
    pub instruction: String,
    #[serde(rename = "fieldType")]
    pub field_type: String,
    #[hyperfly(via = "Runs")]
    pub content: Vec<Run>,
    #[serde(rename = "fldLock", skip_serializing_if = "Option::is_none")]
    pub fld_lock: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dirty: Option<bool>,
    #[serde(rename = "structuredResult", skip_serializing_if = "Option::is_none")]
    pub structured_result: Option<StructuredFieldContent>,
    #[serde(rename = "fieldTree", skip_serializing_if = "Option::is_none")]
    pub field_tree: Option<StructuredFieldTree>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum SimpleFieldType {
    #[default]
    #[serde(rename = "simpleField")]
    SimpleField,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct StructuredFieldContent {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inline: Option<Vec<InlineNode>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub blocks: Option<Vec<crate::block::BlockContent>>,
    /// How many blocks of the story holding the field's paragraph this content spans after that
    /// paragraph: the code's come first, then the result's. Raw blocks count, each with the
    /// phase the field is in when it appears, so one before an external separator is code. The
    /// count is relative to the field's paragraph in the parsed story; a reader checks it against
    /// the story it reads before using it. Zero means the field spans paragraphs but its later
    /// paragraphs are no longer tracked, so no block after the field's paragraph belongs to it.
    #[serde(
        rename = "blockCount",
        skip_serializing_if = "Option::is_none",
        default
    )]
    pub block_count: Option<usize>,
}

impl StructuredFieldContent {
    /// Whether this content runs past the field's own paragraph.
    pub fn spans_paragraphs(&self) -> bool {
        self.blocks.is_some() || self.block_count.is_some()
    }

    /// [`Self::spans_paragraphs`] for content held as JSON.
    pub fn value_spans_paragraphs(content: Option<&serde_json::Value>) -> bool {
        let Some(content) = content else {
            return false;
        };
        Self {
            inline: None,
            blocks: content
                .get("blocks")
                .filter(|blocks| !blocks.is_null())
                .map(|_| Vec::new()),
            block_count: content
                .get("blockCount")
                .and_then(serde_json::Value::as_u64)
                .and_then(|count| usize::try_from(count).ok()),
        }
        .spans_paragraphs()
    }

    /// Whether another field nests in this content, including one kept as plain runs.
    pub(crate) fn holds_field(&self) -> bool {
        self.inline.as_deref().is_some_and(inline_holds_field)
            || self
                .blocks
                .as_deref()
                .is_some_and(crate::block::blocks_hold_field)
    }
}

pub(crate) fn inline_holds_field(nodes: &[InlineNode]) -> bool {
    nodes.iter().any(|node| match node {
        InlineNode::ComplexField(_) | InlineNode::SimpleField(_) => true,
        InlineNode::Run(run) => run.content.iter().any(|content| match content {
            RunContent::FieldChar { char_type, .. } => char_type == "begin",
            _ => false,
        }),
        InlineNode::Hyperlink(link) => {
            inline_holds_field(link.structured_children.as_ref().unwrap_or(&link.children))
        }
        InlineNode::InlineSdt(sdt) => inline_holds_field(&sdt.content),
        InlineNode::Tracked(change) => inline_holds_field(&change.content),
        _ => false,
    })
}

/// A field's nested-field outline. The parser repeats the field's structured code and result in
/// `code` and `result` only when no other field nests in them, and `children` never repeat them:
/// a copy of nested content here would double it per level.
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct StructuredFieldTree {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub version: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub code: Option<StructuredFieldContent>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub result: Option<StructuredFieldContent>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub children: Option<Vec<StructuredFieldTree>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub display_mode: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ComplexField {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: ComplexFieldType,
    pub instruction: String,
    #[serde(rename = "fieldType")]
    pub field_type: String,
    #[serde(rename = "fieldCode")]
    #[hyperfly(via = "Runs")]
    pub field_code: Vec<Run>,
    #[serde(rename = "fieldResult")]
    #[hyperfly(via = "Runs")]
    pub field_result: Vec<Run>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formatting: Option<TextFormatting>,
    #[serde(rename = "fldLock", skip_serializing_if = "Option::is_none")]
    pub fld_lock: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dirty: Option<bool>,
    #[serde(rename = "rawFormDataXml", skip_serializing_if = "Option::is_none")]
    pub raw_form_data_xml: Option<String>,
    /// The run holding this field and the fields and text beside it as read, written in place
    /// of the field while the field digests to `source_run_digest`.
    #[serde(rename = "sourceRunXml", skip_serializing_if = "Option::is_none")]
    pub source_run_xml: Option<String>,
    /// The digest of the field as stored. It equals the digest of the field as parsed from
    /// `source_run_xml` until a loader has filled in the field's theme fonts.
    #[serde(rename = "sourceRunDigest", skip_serializing_if = "Option::is_none")]
    pub source_run_digest: Option<String>,
    #[serde(rename = "structuredCode", skip_serializing_if = "Option::is_none")]
    pub structured_code: Option<StructuredFieldContent>,
    #[serde(rename = "structuredResult", skip_serializing_if = "Option::is_none")]
    pub structured_result: Option<StructuredFieldContent>,
    #[serde(rename = "fieldTree", skip_serializing_if = "Option::is_none")]
    pub field_tree: Option<StructuredFieldTree>,
    /// The `w:dir` and `w:bdo` elements around every run read for the field, outermost first;
    /// written around its field characters where no code or result run carries its own.
    #[serde(
        rename = "directionScopes",
        default,
        skip_serializing_if = "Vec::is_empty"
    )]
    pub direction_scopes: Vec<DirectionScope>,
}

impl ComplexField {
    /// Repeats the structured code and result in the field tree only when no other field nests
    /// in either, so each level's content is stored once. `later` are the story blocks the field
    /// spans after its paragraph.
    pub(crate) fn project_leaf_tree(&mut self, later: &[crate::block::BlockContent]) {
        let Some(tree) = self.field_tree.as_mut() else {
            return;
        };
        let leaf = !crate::block::blocks_hold_field(later)
            && !self
                .structured_code
                .iter()
                .chain(&self.structured_result)
                .any(StructuredFieldContent::holds_field);
        tree.code = self.structured_code.as_ref().filter(|_| leaf).cloned();
        tree.result = self.structured_result.as_ref().filter(|_| leaf).cloned();
    }
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum ComplexFieldType {
    #[default]
    #[serde(rename = "complexField")]
    ComplexField,
}

pub fn parse_simple_field(
    element: &XmlElement,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
) -> Result<SimpleField, ParseError> {
    parse_simple_field_at_depth(element, theme, styles, doc_defaults, part, budget, 0)
}

fn parse_simple_field_at_depth(
    element: &XmlElement,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
    depth: usize,
) -> Result<SimpleField, ParseError> {
    if depth > MAX_SIMPLE_FIELD_NESTING {
        return Err(ParseError::ResourceLimit {
            kind: "fieldDepth",
            part: part.to_owned(),
        });
    }
    budget.check_inline_depth(depth, part)?;
    let instruction = element
        .attribute(Some("w"), "instr")
        .unwrap_or_default()
        .to_owned();
    let content: Vec<_> = element
        .children_named("w", "r")
        .map(|run| parse_run(run, theme, styles, doc_defaults).run)
        .collect();
    let mut structured: Vec<_> = content.iter().cloned().map(InlineNode::Run).collect();
    for nested in element
        .children_named("w", "fldSimple")
        .take(MAX_SIMPLE_FIELD_NESTING)
    {
        structured.push(InlineNode::SimpleField(Box::new(
            parse_simple_field_at_depth(
                nested,
                theme,
                styles,
                doc_defaults,
                part,
                budget,
                depth + 1,
            )?,
        )));
    }
    let structured_result = (!structured.is_empty()).then(|| StructuredFieldContent {
        inline: Some(structured),
        blocks: None,
        block_count: None,
    });
    let field_tree = structured_result
        .as_ref()
        .map(|result| StructuredFieldTree {
            version: Some(1.0),
            code: None,
            result: (!result.holds_field()).then(|| result.clone()),
            children: None,
            display_mode: Some("result".to_owned()),
        });
    Ok(SimpleField {
        node_type: SimpleFieldType::SimpleField,
        field_type: parse_field_type(&instruction),
        instruction,
        content,
        fld_lock: (element.parse_boolean_attribute(Some("w"), "fldLock") == Some(true))
            .then_some(true),
        dirty: (element.parse_boolean_attribute(Some("w"), "dirty") == Some(true)).then_some(true),
        structured_result,
        field_tree,
    })
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct BookmarkStart {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: BookmarkStartType,
    pub id: f64,
    pub name: String,
    #[serde(rename = "colFirst", skip_serializing_if = "Option::is_none")]
    pub col_first: Option<f64>,
    #[serde(rename = "colLast", skip_serializing_if = "Option::is_none")]
    pub col_last: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<ContentPosition>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum BookmarkStartType {
    #[default]
    #[serde(rename = "bookmarkStart")]
    BookmarkStart,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct BookmarkEnd {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: BookmarkEndType,
    pub id: f64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub position: Option<ContentPosition>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum BookmarkEndType {
    #[default]
    #[serde(rename = "bookmarkEnd")]
    BookmarkEnd,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct ContentPosition {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub offset: Option<f64>,
}

pub(crate) fn has_bookmark_id(element: &XmlElement) -> bool {
    element
        .parse_numeric_attribute(Some("w"), "id", 1.0)
        .is_some()
}

pub fn parse_bookmark_start(element: &XmlElement) -> BookmarkStart {
    BookmarkStart {
        node_type: BookmarkStartType::BookmarkStart,
        id: element
            .parse_numeric_attribute(Some("w"), "id", 1.0)
            .unwrap_or(0.0),
        name: element
            .attribute(Some("w"), "name")
            .unwrap_or_default()
            .to_owned(),
        col_first: element.parse_numeric_attribute(Some("w"), "colFirst", 1.0),
        col_last: element.parse_numeric_attribute(Some("w"), "colLast", 1.0),
        position: None,
    }
}

pub fn parse_bookmark_end(element: &XmlElement) -> BookmarkEnd {
    BookmarkEnd {
        node_type: BookmarkEndType::BookmarkEnd,
        id: element
            .parse_numeric_attribute(Some("w"), "id", 1.0)
            .unwrap_or(0.0),
        position: None,
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct Hyperlink {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: HyperlinkType,
    #[serde(rename = "rId", skip_serializing_if = "Option::is_none")]
    pub relationship_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub href: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub anchor: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tooltip: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub target: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub history: Option<bool>,
    #[serde(rename = "docLocation", skip_serializing_if = "Option::is_none")]
    pub doc_location: Option<String>,
    pub children: Vec<InlineNode>,
    #[serde(rename = "structuredChildren", skip_serializing_if = "Option::is_none")]
    pub structured_children: Option<Vec<InlineNode>>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum HyperlinkType {
    #[default]
    #[serde(rename = "hyperlink")]
    Hyperlink,
}

pub fn sanitize_href(href: Option<&str>) -> Option<String> {
    let href = href.filter(|value| !value.is_empty())?;
    let mut probe: String = href
        .chars()
        .filter(|character| !matches!(character, '\t' | '\n' | '\r'))
        .collect();
    probe = probe
        .trim_start_matches(|character: char| (character as u32) <= 0x20)
        .to_owned();
    if probe.is_empty() {
        return None;
    }
    let Some(colon) = probe.find(':') else {
        return Some(href.to_owned());
    };
    let scheme = &probe[..colon];
    let has_scheme = scheme.chars().enumerate().all(|(index, character)| {
        if index == 0 {
            character.is_ascii_alphabetic()
        } else {
            character.is_ascii_alphanumeric() || matches!(character, '+' | '.' | '-')
        }
    }) && !scheme.is_empty();
    if !has_scheme {
        return Some(href.to_owned());
    }
    matches!(
        scheme.to_ascii_lowercase().as_str(),
        "http" | "https" | "mailto" | "tel" | "ftp"
    )
    .then(|| href.to_owned())
}

pub fn parse_hyperlink(
    element: &XmlElement,
    relationships: Option<&RelationshipMap>,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
) -> Result<Hyperlink, ParseError> {
    parse_hyperlink_at_depth(
        element,
        relationships,
        theme,
        styles,
        doc_defaults,
        part,
        budget,
        0,
    )
}

#[allow(clippy::too_many_arguments)]
fn parse_hyperlink_at_depth(
    element: &XmlElement,
    relationships: Option<&RelationshipMap>,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
    depth: usize,
) -> Result<Hyperlink, ParseError> {
    let relationship_id = element.attribute(Some("r"), "id").map(str::to_owned);
    let mut href = relationship_id
        .as_deref()
        .and_then(|id| relationships.and_then(|relationships| relationships.get(id)))
        .and_then(|relationship| sanitize_href(Some(&relationship.target)));
    let anchor = element
        .attribute(Some("w"), "anchor")
        .filter(|value| !value.is_empty())
        .map(|value| truncate_chars(value, 1024));
    if href.is_none() {
        href = anchor.as_ref().map(|anchor| format!("#{anchor}"));
    }
    let tooltip = element
        .attribute(Some("w"), "tooltip")
        .filter(|value| !value.is_empty())
        .map(|value| truncate_chars(value, 2048));
    let target = element
        .attribute(Some("w"), "tgtFrame")
        .filter(|value| !value.is_empty())
        .map(|value| truncate_chars(value, 255));
    let history = element.parse_boolean_attribute(Some("w"), "history");
    let doc_location = element
        .attribute(Some("w"), "docLocation")
        .filter(|value| !value.is_empty())
        .map(|value| truncate_chars(value, 2048));
    let mut children = Vec::new();
    let mut structured = Vec::new();
    let scoped = crate::block::direction_scoped_children(
        element,
        &mut crate::block::LocalScopes {
            next: 0,
            budget,
            part,
        },
    )?;
    for (scopes, child) in scoped.into_iter().take(MAX_HYPERLINK_CHILDREN) {
        match child.local_name() {
            "r" => {
                let mut run = parse_run(child, theme, styles, doc_defaults).run;
                run.direction_scopes = scopes;
                children.push(InlineNode::Run(run.clone()));
                structured.push(InlineNode::Run(run));
            }
            "bookmarkStart" => {
                if !has_bookmark_id(child) {
                    continue;
                }
                let bookmark = parse_bookmark_start(child);
                children.push(InlineNode::BookmarkStart(bookmark.clone()));
                structured.push(InlineNode::BookmarkStart(bookmark));
            }
            "bookmarkEnd" => {
                if !has_bookmark_id(child) {
                    continue;
                }
                let bookmark = parse_bookmark_end(child);
                children.push(InlineNode::BookmarkEnd(bookmark.clone()));
                structured.push(InlineNode::BookmarkEnd(bookmark));
            }
            "fldSimple" => structured.push(InlineNode::SimpleField(Box::new(parse_simple_field(
                child,
                theme,
                styles,
                doc_defaults,
                part,
                budget,
            )?))),
            "sdt" => structured.push(InlineNode::InlineSdt(Box::new(parse_hyperlink_inline_sdt(
                child,
                relationships,
                theme,
                styles,
                doc_defaults,
                part,
                budget,
                depth + 1,
            )?))),
            "oMath" | "oMathPara" => structured.push(InlineNode::Math(parse_hyperlink_math(child))),
            _ => {}
        }
    }
    let structured_children = structured
        .iter()
        .any(|child| child.node_type() != "run")
        .then_some(structured);
    Ok(Hyperlink {
        node_type: HyperlinkType::Hyperlink,
        relationship_id,
        href,
        anchor,
        tooltip,
        target,
        history,
        doc_location,
        children,
        structured_children,
    })
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct MathEquation {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: MathType,
    pub display: String,
    #[serde(rename = "ommlXml")]
    pub omml_xml: String,
    #[serde(rename = "plainText", skip_serializing_if = "Option::is_none")]
    pub plain_text: Option<String>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum MathType {
    #[default]
    #[serde(rename = "mathEquation")]
    MathEquation,
}

fn parse_hyperlink_math(element: &XmlElement) -> MathEquation {
    let text = text_node_content(element);
    MathEquation {
        node_type: MathType::MathEquation,
        display: if element.local_name() == "oMathPara" {
            "block"
        } else {
            "inline"
        }
        .to_owned(),
        omml_xml: element.to_raw_inline_xml(),
        plain_text: (!text.is_empty()).then_some(text),
    }
}

#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub struct SdtCheckboxGlyph {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font: Option<String>,
}

#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub struct SdtDateState {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub full_date: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub language: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub calendar: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub storage_format: Option<String>,
}

#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub struct SdtGalleryState {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gallery: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub category: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub unique: Option<bool>,
}

#[derive(Clone, Debug, Default, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SdtControlState {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub checked: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub selected_index: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub selected_value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub enabled: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub placeholder: Option<bool>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SdtListItem {
    pub display_text: String,
    pub value: String,
}

#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase")]
pub struct SdtDataBinding {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub xpath: Option<String>,
    #[serde(rename = "storeItemID", skip_serializing_if = "Option::is_none")]
    pub store_item_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub prefix_mappings: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct SdtProperties {
    pub sdt_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub alias: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tag: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub lock: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub placeholder: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub showing_placeholder: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub date_format: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_items: Option<Vec<SdtListItem>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub checked: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub run_properties: Option<TextFormatting>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub temporary: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub label: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tab_index: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub multi_line: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub date_state: Option<SdtDateState>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub list_last_value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub checked_state: Option<SdtCheckboxGlyph>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub unchecked_state: Option<SdtCheckboxGlyph>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gallery: Option<SdtGalleryState>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub appearance: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<crate::scalars::ColorValue>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub control_state: Option<SdtControlState>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub repeating_section: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub repeating_section_item: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub data_binding: Option<SdtDataBinding>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub raw_properties_xml: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub raw_end_properties_xml: Option<String>,
}

pub fn parse_sdt_properties(
    sdt_pr: Option<&XmlElement>,
    sdt_end_pr: Option<&XmlElement>,
    theme: Option<&Theme>,
) -> SdtProperties {
    let mut properties = SdtProperties {
        sdt_type: parse_sdt_control_type(sdt_pr).to_owned(),
        id: None,
        alias: None,
        tag: None,
        lock: None,
        placeholder: None,
        showing_placeholder: None,
        date_format: None,
        list_items: None,
        checked: None,
        run_properties: None,
        temporary: None,
        label: None,
        tab_index: None,
        multi_line: None,
        date_state: None,
        list_last_value: None,
        checked_state: None,
        unchecked_state: None,
        gallery: None,
        appearance: None,
        color: None,
        control_state: None,
        repeating_section: None,
        repeating_section_item: None,
        data_binding: None,
        raw_properties_xml: sdt_pr.map(XmlElement::to_raw_inline_xml),
        raw_end_properties_xml: sdt_end_pr.map(XmlElement::to_xml),
    };
    let Some(sdt_pr) = sdt_pr else {
        return properties;
    };
    for element in sdt_pr.child_elements() {
        match element.local_name() {
            "id" => {
                properties.id = sdt_attribute(element, "val")
                    .and_then(crate::xml::parse_javascript_integer_prefix);
            }
            "alias" => properties.alias = sdt_attribute(element, "val").map(str::to_owned),
            "tag" => properties.tag = sdt_attribute(element, "val").map(str::to_owned),
            "lock" => {
                properties.lock = Some(
                    sdt_attribute(element, "val")
                        .unwrap_or("unlocked")
                        .to_owned(),
                )
            }
            "rPr" => properties.run_properties = parse_inline_run_properties(Some(element), theme),
            "temporary" => properties.temporary = Some(element.parse_boolean("w")),
            "label" => {
                properties.label =
                    parse_js_number(element.attribute(Some("w"), "val")).filter(|value| {
                        value.fract() == 0.0 && *value >= 0.0 && *value <= u32::MAX as f64
                    })
            }
            "tabIndex" => {
                properties.tab_index =
                    parse_js_number(element.attribute(Some("w"), "val")).filter(|value| {
                        value.fract() == 0.0 && *value >= 0.0 && *value <= u32::MAX as f64
                    })
            }
            "placeholder" => {
                properties.placeholder = element
                    .child("w", "docPart")
                    .and_then(|part| sdt_attribute(part, "val"))
                    .map(str::to_owned)
            }
            "showingPlcHdr" => {
                properties.showing_placeholder = Some(
                    sdt_attribute(element, "val")
                        .is_none_or(|value| !matches_ci(value, &["0", "false", "off"])),
                )
            }
            "date" => parse_sdt_date(element, &mut properties),
            "dropDownList" | "comboBox" => parse_sdt_list(element, &mut properties),
            "text" => {
                properties.multi_line = Some(
                    sdt_attribute(element, "multiLine")
                        .is_some_and(|value| matches_ci(value, &["1", "true", "on"])),
                )
            }
            "checkbox" => parse_sdt_checkbox(element, &mut properties),
            "docPartObj" | "docPartList" => parse_sdt_gallery(element, &mut properties),
            "appearance" => {
                properties.appearance = element
                    .attribute(Some("w15"), "val")
                    .or_else(|| element.attribute(Some("w"), "val"))
                    .filter(|value| matches!(*value, "boundingBox" | "tags" | "hidden"))
                    .map(str::to_owned)
            }
            "color" => {
                properties.color = element
                    .attribute(Some("w15"), "val")
                    .or_else(|| element.attribute(Some("w"), "val"))
                    .filter(|value| {
                        value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit())
                    })
                    .map(|value| crate::scalars::ColorValue {
                        rgb: Some(value.to_owned()),
                        ..crate::scalars::ColorValue::default()
                    })
            }
            "repeatingSection" => {
                properties.repeating_section = Some(true);
                properties.sdt_type = "repeatingSection".to_owned();
            }
            "repeatingSectionItem" => {
                properties.repeating_section_item = Some(true);
                properties.sdt_type = "repeatingSectionItem".to_owned();
            }
            "dataBinding"
                if properties.data_binding.is_none()
                    || element.matches_name("w", "dataBinding") =>
            {
                properties.data_binding = Some(SdtDataBinding {
                    xpath: sdt_attribute(element, "xpath").map(str::to_owned),
                    store_item_id: sdt_attribute(element, "storeItemID").map(str::to_owned),
                    prefix_mappings: sdt_attribute(element, "prefixMappings").map(str::to_owned),
                })
            }
            _ => {}
        }
    }
    properties
}

/// A `w:sdtPr` child's WordprocessingML attribute, also where the document binds that namespace
/// to a prefix other than `w`: an attribute sharing its element's prefix shares its namespace.
fn sdt_attribute<'a>(element: &'a XmlElement, name: &str) -> Option<&'a str> {
    element.attribute(Some("w"), name).or_else(|| {
        element
            .namespace_prefix()
            .filter(|prefix| *prefix != "w")
            .and_then(|prefix| element.attribute(Some(prefix), name))
    })
}

fn parse_sdt_control_type(element: Option<&XmlElement>) -> &'static str {
    let Some(element) = element else {
        return "richText";
    };
    for child in element.child_elements() {
        let mapped = match child.local_name() {
            "richText" => Some("richText"),
            "text" => Some("plainText"),
            "date" => Some("date"),
            "dropDownList" => Some("dropDownList"),
            "comboBox" => Some("comboBox"),
            "picture" => Some("picture"),
            "docPartObj" | "docPartList" => Some("buildingBlockGallery"),
            "group" => Some("group"),
            "equation" => Some("equation"),
            "citation" => Some("citation"),
            "bibliography" => Some("bibliography"),
            "checkbox" => Some("checkbox"),
            "repeatingSection" => Some("repeatingSection"),
            "repeatingSectionItem" => Some("repeatingSectionItem"),
            _ => None,
        };
        if let Some(mapped) = mapped {
            return mapped;
        }
    }
    // Unknown markers fall back to `richText`.
    "richText"
}

fn parse_sdt_date(element: &XmlElement, properties: &mut SdtProperties) {
    properties.date_format = element
        .child("w", "dateFormat")
        .and_then(|format| format.attribute(Some("w"), "val"))
        .map(str::to_owned);
    let full_date = element.attribute(Some("w"), "fullDate").map(str::to_owned);
    let language = element.child("w", "lid").map(|language| {
        truncate_chars(language.attribute(Some("w"), "val").unwrap_or_default(), 63)
    });
    let calendar = element.child("w", "calendar").map(|calendar| {
        truncate_chars(calendar.attribute(Some("w"), "val").unwrap_or_default(), 63)
    });
    let storage_format = element
        .child("w", "storeMappedDataAs")
        .and_then(|storage| storage.attribute(Some("w"), "val"))
        .filter(|value| matches!(*value, "date" | "dateTime" | "text"))
        .map(str::to_owned);
    properties.date_state = Some(SdtDateState {
        full_date: full_date
            .as_deref()
            .filter(|value| !value.is_empty())
            .map(|value| truncate_chars(value, 255)),
        format: properties
            .date_format
            .as_deref()
            .filter(|value| !value.is_empty())
            .map(|value| truncate_chars(value, 255)),
        language,
        calendar,
        storage_format,
    });
    properties.control_state = Some(SdtControlState {
        value: full_date,
        placeholder: properties.showing_placeholder,
        ..SdtControlState::default()
    });
}

fn parse_sdt_list(element: &XmlElement, properties: &mut SdtProperties) {
    let items: Vec<_> = element
        .child_elements()
        .take(MAX_SDT_LIST_ITEMS)
        .filter(|child| child.local_name() == "listItem")
        .map(|child| SdtListItem {
            display_text: child
                .attribute(Some("w"), "displayText")
                .unwrap_or_default()
                .to_owned(),
            value: child
                .attribute(Some("w"), "value")
                .unwrap_or_default()
                .to_owned(),
        })
        .collect();
    properties.list_items = Some(items.clone());
    properties.list_last_value = element.attribute(Some("w"), "lastValue").map(str::to_owned);
    let selected_index = properties.list_last_value.as_ref().and_then(|selected| {
        items
            .iter()
            .position(|item| &item.value == selected)
            .map(|index| index as f64)
    });
    properties.control_state = Some(SdtControlState {
        selected_value: properties
            .list_last_value
            .as_ref()
            .filter(|value| !value.is_empty())
            .cloned(),
        selected_index,
        placeholder: properties.showing_placeholder,
        ..SdtControlState::default()
    });
}

fn checkbox_attribute<'a>(element: &'a XmlElement, name: &str) -> Option<&'a str> {
    element
        .attribute(Some("w14"), name)
        .or_else(|| element.attribute(Some("w"), name))
        .or_else(|| element.attribute(element.namespace_prefix(), name))
}

fn parse_sdt_checkbox(element: &XmlElement, properties: &mut SdtProperties) {
    let checked = element
        .child_by_local_name("checked")
        .is_some_and(|checked| {
            checkbox_attribute(checked, "val")
                .is_none_or(|value| crate::xml::parse_on_off(value) == Some(true))
        });
    properties.checked = Some(checked);
    properties.checked_state = parse_checkbox_state(element, "checkedState");
    properties.unchecked_state = parse_checkbox_state(element, "uncheckedState");
    properties.control_state = Some(SdtControlState {
        checked: Some(checked),
        placeholder: properties.showing_placeholder,
        ..SdtControlState::default()
    });
}

fn parse_checkbox_state(element: &XmlElement, name: &str) -> Option<SdtCheckboxGlyph> {
    let state = element.child_by_local_name(name)?;
    Some(SdtCheckboxGlyph {
        value: checkbox_attribute(state, "val").map(str::to_owned),
        font: checkbox_attribute(state, "font").map(str::to_owned),
    })
}

fn parse_sdt_gallery(element: &XmlElement, properties: &mut SdtProperties) {
    properties.gallery = Some(SdtGalleryState {
        gallery: element
            .child("w", "docPartGallery")
            .and_then(|gallery| gallery.attribute(Some("w"), "val"))
            .map(str::to_owned),
        category: element
            .child("w", "docPartCategory")
            .and_then(|category| category.attribute(Some("w"), "val"))
            .map(str::to_owned),
        unique: element
            .child("w", "docPartUnique")
            .map(|unique| unique.parse_boolean("w")),
    });
}

fn parse_js_number(raw: Option<&str>) -> Option<f64> {
    let value = raw.unwrap_or_default().trim();
    if value.is_empty() {
        return Some(0.0);
    }
    let parsed = if let Some(hex) = value
        .strip_prefix("0x")
        .or_else(|| value.strip_prefix("0X"))
    {
        u64::from_str_radix(hex, 16).ok().map(|value| value as f64)
    } else {
        value.parse::<f64>().ok()
    }?;
    parsed.is_finite().then_some(parsed)
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct InlineSdt {
    #[serde(rename = "type")]
    #[hyperfly(skip)]
    pub node_type: InlineSdtType,
    pub properties: SdtProperties,
    pub content: Vec<InlineNode>,
}

#[derive(
    Clone, Copy, Debug, PartialEq, Eq, Default, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
pub enum InlineSdtType {
    #[default]
    #[serde(rename = "inlineSdt")]
    InlineSdt,
}

pub(crate) fn xml_has_tracked_control(element: &XmlElement, control: bool, revision: bool) -> bool {
    let mut pending = vec![(element, control, revision)];
    while let Some((element, control, revision)) = pending.pop() {
        let control = control || element.local_name() == "sdt";
        let revision =
            revision || matches!(element.local_name(), "ins" | "del" | "moveFrom" | "moveTo");
        if control && revision {
            return true;
        }
        if element.local_name() != "r" {
            pending.extend(
                element
                    .child_elements()
                    .map(|child| (child, control, revision)),
            );
        }
    }
    false
}

#[allow(clippy::too_many_arguments)]
fn parse_hyperlink_inline_sdt(
    element: &XmlElement,
    relationships: Option<&RelationshipMap>,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
    depth: usize,
) -> Result<InlineSdt, ParseError> {
    // SDT run properties omit the theme.
    let properties = parse_sdt_properties(
        element.child("w", "sdtPr"),
        element.child("w", "sdtEndPr"),
        None,
    );
    let mut content = Vec::new();
    if let Some(container) = element.child("w", "sdtContent") {
        if xml_has_tracked_control(element, false, false) {
            content = parse_inline_container_at_depth(
                container,
                relationships,
                theme,
                styles,
                doc_defaults,
                part,
                budget,
                depth + 1,
                true,
            )?;
        } else {
            for child in container.child_elements().take(MAX_HYPERLINK_CHILDREN) {
                match child.local_name() {
                    "r" => content.push(InlineNode::Run(
                        parse_run(child, theme, styles, doc_defaults).run,
                    )),
                    "fldSimple" => content.push(InlineNode::SimpleField(Box::new(
                        parse_simple_field(child, theme, styles, doc_defaults, part, budget)?,
                    ))),
                    "oMath" | "oMathPara" => {
                        content.push(InlineNode::Math(parse_hyperlink_math(child)))
                    }
                    _ => {}
                }
            }
        }
    }
    Ok(InlineSdt {
        node_type: InlineSdtType::InlineSdt,
        properties,
        content,
    })
}

/// The field-code part of a run that also carries a field character, as a run of its own.
pub(crate) fn instruction_run(run: &Run) -> Run {
    let mut code = run.clone();
    code.content
        .retain(|content| matches!(content, RunContent::InstrText { .. }));
    code
}

pub(crate) fn field_runs(node: &InlineNode) -> Vec<&Run> {
    match node {
        InlineNode::Run(run) => vec![run],
        InlineNode::Hyperlink(link) => link
            .children
            .iter()
            .filter_map(|child| match child {
                InlineNode::Run(run) => Some(run),
                _ => None,
            })
            .collect(),
        InlineNode::SimpleField(field) => field.content.iter().collect(),
        InlineNode::BookmarkStart(_)
        | InlineNode::BookmarkEnd(_)
        | InlineNode::ComplexField(_)
        | InlineNode::InlineSdt(_)
        | InlineNode::Math(_)
        | InlineNode::RawXml(_)
        | InlineNode::Tracked(_) => Vec::new(),
    }
}

#[derive(Clone, Debug)]
pub(crate) struct OpenComplexField {
    instruction: String,
    code_runs: Vec<Run>,
    result_runs: Vec<Run>,
    structured_code: Vec<InlineNode>,
    structured_result: Vec<InlineNode>,
    instruction_runs: Vec<Run>,
    children: Vec<StructuredFieldTree>,
    mode: FieldMode,
    fld_lock: bool,
    dirty: bool,
    raw_form_data_xml: Option<String>,
    formatting: Option<TextFormatting>,
    direction_scopes: Vec<DirectionScope>,
}

impl OpenComplexField {
    pub(crate) fn opening(run: &Run) -> Self {
        let flags = run.content.iter().find_map(|content| match content {
            RunContent::FieldChar {
                char_type,
                fld_lock,
                dirty,
                raw_form_data_xml,
                ..
            } if char_type == "begin" => Some((
                *fld_lock == Some(true),
                *dirty == Some(true),
                raw_form_data_xml.clone(),
            )),
            _ => None,
        });
        Self {
            instruction: String::new(),
            code_runs: Vec::new(),
            result_runs: Vec::new(),
            structured_code: Vec::new(),
            structured_result: Vec::new(),
            instruction_runs: Vec::new(),
            children: Vec::new(),
            mode: FieldMode::Code,
            fld_lock: flags.as_ref().is_some_and(|flags| flags.0),
            dirty: flags.as_ref().is_some_and(|flags| flags.1),
            raw_form_data_xml: flags.and_then(|flags| flags.2),
            formatting: run.formatting.clone(),
            direction_scopes: run.direction_scopes.clone(),
        }
    }

    pub(crate) fn append_instruction(&mut self, instruction: &str) {
        self.instruction.push_str(instruction);
    }

    pub(crate) fn adopt_formatting(&mut self, run: &Run) {
        if self.formatting.is_none() {
            self.formatting.clone_from(&run.formatting);
        }
    }

    pub(crate) fn share_direction_scopes(&mut self, run: &Run) {
        let shared = self
            .direction_scopes
            .iter()
            .zip(&run.direction_scopes)
            .take_while(|(open, scope)| open == scope)
            .count();
        self.direction_scopes.truncate(shared);
    }

    pub(crate) fn switch_to_result(&mut self) {
        self.mode = FieldMode::Result;
    }

    /// A node inside an open field joins the field's structure in place; its
    /// runs flatten into the run-level view consumers read for text. Pushing
    /// it to the paragraph instead would reorder it before the field on save.
    pub(crate) fn absorb(&mut self, node: InlineNode) {
        let runs = field_runs(&node).into_iter().cloned();
        match self.mode {
            FieldMode::Code => {
                self.code_runs.extend(runs);
                self.structured_code.push(node);
            }
            FieldMode::Result => {
                self.result_runs.extend(runs);
                self.structured_result.push(node);
            }
        }
    }

    /// The instruction text of a run that also carries a field character; kept as a code run
    /// only when the field code holds more than runs, so its position among them survives.
    pub(crate) fn absorb_instruction(&mut self, run: &Run) {
        let code = instruction_run(run);
        self.instruction_runs.push(code.clone());
        self.absorb(InlineNode::Run(code));
    }

    pub(crate) fn absorb_nested(&mut self, field: ComplexField) {
        if let Some(tree) = &field.field_tree {
            self.children.push(StructuredFieldTree {
                version: tree.version,
                code: None,
                result: None,
                children: tree.children.clone(),
                display_mode: tree.display_mode.clone(),
            });
        }
        self.absorb(InlineNode::ComplexField(Box::new(field)));
    }

    pub(crate) fn finish(mut self) -> ComplexField {
        if !self.instruction_runs.is_empty()
            && self
                .structured_code
                .iter()
                .all(|node| matches!(node, InlineNode::Run(_)))
        {
            for code in std::mem::take(&mut self.instruction_runs) {
                if let Some(at) = self.code_runs.iter().position(|run| *run == code) {
                    self.code_runs.remove(at);
                }
                if let Some(at) = self
                    .structured_code
                    .iter()
                    .position(|node| matches!(node, InlineNode::Run(run) if *run == code))
                {
                    self.structured_code.remove(at);
                }
            }
        }
        let structured_code = (!self.structured_code.is_empty()).then(|| StructuredFieldContent {
            inline: Some(self.structured_code),
            blocks: None,
            block_count: None,
        });
        let structured_result =
            (!self.structured_result.is_empty()).then(|| StructuredFieldContent {
                inline: Some(self.structured_result),
                blocks: None,
                block_count: None,
            });
        let field_tree = StructuredFieldTree {
            version: Some(1.0),
            code: None,
            result: None,
            children: (!self.children.is_empty()).then_some(self.children),
            display_mode: Some("result".to_owned()),
        };
        let instruction = self.instruction.trim().to_owned();
        let mut field = ComplexField {
            node_type: ComplexFieldType::ComplexField,
            field_type: parse_field_type(&instruction),
            instruction,
            field_code: self.code_runs,
            field_result: self.result_runs,
            formatting: self.formatting,
            fld_lock: self.fld_lock.then_some(true),
            dirty: self.dirty.then_some(true),
            raw_form_data_xml: self.raw_form_data_xml,
            source_run_xml: None,
            source_run_digest: None,
            structured_code,
            structured_result,
            field_tree: Some(field_tree),
            direction_scopes: self.direction_scopes,
        };
        field.project_leaf_tree(&[]);
        field
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum FieldMode {
    Code,
    Result,
}

/// Keeps a run of a field nested past `MAX_FIELD_NESTING` as plain content of the innermost
/// open field, field characters included, so the open stays bounded and the save unchanged.
/// Returns the run when no such field holds it. A run whose field ends reach back into the
/// structured fields is refused, as every field past the limit was before.
pub(crate) fn absorb_beyond_field_nesting(
    fields: &mut [OpenComplexField],
    beyond: &mut usize,
    run: Run,
    part: &str,
) -> Result<Option<Run>, ParseError> {
    let chars = run.content.iter().filter_map(|content| match content {
        RunContent::FieldChar { char_type, .. } => Some(char_type.as_str()),
        _ => None,
    });
    if *beyond == 0 && !(fields.len() >= MAX_FIELD_NESTING && chars.clone().any(|c| c == "begin")) {
        return Ok(Some(run));
    }
    let Some(active) = fields.last_mut() else {
        return Ok(Some(run));
    };
    for char_type in chars {
        match char_type {
            "begin" => *beyond += 1,
            "end" => {
                *beyond = beyond
                    .checked_sub(1)
                    .ok_or_else(|| field_depth_error(part))?
            }
            _ => {}
        }
    }
    active.absorb(InlineNode::Run(run));
    Ok(None)
}

/// Fields past `MAX_FIELD_NESTING` open and close as plain runs of one container scope; a
/// container holding field characters while one is open could close it in a separate scope.
pub(crate) fn check_container_beyond_field_nesting(
    beyond: usize,
    child: &XmlElement,
    part: &str,
) -> Result<(), ParseError> {
    if beyond == 0 || child.local_name() == "r" {
        return Ok(());
    }
    let mut pending = vec![child];
    while let Some(element) = pending.pop() {
        if element.local_name() == "fldChar" {
            return Err(field_depth_error(part));
        }
        pending.extend(element.child_elements());
    }
    Ok(())
}

pub(crate) fn field_depth_error(part: &str) -> ParseError {
    ParseError::ResourceLimit {
        kind: "fieldDepth",
        part: part.to_owned(),
    }
}

/// Parse the inline grammar at a paragraph/container boundary.
pub fn parse_inline_container(
    element: &XmlElement,
    relationships: Option<&RelationshipMap>,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
    depth: usize,
) -> Result<Vec<InlineNode>, ParseError> {
    parse_inline_container_at_depth(
        element,
        relationships,
        theme,
        styles,
        doc_defaults,
        part,
        budget,
        depth,
        element.local_name() == "sdtContent",
    )
}

#[allow(clippy::too_many_arguments)]
fn parse_inline_container_at_depth(
    element: &XmlElement,
    relationships: Option<&RelationshipMap>,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
    depth: usize,
    in_control: bool,
) -> Result<Vec<InlineNode>, ParseError> {
    budget.check_inline_depth(depth, part)?;
    let mut output = Vec::new();
    let mut fields: Vec<OpenComplexField> = Vec::new();
    let mut beyond_nesting = 0;
    for child in element.child_elements() {
        check_container_beyond_field_nesting(beyond_nesting, child, part)?;
        match child.local_name() {
            "r" => {
                let source = if element.matches_name("w", "p") && fields.is_empty() {
                    field_run_source(child)
                } else {
                    None
                };
                let run = parse_run(child, theme, styles, doc_defaults).run;
                let mut has_begin = false;
                let mut has_separate = false;
                let mut has_end = false;
                let mut instruction = String::new();
                for content in &run.content {
                    match content {
                        RunContent::FieldChar { char_type, .. } if char_type == "begin" => {
                            has_begin = true
                        }
                        RunContent::FieldChar { char_type, .. } if char_type == "separate" => {
                            has_separate = true
                        }
                        RunContent::FieldChar { char_type, .. } if char_type == "end" => {
                            has_end = true
                        }
                        RunContent::InstrText { text } => instruction.push_str(text),
                        _ => {}
                    }
                }
                let Some(run) =
                    absorb_beyond_field_nesting(&mut fields, &mut beyond_nesting, run, part)?
                else {
                    continue;
                };
                if has_begin {
                    fields.push(OpenComplexField::opening(&run));
                }
                if let Some(active) = fields.last_mut() {
                    active.append_instruction(&instruction);
                    active.adopt_formatting(&run);
                    active.share_direction_scopes(&run);
                    if (has_begin || has_separate) && !instruction.is_empty() {
                        active.absorb_instruction(&run);
                    }
                    if has_separate {
                        active.switch_to_result();
                    }
                    if !has_begin && !has_separate && !has_end {
                        active.absorb(InlineNode::Run(run));
                    }
                    if has_end {
                        let completed = fields.pop().unwrap().finish();
                        if let Some(parent) = fields.last_mut() {
                            parent.absorb_nested(completed);
                        } else {
                            output.push(InlineNode::ComplexField(Box::new(completed)));
                        }
                    }
                } else {
                    output.push(InlineNode::Run(run));
                }
                if let Some(source) = source
                    && let Some(InlineNode::ComplexField(field)) = output.last_mut()
                {
                    keep_field_run(field, source);
                }
            }
            "hyperlink" => {
                let hyperlink = parse_hyperlink_at_depth(
                    child,
                    relationships,
                    theme,
                    styles,
                    doc_defaults,
                    part,
                    budget,
                    depth + 1,
                )?;
                if let Some(active) = fields.last_mut() {
                    active.absorb(InlineNode::Hyperlink(Box::new(hyperlink)));
                } else {
                    output.push(InlineNode::Hyperlink(Box::new(hyperlink)));
                }
            }
            "bookmarkStart" => {
                if !has_bookmark_id(child) {
                    continue;
                }
                let node = InlineNode::BookmarkStart(parse_bookmark_start(child));
                match fields.last_mut() {
                    Some(active) => active.absorb(node),
                    None => output.push(node),
                }
            }
            "bookmarkEnd" => {
                if !has_bookmark_id(child) {
                    continue;
                }
                let node = InlineNode::BookmarkEnd(parse_bookmark_end(child));
                match fields.last_mut() {
                    Some(active) => active.absorb(node),
                    None => output.push(node),
                }
            }
            "fldSimple" => {
                let field = parse_rich_simple_field(
                    child,
                    relationships,
                    theme,
                    styles,
                    doc_defaults,
                    part,
                    budget,
                    depth + 1,
                )?;
                if let Some(active) = fields.last_mut() {
                    active.absorb(InlineNode::SimpleField(Box::new(field)));
                } else {
                    output.push(InlineNode::SimpleField(Box::new(field)));
                }
            }
            "sdt" => {
                if let Some(content) = child.child("w", "sdtContent") {
                    let parsed = parse_inline_container(
                        content,
                        relationships,
                        theme,
                        styles,
                        doc_defaults,
                        part,
                        budget,
                        depth + 1,
                    )?;
                    let allowed = parsed
                        .into_iter()
                        .filter(|node| {
                            matches!(
                                node,
                                InlineNode::Run(_)
                                    | InlineNode::Hyperlink(_)
                                    | InlineNode::SimpleField(_)
                                    | InlineNode::ComplexField(_)
                                    | InlineNode::InlineSdt(_)
                                    | InlineNode::Math(_)
                                    | InlineNode::Tracked(_)
                            )
                        })
                        .collect();
                    output.push(InlineNode::InlineSdt(Box::new(InlineSdt {
                        node_type: InlineSdtType::InlineSdt,
                        properties: parse_sdt_properties(
                            child.child("w", "sdtPr"),
                            child.child("w", "sdtEndPr"),
                            theme,
                        ),
                        content: allowed,
                    })));
                }
            }
            "ins" | "del" | "moveFrom" | "moveTo"
                if in_control || xml_has_tracked_control(child, false, false) =>
            {
                let normalized;
                let element = if matches!(child.local_name(), "del" | "moveFrom") {
                    normalized = crate::paragraph::normalize_deletion_element(child);
                    &normalized
                } else {
                    child
                };
                let content = parse_inline_container_at_depth(
                    element,
                    relationships,
                    theme,
                    styles,
                    doc_defaults,
                    part,
                    budget,
                    depth + 1,
                    in_control,
                )?;
                let node_type = match child.local_name() {
                    "ins" => "insertion",
                    "del" => "deletion",
                    "moveFrom" => "moveFrom",
                    _ => "moveTo",
                };
                output.push(InlineNode::Tracked(Box::new(
                    crate::paragraph::TrackedInline {
                        node_type: node_type.to_owned(),
                        info: crate::paragraph::parse_tracked_change_info(child),
                        content,
                    },
                )));
            }
            "oMath" | "oMathPara" => output.push(InlineNode::Math(parse_paragraph_math(child))),
            _ => {}
        }
    }
    if beyond_nesting > 0 {
        return Err(field_depth_error(part));
    }
    // Pinned compatibility: unterminated fields remain inert structured nodes
    // so later block parsing can attach following result blocks.
    while let Some(field) = fields.pop() {
        let completed = field.finish();
        if let Some(parent) = fields.last_mut() {
            parent.absorb_nested(completed);
        } else {
            output.push(InlineNode::ComplexField(Box::new(completed)));
        }
    }
    assign_marker_offsets(&mut output);
    Ok(output)
}

fn parse_rich_simple_field(
    element: &XmlElement,
    relationships: Option<&RelationshipMap>,
    theme: Option<&Theme>,
    styles: Option<&StyleMap>,
    doc_defaults: Option<&DocDefaults>,
    part: &str,
    budget: &ParseBudget<'_>,
    depth: usize,
) -> Result<SimpleField, ParseError> {
    let instruction = element
        .attribute(Some("w"), "instr")
        .unwrap_or_default()
        .to_owned();
    let result: Vec<_> = parse_inline_container(
        element,
        relationships,
        theme,
        styles,
        doc_defaults,
        part,
        budget,
        depth,
    )?
    .into_iter()
    .filter(|node| {
        matches!(
            node,
            InlineNode::Run(_)
                | InlineNode::Hyperlink(_)
                | InlineNode::SimpleField(_)
                | InlineNode::ComplexField(_)
                | InlineNode::InlineSdt(_)
                | InlineNode::Math(_)
                | InlineNode::Tracked(_)
        )
    })
    .collect();
    let content = result
        .iter()
        .filter_map(|node| match node {
            InlineNode::Run(run) => Some(run.clone()),
            _ => None,
        })
        .collect();
    let structured_result = (!result.is_empty()).then(|| StructuredFieldContent {
        inline: Some(result),
        blocks: None,
        block_count: None,
    });
    let field_tree = structured_result
        .as_ref()
        .map(|result| StructuredFieldTree {
            version: Some(1.0),
            code: None,
            result: (!result.holds_field()).then(|| result.clone()),
            children: None,
            display_mode: None,
        });
    Ok(SimpleField {
        node_type: SimpleFieldType::SimpleField,
        field_type: parse_field_type(&instruction),
        instruction,
        content,
        fld_lock: (element.parse_boolean_attribute(Some("w"), "fldLock") == Some(true))
            .then_some(true),
        dirty: (element.parse_boolean_attribute(Some("w"), "dirty") == Some(true)).then_some(true),
        structured_result,
        field_tree,
    })
}

fn parse_paragraph_math(element: &XmlElement) -> MathEquation {
    let mut text = String::new();
    append_math_text(element, &mut text);
    MathEquation {
        node_type: MathType::MathEquation,
        display: if element.local_name() == "oMathPara" {
            "block"
        } else {
            "inline"
        }
        .to_owned(),
        omml_xml: element.to_raw_inline_xml(),
        plain_text: (!text.is_empty()).then_some(text),
    }
}

fn append_math_text(element: &XmlElement, output: &mut String) {
    for child in element.child_elements() {
        if child.local_name() == "t" {
            for node in &child.children {
                if let XmlNode::Text(text) = node {
                    output.push_str(text);
                }
            }
        } else {
            append_math_text(child, output);
        }
    }
}

fn assign_marker_offsets(content: &mut [InlineNode]) {
    let mut offset = 0usize;
    for node in content {
        match node {
            InlineNode::BookmarkStart(bookmark) => {
                bookmark.position = Some(ContentPosition {
                    offset: Some(offset as f64),
                })
            }
            InlineNode::BookmarkEnd(bookmark) => {
                bookmark.position = Some(ContentPosition {
                    offset: Some(offset as f64),
                })
            }
            _ => offset = offset.saturating_add(inline_content_length(node)),
        }
    }
}

fn inline_content_length(node: &InlineNode) -> usize {
    match node {
        InlineNode::Run(run) => run.content.iter().map(run_content_length).sum(),
        InlineNode::Hyperlink(hyperlink) => hyperlink
            .structured_children
            .as_deref()
            .unwrap_or(&hyperlink.children)
            .iter()
            .map(inline_content_length)
            .sum(),
        InlineNode::SimpleField(field) => field
            .content
            .iter()
            .cloned()
            .map(InlineNode::Run)
            .map(|node| inline_content_length(&node))
            .sum(),
        InlineNode::ComplexField(field) => field
            .field_result
            .iter()
            .cloned()
            .map(InlineNode::Run)
            .map(|node| inline_content_length(&node))
            .sum(),
        InlineNode::InlineSdt(sdt) => sdt.content.iter().map(inline_content_length).sum(),
        InlineNode::Tracked(change) => change.content.iter().map(inline_content_length).sum(),
        InlineNode::Math(_) => 1,
        InlineNode::BookmarkStart(_) | InlineNode::BookmarkEnd(_) | InlineNode::RawXml(_) => 0,
    }
}

/// Story width of one run atom: text in UTF-16 units, every live embed one.
pub(crate) fn run_content_length(content: &RunContent) -> usize {
    match content {
        RunContent::Text { text, .. } | RunContent::InstrText { text } => {
            text.encode_utf16().count()
        }
        RunContent::Tab
        | RunContent::SoftHyphen
        | RunContent::NoBreakHyphen
        | RunContent::Symbol { .. }
        | RunContent::FootnoteRef { .. }
        | RunContent::EndnoteRef { .. }
        | RunContent::CommentReference { .. }
        | RunContent::Drawing { .. }
        | RunContent::Shape { .. }
        | RunContent::HorizontalRule { .. }
        | RunContent::Chart { .. }
        | RunContent::OpaqueDrawing { .. } => 1,
        RunContent::Break { break_type, .. } => {
            if break_type
                .as_deref()
                .is_none_or(|kind| kind == "textWrapping")
            {
                1
            } else {
                0
            }
        }
        _ => 0,
    }
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeSet;

    use super::*;
    use crate::relationships::{Relationship, TargetMode};
    use crate::styles::Style;
    use crate::xml::{ParseBudget, ParseLimits, parse_xml};

    fn root(xml: &str) -> XmlElement {
        let limits = ParseLimits::default();
        parse_xml(
            xml.as_bytes(),
            "word/document.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap()
        .root()
        .unwrap()
        .clone()
    }

    #[test]
    fn keeps_note_reference_zero_and_drops_references_without_an_id() {
        let run = parse_run(
            &root(
                r#"<w:r xmlns:w="w"><w:footnoteReference/><w:footnoteReference w:id="x"/><w:footnoteReference w:id="0" w:customMarkFollows="1"/><w:t>A</w:t><w:endnoteReference w:id="0"/><w:endnoteReference/><w:endnoteReference w:id="x"/></w:r>"#,
            ),
            None,
            None,
            None,
        )
        .run;
        assert_eq!(
            run.content,
            [
                RunContent::FootnoteRef {
                    id: 0.0,
                    custom_mark_follows: Some(true),
                },
                RunContent::Text {
                    text: "A".to_owned(),
                    preserve_space: None,
                },
                RunContent::EndnoteRef {
                    id: 0.0,
                    custom_mark_follows: None,
                },
            ]
        );
    }

    #[test]
    fn keeps_bookmark_zero_and_drops_bookmarks_without_an_id() {
        let content = r#"<w:bookmarkStart/><w:bookmarkStart w:id="x"/><w:bookmarkStart w:id="0" w:name="zero"/><w:r><w:t>A😀</w:t></w:r><w:bookmarkEnd w:id="0"/><w:bookmarkEnd/><w:bookmarkEnd w:id="x"/>"#;
        let limits = ParseLimits::default();
        let budget = ParseBudget::new(&limits);
        let nodes = parse_inline_container(
            &root(&format!(r#"<w:p xmlns:w="w">{content}</w:p>"#)),
            None,
            None,
            None,
            None,
            "word/document.xml",
            &budget,
            0,
        )
        .unwrap();
        assert_eq!(nodes.len(), 3);
        let InlineNode::BookmarkStart(start) = &nodes[0] else {
            panic!("bookmark start")
        };
        assert_eq!(start.id, 0.0);
        assert_eq!(start.name, "zero");
        assert_eq!(start.position.as_ref().unwrap().offset, Some(0.0));
        let InlineNode::BookmarkEnd(end) = &nodes[2] else {
            panic!("bookmark end")
        };
        assert_eq!(end.id, 0.0);
        assert_eq!(end.position.as_ref().unwrap().offset, Some(3.0));

        let hyperlink = parse_hyperlink(
            &root(&format!(
                r#"<w:hyperlink xmlns:w="w" w:anchor="zero">{content}</w:hyperlink>"#
            )),
            None,
            None,
            None,
            None,
            "word/document.xml",
            &budget,
        )
        .unwrap();
        assert_eq!(hyperlink.children.len(), 3);
        assert_eq!(
            hyperlink.structured_children.as_ref().unwrap(),
            &hyperlink.children
        );
        let InlineNode::BookmarkStart(start) = &hyperlink.children[0] else {
            panic!("bookmark start")
        };
        assert_eq!(start.id, 0.0);
        let InlineNode::BookmarkEnd(end) = &hyperlink.children[2] else {
            panic!("bookmark end")
        };
        assert_eq!(end.id, 0.0);
    }

    #[test]
    fn literal_text_line_endings_remain_inline_spaces() {
        for space in ["", " xml:space=\"preserve\""] {
            let run = root(&format!(
                "<w:r><w:t{space}> left\n\u{a0}\nright  </w:t><w:br/><w:t>after</w:t><w:cr/><w:tab/><w:instrText> PAGE\n </w:instrText></w:r>"
            ));
            let projected = parse_run(&run, None, None, None).run;
            assert_eq!(
                projected.content[0],
                RunContent::Text {
                    text: " left \u{a0} right  ".to_owned(),
                    preserve_space: (!space.is_empty()).then_some(true),
                }
            );
            assert!(matches!(projected.content[1], RunContent::Break { .. }));
            assert!(matches!(projected.content[3], RunContent::Break { .. }));
            assert!(matches!(projected.content[4], RunContent::Tab));
            assert!(matches!(
                &projected.content[5],
                RunContent::InstrText { text } if text == " PAGE\n "
            ));
            let mut context = crate::serializer::SerializerContext::new(
                &crate::serializer::SerializerDeterminism {
                    seed: "0".repeat(64),
                    now: "2026-09-14T00:00:00.000Z".to_owned(),
                },
            )
            .unwrap();
            let saved = crate::serializer::serialize_run(&projected, &mut context).unwrap();
            let mut expected = projected.content;
            if let RunContent::Text { preserve_space, .. } = &mut expected[0] {
                *preserve_space = Some(true);
            }
            assert_eq!(
                parse_run(&root(&saved), None, None, None).run.content,
                expected
            );
        }
        for ending in ["\n", "\r", "\r\n", "&#10;", "&#13;", "&#13;&#10;"] {
            let projected = parse_run(
                &root(&format!("<w:r><w:t>left{ending}right</w:t></w:r>")),
                None,
                None,
                None,
            );
            assert!(matches!(
                &projected.run.content[0],
                RunContent::Text { text, .. } if text == "left right"
            ));
        }
        let untouched = " left\t\u{a0}right  ";
        let projected = parse_run(
            &root(&format!("<w:r><w:t>{untouched}</w:t></w:r>")),
            None,
            None,
            None,
        );
        assert!(matches!(
            &projected.run.content[0],
            RunContent::Text { text, .. } if text == untouched
        ));
    }

    #[test]
    fn run_projection_preserves_order_and_opaque_drawing_seam() {
        let run = root(
            r#"<w:r><w:rPr><w:b/><w14:glow w14:rad="9525"><w14:srgbClr w14:val="ABCDEF"/></w14:glow></w:rPr><w:t xml:space="preserve"> a </w:t><w:br w:type="page" w:clear="all"/><w:sym w:font="Wingdings" w:char="not-hex-💣"/><w:drawing><a:r><a:t>owned by S4</a:t></a:r></w:drawing><w:cr/></w:r>"#,
        );
        let projection = parse_run(&run, None, None, None);
        assert_eq!(projection.run.formatting.as_ref().unwrap().bold, Some(true));
        assert_eq!(
            projection
                .run
                .formatting
                .as_ref()
                .unwrap()
                .modern_effects
                .as_ref()
                .unwrap()
                .glow
                .as_ref()
                .unwrap()
                .radius,
            Some(1.0)
        );
        assert!(matches!(
            &projection.run.content[0],
            RunContent::Text {
                text,
                preserve_space: Some(true)
            } if text == " a "
        ));
        assert!(matches!(
            &projection.run.content[2],
            RunContent::Symbol { char, .. } if char == "not-hex-💣"
        ));
        assert!(matches!(
            &projection.run.content[3],
            RunContent::OpaqueDrawing { kind, .. } if kind == "drawing"
        ));
        assert!(matches!(
            &projection.run.content[4],
            RunContent::Break { break_type: Some(kind), .. } if kind == "textWrapping"
        ));
    }

    #[test]
    fn classic_and_w14_shadows_stay_apart() {
        const MODERN: &str = r#"<w14:shadow w14:blurRad="38100" w14:dist="19050" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>"#;
        let formatting = |properties: &str| {
            let run = root(&format!(
                r#"<w:r><w:rPr>{properties}</w:rPr><w:t>A</w:t></w:r>"#
            ));
            parse_run(&run, None, None, None).run.formatting.unwrap()
        };
        let modern_shadow = TextShadow {
            color: Some("#000000".to_owned()),
            blur_radius: Some(4.0),
            distance: Some(2.0),
            direction: Some(45.0),
        };

        let classic = formatting("<w:shadow/>");
        assert_eq!(classic.shadow, Some(true));
        assert_eq!(classic.modern_effects, None);

        let modern = formatting(MODERN);
        assert_eq!(modern.shadow, None);
        assert_eq!(
            modern.modern_effects.unwrap().shadow,
            Some(modern_shadow.clone())
        );

        let both = formatting(&format!("<w:shadow/>{MODERN}"));
        assert_eq!(both.shadow, Some(true));
        assert_eq!(both.modern_effects.unwrap().shadow, Some(modern_shadow));
    }

    #[test]
    fn classic_and_w14_shadows_stay_apart_in_a_strict_part_declaring_strict_drawingml() {
        let run = root(concat!(
            r#"<w:r xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" "#,
            r#"xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#,
            r#"<w:rPr><w14:shadow w14:blurRad="38100"/></w:rPr><w:t>A</w:t></w:r>"#
        ));
        let formatting = parse_run(&run, None, None, None).run.formatting.unwrap();
        assert_eq!(formatting.shadow, None);
        assert_eq!(
            formatting
                .modern_effects
                .unwrap()
                .shadow
                .unwrap()
                .blur_radius,
            Some(4.0)
        );
    }

    #[test]
    fn word_data_binding_wins_over_the_word_2013_binding() {
        const WORD: &str = r#"<w:dataBinding w:xpath="/a" w:storeItemID="{1}"/>"#;
        const WORD_2013: &str = r#"<w15:dataBinding w15:xpath="/b" w15:storeItemID="{2}"/>"#;
        let binding = |properties: &str| {
            let sdt = root(&format!(
                r#"<w:sdt><w:sdtPr>{properties}</w:sdtPr></w:sdt>"#
            ));
            parse_sdt_properties(sdt.child("w", "sdtPr"), None, None)
                .data_binding
                .and_then(|binding| binding.xpath)
        };
        assert_eq!(
            binding(&format!("{WORD}{WORD_2013}")).as_deref(),
            Some("/a")
        );
        assert_eq!(
            binding(&format!("{WORD_2013}{WORD}")).as_deref(),
            Some("/a")
        );
        assert_eq!(binding(WORD_2013).as_deref(), Some("/b"));
    }

    #[test]
    fn field_instruction_tokenizer_pins_loose_regex_quirks_and_stays_linear() {
        let parsed = parse_field_instruction(r#" DATE "created at" \@ "MMMM d" \* MERGEFORMAT"#);
        assert_eq!(parsed.field_type, "DATE");
        assert_eq!(parsed.argument.as_deref(), Some("created at"));
        assert_eq!(parsed.switches[0].switch_name, "@");
        assert_eq!(parsed.switches[0].value.as_deref(), Some("MMMM d"));
        assert_eq!(parsed.switches[1].value.as_deref(), Some("MERGEFORMAT"));

        // An unquoted switch consumes the next switch token as its value.
        let loose = parse_field_instruction(r#"PAGE \h \* MERGEFORMAT"#);
        assert_eq!(loose.switches.len(), 1);
        assert_eq!(loose.switches[0].value.as_deref(), Some(r#"\*"#));

        let hostile = format!("DDE {}\\@ \"unterminated", "x".repeat(200_000));
        let parsed = parse_field_instruction(&hostile);
        assert_eq!(parsed.field_type, "UNKNOWN");
        assert_eq!(parsed.raw.len(), hostile.len());
    }

    #[test]
    fn hyperlink_sanitization_uses_probe_but_preserves_original_and_anchor_fallback() {
        for blocked in [
            "javascript:alert(1)",
            "java\tscript:alert(1)",
            "\rdata:text/html,x",
            " file:///etc/passwd",
        ] {
            assert_eq!(sanitize_href(Some(blocked)), None, "{blocked:?}");
        }
        let allowed = "  HTTPS://example.test/a";
        assert_eq!(sanitize_href(Some(allowed)).as_deref(), Some(allowed));

        let mut relationships = RelationshipMap::new();
        relationships.insert(
            "rId1".to_owned(),
            Relationship {
                id: "rId1".to_owned(),
                relationship_type: "hyperlink".to_owned(),
                target: "java\tscript:alert(1)".to_owned(),
                target_mode: Some(TargetMode::External),
            },
        );
        let element = root(
            r#"<w:hyperlink r:id="rId1" w:anchor="safe" w:tooltip="tip"><w:r><w:t>x</w:t></w:r></w:hyperlink>"#,
        );
        let limits = ParseLimits::default();
        let link = parse_hyperlink(
            &element,
            Some(&relationships),
            None,
            None,
            None,
            "word/document.xml",
            &ParseBudget::new(&limits),
        )
        .unwrap();
        assert_eq!(link.relationship_id.as_deref(), Some("rId1"));
        assert_eq!(link.href.as_deref(), Some("#safe"));
        assert_eq!(link.children.len(), 1);
        assert_eq!(link.structured_children, None);
    }

    #[test]
    fn standalone_hyperlinks_read_runs_in_smart_tags_custom_xml_and_direction_elements() {
        let limits = ParseLimits::default();
        let budget = ParseBudget::new(&limits);
        let run = "<w:r><w:t>link</w:t></w:r>";
        for (wrapper, scope) in [
            (
                format!(r#"<w:smartTag w:element="place">{run}</w:smartTag>"#),
                None,
            ),
            (
                format!(r#"<w:customXml w:element="item">{run}</w:customXml>"#),
                None,
            ),
            (
                format!(r#"<w:dir w:val="rtl">{run}</w:dir>"#),
                Some(DirectionScope {
                    kind: DirectionKind::Dir,
                    val: Some("rtl".to_owned()),
                    id: 0,
                    extra: Vec::new(),
                }),
            ),
        ] {
            let link = parse_hyperlink(
                &root(&format!(
                    r#"<w:hyperlink xmlns:w="w" w:anchor="target">{wrapper}</w:hyperlink>"#
                )),
                None,
                None,
                None,
                None,
                "word/document.xml",
                &budget,
            )
            .unwrap();
            let [InlineNode::Run(inner)] = link.children.as_slice() else {
                panic!("{wrapper}: {:?}", link.children)
            };
            assert_eq!(
                inner.content,
                [RunContent::Text {
                    text: "link".to_owned(),
                    preserve_space: None,
                }],
                "{wrapper}"
            );
            assert_eq!(inner.direction_scopes, Vec::from_iter(scope), "{wrapper}");
        }
    }

    #[test]
    fn complex_fields_are_nested_inert_and_unterminated_scopes_survive() {
        let paragraph = root(
            r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="begin" w:fldLock="1"/></w:r><w:r><w:instrText> IF </w:instrText></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> INCLUDETEXT "https://example.test" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>cached only</w:t></w:r></w:p>"#,
        );
        let limits = ParseLimits::default();
        let content = parse_inline_container(
            &paragraph,
            None,
            None,
            None,
            None,
            "word/document.xml",
            &ParseBudget::new(&limits),
            0,
        )
        .unwrap();
        let InlineNode::ComplexField(field) = &content[0] else {
            panic!("expected complex field")
        };
        assert_eq!(field.field_type, "IF");
        assert_eq!(field.fld_lock, Some(true));
        assert_eq!(field.field_result.len(), 1);
        assert_eq!(
            field
                .field_tree
                .as_ref()
                .and_then(|tree| tree.children.as_ref())
                .map(Vec::len),
            Some(1)
        );
        let nested = field
            .field_tree
            .as_ref()
            .unwrap()
            .children
            .as_ref()
            .unwrap();
        assert_eq!(nested[0].display_mode.as_deref(), Some("result"));
        // Parsing records INCLUDETEXT; it never resolves or fetches it.
        assert!(field.instruction.starts_with("IF"));
    }

    #[test]
    fn a_bookmark_after_hyperlink_math_counts_the_math_unit() {
        let paragraph = root(
            r#"<w:p><w:hyperlink w:anchor="a"><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><w:r><w:t>ab</w:t></w:r></w:hyperlink><w:bookmarkStart w:id="1" w:name="b"/></w:p>"#,
        );
        let limits = ParseLimits::default();
        let content = parse_inline_container(
            &paragraph,
            None,
            None,
            None,
            None,
            "word/document.xml",
            &ParseBudget::new(&limits),
            0,
        )
        .unwrap();
        let InlineNode::BookmarkStart(bookmark) = &content[1] else {
            panic!("expected bookmark")
        };
        assert_eq!(bookmark.position.as_ref().unwrap().offset, Some(3.0));
    }

    #[test]
    fn fields_past_the_nesting_limit_stay_plain_runs_of_one_scope() {
        let limits = ParseLimits::default();
        let parse = |body: &str| {
            parse_inline_container(
                &root(&format!("<w:p>{body}</w:p>")),
                None,
                None,
                None,
                None,
                "word/document.xml",
                &ParseBudget::new(&limits),
                0,
            )
        };
        let open = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>IF</w:instrText></w:r>"#
            .repeat(MAX_FIELD_NESTING + 1);
        let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let two_ends =
            r#"<w:r><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="end"/></w:r>"#;
        for refused in [
            open.clone(),
            format!(
                r#"{open}<w:hyperlink w:anchor="a">{end}</w:hyperlink>{}"#,
                end.repeat(MAX_FIELD_NESTING)
            ),
            format!("{open}{two_ends}{}", end.repeat(MAX_FIELD_NESTING - 1)),
        ] {
            assert!(matches!(
                parse(&refused),
                Err(ParseError::ResourceLimit {
                    kind: "fieldDepth",
                    ..
                })
            ));
        }
        let content = parse(&format!("{open}{}", end.repeat(MAX_FIELD_NESTING + 1))).unwrap();
        let mut node = &content[0];
        let mut depth = 0;
        while let InlineNode::ComplexField(field) = node {
            assert_eq!(field.instruction, "IF");
            depth += 1;
            let code = field
                .structured_code
                .as_ref()
                .and_then(|code| code.inline.as_ref());
            node = &code.unwrap()[1];
        }
        assert_eq!(depth, MAX_FIELD_NESTING);
        let InlineNode::Run(run) = node else {
            panic!("expected the deepest field's plain begin run")
        };
        assert!(matches!(
            &run.content[..],
            [RunContent::FieldChar { char_type, .. }] if char_type == "begin"
        ));
    }

    #[test]
    fn resolved_projection_composes_landed_s3_cascade_in_precedence_order() {
        let run = root(r#"<w:r><w:rPr><w:rStyle w:val="Emphasis"/><w:b/></w:rPr></w:r>"#);
        let defaults = DocDefaults {
            r_pr: Some(TextFormatting {
                bold: Some(false),
                ..TextFormatting::default()
            }),
            p_pr: None,
        };
        let mut styles = StyleMap::new();
        styles.insert(
            "DefaultChar".to_owned(),
            Style {
                style_id: "DefaultChar".to_owned(),
                style_type: "character".to_owned(),
                default: Some(true),
                r_pr: Some(TextFormatting {
                    italic: Some(true),
                    ..TextFormatting::default()
                }),
                ..Style::default()
            },
        );
        styles.insert(
            "Emphasis".to_owned(),
            Style {
                style_id: "Emphasis".to_owned(),
                style_type: "character".to_owned(),
                r_pr: Some(TextFormatting {
                    color: Some(crate::scalars::ColorValue {
                        rgb: Some("FF0000".to_owned()),
                        ..crate::scalars::ColorValue::default()
                    }),
                    ..TextFormatting::default()
                }),
                ..Style::default()
            },
        );
        let resolved = parse_run(&run, None, Some(&styles), Some(&defaults))
            .resolved_formatting
            .unwrap();
        assert_eq!(resolved.bold, Some(true));
        assert_eq!(resolved.italic, Some(true));
        assert_eq!(resolved.color.unwrap().rgb.as_deref(), Some("FF0000"));
    }

    #[test]
    fn sdt_properties_pin_unknown_default_and_inert_control_state() {
        let sdt = root(
            r#"<w:sdt><w:sdtPr><w:mystery/><w:label/><w:checkbox><w:checked w:val="1"/><w:checkedState w:val="2612" w:font="MS Gothic"/></w:checkbox><w:dataBinding w:xpath="/x"/></w:sdtPr><w:sdtEndPr><w:rPr><w:i/></w:rPr></w:sdtEndPr></w:sdt>"#,
        );
        let properties =
            parse_sdt_properties(sdt.child("w", "sdtPr"), sdt.child("w", "sdtEndPr"), None);
        assert_eq!(properties.sdt_type, "checkbox");
        assert_eq!(properties.label, Some(0.0));
        assert_eq!(properties.checked, Some(true));
        assert_eq!(
            properties.checked_state.unwrap().value.as_deref(),
            Some("2612")
        );
        assert_eq!(
            properties.data_binding.unwrap().xpath.as_deref(),
            Some("/x")
        );
        assert!(
            properties
                .raw_properties_xml
                .unwrap()
                .starts_with("<w:sdtPr>")
        );
        assert!(properties.raw_end_properties_xml.is_some());

        let unknown = root(r#"<w:sdtPr><w:mystery/></w:sdtPr>"#);
        assert_eq!(parse_sdt_control_type(Some(&unknown)), "richText");
    }

    #[test]
    fn checkbox_attributes_ignore_foreign_prefixes() {
        let aliased = root(concat!(
            r#"<w:sdtPr><x:checkbox xmlns:x="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:f="urn:other">"#,
            r#"<x:checked f:val="1" x:val="0"/>"#,
            r#"<x:checkedState f:val="0041" f:font="Arial" x:val="2611" x:font="MS Gothic"/>"#,
            r#"<x:uncheckedState f:val="0043" f:font="Arial"/>"#,
            r#"</x:checkbox></w:sdtPr>"#
        ));
        let properties = parse_sdt_properties(Some(&aliased), None, None);
        assert_eq!(properties.checked, Some(false));
        let checked = properties.checked_state.unwrap();
        assert_eq!(checked.value.as_deref(), Some("2611"));
        assert_eq!(checked.font.as_deref(), Some("MS Gothic"));
        let unchecked = properties.unchecked_state.unwrap();
        assert_eq!(unchecked.value, None);
        assert_eq!(unchecked.font, None);

        let standard = root(concat!(
            r#"<w:sdtPr><w14:checkbox xmlns:f="urn:other">"#,
            r#"<w14:checked f:val="0" w14:val="1"/>"#,
            r#"<w14:checkedState f:val="0041" f:font="Arial"/>"#,
            r#"</w14:checkbox></w:sdtPr>"#
        ));
        let properties = parse_sdt_properties(Some(&standard), None, None);
        assert_eq!(properties.checked, Some(true));
        let checked = properties.checked_state.unwrap();
        assert_eq!(checked.value, None);
        assert_eq!(checked.font, None);

        let bare = root(
            r#"<w:sdtPr><w14:checkbox><w14:checked val="0"/><w14:checkedState val="2612" font="MS Gothic"/></w14:checkbox></w:sdtPr>"#,
        );
        let properties = parse_sdt_properties(Some(&bare), None, None);
        assert_eq!(properties.checked, Some(false));
        let checked = properties.checked_state.unwrap();
        assert_eq!(checked.value.as_deref(), Some("2612"));
        assert_eq!(checked.font.as_deref(), Some("MS Gothic"));
    }

    #[derive(Serialize, Deserialize)]
    #[serde(untagged)]
    enum UntaggedInlineNode {
        Run(Run),
        Hyperlink(Box<Hyperlink>),
        BookmarkStart(BookmarkStart),
        BookmarkEnd(BookmarkEnd),
        SimpleField(Box<SimpleField>),
        ComplexField(Box<ComplexField>),
        InlineSdt(Box<InlineSdt>),
        Math(MathEquation),
        RawXml(Box<RawInlineXml>),
        Tracked(Box<crate::paragraph::TrackedInline>),
    }

    /// Raw JSON text decoded as an `InlineNode` and as the untagged derive, each serialized back.
    fn decode_both(text: &str) -> [Option<serde_json::Value>; 2] {
        [
            serde_json::from_str::<InlineNode>(text)
                .ok()
                .map(|node| serde_json::to_value(node).unwrap()),
            serde_json::from_str::<UntaggedInlineNode>(text)
                .ok()
                .map(|node| serde_json::to_value(node).unwrap()),
        ]
    }

    fn assert_decodes_like_untagged(value: &serde_json::Value) {
        let [typed, untagged] = decode_both(&value.to_string());
        assert_eq!(typed, untagged, "{value}");
    }

    /// Every object in `value` whose `type` names an inline node, serialized.
    fn inline_node_samples(value: &serde_json::Value, samples: &mut BTreeSet<String>) {
        match value {
            serde_json::Value::Object(map) => {
                let node_type = map.get("type").and_then(serde_json::Value::as_str);
                if node_type.is_some_and(|node_type| {
                    INLINE_NODE_TYPES.contains(&node_type)
                        || matches!(node_type, "insertion" | "deletion" | "moveFrom" | "moveTo")
                }) {
                    samples.insert(value.to_string());
                }
                for child in map.values() {
                    inline_node_samples(child, samples);
                }
            }
            serde_json::Value::Array(values) => {
                for child in values {
                    inline_node_samples(child, samples);
                }
            }
            _ => {}
        }
    }

    #[test]
    fn inline_node_json_decodes_as_the_untagged_derive_did() {
        let paragraph = r#"<w:p><w:r><w:t>a</w:t></w:r><w:hyperlink w:anchor="b"><w:r><w:t>link</w:t></w:r></w:hyperlink><w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>REF b</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>b</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent><w:r><w:t>s</w:t></w:r></w:sdtContent></w:sdt><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><x:mark xmlns:x="urn:x"/><w:ins w:id="2" w:author="A"><w:r><w:t>i</w:t></w:r></w:ins><w:del w:id="3" w:author="A"><w:r><w:delText>d</w:delText></w:r></w:del><w:moveFrom w:id="4" w:author="A"><w:r><w:delText>f</w:delText></w:r></w:moveFrom><w:moveTo w:id="5" w:author="A"><w:r><w:t>t</w:t></w:r></w:moveTo></w:p>"#;
        let synthetic = ooxml_opc::rezip_parts(&[
            ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
            ("word/document.xml".to_owned(), format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>{paragraph}</w:body></w:document>"#).into_bytes()),
        ])
        .unwrap();
        let packages: [&[u8]; 7] = [
            &synthetic,
            include_bytes!("../../betteroffice-docx/tests/corpus/fixtures/betteroffice-demo.docx"),
            include_bytes!(
                "../../betteroffice-docx/tests/corpus/fixtures/wordprocessingml-comprehensive.docx"
            ),
            include_bytes!("../../docx-edit/tests/fixtures/structured-export/principal.docx"),
            include_bytes!(
                "../../docx-edit/tests/fixtures/field-code-paragraphs/body-field-code-nested.docx"
            ),
            include_bytes!(
                "../../docx-edit/tests/fixtures/field-code-paragraphs/header-field-code-nested.docx"
            ),
            include_bytes!("../../docx-edit/tests/fixtures/footnote-anchor.docx"),
        ];
        let mut samples = BTreeSet::new();
        for package in packages {
            let wire = crate::s9::parse_docx_s9_wire(package, Default::default()).unwrap();
            inline_node_samples(&serde_json::to_value(&wire).unwrap(), &mut samples);
        }
        let mut seen = BTreeSet::new();
        let mut accepted = BTreeSet::new();
        for sample in &samples {
            let serde_json::Value::Object(node) =
                serde_json::from_str::<serde_json::Value>(sample).unwrap()
            else {
                unreachable!()
            };
            let node_type = node["type"].as_str().unwrap().to_owned();
            let [typed, untagged] = decode_both(sample);
            assert_eq!(typed, untagged, "{sample}");
            if typed.is_some() {
                accepted.insert(node_type.clone());
            }
            seen.insert(node_type);
            for key in node.keys() {
                let mut changed = node.clone();
                changed.remove(key);
                assert_decodes_like_untagged(&serde_json::Value::Object(changed));
            }
            let retyped = INLINE_NODE_TYPES
                .iter()
                .chain(&["insertion", "unknown"])
                .map(|node_type| serde_json::Value::from(*node_type))
                .chain([serde_json::Value::from(7)]);
            for node_type in retyped {
                let mut changed = node.clone();
                changed.insert("type".to_owned(), node_type);
                assert_decodes_like_untagged(&serde_json::Value::Object(changed));
            }
            let mut extra = node.clone();
            extra.insert("unexpected".to_owned(), true.into());
            assert_decodes_like_untagged(&serde_json::Value::Object(extra));
        }
        assert_eq!(seen.len(), INLINE_NODE_TYPES.len() + 4, "{seen:?}");
        assert_eq!(accepted, seen);
        for other in [
            serde_json::json!(null),
            serde_json::json!(1),
            serde_json::json!("run"),
            serde_json::json!({}),
        ] {
            assert_decodes_like_untagged(&other);
        }
        let bookmark_end = |id: f64| Some(serde_json::json!({"type": "bookmarkEnd", "id": id}));
        assert_eq!(
            decode_both(r#"["bookmarkEnd",1,null]"#),
            [bookmark_end(1.0), bookmark_end(1.0)]
        );
        assert_eq!(
            decode_both(r#"{"type":"bookmarkEnd","id":1,"id":2}"#),
            [bookmark_end(2.0), None]
        );
    }
}
