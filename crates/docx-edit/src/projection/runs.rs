use std::ops::Range;

use docx_parse::formatting::TextFormatting;
use docx_parse::inline::{Hyperlink, InlineNode, Run, RunContent, RunType};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::theme::{Theme, resolve_theme_font_ref};
use serde_json::{Map, Value, json};

use super::paragraph::{good, same_option, set};
use super::{
    Attrs, ProjectionContext, ProjectionError, ProjectionFamily, StoryPosition, StoryState, decode,
    json_value,
};

const ON_OFF: &[&str] = &[
    "bold",
    "italic",
    "allCaps",
    "smallCaps",
    "strike",
    "doubleStrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "hidden",
    "rtl",
    "boldCs",
    "italicCs",
];
const SOURCE_PROPERTIES: &[&str] = &[
    "bold",
    "italic",
    "fontSize",
    "boldCs",
    "italicCs",
    "fontSizeCs",
    "language",
    "fontFamily",
    "snapToGrid",
    "color",
];
const BOOLEAN_MARKS: &[&str] = &[
    "bold",
    "italic",
    "superscript",
    "subscript",
    "allCaps",
    "smallCaps",
    "emboss",
    "imprint",
    "textShadow",
    "textOutline",
    "hidden",
    "rtl",
];

type Properties = Map<String, Value>;
pub(super) type SourceRun<'a> = (String, Option<&'a TextFormatting>);

#[derive(hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
struct OriginalBoundary {
    text: String,
    marks_key: Option<String>,
    formatting: Option<TextFormatting>,
    breaks: Option<Vec<Value>>,
    note_marks: Option<Vec<Value>>,
    property_changes: Option<Vec<docx_parse::inline::RunPropertyChange>>,
}

pub(super) struct AuthoredRuns<'a> {
    source: Option<&'a Paragraph>,
    boundaries: Vec<OriginalBoundary>,
    mark: Option<TextFormatting>,
}

impl<'a> AuthoredRuns<'a> {
    pub(super) fn new(
        source: Option<&'a Paragraph>,
        attrs: &Attrs,
    ) -> Result<Self, ProjectionError> {
        let boundaries: Option<Vec<OriginalBoundary>> = decode(
            attrs
                .get("_originalRunBoundaries")
                .map(json_value)
                .transpose()?
                .as_ref(),
        )?;
        let mark = if source.is_none() && boundaries.is_none() {
            let original = attrs
                .get("_originalFormatting")
                .map(json_value)
                .transpose()?;
            let original = original
                .as_ref()
                .and_then(|value| value.get("runProperties"))
                .filter(|value| !value.is_null());
            let mut mark = decode::<TextFormatting>(original)?;
            if let Some(language) = attrs.get("language") {
                let language = live_language(
                    original.and_then(|mark| mark.get("language")),
                    &json_value(language)?,
                );
                mark.get_or_insert_with(TextFormatting::default).language =
                    decode(language.as_ref())?;
            }
            mark.map(|mark| TextFormatting {
                font_family: mark.font_family,
                language: mark.language,
                ..TextFormatting::default()
            })
        } else {
            None
        };
        Ok(Self {
            source,
            boundaries: boundaries.unwrap_or_default(),
            mark,
        })
    }

    pub(super) fn has_note_marks(&self) -> bool {
        self.boundaries.iter().any(|boundary| {
            boundary
                .note_marks
                .as_ref()
                .is_some_and(|marks| !marks.is_empty())
        })
    }

    fn sources(&self, live: impl FnOnce() -> String) -> Vec<SourceRun<'_>> {
        if let Some(source) = self.source {
            source_runs(source)
        } else if let Some(mark) = &self.mark {
            vec![(live(), Some(mark))]
        } else {
            self.boundaries
                .iter()
                .map(|boundary| (boundary.text.clone(), boundary.formatting.as_ref()))
                .collect()
        }
    }
}

pub(super) fn lower_plain<'a>(
    context: &mut ProjectionContext<'_, '_>,
    story: &mut StoryPosition<'_>,
    paragraph_attrs: &Attrs,
    items: &[(&str, &Attrs)],
    authored: &'a AuthoredRuns<'_>,
    mapped_sources: Option<Vec<SourceRun<'a>>>,
) -> Result<Vec<ParagraphContent>, ProjectionError> {
    let live: String = items.iter().map(|(text, _)| *text).collect();
    let restore_boundaries = mapped_sources.is_none();
    let sources = mapped_sources.unwrap_or_else(|| authored.sources(|| live.clone()));
    let live_attrs: Vec<_> = items
        .iter()
        .map(|(_, attrs)| attributes(attrs))
        .collect::<Result<_, _>>()?;
    if restore_boundaries
        && let Some(content) = restore(
            story,
            &authored.boundaries,
            &sources,
            &live,
            items,
            &live_attrs,
        )?
    {
        return Ok(content);
    }

    let source_text: String = sources.iter().map(|(text, _)| text.as_str()).collect();
    let live_chars: Vec<_> = live.chars().collect();
    let original_chars: Vec<_> = source_text.chars().collect();
    let spans = source_spans(&sources, &original_chars, &live_chars);
    let source_is_plain = restore_boundaries
        && authored.source.is_some_and(|paragraph| {
            paragraph.content.iter().all(|content| {
                matches!(content, ParagraphContent::Inline(InlineNode::Run(run))
                if run.property_changes.is_none() && run.content.iter().all(is_plain))
            })
        });
    let coalesce = source_is_plain && live != source_text;
    let mut projected = Vec::new();
    let mut current: Option<(Run, Properties, Option<usize>)> = None;
    let mut offset = 0;
    let mut span_index = 0;
    for ((text, _), attrs) in items.iter().zip(live_attrs) {
        let end = offset + text.chars().count();
        while offset < end {
            while spans
                .get(span_index)
                .is_some_and(|span| span.range.end <= offset)
            {
                span_index += 1;
            }
            let span = spans.get(span_index);
            let next = span.map_or(end, |span| span.range.end.min(end));
            let text: String = live_chars[offset..next].iter().collect();
            let source = span.and_then(|span| sources[span.index].1);
            let run = make_run(
                context,
                &story.state,
                paragraph_attrs,
                &text,
                &attrs,
                source,
            )?;
            let mut key = attrs.clone();
            for name in ["hyperlink", "ins", "del"] {
                key.remove(name);
            }
            if let Some(source) = source {
                let mut authored = properties(source)?;
                authored.retain(|name, _| SOURCE_PROPERTIES.contains(&name.as_str()));
                key.insert("_sourceRunFormatting".to_owned(), Value::Object(authored));
            } else if !sources.is_empty() {
                key.insert("_sourceRunFormatting".to_owned(), json!({}));
            }
            let index = if coalesce {
                span.map(|span| span.index)
            } else {
                None
            };
            let merge = current
                .as_ref()
                .is_some_and(|(current_run, current_key, previous)| {
                    let changed_neighbours = coalesce
                        && span.is_some_and(|span| {
                            span.changed && span.previous_changed == *previous && previous.is_some()
                        });
                    let compatible = if index.is_some() {
                        (index == *previous || changed_neighbours)
                            && run.content.iter().all(is_plain)
                            && current_run.content.iter().all(is_plain)
                    } else {
                        previous.is_none()
                    };
                    let same_format = if coalesce && span.is_some_and(|span| span.changed) {
                        current_run.formatting == run.formatting
                            && current_run.direction_scopes == run.direction_scopes
                    } else {
                        properties_equal(current_key, &key)
                    };
                    compatible && same_format
                });
            if merge {
                let (previous, _, previous_index) = current.as_mut().expect("matching run");
                append(previous, run);
                *previous_index = index;
            } else {
                if let Some((run, _, _)) = current.take() {
                    projected.push(inline(run));
                }
                current = Some((run, key, index));
            }
            offset = next;
        }
    }
    if let Some((run, _, _)) = current {
        projected.push(inline(run));
    }
    Ok(projected)
}

pub(super) fn make_run(
    context: &mut ProjectionContext<'_, '_>,
    state: &StoryState,
    paragraph_attrs: &Attrs,
    text: &str,
    attrs: &Properties,
    source: Option<&TextFormatting>,
) -> Result<Run, ProjectionError> {
    let style = attrs
        .get("runStyle")
        .and_then(|style| style.get("styleId"))
        .and_then(Value::as_str);
    let paragraph_style = super::attr_string(paragraph_attrs, "pStyle");
    let inherited = match &state.table_run_formatting {
        Some(table) => context
            .inheritance
            .table_run_attrs(paragraph_style, style, table.clone()),
        None => context.inheritance.run_attrs(paragraph_style, style),
    };
    let formatting = written(
        attrs,
        &inherited.into_iter().collect(),
        source,
        context.theme,
    )?;
    Ok(Run {
        node_type: RunType::Run,
        formatting,
        property_changes: None,
        content: run_content(text, &direct(attrs)),
        direction_scopes: decode(attrs.get("directionScopes"))?.unwrap_or_default(),
    })
}

/// The run properties an export writes for a run with `attrs` that inherits `inherited`.
fn written(
    attrs: &Properties,
    inherited: &Properties,
    source: Option<&TextFormatting>,
    theme: &Theme,
) -> Result<Option<TextFormatting>, ProjectionError> {
    relative(attrs, &direct(attrs), &direct(inherited), source, theme)
}

/// What an export writes for a run with `attrs` in the paragraph of pilcrow `paragraph`, whose
/// saved run boundaries give it the formatting `source`.
pub(super) fn written_in(
    paragraph: &Attrs,
    attrs: &Properties,
    inherited: &Properties,
    source: Option<&TextFormatting>,
    theme: &Theme,
) -> Result<Option<TextFormatting>, ProjectionError> {
    let authored = AuthoredRuns::new(None, paragraph)?;
    written(attrs, inherited, source.or(authored.mark.as_ref()), theme)
}

pub(super) fn inline(run: Run) -> ParagraphContent {
    ParagraphContent::Inline(InlineNode::Run(run))
}

pub(crate) fn attributes(attrs: &Attrs) -> Result<Properties, ProjectionError> {
    properties(attrs)
}

fn properties<T: serde::Serialize>(input: &T) -> Result<Properties, ProjectionError> {
    match json_value(input)? {
        Value::Object(values) => Ok(values),
        _ => Err(ProjectionError::InvalidInput(
            "expected a formatting object".to_owned(),
        )),
    }
}

pub(crate) fn direct(attrs: &Properties) -> Properties {
    let mut result = Properties::new();
    for (mark, property) in [
        ("bold", "bold"),
        ("italic", "italic"),
        ("boldCs", "boldCs"),
        ("italicCs", "italicCs"),
        ("allCaps", "allCaps"),
        ("smallCaps", "smallCaps"),
        ("emboss", "emboss"),
        ("imprint", "imprint"),
        ("textShadow", "shadow"),
        ("textOutline", "outline"),
        ("hidden", "hidden"),
        ("rtl", "rtl"),
    ] {
        if attrs.get(mark).is_some_and(good) {
            result.insert(property.to_owned(), Value::Bool(true));
        }
    }
    let object = |name| attrs.get(name).and_then(Value::as_object);
    if let Some(strike) = object("strike") {
        let property = if strike.get("double").is_some_and(good) {
            "doubleStrike"
        } else {
            "strike"
        };
        result.insert(property.to_owned(), Value::Bool(true));
    }
    if let Some(underline) = object("underline").filter(|_| !lent(attrs, "underline")) {
        let style = underline
            .get("style")
            .and_then(Value::as_str)
            .filter(|style| !style.is_empty())
            .unwrap_or("single");
        let mut underline_value = json!({ "style": style });
        if let Some(color) = underline.get("color").filter(|color| color.is_object()) {
            underline_value["color"] = color.clone();
        }
        result.insert("underline".to_owned(), underline_value);
    }
    for (mark, property, keys) in [
        (
            "textColor",
            "color",
            &["rgb", "themeColor", "themeTint", "themeShade"][..],
        ),
        (
            "fontFamily",
            "fontFamily",
            &[
                "ascii",
                "hAnsi",
                "eastAsia",
                "cs",
                "asciiTheme",
                "hAnsiTheme",
                "eastAsiaTheme",
                "csTheme",
                "hint",
            ],
        ),
    ] {
        if let Some(values) = object(mark).filter(|_| !lent(attrs, mark)) {
            let typed = keys
                .iter()
                .filter_map(|key| {
                    values
                        .get(*key)
                        .filter(|value| value.is_string())
                        .map(|value| ((*key).to_owned(), value.clone()))
                })
                .collect();
            result.insert(property.to_owned(), Value::Object(typed));
        }
    }
    if let Some(alignment) = ["subscript", "superscript"]
        .into_iter()
        .find(|key| attrs.get(*key).is_some_and(good))
    {
        result.insert("vertAlign".to_owned(), Value::String(alignment.to_owned()));
    }
    for (mark, field, property) in [
        ("fontSize", "size", "fontSize"),
        ("fontSize", "sizeCs", "fontSizeCs"),
        ("characterSpacing", "spacing", "spacing"),
        ("characterSpacing", "position", "position"),
        ("characterSpacing", "scale", "scale"),
        ("characterSpacing", "kerning", "kerning"),
    ] {
        set(
            &mut result,
            property,
            object(mark)
                .and_then(|value| value.get(field))
                .filter(|value| value.as_f64().is_some_and(f64::is_finite)),
        );
    }
    for (mark, field, property, fallback) in [
        ("emphasisMark", "type", "emphasisMark", "dot"),
        ("textEffect", "effect", "effect", "blinkBackground"),
        ("runStyle", "styleId", "styleId", ""),
    ] {
        if let Some(mark) = object(mark) {
            let value = mark
                .get(field)
                .and_then(Value::as_str)
                .filter(|text| !text.is_empty())
                .unwrap_or(fallback);
            if !value.is_empty() {
                result.insert(property.to_owned(), Value::String(value.to_owned()));
            }
        }
    }
    let highlight = attrs
        .get("highlight")
        .and_then(|value| value.as_str().or_else(|| value.get("color")?.as_str()));
    if let Some(highlight) = highlight {
        result.insert("highlight".to_owned(), Value::String(highlight.to_owned()));
    }
    if let Some(typography) = object("typography") {
        set(
            &mut result,
            "ligatures",
            typography
                .get("ligatures")
                .filter(|value| value.is_string()),
        );
        set(
            &mut result,
            "contextualAlternates",
            typography
                .get("contextualAlternates")
                .filter(|value| value.is_boolean()),
        );
    }
    set(
        &mut result,
        "modernEffects",
        object("modernTextEffects")
            .and_then(|mark| mark.get("effects"))
            .filter(|value| good(value)),
    );
    if let Some(language) = attrs.get("language") {
        set(
            &mut result,
            "language",
            live_language(None, language).as_ref(),
        );
    }
    result
}

fn lent(attrs: &Properties, name: &str) -> bool {
    attrs
        .get(name)
        .and_then(|mark| mark.get("inheritedHyperlink"))
        .and_then(Value::as_bool)
        == Some(true)
}

pub(super) fn live_language(source: Option<&Value>, live: &Value) -> Option<Value> {
    let mut result = source
        .and_then(Value::as_object)
        .cloned()
        .unwrap_or_default();
    if let Some(patch) = live.as_object() {
        for slot in ["latin", "eastAsia", "bidi"] {
            let value = patch
                .get(slot)
                .or_else(|| (slot == "latin").then(|| patch.get("val")).flatten());
            if let Some(value) = value {
                set(&mut result, slot, value.is_string().then_some(value));
            }
        }
    }
    (!result.is_empty()).then_some(Value::Object(result))
}

fn relative(
    attrs: &Properties,
    live: &Properties,
    inherited: &Properties,
    source: Option<&TextFormatting>,
    theme: &Theme,
) -> Result<Option<TextFormatting>, ProjectionError> {
    let source = source.map(properties).transpose()?.unwrap_or_default();
    let mut result = Properties::new();
    for key in live.keys().chain(inherited.keys()) {
        let key = key.as_str();
        if matches!(key, "fontFamily" | "language")
            || (matches!(key, "boldCs" | "italicCs")
                && !attrs.get(key).is_some_and(Value::is_boolean))
        {
            continue;
        }
        let value = live.get(key);
        if same_option(value, inherited.get(key)) {
            continue;
        }
        if value.is_some() {
            set(&mut result, key, value);
        } else if ON_OFF.contains(&key) {
            result.insert(key.to_owned(), Value::Bool(false));
        } else if key == "color" && !lent(attrs, "textColor") {
            result.insert(key.to_owned(), json!({ "auto": true }));
        } else if key == "underline" && !lent(attrs, "underline") {
            result.insert(key.to_owned(), json!({ "style": "none" }));
        }
    }
    let fonts = relative_fonts(
        live.get("fontFamily"),
        inherited.get("fontFamily"),
        source.get("fontFamily"),
        theme,
    );
    set(&mut result, "fontFamily", fonts.as_ref());
    for key in SOURCE_PROPERTIES {
        let Some(value) = source.get(*key) else {
            continue;
        };
        if *key == "fontFamily" || (*key == "snapToGrid" && value.as_bool() != Some(false)) {
            continue;
        }
        let off = Value::Bool(false);
        let live_value = if *key == "snapToGrid" {
            attrs.get(*key)
        } else {
            live.get(*key)
                .or_else(|| ON_OFF.contains(key).then_some(&off))
        };
        if same_option(Some(value), live_value)
            || (matches!(*key, "language" | "boldCs" | "italicCs") && !attrs.contains_key(*key))
        {
            set(&mut result, key, Some(value));
        }
    }
    if let Some(language) = attrs.get("language") {
        set(
            &mut result,
            "language",
            live_language(source.get("language"), language).as_ref(),
        );
    }
    if result.is_empty() {
        Ok(None)
    } else {
        decode(Some(&Value::Object(result)))
    }
}

fn relative_fonts(
    live: Option<&Value>,
    inherited: Option<&Value>,
    source: Option<&Value>,
    theme: &Theme,
) -> Option<Value> {
    let mut result = Properties::new();
    for (slot, reference) in [
        ("ascii", "asciiTheme"),
        ("hAnsi", "hAnsiTheme"),
        ("eastAsia", "eastAsiaTheme"),
        ("cs", "csTheme"),
    ] {
        let canonical = |fonts: Option<&Value>| {
            let font_ref = fonts
                .and_then(|value| value.get(reference))
                .and_then(Value::as_str);
            let name = fonts
                .and_then(|value| value.get(slot))
                .and_then(Value::as_str);
            let explicit = name.filter(|font| {
                font_ref
                    .is_none_or(|reference| resolve_theme_font_ref(Some(theme), reference) != *font)
            });
            (font_ref.map(str::to_owned), explicit.map(str::to_owned))
        };
        let source_has_slot =
            source.is_some_and(|value| value.get(slot).is_some() || value.get(reference).is_some());
        let expected = if source_has_slot { source } else { inherited };
        let values = if canonical(live) == canonical(expected) {
            source
        } else {
            live
        };
        for name in [slot, reference] {
            set(
                &mut result,
                name,
                values
                    .and_then(|values| values.get(name))
                    .filter(|value| !value.is_null()),
            );
        }
    }
    set(
        &mut result,
        "hint",
        source
            .and_then(|value| value.get("hint"))
            .or_else(|| live.and_then(|value| value.get("hint"))),
    );
    (!result.is_empty()).then_some(Value::Object(result))
}

fn is_plain(content: &RunContent) -> bool {
    matches!(content, RunContent::Text { .. })
}

fn hyperlink_children(link: &Hyperlink) -> &[InlineNode] {
    link.structured_children
        .as_deref()
        .unwrap_or(&link.children)
}

fn has_tracked_content(content: &[InlineNode]) -> bool {
    let mut pending: Vec<_> = content.iter().collect();
    while let Some(child) = pending.pop() {
        match child {
            InlineNode::Tracked(_) => return true,
            InlineNode::Hyperlink(link) => pending.extend(hyperlink_children(link)),
            InlineNode::InlineSdt(control) => pending.extend(&control.content),
            _ => {}
        }
    }
    false
}

fn field_hyperlink_width(link: &Hyperlink) -> usize {
    hyperlink_children(link)
        .iter()
        .map(|child| match child {
            InlineNode::Run(run) => run
                .content
                .iter()
                .map(|content| match content {
                    RunContent::Text { text, .. } => text.chars().count(),
                    RunContent::Symbol { char: hex, .. } => usize::from(
                        u32::from_str_radix(hex, 16)
                            .ok()
                            .and_then(char::from_u32)
                            .is_some(),
                    ),
                    RunContent::Break { break_type, .. } => {
                        usize::from(matches!(break_type.as_deref(), None | Some("textWrapping")))
                    }
                    RunContent::Tab
                    | RunContent::SoftHyphen
                    | RunContent::NoBreakHyphen
                    | RunContent::FootnoteRef { .. }
                    | RunContent::EndnoteRef { .. }
                    | RunContent::CommentReference { .. }
                    | RunContent::Drawing { .. }
                    | RunContent::Shape { .. }
                    | RunContent::HorizontalRule { .. }
                    | RunContent::Chart { .. }
                    | RunContent::OpaqueDrawing { .. } => 1,
                    _ => 0,
                })
                .sum::<usize>(),
            InlineNode::SimpleField(_) | InlineNode::ComplexField(_) | InlineNode::Math(_) => 1,
            InlineNode::InlineSdt(control) => usize::from(has_tracked_content(&control.content)),
            _ => 0,
        })
        .sum()
}

/// [`crate::seed::linked_page_reference`] of the inlines themselves: the index of the run its
/// result shows and how many runs it takes.
fn linked_page_reference(children: &[InlineNode]) -> Option<(usize, usize)> {
    let mut code = String::new();
    let mut shown: Option<(usize, &Option<TextFormatting>)> = None;
    let mut stage = "";
    for (index, child) in children.iter().enumerate() {
        let InlineNode::Run(run) = child else {
            return None;
        };
        if run
            .property_changes
            .as_ref()
            .is_some_and(|changes| !changes.is_empty())
            || !run.direction_scopes.is_empty()
        {
            return None;
        }
        for content in &run.content {
            match (stage, content) {
                (
                    "",
                    RunContent::FieldChar {
                        char_type,
                        form_data: None,
                        ..
                    },
                ) if char_type == "begin" => {
                    stage = "begin";
                }
                ("begin", RunContent::InstrText { text }) => code.push_str(text),
                ("begin", RunContent::FieldChar { char_type, .. }) if char_type == "separate" => {
                    stage = "separate";
                }
                ("separate", RunContent::Text { text, .. }) if !text.is_empty() => {
                    let (_, formatting) = shown.get_or_insert((index, &run.formatting));
                    if **formatting != run.formatting {
                        return None;
                    }
                }
                ("separate", RunContent::FieldChar { char_type, .. }) if char_type == "end" => {
                    stage = "end";
                }
                _ => return None,
            }
        }
        match stage {
            "" => return None,
            "end" => {
                let (shown, _) = shown?;
                return (docx_parse::parse_field_type(&code) == "PAGEREF")
                    .then_some((shown, index + 1));
            }
            _ => {}
        }
    }
    None
}

fn source_runs(paragraph: &Paragraph) -> Vec<SourceRun<'_>> {
    fn inline_run<'a>(node: &'a InlineNode, runs: &mut Vec<SourceRun<'a>>) {
        let units = match node {
            InlineNode::Run(run) => {
                let mut text = String::new();
                for entry in &run.content {
                    match entry {
                        RunContent::Text { text: entry, .. }
                        | RunContent::InstrText { text: entry } => {
                            text.push_str(entry);
                        }
                        RunContent::Symbol { char, .. } => text.push_str(char),
                        RunContent::Tab => text.push('\t'),
                        RunContent::SoftHyphen => text.push('\u{ad}'),
                        RunContent::NoBreakHyphen => text.push('\u{2011}'),
                        RunContent::Break { break_type, .. }
                            if matches!(break_type.as_deref(), None | Some("textWrapping")) =>
                        {
                            text.push('\u{fffc}');
                        }
                        RunContent::FootnoteRef { .. }
                        | RunContent::EndnoteRef { .. }
                        | RunContent::CommentReference { .. }
                        | RunContent::Drawing { .. }
                        | RunContent::Shape { .. }
                        | RunContent::HorizontalRule { .. }
                        | RunContent::Chart { .. }
                        | RunContent::OpaqueDrawing { .. } => text.push('\u{fffc}'),
                        _ => {}
                    }
                }
                runs.push((text, run.formatting.as_ref()));
                return;
            }
            InlineNode::Hyperlink(link) => {
                let children = link.structured_children.as_ref().unwrap_or(&link.children);
                let mut index = 0;
                while let Some(child) = children.get(index) {
                    if let Some((shown, covered)) = linked_page_reference(&children[index..])
                        && let Some(InlineNode::Run(shown)) = children.get(index + shown)
                    {
                        runs.push(("\u{fffc}".to_owned(), shown.formatting.as_ref()));
                        index += covered;
                        continue;
                    }
                    if matches!(
                        child,
                        InlineNode::Run(_)
                            | InlineNode::BookmarkStart(_)
                            | InlineNode::BookmarkEnd(_)
                            | InlineNode::RawXml(_)
                    ) {
                        inline_run(child, runs);
                    }
                    index += 1;
                }
                return;
            }
            InlineNode::InlineSdt(control) => {
                for child in &control.content {
                    inline_run(child, runs);
                }
                return;
            }
            InlineNode::Tracked(track) => {
                for child in &track.content {
                    inline_run(child, runs);
                }
                return;
            }
            InlineNode::ComplexField(field)
                if !crate::seed::numeric_field_instruction(&field.instruction) =>
            {
                1 + [&field.structured_code, &field.structured_result]
                    .into_iter()
                    .flatten()
                    .flat_map(|content| content.inline.iter().flatten())
                    .map(|node| match node {
                        InlineNode::Hyperlink(link) => field_hyperlink_width(link),
                        InlineNode::SimpleField(_) => 1,
                        _ => 0,
                    })
                    .sum::<usize>()
            }
            InlineNode::SimpleField(_) | InlineNode::ComplexField(_) | InlineNode::Math(_) => 1,
            InlineNode::RawXml(raw)
                if crate::seed::kept_word_inline(&raw.xml)
                    && !raw.xml.trim_end().ends_with("/>") =>
            {
                1
            }
            _ => 0,
        };
        runs.push(("\u{fffc}".repeat(units), None));
    }

    let mut runs = Vec::new();
    for content in &paragraph.content {
        match content {
            ParagraphContent::Inline(node) => inline_run(node, &mut runs),
            ParagraphContent::Tracked(track) => {
                for child in &track.content {
                    inline_run(child, &mut runs);
                }
            }
            _ => runs.push((String::new(), None)),
        }
    }
    runs
}

pub(super) struct MappedSourceRuns<'a> {
    sources: Vec<SourceRun<'a>>,
    spans: Vec<SourceSpan>,
    live: Vec<char>,
}

impl<'a> MappedSourceRuns<'a> {
    pub(super) fn new(authored: &'a AuthoredRuns<'_>, live: Vec<char>) -> Self {
        let sources = authored.sources(|| live.iter().collect());
        let original = sources
            .iter()
            .flat_map(|(text, _)| text.chars())
            .collect::<Vec<_>>();
        let spans = source_spans(&sources, &original, &live);
        Self {
            sources,
            spans,
            live,
        }
    }

    pub(super) fn slice(&self, range: Range<usize>) -> Vec<SourceRun<'a>> {
        let first = self
            .spans
            .partition_point(|span| span.range.end <= range.start);
        self.spans[first..]
            .iter()
            .take_while(|span| span.range.start < range.end)
            .map(|span| {
                let start = range.start.max(span.range.start);
                let end = range.end.min(span.range.end);
                (
                    self.live[start..end].iter().collect(),
                    self.sources[span.index].1,
                )
            })
            .collect()
    }
}

fn marks_key(key: Option<&str>) -> Result<Properties, ProjectionError> {
    let mut attrs = Properties::new();
    let mut remaining = key.unwrap_or_default().trim_start_matches('|');
    while !remaining.is_empty() {
        let (name, json) = remaining
            .split_once(':')
            .filter(|(name, _)| !name.is_empty() && !name.contains('|'))
            .ok_or_else(|| ProjectionError::InvalidInput("invalid original run mark".to_owned()))?;
        let (value, rest) =
            crate::json_tree::parse_prefix(json).map_err(ProjectionError::InvalidInput)?;
        let Value::Object(value) = value.into_value() else {
            return Err(ProjectionError::InvalidInput(
                "original run mark must be an object".to_owned(),
            ));
        };
        let rest = rest.trim_start_matches([' ', '\t', '\r', '\n']);
        remaining = if rest.is_empty() {
            rest
        } else {
            rest.strip_prefix('|')
                .map(|rest| rest.trim_start_matches('|'))
                .ok_or_else(|| {
                    ProjectionError::InvalidInput("invalid original run mark separator".to_owned())
                })?
        };
        match name {
            "comment" | "footnoteRef" => continue,
            name if BOOLEAN_MARKS.contains(&name) => {
                set(&mut attrs, name, Some(&Value::Bool(true)))
            }
            "boldCs" | "italicCs" => set(&mut attrs, name, value.get("value")),
            "highlight" => set(&mut attrs, name, value.get("color")),
            "rPrChange" => set(&mut attrs, name, value.get("changes")),
            "directionScopes" => set(&mut attrs, name, value.get("scopes")),
            "insertion" | "deletion" => continue,
            _ => {
                let mut value = Value::Object(value);
                let mut pending = vec![&mut value];
                while let Some(value) = pending.pop() {
                    match value {
                        Value::Object(fields) => {
                            fields.retain(|_, value| !value.is_null());
                            pending.extend(fields.values_mut());
                        }
                        Value::Array(entries) => pending.extend(entries),
                        _ => {}
                    }
                }
                attrs.insert(name.to_owned(), value);
            }
        }
    }
    Ok(attrs)
}

fn properties_equal(left: &Properties, right: &Properties) -> bool {
    left.len() == right.len()
        && left
            .iter()
            .all(|(key, value)| same_option(Some(value), right.get(key)))
}

fn restore(
    story: &mut StoryPosition<'_>,
    boundaries: &[OriginalBoundary],
    sources: &[(String, Option<&TextFormatting>)],
    text: &str,
    items: &[(&str, &Attrs)],
    attrs: &[Properties],
) -> Result<Option<Vec<ParagraphContent>>, ProjectionError> {
    if boundaries.is_empty()
        || boundaries.iter().any(|boundary| {
            boundary
                .breaks
                .as_ref()
                .is_some_and(|breaks| !breaks.is_empty())
                || boundary
                    .note_marks
                    .as_ref()
                    .is_some_and(|marks| !marks.is_empty())
        })
        || text
            != boundaries
                .iter()
                .map(|boundary| boundary.text.as_str())
                .collect::<String>()
    {
        return Ok(None);
    }
    let source_matches = sources.len() == boundaries.len()
        && sources
            .iter()
            .zip(boundaries)
            .all(|((text, _), boundary)| text == &boundary.text);
    let mut current = items.iter().zip(attrs).peekable();
    let mut consumed = 0;
    let mut result = Vec::with_capacity(boundaries.len());
    for (index, boundary) in boundaries.iter().enumerate() {
        let expected = marks_key(boundary.marks_key.as_deref())?;
        let mut remaining = boundary.text.encode_utf16().count();
        while remaining != 0 {
            let Some(((text, _), attrs)) = current.peek() else {
                return Ok(None);
            };
            let filtered: Properties = attrs
                .iter()
                .filter(|(key, _)| !matches!(key.as_str(), "hyperlink" | "ins" | "del"))
                .map(|(key, value)| (key.clone(), value.clone()))
                .collect();
            if !properties_equal(&expected, &filtered) {
                return Ok(None);
            }
            let len = text.encode_utf16().count();
            let used = remaining.min(len - consumed);
            remaining -= used;
            consumed += used;
            if consumed == len {
                current.next();
                consumed = 0;
            }
        }
        let mut formatting = boundary.formatting.clone().unwrap_or_default();
        if source_matches {
            let source = sources[index].1;
            formatting.font_family = source.and_then(|source| source.font_family.clone());
            formatting.language = source.and_then(|source| source.language.clone());
        }
        let content = run_content(&boundary.text, &direct(&expected));
        if !content.iter().all(is_plain) {
            return Ok(None);
        }
        result.push(inline(Run {
            node_type: RunType::Run,
            formatting: (formatting != TextFormatting::default()).then_some(formatting),
            property_changes: boundary.property_changes.clone(),
            content,
            direction_scopes: decode(expected.get("directionScopes"))?.unwrap_or_default(),
        }));
    }
    if current.next().is_some() {
        return Ok(None);
    }
    for boundary in boundaries {
        if boundary.property_changes.is_some() {
            story.defer_here(ProjectionFamily::Markers, "rPrChange");
        }
    }
    Ok(Some(result))
}

struct SourceSpan {
    range: Range<usize>,
    index: usize,
    changed: bool,
    previous_changed: Option<usize>,
}

fn source_spans(
    sources: &[(String, Option<&TextFormatting>)],
    original: &[char],
    live: &[char],
) -> Vec<SourceSpan> {
    if sources.is_empty() {
        return Vec::new();
    }
    let regions = source_text_matches(original, live);
    let mut matches = regions.iter().peekable();
    let mut original_end = 0;
    let mut live_end = 0;
    let mut mapped = |offset| {
        if offset == 0 {
            return 0;
        }
        while let Some(region) = matches.peek() {
            if offset < region.old.start {
                return if offset == original_end {
                    live_end
                } else {
                    region.new.start
                };
            }
            if offset <= region.old.end {
                return region.new.start + offset - region.old.start;
            }
            original_end = region.old.end;
            live_end = region.new.end;
            matches.next();
        }
        if offset == original_end {
            live_end
        } else {
            live.len()
        }
    };

    let mut old_start = 0;
    let mut start = 0;
    let mut previous_changed = None;
    let mut spans = Vec::new();
    for (index, (text, _)) in sources.iter().enumerate() {
        let old_end = old_start + text.chars().count();
        let end = if index + 1 == sources.len() {
            live.len()
        } else {
            mapped(old_end)
        };
        let changed = original[old_start..old_end] != live[start..end];
        if start != end {
            spans.push(SourceSpan {
                range: start..end,
                index,
                changed,
                previous_changed,
            });
        }
        if !changed || start != end {
            previous_changed = changed.then_some(index);
        }
        old_start = old_end;
        start = end;
    }
    spans
}

struct TextMatch {
    old: Range<usize>,
    new: Range<usize>,
}

const MATCH_BUDGET: usize = 1 << 20;

/// The equal regions of `original` and `current`, matched as `yrsToDocument` matches source runs;
/// past [`MATCH_BUDGET`] steps an unmatched middle is left as replaced.
fn source_text_matches(original: &[char], current: &[char]) -> Vec<TextMatch> {
    fn visit(
        before: &[char],
        after: &[char],
        source: usize,
        live: usize,
        matches: &mut Vec<TextMatch>,
        budget: &mut usize,
    ) {
        let shorter = before.len().min(after.len());
        let prefix = before
            .iter()
            .zip(after)
            .take_while(|(left, right)| left == right)
            .count();
        if prefix > 0 {
            matches.push(TextMatch {
                old: source..source + prefix,
                new: live..live + prefix,
            });
        }
        let suffix = before[prefix..]
            .iter()
            .rev()
            .zip(after[prefix..].iter().rev())
            .take(shorter - prefix)
            .take_while(|(left, right)| left == right)
            .count();
        let old_middle = &before[prefix..before.len() - suffix];
        let new_middle = &after[prefix..after.len() - suffix];
        if !old_middle.is_empty()
            && !new_middle.is_empty()
            && let Some((x, y)) = edit_midpoint(old_middle, new_middle, budget)
            && (x > 0 || y > 0)
            && (x < old_middle.len() || y < new_middle.len())
        {
            visit(
                &old_middle[..x],
                &new_middle[..y],
                source + prefix,
                live + prefix,
                matches,
                budget,
            );
            visit(
                &old_middle[x..],
                &new_middle[y..],
                source + prefix + x,
                live + prefix + y,
                matches,
                budget,
            );
        }
        if suffix > 0 {
            let (old_end, new_end) = (source + before.len(), live + after.len());
            matches.push(TextMatch {
                old: old_end - suffix..old_end,
                new: new_end - suffix..new_end,
            });
        }
    }

    let mut matches = Vec::new();
    let mut budget = MATCH_BUDGET;
    visit(original, current, 0, 0, &mut matches, &mut budget);
    matches
}

fn edit_scratch_size(old_len: isize, new_len: isize, budget: usize) -> Option<(isize, usize)> {
    // At distance d the two buffers use 4d + 6 slots, and the walk needs at least 2d + 1 steps.
    let budget_limit = isize::try_from(budget.checked_sub(7)? / 6).ok()?;
    let limit = ((old_len + new_len + 1) / 2).min(budget_limit);
    Some((limit, (2 * limit + 3) as usize))
}

fn edit_midpoint(
    original: &[char],
    current: &[char],
    budget: &mut usize,
) -> Option<(usize, usize)> {
    let (old_len, new_len) = (original.len() as isize, current.len() as isize);
    let (limit, width) = edit_scratch_size(old_len, new_len, *budget)?;
    let offset = limit + 1;
    let scratch_width = 2 * width;
    *budget = budget.checked_sub(scratch_width)?;
    let mut scratch = Vec::new();
    scratch.try_reserve_exact(scratch_width).ok()?;
    scratch.resize(scratch_width, -1_isize);
    let (forward, backward) = scratch.split_at_mut(width);
    forward[(offset + 1) as usize] = 0;
    backward[(offset + 1) as usize] = 0;
    let delta = old_len - new_len;
    let odd = delta % 2 != 0;
    let at = |values: &[isize], index: isize| {
        usize::try_from(index)
            .ok()
            .and_then(|index| values.get(index).copied())
    };
    let (mut forward_start, mut forward_end, mut backward_start, mut backward_end) = (0, 0, 0, 0);
    for distance in 0..=limit {
        let mut diagonal = -distance + forward_start;
        while diagonal <= distance - forward_end {
            let index = (offset + diagonal) as usize;
            let mut x = if diagonal == -distance
                || (diagonal != distance && forward[index - 1] < forward[index + 1])
            {
                forward[index + 1]
            } else {
                forward[index - 1] + 1
            };
            let mut y = x - diagonal;
            let start = x;
            while x < old_len && y < new_len && original[x as usize] == current[y as usize] {
                x += 1;
                y += 1;
            }
            *budget = budget.checked_sub(1 + (x - start) as usize)?;
            forward[index] = x;
            if x > old_len {
                forward_end += 2;
            } else if y > new_len {
                forward_start += 2;
            } else if odd
                && let Some(reached) = at(backward, offset + delta - diagonal)
                && reached >= 0
                && x >= old_len - reached
            {
                return Some((x as usize, y as usize));
            }
            diagonal += 2;
        }
        let mut diagonal = -distance + backward_start;
        while diagonal <= distance - backward_end {
            let index = (offset + diagonal) as usize;
            let mut x = if diagonal == -distance
                || (diagonal != distance && backward[index - 1] < backward[index + 1])
            {
                backward[index + 1]
            } else {
                backward[index - 1] + 1
            };
            let mut y = x - diagonal;
            let start = x;
            while x < old_len
                && y < new_len
                && original[(old_len - x - 1) as usize] == current[(new_len - y - 1) as usize]
            {
                x += 1;
                y += 1;
            }
            *budget = budget.checked_sub(1 + (x - start) as usize)?;
            backward[index] = x;
            if x > old_len {
                backward_end += 2;
            } else if y > new_len {
                backward_start += 2;
            } else if !odd
                && let Some(start) = at(forward, offset + delta - diagonal)
                && start >= 0
                && start >= old_len - x
            {
                return Some((start as usize, (start - delta + diagonal) as usize));
            }
            diagonal += 2;
        }
    }
    None
}

pub(crate) fn run_content(text: &str, formatting: &Properties) -> Vec<RunContent> {
    let fonts: Vec<_> = ["ascii", "hAnsi", "eastAsia", "cs"]
        .into_iter()
        .filter_map(|slot| {
            formatting
                .get("fontFamily")?
                .get(slot)?
                .as_str()
                .filter(|font| !font.is_empty())
        })
        .collect();
    let symbol_font = fonts
        .first()
        .filter(|first| fonts.iter().all(|font| font == *first));
    let mut pending = String::new();
    let mut content = Vec::new();
    for char in text.chars() {
        let node = match char {
            '\u{ad}' => RunContent::SoftHyphen,
            '\u{2011}' => RunContent::NoBreakHyphen,
            '\u{f000}'..='\u{f8ff}' if symbol_font.is_some() => RunContent::Symbol {
                font: symbol_font.expect("symbol font exists").to_string(),
                char: format!("{:04X}", u32::from(char)),
            },
            _ => {
                pending.push(char);
                continue;
            }
        };
        if !pending.is_empty() {
            content.push(RunContent::Text {
                text: std::mem::take(&mut pending),
                preserve_space: None,
            });
        }
        content.push(node);
    }
    if !pending.is_empty() {
        content.push(RunContent::Text {
            text: pending,
            preserve_space: None,
        });
    }
    content
}

fn append(target: &mut Run, source: Run) {
    for entry in source.content {
        match (target.content.last_mut(), entry) {
            (Some(RunContent::Text { text, .. }), RunContent::Text { text: next, .. }) => {
                text.push_str(&next)
            }
            (_, entry) => target.content.push(entry),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn complex_field_source_span_includes_projected_hyperlink_text() {
        let paragraph: Paragraph = serde_json::from_value(json!({
            "type": "paragraph",
            "content": [{
                "type": "complexField",
                "instruction": "IF",
                "fieldType": "IF",
                "fieldCode": [],
                "fieldResult": [],
                "structuredResult": {"inline": [{
                    "type": "hyperlink",
                    "children": [{
                        "type": "run",
                        "content": [{"type": "text", "text": "AB"}],
                    }],
                }]},
            }],
        }))
        .unwrap();
        assert_eq!(source_runs(&paragraph), [("\u{fffc}".repeat(3), None)]);
    }

    #[test]
    fn a_linked_page_reference_is_the_one_the_seed_finds() {
        let run = |content: Value| json!({"type": "run", "content": content});
        let mark = |kind: &str| json!({"type": "fieldChar", "charType": kind});
        let code = |text: &str| json!({"type": "instrText", "text": text});
        let text = |text: &str| json!({"type": "text", "text": text});
        let [begin, separate, end] = ["begin", "separate", "end"].map(mark);
        let plain = [
            run(json!([begin])),
            run(json!([code(" PAGE")])),
            run(json!([code("REF One \\h ")])),
            run(json!([separate])),
            run(json!([text("4")])),
            run(json!([text("2")])),
            run(json!([end])),
        ];
        let with = |at: usize, value: Value| {
            let mut runs = plain.to_vec();
            runs[at] = value;
            runs
        };
        let set = |at: usize, key: &str, value: Value| {
            let mut run = plain[at].clone();
            run[key] = value;
            with(at, run)
        };
        let whole = json!([begin, code("PAGEREF One"), separate, text("7"), end]);
        let form = json!([{"type": "fieldChar", "charType": "begin", "formData": {}}]);
        let mut last_bold = set(5, "formatting", json!({"bold": true}));
        let both_bold = {
            let mut runs = last_bold.clone();
            runs[4]["formatting"] = json!({"bold": true});
            runs
        };
        last_bold.push(run(json!([text("behind")])));
        for (runs, expected) in [
            (plain.to_vec(), Some((4, 7))),
            (vec![run(whole), run(json!([text("behind")]))], Some((0, 1))),
            (both_bold, Some((4, 7))),
            (last_bold, None),
            (with(0, run(form)), None),
            (with(0, run(json!([]))), None),
            (with(1, run(json!([code(" SE")]))), None),
            (with(4, run(json!([{"type": "tab"}]))), None),
            (with(4, run(json!([text("")]))), None),
            (with(4, json!({"type": "bookmarkEnd", "id": 1})), None),
            (
                set(1, "directionScopes", json!([{"kind": "dir", "id": 1}])),
                None,
            ),
            (plain[..6].to_vec(), None),
        ] {
            let nodes: Vec<InlineNode> =
                serde_json::from_value(Value::Array(runs.clone())).unwrap();
            let seeded = crate::seed::linked_page_reference(&runs);
            assert_eq!(seeded.map(|(_, shown, count)| (shown, count)), expected);
            assert_eq!(linked_page_reference(&nodes), expected, "{runs:?}");
        }
    }

    #[test]
    fn restores_run_boundaries_with_nested_null_mark_fields() {
        let boundary = OriginalBoundary {
            text: "A".to_owned(),
            marks_key: Some(
                r#"underline:{"style":"single","color":{"rgb":"FF0000","theme":null}}"#.to_owned(),
            ),
            formatting: None,
            breaks: None,
            note_marks: None,
            property_changes: None,
        };
        let attrs = json!({"underline":{"style":"single","color":{"rgb":"FF0000"}}});
        assert!(
            restore(
                &mut StoryPosition::default(),
                &[boundary],
                &[],
                "A",
                &[("A", &Attrs::new())],
                &[attrs.as_object().unwrap().clone()],
            )
            .unwrap()
            .is_some()
        );
    }

    #[test]
    fn source_text_matching_stops_at_its_budget() {
        let original: Vec<char> = format!("x{}y", "a".repeat(200_000)).chars().collect();
        let current: Vec<char> = format!("x{}y", "b".repeat(200_000)).chars().collect();
        let matches = source_text_matches(&original, &current);
        let ranges: Vec<_> = matches
            .iter()
            .map(|m| (m.old.clone(), m.new.clone()))
            .collect();
        assert_eq!(ranges, [(0..1, 0..1), (200_001..200_002, 200_001..200_002)]);
    }

    #[test]
    fn repro_m5_edit_midpoint_bounds_scratch_by_budget() {
        let len = 262_144;
        let mut budget = 32;
        let (_, width) = edit_scratch_size(len, len, budget).unwrap();
        assert!(2 * width * size_of::<isize>() <= 4096);
        assert_eq!(edit_scratch_size(len, len, 0), None);

        let original = vec!['a'; len as usize];
        let current = vec!['b'; original.len()];
        assert_eq!(edit_midpoint(&original, &current, &mut budget), None);
    }

    #[test]
    fn read1_u4_charges_both_scratch_buffers_to_the_match_budget() {
        let mut budget = 20;
        let (_, width) = edit_scratch_size(1, 1, budget).unwrap();
        assert!(edit_midpoint(&['a'], &['b'], &mut budget).is_some());
        assert!(budget <= 20 - 2 * width);
        assert_eq!(edit_midpoint(&['a'], &['b'], &mut 6), None);
    }
}
