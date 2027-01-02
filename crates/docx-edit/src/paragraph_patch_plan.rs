use std::cell::{Cell, OnceCell};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::rc::Rc;

use docx_parse::StructuredFieldContent;
use docx_parse::content_control::{checkbox_glyph, checkbox_showing, is_checkbox, set_checkbox};
use docx_parse::paragraph_patch::{
    AtomEditV1, AttrDeltaV1, Attrs, DonorV1, InheritanceStateV1, InheritanceV1, InsertedTextV1,
    LegacyParagraphV1, ParagraphPatchV1, PatchErrorCode, RunEditV1, SeedV1, SlotV1, TextEditV1,
    UnitV1, canonical_json_v1, result_sha256, unit_sha256,
};
use docx_parse::serializer::ParagraphPatchSource;
use serde_json::{Value, json};
use yrs::Any;

use crate::provenance::Proof;
use crate::{SegmentContent, StorySegment};

#[derive(Clone, Copy)]
pub(crate) struct PatchContext<'a> {
    pub ordinal: u32,
    pub package_depth: usize,
    pub session_key: &'a str,
    pub story: &'a str,
    pub metadata: Option<&'a crate::seed::SourceMetadata>,
    pub source_paragraph: Option<&'a dyn Fn() -> Option<&'a str>>,
    pub source: Option<&'a crate::identity::SourceIndex>,
    pub stale_inheritance: bool,
    pub seeded_markers: &'a [(u32, String, bool)],
    pub live_markers: &'a [(u32, String, bool)],
    pub page_numbers: &'a [Range<u32>],
    /// Whether ticked checkboxes are planned in place; otherwise their paragraph is written anew.
    pub checkboxes: bool,
    /// Whether the part holds a mark that a line written on its own may leave twice or nowhere.
    pub loose_marks: Option<&'a dyn Fn() -> bool>,
    /// Whether the save may also write the story's next paragraph, or adds or removes one.
    pub next_changes: Option<&'a dyn Fn() -> bool>,
    /// Whether the save changes a table of the part.
    pub tables_change: bool,
    /// Whether the part holds permission ranges.
    pub permissions: bool,
}

impl PatchContext<'_> {
    /// Whether the paragraph is not to be saved on its own. A mark of it may stand in the file
    /// twice or nowhere then: the model keeps a page or column break with the next paragraph, and a
    /// comment's reference with the end of its range. Beside a changed table, a line with a field
    /// saved so writes the whole part from the model.
    pub(crate) fn stays_with_the_part(&self) -> bool {
        self.tables_change
            || self
                .source_paragraph
                .and_then(|source| source())
                .is_some_and(|xml| {
                    (docx_parse::serializer::holds_break(xml)
                        && self.next_changes.is_some_and(|changes| changes()))
                        || crate::identity::splits_comment(xml)
                })
    }

    /// Whether the save changes a table and the paragraph holds field characters: saved on its own
    /// then, it writes the whole part from the model.
    fn splices_no_field(&self) -> bool {
        self.tables_change
            && (self.source_paragraph)
                .and_then(|source| source())
                .is_none_or(|xml| xml.contains("fldChar"))
    }

    fn legacy(&self, code: PatchErrorCode, detail: impl Into<String>) -> LegacyParagraphV1 {
        LegacyParagraphV1 {
            ordinal: self.ordinal,
            code,
            detail: detail.into(),
            front: None,
        }
    }

    fn restyle(&self, detail: &str) -> LegacyParagraphV1 {
        self.legacy(
            PatchErrorCode::UnsupportedStructure,
            format!("restyle: {detail}"),
        )
    }

    fn paragraph_inheritance(&self, properties: &Attrs, direct_num_pr: Option<&Value>) -> Attrs {
        let Some(metadata) = self.metadata else {
            return Attrs::new();
        };
        let style = properties.get("pStyle").and_then(Value::as_str);
        let styles = metadata.story_styles(self.story);
        normalize(styles.paragraph_defaults(style, direct_num_pr))
    }

    fn plain_style_supported(&self, properties: &Attrs) -> bool {
        match (self.metadata, self.source) {
            (Some(metadata), Some(source)) => metadata.plain_patch_style_supported(
                self.story,
                properties.get("pStyle").and_then(Value::as_str),
                source,
            ),
            _ => false,
        }
    }
}

const CARRIERS: &[&str] = &[
    "_originalFormatting",
    "_originalRunBoundaries",
    "defaultTextFormatting",
    "spacingExplicit",
    "bookmarks",
];

struct Snapshot {
    units: Vec<UnitV1>,
    properties: Attrs,
    carriers: Attrs,
    carried_properties: BTreeSet<String>,
    run_carriers: Vec<Rc<Attrs>>,
}

fn attrs(values: &BTreeMap<String, Any>) -> Result<Attrs, String> {
    fn finite(value: &Any) -> bool {
        match value {
            Any::Number(value) => value.is_finite(),
            Any::Array(values) => values.iter().all(finite),
            Any::Map(values) => values.values().all(finite),
            Any::Undefined => false,
            _ => true,
        }
    }
    values
        .iter()
        .map(|(key, value)| {
            if !finite(value) {
                return Err(format!("key:{key} non-JSON value"));
            }
            serde_json::to_value(value)
                .map(|value| (key.clone(), wire_value(value)))
                .map_err(|error| format!("key:{key} {error}"))
        })
        .collect()
}

fn normalize(attrs: Attrs) -> Attrs {
    attrs
        .into_iter()
        .map(|(key, value)| (key, wire_value(value)))
        .collect()
}

fn wire_value(value: Value) -> Value {
    match value {
        Value::Number(number) => {
            // Hash the number representation that survives the JavaScript transport.
            let number = number.as_f64().expect("finite JSON number");
            serde_json::from_str(ryu_js::Buffer::new().format(number)).expect("finite JSON number")
        }
        Value::Array(values) => Value::Array(values.into_iter().map(wire_value).collect()),
        Value::Object(values) => Value::Object(
            values
                .into_iter()
                .map(|(key, value)| (key, wire_value(value)))
                .collect(),
        ),
        value => value,
    }
}

fn snapshot(segments: &[StorySegment]) -> Result<Snapshot, String> {
    let mut units = Vec::new();
    let mut properties = Attrs::new();
    let mut carriers = Attrs::new();
    let mut carried_properties = BTreeSet::new();
    let mut run_carriers = Vec::new();
    for segment in segments {
        let mut attributes = attrs(&segment.attributes)?;
        let mut derived = Attrs::new();
        for key in ["textColor", "underline"] {
            if let Some(value) = attributes.get_mut(key).and_then(Value::as_object_mut)
                && let Some(flag) = value.remove("inheritedHyperlink")
            {
                if !flag.is_boolean() {
                    return Err(format!("key:{key}.inheritedHyperlink"));
                }
                derived.insert(key.to_owned(), flag);
            }
        }
        let count = match &segment.content {
            SegmentContent::Text(text) => text.chars().count(),
            SegmentContent::OtherEmbed { .. } => 1,
            SegmentContent::Pilcrow(_) => 0,
        };
        run_carriers.extend(std::iter::repeat_n(Rc::new(derived), count));
        match &segment.content {
            SegmentContent::Text(text) => push_text(&mut units, text, &attributes),
            SegmentContent::OtherEmbed { kind, payload } => units.push(UnitV1::Atom {
                atom_kind: kind.clone(),
                payload: attrs(payload)?,
                attrs: attributes,
            }),
            SegmentContent::Pilcrow(pilcrow) => {
                properties = attrs(&pilcrow.values)?;
                properties.remove(crate::list_definitions::LIST_LEVEL_INDENTS);
                if let Some(original) = properties
                    .get("_originalFormatting")
                    .and_then(Value::as_object)
                {
                    let carried: Vec<_> = original
                        .iter()
                        .filter(|(key, _)| {
                            para_key(std::slice::from_ref(*key))
                                || matches!(key.as_str(), "pStyle" | "numPr")
                        })
                        .map(|(key, value)| (key.clone(), value.clone()))
                        .collect();
                    for (key, value) in carried {
                        properties.entry(key.clone()).or_insert_with(|| {
                            carried_properties.insert(key);
                            value
                        });
                    }
                }
                for &key in CARRIERS {
                    if let Some(value) = properties.remove(key) {
                        carriers.insert(key.to_owned(), value);
                    }
                }
                if !attributes.is_empty() {
                    carriers.insert("pilcrowAttrs".to_owned(), json!(attributes));
                }
            }
        }
    }
    Ok(Snapshot {
        units,
        properties,
        carriers,
        carried_properties,
        run_carriers,
    })
}

fn push_text(units: &mut Vec<UnitV1>, text: &str, attrs: &Attrs) {
    if text.is_empty() {
        return;
    }
    if let Some(UnitV1::Text {
        text: previous,
        attrs: previous_attrs,
    }) = units.last_mut()
        && previous_attrs == attrs
    {
        previous.push_str(text);
    } else {
        units.push(UnitV1::Text {
            text: text.to_owned(),
            attrs: attrs.clone(),
        });
    }
}

#[derive(Clone, Copy, PartialEq)]
enum RunRules {
    Full,
    Basic,
}

impl RunRules {
    fn run_key(self) -> fn(&[String]) -> bool {
        match self {
            Self::Full => run_key,
            Self::Basic => basic_run_key,
        }
    }
}

fn basic_run_key(path: &[String]) -> bool {
    path.first().is_none_or(|key| key != "characterSpacing") && run_key(path)
}

fn run_key(path: &[String]) -> bool {
    let Some(key) = path.first().map(String::as_str) else {
        return false;
    };
    let children: Option<&[&str]> = match key {
        "bold" | "italic" | "boldCs" | "italicCs" | "superscript" | "subscript" | "allCaps"
        | "smallCaps" | "hidden" | "doubleStrike" => None,
        "underline" => Some(&["style", "color"]),
        "strike" => Some(&["double"]),
        "textColor" => Some(&["rgb", "themeColor", "themeTint", "themeShade"]),
        "highlight" => Some(&["color"]),
        "fontSize" => Some(&["size", "sizeCs"]),
        "language" => Some(&["latin", "val", "eastAsia", "bidi"]),
        "characterSpacing" => Some(&["spacing", "position", "scale", "kerning"]),
        "typography" => Some(&["ligatures", "contextualAlternates"]),
        "fontFamily" => Some(&[
            "ascii",
            "hAnsi",
            "eastAsia",
            "cs",
            "asciiTheme",
            "hAnsiTheme",
            "eastAsiaTheme",
            "csTheme",
        ]),
        _ => return false,
    };
    path.len() == 1
        || (path.len() == 2 && children.is_some_and(|keys| keys.contains(&path[1].as_str())))
}

fn para_key_or_style(path: &[String]) -> bool {
    para_key(path) || (path.len() == 1 && path[0] == "pStyle")
}

fn restyle_key(path: &[String]) -> bool {
    para_key_or_style(path) || path.first().is_some_and(|key| key == "borders")
}

fn para_key(path: &[String]) -> bool {
    let Some(key) = path.first().map(String::as_str) else {
        return false;
    };
    match key {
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
        | "indentLeftChars"
        | "indentRightChars"
        | "indentFirstLineChars"
        | "hangingIndent"
        | "hangingIndentChars"
        | "keepNext"
        | "keepLines"
        | "widowControl"
        | "pageBreakBefore"
        | "contextualSpacing" => path.len() == 1,
        "language" => {
            path.len() == 1
                || (path.len() == 2
                    && matches!(path[1].as_str(), "latin" | "val" | "eastAsia" | "bidi"))
        }
        _ => false,
    }
}

fn deltas(before: &Attrs, after: &Attrs) -> Vec<AttrDeltaV1> {
    if std::ptr::eq(before, after) || before == after {
        return Vec::new();
    }
    let mut result = Vec::new();
    for key in before.keys().chain(after.keys()).collect::<BTreeSet<_>>() {
        delta_at(
            vec![key.clone()],
            before.get(key),
            after.get(key),
            &mut result,
        );
    }
    result
}

fn delta_at(
    path: Vec<String>,
    before: Option<&Value>,
    after: Option<&Value>,
    result: &mut Vec<AttrDeltaV1>,
) {
    if before == after {
        return;
    }
    let old = before.and_then(Value::as_object);
    let new = after.and_then(Value::as_object);
    if (old.is_some() || before.is_none())
        && !old.is_some_and(|map| map.is_empty())
        && new.is_some_and(|map| !map.is_empty())
    {
        let keys: BTreeSet<_> = old
            .into_iter()
            .flat_map(|map| map.keys())
            .chain(new.into_iter().flat_map(|map| map.keys()))
            .collect();
        if !keys.is_empty() {
            for key in keys {
                let mut child = path.clone();
                child.push(key.clone());
                delta_at(
                    child,
                    old.and_then(|map| map.get(key)),
                    new.and_then(|map| map.get(key)),
                    result,
                );
            }
            return;
        }
    }
    let slot = |value: Option<&Value>| {
        value.map_or(SlotV1::Missing, |value| SlotV1::Present {
            value: value.clone(),
        })
    };
    result.push(AttrDeltaV1 {
        path,
        before: slot(before),
        after: slot(after),
    });
}

fn verify_changes(before: &Attrs, changes: &[AttrDeltaV1], after: &Attrs) -> bool {
    if changes.is_empty() {
        return std::ptr::eq(before, after) || before == after;
    }
    fn lookup<'a>(value: &'a Value, path: &[String]) -> Option<&'a Value> {
        path.iter().try_fold(value, |value, key| value.get(key))
    }
    fn apply(value: &mut Value, path: &[String], slot: &SlotV1, target: Option<&Value>) -> bool {
        let Some(map) = value.as_object_mut() else {
            return false;
        };
        let key = &path[0];
        if path.len() == 1 {
            match slot {
                SlotV1::Missing => {
                    map.remove(key);
                }
                SlotV1::Present { value } => {
                    map.insert(key.clone(), value.clone());
                }
            }
            return true;
        }
        let child = map.entry(key.clone()).or_insert_with(|| json!({}));
        let target = target.and_then(|value| value.get(key));
        if !apply(child, &path[1..], slot, target) {
            return false;
        }
        if target.is_none() && child.as_object().is_some_and(|map| map.is_empty()) {
            map.remove(key);
        }
        true
    }
    let target = json!(after);
    let mut replay = json!(before);
    for delta in changes {
        let expected = match &delta.before {
            SlotV1::Missing => None,
            SlotV1::Present { value } => Some(value),
        };
        if lookup(&replay, &delta.path) != expected
            || !apply(&mut replay, &delta.path, &delta.after, Some(&target))
        {
            return false;
        }
    }
    replay == target
}

#[derive(Clone, Debug, PartialEq)]
enum Content {
    Text(char),
    PageNumber(char),
    Atom(String, Attrs),
}

#[derive(Clone, Debug)]
struct Token {
    content: Content,
    attrs: Rc<Attrs>,
}

fn same_attrs(left: &Rc<Attrs>, right: &Rc<Attrs>) -> bool {
    Rc::ptr_eq(left, right) || left == right
}

impl PartialEq for Token {
    fn eq(&self, other: &Self) -> bool {
        self.content == other.content && same_attrs(&self.attrs, &other.attrs)
    }
}

impl Token {
    fn width(&self) -> u32 {
        match self.content {
            Content::Text(value) | Content::PageNumber(value) => value.len_utf16() as u32,
            Content::Atom(..) => 1,
        }
    }

    fn is_text(&self) -> bool {
        matches!(self.content, Content::Text(_) | Content::PageNumber(_))
    }
}

fn tokens(units: &[UnitV1]) -> Vec<Token> {
    let mut result = Vec::new();
    for unit in units {
        match unit {
            UnitV1::Text { text, attrs } => {
                let attrs = Rc::new(attrs.clone());
                result.extend(text.chars().map(|value| Token {
                    content: Content::Text(value),
                    attrs: Rc::clone(&attrs),
                }));
            }
            UnitV1::Atom {
                atom_kind,
                payload,
                attrs,
            } => result.push(Token {
                content: Content::Atom(atom_kind.clone(), payload.clone()),
                attrs: Rc::new(attrs.clone()),
            }),
        }
    }
    result
}

fn mark_page_numbers(old: &[Token], new: &mut [Token], ranges: &[Range<u32>]) {
    let before = old.iter().map(|token| &token.content);
    if ranges.is_empty() || before.eq(new.iter().map(|token| &token.content)) {
        return;
    }
    // A refreshed number must replace its source run even when some digits match.
    let mut at = 0;
    let mut tokens = new.iter_mut();
    for range in ranges {
        while at < range.end {
            let Some(token) = tokens.next() else { return };
            if at >= range.start
                && let Content::Text(value) = token.content
            {
                token.content = Content::PageNumber(value);
            }
            at += token.width();
        }
    }
}

fn units(tokens: &[Token]) -> Vec<UnitV1> {
    let mut result = Vec::new();
    let mut previous: Option<&Token> = None;
    for token in tokens {
        match &token.content {
            Content::Text(value) | Content::PageNumber(value) => {
                if previous.is_some_and(|old| same_attrs(&old.attrs, &token.attrs))
                    && let Some(UnitV1::Text { text, .. }) = result.last_mut()
                {
                    text.push(*value);
                } else {
                    push_text(&mut result, &value.to_string(), &token.attrs);
                }
            }
            Content::Atom(kind, payload) => result.push(UnitV1::Atom {
                atom_kind: kind.clone(),
                payload: payload.clone(),
                attrs: token.attrs.as_ref().clone(),
            }),
        }
        previous = Some(token);
    }
    result
}

struct Match {
    pair: (usize, usize),
    previous: Option<Rc<Match>>,
}

#[derive(Clone, Default)]
struct Alignment {
    length: usize,
    path: Option<Rc<Match>>,
    ambiguous: bool,
}

impl Alignment {
    fn merge(left: &Self, right: &Self) -> Self {
        if left.length > right.length {
            return left.clone();
        }
        if right.length > left.length {
            return right.clone();
        }
        let same = match (&left.path, &right.path) {
            (None, None) => true,
            (Some(left), Some(right)) => Rc::ptr_eq(left, right),
            _ => false,
        };
        if left.ambiguous || right.ambiguous || !same {
            Self {
                length: left.length,
                path: None,
                ambiguous: true,
            }
        } else {
            left.clone()
        }
    }
}

fn single_run_insertion_alignment(
    before: &Snapshot,
    after: &Snapshot,
    new: &[Token],
) -> Option<Vec<(usize, usize)>> {
    let ([UnitV1::Text { text, .. }], [UnitV1::Text { text: target, .. }]) =
        (before.units.as_slice(), after.units.as_slice())
    else {
        return None;
    };
    let boundaries = before.carriers.get("_originalRunBoundaries")?.as_array()?;
    let [boundary] = boundaries.as_slice() else {
        return None;
    };
    if boundary.get("text").and_then(Value::as_str) != Some(text.as_str())
        || boundary.get("breaks").is_some()
        || boundary.get("noteMarks").is_some()
        || target.len() <= text.len()
    {
        return None;
    }
    let offset = target
        .strip_suffix(text.as_str())
        .map(|prefix| prefix.chars().count())
        .or_else(|| target.strip_prefix(text.as_str()).map(|_| 0))?;
    text.chars()
        .enumerate()
        .map(|(at, value)| {
            (new[at + offset].content == Content::Text(value)).then_some((at, at + offset))
        })
        .collect()
}

fn alignment(
    before: &[Token],
    after: &[Token],
    context: &PatchContext<'_>,
) -> Result<Vec<(usize, usize)>, &'static str> {
    const WORK_LIMIT: usize = 4_000_000;
    let shared_prefix = before
        .iter()
        .zip(after)
        .take_while(|(old, new)| old.content == new.content)
        .count();
    if shared_prefix == before.len() && shared_prefix == after.len() {
        return Ok((0..shared_prefix).map(|at| (at, at)).collect());
    }
    let shared_suffix = before[shared_prefix..]
        .iter()
        .rev()
        .zip(after[shared_prefix..].iter().rev())
        .take_while(|(old, new)| old.content == new.content)
        .count();
    // Keep one boundary token on each side to detect ambiguous edge matches.
    let prefix = shared_prefix.saturating_sub(1);
    let suffix = shared_suffix.saturating_sub(1);
    let old_end = before.len() - suffix;
    let new_end = after.len() - suffix;
    let old_middle = &before[prefix..old_end];
    let new_middle = &after[prefix..new_end];
    if (old_middle.len() + 1)
        .checked_mul(new_middle.len() + 1)
        .is_none_or(|cells| cells > WORK_LIMIT)
    {
        return Err("ambiguous: alignment too large");
    }
    let middle = match middle_alignment(old_middle, new_middle) {
        Some(middle) => middle,
        None => {
            let old_end = before.len() - shared_suffix;
            let new_end = after.len() - shared_suffix;
            if !homogeneous_replacement(
                &before[shared_prefix..old_end],
                &after[shared_prefix..new_end],
            ) || (before[..old_end].iter().any(field_atom) && context.stays_with_the_part())
                || !context
                    .source_paragraph
                    .and_then(|load| load())
                    .is_some_and(|source| {
                        source_runs(source, before)
                            .is_some_and(|runs| runs.one_format(&(shared_prefix..old_end)))
                    })
            {
                return Err("ambiguous: nonunique content alignment");
            }
            return Ok((0..shared_prefix)
                .map(|at| (at, at))
                .chain((0..shared_suffix).map(|at| (old_end + at, new_end + at)))
                .collect());
        }
    };
    Ok((0..prefix)
        .map(|at| (at, at))
        .chain(middle.into_iter().map(|(i, j)| (prefix + i, prefix + j)))
        .chain((0..suffix).map(|at| (old_end + at, new_end + at)))
        .collect())
}

fn preserved_drawing(kind: &str, payload: &Attrs, depth: usize) -> bool {
    match kind {
        "shape" => payload
            .get("shapeJson")
            .and_then(Value::as_str)
            .and_then(|json| docx_parse::json::reparse_scanned_model::<Value>(json, depth).ok())
            .is_some_and(|shape| {
                docx_parse::serializer::shape_edit::stored_drawing_xml(&shape).is_some()
            }),
        "opaqueDrawing" => payload
            .get("xml")
            .and_then(Value::as_str)
            .is_some_and(|xml| {
                xml.contains("http://schemas.openxmlformats.org/drawingml/2006/diagram")
            }),
        _ => false,
    }
}

fn drawing_text_alignment(
    before: &[Token],
    after: &[Token],
    depth: usize,
) -> Option<Vec<(usize, usize)>> {
    if !before.iter().any(|token| {
        matches!(&token.content,
        Content::Atom(kind, payload) if preserved_drawing(kind, payload, depth))
    }) {
        return None;
    }
    let prefix = before
        .iter()
        .zip(after)
        .take_while(|(old, new)| old == new)
        .count();
    let suffix = before[prefix..]
        .iter()
        .rev()
        .zip(after[prefix..].iter().rev())
        .take_while(|(old, new)| old == new)
        .count();
    let old_end = before.len() - suffix;
    let new_end = after.len() - suffix;
    let old = &before[prefix..old_end];
    let new = &after[prefix..new_end];
    let donor = old.first().or_else(|| new.first())?;
    if old
        .iter()
        .chain(new)
        .any(|token| !token.is_text() || !same_attrs(&token.attrs, &donor.attrs))
    {
        return None;
    }
    Some(
        (0..prefix)
            .map(|at| (at, at))
            .chain((0..suffix).map(|at| (old_end + at, new_end + at)))
            .collect(),
    )
}

fn homogeneous_replacement(before: &[Token], after: &[Token]) -> bool {
    let homogeneous = |tokens: &[Token]| {
        tokens.first().is_some_and(|first| {
            tokens
                .iter()
                .all(|token| token.is_text() && same_attrs(&first.attrs, &token.attrs))
        })
    };
    let subsequence = |short: &[Token], long: &[Token]| {
        let mut at = 0;
        for token in long {
            if short
                .get(at)
                .is_some_and(|next| next.content == token.content)
            {
                at += 1;
            }
        }
        at == short.len()
    };
    homogeneous(before)
        && homogeneous(after)
        && !subsequence(before, after)
        && !subsequence(after, before)
}

/// Whether `inserted` gets the same run properties from each source run it may continue: those of
/// the text it replaces at `range`, and the text or field before it where that has its formatting.
fn replaces_one_format(
    old: &[Token],
    mut range: Range<usize>,
    inserted: &[Token],
    runs: Option<&SourceRuns>,
) -> bool {
    if let Some(before) = range.start.checked_sub(1).and_then(|at| old.get(at))
        && (before.is_text() || field_atom(before))
        && inserted
            .iter()
            .any(|token| same_attrs(&before.attrs, &token.attrs))
    {
        range.start -= 1;
    }
    runs.is_some_and(|runs| runs.one_format(&range))
}

/// The source runs of a paragraph by the units they hold, read in one walk. A field is held by its
/// last run, the one that text behind it continues.
struct SourceRuns {
    /// The units of each run, and a number that neighbours with the same `w:rPr` share.
    runs: Vec<(Range<usize>, usize)>,
    /// The units in front of the first content that is not told apart here.
    end: usize,
}

impl SourceRuns {
    fn one_format(&self, range: &Range<usize>) -> bool {
        let first = self.runs.partition_point(|(run, _)| run.end <= range.start);
        let last = self.runs.partition_point(|(run, _)| run.start < range.end);
        range.end <= self.end && (first >= last || self.runs[first].1 == self.runs[last - 1].1)
    }
}

fn source_runs(source: &str, before: &[Token]) -> Option<SourceRuns> {
    #[derive(Default)]
    struct Walk<'a> {
        cursor: usize,
        field_depth: usize,
        properties: Option<Option<&'a docx_parse::XmlElement>>,
        runs: Vec<(Range<usize>, usize)>,
    }
    impl<'a> Walk<'a> {
        fn push(&mut self, run: Option<&'a docx_parse::XmlElement>) {
            let start = self.runs.last().map_or(0, |(units, _)| units.end);
            if start == self.cursor {
                return;
            }
            let properties =
                run.and_then(|run| run.child_elements().find(|child| child.name == "w:rPr"));
            let number = self.runs.last().map_or(0, |(_, number)| {
                number + usize::from(self.properties != Some(properties))
            });
            self.properties = Some(properties);
            self.runs.push((start..self.cursor, number));
        }
    }
    fn visit<'a>(
        element: &'a docx_parse::XmlElement,
        before: &[Token],
        walk: &mut Walk<'a>,
    ) -> Option<()> {
        match element.name.as_str() {
            "w:p" | "w:hyperlink" | "w:smartTag" | "w:dir" | "w:bdo" => {
                for child in element.child_elements() {
                    visit(child, before, walk)?;
                }
            }
            "w:r" => {
                let read = visit_run(element, before, walk);
                if walk.field_depth == 0 {
                    walk.push(Some(element));
                }
                read?;
            }
            "w:fldSimple" if walk.field_depth == 0 => {
                if !field_atom(before.get(walk.cursor)?) {
                    return None;
                }
                let last = element.child_elements().last();
                if last.is_some_and(|child| child.name != "w:r") {
                    return None;
                }
                walk.cursor += 1;
                walk.push(last);
            }
            "w:pPr"
            | "w:proofErr"
            | "w:smartTagPr"
            | "w:bookmarkStart"
            | "w:bookmarkEnd"
            | "w:commentRangeStart"
            | "w:commentRangeEnd"
            | "w:permStart"
            | "w:permEnd" => {}
            name if docx_parse::inline::is_foreign_name(name) => {}
            _ => return None,
        }
        Some(())
    }
    fn visit_run<'a>(
        element: &'a docx_parse::XmlElement,
        before: &[Token],
        walk: &mut Walk<'a>,
    ) -> Option<()> {
        for child in element.child_elements() {
            let text = match child.name.as_str() {
                "w:rPr" => continue,
                "w:fldChar" => {
                    match child.attribute(Some("w"), "fldCharType") {
                        Some("begin") => {
                            if walk.field_depth == 0 {
                                if !field_atom(before.get(walk.cursor)?) {
                                    return None;
                                }
                                walk.push(Some(element));
                                walk.cursor += 1;
                            }
                            walk.field_depth += 1;
                        }
                        Some("end") => walk.field_depth = walk.field_depth.checked_sub(1)?,
                        _ => {}
                    }
                    continue;
                }
                _ if walk.field_depth > 0 => continue,
                "w:t" => child.text_content(),
                "w:tab" => "\t".to_owned(),
                "w:softHyphen" => "\u{ad}".to_owned(),
                "w:noBreakHyphen" => "\u{2011}".to_owned(),
                name if matches!(name, "w:drawing" | "w:pict")
                    || child.local_name() == "AlternateContent" =>
                {
                    if before.get(walk.cursor)?.is_text() {
                        return None;
                    }
                    walk.cursor += 1;
                    continue;
                }
                name if docx_parse::inline::is_foreign_name(name) => continue,
                _ => return None,
            };
            for value in text.chars() {
                if before.get(walk.cursor)?.content != Content::Text(value) {
                    return None;
                }
                walk.cursor += 1;
            }
        }
        Some(())
    }
    let limits = docx_parse::xml::ParseLimits::default();
    let mut budget = docx_parse::xml::ParseBudget::new(&limits);
    let document = docx_parse::xml::parse_xml(source.as_bytes(), "", &mut budget).ok()?;
    let mut walk = Walk::default();
    let _ = visit(document.root()?, before, &mut walk);
    Some(SourceRuns {
        end: walk.runs.last().map_or(0, |(units, _)| units.end),
        runs: walk.runs,
    })
}

fn middle_alignment(before: &[Token], after: &[Token]) -> Option<Vec<(usize, usize)>> {
    let mut row = vec![Alignment::default(); after.len() + 1];
    for (i, old) in before.iter().enumerate() {
        let mut diagonal = Alignment::default();
        for (j, new) in after.iter().enumerate() {
            let above = row[j + 1].clone();
            let mut best = Alignment::merge(&row[j], &above);
            if old.content == new.content {
                let length = diagonal.length + 1;
                if length > best.length {
                    let path = (!diagonal.ambiguous).then(|| {
                        Rc::new(Match {
                            pair: (i, j),
                            previous: diagonal.path.clone(),
                        })
                    });
                    best = Alignment {
                        length,
                        path,
                        ambiguous: diagonal.ambiguous,
                    };
                } else if length == best.length {
                    best = Alignment {
                        length,
                        path: None,
                        ambiguous: true,
                    };
                }
            }
            row[j + 1] = best;
            diagonal = above;
        }
    }
    let result = row.pop()?;
    drop(row);
    if result.ambiguous {
        return None;
    }
    let mut pairs = Vec::with_capacity(result.length);
    let mut path = result.path;
    while let Some(node) = path {
        pairs.push(node.pair);
        path = node.previous.clone();
    }
    pairs.reverse();
    Some(pairs)
}

fn inherited_runs(
    context: &PatchContext<'_>,
    properties: &Attrs,
    tokens: &[Token],
) -> Vec<Rc<Attrs>> {
    let mut cache = BTreeMap::new();
    let mut result: Vec<Rc<Attrs>> = Vec::with_capacity(tokens.len());
    for (at, token) in tokens.iter().enumerate() {
        if at > 0 && Rc::ptr_eq(&tokens[at - 1].attrs, &token.attrs) {
            result.push(Rc::clone(result.last().expect("preceding token")));
            continue;
        }
        let key = token.attrs.get("runStyle").map(canonical_json_v1);
        let inherited = cache
            .entry(key)
            .or_insert_with(|| Rc::new(run_inheritance(context, properties, &token.attrs)));
        result.push(Rc::clone(inherited));
    }
    result
}

fn run_inheritance(context: &PatchContext<'_>, properties: &Attrs, attrs: &Attrs) -> Attrs {
    let Some(metadata) = context.metadata else {
        return Attrs::new();
    };
    let style = properties.get("pStyle").and_then(Value::as_str);
    let run_style = attrs
        .get("runStyle")
        .and_then(|value| value.get("styleId"))
        .and_then(Value::as_str);
    let mut inherited = normalize(
        metadata
            .patch_inheritance(context.story, style, run_style)
            .1,
    );
    for key in ["textColor", "underline"] {
        if let Some(value) = inherited.get_mut(key).and_then(Value::as_object_mut) {
            value.remove("inheritedHyperlink");
        }
    }
    inherited
}

fn mark_attrs(snapshot: &Snapshot) -> Attrs {
    let style = snapshot
        .carriers
        .get("defaultTextFormatting")
        .and_then(|formatting| formatting.get("styleId"));
    let mut attrs = Attrs::new();
    if let Some(style) = style {
        attrs.insert("runStyle".to_owned(), json!({ "styleId": style }));
    }
    attrs
}

fn mark_inheritance(context: &PatchContext<'_>, snapshot: &Snapshot) -> Attrs {
    run_inheritance(context, &snapshot.properties, &mark_attrs(snapshot))
}

fn unsupported(
    snapshot: &Snapshot,
    context: &PatchContext<'_>,
    control_fill: bool,
    checkboxes: bool,
) -> Option<String> {
    for unit in &snapshot.units {
        let attributes = match unit {
            UnitV1::Text { attrs, .. } => attrs,
            UnitV1::Atom {
                atom_kind,
                payload,
                attrs,
            } => {
                let comment = atom_kind == "field"
                    && payload.get("modelKind").and_then(Value::as_str) == Some("commentReference");
                let control = atom_kind == "sdt"
                    && ((checkboxes && is_checkbox(payload))
                        || (payload.get("sdtType").and_then(Value::as_str) == Some("plainText")
                            && payload.get("lock").is_none_or(Value::is_null)))
                    && payload.get("dataBinding").is_none_or(Value::is_null)
                    && payload
                        .get("rawPropertiesXml")
                        .is_some_and(Value::is_string)
                    && payload
                        .get("content")
                        .and_then(Value::as_array)
                        .is_some_and(|runs| {
                            runs.iter().all(|run| {
                                run["kind"] == "text"
                                    && ["ins", "del", "hyperlink", "fieldResult", "fieldCode"]
                                        .iter()
                                        .all(|key| run["attrs"].get(*key).is_none())
                            })
                        });
                let exempt = comment
                    || (control && control_fill)
                    || (atom_kind == "field"
                        && closed_field(payload, context.package_depth)
                        && !(simple_field(payload)
                            && (context.splices_no_field()
                                || context.loose_marks.is_some_and(|holds| holds()))));
                if !matches!(
                    atom_kind.as_str(),
                    "break"
                        | "noteRef"
                        | "image"
                        | "shape"
                        | "shapeGroup"
                        | "chart"
                        | "opaqueDrawing"
                        | "horizontalRule"
                ) && !exempt
                {
                    let kind = match atom_kind.as_str() {
                        "field" => "field",
                        "sdt" | "blockSdt" => "sdt",
                        "math" => "math",
                        _ => return Some(format!("key:{atom_kind} unsupported atom")),
                    };
                    return Some(format!("{kind}: atom {atom_kind}"));
                }
                attrs
            }
        };
        if attributes
            .keys()
            .any(|key| matches!(key.as_str(), "ins" | "del"))
        {
            return Some("tc: revision marks".to_owned());
        }
        if attributes
            .keys()
            .any(|key| matches!(key.as_str(), "fieldResult" | "fieldCode"))
        {
            return Some("field: field marks".to_owned());
        }
    }
    if ["pPrIns", "pPrDel", "pPrChange"]
        .iter()
        .any(|key| snapshot.properties.contains_key(*key))
    {
        return Some("tc: paragraph revision".to_owned());
    }
    None
}

pub(crate) fn holds_simple_field(segments: &[StorySegment]) -> bool {
    segments.iter().any(|segment| {
        matches!(&segment.content, SegmentContent::OtherEmbed { kind, payload }
        if kind == "field"
            && [("modelKind", "field"), ("fieldKind", "simple")].iter().all(|(key, is)| {
                matches!(payload.get(*key), Some(Any::String(value)) if &**value == *is)
            }))
    })
}

/// Whether each unit `patch` keeps stands in `proof` where the patch has it.
pub(crate) fn agrees(patch: &ParagraphPatchV1, proof: &Proof) -> bool {
    let kept = |edits: &mut dyn Iterator<Item = (u32, u32, i64)>| {
        let (mut from, mut shift, mut kept) = (0, 0, Vec::new());
        for (start, end, width) in edits {
            kept.push((from..start, shift));
            from = end;
            shift += width - i64::from(end) + i64::from(start);
        }
        kept.push((from..proof.seed_width, shift));
        kept
    };
    let proven = kept(&mut proof.edits.iter().map(|edit| {
        let width = i64::from(edit.live_to) - i64::from(edit.live_from);
        (edit.from, edit.to, width)
    }));
    let by_text = kept(&mut patch.text_edits.iter().map(|edit| {
        let widths = edit
            .insert
            .iter()
            .map(|insert| insert.text.encode_utf16().count());
        (edit.from, edit.to, widths.sum::<usize>() as i64)
    }));
    by_text.iter().all(|(units, shift)| {
        let stands = |(proven, at): &(Range<u32>, i64)| {
            let common = units
                .end
                .min(proven.end)
                .saturating_sub(units.start.max(proven.start));
            if at == shift { common } else { 0 }
        };
        proven.iter().map(stands).sum::<u32>() == units.end.saturating_sub(units.start)
    })
}

fn simple_field(payload: &Attrs) -> bool {
    payload.get("fieldKind").and_then(Value::as_str) == Some("simple")
}

/// Whether the field lies in the paragraph and stands there as one unit.
fn closed_field(payload: &Attrs, depth: usize) -> bool {
    let data = payload
        .get("fieldData")
        .and_then(Value::as_str)
        .and_then(|data| docx_parse::json::reparse_scanned_model::<Value>(data, depth).ok());
    payload.get("modelKind").and_then(Value::as_str) == Some("field")
        && matches!(
            payload.get("fieldKind").and_then(Value::as_str),
            Some("complex" | "simple")
        )
        && ![
            "fieldCodeMarks",
            "fieldCodeTarget",
            "fieldResultBlocks",
            "resultProjection",
        ]
        .iter()
        .any(|key| payload.contains_key(*key))
        && data.is_some_and(|data| {
            let spans = |key: &str| StructuredFieldContent::value_spans_paragraphs(data.get(key));
            !spans("structuredCode") && !spans("structuredResult")
        })
}

fn field_atom(token: &Token) -> bool {
    matches!(&token.content, Content::Atom(kind, payload)
        if kind == "field" && payload.get("modelKind").and_then(Value::as_str) == Some("field"))
}

fn has_run_revisions(snapshot: &Snapshot) -> bool {
    snapshot
        .carriers
        .get("_originalRunBoundaries")
        .and_then(Value::as_array)
        .is_some_and(|runs| {
            runs.iter().any(|run| {
                run.get("propertyChanges")
                    .and_then(Value::as_array)
                    .is_some_and(|changes| !changes.is_empty())
            })
        })
}

fn validate_deltas(
    changes: &[AttrDeltaV1],
    accepts: fn(&[String]) -> bool,
    context: &PatchContext<'_>,
) -> Result<(), LegacyParagraphV1> {
    fn unknown_leaf(
        path: &[String],
        value: &Value,
        accepts: fn(&[String]) -> bool,
    ) -> Option<Vec<String>> {
        if let Value::Object(values) = value {
            for (key, value) in values {
                let mut child = path.to_vec();
                child.push(key.clone());
                if !accepts(&child) {
                    return Some(child);
                }
                if let Some(path) = unknown_leaf(&child, value, accepts) {
                    return Some(path);
                }
            }
        }
        None
    }
    for delta in changes {
        let rejected = if accepts(&delta.path) {
            [&delta.before, &delta.after]
                .into_iter()
                .find_map(|slot| match slot {
                    SlotV1::Present { value } => unknown_leaf(&delta.path, value, accepts),
                    SlotV1::Missing => None,
                })
        } else {
            Some(delta.path.clone())
        };
        if let Some(path) = rejected {
            let code = if path.first().is_some_and(|key| key == "hyperlink") {
                PatchErrorCode::UnsupportedStructure
            } else {
                PatchErrorCode::UnsupportedKey
            };
            let prefix = if code == PatchErrorCode::UnsupportedStructure {
                "hyperlink:"
            } else {
                "key:"
            };
            return Err(context.legacy(code, format!("{prefix}{}", path.join("."))));
        }
    }
    Ok(())
}

fn attr_at<'a>(attrs: &'a Attrs, path: &[String]) -> Option<&'a Value> {
    let value = attrs.get(&path[0])?;
    path[1..]
        .iter()
        .try_fold(value, |value, key| value.get(key))
}

fn validate_indent_kinds(
    before: &Snapshot,
    after: &Snapshot,
    context: &PatchContext<'_>,
    patchable_restyle: bool,
) -> Result<(), LegacyParagraphV1> {
    if patchable_restyle {
        return Ok(());
    }
    let source = before.carriers.get("_originalFormatting");
    let live = after.carriers.get("_originalFormatting");
    let ambiguous = |key| {
        context.legacy(
            PatchErrorCode::AmbiguousAlignment,
            format!("ambiguous: indent kind {key}"),
        )
    };
    for flag in ["hangingIndent", "hangingIndentChars"] {
        if before.properties.get(flag) != after.properties.get(flag)
            || source.and_then(|value| value.get(flag)) != live.and_then(|value| value.get(flag))
        {
            return Err(ambiguous(flag));
        }
    }
    for (key, flag) in [
        ("indentFirstLine", "hangingIndent"),
        ("indentFirstLineChars", "hangingIndentChars"),
    ] {
        for (before, after, hanging) in [
            (
                before.properties.get(key),
                after.properties.get(key),
                after.properties.get(flag),
            ),
            (
                source.and_then(|value| value.get(key)),
                live.and_then(|value| value.get(key)),
                live.and_then(|value| value.get(flag)),
            ),
        ] {
            if before == after {
                continue;
            }
            let before = before.and_then(Value::as_f64);
            let after = after.and_then(Value::as_f64);
            let sign_changed = before
                .zip(after)
                .is_some_and(|(old, new)| old.is_sign_negative() != new.is_sign_negative());
            let negative_first_line =
                after.is_some_and(|value| value < 0.0) && hanging != Some(&Value::Bool(true));
            if sign_changed || negative_first_line {
                return Err(ambiguous(key));
            }
        }
    }
    Ok(())
}

fn validate_paragraph_clears(
    before: &Snapshot,
    after: &Snapshot,
    changes: &[AttrDeltaV1],
    context: &PatchContext<'_>,
    patchable_restyle: bool,
) -> Result<(), LegacyParagraphV1> {
    if patchable_restyle {
        return Ok(());
    }
    let cleared = changes.iter().find_map(|delta| {
        let reset = match &delta.after {
            SlotV1::Missing => true,
            SlotV1::Present { value } => value.is_null(),
        };
        (para_key(&delta.path) && delta.path[0] != "language" && reset)
            .then_some(delta.path[0].as_str())
    });
    let source = before
        .carriers
        .get("_originalFormatting")
        .and_then(Value::as_object);
    let live = after
        .carriers
        .get("_originalFormatting")
        .and_then(Value::as_object);
    let cleared = cleared.or_else(|| {
        source?.iter().find_map(|(key, value)| {
            let live = live.and_then(|values| values.get(key));
            (para_key(std::slice::from_ref(key))
                && !value.is_null()
                && live.is_none_or(Value::is_null))
            .then_some(key.as_str())
        })
    });
    if let Some(key) = cleared {
        return Err(context.legacy(
            PatchErrorCode::AmbiguousAlignment,
            format!("ambiguous: paragraph property clear {key}"),
        ));
    }
    Ok(())
}

fn validate_theme_fonts(
    before: &Attrs,
    changes: &[AttrDeltaV1],
    context: &PatchContext<'_>,
    rules: RunRules,
) -> Result<(), LegacyParagraphV1> {
    let themes = [
        "asciiTheme",
        "hAnsiTheme",
        "eastAsiaTheme",
        "csTheme",
        "cstheme",
    ];
    let themed = before.get("fontFamily").is_some_and(|fonts| {
        themes
            .iter()
            .any(|key| fonts.get(*key).is_some_and(|value| !value.is_null()))
    });
    let removes_all = |delta: &AttrDeltaV1| {
        delta.path.len() == 1
            && match &delta.after {
                SlotV1::Missing => true,
                SlotV1::Present { value } => value.is_null(),
            }
    };
    if themed
        && let Some(delta) = changes.iter().find(|delta| {
            delta.path.first().is_some_and(|key| key == "fontFamily")
                && !(rules == RunRules::Full && removes_all(delta))
        })
    {
        let slot = delta.path.get(1).map_or("fontFamily", String::as_str);
        return Err(context.legacy(
            PatchErrorCode::AmbiguousAlignment,
            format!("ambiguous: theme font {slot}"),
        ));
    }
    Ok(())
}

fn validate_carriers(
    before: &Snapshot,
    after: &Snapshot,
    seeded_inherit: &Attrs,
    inherited: &Attrs,
    context: &PatchContext<'_>,
    patchable_restyle: bool,
) -> Result<(), LegacyParagraphV1> {
    for change in deltas(&before.carriers, &after.carriers) {
        let key = change.path[0].as_str();
        let mirrored = match key {
            "_originalFormatting" if change.path.len() > 1 => {
                let mut path = change.path[1..].to_vec();
                if path[0] == "styleId" {
                    path[0] = "pStyle".to_owned();
                }
                let target = attr_at(&after.properties, &path);
                if patchable_restyle && path == ["pStyle"] {
                    true
                } else if para_key(&path) && attr_at(&before.properties, &path) == target {
                    return Err(context.legacy(
                        PatchErrorCode::UnsupportedKey,
                        format!("key:{} direct property change", path.join(".")),
                    ));
                } else {
                    para_key(&path)
                        && match &change.after {
                            SlotV1::Missing => {
                                target.is_none() || target == attr_at(inherited, &path)
                            }
                            SlotV1::Present { value } => target == Some(value),
                        }
                }
            }
            "bookmarks" => true,
            "defaultTextFormatting" => {
                let value = |slot: &SlotV1| match slot {
                    SlotV1::Present { value } if !value.is_null() => Some(value.clone()),
                    _ => None,
                };
                let direct = |snapshot: &Snapshot| {
                    snapshot
                        .carriers
                        .get("_originalFormatting")
                        .and_then(|value| value.get("runProperties"))
                        .and_then(|value| {
                            change.path[1..]
                                .iter()
                                .try_fold(value, |value, key| value.get(key))
                        })
                        .is_some_and(|value| !value.is_null())
                };
                patchable_restyle
                    && !direct(before)
                    && !direct(after)
                    && value(&change.before)
                        == attr_at(seeded_inherit, &change.path)
                            .filter(|value| !value.is_null())
                            .cloned()
                    && value(&change.after)
                        == attr_at(inherited, &change.path)
                            .filter(|value| !value.is_null())
                            .cloned()
            }
            "spacingExplicit" => {
                deltas(&before.properties, &after.properties)
                    .iter()
                    .any(|delta| {
                        delta.path.first().is_some_and(|key| {
                            key.starts_with("space") || key.starts_with("lineSpacing")
                        })
                    })
            }
            _ => false,
        };
        if !mirrored {
            let code = if key == "bookmarks" || key == "pilcrowAttrs" {
                PatchErrorCode::UnsupportedStructure
            } else {
                PatchErrorCode::UnsupportedKey
            };
            let path = change.path.join(".");
            let detail = match code {
                PatchErrorCode::UnsupportedStructure
                    if context.stays_with_the_part() || marks(before) != marks(after) =>
                {
                    format!("marker:{path}")
                }
                PatchErrorCode::UnsupportedStructure => format!("marker:{path}{ALONE}"),
                _ => format!("key:{path}"),
            };
            return Err(context.legacy(code, detail));
        }
    }
    Ok(())
}

struct DonorIndex {
    offsets: Vec<u32>,
    previous: Vec<Option<usize>>,
    next: Vec<Option<usize>>,
}

impl DonorIndex {
    fn new(tokens: &[Token]) -> Self {
        let len = tokens.len();
        let mut offsets = vec![0; len + 1];
        let mut previous = vec![None; len + 1];
        let mut next = vec![None; len + 1];
        for i in 0..len {
            offsets[i + 1] = offsets[i] + tokens[i].width();
            previous[i + 1] = if tokens[i].is_text() {
                Some(i)
            } else {
                previous[i]
            };
            let j = len - 1 - i;
            next[j] = if tokens[j].is_text() {
                Some(j)
            } else {
                next[j + 1]
            };
        }
        Self {
            offsets,
            previous,
            next,
        }
    }

    fn text_donor(&self, from: usize, to: usize) -> Option<usize> {
        if from != to {
            self.next[from].filter(|&at| at < to)
        } else if from == 0 {
            self.next[0]
        } else {
            self.previous[from]
        }
    }

    fn donor(
        &self,
        from: usize,
        to: usize,
        context: &PatchContext<'_>,
    ) -> Result<DonorV1, LegacyParagraphV1> {
        if let Some(index) = self.text_donor(from, to) {
            Ok(DonorV1::At {
                at: self.offsets[index],
            })
        } else if self.offsets.len() == 1 {
            Ok(DonorV1::Pilcrow)
        } else {
            Err(context.legacy(
                PatchErrorCode::AmbiguousDonor,
                "ambiguous: no adjacent text donor",
            ))
        }
    }
}

pub(crate) fn diff_paragraph_v1(
    seeded: &[StorySegment],
    live: &[StorySegment],
    context: PatchContext<'_>,
) -> Result<ParagraphPatchV1, LegacyParagraphV1> {
    diff_paragraph(seeded, live, context, None)
}

/// Plans `live` from the positions of its edits, for text the content alone cannot align.
pub(crate) fn diff_positioned_paragraph(
    seeded: &[StorySegment],
    live: &[StorySegment],
    context: PatchContext<'_>,
    proof: &Proof,
) -> Result<ParagraphPatchV1, LegacyParagraphV1> {
    diff_paragraph(seeded, live, context, Some(proof))
}

fn diff_paragraph(
    seeded: &[StorySegment],
    live: &[StorySegment],
    context: PatchContext<'_>,
    proof: Option<&Proof>,
) -> Result<ParagraphPatchV1, LegacyParagraphV1> {
    let widened = Cell::new(false);
    plan_paragraph(seeded, live, context, RunRules::Full, &widened, proof).map_err(|legacy| {
        if !widened.get() {
            return legacy;
        }
        plan_paragraph(seeded, live, context, RunRules::Basic, &widened, proof)
            .err()
            .unwrap_or(legacy)
    })
}

pub(crate) fn unproven_paragraph(ordinal: u32) -> LegacyParagraphV1 {
    LegacyParagraphV1 {
        ordinal,
        code: PatchErrorCode::AmbiguousAlignment,
        detail: "ambiguous: unproven edit provenance".to_owned(),
        front: None,
    }
}

/// A paragraph nobody edited, whose source another one takes, whatever it holds.
pub(crate) fn unchanged_paragraph(ordinal: u32, session_key: &str) -> ParagraphPatchV1 {
    ParagraphPatchV1 {
        ordinal,
        session_key: session_key.to_owned(),
        seed: SeedV1 {
            units: Vec::new(),
            properties: Attrs::new(),
            unit_sha256: String::new(),
            inherit: InheritanceV1::default(),
        },
        control_text: None,
        atom_edits: Vec::new(),
        text_edits: Vec::new(),
        run_edits: Vec::new(),
        para_deltas: Vec::new(),
        para_inherit: Attrs::new(),
        mark_inherit: Attrs::new(),
        result_sha256: String::new(),
        inheritance: InheritanceStateV1::Unknown,
        front: None,
    }
}

/// A changed paragraph a patch could write, but only the model reads what its source holds.
pub(crate) fn modelled_paragraph(ordinal: u32) -> LegacyParagraphV1 {
    LegacyParagraphV1 {
        ordinal,
        code: PatchErrorCode::UnsupportedStructure,
        detail: "unusual: only the model reads its source".to_owned(),
        front: None,
    }
}

pub(crate) fn diff_recorded_paragraph<'a>(
    seeded: &[StorySegment],
    live: &[StorySegment],
    context: PatchContext<'_>,
    proof: &Proof,
    patch_source: impl FnOnce() -> Option<(&'a ParagraphPatchSource, usize)>,
) -> Result<(ParagraphPatchV1, bool), LegacyParagraphV1> {
    let recorded = plan_paragraph(
        seeded,
        live,
        context,
        RunRules::Full,
        &Cell::new(false),
        Some(proof),
    )?;
    if let Ok(base) = diff_paragraph_v1(seeded, live, context)
        && base != recorded
        && let Some((source, start)) = patch_source()
        && source
            .base_preserving_more_runs(start, &base, &recorded, context.package_depth)
            .is_some()
    {
        return Ok((base, true));
    }
    Ok((recorded, false))
}

struct RecordedEdit {
    old_end: usize,
    new_end: usize,
    donor: Option<DonorV1>,
}

fn recorded_pairs(
    proof: &Proof,
    old: &[Token],
    new: &[Token],
    donors: &DonorIndex,
) -> Option<(Vec<(usize, usize)>, Vec<RecordedEdit>)> {
    let live = DonorIndex::new(new);
    if donors.offsets.last() != Some(&proof.seed_width)
        || live.offsets.last() != Some(&proof.live_width)
    {
        return None;
    }
    let mut retained = Vec::new();
    let mut edits = Vec::new();
    let (mut i, mut j) = (0, 0);
    let mut keep = |i: usize, j: usize, old_end: usize, new_end: usize| {
        if old_end.checked_sub(i)? != new_end.checked_sub(j)? {
            return None;
        }
        for (old_at, new_at) in (i..old_end).zip(j..new_end) {
            if old.get(old_at)?.content != new.get(new_at)?.content {
                return None;
            }
            retained.push((old_at, new_at));
        }
        Some(())
    };
    for edit in &proof.edits {
        let old_start = donors.offsets.binary_search(&edit.from).ok()?;
        let old_end = donors.offsets.binary_search(&edit.to).ok()?;
        let new_start = live.offsets.binary_search(&edit.live_from).ok()?;
        let new_end = live.offsets.binary_search(&edit.live_to).ok()?;
        if old_end < old_start
            || new_end < new_start
            || (old_start == old_end && new_start == new_end)
        {
            return None;
        }
        keep(i, j, old_start, new_start)?;
        // Text deleted and brought back by an undo is still the source text.
        if edit.donor.is_none()
            && old[old_start..old_end]
                .iter()
                .map(|token| &token.content)
                .eq(new[new_start..new_end].iter().map(|token| &token.content))
        {
            keep(old_start, new_start, old_end, new_end)?;
            (i, j) = (old_end, new_end);
            continue;
        }
        edits.push(RecordedEdit {
            old_end,
            new_end,
            donor: edit.donor.clone(),
        });
        (i, j) = (old_end, new_end);
    }
    keep(i, j, old.len(), new.len())?;
    Some((retained, edits))
}

/// Whether `changes` reach a key the full rules accept beyond the basic ones.
fn widens(changes: &[AttrDeltaV1]) -> bool {
    changes.iter().any(|delta| {
        delta
            .path
            .first()
            .is_some_and(|key| key == "fontFamily" || key == "characterSpacing")
    })
}

/// Gives each shape in `before` the payload it was changed to, so that the rest of the plan sees
/// it as unchanged. Returns those changes and the units they replaced.
fn take_changed_shapes(
    before: &mut [UnitV1],
    after: &[UnitV1],
    depth: usize,
) -> (Vec<AtomEditV1>, Vec<(usize, UnitV1)>) {
    fn shape(unit: &UnitV1, depth: usize) -> Option<Value> {
        let UnitV1::Atom {
            atom_kind, payload, ..
        } = unit
        else {
            return None;
        };
        let json = payload.get("shapeJson")?.as_str()?;
        (atom_kind == "shape")
            .then(|| docx_parse::json::reparse_scanned_model(json, depth).ok())
            .flatten()
    }
    let mut edits = Vec::new();
    let mut seeded = Vec::new();
    for unit in after {
        let UnitV1::Atom { payload, .. } = unit else {
            continue;
        };
        let kept = |json: &str| json.contains("\"shapeSource\"");
        if !payload
            .get("shapeJson")
            .and_then(Value::as_str)
            .is_some_and(kept)
        {
            continue;
        }
        let Some(changed) = shape(unit, depth)
            .filter(|shape| docx_parse::serializer::shape_edit::kept_shape_source(shape).is_some())
        else {
            continue;
        };
        let same = |unit: &UnitV1| {
            shape(unit, depth).is_some_and(|shape| {
                shape["id"] == changed["id"] && shape["name"] == changed["name"]
            })
        };
        let mut sources = (0..before.len()).filter(|&at| same(&before[at]));
        let (Some(at), None) = (sources.next(), sources.next()) else {
            continue;
        };
        if after.iter().filter(|unit| same(unit)).count() != 1 {
            continue;
        }
        let offset = before[..at]
            .iter()
            .map(|unit| match unit {
                UnitV1::Text { text, .. } => text.encode_utf16().count() as u32,
                UnitV1::Atom { .. } => 1,
            })
            .sum();
        let original = before[at].clone();
        let UnitV1::Atom {
            payload: current, ..
        } = &mut before[at]
        else {
            continue;
        };
        if current == payload {
            continue;
        }
        current.clone_from(payload);
        edits.push(AtomEditV1 {
            at: offset,
            payload: payload.clone(),
        });
        seeded.push((at, original));
    }
    (edits, seeded)
}

fn pure_control_fill(before: &Snapshot, after: &Snapshot) -> Option<String> {
    if before.properties != after.properties
        || before.carriers != after.carriers
        || mark_attrs(before) != mark_attrs(after)
    {
        return None;
    }
    single_control_fill(&before.units, &after.units)
}

fn single_control_fill(before: &[UnitV1], after: &[UnitV1]) -> Option<String> {
    if before.len() != after.len() {
        return None;
    }
    let mut fill = None;
    for (old, new) in before.iter().zip(after) {
        if let UnitV1::Atom {
            atom_kind, payload, ..
        } = old
            && atom_kind == "sdt"
        {
            if fill.is_some() || payload.get("content")?.as_array()?.len() != 1 {
                return None;
            }
            let UnitV1::Atom {
                payload: updated, ..
            } = new
            else {
                return None;
            };
            let text = updated.get("content")?[0]["text"].as_str()?;
            if text.is_empty()
                || text.chars().any(|value| {
                    value.is_control()
                        || matches!(value, '\u{ad}' | '\u{2011}' | '\u{f000}'..='\u{f8ff}')
                        || !matches!(value, '\t' | '\n' | '\r' | '\u{20}'..='\u{d7ff}' | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')
                })
            {
                return None;
            }
            let mut expected = old.clone();
            let UnitV1::Atom { payload, .. } = &mut expected else {
                unreachable!()
            };
            payload.get_mut("content")?[0]["text"] = json!(text);
            if &expected != new || old == new {
                return None;
            }
            fill = Some(text.to_owned());
        } else if old != new {
            return None;
        }
    }
    fill
}

/// Writes the value a person gave a checkbox into its payload, as a `setCheckbox` step does, and
/// gives one that is back in the state it was opened with its own payload. Whether a box changed.
fn settle_checkboxes(before: &[UnitV1], after: &mut [UnitV1]) -> bool {
    let mut settled = false;
    if before.len() != after.len() {
        return settled;
    }
    for (old, new) in before.iter().zip(after) {
        let (
            UnitV1::Atom {
                atom_kind,
                payload: old,
                ..
            },
            UnitV1::Atom { payload, .. },
        ) = (old, new)
        else {
            continue;
        };
        if atom_kind != "sdt" || !is_checkbox(old) || payload == old {
            continue;
        }
        let value = payload.remove("value").filter(|value| !value.is_null());
        let states = [true, false].map(|checked| set_checkbox(old, checked));
        let known = payload == old || states.iter().flatten().any(|state| state == payload);
        let next = match &value {
            _ if !known => None,
            None => Some(payload.clone()),
            Some(value) if value["kind"] == "checkbox" => match value["checked"].as_bool() {
                Some(true) => states[0].clone(),
                Some(false) => states[1].clone(),
                None => None,
            },
            Some(_) => None,
        };
        match next {
            Some(next) => {
                let back = next.get("checked") == old.get("checked")
                    && checkbox_glyph(&next) == checkbox_glyph(old);
                *payload = if back { old.clone() } else { next };
                settled = true;
            }
            None => {
                if let Some(value) = value {
                    payload.insert("value".to_owned(), value);
                }
            }
        }
    }
    settled
}

/// The characters the paragraph's checkboxes show where their state is all that changed.
fn ticked_checkboxes(before: &Snapshot, after: &Snapshot) -> Option<String> {
    if before.properties != after.properties
        || before.carriers != after.carriers
        || before.run_carriers != after.run_carriers
        || mark_attrs(before) != mark_attrs(after)
        || before.units.len() != after.units.len()
    {
        return None;
    }
    let mut shown = String::new();
    for (old, new) in before.units.iter().zip(&after.units) {
        let (
            UnitV1::Atom {
                atom_kind,
                payload: was,
                ..
            },
            UnitV1::Atom { payload: now, .. },
        ) = (old, new)
        else {
            if old != new {
                return None;
            }
            continue;
        };
        if atom_kind != "sdt" || !is_checkbox(was) {
            if old != new {
                return None;
            }
            continue;
        }
        let glyph = checkbox_glyph(now)?;
        let mut expected = old.clone();
        if let UnitV1::Atom { payload, .. } = &mut expected {
            *payload = checkbox_showing(was, glyph)?;
        }
        if expected != *new {
            return None;
        }
        shown.push(glyph);
    }
    (!shown.is_empty()).then_some(shown)
}

fn plan_paragraph(
    seeded: &[StorySegment],
    live: &[StorySegment],
    context: PatchContext<'_>,
    rules: RunRules,
    widened: &Cell<bool>,
    proof: Option<&Proof>,
) -> Result<ParagraphPatchV1, LegacyParagraphV1> {
    let field_edge = Cell::new(false);
    let planned = plan_paragraph_inner(seeded, live, context, rules, widened, proof, &field_edge)
        .map_err(|legacy| {
            if !writes_whole_part(&legacy) {
                return legacy;
            }
            // Declined for its field, the save keeps the other paragraphs.
            let field = if field_edge.get() {
                Some("field: insertion at field edge".to_owned())
            } else {
                simple_field_reason(seeded, live, &context)
            };
            match field {
                Some(detail) => context.legacy(PatchErrorCode::UnsupportedStructure, detail),
                None => legacy,
            }
        });
    if planned.is_err()
        && let (Ok(before), Ok(after)) = (snapshot(seeded), snapshot(live))
        && pure_control_fill(&before, &after).is_some()
        && let Some(detail) = unsupported(&before, &context, false, false)
            .or_else(|| unsupported(&after, &context, false, false))
    {
        return Err(context.legacy(PatchErrorCode::UnsupportedStructure, detail));
    }
    planned
}

/// Why a paragraph with a simple field is declined where such a field is not one unit.
fn simple_field_reason(
    seeded: &[StorySegment],
    live: &[StorySegment],
    context: &PatchContext<'_>,
) -> Option<String> {
    let context = PatchContext {
        loose_marks: Some(&|| true),
        ..*context
    };
    let (before, after) = (snapshot(seeded).ok()?, snapshot(live).ok()?);
    unsupported(&before, &context, true, true).or_else(|| unsupported(&after, &context, true, true))
}

/// Ends a refusal that leaves the paragraph fit to be written alone, until [`settle`] says how.
const ALONE: &str = ", alone";

/// The refusals of an edit that changes the bookmarks of its paragraph, and of one at their edge.
pub(crate) const BOOKMARK_REFUSALS: [&str; 2] =
    ["marker: mutation or touch", "ambiguous: mutation or touch"];

/// The bookmarks of a paragraph, wherever they stand in it. One that came or went with an edit may
/// stand beside the paragraph in the file too.
fn marks(snapshot: &Snapshot) -> Option<Value> {
    let mut marks = snapshot.carriers.get("bookmarks").cloned();
    let each = marks.iter_mut().filter_map(Value::as_array_mut).flatten();
    for mark in each.filter_map(Value::as_object_mut) {
        mark.remove("offset");
    }
    marks
}

/// Whether `legacy` leaves its paragraph fit to be written alone.
pub(crate) fn is_alone(legacy: &LegacyParagraphV1) -> bool {
    legacy.detail.ends_with(ALONE)
}

/// Gives `legacy` the reason a save reads: for the whole part, or for the paragraph `alone` where
/// it is fit for that.
pub(crate) fn settle(legacy: &mut LegacyParagraphV1, alone: bool) {
    if let Some(reason) = legacy.detail.strip_suffix(ALONE) {
        legacy.detail = match reason.strip_prefix("marker:").filter(|_| alone) {
            Some(reason) => format!("ambiguous:{reason}"),
            None => reason.to_owned(),
        };
    }
}

/// Whether a save writes the whole part from the model for this refusal.
pub(crate) fn writes_whole_part(legacy: &LegacyParagraphV1) -> bool {
    ["marker:", "key:pageBreak", "key:columnBreak"]
        .iter()
        .any(|reason| legacy.detail.starts_with(reason))
}

/// Declines a paragraph as one with a field where the field is a reason too: a marker or a break
/// alone writes the whole part from the model.
pub(crate) fn beside_fields(
    seeded: &[StorySegment],
    live: &[StorySegment],
    mut legacy: LegacyParagraphV1,
) -> LegacyParagraphV1 {
    let touches = legacy.detail.starts_with("marker: ");
    let Some((_, reason)) = legacy.detail.split_once(':').filter(|(prefix, reason)| {
        *prefix == "marker"
            || (*prefix == "key"
                && (reason.starts_with("pageBreak ") || reason.starts_with("columnBreak ")))
    }) else {
        return legacy;
    };
    let field = [seeded, live]
        .into_iter()
        .filter_map(|segments| snapshot(segments).ok())
        .find_map(|snapshot| {
            tokens(&snapshot.units)
                .iter()
                .find_map(|token| match &token.content {
                    Content::Atom(kind, _) if kind == "pageBreak" || kind == "columnBreak" => {
                        Some(false)
                    }
                    Content::Atom(_, payload) if field_atom(token) => {
                        (touches || simple_field(payload)).then_some(true)
                    }
                    _ => None,
                })
        });
    if field == Some(true) {
        let reason = reason.strip_suffix(ALONE).unwrap_or(reason);
        legacy.detail = format!("field: {}", reason.trim_start());
    }
    legacy
}

fn plan_paragraph_inner(
    seeded: &[StorySegment],
    live: &[StorySegment],
    context: PatchContext<'_>,
    rules: RunRules,
    widened: &Cell<bool>,
    proof: Option<&Proof>,
    field_edge: &Cell<bool>,
) -> Result<ParagraphPatchV1, LegacyParagraphV1> {
    let mut before = snapshot(seeded)
        .map_err(|detail| context.legacy(PatchErrorCode::UnsupportedKey, detail))?;
    let mut after =
        snapshot(live).map_err(|detail| context.legacy(PatchErrorCode::UnsupportedKey, detail))?;
    let (atom_edits, seeded_shapes) =
        take_changed_shapes(&mut before.units, &after.units, context.package_depth);
    for key in after
        .carried_properties
        .difference(&before.carried_properties)
    {
        if before.properties.contains_key(key) {
            after.properties.remove(key);
        }
    }
    let settled = !cfg!(target_family = "wasm")
        && context.checkboxes
        && settle_checkboxes(&before.units, &mut after.units);
    fn original_numpr(snapshot: &Snapshot) -> Option<&Value> {
        snapshot
            .carriers
            .get("_originalFormatting")
            .and_then(|value| value.get("numPr"))
            .filter(|value| !value.is_null())
    }
    let retained_num_pr = original_numpr(&before).filter(|num_pr| {
        before.properties.get("pStyle") != after.properties.get("pStyle")
            && after.properties.get("numPr") == Some(*num_pr)
            && crate::list_definitions::is_numbering_off(num_pr)
            && before
                .carriers
                .get("_originalFormatting")
                .and_then(|value| value.get("numPrFromStyle"))
                .is_none_or(Value::is_null)
    });
    let seeded_properties = context.paragraph_inheritance(&before.properties, retained_num_pr);
    let para_inherit = context.paragraph_inheritance(&after.properties, retained_num_pr);
    let seeded_mark = mark_inheritance(&context, &before);
    let mark_inherit = mark_inheritance(&context, &after);
    fn slot_value(slot: &SlotV1) -> Option<&Value> {
        match slot {
            SlotV1::Present { value } if !value.is_null() => Some(value),
            _ => None,
        }
    }
    fn inherited_value<'a>(attrs: &'a Attrs, path: &[String]) -> Option<&'a Value> {
        attr_at(attrs, path).filter(|value| !value.is_null())
    }
    fn original_object(snapshot: &Snapshot) -> Option<&serde_json::Map<String, Value>> {
        snapshot
            .carriers
            .get("_originalFormatting")
            .and_then(Value::as_object)
    }
    let mut before_direct = original_object(&before).cloned().unwrap_or_default();
    let mut after_direct = original_object(&after).cloned().unwrap_or_default();
    before_direct.remove("styleId");
    after_direct.remove("styleId");
    let para_deltas = deltas(&before.properties, &after.properties);
    let explained = para_deltas.iter().all(|delta| {
        if delta.path.first().is_some_and(|key| key == "pStyle") {
            return true;
        }
        let key = &delta.path[0];
        let direct = [original_object(&before), original_object(&after)]
            .iter()
            .any(|object| {
                object
                    .and_then(|object| object.get(key))
                    .is_some_and(|value| !value.is_null())
            });
        let list_indent = matches!(
            key.as_str(),
            "indentLeft"
                | "indentFirstLine"
                | "hangingIndent"
                | "indentLeftChars"
                | "indentFirstLineChars"
                | "hangingIndentChars"
        );
        !direct
            && slot_value(&delta.after) == inherited_value(&para_inherit, &delta.path)
            && (slot_value(&delta.before) == inherited_value(&seeded_properties, &delta.path)
                || list_indent)
    });
    let plain_restyle = !before.properties.contains_key("numPr")
        && before_direct.is_empty()
        && (before.units.is_empty()
            || before
                .carriers
                .get("_originalRunBoundaries")
                .and_then(Value::as_array)
                .is_some_and(|runs| {
                    runs.iter().all(|run| {
                        run.get("formatting")
                            .and_then(Value::as_object)
                            .is_none_or(|formatting| formatting.is_empty())
                    })
                }))
        && para_deltas.iter().all(|delta| restyle_key(&delta.path))
        && context.plain_style_supported(&before.properties)
        && context.plain_style_supported(&after.properties);
    let patchable_restyle = before.properties.get("pStyle") != after.properties.get("pStyle")
        && before.properties.get("numPr") == after.properties.get("numPr")
        && (original_numpr(&before).is_some() || plain_restyle)
        && original_numpr(&before) == original_numpr(&after)
        && before_direct == after_direct
        && explained;
    for key in ["pStyle", "styleId", "numPr"] {
        if key == "pStyle" && patchable_restyle {
            continue;
        }
        if before.properties.get(key) != after.properties.get(key) {
            return Err(context.restyle(key));
        }
    }
    if mark_attrs(&before) != mark_attrs(&after)
        || (!patchable_restyle
            && (seeded_properties != para_inherit || seeded_mark != mark_inherit))
    {
        return Err(context.restyle("paragraph inheritance"));
    }
    for path in [
        &["styleId"][..],
        &["numPr"][..],
        &["runProperties", "styleId"][..],
    ] {
        if patchable_restyle && *path == ["styleId"] {
            continue;
        }
        let source_value = |snapshot: &Snapshot| {
            snapshot
                .carriers
                .get("_originalFormatting")
                .and_then(|value| path.iter().try_fold(value, |value, key| value.get(*key)))
                .cloned()
        };
        if source_value(&before) != source_value(&after) {
            return Err(context.restyle("source style or numbering"));
        }
    }
    let control_fill = pure_control_fill(&before, &after).or_else(|| {
        settled
            .then(|| ticked_checkboxes(&before, &after))
            .flatten()
    });
    let fills = control_fill.is_some();
    if let Some(detail) = unsupported(&before, &context, fills, context.checkboxes)
        .or_else(|| unsupported(&after, &context, fills, context.checkboxes))
    {
        return Err(context.legacy(PatchErrorCode::UnsupportedStructure, detail));
    }
    validate_indent_kinds(&before, &after, &context, patchable_restyle)?;
    validate_paragraph_clears(&before, &after, &para_deltas, &context, patchable_restyle)?;
    validate_carriers(
        &before,
        &after,
        &seeded_properties,
        &para_inherit,
        &context,
        patchable_restyle,
    )?;
    validate_deltas(
        &para_deltas,
        if patchable_restyle && plain_restyle {
            restyle_key
        } else if patchable_restyle {
            para_key_or_style
        } else {
            para_key
        },
        &context,
    )?;
    if !verify_changes(&before.properties, &para_deltas, &after.properties) {
        return Err(context.legacy(
            PatchErrorCode::UnsupportedKey,
            "key:_originalFormatting paragraph property replay",
        ));
    }
    let old = tokens(&before.units);
    let control_text = control_fill;
    let mut new = if control_text.is_some() {
        tokens(&before.units)
    } else {
        tokens(&after.units)
    };
    if proof.is_none() {
        mark_page_numbers(&old, &mut new, context.page_numbers);
    }
    let old_inherit = inherited_runs(&context, &before.properties, &old);
    let new_inherit = inherited_runs(&context, &after.properties, &new);
    let align = || match alignment(&old, &new, &context) {
        Ok(retained) => Ok(retained),
        Err(detail @ "ambiguous: nonunique content alignment") => {
            drawing_text_alignment(&old, &new, context.package_depth)
                .or_else(|| {
                    patchable_restyle
                        .then(|| single_run_insertion_alignment(&before, &after, &new))
                        .flatten()
                })
                .ok_or_else(|| context.legacy(PatchErrorCode::AmbiguousAlignment, detail))
        }
        Err(detail) => Err(context.legacy(PatchErrorCode::AmbiguousAlignment, detail)),
    };
    let (retained, recorded, donors) = if let Some(proof) = proof {
        let donors = DonorIndex::new(&old);
        let (retained, edits) = recorded_pairs(proof, &old, &new, &donors)
            .ok_or_else(|| unproven_paragraph(context.ordinal))?;
        (retained, Some(edits), donors)
    } else {
        let retained = align()?;
        (retained, None, DonorIndex::new(&old))
    };
    let mut recorded = recorded.map(Vec::into_iter);
    let offsets = &donors.offsets;
    let mut text_edits = Vec::new();
    let mut run_edits: Vec<RunEditV1> = Vec::new();
    let mut replay = Vec::new();
    let mut previous_run: Option<(usize, usize)> = None;
    let source_runs = OnceCell::new();
    let misplaces = OnceCell::new();
    let stays = || *misplaces.get_or_init(|| context.stays_with_the_part());
    let touches = |reason: &str, marker: bool| {
        let whole = marker || stays() || marks(&before) != marks(&after);
        let alone = if whole { "" } else { ALONE };
        context.legacy(
            PatchErrorCode::UnsupportedStructure,
            format!("{reason}{alone}"),
        )
    };
    let mut run_changes = Vec::new();
    let mut previous = (0, 0);
    let end = (old.len(), new.len());
    for &(i, j) in retained.iter().chain(std::iter::once(&end)) {
        while i != previous.0 || j != previous.1 {
            let (i, j, recorded_donor) = if let Some(edits) = &mut recorded {
                let edit = edits
                    .next()
                    .ok_or_else(|| unproven_paragraph(context.ordinal))?;
                if !(previous.0..=i).contains(&edit.old_end)
                    || !(previous.1..=j).contains(&edit.new_end)
                    || (edit.old_end, edit.new_end) == previous
                {
                    return Err(unproven_paragraph(context.ordinal));
                }
                (edit.old_end, edit.new_end, edit.donor)
            } else {
                (i, j, None)
            };
            let removed = old
                .get(previous.0..i)
                .ok_or_else(|| unproven_paragraph(context.ordinal))?;
            let inserted = new
                .get(previous.1..j)
                .ok_or_else(|| unproven_paragraph(context.ordinal))?;
            if removed.iter().chain(inserted).any(field_atom) {
                return Err(context.legacy(
                    PatchErrorCode::UnsupportedStructure,
                    "field: edit touches a field",
                ));
            }
            if i == previous.0
                && (old[..i].last().is_some_and(field_atom) || old.get(i).is_some_and(field_atom))
            {
                if stays() {
                    return Err(context.legacy(
                        PatchErrorCode::UnsupportedStructure,
                        "field: insertion at field edge",
                    ));
                }
                field_edge.set(true);
            }
            if removed.iter().chain(inserted).any(|token| !token.is_text()) {
                let marker = removed.iter().chain(inserted).any(marker_atom);
                return Err(touches("marker: edit touches an atom", marker));
            }
            // Text typed right after a field, or before one that opens the paragraph.
            let beside_field = Some(i.saturating_sub(1))
                .filter(|&at| i == previous.0 && old.get(at).is_some_and(field_atom));
            let donor_at = beside_field.or_else(|| donors.text_donor(previous.0, i));
            let donor = match beside_field {
                Some(at) => DonorV1::At { at: offsets[at] },
                None => donors.donor(previous.0, i, &context)?,
            };
            if recorded.is_some()
                && recorded_donor.is_none()
                && !removed.is_empty()
                && !inserted.is_empty()
                && !replaces_one_format(
                    &old,
                    previous.0..i,
                    inserted,
                    source_runs
                        .get_or_init(|| self::source_runs(context.source_paragraph?()?, &old))
                        .as_ref(),
                )
            {
                return Err(unproven_paragraph(context.ordinal));
            }
            let donor = if let Some(recorded) = recorded_donor {
                if recorded != donor {
                    return Err(unproven_paragraph(context.ordinal));
                }
                recorded
            } else {
                donor
            };
            let mark_attrs = mark_attrs(&before);
            let donor_attrs = donor_at.map_or(&mark_attrs, |at| old[at].attrs.as_ref());
            if removed
                .iter()
                .any(|token| token.attrs.get("hyperlink") != donor_attrs.get("hyperlink"))
            {
                return Err(context.legacy(
                    PatchErrorCode::UnsupportedStructure,
                    "hyperlink: edit crosses wrappers",
                ));
            }
            if i == previous.0
                && i > 0
                && i < old.len()
                && old[i - 1].attrs.get("hyperlink") != old[i].attrs.get("hyperlink")
            {
                return Err(context.legacy(
                    PatchErrorCode::AmbiguousDonor,
                    "hyperlink: insertion at wrapper edge",
                ));
            }
            let mut insert: Vec<InsertedTextV1> = Vec::new();
            let mut previous_insert: Option<usize> = None;
            for (at, token) in inserted.iter().enumerate() {
                let inherit = &new_inherit[previous.1 + at];
                let same_run = previous_insert
                    .is_some_and(|previous| Rc::ptr_eq(&inserted[previous].attrs, &token.attrs));
                if !same_run {
                    let donor_inherit =
                        donor_at.map_or(&seeded_mark, |at| old_inherit[at].as_ref());
                    if token.attrs.get("runStyle") != donor_attrs.get("runStyle")
                        || (!patchable_restyle && inherit.as_ref() != donor_inherit)
                    {
                        return Err(context.restyle("inserted run inheritance"));
                    }
                    let changes = deltas(donor_attrs, &token.attrs);
                    widened.set(widened.get() || widens(&changes));
                    validate_theme_fonts(donor_attrs, &changes, &context, rules)?;
                    validate_deltas(&changes, rules.run_key(), &context)?;
                    if token.attrs.get("hyperlink") != donor_attrs.get("hyperlink") {
                        let code = PatchErrorCode::UnsupportedStructure;
                        return Err(context.legacy(code, "hyperlink: mutation"));
                    }
                }
                let (Content::Text(value) | Content::PageNumber(value)) = token.content else {
                    unreachable!()
                };
                if let Some(last) = insert.last_mut()
                    && (same_run || (last.attrs == *token.attrs && last.inherit == **inherit))
                {
                    last.text.push(value);
                } else {
                    insert.push(InsertedTextV1 {
                        text: value.to_string(),
                        attrs: token.attrs.as_ref().clone(),
                        inherit: inherit.as_ref().clone(),
                    });
                }
                previous_insert = Some(at);
            }
            text_edits.push(TextEditV1 {
                from: offsets[previous.0],
                to: offsets[i],
                insert,
                donor,
            });
            replay.extend_from_slice(inserted);
            previous = (i, j);
        }
        if i < old.len() {
            if j >= new.len() {
                return Err(unproven_paragraph(context.ordinal));
            }
            if old[i].attrs.get("runStyle") != new[j].attrs.get("runStyle")
                || (!patchable_restyle && !same_attrs(&old_inherit[i], &new_inherit[j]))
            {
                return Err(context.restyle("run inheritance"));
            }
            if retained_atom(&old[i]) && !same_attrs(&old[i].attrs, &new[j].attrs) {
                let reason = "marker: formatting touches a marker atom";
                return Err(touches(reason, marker_atom(&old[i])));
            }
            let same_run = previous_run.is_some_and(|(old_at, new_at)| {
                Rc::ptr_eq(&old[old_at].attrs, &old[i].attrs)
                    && Rc::ptr_eq(&new[new_at].attrs, &new[j].attrs)
                    && Rc::ptr_eq(&before.run_carriers[old_at], &before.run_carriers[i])
                    && Rc::ptr_eq(&after.run_carriers[new_at], &after.run_carriers[j])
                    && Rc::ptr_eq(&old_inherit[old_at], &old_inherit[i])
                    && Rc::ptr_eq(&new_inherit[new_at], &new_inherit[j])
            });
            if !same_run {
                for change in deltas(&before.run_carriers[i], &after.run_carriers[j]) {
                    let key = &change.path[0];
                    if old[i].attrs.get(key) == new[j].attrs.get(key)
                        && old[i].attrs.get("runStyle") == new[j].attrs.get("runStyle")
                        && before.properties.get("pStyle") == after.properties.get("pStyle")
                    {
                        return Err(context.legacy(
                            PatchErrorCode::UnsupportedKey,
                            format!("key:{key}.inheritedHyperlink"),
                        ));
                    }
                }
                run_changes = deltas(&old[i].attrs, &new[j].attrs);
                widened.set(widened.get() || widens(&run_changes));
                validate_theme_fonts(&old[i].attrs, &run_changes, &context, rules)?;
                validate_deltas(&run_changes, rules.run_key(), &context)?;
                if !verify_changes(&old[i].attrs, &run_changes, &new[j].attrs) {
                    return Err(context.legacy(
                        PatchErrorCode::UnsupportedKey,
                        "key:runStyle run property replay",
                    ));
                }
            }
            let inherit = &new_inherit[j];
            if !run_changes.is_empty() && !readonly_atom(&old[i], context.package_depth) {
                // Text typed here stands between two edits: the writer takes none that overlap.
                let typed = !context.permissions
                    && text_edits.last().is_some_and(|edit| edit.to == offsets[i]);
                if let Some(last) = run_edits.last_mut()
                    && last.to == offsets[i]
                    && !typed
                    && (same_run
                        || (last.deltas == run_changes
                            && last.target == *new[j].attrs
                            && last.inherit == **inherit))
                {
                    last.to = offsets[i + 1];
                } else {
                    run_edits.push(RunEditV1 {
                        from: offsets[i],
                        to: offsets[i + 1],
                        deltas: run_changes.clone(),
                        target: new[j].attrs.as_ref().clone(),
                        inherit: inherit.as_ref().clone(),
                    });
                }
            }
            previous_run = Some((i, j));
            replay.push(Token {
                content: old[i].content.clone(),
                attrs: new[j].attrs.clone(),
            });
        }
        previous = (i + 1, j + 1);
    }
    if recorded.is_some_and(|mut edits| edits.next().is_some()) {
        return Err(unproven_paragraph(context.ordinal));
    }
    if replay != new {
        return Err(context.legacy(
            PatchErrorCode::AmbiguousAlignment,
            "ambiguous: content replay differs",
        ));
    }
    let language_only = !settled
        && text_edits.is_empty()
        && run_edits
            .iter()
            .flat_map(|edit| &edit.deltas)
            .chain(&para_deltas)
            .all(|delta| delta.path.first().is_some_and(|key| key == "language"));
    if !language_only
        && (has_run_revisions(&before)
            || has_run_revisions(&after)
            || context.metadata.is_some_and(|metadata| {
                metadata.patch_has_run_revisions(context.story, context.session_key)
            }))
    {
        return Err(context.legacy(
            PatchErrorCode::UnsupportedStructure,
            "tc: run property revision",
        ));
    }
    validate_markers(&before, &after, &text_edits, &context).map_err(|legacy| {
        // A field paragraph declines as one so the save keeps its source.
        if old.iter().any(field_atom) {
            context.legacy(
                PatchErrorCode::UnsupportedStructure,
                "field: markers around a field",
            )
        } else {
            legacy
        }
    })?;
    let mut seed_properties = verification_properties(&before, context.seeded_markers);
    let mut result_properties = verification_properties(&after, context.live_markers);
    let para_deltas = if patchable_restyle && plain_restyle {
        for properties in [&mut seed_properties, &mut result_properties] {
            properties.retain(|key, _| key == "pStyle" || !restyle_key(std::slice::from_ref(key)));
        }
        let changes = deltas(&seed_properties, &result_properties);
        validate_deltas(&changes, para_key_or_style, &context)?;
        changes
    } else {
        para_deltas
    };
    let inherit = InheritanceV1 {
        paragraph: seeded_properties,
        runs: before
            .units
            .iter()
            .map(|unit| {
                let attrs = match unit {
                    UnitV1::Text { attrs, .. } | UnitV1::Atom { attrs, .. } => attrs,
                };
                run_inheritance(&context, &before.properties, attrs)
            })
            .collect(),
        paragraph_mark: seeded_mark,
    };
    for (at, seeded) in seeded_shapes {
        before.units[at] = seeded;
    }
    let seed = SeedV1 {
        inherit,
        unit_sha256: unit_sha256(&before.units),
        properties: seed_properties,
        units: before.units,
    };
    Ok(ParagraphPatchV1 {
        ordinal: context.ordinal,
        session_key: context.session_key.to_owned(),
        seed,
        control_text: control_text.clone(),
        atom_edits,
        text_edits,
        run_edits,
        para_deltas,
        para_inherit,
        mark_inherit,
        result_sha256: if control_text.is_some() {
            result_sha256(&after.units, &result_properties)
        } else {
            result_sha256(&units(&replay), &result_properties)
        },
        front: None,
        inheritance: if context.metadata.is_some() && !context.stale_inheritance {
            InheritanceStateV1::Current
        } else {
            InheritanceStateV1::Unknown
        },
    })
}

fn verification_properties(snapshot: &Snapshot, markers: &[(u32, String, bool)]) -> Attrs {
    let mut properties = snapshot.properties.clone();
    if let Some(formatting) = snapshot
        .carriers
        .get("_originalFormatting")
        .and_then(|value| value.get("runProperties"))
        .filter(|value| !value.is_null())
    {
        properties.insert("defaultTextFormatting".to_owned(), formatting.clone());
    }
    if let Some(bookmarks) = snapshot.carriers.get("bookmarks") {
        properties.insert("bookmarks".to_owned(), bookmarks.clone());
    }
    if !markers.is_empty() {
        properties.insert("markers".to_owned(), json!(markers));
    }
    properties
}

fn readonly_atom(token: &Token, depth: usize) -> bool {
    marker_atom(token)
        || matches!(&token.content,
        Content::Atom(kind, payload) if preserved_drawing(kind, payload, depth))
}

fn marker_atom(token: &Token) -> bool {
    matches!(
        &token.content,
        Content::Atom(kind, payload)
            if kind == "field"
                && payload.get("modelKind").and_then(Value::as_str) == Some("commentReference")
    )
}

fn retained_atom(token: &Token) -> bool {
    matches!(&token.content, Content::Atom(kind, _) if kind != "break" && kind != "noteRef")
}

fn shifted_marker(at: u32, edits: &[TextEditV1]) -> Option<u32> {
    let mut shifted = i64::from(at);
    for edit in edits {
        if edit.from <= at && at <= edit.to {
            return None;
        }
        if edit.to < at {
            let inserted: usize = edit
                .insert
                .iter()
                .map(|run| run.text.encode_utf16().count())
                .sum();
            shifted += inserted as i64 - i64::from(edit.to - edit.from);
        }
    }
    u32::try_from(shifted).ok()
}

fn validate_markers(
    before: &Snapshot,
    after: &Snapshot,
    edits: &[TextEditV1],
    context: &PatchContext<'_>,
) -> Result<(), LegacyParagraphV1> {
    let failure = || context.legacy(PatchErrorCode::UnsupportedStructure, BOOKMARK_REFUSALS[0]);
    let moved: Option<Vec<_>> = context
        .seeded_markers
        .iter()
        .map(|(at, key, end)| Some((shifted_marker(*at, edits)?, key.clone(), *end)))
        .collect();
    if moved.as_deref() != Some(context.live_markers) {
        return Err(failure());
    }
    let mut offset = 0;
    for token in tokens(&before.units) {
        let end = offset + token.width();
        if marker_atom(&token)
            && edits
                .iter()
                .any(|edit| edit.from <= end && offset <= edit.to)
        {
            return Err(failure());
        }
        offset = end;
    }
    let mut bookmarks = before.carriers.get("bookmarks").cloned();
    if let Some(Value::Array(markers)) = &mut bookmarks {
        for marker in markers {
            let at = marker
                .get("offset")
                .and_then(Value::as_u64)
                .and_then(|at| u32::try_from(at).ok())
                .ok_or_else(failure)?;
            let moved = shifted_marker(at, edits).ok_or_else(|| {
                let mut refusal = failure();
                if !context.stays_with_the_part() && marks(before) == marks(after) {
                    refusal.detail.push_str(ALONE);
                }
                refusal
            })?;
            marker["offset"] = json!(moved);
        }
    }
    if bookmarks.as_ref() != after.carriers.get("bookmarks") {
        return Err(failure());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn settled(legacy: &LegacyParagraphV1, alone: bool) -> String {
        let mut legacy = legacy.clone();
        settle(&mut legacy, alone);
        legacy.detail
    }

    fn paragraph(text: &str, properties: Value) -> Vec<StorySegment> {
        let properties = properties
            .as_object()
            .unwrap()
            .iter()
            .map(|(key, value)| {
                let value = crate::seed::any_from_value(value.clone()).unwrap();
                (key.clone(), value)
            })
            .collect();
        vec![
            StorySegment {
                content: SegmentContent::Text(text.to_owned()),
                attributes: BTreeMap::new(),
            },
            StorySegment {
                content: SegmentContent::Pilcrow(crate::ParagraphProperties {
                    para_id: "p1".to_owned(),
                    values: properties,
                }),
                attributes: BTreeMap::new(),
            },
        ]
    }

    fn context<'a>() -> PatchContext<'a> {
        PatchContext {
            ordinal: 0,
            package_depth: 0,
            session_key: "p1",
            story: "body",
            metadata: None,
            source_paragraph: None,
            source: None,
            stale_inheritance: false,
            seeded_markers: &[],
            live_markers: &[],
            page_numbers: &[],
            checkboxes: false,
            loose_marks: None,
            next_changes: None,
            tables_change: false,
            permissions: false,
        }
    }

    #[test]
    fn a_complex_field_counting_later_paragraphs_is_not_closed() {
        let payload = |data: Value| {
            Attrs::from([
                ("modelKind".to_owned(), json!("field")),
                ("fieldKind".to_owned(), json!("complex")),
                ("fieldData".to_owned(), json!(data.to_string())),
            ])
        };
        let closed = json!({"structuredResult": {"inline": []}});
        assert!(closed_field(&payload(closed), 0));
        for key in ["structuredCode", "structuredResult"] {
            let spanning = json!({ key: {"inline": [], "blockCount": 1} });
            assert!(!closed_field(&payload(spanning), 0), "{key}");
        }
    }

    #[test]
    fn retained_drawing_atoms_allow_neighbour_text_but_no_payload_or_format_changes() {
        let mut before = paragraph("old", json!({}));
        before.insert(
            1,
            StorySegment {
                content: SegmentContent::OtherEmbed {
                    kind: "shape".to_owned(),
                    payload: BTreeMap::from([("id".to_owned(), Any::String("box".into()))]),
                },
                attributes: BTreeMap::new(),
            },
        );
        let mut after = before.clone();
        after[0].content = SegmentContent::Text("new".to_owned());
        let patch = diff_paragraph_v1(&before, &after, context()).unwrap();
        assert!(!patch.text_edits.is_empty());
        assert!(patch.run_edits.is_empty());
        for payload in [false, true] {
            let mut changed = after.clone();
            if payload {
                let SegmentContent::OtherEmbed { payload, .. } = &mut changed[1].content else {
                    unreachable!()
                };
                payload.insert("id".to_owned(), Any::String("other".into()));
            } else {
                changed[1]
                    .attributes
                    .insert("bold".to_owned(), Any::Bool(true));
            }
            let legacy = diff_paragraph_v1(&before, &changed, context()).unwrap_err();
            assert_eq!(legacy.code, PatchErrorCode::UnsupportedStructure);
            assert!(settled(&legacy, true).starts_with("ambiguous:"));
        }
    }

    #[test]
    fn homogeneous_replacements_keep_retained_atoms_outside_the_edit() {
        for drawing in [false, true] {
            let mut before = paragraph("Caption ", json!({}));
            if drawing {
                before.insert(
                    1,
                    StorySegment {
                        content: SegmentContent::OtherEmbed {
                            kind: "shape".to_owned(),
                            payload: BTreeMap::from([("id".to_owned(), Any::String("box".into()))]),
                        },
                        attributes: BTreeMap::new(),
                    },
                );
            }
            let mut after = before.clone();
            after[0].content = SegmentContent::Text("Title ".to_owned());
            let drawing = if drawing {
                "<w:r><w:drawing/></w:r>"
            } else {
                ""
            };
            let xml = format!(
                "<w:p><w:r><w:t xml:space=\"preserve\">Caption </w:t></w:r>{drawing}</w:p>"
            );
            let source = || Some(xml.as_str());
            let patch = diff_paragraph_v1(
                &before,
                &after,
                PatchContext {
                    source_paragraph: Some(&source),
                    ..context()
                },
            )
            .unwrap();
            assert_eq!(patch.text_edits.len(), 1);
            let edit = &patch.text_edits[0];
            assert_eq!((edit.from, edit.to), (0, 7));
            assert_eq!(edit.insert.len(), 1);
            assert_eq!(edit.insert[0].text, "Title");
            assert!(patch.run_edits.is_empty());
        }
    }

    #[test]
    fn ambiguous_replacements_across_different_run_properties_are_legacy() {
        let mut before = paragraph("Cap", json!({}));
        before.insert(
            1,
            StorySegment {
                content: SegmentContent::Text("tion".to_owned()),
                attributes: BTreeMap::from([("bold".to_owned(), Any::Bool(true))]),
            },
        );
        let mut after = before.clone();
        after[0].content = SegmentContent::Text("Tit".to_owned());
        after[1].content = SegmentContent::Text("le".to_owned());
        let legacy = diff_paragraph_v1(&before, &after, context()).unwrap_err();
        assert_eq!(legacy.code, PatchErrorCode::AmbiguousAlignment);
    }

    fn bookmarks(start: u32, end: u32) -> Value {
        json!({ "bookmarks": [
            { "id": 1, "name": "mark", "kind": "start", "offset": start },
            { "id": 1, "kind": "end", "offset": end }
        ] })
    }

    fn whole_word_replacement() -> Proof {
        Proof {
            seed_width: 6,
            live_width: 6,
            edits: vec![crate::provenance::ProvenEdit {
                from: 0,
                to: 6,
                live_from: 0,
                live_to: 6,
                donor: Some(DonorV1::At { at: 0 }),
            }],
        }
    }

    #[test]
    fn base_replaces_a_recorded_whole_word_only_if_raw_run_properties_match() {
        let seeded = paragraph("aKEEPz", json!({}));
        let live = paragraph("bKEEPy", json!({}));
        let proof = whole_word_replacement();
        let base = diff_paragraph_v1(&seeded, &live, context()).unwrap();
        let (recorded, _) =
            diff_recorded_paragraph(&seeded, &live, context(), &proof, || None).unwrap();
        assert_eq!(recorded.text_edits.len(), 1);
        assert_eq!(base.text_edits.len(), 2);

        for (kept_property, last_property, uses_base) in [
            ("", "", true),
            ("<w:noProof/>", "", false),
            ("<w:rtl/>", "", false),
            ("<w:noProof/>", "<w:rPr><w:noProof/></w:rPr>", false),
        ] {
            let keep = if kept_property.is_empty() {
                "<w:r><w:t>KEEP</w:t></w:r>".to_owned()
            } else {
                format!("<w:r><w:rPr>{kept_property}</w:rPr><w:t>KEEP</w:t></w:r>")
            };
            let source = ParagraphPatchSource::new(format!(
                "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>a</w:t></w:r>{keep}<w:r>{last_property}<w:t>z</w:t></w:r></w:p>"
            ));
            let (patch, used_base) =
                diff_recorded_paragraph(&seeded, &live, context(), &proof, || Some((&source, 0)))
                    .unwrap();
            assert_eq!(used_base, uses_base, "{kept_property} {last_property}");
            if uses_base {
                assert_eq!(patch, base);
                let xml = source
                    .base_preserving_more_runs(0, &patch, &recorded, 0)
                    .unwrap();
                assert!(xml.contains(&keep));
            } else {
                assert_eq!(patch, recorded);
            }
        }
    }

    #[test]
    fn base_replaces_a_recorded_edit_that_crosses_a_permission_range() {
        use docx_parse::serializer::{S13SaveRequest, write_docx_s13_parts_with_report};
        use sha2::{Digest, Sha256};

        let seeded = paragraph("aKEEPz", json!({}));
        let live = paragraph("bKEEPy", json!({}));
        let proof = whole_word_replacement();
        let range = concat!(
            r#"<w:permStart w:edGrp="everyone" w:id="7"/>"#,
            "<w:r><w:rPr><w:noProof/></w:rPr><w:t>EE</w:t></w:r>",
            r#"<w:permEnd w:id="7"/>"#,
        );
        let source = ParagraphPatchSource::new(format!(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>aK</w:t></w:r>{range}<w:r><w:t>Pz</w:t></w:r></w:p>"#
        ));
        let (recorded, _) =
            diff_recorded_paragraph(&seeded, &live, context(), &proof, || None).unwrap();
        let (patch, used_base) =
            diff_recorded_paragraph(&seeded, &live, context(), &proof, || Some((&source, 0)))
                .unwrap();
        assert!(used_base);
        assert_eq!(patch, diff_paragraph_v1(&seeded, &live, context()).unwrap());
        let xml = source
            .base_preserving_more_runs(0, &patch, &recorded, 0)
            .unwrap();
        assert!(xml.contains(range));

        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{}</w:body></w:document>"#,
            source.as_str()
        );
        let part = "word/document.xml";
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
            "document": {"content": [{"type": "paragraph", "sourceOrdinal": 0, "content": [{
                "type": "run", "content": [{"type": "text", "text": "bKEEPy"}]
            }]}]},
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"splicedParts": [{
                "part": part, "sha256": format!("{:x}", Sha256::digest(xml.as_bytes())),
                "paragraphs": [0], "changed": [0], "paragraphPatches": [recorded]
            }]}
        }))
        .unwrap();
        let (_, report) =
            write_docx_s13_parts_with_report(request, &[(part.to_owned(), xml.into_bytes())], None)
                .unwrap();
        assert_eq!(
            report.warnings,
            ["DOCX_MINIMAL_PATCH replace counts {\"marker\":1}"]
        );
    }

    #[test]
    fn reversed_recorded_ranges_do_not_produce_a_patch() {
        let seeded = paragraph("abc", json!({}));
        let live = paragraph("aXc", json!({}));
        let proof = Proof {
            seed_width: 3,
            live_width: 3,
            edits: vec![crate::provenance::ProvenEdit {
                from: 1,
                to: 0,
                live_from: 1,
                live_to: 0,
                donor: Some(DonorV1::At { at: 0 }),
            }],
        };
        let error =
            diff_recorded_paragraph(&seeded, &live, context(), &proof, || None).unwrap_err();
        assert_eq!(error, unproven_paragraph(0));
    }

    #[test]
    fn unproven_donor_after_a_widened_run_edit_does_not_produce_a_patch() {
        let seeded = paragraph("abc", json!({}));
        let mut live = paragraph("a", json!({}));
        live[0].attributes.insert(
            "characterSpacing".to_owned(),
            crate::seed::any_from_value(json!({ "spacing": 20 })).unwrap(),
        );
        live.insert(1, paragraph("Xc", json!({})).remove(0));
        let proof = Proof {
            seed_width: 3,
            live_width: 3,
            edits: vec![crate::provenance::ProvenEdit {
                from: 1,
                to: 2,
                live_from: 1,
                live_to: 2,
                donor: Some(DonorV1::At { at: 0 }),
            }],
        };
        let base = diff_paragraph_v1(&seeded, &live, context()).unwrap();
        assert_eq!(base.run_edits.len(), 1);
        assert_eq!(base.text_edits.len(), 1);
        let error =
            diff_recorded_paragraph(&seeded, &live, context(), &proof, || None).unwrap_err();
        assert_eq!(error, unproven_paragraph(0));
    }

    #[test]
    fn a_run_clear_beside_a_marker_change_keeps_the_reason_of_the_run_clear() {
        let fonts = json!({ "ascii": "Calibri", "asciiTheme": "minorHAnsi" });
        let spacing = json!({ "spacing": 20 });
        let markers = [(1, "1".to_owned(), false)];
        for (key, value, detail) in [
            ("fontFamily", fonts, "ambiguous: theme font"),
            ("characterSpacing", spacing, "key:characterSpacing"),
        ] {
            let mut before = paragraph("abc", json!({}));
            before[0]
                .attributes
                .insert(key.to_owned(), crate::seed::any_from_value(value).unwrap());
            let after = paragraph("abc", json!({}));
            let patch = diff_paragraph_v1(&before, &after, context()).unwrap();
            assert_eq!(patch.run_edits.len(), 1);
            let marked = PatchContext {
                seeded_markers: &markers,
                ..context()
            };
            let legacy = diff_paragraph_v1(&before, &after, marked).unwrap_err();
            assert!(legacy.detail.starts_with(detail), "{}", legacy.detail);
        }
    }

    #[test]
    fn text_typed_into_formatted_text_stands_between_two_formatting_edits() {
        let bold = |text: &str| {
            let mut segments = paragraph(text, json!({}));
            let attributes = &mut segments[0].attributes;
            attributes.insert("bold".to_owned(), Any::Bool(true));
            segments
        };
        let patch = diff_paragraph_v1(&paragraph("abc", json!({})), &bold("aXbc"), context());
        let patch = patch.unwrap();
        let formatted: Vec<_> = (patch.run_edits.iter())
            .map(|edit| (edit.from, edit.to))
            .collect();
        assert_eq!(formatted, [(0, 1), (1, 3)]);
        assert_eq!((patch.text_edits[0].from, patch.text_edits[0].to), (1, 1));
        let beside_passages = PatchContext {
            permissions: true,
            ..context()
        };
        let before = paragraph("abc", json!({}));
        let patch = diff_paragraph_v1(&before, &bold("aXbc"), beside_passages).unwrap();
        assert_eq!(patch.run_edits.len(), 1);
    }

    #[test]
    fn cached_bookmarks_must_match_the_script_transform() {
        let before = paragraph("abcd", bookmarks(1, 3));
        let after = paragraph("Xabcd", bookmarks(1, 3));
        let legacy = diff_paragraph_v1(&before, &after, context()).unwrap_err();
        assert_eq!(legacy.code, PatchErrorCode::UnsupportedStructure);
        // The bookmarks are not the ones the text edit leaves: the whole part is written.
        assert_eq!(settled(&legacy, true), BOOKMARK_REFUSALS[0]);
        let over_the_edge = paragraph("ad", bookmarks(1, 1));
        let legacy = diff_paragraph_v1(&before, &over_the_edge, context()).unwrap_err();
        assert_eq!(settled(&legacy, true), BOOKMARK_REFUSALS[1]);
        assert_eq!(settled(&legacy, false), BOOKMARK_REFUSALS[0]);
        // Another came with the edit: its other end may stand beside the paragraph.
        let mut joined = bookmarks(1, 1);
        let end = json!({ "id": 5, "kind": "end", "offset": 2 });
        joined["bookmarks"].as_array_mut().unwrap().push(end);
        let legacy = diff_paragraph_v1(&before, &paragraph("ad", joined), context()).unwrap_err();
        assert_eq!(settled(&legacy, true), BOOKMARK_REFUSALS[0]);
    }

    #[test]
    fn an_object_put_in_with_new_bookmarks_writes_the_whole_part() {
        let with_break = |properties| {
            let mut segments = paragraph("abcd", properties);
            segments.insert(
                0,
                StorySegment {
                    content: SegmentContent::OtherEmbed {
                        kind: "break".to_owned(),
                        payload: BTreeMap::new(),
                    },
                    attributes: BTreeMap::new(),
                },
            );
            segments
        };
        let mut other = bookmarks(1, 3);
        other["bookmarks"][0]["name"] = json!("other");
        for (was, properties, prefix) in [
            (json!({}), json!({}), "ambiguous:"),
            (json!({}), bookmarks(1, 3), "marker:"),
            (bookmarks(1, 3), bookmarks(2, 4), "ambiguous:"),
            (other, bookmarks(2, 4), "marker:"),
        ] {
            let before = paragraph("abcd", was);
            let legacy = diff_paragraph_v1(&before, &with_break(properties), context());
            assert_eq!(
                settled(&legacy.unwrap_err(), true),
                format!("{prefix} edit touches an atom")
            );
        }
    }

    #[test]
    fn result_hash_covers_transformed_bookmarks() {
        let before = paragraph("abcd", bookmarks(1, 3));
        let after = paragraph("Xabcd", bookmarks(2, 4));
        let patch = diff_paragraph_v1(&before, &after, context()).unwrap();
        let target = vec![UnitV1::Text {
            text: "Xabcd".to_owned(),
            attrs: Attrs::new(),
        }];
        let properties = serde_json::from_value(bookmarks(2, 4)).unwrap();
        let expected_hash = result_sha256(&target, &properties);
        assert_eq!(patch.result_sha256, expected_hash);
        assert_eq!(
            patch.seed.properties,
            serde_json::from_value::<Attrs>(bookmarks(1, 3)).unwrap()
        );
    }

    #[test]
    fn result_hash_covers_live_comment_marker_positions() {
        let before = paragraph("abcd", json!({}));
        let after = paragraph("Xabcd", json!({}));
        let seeded = [
            (1, "comment:1".to_owned(), false),
            (3, "comment:1".to_owned(), true),
        ];
        let live = [
            (2, "comment:1".to_owned(), false),
            (4, "comment:1".to_owned(), true),
        ];
        let patch = diff_paragraph_v1(
            &before,
            &after,
            PatchContext {
                seeded_markers: &seeded,
                live_markers: &live,
                ..context()
            },
        )
        .unwrap();
        let target = vec![UnitV1::Text {
            text: "Xabcd".to_owned(),
            attrs: Attrs::new(),
        }];
        let properties = Attrs::from([("markers".to_owned(), json!(live))]);
        let expected_hash = result_sha256(&target, &properties);
        assert_eq!(patch.result_sha256, expected_hash);
    }

    #[test]
    fn empty_object_deltas_check_leaves_in_both_slots() {
        for (key, leaf, paragraph) in [
            ("fontFamily", "hint", false),
            ("fontSize", "unknown", false),
            ("underline", "unknown", false),
            ("alignment", "unknown", true),
        ] {
            let accepts: fn(&[String]) -> bool = if paragraph { para_key } else { run_key };
            let empty = Attrs::from([(key.to_owned(), json!({}))]);
            let unknown = Attrs::from([(key.to_owned(), json!({ (leaf): "value" }))]);
            for (before, after) in [(&empty, &unknown), (&unknown, &empty)] {
                let changes = deltas(before, after);
                let legacy = validate_deltas(&changes, accepts, &context()).unwrap_err();
                assert_eq!(legacy.code, PatchErrorCode::UnsupportedKey);
                assert_eq!(legacy.detail, format!("key:{key}.{leaf}"));
            }
        }
    }

    #[test]
    fn numbered_restyle_with_direct_numbering_stays_a_patch() {
        let numbering = json!({"numId": 43, "ilvl": 0});
        let before = paragraph(
            "x",
            json!({
                "pStyle": "ListParagraph",
                "numPr": numbering.clone(),
                "_originalFormatting": {"styleId": "ListParagraph", "numPr": numbering.clone()}
            }),
        );
        let after = paragraph(
            "x",
            json!({
                "pStyle": "Heading1",
                "numPr": numbering.clone(),
                "_originalFormatting": {"styleId": "Heading1", "numPr": numbering.clone()}
            }),
        );
        let patch = diff_paragraph_v1(&before, &after, context()).unwrap();
        assert_eq!(patch.para_deltas.len(), 1);
        assert_eq!(patch.para_deltas[0].path, ["pStyle"]);
    }

    #[test]
    fn numbered_restyle_refuses_repeated_alignment_without_one_source_run() {
        for boundaries in [
            Value::Null,
            json!([{"text": "Some "}, {"text": "heading"}]),
            json!([{"text": "other text"}]),
        ] {
            let paragraph = |text, style| {
                paragraph(
                    text,
                    json!({
                        "pStyle": style,
                        "numPr": {"numId": 43, "ilvl": 0},
                        "_originalFormatting": {
                            "styleId": style, "numPr": {"numId": 43, "ilvl": 0}
                        },
                        "_originalRunBoundaries": boundaries
                    }),
                )
            };
            let legacy = diff_paragraph_v1(
                &paragraph("Some heading", "ListParagraph"),
                &paragraph("Some Some heading", "Heading1"),
                context(),
            )
            .unwrap_err();
            assert_eq!(legacy.code, PatchErrorCode::AmbiguousAlignment);
            assert_eq!(legacy.detail, "ambiguous: nonunique content alignment");
        }
    }

    #[test]
    fn numbered_restyle_with_a_direct_change_is_not_a_patch() {
        let numbering = json!({"numId": 43, "ilvl": 0});
        let before = paragraph(
            "x",
            json!({
                "pStyle": "ListParagraph",
                "numPr": numbering.clone(),
                "_originalFormatting": {"styleId": "ListParagraph", "numPr": numbering.clone()}
            }),
        );
        let after = paragraph(
            "x",
            json!({
                "pStyle": "Heading1",
                "numPr": numbering.clone(),
                "alignment": "center",
                "_originalFormatting": {
                    "styleId": "Heading1", "numPr": numbering.clone(), "alignment": "center"
                }
            }),
        );
        let legacy = diff_paragraph_v1(&before, &after, context()).unwrap_err();
        assert_eq!(legacy.code, PatchErrorCode::UnsupportedStructure);
        assert!(legacy.detail.starts_with("restyle:"));
    }

    #[test]
    fn numbered_restyle_with_an_unexplained_mark_change_is_not_a_patch() {
        let paragraph = |style: &str, italic: bool| {
            paragraph(
                "x",
                json!({
                    "pStyle": style,
                    "numPr": {"numId": 43, "ilvl": 0},
                    "defaultTextFormatting": {"italic": italic},
                    "_originalFormatting": {
                        "styleId": style,
                        "numPr": {"numId": 43, "ilvl": 0},
                        "runProperties": {"italic": true}
                    }
                }),
            )
        };
        let legacy = diff_paragraph_v1(
            &paragraph("ListParagraph", true),
            &paragraph("Heading1", false),
            context(),
        )
        .unwrap_err();
        assert_eq!(legacy.code, PatchErrorCode::UnsupportedKey);
        assert_eq!(legacy.detail, "key:defaultTextFormatting.italic");
    }

    #[test]
    fn inserted_and_split_run_styles_request_restyle_replace() {
        for middle in ["b", "X"] {
            let before = paragraph("abc", json!({}));
            let mut after = paragraph("a", json!({}));
            let mark = after.pop().unwrap();
            after.push(StorySegment {
                content: SegmentContent::Text(middle.to_owned()),
                attributes: BTreeMap::from([(
                    "runStyle".to_owned(),
                    crate::seed::any_from_value(json!({"styleId": "C"})).unwrap(),
                )]),
            });
            after.push(StorySegment {
                content: SegmentContent::Text(if middle == "b" { "c" } else { "bc" }.to_owned()),
                attributes: BTreeMap::new(),
            });
            after.push(mark);
            let legacy = diff_paragraph_v1(&before, &after, context()).unwrap_err();
            assert_eq!(legacy.code, PatchErrorCode::UnsupportedStructure);
            assert!(legacy.detail.starts_with("restyle:"));
        }
    }

    #[test]
    fn scalar_tokens_share_their_runs_formatting() {
        use std::borrow::Borrow;

        let formatting = Attrs::from([
            (
                "fontFamily".to_owned(),
                json!({ "ascii": "Serif", "hAnsi": "Serif" }),
            ),
            ("textColor".to_owned(), json!({ "rgb": "123456" })),
        ]);
        let source = vec![UnitV1::Text {
            text: "a".repeat(50_000),
            attrs: formatting.clone(),
        }];
        let tokens = tokens(&source);
        let first: &Attrs = tokens[0].attrs.borrow();
        let last: &Attrs = tokens[tokens.len() - 1].attrs.borrow();
        assert!(std::ptr::eq(first, last));
        let replay = tokens.clone();
        let replay_attrs: &Attrs = replay[0].attrs.borrow();
        assert!(std::ptr::eq(first, replay_attrs));
        assert_eq!(units(&replay), source);

        let mut before = paragraph("abcd", json!({}));
        before[0].attributes = formatting
            .into_iter()
            .map(|(key, value)| (key, crate::seed::any_from_value(value).unwrap()))
            .collect();
        let before = snapshot(&before).unwrap();
        let tokens = super::tokens(&before.units);
        let inherited = inherited_runs(&context(), &before.properties, &tokens);
        let first: &Attrs = inherited[0].borrow();
        let last: &Attrs = inherited[inherited.len() - 1].borrow();
        assert!(std::ptr::eq(first, last));
    }

    #[test]
    fn a_marked_page_number_replaces_the_whole_result() {
        for (old, new) in [
            ("1", "21"),
            ("1", "12"),
            ("4", "1004"),
            ("21", "1"),
            ("11", "1"),
            ("12", "12"),
        ] {
            let before = paragraph(&format!("😀a\t{old}"), json!({}));
            let edited = old == new;
            let title = if edited { "😀Xa" } else { "😀a" };
            let after = paragraph(&format!("{title}\t{new}"), json!({}));
            let start = 4 + u32::from(edited);
            let range = start..start + new.len() as u32;
            let marked = PatchContext {
                page_numbers: std::slice::from_ref(&range),
                ..context()
            };
            let patch = diff_paragraph_v1(&before, &after, marked).unwrap();
            assert_eq!(patch.text_edits.len(), 1 + usize::from(edited));
            let edit = patch.text_edits.last().unwrap();
            assert_eq!((edit.from, edit.to), (4, 4 + old.len() as u32));
            assert_eq!(edit.donor, DonorV1::At { at: 4 });
            assert_eq!(edit.insert.len(), 1);
            assert_eq!(edit.insert[0].text, new);
            let unchanged = diff_paragraph_v1(&after, &after, marked).unwrap();
            assert!(unchanged.text_edits.is_empty());
        }
    }

    #[test]
    fn donor_index_precomputes_utf16_offsets_and_text_neighbors() {
        let units = vec![
            UnitV1::Atom {
                atom_kind: "noteRef".to_owned(),
                payload: Attrs::new(),
                attrs: Attrs::new(),
            },
            UnitV1::Text {
                text: "😀x".to_owned(),
                attrs: Attrs::new(),
            },
            UnitV1::Atom {
                atom_kind: "break".to_owned(),
                payload: Attrs::new(),
                attrs: Attrs::new(),
            },
        ];
        let tokens = tokens(&units);
        let index = DonorIndex::new(&tokens);
        assert_eq!(index.offsets, [0, 1, 3, 4, 5]);
        assert_eq!(index.previous, [None, None, Some(1), Some(2), Some(2)]);
        assert_eq!(index.next, [Some(1), Some(1), Some(2), None, None]);
        for (from, to, at) in [(0, 0, 1), (1, 3, 1), (2, 2, 1), (4, 4, 3)] {
            assert_eq!(
                index.donor(from, to, &context()).unwrap(),
                DonorV1::At { at }
            );
        }
    }

    #[test]
    fn smart_art_allows_an_ambiguous_text_replacement_beside_an_unchanged_atom() {
        let drawing = StorySegment {
            content: SegmentContent::OtherEmbed {
                kind: "shape".to_owned(),
                payload: BTreeMap::from([(
                    "shapeJson".to_owned(),
                    crate::seed::any_from_value(json!(
                        json!({"drawingXml": "<w:drawing/>"}).to_string()
                    ))
                    .unwrap(),
                )]),
            },
            attributes: BTreeMap::new(),
        };
        let with_drawing = |text| {
            let mut segments = paragraph(text, json!({}));
            let mark = segments.pop().unwrap();
            segments.push(drawing.clone());
            segments.push(StorySegment {
                content: SegmentContent::Text(" and after the diagram.".to_owned()),
                attributes: BTreeMap::new(),
            });
            segments.push(mark);
            segments
        };
        let before = with_drawing("Process overview before ");
        let after = with_drawing("Process overview ahead of ");
        let patch = diff_paragraph_v1(&before, &after, context()).unwrap();
        assert_eq!(patch.text_edits.len(), 1);
        assert_eq!((patch.text_edits[0].from, patch.text_edits[0].to), (17, 23));
        assert_eq!(patch.text_edits[0].insert[0].text, "ahead of");
        assert!(patch.run_edits.is_empty());
        let mut changed = before.clone();
        changed[1]
            .attributes
            .insert("bold".to_owned(), Any::Bool(true));
        let legacy = diff_paragraph_v1(&before, &changed, context()).unwrap_err();
        assert_eq!(
            settled(&legacy, false),
            "marker: formatting touches a marker atom"
        );
        assert_eq!(
            settled(&legacy, true),
            "ambiguous: formatting touches a marker atom"
        );
    }

    #[test]
    fn alignment_limits_only_the_changed_middle() {
        let text = "a".repeat(50_000);
        let before = paragraph(&text, json!({}));
        let after = paragraph(&format!("{text}X"), json!({}));
        let patch = diff_paragraph_v1(&before, &after, context()).unwrap();
        assert_eq!(patch.text_edits.len(), 1);
        let edit = &patch.text_edits[0];
        assert_eq!((edit.from, edit.to), (50_000, 50_000));
        assert_eq!(patch.text_edits[0].donor, DonorV1::At { at: 49_999 });
    }

    #[test]
    fn oversized_alignment_middle_is_legacy() {
        let before = paragraph(&"a".repeat(2_001), json!({}));
        let after = paragraph(&"b".repeat(2_001), json!({}));
        let legacy = diff_paragraph_v1(&before, &after, context()).unwrap_err();
        assert_eq!(legacy.code, PatchErrorCode::AmbiguousAlignment);
        assert_eq!(legacy.detail, "ambiguous: alignment too large");
    }

    #[test]
    fn trimmed_alignment_still_refuses_repeated_text_ambiguity() {
        for (before, after) in [("aaaa", "aaa"), ("abc", "aabc"), ("abca", "abcca")] {
            let before = paragraph(before, json!({}));
            let after = paragraph(after, json!({}));
            let legacy = diff_paragraph_v1(&before, &after, context()).unwrap_err();
            assert_eq!(legacy.code, PatchErrorCode::AmbiguousAlignment);
        }
    }
}
