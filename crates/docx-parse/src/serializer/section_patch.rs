use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::rc::Rc;

use serde::{Deserialize, Serialize};
use serde_json::Value;

use super::context::RecordedParagraphs;
use super::section::serialize_section_properties;
use super::xml_writer::{escape_xml, int_attr};
use crate::paragraph_identity::{Tag, UnusualSpots, tags, unescaped};
use crate::section::{SectionProperties, parse_section_properties};
use crate::xml::{ParseBudget, ParseLimits, parse_xml_strict};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SectionEdits {
    #[serde(default)]
    pub only_sections: bool,
    pub sha256: String,
    pub edits: Vec<SectionEdit>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SectionEdit {
    pub paragraph: Option<usize>,
    /// When set, `paragraph` counts only the body's own paragraphs, of which the written body
    /// must hold exactly this many.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub body_paragraphs: Option<usize>,
    pub donor: Option<usize>,
    pub properties: Value,
}

pub(super) struct Node<'a> {
    pub(super) tag: Tag<'a>,
    pub(super) span: Range<usize>,
    pub(super) close: usize,
    pub(super) parent: Option<usize>,
    /// Shared with the parent unless this tag declares a namespace.
    pub(super) bindings: Rc<BTreeMap<String, String>>,
}

pub(super) fn expanded<'a>(
    name: &'a str,
    bindings: &'a BTreeMap<String, String>,
    attribute: bool,
) -> (&'a str, &'a str) {
    let (prefix, local) = name.split_once(':').unwrap_or(("", name));
    let uri = if attribute && prefix.is_empty() {
        ""
    } else {
        bindings.get(prefix).map(String::as_str).unwrap_or("")
    };
    (uri, local)
}

pub(super) fn nodes<'a>(
    xml: &'a str,
    inherited: &BTreeMap<String, String>,
) -> Option<Vec<Node<'a>>> {
    let mut result: Vec<Node<'a>> = Vec::new();
    let mut stack: Vec<usize> = Vec::new();
    let mut root = inherited.clone();
    root.entry("xml".to_owned())
        .or_insert_with(|| "http://www.w3.org/XML/1998/namespace".to_owned());
    let root = Rc::new(root);
    for tag in tags(xml)? {
        if tag.end {
            let node = &mut result[stack.pop()?];
            if node.tag.name != tag.name {
                return None;
            }
            node.close = tag.range.start;
            node.span.end = tag.range.end;
            continue;
        }
        let mut bindings = stack
            .last()
            .map_or_else(|| root.clone(), |index| result[*index].bindings.clone());
        for (name, range) in &tag.attributes {
            if *name == "xmlns" {
                Rc::make_mut(&mut bindings).insert(String::new(), unescaped(xml, range.clone())?);
            } else if let Some(prefix) = name.strip_prefix("xmlns:") {
                Rc::make_mut(&mut bindings)
                    .insert(prefix.to_owned(), unescaped(xml, range.clone())?);
            }
        }
        let index = result.len();
        let empty = tag.empty;
        result.push(Node {
            span: tag.range.clone(),
            close: tag.range.end,
            tag,
            parent: stack.last().copied(),
            bindings,
        });
        if !empty {
            stack.push(index);
        }
    }
    stack.is_empty().then_some(result)
}

fn is(node: &Node<'_>, local: &str) -> bool {
    expanded(node.tag.name, &node.bindings, false) == (W, local)
}

fn children(nodes: &[Node<'_>], parent: usize, local: &str) -> Option<Option<usize>> {
    let mut found = nodes
        .iter()
        .enumerate()
        .filter(|(_, node)| node.parent == Some(parent) && is(node, local))
        .map(|(index, _)| index);
    let first = found.next();
    found.next().is_none().then_some(first)
}

fn body(nodes: &[Node<'_>]) -> Option<usize> {
    let mut found = nodes
        .iter()
        .enumerate()
        .filter(|(_, node)| {
            is(node, "body")
                && node
                    .parent
                    .is_some_and(|parent| is(&nodes[parent], "document"))
        })
        .map(|(index, _)| index);
    let first = found.next()?;
    found.next().is_none().then_some(first)
}

fn paragraph(nodes: &[Node<'_>], ordinal: usize) -> Option<usize> {
    let index = nodes
        .iter()
        .enumerate()
        .filter(|(_, node)| is(node, "p"))
        .nth(ordinal)?
        .0;
    (nodes[index].parent == Some(body(nodes)?)).then_some(index)
}

/// The `w:p` ordinal of the body's `position`th own paragraph; `None` unless the body holds
/// exactly `count` of them.
fn body_paragraph(nodes: &[Node<'_>], position: usize, count: usize) -> Option<usize> {
    let body = body(nodes)?;
    let own = nodes
        .iter()
        .filter(|node| is(node, "p"))
        .enumerate()
        .filter(|(_, node)| node.parent == Some(body))
        .map(|(ordinal, _)| ordinal)
        .collect::<Vec<_>>();
    if own.len() != count {
        return None;
    }
    own.get(position).copied()
}

fn section(nodes: &[Node<'_>], ordinal: Option<usize>) -> Option<Option<usize>> {
    match ordinal {
        None => children(nodes, body(nodes)?, "sectPr"),
        Some(ordinal) => {
            let p = paragraph(nodes, ordinal)?;
            match children(nodes, p, "pPr")? {
                Some(pr) => children(nodes, pr, "sectPr"),
                None => Some(None),
            }
        }
    }
}

fn paragraph_section(nodes: &[Node<'_>]) -> Option<usize> {
    if !is(nodes.first()?, "p") {
        return None;
    }
    let pr = children(nodes, 0, "pPr")??;
    children(nodes, pr, "sectPr")?
}

/// The index of the tag that closes the one at `open`, or `open` where it is empty.
fn closing(tags: &[Tag<'_>], open: usize) -> Option<usize> {
    if tags[open].empty {
        return Some(open);
    }
    let mut depth = 0usize;
    (open..tags.len()).find(|&at| {
        match (tags[at].end, tags[at].empty) {
            (true, _) => depth -= 1,
            (false, false) => depth += 1,
            _ => {}
        }
        depth == 0
    })
}

/// The open and close tag of `name` among the paragraph properties at `properties`.
fn property(tags: &[Tag<'_>], properties: usize, name: &str) -> Option<(usize, usize)> {
    let end = closing(tags, properties)?;
    let mut at = properties + 1;
    while at < end {
        let close = closing(tags, at)?;
        if tags[at].name == name {
            return Some((at, close));
        }
        at = close + 1;
    }
    None
}

/// Where the properties of the paragraph that `tags` read stand, if it has any.
fn properties(tags: &[Tag<'_>]) -> Option<Option<usize>> {
    let line = tags.first().filter(|line| line.name == "w:p")?;
    let held = tags
        .get(1)
        .filter(|tag| !tag.end && tag.name == "w:pPr" && !line.empty);
    Some(held.map(|_| 1))
}

/// Whether the paragraph `xml` holds anything besides its properties that is not told where the
/// document shows nothing. Empty runs, breaks, bookmarks and the marks of a spelling check are no
/// such thing.
pub fn holds_content(xml: &str) -> bool {
    let Some(tags) = tags(xml).filter(|tags| !tags.is_empty()) else {
        return true;
    };
    let held = tags.get(1).filter(|tag| !tag.end && tag.name == "w:pPr");
    let properties = if held.is_some() {
        closing(&tags, 1)
    } else {
        Some(0)
    };
    let Some(mut at) = properties.map(|last| last + 1) else {
        return true;
    };
    while let Some(tag) = tags.get(at) {
        let text = || {
            tags.get(at + 1)
                .is_none_or(|next| next.range.start > tag.range.end)
        };
        match tag.name {
            _ if tag.end => {}
            "w:rPr" => match closing(&tags, at) {
                Some(close) => at = close,
                None => return true,
            },
            "w:r"
            | "w:br"
            | "w:proofErr"
            | "w:lastRenderedPageBreak"
            | "w:bookmarkStart"
            | "w:bookmarkEnd" => {}
            "w:t" if tag.empty || !text() => {}
            _ => return true,
        }
        at += 1;
    }
    false
}

/// Whether the paragraph `xml` holds the start or the end of a field without the other.
pub fn holds_part_of_a_field(xml: &str) -> bool {
    if !xml.contains("fldChar") {
        return false;
    }
    let Some(tags) = tags(xml) else {
        return true;
    };
    let mut open = 0usize;
    for tag in tags
        .iter()
        .filter(|tag| !tag.end && tag.name == "w:fldChar")
    {
        let kind = tag
            .attributes
            .iter()
            .find(|(name, _)| *name == "w:fldCharType");
        match kind.map(|(_, value)| &xml[value.clone()]) {
            Some("begin") => open += 1,
            Some("separate") if open == 0 => return true,
            Some("end") => match open.checked_sub(1) {
                Some(left) => open = left,
                None => return true,
            },
            _ => {}
        }
    }
    open > 0
}

/// A paragraph as its source has it, with the namespaces that are declared around it.
pub(super) struct Line<'a> {
    pub(super) xml: &'a str,
    pub(super) around: &'a BTreeMap<String, String>,
}

/// The namespace `prefix` names behind the properties' tag of the paragraph that `tags` read.
fn bound<'a>(line: &'a Line<'_>, tags: &[Tag<'_>], prefix: &str) -> Option<&'a str> {
    let held = properties(tags)?.into_iter().chain([0]);
    let mut declared = held.flat_map(|at| &tags[at].attributes);
    let own = declared.find(|(name, _)| match name.strip_prefix("xmlns") {
        Some("") => prefix.is_empty(),
        Some(name) => name.strip_prefix(':') == Some(prefix),
        None => false,
    });
    match own {
        Some((_, value)) => Some(&line.xml[value.clone()]),
        None => line.around.get(prefix).map(String::as_str),
    }
}

/// `paragraph` with the section's end that `donor` holds, as its source has it, which also declares
/// a namespace that it uses and that `paragraph` does not have. `None` where the donor holds none or
/// `paragraph` has one.
pub(super) fn with_section_end(paragraph: &Line<'_>, donor: &Line<'_>) -> Option<String> {
    let held = tags(donor.xml)?;
    let (open, close) = property(&held, properties(&held)??, "w:sectPr")?;
    let tags = tags(paragraph.xml)?;
    let mut end = donor.xml[held[open].range.start..held[close].range.end].to_owned();
    let mut missing = BTreeMap::new();
    for tag in &held[open..=close] {
        let names = tag.attributes.iter().map(|(name, _)| (*name, false));
        for (name, element) in names.chain([(tag.name, true)]) {
            let prefix = match name.split_once(':') {
                Some((prefix, _)) => prefix,
                None if element => "",
                None => continue,
            };
            if prefix == "xmlns" || prefix == "xml" {
                continue;
            }
            let (own, there) = (bound(donor, &held, prefix), bound(paragraph, &tags, prefix));
            if own != there {
                missing.extend(own.map(|own| (prefix, own)));
            }
        }
    }
    let declares = |name: &str| held[open].attributes.iter().any(|(own, _)| *own == name);
    for (prefix, uri) in missing {
        let name = if prefix.is_empty() {
            "xmlns".to_owned()
        } else {
            format!("xmlns:{prefix}")
        };
        if !declares(&name) {
            (!uri.contains(['"', '&', '<'])).then_some(())?;
            end.insert_str(1 + held[open].name.len(), &format!(" {name}=\"{uri}\""));
        }
    }
    let paragraph = paragraph.xml;
    let (range, text) = match properties(&tags)? {
        Some(at) if property(&tags, at, "w:sectPr").is_some() => return None,
        Some(at) if tags[at].empty => (tags[at].range.clone(), format!("<w:pPr>{end}</w:pPr>")),
        Some(at) => {
            let before = property(&tags, at, "w:pPrChange").map(|(change, _)| change);
            let before = tags[before.or_else(|| closing(&tags, at))?].range.start;
            (before..before, end.to_owned())
        }
        None if tags[0].empty => {
            let tag = paragraph[tags[0].range.clone()].strip_suffix("/>")?;
            let line = format!("{}><w:pPr>{end}</w:pPr></w:p>", tag.trim_end());
            (tags[0].range.clone(), line)
        }
        None => {
            let behind = tags[0].range.end;
            (behind..behind, format!("<w:pPr>{end}</w:pPr>"))
        }
    };
    let mut joined = paragraph.to_owned();
    joined.replace_range(range, &text);
    Some(joined)
}

pub(super) fn keep_paragraph_section(
    source: &str,
    replacement: &str,
    properties: &SectionProperties,
    inherited: &BTreeMap<String, String>,
) -> Option<String> {
    let original = nodes(source, inherited)?;
    let index = paragraph_section(&original)?;
    let donor = &original[index];
    let parent = &original[donor.parent?];
    let changes_scope = |node: &Node<'_>| {
        node.tag.attributes.iter().any(|(name, _)| {
            *name == "xmlns"
                || name.starts_with("xmlns:")
                || expanded(name, &node.bindings, true).0 == crate::xml::namespaces::MC
        })
    };
    if !parent.tag.attributes.is_empty() || changes_scope(&original[0]) {
        return None;
    }
    let strict_word = crate::xml::strict_namespace(W);
    for node in original[index..]
        .iter()
        .take_while(|node| donor.span.contains(&node.span.start))
    {
        let (uri, local) = expanded(node.tag.name, &node.bindings, false);
        let word = uri == W || strict_word == Some(uri);
        let marker = matches!(
            local,
            "permStart" | "permEnd" | "bookmarkStart" | "bookmarkEnd" | "proofErr"
        ) || local.ends_with("RangeStart")
            || local.ends_with("RangeEnd");
        if changes_scope(node) || (word && !node.tag.name.starts_with("w:")) || marker {
            return None;
        }
    }
    let written = nodes(replacement, inherited)?;
    let target = &written[paragraph_section(&written)?];
    if parent.bindings != written[target.parent?].bindings {
        return None;
    }
    let raw = &source[donor.span.clone()];
    let limits = ParseLimits::default();
    let parsed = parse_xml_strict(
        raw.as_bytes(),
        "word/document.xml",
        &mut ParseBudget::new(&limits),
    )
    .ok()?;
    if !describes(properties, parse_section_properties(Some(parsed.root()?))) {
        return None;
    }
    let mut kept = replacement.to_owned();
    kept.replace_range(target.span.clone(), raw);
    Some(kept)
}

/// Whether `properties` are those of an authored section. Different even pages count only when
/// the section itself holds them, since they are saved in the settings part.
fn describes(properties: &SectionProperties, mut authored: SectionProperties) -> bool {
    if authored.even_and_odd_headers.is_none() {
        authored.even_and_odd_headers = properties.even_and_odd_headers;
    }
    authored == *properties
}

fn section_locations(nodes: &[Node<'_>]) -> Option<Vec<(Option<usize>, usize)>> {
    let body = body(nodes)?;
    let mut locations = Vec::new();
    if let Some(index) = children(nodes, body, "sectPr")? {
        locations.push((None, index));
    }
    for (ordinal, (index, node)) in nodes
        .iter()
        .enumerate()
        .filter(|(_, node)| is(node, "p"))
        .enumerate()
    {
        if node.parent != Some(body) {
            continue;
        }
        if let Some(properties) = children(nodes, index, "pPr")?
            && let Some(section) = children(nodes, properties, "sectPr")?
        {
            locations.push((Some(ordinal), section));
        }
    }
    Some(locations)
}

/// The unusual spots of `source` outside its sections.
pub(crate) fn unusual_spots_outside_sections(source: &str) -> Option<UnusualSpots> {
    let parsed = nodes(source, &BTreeMap::new())?;
    let mut patches = Vec::new();
    for (_, index) in section_locations(&parsed)? {
        let section = &parsed[index];
        if parsed
            .iter()
            .any(|node| is(node, "p") && section.span.contains(&node.span.start))
        {
            return None;
        }
        patches.push((section.span.clone(), format!("<{} />", section.tag.name)));
    }
    let masked = apply(source, patches)?;
    UnusualSpots::find(&masked)
}

/// Restores `source`'s sections in `current`, spliced from `serialized` as `recorded` wrote it.
/// Each paragraph section goes to its paragraph's position among the body's own paragraphs, so
/// paragraphs nested in others and empty cell placeholders do not shift it.
pub(crate) fn restore_sections(
    source: &str,
    serialized: &str,
    current: &str,
    recorded: &RecordedParagraphs,
) -> Option<String> {
    let parsed = nodes(source, &BTreeMap::new())?;
    let written = nodes(serialized, &BTreeMap::new())?;
    let entries = super::splice::recorded_entries(serialized, recorded)?;
    let body = body(&written)?;
    let own = written
        .iter()
        .filter(|node| is(node, "p"))
        .map(|node| node.parent == Some(body))
        .collect::<Vec<_>>();
    if own.len() != entries.len() {
        return None;
    }
    let count = own.iter().filter(|direct| **direct).count();
    let mut edits = Vec::new();
    for (donor, _) in section_locations(&parsed)? {
        let paragraph = match donor {
            None => None,
            Some(ordinal) => {
                let Some(at) = recorded
                    .order
                    .iter()
                    .position(|value| *value == Some(ordinal as u32))
                else {
                    continue;
                };
                let occurrence = entries.iter().position(|entry| *entry == Some(at))?;
                if !own[occurrence] {
                    return None;
                }
                Some(own[..occurrence].iter().filter(|direct| **direct).count())
            }
        };
        edits.push(SectionEdit {
            paragraph,
            body_paragraphs: paragraph.map(|_| count),
            donor,
            properties: serde_json::json!({}),
        });
    }
    patch_sections(source, current, &edits)
}

/// `written`, whose body was rewritten from the model, with the closing section of `source` put
/// back. `None` when the model changed that section or writing it lost no element.
pub(crate) fn keep_closing_section(
    source: &str,
    written: &str,
    properties: &SectionProperties,
) -> Option<String> {
    let tail = &source[source.rfind("<w:sectPr").unwrap_or(0)..];
    if written.ends_with(tail) {
        return None;
    }
    if !loses_closing_section(source, written, properties)? {
        return None;
    }
    patch_sections(
        source,
        written,
        &[SectionEdit {
            paragraph: None,
            body_paragraphs: None,
            donor: None,
            properties: serde_json::json!({}),
        }],
    )
}

/// Whether `written` lacks an element of the closing section of `source`, which `properties`
/// still describes. `None` for a section whose names are not all spelled with the usual `w` and
/// `r` prefixes: another may need a declaration outside the section to be read.
fn loses_closing_section(
    source: &str,
    written: &str,
    properties: &SectionProperties,
) -> Option<bool> {
    let original = nodes(source, &BTreeMap::new())?;
    let closing = &original[section(&original, None)??];
    if ["<!--", "<?", "<![CDATA["]
        .iter()
        .any(|markup| source[closing.span.clone()].contains(markup))
    {
        return None;
    }
    let plain = |node: &Node<'_>| {
        let bound = |prefix, uri| node.bindings.get(prefix).map(String::as_str) == Some(uri);
        node.tag.name.starts_with("w:")
            && bound("w", W)
            && node.tag.attributes.iter().all(|(name, _)| {
                name.starts_with("w:") || (name.starts_with("r:") && bound("r", R))
            })
    };
    if original
        .iter()
        .any(|node| closing.span.contains(&node.span.start) && !plain(node))
    {
        return None;
    }
    let limits = ParseLimits::default();
    let parsed = parse_xml_strict(
        &source.as_bytes()[closing.span.clone()],
        "word/document.xml",
        &mut ParseBudget::new(&limits),
    )
    .ok()?;
    if !describes(properties, parse_section_properties(Some(parsed.root()?))) {
        return None;
    }
    let current = nodes(written, &BTreeMap::new())?;
    // Another section the write holds, such as one in alternate content, is left alone.
    if current.iter().any(|node| {
        expanded(node.tag.name, &node.bindings, false) == (W, "sectPr")
            && node.parent.is_none_or(|parent| {
                !matches!(
                    expanded(current[parent].tag.name, &current[parent].bindings, false),
                    (W, "body" | "pPr")
                )
            })
    }) {
        return None;
    }
    let names = |nodes: &[Node<'_>], within: &Range<usize>| -> BTreeMap<(String, String), usize> {
        let mut counts = BTreeMap::new();
        for node in nodes
            .iter()
            .filter(|node| within.contains(&node.span.start))
        {
            let (uri, local) = expanded(node.tag.name, &node.bindings, false);
            *counts
                .entry((uri.to_owned(), local.to_owned()))
                .or_insert(0) += 1;
        }
        counts
    };
    let Some(index) = section(&current, None)? else {
        return Some(true);
    };
    let span = &current[index].span;
    // A section that is not the model's own was written in its place.
    if written[span.clone()] != serialize_section_properties(Some(properties)) {
        return None;
    }
    let held = names(&current, span);
    Some(
        names(&original, &closing.span)
            .iter()
            .any(|(name, count)| held.get(name).is_none_or(|written| written < count)),
    )
}

pub(super) fn apply(xml: &str, mut edits: Vec<(Range<usize>, String)>) -> Option<String> {
    crate::sort::sort_by_key(&mut edits, &|(range, _)| (range.start, range.end));
    let mut output = String::new();
    let mut cursor = 0;
    for (range, replacement) in edits {
        if range.start < cursor || range.end > xml.len() {
            return None;
        }
        output.push_str(&xml[cursor..range.start]);
        output.push_str(&replacement);
        cursor = range.end;
    }
    output.push_str(&xml[cursor..]);
    Some(output)
}

fn qname(node: &Node<'_>, local: &str) -> Option<String> {
    let prefix = node
        .bindings
        .iter()
        .find(|(prefix, uri)| !prefix.is_empty() && uri.as_str() == W)?
        .0;
    Some(format!("{prefix}:{local}"))
}

pub(super) fn insert_child(xml: &str, node: &Node<'_>, at: usize, child: &str) -> Option<String> {
    if node.tag.empty {
        let slash = xml[node.tag.range.clone()].rfind('/')? + node.tag.range.start;
        apply(
            xml,
            vec![(
                slash..node.tag.range.end,
                format!(">{child}</{}>", node.tag.name),
            )],
        )
    } else {
        apply(xml, vec![(at..at, child.to_owned())])
    }
}

fn rank(local: &str) -> usize {
    [
        "headerReference",
        "footerReference",
        "footnotePr",
        "endnotePr",
        "type",
        "pgSz",
        "pgMar",
        "paperSrc",
        "pgBorders",
        "lnNumType",
        "pgNumType",
        "cols",
        "formProt",
        "vAlign",
        "noEndnote",
        "titlePg",
        "textDirection",
        "bidi",
        "rtlGutter",
        "docGrid",
        "printerSettings",
        "sectPrChange",
    ]
    .iter()
    .position(|name| *name == local)
    .unwrap_or(usize::MAX)
}

fn patch_properties(
    raw: &str,
    inherited: &BTreeMap<String, String>,
    properties: &Value,
) -> Option<String> {
    let initial = nodes(raw, inherited)?;
    if !is(initial.first()?, "sectPr")
        || initial.iter().filter(|node| node.parent.is_none()).count() != 1
    {
        return None;
    }
    let mut output = raw.to_owned();
    for (key, value) in properties.as_object()? {
        let (leaf, attribute) = match key.as_str() {
            "sectionStart" => ("type", "val"),
            "orientation" => ("pgSz", "orient"),
            "pageWidth" => ("pgSz", "w"),
            "pageHeight" => ("pgSz", "h"),
            "marginTop" => ("pgMar", "top"),
            "marginBottom" => ("pgMar", "bottom"),
            "marginLeft" => ("pgMar", "left"),
            "marginRight" => ("pgMar", "right"),
            "headerDistance" => ("pgMar", "header"),
            "footerDistance" => ("pgMar", "footer"),
            "gutter" => ("pgMar", "gutter"),
            _ => return None,
        };
        let value = if let Some(value) = value.as_str() {
            if !["orientation", "sectionStart"].contains(&key.as_str()) {
                return None;
            }
            if (key == "orientation" && !["portrait", "landscape"].contains(&value))
                || (key == "sectionStart"
                    && !["nextPage", "continuous", "evenPage", "oddPage"].contains(&value))
            {
                return None;
            }
            escape_xml(value)
        } else {
            if ["orientation", "sectionStart"].contains(&key.as_str())
                || (["pageWidth", "pageHeight"].contains(&key.as_str()) && value.as_f64()? <= 0.0)
            {
                return None;
            }
            int_attr(Some(
                value
                    .as_f64()
                    .filter(|value| value.is_finite() && *value >= 0.0)?,
            ))
        };
        let parsed = nodes(&output, inherited)?;
        let root = parsed.first()?;
        if !is(root, "sectPr") {
            return None;
        }
        if let Some(index) = children(&parsed, 0, leaf)? {
            let node = &parsed[index];
            let mut attrs = node
                .tag
                .attributes
                .iter()
                .filter(|(name, _)| expanded(name, &node.bindings, true) == (W, attribute));
            let attr = attrs.next();
            if attrs.next().is_some() {
                return None;
            }
            if let Some((_, range)) = attr {
                output = apply(&output, vec![(range.clone(), value)])?;
            } else {
                let at = if node.tag.empty {
                    output[node.tag.range.clone()].rfind('/')? + node.tag.range.start
                } else {
                    node.tag.range.end - 1
                };
                output = apply(
                    &output,
                    vec![(at..at, format!(" {}=\"{value}\"", qname(node, attribute)?))],
                )?;
            }
        } else {
            let name = qname(root, leaf)?;
            let child = format!("<{name} {}=\"{value}\"/>", qname(root, attribute)?);
            let at = parsed
                .iter()
                .filter(|node| node.parent == Some(0))
                .find(|node| {
                    let (uri, local) = expanded(node.tag.name, &node.bindings, false);
                    uri == W && rank(local) > rank(leaf)
                })
                .map_or(root.close, |node| node.span.start);
            output = insert_child(&output, root, at, &child)?;
        }
    }
    Some(output)
}

pub(crate) fn patch_sections(source: &str, current: &str, edits: &[SectionEdit]) -> Option<String> {
    let original = nodes(source, &BTreeMap::new())?;
    let parsed = nodes(current, &BTreeMap::new())?;
    let mut patches = Vec::new();
    let mut targets = BTreeSet::new();
    for edit in edits {
        let ordinal = match (edit.paragraph, edit.body_paragraphs) {
            (Some(position), Some(count)) => Some(body_paragraph(&parsed, position, count)?),
            (paragraph, _) => paragraph,
        };
        if !targets.insert(ordinal) {
            return None;
        }
        let donor = section(&original, edit.donor)?;
        let target = section(&parsed, ordinal)?;
        let parent = match ordinal {
            None => body(&parsed)?,
            Some(ordinal) => {
                let p = paragraph(&parsed, ordinal)?;
                children(&parsed, p, "pPr")?.unwrap_or(p)
            }
        };
        let template_parent = donor
            .map(|index| &original[index])
            .unwrap_or(&original[body(&original)?]);
        let raw = match donor {
            Some(index) => source[original[index].span.clone()].to_owned(),
            None => format!("<{} />", qname(template_parent, "sectPr")?),
        };
        let mut replacement = patch_properties(&raw, &template_parent.bindings, &edit.properties)?;
        let template_nodes = nodes(&replacement, &template_parent.bindings)?;
        let mut required = template_parent
            .bindings
            .iter()
            .filter(|(prefix, uri)| parsed[parent].bindings.get(*prefix) != Some(*uri))
            .map(|(prefix, uri)| (prefix.clone(), uri.clone()))
            .collect::<BTreeMap<_, _>>();
        let default = template_parent
            .bindings
            .get("")
            .cloned()
            .unwrap_or_default();
        if parsed[parent].bindings.get("").cloned().unwrap_or_default() != default {
            required.insert(String::new(), default);
        }
        if !required.is_empty() {
            let root = template_nodes.first()?;
            let at = root.tag.name.len() + 1;
            let declarations = required
                .iter()
                .filter(|(prefix, _)| {
                    !root.tag.attributes.iter().any(|(name, _)| {
                        *name
                            == if prefix.is_empty() {
                                "xmlns".to_owned()
                            } else {
                                format!("xmlns:{prefix}")
                            }
                    })
                })
                .map(|(prefix, uri)| {
                    if prefix.is_empty() {
                        format!(" xmlns=\"{}\"", escape_xml(uri))
                    } else {
                        format!(" xmlns:{prefix}=\"{}\"", escape_xml(uri))
                    }
                })
                .collect::<String>();
            replacement = apply(&replacement, vec![(at..at, declarations)])?;
        }
        if let Some(index) = target {
            patches.push((parsed[index].span.clone(), replacement));
        } else {
            let node = &parsed[parent];
            let child = if is(node, "p") {
                format!(
                    "<{}>{replacement}</{}>",
                    qname(node, "pPr")?,
                    qname(node, "pPr")?
                )
            } else {
                replacement
            };
            let at = if is(node, "p") {
                node.tag.range.end
            } else {
                children(&parsed, parent, "pPrChange")?
                    .map_or(node.close, |index| parsed[index].span.start)
            };
            if node.tag.empty {
                let slash = current[node.tag.range.clone()].rfind('/')? + node.tag.range.start;
                patches.push((
                    slash..node.tag.range.end,
                    format!(">{child}</{}>", node.tag.name),
                ));
            } else {
                patches.push((at..at, child));
            }
        }
    }
    apply(current, patches)
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    fn document(paragraph: &str) -> String {
        format!(
            r#"<x:document xmlns:x="{W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:z="urn:opaque"><x:body>{paragraph}<x:sectPr z:flag='kept'><x:headerReference r:id='rId9' x:type="default"/><x:footerReference x:type='even' r:id="rId10" z:row='kept'/><z:unknown a='b'/><x:pgSz x:h='15840' x:w="12240" z:keep='yes'/></x:sectPr></x:body></x:document>"#
        )
    }

    #[test]
    fn a_line_takes_the_section_end_its_donor_holds() {
        const END: &str = r#"<w:sectPr w:rsidR="00A1"><w:pgSz w:w="9"/><w:sectPrChange w:id="1"><w:sectPr/></w:sectPrChange></w:sectPr>"#;
        let donor =
            format!("<w:p><w:pPr><w:jc/>{END}<w:pPrChange><w:pPr/></w:pPrChange></w:pPr></w:p>");
        for (line, joined) in [
            ("<w:p/>", "<w:p><w:pPr>#</w:pPr></w:p>"),
            ("<w:p w:x='1' />", "<w:p w:x='1'><w:pPr>#</w:pPr></w:p>"),
            ("<w:p></w:p>", "<w:p><w:pPr>#</w:pPr></w:p>"),
            ("<w:p><w:r/></w:p>", "<w:p><w:pPr>#</w:pPr><w:r/></w:p>"),
            (
                "<w:p><w:pPr/><w:r/></w:p>",
                "<w:p><w:pPr>#</w:pPr><w:r/></w:p>",
            ),
            (
                "<w:p><w:pPr><w:jc/></w:pPr><w:r><w:pPr/></w:r></w:p>",
                "<w:p><w:pPr><w:jc/>#</w:pPr><w:r><w:pPr/></w:r></w:p>",
            ),
            (
                "<w:p><w:pPr><w:rPr/><w:pPrChange><w:pPr><w:sectPr/></w:pPr></w:pPrChange></w:pPr></w:p>",
                "<w:p><w:pPr><w:rPr/>#<w:pPrChange><w:pPr><w:sectPr/></w:pPr></w:pPrChange></w:pPr></w:p>",
            ),
        ] {
            let joined = joined.replace('#', END);
            assert_eq!(put(line, &donor), Some(joined), "{line}");
        }
        for (line, holds) in [
            ("<w:p/>", false),
            ("<w:p></w:p>", false),
            ("<w:p><w:pPr/></w:p>", false),
            ("<w:p><w:pPr><w:jc/></w:pPr></w:p>", false),
            (
                "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r><w:proofErr/></w:p>",
                false,
            ),
            (
                "<w:p><w:bookmarkStart/><w:r><w:t/></w:r><w:bookmarkEnd/></w:p>",
                false,
            ),
            ("<w:p><w:r><w:br w:type='page'/></w:r></w:p>", false),
            ("<w:p><w:r><w:t>x</w:t></w:r></w:p>", true),
            ("<w:p><w:pPr><w:jc/></w:pPr><x:y/></w:p>", true),
        ] {
            assert_eq!(holds_content(line), holds, "{line}");
        }
        for (line, part) in [
            ("", false),
            ("be", false),
            ("bse", false),
            ("bbsee", false),
            ("e", true),
            ("ebe", true),
            ("bs", true),
            ("se", true),
            ("beb", true),
        ] {
            let fields: String = line
                .chars()
                .map(|kind| {
                    let kind = match kind {
                        'b' => "begin",
                        's' => "separate",
                        _ => "end",
                    };
                    format!("<w:r><w:fldChar w:fldCharType='{kind}'/></w:r>")
                })
                .collect();
            assert_eq!(
                holds_part_of_a_field(&format!("<w:p>{fields}</w:p>")),
                part,
                "{line}"
            );
        }
        assert_eq!(put(&donor, &donor), None);
        assert_eq!(put("<w:p/>", "<w:p><w:pPr><w:jc/></w:pPr></w:p>"), None);
        assert_eq!(put("<w:p/>", "<w:p/>"), None);
    }

    /// `paragraph` with the section's end of `donor`, in a document that declares `w` and `r`.
    fn put(paragraph: &str, donor: &str) -> Option<String> {
        let names = [("w", W), ("r", "urn:r")];
        let around = names.map(|(name, uri)| (name.to_owned(), uri.to_owned()));
        let around = BTreeMap::from(around);
        let [paragraph, donor] = [paragraph, donor].map(|xml| Line {
            xml,
            around: &around,
        });
        with_section_end(&paragraph, &donor)
    }

    #[test]
    fn a_section_end_keeps_the_namespaces_it_uses() {
        let end = r#"<w:sectPr><w:headerReference r:id="rId1"/></w:sectPr>"#;
        let donor = |names: &str| format!("<w:p{names}><w:pPr>{end}</w:pPr></w:p>");
        let joined = |line: &str, names: &str| {
            let end = end.replacen("<w:sectPr", &format!("<w:sectPr{names}"), 1);
            Some(format!("<w:p{line}><w:pPr>{end}</w:pPr></w:p>"))
        };
        let unused = r#" xmlns:w14="urn:w14" w14:paraId="1""#;
        let same = format!(r#" xmlns:w="{W}""#);
        let own = r#" xmlns:r="urn:other""#;
        for (line, from, names) in [
            (unused, "", ""),
            ("", unused, ""),
            (&same, "", ""),
            ("", &same, ""),
            ("", own, own),
            (own, own, ""),
            (own, "", r#" xmlns:r="urn:r""#),
        ] {
            let paragraph = format!("<w:p{line}/>");
            assert_eq!(
                put(&paragraph, &donor(from)),
                joined(line, names),
                "{line} {from}"
            );
        }
    }

    #[test]
    fn section_splices_exempt_only_section_xml_from_plain_xml_validation() {
        let source = document("<x:p><x:r><x:t>Kept</x:t></x:r></x:p>")
            .replace("x:", "w:")
            .replace("xmlns:x", "xmlns:w");
        assert!(!crate::xml::reads_as_written(source.as_bytes()));
        assert!(unusual_spots_outside_sections(&source).is_some_and(|spots| spots.is_empty()));
        let body_extension = source.replace("<w:t>Kept</w:t>", "<z:opaque/><w:t>Kept</w:t>");
        assert!(
            unusual_spots_outside_sections(&body_extension).is_some_and(|spots| spots.holds(0))
        );
    }

    #[test]
    fn a_rewritten_body_keeps_the_closing_section_it_would_lose() {
        let document = |section: &str| {
            format!(r#"<w:document xmlns:w="{W}"><w:body><w:p/>{section}</w:body></w:document>"#)
        };
        let keep = |source: &str, written: &str, properties: Value| {
            keep_closing_section(
                &document(source),
                &document(written),
                &serde_json::from_value(properties).unwrap(),
            )
        };
        let size = r#"<w:pgSz w:w="11906" w:h="16838"/>"#;
        let held = json!({"pageWidth": 11906.0, "pageHeight": 16838.0});
        let bare = format!("<w:sectPr>{size}</w:sectPr>");
        let protected = format!("<w:sectPr>{size}<w:formProt w:val=\"0\"/></w:sectPr>");
        for empty in ["<w:sectPr/>", "<w:sectPr><w:formProt/></w:sectPr>"] {
            assert_eq!(keep(empty, "", json!({})), Some(document(empty)));
        }
        assert_eq!(
            keep(&protected, &bare, held.clone()),
            Some(document(&protected))
        );
        assert_eq!(keep(&bare, &bare, held), None);
        for foreign in [
            r#"<w:sectPr><x:flag xmlns:x="urn:x"/></w:sectPr>"#,
            r#"<w:sectPr x:flag="1"/>"#,
            r#"<w:sectPr xmlns:a="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><a:formProt/></w:sectPr>"#,
        ] {
            assert_eq!(keep(foreign, "", json!({})), None);
        }
        assert_eq!(
            keep("<w:sectPr><w:formProt/></w:sectPr>", &bare, json!({})),
            None
        );
        assert_eq!(
            keep("<w:sectPr><!-- note --></w:sectPr>", "", json!({})),
            None
        );
        let other = r#"<w:sectPr><w:pgSz w:w="1"/></w:sectPr>"#;
        assert_eq!(
            keep("<w:sectPr><w:formProt/></w:sectPr>", other, json!({})),
            None
        );
        let alternate = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback><w:sectPr/></mc:Fallback></mc:AlternateContent>"#;
        assert_eq!(keep("<w:sectPr/>", alternate, json!({})), None);
        let numbered = r#"<w:sectPr><w:footnotePr><w:numFmt w:val="custom" w:format="001"/></w:footnotePr></w:sectPr>"#;
        assert_eq!(keep(numbered, "", json!({})), None);
        assert_eq!(
            keep(
                &protected,
                &bare,
                json!({"pageWidth": 12240.0, "pageHeight": 15840.0})
            ),
            None
        );
        assert_eq!(keep("", "", json!({})), None);
    }

    #[test]
    fn section_patch_keeps_exact_spans_and_clones_reference_rows() {
        for properties in [
            "",
            "<x:pPr/>",
            "<x:pPr z:a='b'><x:keepNext/><x:pPrChange/></x:pPr>",
        ] {
            let paragraph = format!(
                "<x:p z:tag='same'>{properties}<x:r z:r='same'><x:t>Text</x:t></x:r></x:p>"
            );
            let source = document(&paragraph);
            let edit = SectionEdit {
                paragraph: Some(0),
                body_paragraphs: None,
                donor: None,
                properties: json!({}),
            };
            let saved = patch_sections(&source, &source, &[edit]).unwrap();
            let raw = "<x:sectPr z:flag='kept'><x:headerReference r:id='rId9' x:type=\"default\"/><x:footerReference x:type='even' r:id=\"rId10\" z:row='kept'/><z:unknown a='b'/><x:pgSz x:h='15840' x:w=\"12240\" z:keep='yes'/></x:sectPr>";
            assert_eq!(saved.matches(raw).count(), 2);
            assert!(saved.contains("<x:r z:r='same'><x:t>Text</x:t></x:r>"));
            assert!(saved.ends_with(&source[source.find("</x:p>").unwrap()..]));
            if !properties.is_empty() && properties != "<x:pPr/>" {
                assert!(saved.contains(&format!("<x:keepNext/>{raw}<x:pPrChange/>")));
            }
        }
    }

    #[test]
    fn cloned_sections_keep_namespace_bindings_when_the_target_shadows_a_prefix() {
        let source = document(
            "<x:p><y:pPr xmlns:y=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:x='urn:other'/><x:r><x:t>Text</x:t></x:r></x:p>",
        );
        let saved = patch_sections(
            &source,
            &source,
            &[SectionEdit {
                paragraph: Some(0),
                body_paragraphs: None,
                donor: None,
                properties: json!({}),
            }],
        )
        .unwrap();
        assert!(saved.contains(&format!("<x:sectPr xmlns:x=\"{W}\" z:flag='kept'>")));
        assert!(saved.contains("xmlns:x='urn:other'"));
        assert_eq!(
            saved
                .matches("<x:headerReference r:id='rId9' x:type=\"default\"/>")
                .count(),
            2
        );
    }

    #[test]
    fn body_positions_skip_nested_paragraphs_and_require_the_body_count() {
        let source = document(
            "<x:p><x:r><x:txbxContent><x:p/><x:p/></x:txbxContent></x:r></x:p><x:p z:at='target'><x:r><x:t>Target</x:t></x:r></x:p>",
        );
        let edit = |count| SectionEdit {
            paragraph: Some(1),
            body_paragraphs: Some(count),
            donor: None,
            properties: json!({}),
        };
        let saved = patch_sections(&source, &source, &[edit(2)]).unwrap();
        let target = source.find("<x:p z:at='target'>").unwrap();
        assert_eq!(saved[..target], source[..target]);
        assert!(saved[target..].starts_with("<x:p z:at='target'><x:pPr><x:sectPr"));
        assert!(patch_sections(&source, &source, &[edit(3)]).is_none());
    }

    #[test]
    fn restored_sections_follow_body_positions_past_nested_paragraphs() {
        let wrap = |body: &str| {
            format!(
                r#"<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr><w:pgSz w:w="12240"/></w:sectPr></w:body></w:document>"#
            )
        };
        let source = wrap(
            "<w:p><w:r><w:txbxContent><w:p/></w:txbxContent></w:r></w:p><w:p><w:pPr><w:sectPr w:rsidSect=\"00AA\"/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>",
        );
        let serialized = wrap(
            "<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>B</w:t></w:r></w:p>",
        );
        let current = source.replace("<w:sectPr w:rsidSect=\"00AA\"/>", "<w:sectPr/>");
        let recorded = RecordedParagraphs {
            order: vec![Some(0), Some(2)],
            ..Default::default()
        };
        let restored = restore_sections(&source, &serialized, &current, &recorded).unwrap();
        assert_eq!(restored, source);
    }

    #[test]
    fn final_section_patch_changes_only_requested_attribute_values() {
        let source = document("<x:p><x:r><x:t>Kept</x:t></x:r></x:p>");
        let saved = patch_sections(
            &source,
            &source,
            &[SectionEdit {
                paragraph: None,
                body_paragraphs: None,
                donor: None,
                properties: json!({"pageWidth":15840,"pageHeight":12240,"orientation":"landscape"}),
            }],
        )
        .unwrap();
        assert_eq!(
            saved,
            source.replace(
                "x:h='15840' x:w=\"12240\" z:keep='yes'",
                "x:h='12240' x:w=\"15840\" z:keep='yes' x:orient=\"landscape\""
            )
        );
    }

    #[test]
    fn section_patch_refuses_table_paragraphs_and_ambiguous_properties() {
        let source = document("<x:tbl><x:tr><x:tc><x:p/></x:tc></x:tr></x:tbl>");
        assert!(
            patch_sections(
                &source,
                &source,
                &[SectionEdit {
                    paragraph: Some(0),
                    body_paragraphs: None,
                    donor: None,
                    properties: json!({})
                }]
            )
            .is_none()
        );
        let source = document("<x:p><x:pPr/><x:pPr/></x:p>");
        assert!(
            patch_sections(
                &source,
                &source,
                &[SectionEdit {
                    paragraph: Some(0),
                    body_paragraphs: None,
                    donor: None,
                    properties: json!({})
                }]
            )
            .is_none()
        );
    }
}
