use std::collections::HashMap;
use std::hash::Hash;

use crate::block::BlockContent;
use crate::formatting::TextFormatting;
use crate::inline::{InlineNode, RunContent};
use crate::paragraph::{Paragraph, ParagraphContent};
use crate::paragraph_identity::{
    attribute, paragraph_occurrences, parse_paragraph_id, tags, unescaped,
};
use crate::xml::{ParseBudget, ParseLimits, XmlElement, XmlNode, local_name, parse_xml_strict};

use super::field_spans::{FieldParagraph, paragraph_key};
use super::s13::paragraph_content;
use super::splice::paragraph_span;

#[derive(Clone, Copy)]
pub(super) struct Position<'a> {
    story: &'a [BlockContent],
    index: usize,
}

pub(super) fn positions<'a>(
    story: &'a [BlockContent],
    visit: &mut impl FnMut(Position<'a>, &'a Paragraph),
) {
    for (index, block) in story.iter().enumerate() {
        match block {
            BlockContent::Paragraph(paragraph) => visit(Position { story, index }, paragraph),
            BlockContent::BlockSdt(sdt) => positions(&sdt.content, visit),
            BlockContent::Table(table) => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    positions(&cell.content, visit);
                }
            }
            BlockContent::RawXml(_) => {}
        }
    }
}

fn insert_unique<K: Eq + Hash, V>(map: &mut HashMap<K, Option<V>>, key: K, value: V) {
    map.entry(key)
        .and_modify(|slot| *slot = None)
        .or_insert(Some(value));
}

fn contiguous<'a>(
    positions: &HashMap<usize, Option<Position<'a>>>,
    begin: usize,
    end: usize,
) -> Option<Vec<&'a Paragraph>> {
    let first = positions.get(&begin).copied().flatten()?;
    (begin..=end)
        .map(|ordinal| {
            let position = positions.get(&ordinal).copied().flatten()?;
            if !std::ptr::eq(first.story, position.story)
                || position.index != first.index + (ordinal - begin)
            {
                return None;
            }
            match &position.story[position.index] {
                BlockContent::Paragraph(paragraph) => Some(paragraph.as_ref()),
                _ => None,
            }
        })
        .collect()
}

/// Whether a field's code may run past the end of a paragraph: a paragraph ends between a
/// field character that is neither a separator nor an end and the next one. A plain text
/// search, so that a save without such a code does not read every tag.
pub(super) fn may_span(xml: &str) -> bool {
    xml.split("fldCharType").skip(1).any(|rest| {
        let kind = rest.trim_start_matches([' ', '\t', '\r', '\n', '=', '"', '\'']);
        !kind.starts_with("separate") && !kind.starts_with("end") && rest.contains("</w:p>")
    })
}

fn code_spans(xml: &str) -> Option<Vec<(usize, usize, usize)>> {
    let tags = tags(xml)?;
    let root = tags.first()?;
    if root.name != "w:document"
        || unescaped(xml, attribute(root, "xmlns:w")?)?.as_str() != crate::xml::namespaces::W
    {
        return None;
    }
    let mut spans = Vec::new();
    let mut open = Vec::new();
    let mut paragraphs = 0usize;
    for (offset, tag) in tags.iter().enumerate().filter(|(_, tag)| !tag.end) {
        if (offset != 0 && attribute(tag, "xmlns:w").is_some())
            || (!matches!(tag.name, "w:t" | "w:instrText") && attribute(tag, "xml:space").is_some())
        {
            return None;
        }
        if tag.name == "w:p" {
            paragraphs += 1;
        }
        if local_name(tag.name) != "fldChar" {
            continue;
        }
        let index = paragraphs.checked_sub(1)?;
        let kind = unescaped(xml, attribute(tag, "w:fldCharType")?)?;
        match kind.as_str() {
            "begin" if open.is_empty() => open.push(Some((index, None))),
            "begin" => {
                open[0] = None;
                open.push(None);
            }
            "separate" => {
                if let Some(Some((_, separator))) = open.last_mut() {
                    *separator = Some(index);
                }
            }
            "end" => {
                if let Some(Some((begin, Some(separate)))) = open.pop()
                    && begin < separate
                {
                    spans.push((begin, separate, index));
                }
            }
            _ => return None,
        }
    }
    Some(spans)
}

fn plain(element: &XmlElement) -> bool {
    element.attributes.keys().all(|name| name.starts_with("w:"))
        && element.child_elements().next().is_none()
        && element.text_content().trim().is_empty()
}

fn source_runs<'a>(
    source: &'a str,
    expected: impl Iterator<Item = &'static str>,
) -> Option<&'a str> {
    let limits = ParseLimits::default();
    let document = parse_xml_strict(
        source.as_bytes(),
        "word/document.xml",
        &mut ParseBudget::new(&limits),
    )
    .ok()?;
    let root = document.root()?;
    let mut children = root.child_elements().peekable();
    if children.peek().is_some_and(|child| child.name == "w:pPr")
        && contains_field(children.next()?)
    {
        return None;
    }
    let mut markers = Vec::new();
    for run in children {
        if run.name != "w:r" || !run.attributes.keys().all(|name| name.starts_with("w:")) {
            return None;
        }
        if run
            .child_elements()
            .filter(|child| child.name != "w:rPr")
            .count()
            != 1
        {
            return None;
        }
        for child in run.child_elements() {
            match child.name.as_str() {
                "w:rPr"
                    if child.attributes.is_empty()
                        && child.child_elements().all(|property| {
                            property.name.starts_with("w:")
                                && !matches!(property.local_name(), "fldChar" | "fldSimple")
                                && plain(property)
                        }) => {}
                "w:t" | "w:instrText"
                    if child.child_elements().next().is_none()
                        && child.attributes.keys().all(|name| name == "xml:space") => {}
                "w:fldChar" if plain(child) => {
                    markers.push(child.attribute(Some("w"), "fldCharType")?);
                }
                _ => return None,
            }
        }
        if run.children.iter().any(non_whitespace) {
            return None;
        }
    }
    if root.children.iter().any(non_whitespace) || !markers.into_iter().eq(expected) {
        return None;
    }
    let (from, to, _) = paragraph_content(source)?;
    source.get(from..to)
}

fn non_whitespace(node: &XmlNode) -> bool {
    match node {
        XmlNode::Text(text) | XmlNode::CData(text) => !text.trim().is_empty(),
        XmlNode::Element(_) => false,
    }
}

fn contains_field(element: &XmlElement) -> bool {
    matches!(element.local_name(), "fldChar" | "fldSimple")
        || element.child_elements().any(contains_field)
}

fn seeded_content(paragraph: &Paragraph, clear_preserve_space: bool) -> Vec<ParagraphContent> {
    let mut content = paragraph.content.clone();
    content.retain_mut(|child| {
        let ParagraphContent::Inline(InlineNode::Run(run)) = child else {
            return true;
        };
        if run.formatting == Some(TextFormatting::default()) {
            run.formatting = None;
        }
        run.content.retain_mut(|item| match item {
            RunContent::FieldChar { .. } | RunContent::InstrText { .. } => false,
            RunContent::Text { preserve_space, .. } if clear_preserve_space => {
                *preserve_space = None;
                true
            }
            _ => true,
        });
        !run.content.is_empty()
    });
    content
}

pub(super) fn plan(
    xml: &str,
    model: &[BlockContent],
    legacy: &HashMap<usize, FieldParagraph>,
    projected: bool,
    projected_ordinals: Option<&[Option<u32>]>,
    load_source: impl FnOnce() -> Option<Vec<BlockContent>>,
) -> HashMap<usize, String> {
    let mut replay = HashMap::new();
    if !xml.contains("fldChar") {
        return replay;
    }
    let Some(spans) = code_spans(xml).filter(|spans| !spans.is_empty()) else {
        return replay;
    };
    let Some(occurrences) = paragraph_occurrences(xml) else {
        return replay;
    };
    let mut ids = HashMap::new();
    for (ordinal, occurrence) in occurrences.iter().enumerate() {
        if let Some(id) = occurrence.para_id.as_deref().and_then(parse_paragraph_id) {
            insert_unique(&mut ids, id, ordinal);
        }
    }
    let projected_ordinals = projected_ordinals.filter(|ordinals| {
        let mut count = 0;
        positions(model, &mut |_, _| count += 1);
        ordinals.len() == count
    });
    let mut live = HashMap::new();
    let mut index = 0;
    positions(model, &mut |position, paragraph| {
        let projected_ordinal = projected_ordinals
            .and_then(|ordinals| ordinals[index])
            .map(|ordinal| ordinal as usize);
        index += 1;
        let ordinal = paragraph.source_ordinal.map(|ordinal| ordinal as usize);
        let id = paragraph.para_id.as_deref().and_then(parse_paragraph_id);
        let by_id = id.and_then(|id| ids.get(&id).copied().flatten());
        let by_identity = by_id.or_else(|| {
            projected_ordinal.filter(|&ordinal| {
                paragraph.para_id.is_none()
                    && occurrences
                        .get(ordinal)
                        .is_some_and(|source| source.para_id.is_none())
            })
        });
        if let (Some(ordinal), Some(by_identity)) = (ordinal, by_identity)
            && ordinal != by_identity
        {
            live.insert(ordinal, None);
            live.insert(by_identity, None);
        } else if let Some(ordinal) = by_identity.or(ordinal) {
            insert_unique(&mut live, ordinal, position);
        }
    });
    let candidates = spans
        .into_iter()
        .filter_map(|(begin, separate, end)| {
            let live = contiguous(&live, begin, end)?;
            live.iter()
                .all(|paragraph| !legacy.contains_key(&paragraph_key(paragraph)))
                .then_some((begin, separate, end, live))
        })
        .collect::<Vec<_>>();
    if candidates.is_empty() {
        return replay;
    }
    let Some(source) = load_source() else {
        return replay;
    };
    let mut original = HashMap::new();
    positions(&source, &mut |position, paragraph| {
        if let Some(ordinal) = paragraph.source_ordinal {
            insert_unique(&mut original, ordinal as usize, position);
        }
    });
    for (begin, separate, end, live) in candidates {
        let Some(source) = contiguous(&original, begin, end) else {
            continue;
        };
        let mut fields = source[0].content.iter().filter_map(|child| match child {
            ParagraphContent::Inline(InlineNode::ComplexField(field)) => Some(field.as_ref()),
            _ => None,
        });
        let Some(field) = fields.next() else {
            continue;
        };
        let code_blocks = field
            .structured_code
            .as_ref()
            .and_then(|part| part.block_count);
        let result_blocks = field
            .structured_result
            .as_ref()
            .and_then(|part| part.block_count);
        if fields.next().is_some()
            || code_blocks.unwrap_or_default() != separate - begin - 1
            || result_blocks != Some(end - separate + 1)
            || field
                .structured_code
                .iter()
                .chain(&field.structured_result)
                .any(|part| part.holds_field())
        {
            continue;
        }
        let unchanged = source.iter().zip(&live).all(|(was, now)| {
            if projected {
                seeded_content(was, true) == seeded_content(now, false)
            } else {
                was.content == now.content
            }
        });
        if !unchanged {
            continue;
        }
        let runs: Option<Vec<_>> = (begin..=end)
            .map(|ordinal| {
                let span = paragraph_span(xml, occurrences.get(ordinal)?)?;
                let markers = [(begin, "begin"), (separate, "separate"), (end, "end")];
                let expected = markers
                    .into_iter()
                    .filter_map(|(at, kind)| (at == ordinal).then_some(kind));
                source_runs(&xml[span], expected)
            })
            .collect();
        if let Some(runs) = runs {
            replay.extend(
                live.into_iter()
                    .zip(runs)
                    .map(|(paragraph, runs)| (paragraph_key(paragraph), runs.to_owned())),
            );
        }
    }
    replay
}

#[cfg(test)]
mod tests {
    #[test]
    fn a_code_may_span_only_when_a_paragraph_ends_inside_it() {
        let begin = r#"<w:fldChar w:fldCharType="begin"/>"#;
        let separate = r#"<w:fldChar w:fldCharType="separate"/>"#;
        let end = r#"<w:fldChar w:fldCharType="end"/>"#;
        for (xml, spans) in [
            (
                format!("<w:p>{begin}{separate}</w:p><w:p>{end}</w:p>"),
                false,
            ),
            (format!("<w:p>{begin}{end}</w:p><w:p/>"), false),
            (
                format!("<w:p>{begin}</w:p><w:p>{separate}{end}</w:p>"),
                true,
            ),
            (
                format!("<w:p>{begin}</w:p><w:p>{separate}{end}</w:p>").replace('"', "'"),
                true,
            ),
        ] {
            assert_eq!(super::may_span(&xml), spans, "{xml}");
        }
    }
}
