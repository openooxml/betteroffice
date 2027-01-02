//! Paragraph settings the model does not hold, carried from the paragraphs of a source part into
//! those a save writes from the model.

use std::borrow::Cow;
use std::collections::HashMap;
use std::ops::Range;

use crate::paragraph_identity::{Tag, attribute, paragraph_occurrences, tags};

use super::context::RecordedParagraphs;
use super::paragraph_patch::paragraph_rank;
use super::splice::{paragraph_elements, paragraph_span, recorded_entries, top_level_elements};

const SETTINGS: [&str; 10] = [
    "w:kinsoku",
    "w:wordWrap",
    "w:overflowPunct",
    "w:topLinePunct",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:divId",
];

fn holds_setting(xml: &str) -> bool {
    SETTINGS.iter().any(|name| xml.contains(name))
}

/// Puts the [`SETTINGS`] of each paragraph of `source` into the one `recorded` holds for it, and
/// into `serialized`, the whole part those were written in. A paragraph without a source
/// paragraph takes none.
pub(super) fn keep(source: &str, recorded: &mut RecordedParagraphs, serialized: &mut String) {
    if recorded.conflict || !holds_setting(source) {
        return;
    }
    let Some(occurrences) = paragraph_occurrences(source) else {
        return;
    };
    let kept: HashMap<u32, String> = recorded
        .written
        .iter()
        .filter_map(|(&ordinal, written)| {
            // One that was joined has the settings of the paragraph it begins with.
            let from = recorded.fronts.get(&ordinal).copied().unwrap_or(ordinal);
            let occurrence = occurrences.get(from as usize)?;
            debug_assert_eq!(occurrence.ordinal, from);
            let paragraph = &source[paragraph_span(source, occurrence)?];
            let kept = holds_setting(paragraph).then(|| with_settings(paragraph, written))??;
            Some((ordinal, kept))
        })
        .collect();
    if kept.is_empty() {
        return;
    }
    if let Some(whole) = replaced(serialized, recorded, &kept, &HashMap::new()) {
        *serialized = whole;
    }
    recorded.written.extend(kept);
}

/// `serialized` with the paragraphs in `kept`, by `sourceOrdinal`, and those in `inserted`, by their
/// place among the ones without, in place of those written.
pub(super) fn replaced(
    serialized: &str,
    recorded: &RecordedParagraphs,
    kept: &HashMap<u32, String>,
    inserted: &HashMap<usize, String>,
) -> Option<String> {
    let entries = recorded_entries(serialized, recorded)?;
    let mut output = String::with_capacity(serialized.len() + 256);
    let mut cursor = 0;
    let mut next = 0;
    for (occurrence, entry) in paragraph_occurrences(serialized)?.iter().zip(entries) {
        let new = match entry.map(|at| recorded.order[at]) {
            Some(Some(ordinal)) => kept.get(&ordinal),
            Some(None) => {
                next += 1;
                inserted.get(&(next - 1))
            }
            None => None,
        };
        let Some(new) = new else {
            continue;
        };
        let span = paragraph_span(serialized, occurrence)?;
        output.push_str(&serialized[cursor..span.start]);
        output.push_str(new);
        cursor = span.end;
    }
    output.push_str(&serialized[cursor..]);
    Some(output)
}

/// The tags of a paragraph's `w:pPr`, and of the `w:pPr` its `w:pPrChange` holds.
struct Properties<'t, 'a> {
    own: &'t [Tag<'a>],
    change: Option<Change<'t, 'a>>,
}

struct Change<'t, 'a> {
    tag: &'t Tag<'a>,
    old: &'t [Tag<'a>],
}

#[derive(PartialEq)]
struct Setting<'a> {
    name: &'a str,
    xml: &'a str,
}

/// `written` with the [`SETTINGS`] of `source`, the paragraph it was read from, that it lacks, and
/// those of the state before a formatting change in that state. `None` when it takes none, and
/// where a change that set or cleared one of them is no longer open: `source` does not say
/// whether it was accepted.
fn with_settings(source: &str, written: &str) -> Option<String> {
    let source_tags = tags(source)?;
    let from = properties(&source_tags)??;
    let now = settings(source, from.own)?;
    let written = opened(written)?;
    let written_tags = tags(&written)?;
    let into = properties(&written_tags)?;
    let open = into.as_ref().and_then(|into| into.change.as_ref());
    let old = match &from.change {
        None => None,
        Some(change) => {
            let old = settings(source, change.old)?;
            let id = |xml: &str, tag: &Tag<'_>| Some(xml[attribute(tag, "w:id")?].to_owned());
            let same = open.is_some_and(|open| id(&written, open.tag) == id(source, change.tag));
            if !same && old != now {
                return None;
            }
            Some(old)
        }
    };
    let mut edits = match &into {
        Some(into) => additions(&written, into.own, &now)?,
        None if now.is_empty() => Vec::new(),
        None => {
            let at = written_tags.first()?.range.end;
            vec![(at..at, container(&now))]
        }
    };
    if let Some(open) = open {
        edits.extend(additions(&written, open.old, old.as_ref().unwrap_or(&now))?);
    }
    if edits.is_empty() {
        return None;
    }
    crate::sort::sort_by_key(&mut edits, &|(range, _)| range.start);
    let mut result = written.clone().into_owned();
    for (range, xml) in edits.iter().rev() {
        result.replace_range(range.clone(), xml);
    }
    Some(result)
}

/// `paragraph`, one written as an empty tag with an end tag of its own.
pub(super) fn opened(paragraph: &str) -> Option<Cow<'_, str>> {
    Some(match tags(paragraph)?.as_slice() {
        [tag] if tag.empty => {
            let start = paragraph.strip_suffix("/>")?;
            Cow::Owned(format!("{start}></{}>", tag.name))
        }
        _ => Cow::Borrowed(paragraph),
    })
}

/// The properties of a paragraph, `Some(None)` for one without any. `None` where they cannot be
/// read, as with a formatting change whose earlier state is not directly in it.
fn properties<'t, 'a>(paragraph: &'t [Tag<'a>]) -> Option<Option<Properties<'t, 'a>>> {
    let (inner, elements) = paragraph_elements(paragraph)?;
    let own = elements.first().map(|first| &inner[first.clone()]);
    let Some(own) = own.filter(|own| own[0].name == "w:pPr") else {
        return Some(None);
    };
    let change = match children(own)?
        .into_iter()
        .find(|child| child[0].name == "w:pPrChange")
    {
        None => None,
        Some(change) => {
            let old = children(change)?.into_iter().next()?;
            if old[0].name != "w:pPr" {
                return None;
            }
            Some(Change {
                tag: &change[0],
                old,
            })
        }
    };
    Some(Some(Properties { own, change }))
}

fn children<'t, 'a>(element: &'t [Tag<'a>]) -> Option<Vec<&'t [Tag<'a>]>> {
    let [_, inner @ .., _] = element else {
        return Some(Vec::new());
    };
    let ranges = top_level_elements(inner)?;
    Some(ranges.into_iter().map(|range| &inner[range]).collect())
}

/// The [`SETTINGS`] in `properties`, without one that has a name of another namespace in it: its
/// prefix may be declared only around `properties`.
fn settings<'a>(xml: &'a str, properties: &[Tag<'a>]) -> Option<Vec<Setting<'a>>> {
    let own = |name: &str| name.starts_with("w:");
    let mut result = Vec::new();
    for child in children(properties)? {
        let name = child[0].name;
        let plain = child
            .iter()
            .all(|tag| own(tag.name) && tag.attributes.iter().all(|(name, _)| own(name)));
        if plain && SETTINGS.contains(&name) {
            let xml = &xml[child[0].range.start..child[child.len() - 1].range.end];
            result.push(Setting { name, xml });
        }
    }
    Some(result)
}

fn container(settings: &[Setting<'_>]) -> String {
    let all: String = settings.iter().map(|setting| setting.xml).collect();
    format!("<w:pPr>{all}</w:pPr>")
}

/// The edits of `xml` that give `properties`, a `w:pPr` in it, the `settings` it lacks, each at its
/// place in the schema's order.
fn additions(
    xml: &str,
    properties: &[Tag<'_>],
    settings: &[Setting<'_>],
) -> Option<Vec<(Range<usize>, String)>> {
    let open = properties.first()?;
    if open.empty {
        return Some(if settings.is_empty() {
            Vec::new()
        } else {
            vec![(open.range.clone(), container(settings))]
        });
    }
    let rank = |name: &str| paragraph_rank(name.strip_prefix("w:")?);
    let present: Vec<(&str, usize)> = children(properties)?
        .iter()
        .map(|child| (child[0].name, child[0].range.start))
        .collect();
    let end = properties.last()?.range.start;
    debug_assert!(xml[end..].starts_with("</"));
    let mut result = Vec::new();
    for setting in settings {
        if present.iter().any(|(name, _)| *name == setting.name) {
            continue;
        }
        let own = rank(setting.name)?;
        let at = present
            .iter()
            .find(|(name, _)| rank(name).is_some_and(|other| other > own))
            .map_or(end, |(_, at)| *at);
        result.push((at..at, setting.xml.to_owned()));
    }
    Some(result)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn paragraph(properties: &str) -> String {
        format!("<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>a</w:t></w:r></w:p>")
    }

    fn change(id: u32, old: &str) -> String {
        format!("<w:pPrChange w:id=\"{id}\" w:author=\"Ann\">{old}</w:pPrChange>")
    }

    #[test]
    fn the_whole_part_takes_them_in_the_same_paragraph_as_the_recorded_one() {
        let bare = "<w:p><w:r><w:t>a</w:t></w:r></w:p>";
        let source = format!("<w:body>{bare}{}</w:body>", paragraph(KINSOKU));
        let mut serialized = format!("<w:body>{bare}{bare}{bare}</w:body>");
        let mut recorded = RecordedParagraphs {
            written: HashMap::from([(0, bare.to_owned()), (1, bare.to_owned())]),
            inserted: vec![bare.to_owned()],
            order: vec![Some(0), None, Some(1)],
            ..Default::default()
        };
        keep(&source, &mut recorded, &mut serialized);
        let kept = paragraph(KINSOKU);
        assert_eq!(serialized, format!("<w:body>{bare}{bare}{kept}</w:body>"));
        assert_eq!(recorded.written[&0], bare);
        assert_eq!(recorded.written[&1], kept);
        assert_eq!(recorded.inserted, [bare]);
    }

    const KINSOKU: &str = "<w:kinsoku w:val=\"0\"/>";
    const ALIGNMENT: &str = "<w:textAlignment w:val=\"center\"/>";

    #[test]
    fn a_written_paragraph_takes_the_settings_it_lacks_in_schema_order() {
        let source = paragraph(&format!(
            "<w:keepNext/>{KINSOKU}<w:jc w:val=\"left\"/>{ALIGNMENT}"
        ));
        let written = paragraph("<w:keepNext/><w:jc w:val=\"center\"/><w:rPr><w:b/></w:rPr>");
        assert_eq!(
            with_settings(&source, &written),
            Some(paragraph(&format!(
                "<w:keepNext/>{KINSOKU}<w:jc w:val=\"center\"/>{ALIGNMENT}<w:rPr><w:b/></w:rPr>"
            )))
        );
        let bare = "<w:p><w:r><w:t>a</w:t></w:r></w:p>";
        assert_eq!(
            with_settings(&source, bare),
            Some(paragraph(&format!("{KINSOKU}{ALIGNMENT}")))
        );
        assert_eq!(
            with_settings(&source, "<w:p w14:paraId=\"0A000001\"/>"),
            Some(format!(
                "<w:p w14:paraId=\"0A000001\"><w:pPr>{KINSOKU}{ALIGNMENT}</w:pPr></w:p>"
            ))
        );
        assert_eq!(with_settings(&paragraph("<w:keepNext/>"), &written), None);
    }

    #[test]
    fn a_setting_the_written_paragraph_has_stays_as_written() {
        let source = paragraph(&format!("{KINSOKU}{ALIGNMENT}"));
        let written = paragraph("<w:kinsoku/>");
        assert_eq!(
            with_settings(&source, &written),
            Some(paragraph(&format!("<w:kinsoku/>{ALIGNMENT}")))
        );
        assert_eq!(with_settings(&source, &source), None);
    }

    #[test]
    fn the_state_before_an_open_formatting_change_keeps_its_own_settings() {
        let old = format!("<w:pPr>{ALIGNMENT}</w:pPr>");
        let source = paragraph(&format!("{KINSOKU}{}", change(7, &old)));
        let written = paragraph(&change(7, "<w:pPr/>"));
        assert_eq!(with_settings(&source, &written), Some(source));
    }

    #[test]
    fn a_new_formatting_change_keeps_the_settings_in_both_states() {
        let source = paragraph(KINSOKU);
        let written = paragraph(&format!(
            "<w:jc w:val=\"center\"/>{}",
            change(9, "<w:pPr/>")
        ));
        assert_eq!(
            with_settings(&source, &written),
            Some(paragraph(&format!(
                "{KINSOKU}<w:jc w:val=\"center\"/>{}",
                change(9, &format!("<w:pPr>{KINSOKU}</w:pPr>"))
            )))
        );
    }

    #[test]
    fn a_setting_with_a_name_of_another_namespace_is_not_carried() {
        let source = paragraph(&format!("<w:kinsoku w:val=\"0\" x:flag=\"1\"/>{ALIGNMENT}"))
            .replace("<w:pPr>", "<w:pPr xmlns:x=\"urn:x\">");
        assert_eq!(
            with_settings(&source, &paragraph("<w:keepNext/>")),
            Some(paragraph(&format!("<w:keepNext/>{ALIGNMENT}")))
        );
    }

    #[test]
    fn nothing_is_added_where_the_state_before_a_change_cannot_be_read() {
        let old = "<mc:AlternateContent><mc:Fallback><w:pPr/></mc:Fallback></mc:AlternateContent>";
        let source = paragraph(&format!("{KINSOKU}{}", change(7, old)));
        assert_eq!(
            with_settings(&source, &paragraph(&change(7, "<w:pPr/>"))),
            None
        );
    }

    #[test]
    fn a_decided_formatting_change_that_touched_a_setting_adds_none() {
        let source = paragraph(&format!("{KINSOKU}{}", change(7, "<w:pPr/>")));
        assert_eq!(with_settings(&source, &paragraph("<w:keepNext/>")), None);
        let old = format!("<w:pPr><w:keepNext/>{KINSOKU}</w:pPr>");
        let source = paragraph(&format!("{KINSOKU}{}", change(7, &old)));
        assert_eq!(
            with_settings(&source, &paragraph("<w:keepNext/>")),
            Some(paragraph(&format!("<w:keepNext/>{KINSOKU}")))
        );
    }
}
