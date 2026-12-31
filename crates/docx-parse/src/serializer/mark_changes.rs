//! The tracked formatting of paragraph marks, which the model does not keep, carried from the
//! paragraphs of a story part into those a save writes for them.

use std::collections::BTreeMap;
use std::ops::Range;

use crate::paragraph_identity::{paragraph_occurrences, tags};

use super::context::RecordedParagraphs;
use super::splice::{paragraph_span, required_prefixes, root_binds};

pub(crate) const CHANGE: &str = "w:rPrChange";

/// [`CHANGE`] when `written` holds the tracked formatting of fewer paragraph marks than `source`.
pub(crate) fn dropped(source: &str, written: &str) -> Option<&'static str> {
    let count = |xml: &str| {
        let mut open = Vec::new();
        let mut count = 0usize;
        for tag in tags(xml).unwrap_or_default() {
            if tag.end {
                open.pop();
                continue;
            }
            count += usize::from(tag.name == CHANGE && open.ends_with(&["w:p", "w:pPr", "w:rPr"]));
            if !tag.empty {
                open.push(tag.name);
            }
        }
        count
    };
    (has_changes(source) && count(written) < count(source)).then_some(CHANGE)
}

pub(crate) fn has_changes(xml: &str) -> bool {
    xml.contains("<w:rPrChange")
}

/// Adds the tracked mark formatting of `source` to the paragraphs `recorded` holds that lack
/// it, as the XML in `replacements` for each position in writing order.
pub(crate) fn carry(
    source: &str,
    serialized: &str,
    recorded: &RecordedParagraphs,
    replacements: &mut BTreeMap<usize, String>,
) -> Option<()> {
    if !has_changes(source) {
        return None;
    }
    let occurrences = paragraph_occurrences(source)?;
    for (position, ordinal) in recorded.order.iter().enumerate() {
        let Some(ordinal) = ordinal else { continue };
        let occurrence = occurrences
            .get(*ordinal as usize)
            .filter(|occurrence| occurrence.ordinal == *ordinal)?;
        let paragraph = &source[paragraph_span(source, occurrence)?];
        if !has_changes(paragraph) {
            continue;
        }
        let Some(change) = mark(paragraph)?.change.map(|range| &paragraph[range]) else {
            continue;
        };
        if !root_binds(source, serialized, &required_prefixes(change)?, false)? {
            continue;
        }
        let written = match replacements.get(&position) {
            Some(written) => written,
            None => recorded.written.get(ordinal)?,
        };
        let target = mark(written)?;
        if target.change.is_some() {
            continue;
        }
        let (at, before, after) = target.end;
        let mut output = written.clone();
        output.replace_range(at, &format!("{before}{change}{after}"));
        replacements.insert(position, output);
    }
    Some(())
}

/// The tracked formatting of a paragraph's mark, and the range that takes one at the end of the
/// mark's properties with the markup to write around it.
struct Mark {
    change: Option<Range<usize>>,
    end: (Range<usize>, &'static str, &'static str),
}

fn mark(xml: &str) -> Option<Mark> {
    let found = |change, at, before, after| {
        Some(Mark {
            change,
            end: (at, before, after),
        })
    };
    let tags = tags(xml)?;
    let mut tags = tags.iter();
    let paragraph = tags.next().filter(|tag| tag.name == "w:p" && !tag.end)?;
    let end = paragraph.range.end;
    if paragraph.empty {
        let close = "</w:rPr></w:pPr></w:p>";
        return found(None, end - 2..end, "><w:pPr><w:rPr>", close);
    }
    let properties = tags.next()?;
    if properties.name != "w:pPr" || properties.end {
        return found(None, end..end, "<w:pPr><w:rPr>", "</w:rPr></w:pPr>");
    }
    let end = properties.range.end;
    if properties.empty {
        return found(None, end - 2..end, "><w:rPr>", "</w:rPr></w:pPr>");
    }
    let mut open = Vec::new();
    let mut change = None;
    for tag in tags {
        let Range { start, end } = tag.range;
        match (open.as_slice(), tag.name) {
            ([], "w:pPr" | "w:sectPr" | "w:pPrChange") => {
                return found(None, start..start, "<w:rPr>", "</w:rPr>");
            }
            ([], "w:rPr") if tag.empty => return found(None, end - 2..end, ">", "</w:rPr>"),
            (["w:rPr"], "w:rPr") if tag.end => return found(change, start..start, "", ""),
            (["w:rPr"], "w:rPrChange") => change = Some(start..end),
            (["w:rPr", "w:rPrChange"], "w:rPrChange") if tag.end => {
                change = change.map(|range| range.start..end);
            }
            _ => {}
        }
        if tag.end {
            open.pop()?;
        } else if !tag.empty {
            open.push(tag.name);
        }
    }
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    const CARRIED: &str = "<w:rPrChange w:id=\"14\"><w:rPr><w:b/></w:rPr></w:rPrChange>";

    #[test]
    fn a_mark_change_goes_last_in_the_mark_properties_of_every_paragraph_form() {
        for (written, expected) in [
            ("<w:p/>", "<w:p><w:pPr><w:rPr>@</w:rPr></w:pPr></w:p>"),
            (
                "<w:p><w:r/></w:p>",
                "<w:p><w:pPr><w:rPr>@</w:rPr></w:pPr><w:r/></w:p>",
            ),
            (
                "<w:p><w:pPr/></w:p>",
                "<w:p><w:pPr><w:rPr>@</w:rPr></w:pPr></w:p>",
            ),
            (
                "<w:p><w:pPr><w:rPr/></w:pPr></w:p>",
                "<w:p><w:pPr><w:rPr>@</w:rPr></w:pPr></w:p>",
            ),
            (
                "<w:p><w:pPr><w:jc/><w:rPr><w:ins/><w:i/></w:rPr><w:sectPr/></w:pPr></w:p>",
                "<w:p><w:pPr><w:jc/><w:rPr><w:ins/><w:i/>@</w:rPr><w:sectPr/></w:pPr></w:p>",
            ),
            (
                "<w:p><w:pPr><w:jc/><w:pPrChange><w:pPr/></w:pPrChange></w:pPr></w:p>",
                "<w:p><w:pPr><w:jc/><w:rPr>@</w:rPr><w:pPrChange><w:pPr/></w:pPrChange></w:pPr></w:p>",
            ),
        ] {
            let (at, before, after) = mark(written).unwrap().end;
            let mut output = written.to_owned();
            output.replace_range(at, &format!("{before}{CARRIED}{after}"));
            assert_eq!(output, expected.replace('@', CARRIED));
            let found = mark(&output).unwrap().change.unwrap();
            assert_eq!(&output[found], CARRIED);
        }
    }
}
