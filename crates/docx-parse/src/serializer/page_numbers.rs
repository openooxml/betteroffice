//! Page numbers written into the paragraphs of a source part where every other byte stays.

use std::ops::Range;

use serde::{Deserialize, Serialize};

use super::splice::paragraph_span;
use super::xml_writer::escape_xml;
use crate::paragraph_identity::{attribute, paragraph_occurrences, tags, unescaped};

/// The paragraphs of a source part in which an update of page numbers is all that changed.
#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13PageNumbers {
    pub part: String,
    /// Lowercase hex SHA-256 of the source part the ordinals address.
    pub sha256: String,
    /// The page references of each paragraph by its ordinal, in ascending order.
    pub paragraphs: Vec<(u32, Vec<S13PageNumber>)>,
}

/// A page reference: its field code, the text it shows in the source and the text it is to show.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13PageNumber {
    pub code: String,
    pub from: String,
    pub to: String,
}

impl S13PageNumbers {
    /// The source part with the new numbers in place, every other byte as it was.
    pub fn write(&self, source: &[u8]) -> Option<Vec<u8>> {
        let source = std::str::from_utf8(source).ok()?;
        let occurrences = paragraph_occurrences(source)?;
        let mut output = String::with_capacity(source.len());
        let mut copied = 0;
        for (ordinal, numbers) in &self.paragraphs {
            let span = paragraph_span(source, occurrences.get(*ordinal as usize)?)?;
            output.push_str(source.get(copied..span.start)?);
            output.push_str(&numbers_in_place(&source[span.clone()], numbers)?);
            copied = span.end;
        }
        output.push_str(&source[copied..]);
        Some(output.into_bytes())
    }
}

/// The XML of one paragraph with the new `numbers` in place, which name every page reference it
/// is known to hold. `None` unless each one that changes is surely found and shows plain text.
pub fn numbers_in_place(paragraph: &str, numbers: &[S13PageNumber]) -> Option<String> {
    let references = references(paragraph)?;
    let mut edits = Vec::new();
    for (at, number) in numbers.iter().enumerate() {
        if number.from == number.to {
            continue;
        }
        let shows =
            |code: &str, text: &str| code.trim() == number.code.trim() && text == number.from;
        let same = |other: &&S13PageNumber| shows(&other.code, &other.from);
        // Nothing tells equal references apart, as when one of them is locked.
        if numbers
            .iter()
            .filter(same)
            .any(|other| other.to != number.to)
        {
            return None;
        }
        let places: Vec<_> = references
            .iter()
            .filter(|place| shows(&place.code, &place.text))
            .collect();
        if places.len() != numbers.iter().filter(same).count() {
            return None;
        }
        let place = places[numbers[..at].iter().filter(same).count()];
        if !place.plain || number.to.is_empty() || number.to.trim() != number.to {
            return None;
        }
        let mut next = escape_xml(&number.to);
        for range in place.texts.iter().filter(|range| !range.is_empty()) {
            edits.push((range.clone(), std::mem::take(&mut next)));
        }
    }
    edits.sort_by_key(|(range, _)| range.start);
    let mut output = paragraph.to_owned();
    for (range, text) in edits.into_iter().rev() {
        output.replace_range(range, &text);
    }
    Some(output)
}

/// A field of a paragraph.
#[derive(Default)]
struct Reference {
    code: String,
    result: bool,
    text: String,
    /// Where the text stands, each the content of one `w:t`.
    texts: Vec<Range<usize>>,
    /// Whether the field shows nothing but that text.
    plain: bool,
}

/// The page references that begin and end in this paragraph.
fn references(xml: &str) -> Option<Vec<Reference>> {
    let is_reference = |field: &Reference| crate::parse_field_type(&field.code) == "PAGEREF";
    let mut open: Vec<Reference> = Vec::new();
    let mut found = Vec::new();
    let mut skipped: Option<(&str, usize)> = None;
    let mut from = 0;
    for tag in &tags(xml)? {
        if let Some((name, depth)) = &mut skipped {
            if tag.name == *name && !tag.empty {
                *depth = if tag.end { *depth - 1 } else { *depth + 1 };
                skipped = skipped.filter(|(_, depth)| *depth > 0);
            }
            continue;
        }
        let begins = match (tag.name, tag.end) {
            ("w:rPr" | "w:pPr" | "w:txbxContent", false) if !tag.empty => {
                skipped = Some((tag.name, 1));
                tag.name == "w:txbxContent"
            }
            ("w:fldSimple", false) if !tag.empty => true,
            ("w:fldChar", false) => {
                let kind = unescaped(xml, attribute(tag, "w:fldCharType")?)?;
                if kind == "separate" {
                    open.last_mut()?.result = true;
                } else if kind == "end" {
                    found.extend(open.pop().filter(is_reference));
                }
                kind == "begin"
            }
            ("w:fldSimple", true) => {
                found.extend(open.pop().filter(is_reference));
                false
            }
            ("w:instrText" | "w:t", false) => {
                from = tag.range.end;
                false
            }
            ("w:instrText" | "w:t", true) => {
                let range = from..tag.range.start;
                if let Some(field) = open.last_mut() {
                    let text = unescaped(xml, range.clone())?;
                    if tag.name == "w:t" && field.result {
                        field.text.push_str(&text);
                        field.texts.push(range);
                    } else if tag.name == "w:instrText" && !field.result {
                        field.code.push_str(&text);
                    } else {
                        field.plain = false;
                    }
                }
                false
            }
            (
                "w:r"
                | "w:rPr"
                | "w:hyperlink"
                | "w:ins"
                | "w:proofErr"
                | "w:bookmarkStart"
                | "w:bookmarkEnd"
                | "w:lastRenderedPageBreak",
                _,
            ) => false,
            _ => {
                if let Some(field) = open.last_mut().filter(|_| !tag.end) {
                    field.plain = false;
                }
                false
            }
        };
        if !begins {
            continue;
        }
        let in_result = open.iter().all(|field| field.result);
        if let Some(outer) = open.last_mut() {
            outer.plain = false;
        }
        if tag.name == "w:fldSimple" {
            open.push(Reference {
                code: unescaped(xml, attribute(tag, "w:instr")?)?,
                result: true,
                plain: in_result,
                ..Reference::default()
            });
        } else if tag.name == "w:fldChar" {
            open.push(Reference {
                plain: in_result,
                ..Reference::default()
            });
        }
    }
    (!open.iter().any(is_reference)).then_some(found)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn number(code: &str, from: &str, to: &str) -> S13PageNumber {
        let [code, from, to] = [code, from, to].map(str::to_owned);
        S13PageNumber { code, from, to }
    }

    fn complex(code: &str, result: &str) -> String {
        format!(
            r#"<w:r><w:rPr><w:webHidden/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        )
    }

    fn text(value: &str) -> String {
        format!("<w:r><w:t>{value}</w:t></w:r>")
    }

    #[test]
    fn only_the_digits_of_the_named_reference_change() {
        let title = r#"<w:p w:rsidR="00AB"><w:hyperlink w:anchor="A"><w:proofErr w:type="spellStart"/><w:r><w:t>88 ways &amp; more</w:t></w:r><w:r><w:tab/></w:r>"#;
        let long = r#"<w:r><w:t xml:space="preserve">8</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>8</w:t></w:r>"#;
        let simple = |shown: &str| {
            format!(
                r#"<w:fldSimple w:instr=" PAGEREF B \h "><w:r><w:t>{shown}</w:t></w:r></w:fldSimple>"#
            )
        };
        let line = |first: &str, second: &str| {
            format!(
                "{title}{}</w:hyperlink><w:ins w:id=\"1\">{}</w:ins></w:p>",
                complex(r"PAGEREF A \h", first),
                simple(second)
            )
        };
        let source = line(long, "7");
        let numbers = [
            number(r"PAGEREF A \h", "88", "104"),
            number(r"PAGEREF B \h", "7", "12"),
        ];
        let first = r#"<w:r><w:t xml:space="preserve">104</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r>"#;
        assert_eq!(
            numbers_in_place(&source, &numbers).unwrap(),
            line(first, "12")
        );
        let same = [
            number(r"PAGEREF A \h", "88", "88"),
            number(r"PAGEREF B \h", "7", "7"),
        ];
        assert_eq!(numbers_in_place(&source, &same).unwrap(), source);
    }

    #[test]
    fn equal_references_change_together_or_not_at_all() {
        let [three, four] = ["3", "4"].map(|shown| complex("PAGEREF A", &text(shown)));
        let source = format!("<w:p>{three}{three}</w:p>");
        let [stays, changes] = ["3", "4"].map(|to| number("PAGEREF A", "3", to));
        let both = [number(" PAGEREF A ", "3", "4"), changes.clone()];
        assert_eq!(
            numbers_in_place(&source, &both).unwrap(),
            format!("<w:p>{four}{four}</w:p>")
        );
        assert!(numbers_in_place(&source, &both[1..]).is_none());
        assert!(numbers_in_place(&source, &[stays, changes]).is_none());
    }

    #[test]
    fn a_reference_that_is_not_surely_the_one_stays() {
        let wanted = [number("PAGEREF A", "3", "4")];
        let inner = complex("PAGEREF A", &text("3"));
        for source in [
            complex("PAGEREF A", &text("2")),
            complex("PAGEREF B", &text("3")),
            complex("PAGEREF A", r#"<w:r><w:t>3</w:t><w:tab/></w:r>"#),
            complex(
                "PAGEREF A",
                r#"<w:r><w:t>3</w:t></w:r><w:r><w:delText>4</w:delText></w:r>"#,
            ),
            complex("IF 1 = 1", &text("3")).replace(
                "</w:instrText></w:r>",
                &format!("</w:instrText></w:r>{inner}"),
            ),
            format!("<w:r><w:txbxContent><w:p>{inner}</w:p></w:txbxContent></w:r>"),
            inner.replace(r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#, ""),
        ] {
            assert!(
                numbers_in_place(&format!("<w:p>{source}</w:p>"), &wanted).is_none(),
                "{source}"
            );
        }
        let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let outer = complex("TOC", &inner);
        let outer = outer.strip_suffix(end).unwrap();
        assert!(numbers_in_place(&format!("<w:p>{outer}</w:p>"), &wanted).is_some());
        let open = outer.strip_suffix(end).unwrap();
        assert!(numbers_in_place(&format!("<w:p>{open}</w:p>"), &wanted).is_none());
        for to in ["", " 4"] {
            assert!(
                numbers_in_place(
                    &format!("<w:p>{inner}</w:p>"),
                    &[number("PAGEREF A", "3", to)]
                )
                .is_none()
            );
        }
    }

    #[test]
    fn a_part_changes_only_in_the_named_paragraphs() {
        let line = |shown: &str| format!("<w:p>{}</w:p>", complex("PAGEREF A", &text(shown)));
        let part =
            |shown: &str| format!("<w:body>{}<w:p/>{}<w:p/></w:body>", line("3"), line(shown));
        let numbers = S13PageNumbers {
            paragraphs: vec![(2, vec![number("PAGEREF A", "3", "4")])],
            ..S13PageNumbers::default()
        };
        assert_eq!(
            numbers.write(part("3").as_bytes()).unwrap(),
            part("4").into_bytes()
        );
        assert!(numbers.write(part("5").as_bytes()).is_none());
    }
}
