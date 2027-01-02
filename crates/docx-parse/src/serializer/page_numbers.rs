//! Page numbers and formula results written into the paragraphs of a source part where every other
//! byte stays.

use std::ops::Range;

use serde::{Deserialize, Serialize};

use super::splice::paragraph_span;
use super::xml_writer::escape_xml;
use crate::paragraph_identity::{attribute, paragraph_occurrences, tags, unescaped};

crate::json::pairs! { NumbersList of NumbersPair (u32, Vec<S13PageNumber>) }

/// The paragraphs of a source part in which an update of page numbers or formulas is all that
/// changed.
#[derive(
    Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed,
)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13PageNumbers {
    pub part: String,
    /// Lowercase hex SHA-256 of the source part the ordinals address.
    pub sha256: String,
    /// The page references and formulas of each paragraph by its ordinal, in ascending order.
    #[hyperfly(via = "NumbersList")]
    pub paragraphs: Vec<(u32, Vec<S13PageNumber>)>,
}

/// A page reference or formula: its field code, whether it is locked, the text it shows in the
/// source and the text it is to show.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct S13PageNumber {
    pub code: String,
    pub locked: bool,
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

/// The XML of one paragraph with the new `numbers` in place, which name every page reference and
/// every formula that is in no other field, in their order. `None` unless they do, each one that
/// changes shows plain text and those that nothing tells apart change together.
pub fn numbers_in_place(paragraph: &str, numbers: &[S13PageNumber]) -> Option<String> {
    let references = references(paragraph)?;
    if references.len() != numbers.len() {
        return None;
    }
    let mut edits = Vec::new();
    for (place, number) in references.iter().zip(numbers) {
        let shown = |other: &S13PageNumber| {
            place.code.trim() == other.code.trim()
                && place.locked == other.locked
                && place.text == other.from
        };
        if !shown(number) {
            return None;
        }
        if number.from == number.to {
            continue;
        }
        // The first line of a contents is not read in the order of its XML.
        let apart = |other: &S13PageNumber| shown(other) && other.to != number.to;
        if place.locked
            || !place.plain
            || numbers.iter().any(apart)
            || number.to.is_empty()
            || number.to.trim() != number.to
        {
            return None;
        }
        let mut next = escape_xml(&number.to);
        for range in place.texts.iter().filter(|range| !range.is_empty()) {
            edits.push((range.clone(), std::mem::take(&mut next)));
        }
    }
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
    locked: bool,
    result: bool,
    text: String,
    /// Where the text stands, each the content of one `w:t`.
    texts: Vec<Range<usize>>,
    /// Whether the field shows nothing but that text.
    plain: bool,
}

/// The page references, and the formulas in no other field, that begin and end in this paragraph.
fn references(xml: &str) -> Option<Vec<Reference>> {
    let is_reference = |field: &Reference, depth: usize| {
        crate::parse_field_type(&field.code) == "PAGEREF"
            || depth == 0 && crate::is_formula(&field.code)
    };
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
                    let field = open.pop();
                    found.extend(field.filter(|field| is_reference(field, open.len())));
                }
                kind == "begin"
            }
            ("w:fldSimple", true) => {
                let field = open.pop();
                found.extend(field.filter(|field| is_reference(field, open.len())));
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
                | "w:fldData"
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
        let locked = match attribute(tag, "w:fldLock") {
            Some(value) => crate::xml::parse_on_off(&unescaped(xml, value)?) == Some(true),
            None => false,
        };
        if let Some(outer) = open.last_mut() {
            outer.plain = false;
        }
        if tag.name == "w:fldSimple" {
            open.push(Reference {
                code: unescaped(xml, attribute(tag, "w:instr")?)?,
                locked,
                result: true,
                plain: in_result,
                ..Reference::default()
            });
        } else if tag.name == "w:fldChar" {
            open.push(Reference {
                locked,
                plain: in_result,
                ..Reference::default()
            });
        }
    }
    let mut open = open.iter().enumerate();
    (!open.any(|(depth, field)| is_reference(field, depth))).then_some(found)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn number(code: &str, from: &str, to: &str) -> S13PageNumber {
        let [code, from, to] = [code, from, to].map(str::to_owned);
        S13PageNumber {
            code,
            locked: false,
            from,
            to,
        }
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
    fn references_are_told_apart_by_place_and_lock() {
        let [three, four] = ["3", "4"].map(|shown| complex("PAGEREF A", &text(shown)));
        let lock = |xml: &str| {
            xml.replace("\"begin\"", "\"begin\" w:fldLock=\"1\"")
                .replace(" w:instr", " w:fldLock=\"true\" w:instr")
        };
        let simple = |shown: &str| {
            let run = text(shown);
            format!(r#"<w:fldSimple w:instr="PAGEREF A">{run}</w:fldSimple>"#)
        };
        let [stays, changes] = ["3", "4"].map(|to| number(" PAGEREF A ", "3", to));
        let locked = S13PageNumber {
            locked: true,
            ..stays.clone()
        };
        let written = |line: &[&str], numbers: [&S13PageNumber; 2]| {
            let line = format!("<w:p>{}</w:p>", line.concat());
            numbers_in_place(&line, &numbers.map(Clone::clone))
        };
        let paragraph = |line: &[&str]| Some(format!("<w:p>{}</w:p>", line.concat()));
        assert_eq!(
            written(&[&three, &three], [&changes, &changes]),
            paragraph(&[&four, &four])
        );
        for numbers in [[&stays, &changes], [&changes, &stays]] {
            assert_eq!(written(&[&three, &three], numbers), None);
        }
        // The reader drops a deleted field.
        let deleted = three
            .replace("w:instrText", "w:delInstrText")
            .replace("w:t>", "w:delText>");
        let deleted = format!("<w:del w:id=\"1\">{deleted}</w:del>");
        assert_eq!(
            numbers_in_place(
                &format!("<w:p>{deleted}{three}</w:p>"),
                std::slice::from_ref(&changes)
            ),
            paragraph(&[&deleted, &four])
        );
        for (open, held, new) in [
            (three.clone(), lock(&three), four.clone()),
            (simple("3"), lock(&simple("3")), simple("4")),
        ] {
            assert_eq!(
                written(&[&open, &held], [&changes, &locked]),
                paragraph(&[&new, &held])
            );
            assert_eq!(
                written(&[&held, &open], [&locked, &changes]),
                paragraph(&[&held, &new])
            );
            for (line, numbers) in [
                ([&open, &held], [&locked, &changes]),
                ([&open, &held], [&stays, &changes]),
                ([&open, &open], [&changes, &locked]),
            ] {
                assert_eq!(written(&line.map(String::as_str), numbers), None);
            }
        }
        for line in [&[&three[..]][..], &[&three, &three, &three]] {
            assert_eq!(written(line, [&changes, &changes]), None);
        }
        let longer = complex("PAGEREF A", &text("13"));
        for numbers in [[&changes, &stays], [&stays, &changes]] {
            assert_eq!(written(&[&longer, &three], numbers), None);
        }
        let changed_lock = S13PageNumber {
            locked: true,
            ..changes.clone()
        };
        assert_eq!(
            written(&[&lock(&three), &three], [&changed_lock, &stays]),
            None
        );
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
    fn a_formula_changes_unless_another_field_holds_it() {
        let sum = |shown: &str| complex(r#"=SUM(ABOVE) \# "0.0""#, &text(shown));
        let line = |shown: &str, page: &str| {
            let data =
                r#"<w:fldChar w:fldCharType="begin"><w:fldData>AA==</w:fldData></w:fldChar>"#;
            let sum = sum(shown).replace(r#"<w:fldChar w:fldCharType="begin"/>"#, data);
            assert!(sum.contains(data));
            let page = complex("PAGEREF A", &text(page));
            format!("<w:p>{sum}{page}</w:p>")
        };
        let numbers = [
            number(r#"=SUM(ABOVE) \# "0.0""#, "1.0", "2.5"),
            number("PAGEREF A", "3", "4"),
        ];
        assert_eq!(
            numbers_in_place(&line("1.0", "3"), &numbers).unwrap(),
            line("2.5", "4")
        );
        assert!(numbers_in_place(&line("1.0", "3"), &numbers[1..]).is_none());
        let nested = |page: &str| {
            let page = complex("PAGEREF A", &text(page));
            format!("<w:p>{}{page}</w:p>", complex("TOC", &sum("1.0")))
        };
        assert_eq!(
            numbers_in_place(&nested("3"), &numbers[1..]).unwrap(),
            nested("4")
        );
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
