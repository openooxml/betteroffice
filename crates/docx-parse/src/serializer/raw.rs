//! Validation for the narrowly allowed lossless XML replay fields.

use std::borrow::Cow;

use quick_xml::NsReader;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};

use crate::xml::{
    ParseBudget, ParseError, ParseLimits, XmlElement, is_legal_xml_character, parse_xml_strict,
};

const XSI_NAMESPACE: &str = "http://www.w3.org/2001/XMLSchema-instance";

/// Complete namespace context used by WordprocessingML content fragments.
/// The wrapper is never emitted; it only makes captured prefixed subtrees
/// independently parseable under the safe XML budget.
pub(crate) const CONTENT_FRAGMENT_PREFIX: &str = concat!(
    "<s11:root xmlns:s11=\"urn:openooxml:serializer-fragment\" ",
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" ",
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ",
    "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" ",
    "xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
    "xmlns:o=\"urn:schemas-microsoft-com:office:office\" ",
    "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" ",
    "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" ",
    "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" ",
    "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" ",
    "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" ",
    "xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" ",
    "xmlns:w16=\"http://schemas.microsoft.com/office/word/2018/wordml\" ",
    "xmlns:w16cex=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\" ",
    "xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\" ",
    "xmlns:w16du=\"http://schemas.microsoft.com/office/word/2023/wordml/word16du\" ",
    "xmlns:w16sdtdh=\"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash\" ",
    "xmlns:w16sdtfl=\"http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock\" ",
    "xmlns:w16se=\"http://schemas.microsoft.com/office/word/2015/wordml/symex\" ",
    "xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\" ",
    "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" ",
    "xmlns:wpi=\"http://schemas.microsoft.com/office/word/2010/wordprocessingInk\" ",
    "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"
);

/// A fragment wrapper declaring no prefix.
const BARE_FRAGMENT_PREFIX: &str = "<s11:root>";

/// A replayed foreign fragment must still be exactly one well-formed
/// element; the resolver-free reader accepts its authored prefixes as-is.
pub(crate) fn validate_replayed_fragment(xml: &str) -> Result<(), ParseError> {
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let document = parse_xml_strict(xml.as_bytes(), "replayed-fragment", &mut budget)?;
    let root = document.root().ok_or_else(|| {
        ParseError::Canonical("replayed fragment must contain exactly one element".to_owned())
    })?;
    if matches!(root.name.as_str(), "w:bookmarkStart" | "w:bookmarkEnd") {
        for name in root.attributes.keys() {
            if let Some((prefix, local)) = name.split_once(':')
                && !matches!(prefix, "w" | "xml" | "xmlns")
                && matches!(local, "id" | "name")
                && !root.attributes.contains_key(&format!("xmlns:{prefix}"))
            {
                return Err(ParseError::Canonical(format!(
                    "unbound block bookmark attribute {name}"
                )));
            }
        }
    }
    Ok(())
}

pub(crate) fn validate_raw_subtree(
    xml: &str,
    expected_prefix: &str,
    expected_local_name: &str,
) -> Result<(), ParseError> {
    with_raw_subtree(xml, CONTENT_FRAGMENT_PREFIX, |_, child| {
        require_name(child, expected_prefix, expected_local_name)
    })
}

/// Validates a kept `w:ffData` whose prefixes are each declared in it or by every story root.
pub(crate) fn validate_form_field_data(xml: &str) -> Result<(), ParseError> {
    with_raw_subtree(xml, BARE_FRAGMENT_PREFIX, |_, child| {
        require_name(child, "w", "ffData")
    })?;
    let used = super::splice::required_prefixes(xml).ok_or_else(|| {
        ParseError::Canonical("validated XML fragment is not well-formed".to_owned())
    })?;
    if let Some(prefix) = used
        .into_iter()
        .find(|prefix| !super::parts::is_story_root_prefix(prefix))
    {
        return Err(ParseError::Canonical(format!("unbound prefix {prefix}")));
    }
    if carries_schema_instance_attribute(xml) {
        return Err(ParseError::Canonical(
            "schema instance attributes are not supported".to_owned(),
        ));
    }
    Ok(())
}

/// True when an attribute of `xml` is in the schema instance namespace.
fn carries_schema_instance_attribute(xml: &str) -> bool {
    let source = format!("<root {}>{xml}</root>", super::parts::DOCUMENT_NAMESPACES);
    let mut reader = NsReader::from_str(&source);
    loop {
        let element = match reader.read_resolved_event() {
            Ok((_, Event::Start(element) | Event::Empty(element))) => element,
            Ok((_, Event::Eof)) => return false,
            Ok(_) => continue,
            Err(_) => return true,
        };
        for attribute in element.attributes() {
            let Ok(attribute) = attribute else {
                return true;
            };
            if let (ResolveResult::Bound(Namespace(uri)), _) =
                reader.resolver().resolve_attribute(attribute.key)
                && std::str::from_utf8(uri)
                    .ok()
                    .and_then(|uri| quick_xml::escape::unescape(uri).ok())
                    .is_none_or(|uri| uri == XSI_NAMESPACE)
            {
                return true;
            }
        }
    }
}

fn with_raw_subtree(
    xml: &str,
    wrapper: &str,
    check: impl for<'e> FnOnce(&'e XmlElement, &'e XmlElement) -> Result<(), ParseError>,
) -> Result<(), ParseError> {
    let source = format!("{wrapper}{xml}</s11:root>");
    let limits = ParseLimits::default();
    let document = parse_xml_strict(
        source.as_bytes(),
        "serializer-validated-raw.xml",
        &mut ParseBudget::new(&limits),
    )?;
    let root = document.root().ok_or_else(|| {
        ParseError::Canonical("validated XML fragment has no wrapper root".to_owned())
    })?;
    let mut children = root.child_elements();
    let child = children
        .next()
        .ok_or_else(|| ParseError::Canonical("validated XML fragment has no subtree".to_owned()))?;
    if children.next().is_some() || root.children.len() != 1 {
        return Err(ParseError::Canonical(
            "validated XML fragment must contain exactly one subtree".to_owned(),
        ));
    }
    check(root, child)
}

/// The equation `xml` without the characters XML does not allow. A program that shares the document
/// can have put it there unchecked, and a part that holds one of them is no XML any more.
pub(crate) fn math_subtree(xml: &str) -> Result<Cow<'_, str>, ParseError> {
    let xml = legal(xml);
    validate_math_subtree(&xml)?;
    Ok(xml)
}

/// `xml` without the characters XML does not allow, written as they are or by their number.
fn legal(xml: &str) -> Cow<'_, str> {
    let mut output = String::new();
    let (mut from, mut at) = (0, 0);
    while let Some(character) = xml[at..].chars().next() {
        let illegal = match character {
            '&' => illegal_reference(&xml[at..]),
            _ => (!is_legal_xml_character(character)).then_some(character.len_utf8()),
        };
        if illegal.is_some() {
            output.push_str(&xml[from..at]);
        }
        at += illegal.unwrap_or(character.len_utf8());
        if illegal.is_some() {
            from = at;
        }
    }
    if from == 0 {
        return Cow::Borrowed(xml);
    }
    output.push_str(&xml[from..]);
    Cow::Owned(output)
}

/// The length of the reference `xml` begins with, where it names a character XML does not allow.
fn illegal_reference(xml: &str) -> Option<usize> {
    let body = xml.strip_prefix("&#")?;
    let body = &body[..body.find(';')?];
    let (digits, radix) = match body.strip_prefix('x') {
        Some(digits) => (digits, 16),
        None => (body, 10),
    };
    if digits.is_empty() || !digits.chars().all(|digit| digit.is_digit(radix)) {
        return None;
    }
    let named = u32::from_str_radix(digits, radix)
        .ok()
        .and_then(char::from_u32);
    (!named.is_some_and(is_legal_xml_character)).then_some(body.len() + 3)
}

fn validate_math_subtree(xml: &str) -> Result<(), ParseError> {
    let source = format!("{CONTENT_FRAGMENT_PREFIX}{xml}</s11:root>");
    let limits = ParseLimits::default();
    let document = parse_xml_strict(
        source.as_bytes(),
        "serializer-validated-math.xml",
        &mut ParseBudget::new(&limits),
    )?;
    let root = document.root().ok_or_else(|| {
        ParseError::Canonical("validated math fragment has no wrapper root".to_owned())
    })?;
    let mut children = root.child_elements();
    let child = children.next().ok_or_else(|| {
        ParseError::Canonical("validated math fragment has no subtree".to_owned())
    })?;
    if children.next().is_some() || root.children.len() != 1 {
        return Err(ParseError::Canonical(
            "validated math fragment must contain exactly one subtree".to_owned(),
        ));
    }
    if !child.name.starts_with("m:") || !matches!(child.local_name(), "oMath" | "oMathPara") {
        return Err(ParseError::Canonical(format!(
            "validated math fragment expected m:oMath or m:oMathPara, found {}",
            child.name
        )));
    }
    Ok(())
}

fn require_name(
    element: &XmlElement,
    expected_prefix: &str,
    expected_local_name: &str,
) -> Result<(), ParseError> {
    let expected = format!("{expected_prefix}:{expected_local_name}");
    if element.name != expected {
        return Err(ParseError::Canonical(format!(
            "validated XML fragment expected {expected}, found {}",
            element.name
        )));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_equation_is_written_without_the_characters_xml_does_not_allow() {
        let accent = |mark: &str| {
            format!(
                r#"<m:oMath><m:acc><m:accPr><m:chr m:val="{mark}"/></m:accPr><m:e/></m:acc></m:oMath>"#
            )
        };
        for mark in [
            "\u{1}", "&#1;", "&#x1F;", "\u{FFFE}", "&#xFFFE;", "&#xD800;",
        ] {
            let written = math_subtree(&accent(&format!("{mark}^{mark}")))
                .unwrap()
                .into_owned();
            assert_eq!(written, accent("^"), "{mark:?}");
        }
        for mark in ["^", "&#945;", "&#x3B1;", "&amp;", "α"] {
            let whole = accent(mark);
            assert!(
                matches!(math_subtree(&whole), Ok(Cow::Borrowed(_))),
                "{mark}"
            );
        }
    }

    #[test]
    fn accepts_one_expected_subtree_and_rejects_siblings_or_doctype() {
        validate_raw_subtree("<w:sdtPr><w:tag w:val=\"safe\"/></w:sdtPr>", "w", "sdtPr").unwrap();
        assert!(validate_raw_subtree("<w:sdtPr/><w:sdtPr/>", "w", "sdtPr").is_err());
        assert!(
            validate_raw_subtree(
                "<!DOCTYPE x [<!ENTITY p SYSTEM 'file:///etc/passwd'>]><w:sdtPr/>",
                "w",
                "sdtPr"
            )
            .is_err()
        );
    }

    #[test]
    fn form_field_data_requires_each_prefix_bound_in_the_fragment_or_by_every_story_root() {
        validate_form_field_data(
            r#"<w:ffData xmlns:ext="urn:x"><w:name w:val="T"/><ext:foo w14:x="1" xml:space="preserve"/></w:ffData>"#,
        )
        .unwrap();
        for (xml, prefix) in [
            (r#"<w:ffData><ext:foo/></w:ffData>"#, "ext"),
            (r#"<w:ffData><w:name ext:val="T"/></w:ffData>"#, "ext"),
            (
                r#"<w:ffData><w:name><ext:foo xmlns:ext="urn:x"/></w:name><ext:bar/></w:ffData>"#,
                "ext",
            ),
            (r#"<w:ffData><w16du:foo/></w:ffData>"#, "w16du"),
        ] {
            let error = validate_form_field_data(xml).unwrap_err().to_string();
            assert!(
                error.contains(&format!("unbound prefix {prefix}")),
                "{xml}: {error}"
            );
        }
    }
}

#[cfg(test)]
mod replay_tests {
    use super::*;

    #[test]
    fn replayed_bookmark_identities_require_bound_aliases() {
        for xml in [
            r#"<w:bookmarkStart b:id="7" w:name="Range"/>"#,
            r#"<w:bookmarkEnd b:id="7"/>"#,
            r#"<w:bookmarkStart w:id="7" b:name="Range"/>"#,
        ] {
            assert!(validate_replayed_fragment(xml).is_err(), "{xml}");
        }
        validate_replayed_fragment(
            r#"<w:bookmarkStart xmlns:b="http://schemas.openxmlformats.org/wordprocessingml/2006/main" b:id="7" b:name="Range"/>"#,
        ).unwrap();
    }

    #[test]
    fn replay_validation_rejects_unescaped_emitted_values() {
        for xml in [
            r#"<x:block x:q="a&b"/>"#,
            r#"<x:block x:q="a<b"/>"#,
            "<x:block>a&b</x:block>",
            "<x:block/><x:block/>",
        ] {
            assert!(validate_replayed_fragment(xml).is_err(), "{xml}");
        }
        validate_replayed_fragment(
            r#"<x:block x:q="a&amp;&lt;&gt;&quot;b">a&amp;&lt;&gt;b</x:block>"#,
        )
        .unwrap();
    }
}
