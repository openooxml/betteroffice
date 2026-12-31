mod scan;

use crate::ParseError;
pub use scan::MAX_NESTING_CEILING;
#[doc(hidden)]
pub use scan::{MAX_INLINE_WRAPPERS, scan_story_nesting, with_nesting_stack};
pub(crate) use scan::{MAX_NESTING_DEPTH, MAX_XML_DEPTH};
use scan::{scan_xml_nesting, xml_depth_bound};

pub(crate) const fn json_depth_bound(depth: usize) -> usize {
    xml_depth_bound(depth) + depth
}

pub(crate) fn limit(kind: &'static str, part: &str) -> ParseError {
    ParseError::ResourceLimit {
        kind,
        part: part.to_owned(),
    }
}

pub fn nesting_depth_part(message: &str) -> Option<&str> {
    message.strip_prefix("resource limit nestingDepth exceeded in ")
}

pub(crate) fn scan_package(parts: &[(String, Vec<u8>)], story_root: bool) -> usize {
    xml_parts(parts)
        .map(|xml| scan_xml_nesting(xml, story_root).0)
        .max()
        .unwrap_or(0)
}

fn xml_parts(parts: &[(String, Vec<u8>)]) -> impl Iterator<Item = &[u8]> {
    parts.iter().filter_map(|(_, xml)| {
        let looks_like_xml = xml
            .strip_prefix(b"\xef\xbb\xbf")
            .unwrap_or(xml)
            .iter()
            .find(|byte| !byte.is_ascii_whitespace())
            == Some(&b'<');
        looks_like_xml.then_some(xml.as_slice())
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::ParseLimits;

    #[test]
    fn derived_caps() {
        assert_eq!(MAX_NESTING_CEILING, 2 * MAX_NESTING_DEPTH);
        assert_eq!(MAX_INLINE_WRAPPERS, MAX_NESTING_DEPTH / 4);
        assert_eq!(
            MAX_XML_DEPTH,
            9 * 2 * MAX_NESTING_DEPTH + 2 * (MAX_NESTING_DEPTH / 4) + 32
        );
        assert_eq!(ParseLimits::default().max_nesting_depth, MAX_NESTING_DEPTH);
        assert_eq!(ParseLimits::default().max_xml_depth, MAX_XML_DEPTH);
    }

    #[test]
    fn a_truncated_story_keeps_its_depth_and_later_stories_are_scanned() {
        let truncated = b"<w:document><w:body><w:sdt></w:sdt><w:p";
        assert_eq!(scan_story_nesting(truncated), (1, 3));
        let parts = [
            ("word/document.xml".to_owned(), truncated.to_vec()),
            (
                "word/header1.xml".to_owned(),
                b"<w:hdr><w:p><w:r><w:t>A & B</w:t></w:r></w:p>\
                  <w:sdt><w:sdtContent><w:tbl/></w:sdtContent></w:sdt></w:hdr>"
                    .to_vec(),
            ),
        ];
        assert_eq!(scan_package(&parts, true), 2);
    }

    #[test]
    fn inline_controls_use_the_paragraph_budget_once_per_control() {
        for depth in [MAX_INLINE_WRAPPERS, 4 * MAX_INLINE_WRAPPERS] {
            let xml = format!(
                "<x:hdr xmlns:x='{}'><x:p>{}<x:r/><x:r/>{}</x:p></x:hdr>",
                crate::xml::namespaces::W,
                "<x:sdt><x:sdtContent>".repeat(depth),
                "</x:sdtContent></x:sdt>".repeat(depth),
            );
            assert_eq!(scan_story_nesting(xml.as_bytes()), (depth, 4 + depth * 2));
        }
    }

    #[test]
    fn measures_past_every_bound_without_refusing() {
        let depth = MAX_XML_DEPTH + 8;
        let xml = format!(
            "<w:document><w:body>{}{}</w:body></w:document>",
            "<w:tbl><w:tr><w:tc>".repeat(depth),
            "</w:tc></w:tr></w:tbl>".repeat(depth),
        );
        assert_eq!(scan_story_nesting(xml.as_bytes()).0, depth);
    }

    #[test]
    fn visits_each_element_once_in_wide_and_deep_stories() {
        let open = "<w:sdt><w:sdtPr><w:id w:val='1'/></w:sdtPr><w:sdtContent>";
        for siblings in [200, 2000] {
            let xml = format!(
                "<w:document xmlns:w='{}'><w:body>{}{}{}</w:body></w:document>",
                crate::xml::namespaces::W,
                open.repeat(MAX_NESTING_DEPTH),
                "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>".repeat(siblings),
                "</w:sdtContent></w:sdt>".repeat(MAX_NESTING_DEPTH),
            );
            assert_eq!(
                scan_story_nesting(xml.as_bytes()),
                (MAX_NESTING_DEPTH, 2 + 4 * MAX_NESTING_DEPTH + 3 * siblings)
            );
        }
    }
}
