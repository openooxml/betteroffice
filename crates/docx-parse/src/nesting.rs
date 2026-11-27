use std::collections::HashMap;

use quick_xml::{Reader, events::Event};

use crate::{ParseBudget, ParseError, ParseLimits};

pub(crate) const MAX_NESTING_DEPTH: usize =
    nesting_bound(option_env!("BETTEROFFICE_DOCX_TEST_NESTING_DEPTH"));

const fn nesting_bound(value: Option<&str>) -> usize {
    match value {
        None => 64,
        Some(value) => match value.as_bytes() {
            b"64" => 64,
            b"128" => 128,
            _ => panic!("BETTEROFFICE_DOCX_TEST_NESTING_DEPTH must be 64 or 128"),
        },
    }
}

pub const MAX_NESTING_CEILING: usize = 2 * MAX_NESTING_DEPTH;
#[doc(hidden)]
pub const MAX_INLINE_WRAPPERS: usize = MAX_NESTING_DEPTH / 4;
pub(crate) const MAX_XML_DEPTH: usize = xml_depth_bound(MAX_NESTING_CEILING);

const fn xml_depth_bound(depth: usize) -> usize {
    9 * depth + 2 * MAX_INLINE_WRAPPERS + 32
}

pub(crate) const fn json_depth_bound(depth: usize) -> usize {
    xml_depth_bound(depth) + depth
}

#[doc(hidden)]
pub fn with_nesting_stack<R>(depth: usize, f: impl FnOnce() -> R) -> R {
    #[cfg(not(target_arch = "wasm32"))]
    if depth > 8 {
        thread_local! {
            static ON_NESTING_STACK: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
        }
        if !ON_NESTING_STACK.get() {
            return stacker::grow(16 << 20, || {
                struct Reset;
                impl Drop for Reset {
                    fn drop(&mut self) {
                        ON_NESTING_STACK.set(false);
                    }
                }
                ON_NESTING_STACK.set(true);
                let _reset = Reset;
                f()
            });
        }
    }
    let _ = depth;
    f()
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

#[derive(Clone, Copy, Default)]
struct Frame {
    combined: usize,
    inline: usize,
    paragraph: bool,
    namespace_scope: usize,
}

#[doc(hidden)]
pub fn scan_story_nesting(
    xml: &[u8],
    part: &str,
    limits: &ParseLimits,
) -> Result<(usize, usize), ParseError> {
    scan_xml_nesting(xml, part, limits, true)
}

pub(crate) fn scan_xml_nesting(
    xml: &[u8],
    part: &str,
    limits: &ParseLimits,
    story_root: bool,
) -> Result<(usize, usize), ParseError> {
    scan_nesting(xml, part, limits, story_root, None)
}

pub(crate) fn scan_open_package(
    parts: &[(String, Vec<u8>)],
    document_path: &str,
    limits: &ParseLimits,
    mut budget: ParseBudget<'_>,
) -> Result<usize, ParseError> {
    let mut depth = 0;
    for (path, xml) in xml_parts(parts) {
        let scan_budget = if path.eq_ignore_ascii_case(document_path) {
            budget.charge_xml_bytes(xml.len(), path)?;
            Some(&mut budget)
        } else {
            None
        };
        depth = depth.max(scan_nesting(xml, path, limits, false, scan_budget)?.0);
    }
    Ok(depth)
}

fn scan_nesting(
    xml: &[u8],
    part: &str,
    limits: &ParseLimits,
    story_root: bool,
    mut budget: Option<&mut ParseBudget<'_>>,
) -> Result<(usize, usize), ParseError> {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().check_end_names = false;
    let mut frames = [Frame::default(); MAX_XML_DEPTH + 1];
    let mut namespaces = HashMap::new();
    let mut history = Vec::new();
    let mut depth = 0;
    let mut deepest = 0;
    let mut elements = 0;
    let combined_cap = limits.max_nesting_depth.min(MAX_NESTING_CEILING);
    let element_cap = limits.max_xml_depth.min(MAX_XML_DEPTH);
    loop {
        let event = reader
            .read_event()
            .map_err(|error| ParseError::MalformedXml {
                part: part.to_owned(),
                offset: reader.buffer_position(),
                message: error.to_string(),
            })?;
        if let Some(budget) = &mut budget {
            budget.charge_event(part)?;
        }
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(start) | Event::Empty(start) => {
                let scope = history.len();
                let decoder = reader.decoder();
                for attribute in start.attributes().with_checks(false).flatten() {
                    let key = attribute.key.as_ref();
                    let prefix = if key == b"xmlns" {
                        &b""[..]
                    } else if let Some(prefix) = key.strip_prefix(b"xmlns:") {
                        prefix
                    } else {
                        continue;
                    };
                    let word = attribute
                        .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, decoder)
                        .is_ok_and(|uri| {
                            matches!(
                                uri.as_ref(),
                                crate::xml::namespaces::W
                                    | "http://purl.oclc.org/ooxml/wordprocessingml/main"
                            )
                        });
                    let previous = namespaces.insert(prefix.to_vec(), word);
                    history.push((prefix.to_vec(), previous));
                }
                let name = start.name();
                let (prefix, local) = name
                    .as_ref()
                    .iter()
                    .position(|byte| *byte == b':')
                    .map_or((&b""[..], name.as_ref()), |colon| {
                        (&name.as_ref()[..colon], &name.as_ref()[colon + 1..])
                    });
                let word = namespaces.get(prefix).copied().unwrap_or(prefix == b"w");
                if elements == 0
                    && story_root
                    && (!word
                        || !matches!(
                            local,
                            b"document"
                                | b"hdr"
                                | b"ftr"
                                | b"footnotes"
                                | b"endnotes"
                                | b"comments"
                        ))
                {
                    return Ok((0, 0));
                }
                elements += 1;
                let mut frame = frames[depth];
                frame.namespace_scope = scope;
                if word {
                    match local {
                        b"p" => {
                            frame.paragraph = true;
                            frame.inline = 0;
                        }
                        b"txbxContent" => {
                            frame.combined += 1;
                            frame.paragraph = false;
                            frame.inline = 0;
                        }
                        b"tbl" => frame.combined += 1,
                        b"sdt" if !frame.paragraph => frame.combined += 1,
                        b"hyperlink" | b"dir" | b"bdo" | b"smartTag" | b"customXml"
                        | b"fldSimple" | b"sdt"
                            if frame.paragraph =>
                        {
                            frame.inline += 1
                        }
                        _ => {}
                    }
                }
                if frame.combined > combined_cap || frame.inline > MAX_INLINE_WRAPPERS {
                    return Err(limit("nestingDepth", part));
                }
                if depth >= element_cap {
                    return Err(limit("xmlDepth", part));
                }
                deepest = deepest
                    .max(frame.combined + frame.inline)
                    .max((depth + 1) / 9);
                if empty {
                    restore_namespaces(&mut namespaces, &mut history, scope);
                } else {
                    depth += 1;
                    frames[depth] = frame;
                }
            }
            Event::End(_) if depth > 0 => {
                restore_namespaces(&mut namespaces, &mut history, frames[depth].namespace_scope);
                depth -= 1;
            }
            Event::Eof => return Ok((deepest, elements)),
            _ => {}
        }
    }
}

fn restore_namespaces(
    namespaces: &mut HashMap<Vec<u8>, bool>,
    history: &mut Vec<(Vec<u8>, Option<bool>)>,
    scope: usize,
) {
    while history.len() > scope
        && let Some((prefix, previous)) = history.pop()
    {
        if let Some(word) = previous {
            namespaces.insert(prefix, word);
        } else {
            namespaces.remove(&prefix);
        }
    }
}

pub(crate) fn scan_package(
    parts: &[(String, Vec<u8>)],
    limits: &ParseLimits,
) -> Result<usize, ParseError> {
    let mut depth = 0;
    for (path, xml) in xml_parts(parts) {
        depth = depth.max(scan_story_nesting(xml, path, limits)?.0);
    }
    Ok(depth)
}

fn xml_parts(parts: &[(String, Vec<u8>)]) -> impl Iterator<Item = (&str, &[u8])> {
    parts.iter().filter_map(|(path, xml)| {
        let looks_like_xml = xml
            .strip_prefix(b"\xef\xbb\xbf")
            .unwrap_or(xml)
            .iter()
            .find(|byte| !byte.is_ascii_whitespace())
            == Some(&b'<');
        looks_like_xml.then_some((path.as_str(), xml.as_slice()))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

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
    fn inline_controls_use_the_paragraph_budget_once_per_control() {
        for depth in [MAX_INLINE_WRAPPERS, MAX_INLINE_WRAPPERS + 1] {
            let xml = format!(
                "<x:hdr xmlns:x='{}'><x:p>{}<x:r/><x:r/>{}</x:p></x:hdr>",
                crate::xml::namespaces::W,
                "<x:sdt><x:sdtContent>".repeat(depth),
                "</x:sdtContent></x:sdt>".repeat(depth),
            );
            let result = scan_story_nesting(xml.as_bytes(), "header", &ParseLimits::default());
            if depth == MAX_INLINE_WRAPPERS {
                assert_eq!(result.unwrap(), (depth, 4 + depth * 2));
            } else {
                assert!(matches!(
                    result,
                    Err(ParseError::ResourceLimit {
                        kind: "nestingDepth",
                        ..
                    })
                ));
            }
        }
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
            let scanned = scan_story_nesting(xml.as_bytes(), "document", &ParseLimits::default());
            assert_eq!(
                scanned.unwrap(),
                (MAX_NESTING_DEPTH, 2 + 4 * MAX_NESTING_DEPTH + 3 * siblings)
            );
        }
    }
}
