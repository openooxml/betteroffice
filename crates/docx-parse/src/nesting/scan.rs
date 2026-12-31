// Shared with font preflight to avoid linking the parser, so keep imports crate-independent.
use std::collections::HashMap;

use quick_xml::{Reader, events::Event};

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

pub(super) const fn xml_depth_bound(depth: usize) -> usize {
    9 * depth + 2 * MAX_INLINE_WRAPPERS + 32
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

#[derive(Clone, Copy, Default)]
struct Frame {
    combined: usize,
    inline: usize,
    paragraph: bool,
    namespace_scope: usize,
}

#[doc(hidden)]
pub fn scan_story_nesting(xml: &[u8]) -> (usize, usize) {
    scan_xml_nesting(xml, true)
}

pub(super) fn scan_xml_nesting(xml: &[u8], story_root: bool) -> (usize, usize) {
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().allow_dangling_amp = true;
    let mut frames = vec![Frame::default()];
    let mut namespaces = HashMap::new();
    let mut history = Vec::new();
    let mut deepest = 0;
    let mut elements = 0;
    'scan: while let Ok(event) = reader.read_event() {
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(start) | Event::Empty(start) => {
                let scope = history.len();
                let decoder = reader.decoder();
                for attribute in start.attributes().with_checks(false) {
                    let Ok(attribute) = attribute else {
                        break 'scan;
                    };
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
                                "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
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
                    return (0, 0);
                }
                elements += 1;
                let depth = frames.len() - 1;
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
                deepest = deepest
                    .max(frame.combined + frame.inline)
                    .max((depth + 1) / 9);
                if empty {
                    restore_namespaces(&mut namespaces, &mut history, scope);
                } else {
                    frames.push(frame);
                }
            }
            Event::End(_) if frames.len() > 1 => {
                if let Some(frame) = frames.pop() {
                    restore_namespaces(&mut namespaces, &mut history, frame.namespace_scope);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    (deepest, elements)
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
