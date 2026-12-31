use std::collections::{HashMap, HashSet};
use std::ops::Range;

use docx_parse::namespaces::{MC, W};
use docx_parse::{XmlElement, XmlNode, element_span};

use super::xml::{Namespaces, W_STRICT, canonical_string};
use super::{compose, package};

struct Table {
    root: XmlElement,
    ns: Namespaces,
    fonts: Vec<(String, XmlElement)>,
}

impl Table {
    fn read(path: &str, bytes: &[u8]) -> Option<Self> {
        let mut root = package::parse(bytes, path)?.roots.pop()?;
        let mut ns = Namespaces::default();
        root.attributes.entry("xmlns".to_owned()).or_default();
        ns.enter(&root);
        if ns.w_local(&root) != Some("fonts") {
            return None;
        }
        let mut names = HashSet::new();
        let mut fonts = Vec::new();
        for node in std::mem::take(&mut root.children) {
            let XmlNode::Element(font) = node else {
                continue;
            };
            let mark = ns.enter(&font);
            if ns.w_local(&font) != Some("font") {
                return None;
            }
            let mut values = font.attributes.iter().filter_map(|(key, value)| {
                matches!(ns.resolve(key, true), (Some(W | W_STRICT), "name")).then_some(value)
            });
            let name = values.next()?;
            if name.is_empty() || values.next().is_some() || !names.insert(name.clone()) {
                return None;
            }
            ns.leave(mark);
            fonts.push((name.clone(), font));
        }
        Some(Self { root, ns, fonts })
    }

    fn attributes(&self) -> Vec<(Option<&str>, &str, &str)> {
        let mut attributes = self
            .root
            .attributes
            .iter()
            .filter(|(key, _)| key.as_str() != "xmlns" && !key.starts_with("xmlns:"))
            .filter_map(|(key, value)| {
                let (uri, name) = self.ns.resolve(key, true);
                ((uri, name) != (Some(MC), "Ignorable")).then_some((uri, name, value.as_str()))
            })
            .collect::<Vec<_>>();
        attributes.sort_unstable();
        attributes
    }
}

/// Whether an entry holds only names of the main namespace and embeds no font.
fn copyable(element: &XmlElement, ns: &mut Namespaces) -> bool {
    let mark = ns.enter(element);
    let known = ns
        .w_local(element)
        .is_some_and(|name| !name.starts_with("embed"))
        && element.attributes.keys().all(|key| {
            key == "xmlns"
                || key.starts_with("xmlns:")
                || matches!(ns.resolve(key, true), (Some(W | W_STRICT), _))
        })
        && element.child_elements().all(|child| copyable(child, ns));
    ns.leave(mark);
    known
}

/// Whether the part declares no encoding but UTF-8, which added entries are written in.
fn declares_utf8(xml: &str) -> bool {
    xml.trim_start_matches('\u{feff}')
        .strip_prefix("<?xml")
        .and_then(|rest| rest.split_once("?>")?.0.split_once("encoding"))
        .is_none_or(|(_, value)| {
            let name = value.split(['"', '\'']).nth(1);
            name.is_some_and(|name| name.eq_ignore_ascii_case("utf-8"))
        })
}

pub(super) struct Plan {
    pub path: String,
    source: Namespaces,
    target: Namespaces,
    added: Vec<XmlElement>,
    replaced: Range<usize>,
    close: Option<String>,
}

impl Plan {
    pub fn inspect(path: &str, left: &[u8], right: &[u8]) -> Option<Self> {
        let mut before = Table::read(path, left)?;
        let mut after = Table::read(path, right)?;
        if before.ns.resolve(&before.root.name, false) != after.ns.resolve(&after.root.name, false)
            || before.attributes() != after.attributes()
        {
            return None;
        }
        let known: HashMap<_, _> = before
            .fonts
            .iter()
            .map(|(name, font)| (name.as_str(), font))
            .collect();
        let mut added = Vec::new();
        for (name, font) in after.fonts {
            if let Some(original) = known.get(name.as_str()) {
                if canonical_string(original, &mut before.ns)
                    != canonical_string(&font, &mut after.ns)
                {
                    return None;
                }
                continue;
            }
            if !copyable(&font, &mut after.ns) {
                return None;
            }
            added.push(font);
        }
        let xml = std::str::from_utf8(left).ok()?;
        if !declares_utf8(xml) {
            return None;
        }
        let (replaced, close) = if let Some(last) = before.fonts.len().checked_sub(1) {
            let at = element_span(xml, &[last as u32])?.end;
            (at..at, None)
        } else {
            let span = element_span(xml, &[])?;
            let raw = &xml[span.clone()];
            if raw.ends_with("/>") {
                (span.end - 2..span.end, Some(before.root.name))
            } else {
                let at = span.start + raw.rfind("</")?;
                (at..at, None)
            }
        };
        Some(Self {
            path: path.into(),
            source: after.ns,
            target: before.ns,
            added,
            replaced,
            close,
        })
    }

    pub fn has_additions(&self) -> bool {
        !self.added.is_empty()
    }

    pub fn write(self, bytes: &mut Vec<u8>, limit: usize) -> Option<Expected> {
        let available = limit.checked_sub(bytes.len() - self.replaced.len())?;
        let mut insertion = String::new();
        if self.close.is_some() {
            insertion.push('>');
        }
        for font in &self.added {
            let mut copy = font.clone();
            compose::bind(&mut copy, &self.source, &self.target);
            let xml = copy.to_xml();
            if insertion.len() + xml.len() > available {
                return None;
            }
            insertion.push_str(&xml);
        }
        if let Some(name) = &self.close {
            insertion.push_str(&format!("</{name}>"));
        }
        if insertion.len() > available {
            return None;
        }
        bytes.splice(self.replaced.clone(), insertion.bytes());
        Some(Expected {
            plan: self,
            insertion,
        })
    }
}

pub(super) struct Expected {
    plan: Plan,
    insertion: String,
}

impl Expected {
    pub fn path(&self) -> &str {
        &self.plan.path
    }

    pub fn matches(&self, original: &[u8], saved: &[u8]) -> bool {
        let plan = &self.plan;
        let range = &plan.replaced;
        if saved
            .strip_prefix(&original[..range.start])
            .and_then(|tail| tail.strip_suffix(&original[range.end..]))
            != Some(self.insertion.as_bytes())
        {
            return false;
        }
        let (Some(mut before), Some(mut output)) = (
            Table::read(self.path(), original),
            Table::read(self.path(), saved),
        ) else {
            return false;
        };
        if output.fonts.len() != before.fonts.len() + plan.added.len() {
            return false;
        }
        let mut source = plan.source.clone();
        let expected = before
            .fonts
            .iter()
            .map(|(_, font)| canonical_string(font, &mut before.ns))
            .chain(
                plan.added
                    .iter()
                    .map(|font| canonical_string(font, &mut source)),
            );
        output
            .fonts
            .iter()
            .map(|(_, font)| canonical_string(font, &mut output.ns))
            .eq(expected)
    }
}
