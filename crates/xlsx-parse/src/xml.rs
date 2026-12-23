//! shared quick-xml plumbing: depth-capped pull loop, text collection,
//! attribute lookup, and opc path helpers. malformed input errors, never panics.

use std::borrow::Cow;
use std::collections::HashSet;

use quick_xml::Reader;
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesStart, BytesText, Event};
use quick_xml::name::QName;

use crate::{MAX_DEPTH, ParseError};

/// length of a leading utf-8 byte order mark. quick-xml skips one without
/// counting it in `buffer_position`.
pub(crate) fn utf8_bom_len(data: &[u8]) -> usize {
    if data.starts_with(b"\xEF\xBB\xBF") {
        3
    } else {
        0
    }
}

/// build a reader over an in-memory part. empty elements expand to start+end;
/// dtd handling stays at quick-xml's safe default (no external entities).
pub(crate) fn reader(data: &[u8]) -> Reader<&[u8]> {
    let mut r = Reader::from_reader(data);
    let cfg = r.config_mut();
    cfg.expand_empty_elements = true;
    cfg.check_end_names = true;
    r
}

/// pull one event borrowed from the input, maintaining nesting depth and
/// rejecting input past `MAX_DEPTH`. nothing is copied: callers that keep a
/// slice past the next event own it themselves.
pub(crate) fn next_event<'a>(
    reader: &mut Reader<&'a [u8]>,
    depth: &mut usize,
) -> Result<Event<'a>, ParseError> {
    let ev = reader.read_event().map_err(xml_err)?;
    match &ev {
        Event::Start(_) => {
            *depth += 1;
            if *depth > MAX_DEPTH {
                return Err(ParseError::DepthExceeded);
            }
        }
        Event::End(_) => *depth = depth.saturating_sub(1),
        _ => {}
    }
    Ok(ev)
}

/// collect all descendant text of the element whose start was just read,
/// flattening nested markup. `depth` must already reflect that start element.
pub(crate) fn collect_text(
    reader: &mut Reader<&[u8]>,
    depth: &mut usize,
) -> Result<String, ParseError> {
    let target = *depth;
    let mut out = String::new();
    loop {
        match next_event(reader, depth)? {
            Event::Text(t) => out.push_str(&t.xml10_content().map_err(xml_err)?),
            Event::CData(t) => out.push_str(&t.xml10_content().map_err(xml_err)?),
            Event::GeneralRef(r) => {
                let name = r.decode().map_err(xml_err)?;
                out.push_str(&resolve_entity(&name)?);
            }
            Event::End(_) if *depth < target => break,
            Event::Eof => return Err(ParseError::Malformed("unexpected eof in text".into())),
            _ => {}
        }
    }
    Ok(out)
}

/// resolve a bare entity name (`amp`, `#65`, `#x41`) to its text; anything
/// needing a dtd is rejected.
pub(crate) fn resolve_entity(name: &str) -> Result<String, ParseError> {
    let raw = format!("&{name};");
    quick_xml::escape::unescape(&raw)
        .map(|c| c.into_owned())
        .map_err(|_| ParseError::Malformed(format!("unresolvable entity &{name};")))
}

/// Formula text, from a cell, a defined name or a conditional format, escaped
/// for element content. Excel reads `_xHHHH_` in a formula literally, so a CR
/// and any other control character go out as character references, the only
/// form in which a file can bring one into a formula; a NUL, which no reference
/// can carry, is written as it came.
pub(crate) fn formula_text(text: &str) -> String {
    char_references(&quick_xml::escape::escape(text), &['\r'])
}

/// [`formula_text`] as a writer event.
pub(crate) fn text_event(text: &str) -> BytesText<'static> {
    BytesText::from_escaped(formula_text(text))
}

/// `escaped` with `also` and every character XML 1.0 cannot carry literally
/// written as decimal character references.
fn char_references(escaped: &str, also: &[char]) -> String {
    let mut out = String::with_capacity(escaped.len());
    for ch in escaped.chars() {
        if ch != '\0' && (also.contains(&ch) || (!is_xml_char(ch) && !matches!(ch, '\t' | '\n'))) {
            out.push_str(&format!("&#{};", ch as u32));
        } else {
            out.push(ch);
        }
    }
    out
}

fn is_xml_char(ch: char) -> bool {
    ch >= ' ' && ch != '\u{fffe}' && ch != '\u{ffff}'
}

/// An attribute whose value keeps its CR, LF, tab and other control characters,
/// written as character references since literal ones read back as spaces.
pub(crate) fn text_attribute<'a>(name: &'a str, value: &str) -> Attribute<'a> {
    Attribute {
        key: QName(name.as_bytes()),
        value: Cow::Owned(attribute_text(value).into_bytes()),
    }
}

/// The escaped value [`text_attribute`] writes, for markup built as text.
pub(crate) fn attribute_text(value: &str) -> String {
    char_references(&quick_xml::escape::escape(value), &['\r', '\n', '\t'])
}

/// Encode string item text the way Excel writes ST_Xstring: a CR and the other
/// characters XML 1.0 cannot carry become `_xHHHH_`, and an underscore that
/// would start such an escape is written as `_x005F_`.
pub(crate) fn encode_xstring(text: &str) -> String {
    xstring(text, false)
}

/// A number format code (`ST_Xstring`) as element text, the way Excel writes
/// it: [`encode_xstring`], then xml escaped. Writing one never fails.
pub(crate) fn format_code_text(code: &str) -> String {
    quick_xml::escape::escape(xstring(code, false)).into_owned()
}

/// An `ST_Xstring` attribute value (a number format code, a sheet, defined or
/// font name), the way Excel writes it: [`encode_xstring`] with tab and line
/// feed also as `_xHHHH_`, so attribute normalization cannot fold them into
/// spaces, then xml escaped. Writing one never fails.
pub(crate) fn xstring_attribute_value(value: &str) -> String {
    quick_xml::escape::escape(xstring(value, true)).into_owned()
}

/// [`xstring_attribute_value`] as a writer attribute.
pub(crate) fn xstring_attribute<'a>(name: &'a str, value: &str) -> Attribute<'a> {
    Attribute {
        key: QName(name.as_bytes()),
        value: Cow::Owned(xstring_attribute_value(value).into_bytes()),
    }
}

fn xstring(text: &str, attribute: bool) -> String {
    let bytes = text.as_bytes();
    let mut out = String::with_capacity(text.len());
    for (index, ch) in text.char_indices() {
        match ch {
            '_' if bytes
                .get(index + 1)
                .is_some_and(|b| matches!(b, b'x' | b'X'))
                && bytes.get(index + 6) == Some(&b'_')
                && bytes
                    .get(index + 2..index + 6)
                    .is_some_and(|hex| hex.iter().all(u8::is_ascii_hexdigit)) =>
            {
                out.push_str("_x005F_");
            }
            '\t' | '\n' if !attribute => out.push(ch),
            _ if !is_xml_char(ch) => {
                out.push_str(&format!("_x{:04X}_", ch as u32));
            }
            _ => out.push(ch),
        }
    }
    out
}

/// look up an attribute by its local name (namespace-prefix agnostic),
/// returning the unescaped value.
pub(crate) fn attr(e: &BytesStart, local: &[u8]) -> Result<Option<String>, ParseError> {
    for a in e.attributes() {
        let a = a.map_err(xml_err)?;
        if a.key.local_name().as_ref() == local {
            return Ok(Some(
                a.normalized_value(quick_xml::XmlVersion::Implicit1_0)
                    .map_err(xml_err)?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

/// the element's local name (tag without any namespace prefix).
pub(crate) fn local_name(e: &BytesStart) -> Vec<u8> {
    e.name().local_name().as_ref().to_vec()
}

/// resolve a relationship `Target` against its declaring part, collapsing
/// `.`/`..` so a smuggled traversal cannot escape the package.
pub(crate) fn resolve_part_path(base_dir: &str, target: &str) -> String {
    if let Some(abs) = target.strip_prefix('/') {
        return abs.to_string();
    }
    let mut segs: Vec<&str> = base_dir.split('/').filter(|s| !s.is_empty()).collect();
    for part in target.split('/') {
        match part {
            "" | "." => {}
            ".." => {
                segs.pop();
            }
            p => segs.push(p),
        }
    }
    segs.join("/")
}

/// [`resolve_part_path`] in the form [`find_part`] matches, so one part has one name.
pub(crate) fn resolve_part_name(base_dir: &str, target: &str) -> String {
    resolve_part_path(base_dir, target)
        .trim_start_matches('/')
        .to_owned()
}

#[cfg(test)]
thread_local! {
    static NAME_PROBES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
pub(crate) fn count_name_probe() {
    NAME_PROBES.set(NAME_PROBES.get() + 1);
}

/// Part names looked at by duplicate checks since the last call.
#[cfg(test)]
pub(crate) fn take_name_probes() -> usize {
    NAME_PROBES.replace(0)
}

/// Part names in the order first seen, each kept once whatever its ASCII case.
#[derive(Default)]
pub(crate) struct PartNames {
    order: Vec<String>,
    seen: HashSet<String>,
}

impl PartNames {
    /// Keeps `name` unless already seen, returning whether it was new.
    pub(crate) fn push(&mut self, name: String) -> bool {
        #[cfg(test)]
        count_name_probe();
        let new = self.seen.insert(name.to_ascii_lowercase());
        if new {
            self.order.push(name);
        }
        new
    }

    pub(crate) fn into_vec(self) -> Vec<String> {
        self.order
    }
}

impl FromIterator<String> for PartNames {
    fn from_iter<I: IntoIterator<Item = String>>(names: I) -> Self {
        let mut part_names = Self::default();
        for name in names {
            part_names.push(name);
        }
        part_names
    }
}

/// find a part by name, tolerating a leading slash on either side.
pub(crate) fn find_part<'a>(parts: &'a [(String, Vec<u8>)], name: &str) -> Option<&'a [u8]> {
    find_entry(parts, name).map(|(_, bytes)| bytes)
}

/// [`find_part`] with the name the package itself gives the part. Part names are
/// equal without regard to ASCII case, so a reference may spell one differently.
pub(crate) fn find_entry<'a>(
    parts: &'a [(String, Vec<u8>)],
    name: &str,
) -> Option<(&'a str, &'a [u8])> {
    let same = |(own, _): &(&str, &[u8])| own.eq_ignore_ascii_case(name.trim_start_matches('/'));
    find_exact(parts, name).or_else(|| as_long_as(parts, name).find(same))
}

/// [`find_entry`] for a usual name nothing refers to. Spelled in another case it may be
/// any other part, so only the exact name counts.
pub(crate) fn find_exact<'a>(
    parts: &'a [(String, Vec<u8>)],
    name: &str,
) -> Option<(&'a str, &'a [u8])> {
    as_long_as(parts, name).find(|(own, _)| *own == name.trim_start_matches('/'))
}

/// The entries with a name as long as `name`. The others are passed over unread, since a
/// package can hold thousands.
fn as_long_as<'a>(
    parts: &'a [(String, Vec<u8>)],
    name: &str,
) -> impl Iterator<Item = (&'a str, &'a [u8])> {
    let length = name.trim_start_matches('/').len();
    parts
        .iter()
        .filter(move |(own, _)| own.len() >= length)
        .map(|(own, bytes)| (own.trim_start_matches('/'), bytes.as_slice()))
        .filter(move |(own, _)| own.len() == length)
}

/// `name` as the package spells it, unchanged when no part answers to it.
pub(crate) fn own_part_name(parts: &[(String, Vec<u8>)], name: String) -> String {
    match find_entry(parts, &name) {
        Some((own, _)) => in_own_case(own, name),
        None => name,
    }
}

/// `name` in the case of the entry `own` it was found under, unchanged when that is its own.
pub(crate) fn in_own_case(own: &str, name: String) -> String {
    if name.trim_start_matches('/') == own {
        name
    } else {
        own.to_owned()
    }
}

pub(crate) fn xml_err<E: core::fmt::Display>(e: E) -> ParseError {
    ParseError::Xml(e.to_string())
}
