//! Reads and patches captured content-control property XML (`w:sdtPr`) as the session keeps it.

use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;

use serde_json::Value;

use crate::inline::{SdtProperties, parse_sdt_properties};
use crate::paragraph_patch::Attrs;
use crate::serializer::raw::CONTENT_FRAGMENT_PREFIX;
use crate::xml::{ParseBudget, ParseError, ParseLimits, parse_xml_strict};

const W_NAMESPACE: &[u8] = b"http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14_NAMESPACE: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordml";
const FRAGMENT_SUFFIX: &str = "</s11:root>";

fn fragment(xml: &str) -> String {
    format!("{CONTENT_FRAGMENT_PREFIX}{xml}{FRAGMENT_SUFFIX}")
}

/// Parses one captured `w:sdtPr` element the way the parser reads it in place.
pub fn parse_sdt_properties_xml(xml: &str) -> Result<SdtProperties, ParseError> {
    let source = fragment(xml);
    let limits = ParseLimits::default();
    let document = parse_xml_strict(
        source.as_bytes(),
        "sdt-properties.xml",
        &mut ParseBudget::new(&limits),
    )?;
    let element = document
        .root()
        .and_then(|root| root.child_elements().next())
        .filter(|element| element.local_name() == "sdtPr")
        .ok_or_else(|| {
            ParseError::Canonical("captured content-control properties are not w:sdtPr".to_owned())
        })?;
    Ok(parse_sdt_properties(Some(element), None, None))
}

/// Removes every WordprocessingML `showingPlcHdr` child of a captured `w:sdtPr`, leaving all
/// other bytes as they were. A child whose prefix the fragment leaves unbound counts as
/// WordprocessingML when it shares the prefix of the `sdtPr` it was captured under. `None` when
/// the properties show no placeholder.
pub fn clear_showing_placeholder_xml(xml: &str) -> Result<Option<String>, ParseError> {
    let source = fragment(xml);
    let offset = CONTENT_FRAGMENT_PREFIX.len();
    let mut reader = NsReader::from_str(&source);
    let malformed = |error: quick_xml::Error| ParseError::Canonical(error.to_string());
    let mut depth = 0usize;
    let mut open: Option<usize> = None;
    let mut root: Option<Vec<u8>> = None;
    let mut cuts: Vec<(usize, usize)> = Vec::new();
    loop {
        let before = reader.buffer_position() as usize;
        let (namespace, event) = reader.read_resolved_event().map_err(malformed)?;
        let in_w = match &namespace {
            ResolveResult::Bound(bound) => bound.as_ref() == W_NAMESPACE,
            ResolveResult::Unknown(prefix) => root.as_deref() == Some(prefix.as_slice()),
            ResolveResult::Unbound => false,
        };
        let unbound = match namespace {
            ResolveResult::Unknown(prefix) => Some(prefix),
            _ => None,
        };
        let placeholder =
            |depth: usize, local: &[u8]| in_w && depth == 3 && local == b"showingPlcHdr";
        match event {
            Event::Start(start) => {
                depth += 1;
                if depth == 2 {
                    root = unbound;
                } else if open.is_none() && placeholder(depth, start.local_name().as_ref()) {
                    open = Some(before);
                }
            }
            Event::Empty(empty) => {
                if open.is_none() && placeholder(depth + 1, empty.local_name().as_ref()) {
                    cuts.push((before, reader.buffer_position() as usize));
                }
            }
            Event::End(_) => {
                if depth == 3
                    && let Some(start) = open.take()
                {
                    cuts.push((start, reader.buffer_position() as usize));
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if cuts.is_empty() {
        return Ok(None);
    }
    let mut patched = String::with_capacity(xml.len());
    let mut cursor = offset;
    for (start, end) in cuts {
        patched.push_str(&source[cursor..start]);
        cursor = end;
    }
    patched.push_str(&source[cursor..source.len() - FRAGMENT_SUFFIX.len()]);
    Ok(Some(patched))
}

/// The one `w14:checked` of a captured `w:sdtPr`'s `w14:checkbox`, in the wrapped fragment.
struct CheckedElement {
    start: usize,
    end: usize,
    /// The state the element carries: checked unless its `w14:val` reads as off.
    checked: bool,
    /// The element's start tag with its `w14:val` set, when a new state was asked for.
    tag: String,
}

/// Whether a captured `w:sdtPr` whose `w14:checkbox` holds one `w14:checked` is checked, with
/// the namespaces resolved as the source binds them. Fails unless the properties hold exactly one
/// such element.
pub fn checkbox_checked_xml(xml: &str) -> Result<bool, ParseError> {
    Ok(checked_element(&fragment(xml), None)?.checked)
}

/// Sets the state of a captured `w:sdtPr` whose `w14:checkbox` holds one `w14:checked`: rewrites
/// that element's `w14:val` to `1` or `0` (adding it when absent) and leaves every other byte as
/// it was. Fails unless the properties hold exactly one such element.
pub fn set_checkbox_checked_xml(xml: &str, checked: bool) -> Result<String, ParseError> {
    let source = fragment(xml);
    let element = checked_element(&source, Some(checked))?;
    Ok(format!(
        "{}{}{}",
        &source[CONTENT_FRAGMENT_PREFIX.len()..element.start],
        element.tag,
        &source[element.end..source.len() - FRAGMENT_SUFFIX.len()]
    ))
}

/// Finds the `w14:checked` of `source`, a wrapped `w:sdtPr`; `write` asks for its start tag with
/// that state. `open` tracks the w14 local names of the open elements, `None` for any other.
fn checked_element(source: &str, write: Option<bool>) -> Result<CheckedElement, ParseError> {
    let mut reader = NsReader::from_str(source);
    let malformed = |error: quick_xml::Error| ParseError::Canonical(error.to_string());
    let w14 = |namespace: &ResolveResult| matches!(namespace, ResolveResult::Bound(bound) if bound.as_ref() == W14_NAMESPACE);
    let mut open: Vec<Option<Vec<u8>>> = Vec::new();
    let mut found: Option<CheckedElement> = None;
    loop {
        let before = reader.buffer_position() as usize;
        let (namespace, event) = reader.read_resolved_event().map_err(malformed)?;
        let in_w14 = w14(&namespace);
        let (start, empty) = match &event {
            Event::Start(start) => (start, false),
            Event::Empty(start) => (start, true),
            Event::End(_) => {
                open.pop();
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let local = start.local_name().as_ref().to_vec();
        let checked_element = in_w14
            && local == b"checked"
            && open.len() == 3
            && open.last() == Some(&Some(b"checkbox".to_vec()));
        if checked_element {
            if found.is_some() {
                return Err(ParseError::Canonical(
                    "the checkbox holds more than one w14:checked".to_owned(),
                ));
            }
            let name = String::from_utf8_lossy(start.name().as_ref()).into_owned();
            let prefix = name.rsplit_once(':').map(|(prefix, _)| prefix);
            let state = |checked: bool| if checked { "1" } else { "0" };
            let mut tag = format!("<{name}");
            let mut carried = None;
            let mut seen: Vec<String> = Vec::new();
            for attribute in start.attributes().with_checks(false) {
                let attribute =
                    attribute.map_err(|error| ParseError::Canonical(error.to_string()))?;
                let (attribute_namespace, attribute_local) =
                    reader.resolver().resolve_attribute(attribute.key);
                let key = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
                if seen.contains(&key) {
                    return Err(ParseError::Canonical(format!(
                        "w14:checked repeats attribute {key}"
                    )));
                }
                seen.push(key.clone());
                let mut value = String::from_utf8_lossy(attribute.value.as_ref());
                if attribute_local.as_ref() == b"val" && key != "xmlns:val" {
                    if !w14(&attribute_namespace) {
                        return Err(ParseError::Canonical(
                            "w14:checked holds a val outside the w14 namespace".to_owned(),
                        ));
                    }
                    if carried.is_some() {
                        return Err(ParseError::Canonical(
                            "w14:checked holds more than one w14:val".to_owned(),
                        ));
                    }
                    let decoded = quick_xml::escape::unescape(&value)
                        .map_err(|error| ParseError::Canonical(error.to_string()))?;
                    carried = Some(crate::xml::parse_on_off(&decoded) == Some(true));
                    if let Some(checked) = write {
                        value = std::borrow::Cow::Borrowed(state(checked));
                    }
                }
                if write.is_some() {
                    let quote = if value.contains('"') { '\'' } else { '"' };
                    tag.push_str(&format!(" {key}={quote}{value}{quote}"));
                }
            }
            if let (None, Some(checked)) = (carried, write) {
                let prefix = prefix.ok_or_else(|| {
                    ParseError::Canonical("w14:checked carries no namespace prefix".to_owned())
                })?;
                tag.push_str(&format!(" {prefix}:val=\"{}\"", state(checked)));
            }
            tag.push_str(if empty { "/>" } else { ">" });
            found = Some(CheckedElement {
                start: before,
                end: reader.buffer_position() as usize,
                checked: carried.unwrap_or(true),
                tag,
            });
        }
        if !empty {
            open.push(in_w14.then_some(local));
        }
    }
    found.ok_or_else(|| {
        ParseError::Canonical("the properties hold no w14:checkbox state".to_owned())
    })
}

/// The fonts a checkbox's character takes from its state, each with the theme font it replaces.
pub(crate) const FONT_SLOTS: [(&str, &str); 3] = [
    ("ascii", "asciiTheme"),
    ("hAnsi", "hAnsiTheme"),
    ("eastAsia", "eastAsiaTheme"),
];

/// Whether an inline control's payload is a checkbox.
#[doc(hidden)]
pub fn is_checkbox(payload: &Attrs) -> bool {
    payload.get("sdtType").and_then(Value::as_str) == Some("checkbox")
}

/// The one character a checkbox shows.
#[doc(hidden)]
pub fn checkbox_glyph(payload: &Attrs) -> Option<char> {
    let [run] = payload.get("content")?.as_array()?.as_slice() else {
        return None;
    };
    let mut text = run.get("text")?.as_str()?.chars();
    let glyph = text.next()?;
    (run["kind"] == "text" && text.next().is_none()).then_some(glyph)
}

/// The font a checkbox's state names for its character.
pub(crate) fn checkbox_font(payload: &Attrs) -> Option<String> {
    let properties: Value = serde_json::from_str(payload.get("propertiesJson")?.as_str()?).ok()?;
    let state = if payload.get("checked")?.as_bool()? {
        "checkedState"
    } else {
        "uncheckedState"
    };
    let font = properties.get(state)?.get("font")?.as_str()?;
    (!font.is_empty()).then(|| font.to_owned())
}

/// The payload of a checkbox once it is ticked or cleared, as a `setCheckbox` step writes it:
/// its `w14:checked`, and the character and the font of its one run. `None` for a box whose
/// content is locked or whose payload does not say how it would look.
#[doc(hidden)]
pub fn set_checkbox(payload: &Attrs, checked: bool) -> Option<Attrs> {
    let raw = payload.get("rawPropertiesXml")?.as_str()?;
    if !is_checkbox(payload)
        || payload.get("showingPlaceholder") == Some(&Value::Bool(true))
        || matches!(
            payload.get("lock").and_then(Value::as_str),
            Some("contentLocked" | "sdtContentLocked")
        )
        || payload.get("checked")?.as_bool()? != checkbox_checked_xml(raw).ok()?
    {
        return None;
    }
    checkbox_glyph(payload)?;
    let raw = Value::String(set_checkbox_checked_xml(raw, checked).ok()?);
    let mut properties: Value =
        serde_json::from_str(payload.get("propertiesJson")?.as_str()?).ok()?;
    let part = |state: bool, key: &str| {
        let state = if state {
            "checkedState"
        } else {
            "uncheckedState"
        };
        let value = properties.get(state)?.get(key)?.as_str()?;
        Some(value.to_owned())
    };
    let code =
        part(checked, "value").unwrap_or_else(|| (if checked { "2612" } else { "2610" }).into());
    let glyph = u32::from_str_radix(&code, 16)
        .ok()
        .and_then(char::from_u32)
        .filter(|glyph| !glyph.is_control() && !matches!(glyph, '\u{ad}' | '\u{2011}'))?;
    let font = part(checked, "font").filter(|font| !font.is_empty());
    if font.is_none() && part(!checked, "font").is_some_and(|font| !font.is_empty()) {
        return None;
    }
    let state = properties.as_object_mut()?;
    state.insert("checked".to_owned(), Value::Bool(checked));
    if let Some(Value::Object(state)) = state.get_mut("controlState") {
        state.insert("checked".to_owned(), Value::Bool(checked));
    }
    state.insert("rawPropertiesXml".to_owned(), raw.clone());
    let mut next = payload.clone();
    next.insert("checked".to_owned(), Value::Bool(checked));
    next.insert("rawPropertiesXml".to_owned(), raw);
    next.insert(
        "propertiesJson".to_owned(),
        Value::String(serde_json::to_string(&properties).ok()?),
    );
    let run = next.get_mut("content")?.get_mut(0)?.as_object_mut()?;
    run.insert("text".to_owned(), Value::String(glyph.to_string()));
    if let Some(font) = font {
        let font = Value::String(font);
        let attrs = run
            .entry("attrs")
            .or_insert_with(|| Value::Object(Default::default()));
        let mut family = match attrs.get("fontFamily") {
            Some(Value::Object(family)) => family.clone(),
            _ => Default::default(),
        };
        for (slot, theme) in FONT_SLOTS {
            family.insert(slot.to_owned(), font.clone());
            if family.get(theme).is_some_and(|theme| !theme.is_null()) {
                family.remove(theme);
            }
        }
        attrs
            .as_object_mut()?
            .insert("fontFamily".to_owned(), Value::Object(family));
    }
    Some(next)
}

/// The payload of a checkbox once it shows `glyph`: as it is, or in the one state that shows it.
#[doc(hidden)]
pub fn checkbox_showing(payload: &Attrs, glyph: char) -> Option<Attrs> {
    if checkbox_glyph(payload)? == glyph {
        return Some(payload.clone());
    }
    let mut states = [true, false]
        .into_iter()
        .filter_map(|checked| set_checkbox(payload, checked))
        .filter(|next| checkbox_glyph(next) == Some(glyph));
    let next = states.next()?;
    states.next().is_none().then_some(next)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn multi_line_reads_the_attribute_and_defaults_to_false() {
        let single =
            parse_sdt_properties_xml("<w:sdtPr><w:tag w:val=\"a\"/><w:text/></w:sdtPr>").unwrap();
        assert_eq!(single.sdt_type, "plainText");
        assert_eq!(single.multi_line, Some(false));
        let multi =
            parse_sdt_properties_xml("<w:sdtPr><w:text w:multiLine=\"true\"/></w:sdtPr>").unwrap();
        assert_eq!(multi.multi_line, Some(true));
        let rich = parse_sdt_properties_xml("<w:sdtPr><w:richText/></w:sdtPr>").unwrap();
        assert_eq!(rich.multi_line, None);
    }

    #[test]
    fn placeholder_flags_are_cut_out_of_untouched_bytes() {
        let raw = "<w:sdtPr><w:alias w:val=\"A &amp; B\"/><w:showingPlcHdr/><w:tag  w:val=\"t\"/><w:showingPlcHdr w:val=\"1\"></w:showingPlcHdr><w15:appearance w15:val=\"hidden\"/></w:sdtPr>";
        assert_eq!(
            clear_showing_placeholder_xml(raw).unwrap().as_deref(),
            Some(
                "<w:sdtPr><w:alias w:val=\"A &amp; B\"/><w:tag  w:val=\"t\"/><w15:appearance w15:val=\"hidden\"/></w:sdtPr>"
            )
        );
        assert_eq!(
            clear_showing_placeholder_xml("<w:sdtPr><w:tag w:val=\"t\"/></w:sdtPr>").unwrap(),
            None
        );
    }

    #[test]
    fn placeholder_matching_is_namespace_aware() {
        let foreign = "<w:sdtPr><x:showingPlcHdr xmlns:x=\"urn:other\"/></w:sdtPr>";
        assert_eq!(clear_showing_placeholder_xml(foreign).unwrap(), None);
        let aliased = "<q:sdtPr xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><q:showingPlcHdr/><q:tag q:val=\"t\"/></q:sdtPr>";
        assert_eq!(
            clear_showing_placeholder_xml(aliased).unwrap().as_deref(),
            Some(
                "<q:sdtPr xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><q:tag q:val=\"t\"/></q:sdtPr>"
            )
        );
        let nested = "<w:sdtPr><w:placeholder><w:showingPlcHdr/></w:placeholder></w:sdtPr>";
        assert_eq!(clear_showing_placeholder_xml(nested).unwrap(), None);
        let captured =
            "<x:sdtPr><x:tag x:val=\"t\"/><x:showingPlcHdr/><y:showingPlcHdr/></x:sdtPr>";
        assert_eq!(
            clear_showing_placeholder_xml(captured).unwrap().as_deref(),
            Some("<x:sdtPr><x:tag x:val=\"t\"/><y:showingPlcHdr/></x:sdtPr>")
        );
    }

    #[test]
    fn checkbox_state_rewrites_only_the_checked_element() {
        let raw = concat!(
            "<w:sdtPr><w:id w:val=\"11\"/><w14:checkbox><w14:checked w14:val=\"0\"/>",
            "<w14:checkedState w14:val=\"2612\" w14:font=\"MS Gothic\"/></w14:checkbox></w:sdtPr>"
        );
        assert_eq!(
            set_checkbox_checked_xml(raw, true).unwrap(),
            raw.replace("w14:val=\"0\"", "w14:val=\"1\"")
        );
        let bare = "<w:sdtPr><w14:checkbox><w14:checked/></w14:checkbox></w:sdtPr>";
        assert_eq!(
            set_checkbox_checked_xml(bare, false).unwrap(),
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\"/></w14:checkbox></w:sdtPr>"
        );
        let aliased = "<w:sdtPr><x:checkbox xmlns:x=\"http://schemas.microsoft.com/office/word/2010/wordml\"><x:checked x:val=\"true\"/></x:checkbox></w:sdtPr>";
        assert_eq!(
            set_checkbox_checked_xml(aliased, false).unwrap(),
            aliased.replace("x:val=\"true\"", "x:val=\"0\"")
        );
        for (properties, checked) in [
            (raw, false),
            (bare, true),
            (aliased, true),
            (
                "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"off\"/></w14:checkbox></w:sdtPr>",
                false,
            ),
        ] {
            assert_eq!(
                checkbox_checked_xml(properties).unwrap(),
                checked,
                "{properties}"
            );
        }
        for refused in [
            "<w:sdtPr><w:text/></w:sdtPr>",
            "<w:sdtPr><w14:checked w14:val=\"0\"/></w:sdtPr>",
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\"/><w14:checked w14:val=\"1\"/></w14:checkbox></w:sdtPr>",
        ] {
            assert!(
                set_checkbox_checked_xml(refused, true).is_err(),
                "{refused}"
            );
        }
    }

    #[test]
    fn checkbox_state_decodes_references_and_refuses_ambiguous_values() {
        let referenced = "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"&#49;\" data-note=\"a &amp; &#66;\"/></w14:checkbox></w:sdtPr>";
        assert!(checkbox_checked_xml(referenced).unwrap());
        assert_eq!(
            set_checkbox_checked_xml(referenced, false).unwrap(),
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\" data-note=\"a &amp; &#66;\"/></w14:checkbox></w:sdtPr>"
        );
        for refused in [
            "<w:sdtPr xmlns:x=\"http://schemas.microsoft.com/office/word/2010/wordml\"><w14:checkbox><w14:checked w14:val=\"0\" x:val=\"1\"/></w14:checkbox></w:sdtPr>",
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\" w14:val=\"1\"/></w14:checkbox></w:sdtPr>",
            "<w:sdtPr><w14:checkbox><w14:checked val=\"0\"/></w14:checkbox></w:sdtPr>",
            "<w:sdtPr><w14:checkbox><w14:checked w:val=\"0\"/></w14:checkbox></w:sdtPr>",
        ] {
            assert!(checkbox_checked_xml(refused).is_err(), "{refused}");
            assert!(
                set_checkbox_checked_xml(refused, true).is_err(),
                "{refused}"
            );
        }
    }

    #[test]
    fn checkbox_state_refuses_unbound_and_second_val_attributes() {
        for refused in [
            "<w:sdtPr><w14:checkbox><w14:checked x:val=\"1\"/></w14:checkbox></w:sdtPr>",
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\" w:val=\"1\"/></w14:checkbox></w:sdtPr>",
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\" val=\"1\"/></w14:checkbox></w:sdtPr>",
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\" x:val=\"1\"/></w14:checkbox></w:sdtPr>",
        ] {
            assert!(checkbox_checked_xml(refused).is_err(), "{refused}");
            assert!(
                set_checkbox_checked_xml(refused, true).is_err(),
                "{refused}"
            );
        }
        let bare = "<w:sdtPr><w14:checkbox><w14:checked/></w14:checkbox></w:sdtPr>";
        assert!(checkbox_checked_xml(bare).unwrap());
        assert_eq!(
            set_checkbox_checked_xml(bare, false).unwrap(),
            "<w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\"/></w14:checkbox></w:sdtPr>"
        );
    }

    #[test]
    fn synthesized_plain_text_keeps_multi_line() {
        let mut properties = parse_sdt_properties_xml(
            "<w:sdtPr><w:tag w:val=\"a\"/><w:text w:multiLine=\"1\"/></w:sdtPr>",
        )
        .unwrap();
        properties.raw_properties_xml = None;
        let synthesized = crate::serializer::paragraph::synthesize_sdt_properties(&properties);
        assert!(
            synthesized.contains("<w:text w:multiLine=\"1\"/>"),
            "{synthesized}"
        );
        assert_eq!(
            parse_sdt_properties_xml(&synthesized).unwrap().multi_line,
            Some(true)
        );
    }
}
