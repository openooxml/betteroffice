//! XML writer with stable escaping and ordering.

use crate::xml::is_legal_xml_character;

/// Escapes XML in ampersand-first replacement order.
pub fn escape_xml(value: &str) -> String {
    let mut escaped = String::with_capacity(value.len());
    write_escaped(value, &mut escaped);
    escaped
}

pub(super) fn needs_preserve(value: &str) -> bool {
    let mut previous = None;
    for ch in value.chars().filter(|&ch| is_legal_xml_character(ch)) {
        if ch == ' ' && matches!(previous, None | Some(' ')) {
            return true;
        }
        previous = Some(ch);
    }
    previous == Some(' ')
}

/// Rounds ties toward positive infinity and maps invalid values to zero.
pub fn int_attr(value: Option<f64>) -> String {
    let Some(value) = value.filter(|value| value.is_finite()) else {
        return "0".to_owned();
    };
    let rounded = (value + 0.5).floor();
    if rounded == 0.0 {
        return "0".to_owned();
    }
    js_number(rounded)
}

/// ECMAScript-compatible shortest-round-trip number formatting.
pub fn js_number(value: f64) -> String {
    if value == 0.0 {
        return "0".to_owned();
    }
    let mut buffer = ryu_js::Buffer::new();
    buffer.format(value).to_owned()
}

/// An ordering-preserving XML writer.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct XmlWriter {
    output: String,
    open_start_tag: bool,
    elements: Vec<&'static str>,
}

impl XmlWriter {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn with_capacity(capacity: usize) -> Self {
        Self {
            output: String::with_capacity(capacity),
            ..Self::default()
        }
    }

    /// Appends the canonical XML declaration.
    pub fn declaration(&mut self) -> &mut Self {
        self.close_start_tag();
        self.output
            .push_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        self
    }

    /// Begin an element. Attributes may be appended until content starts.
    pub fn start_element(&mut self, name: &'static str) -> &mut Self {
        self.close_start_tag();
        self.output.push('<');
        self.output.push_str(name);
        self.elements.push(name);
        self.open_start_tag = true;
        self
    }

    /// Append an escaped attribute to the current start tag.
    pub fn attribute(&mut self, name: &'static str, value: &str) -> &mut Self {
        assert!(
            self.open_start_tag,
            "XML attributes must immediately follow start_element"
        );
        self.output.push(' ');
        self.output.push_str(name);
        self.output.push_str("=\"");
        write_escaped(value, &mut self.output);
        self.output.push('"');
        self
    }

    /// `attribute` for names that only exist at runtime (replayed markup);
    /// the caller vouches the name is a single XML name.
    pub fn dynamic_attribute(&mut self, name: &str, value: &str) -> &mut Self {
        assert!(
            self.open_start_tag,
            "XML attributes must immediately follow start_element"
        );
        self.output.push(' ');
        self.output.push_str(name);
        self.output.push_str("=\"");
        write_escaped(value, &mut self.output);
        self.output.push('"');
        self
    }

    /// Append escaped character data.
    pub fn text(&mut self, value: &str) -> &mut Self {
        self.close_start_tag();
        write_escaped(value, &mut self.output);
        self
    }

    /// Append XML produced by another `XmlWriter` in this serializer crate.
    /// Attacker-derived raw XML must go through `serializer::raw` instead.
    pub(crate) fn append_serialized(&mut self, xml: &str) -> &mut Self {
        self.close_start_tag();
        self.output.push_str(xml);
        self
    }

    /// Close the current element, using `/>` when it has no content.
    pub fn end_element(&mut self) -> &mut Self {
        let name = self
            .elements
            .pop()
            .expect("end_element requires a matching start_element");
        if self.open_start_tag {
            self.output.push_str("/>");
            self.open_start_tag = false;
        } else {
            self.output.push_str("</");
            self.output.push_str(name);
            self.output.push('>');
        }
        self
    }

    /// Closes an attribute-less empty element as `<name />`.
    pub(crate) fn end_empty_element_with_space(&mut self) -> &mut Self {
        let _name = self
            .elements
            .pop()
            .expect("end_empty_element_with_space requires a matching start_element");
        assert!(
            self.open_start_tag,
            "end_empty_element_with_space requires an empty element"
        );
        self.output.push_str(" />");
        self.open_start_tag = false;
        self
    }

    /// Complete the document or fragment and return its exact bytes.
    pub fn finish(mut self) -> String {
        self.close_start_tag();
        assert!(
            self.elements.is_empty(),
            "finish requires every XML element to be closed"
        );
        self.output
    }

    fn close_start_tag(&mut self) {
        if self.open_start_tag {
            self.output.push('>');
            self.open_start_tag = false;
        }
    }
}

fn write_escaped(value: &str, output: &mut String) {
    for character in value.chars() {
        match character {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            '"' => output.push_str("&quot;"),
            '\'' => output.push_str("&apos;"),
            _ if is_legal_xml_character(character) => output.push(character),
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn preserve_uses_the_spaces_remaining_after_xml_filtering() {
        for value in ["\u{1} abc", "abc \u{ffff}", "a \u{c} b"] {
            assert!(needs_preserve(value));
        }
        assert!(!needs_preserve("\u{1}a b\u{ffff}"));
        assert!(!needs_preserve("\u{1}"));
    }

    #[test]
    fn text_and_attributes_omit_only_forbidden_xml_characters() {
        let value = "a\0\u{1}\u{8}\u{b}\u{c}\u{e}\u{1f}\u{fffe}\u{ffff}&\t\n\r\u{85}😀";
        let escaped = "a&amp;\t\n\r\u{85}😀";
        assert_eq!(escape_xml(value), escaped);
        let mut writer = XmlWriter::new();
        writer
            .start_element("p")
            .attribute("v", value)
            .text(value)
            .end_element();
        assert_eq!(
            writer.finish(),
            format!(r#"<p v="{escaped}">{escaped}</p>"#)
        );
    }

    #[test]
    fn escape_xml_applies_ampersand_first_replacement_order() {
        assert_eq!(
            escape_xml("<&>\"' &amp;"),
            "&lt;&amp;&gt;&quot;&apos; &amp;amp;"
        );
    }

    #[test]
    fn writer_escapes_every_model_data_position_and_preserves_order() {
        let mut writer = XmlWriter::new();
        writer
            .start_element("w:root")
            .attribute("second", "<&\"'")
            .attribute("first", "safe")
            .start_element("w:text")
            .text("<&>\"'")
            .end_element()
            .start_element("w:empty")
            .end_element()
            .end_element();
        assert_eq!(
            writer.finish(),
            "<w:root second=\"&lt;&amp;&quot;&apos;\" first=\"safe\"><w:text>&lt;&amp;&gt;&quot;&apos;</w:text><w:empty/></w:root>"
        );
    }

    #[test]
    fn declaration_uses_pinned_bytes() {
        let mut writer = XmlWriter::new();
        writer.declaration().start_element("w:root").end_element();
        assert_eq!(
            writer.finish(),
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:root/>"
        );
    }

    #[test]
    fn integer_attributes_round_ties_toward_positive_infinity() {
        assert_eq!(int_attr(None), "0");
        assert_eq!(int_attr(Some(f64::NAN)), "0");
        assert_eq!(int_attr(Some(f64::INFINITY)), "0");
        assert_eq!(int_attr(Some(1_008.000_000_000_000_1)), "1008");
        assert_eq!(int_attr(Some(1.5)), "2");
        assert_eq!(int_attr(Some(-1.5)), "-1");
        assert_eq!(int_attr(Some(-0.5)), "0");
    }

    #[test]
    #[should_panic(expected = "XML attributes must immediately follow start_element")]
    fn attributes_cannot_be_injected_after_content() {
        let mut writer = XmlWriter::new();
        writer.start_element("w:p").text("content");
        writer.attribute("unsafe", "value");
    }
}
