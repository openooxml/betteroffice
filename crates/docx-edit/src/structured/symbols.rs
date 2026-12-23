use ooxml_text::{SymbolFont, font_slot_characters};
use yrs::Any;

use super::{Inline, InlineKind};
use crate::format::run_font_slot_flags;
use crate::read_types::payload_str;

#[derive(Clone, Copy)]
pub(super) struct Symbols {
    faces: [Option<SymbolFont>; 4],
    complex_script: bool,
    hint: bool,
}

impl Symbols {
    pub(super) fn from_attrs<'a>(attr: impl Fn(&str) -> Option<&'a Any>) -> Option<Self> {
        let family = attr("fontFamily")?;
        let faces = match family {
            Any::String(name) => [Some(SymbolFont::named(name)?); 4],
            Any::Map(fonts) => {
                let mut names = fonts.values().filter_map(|name| payload_str(Some(name)));
                if !names.any(|name| SymbolFont::named(name).is_some()) {
                    return None;
                }
                let slot = |key: &str, theme: &str| match payload_str(fonts.get(theme)) {
                    Some(_) => None,
                    None => payload_str(fonts.get(key)).and_then(SymbolFont::named),
                };
                [
                    slot("ascii", "asciiTheme"),
                    slot("hAnsi", "hAnsiTheme"),
                    slot("eastAsia", "eastAsiaTheme"),
                    slot("cs", "csTheme"),
                ]
            }
            _ => return None,
        };
        if faces.iter().all(Option::is_none) {
            return None;
        }
        let (complex_script, hint) = run_font_slot_flags(attr("complexScript"), Some(family));
        Some(Self {
            faces,
            complex_script: complex_script || run_font_slot_flags(attr("rtl"), None).0,
            hint,
        })
    }

    pub(super) fn display_text(self, text: &str) -> Option<String> {
        let shown = if self.faces.iter().all(|face| *face == self.faces[0]) {
            self.faces[0]?.export_text(text)?.text
        } else {
            let mut shown = String::with_capacity(text.len());
            for (ch, slot) in font_slot_characters(text, self.complex_script, self.hint) {
                if let Some(face) = self.faces[slot]
                    && let Some(symbol) = face.export_text(ch.encode_utf8(&mut [0; 4]))
                {
                    shown.push_str(&symbol.text);
                } else {
                    shown.push(ch);
                }
            }
            shown
        };
        (shown != text).then_some(shown)
    }
}

impl Inline {
    /// Joins equally attributed text and returns the extra display bytes the join creates.
    pub(super) fn join_text(&mut self, next: &Self) -> Option<usize> {
        let InlineKind::Text { text, display_text } = &mut self.content else {
            return None;
        };
        let InlineKind::Text {
            text: right,
            display_text: right_display,
        } = &next.content
        else {
            return None;
        };
        if self.marks != next.marks || self.link != next.link || self.revisions != next.revisions {
            return None;
        }
        let extra = match (display_text.as_ref(), right_display) {
            (None, Some(_)) => text.len(),
            (Some(_), None) => right.len(),
            _ => 0,
        };
        if display_text.is_some() || right_display.is_some() {
            display_text
                .get_or_insert_with(|| text.clone())
                .push_str(right_display.as_deref().unwrap_or(right));
        }
        text.push_str(right);
        Some(extra)
    }
}
