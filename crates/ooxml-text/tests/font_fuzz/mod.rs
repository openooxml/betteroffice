//! Input decoding and oracle of the `font-shape` fuzz target.

use ooxml_text::shape::shape_with_properties;
use ooxml_text::{FontStore, ShapeDirection, ShapeFeature, echo_glyph_set};

const TEXTS: [&str; 8] = [
    "AV office fi 0123",
    "\u{5e9}\u{5c1}\u{5b8}\u{5dc}\u{5d5}\u{5dd} 12",
    "\u{627}\u{644}\u{639}\u{64e}\u{631}\u{628} \u{644}\u{627}",
    "\u{915}\u{94d}\u{937}\u{947}\u{924}\u{94d}\u{930}",
    "\u{e19}\u{e49}\u{e33}\u{e1c}\u{e36}",
    "\u{1112}\u{1161}\u{11ab} \u{ae00}",
    "\u{6f22}\u{5b57}\u{304b}\u{3002}",
    "a\u{301}o\u{308}\u{323} \u{1f469}\u{200d}\u{1f4bb}",
];
const FEATURES: [ShapeFeature; 4] = [
    ShapeFeature {
        tag: *b"kern",
        value: 0,
    },
    ShapeFeature {
        tag: *b"kern",
        value: 1,
    },
    ShapeFeature {
        tag: *b"liga",
        value: 0,
    },
    ShapeFeature {
        tag: *b"smcp",
        value: 1,
    },
];

/// The first byte picks the text, the direction and the feature; the rest is a font.
/// Returns whether the font registers.
pub fn run(data: &[u8]) -> bool {
    let Some((&mode, bytes)) = data.split_first() else {
        return false;
    };
    let mut store = FontStore::new();
    let Ok(font) = store.register(bytes.to_vec()) else {
        return false;
    };
    let text = TEXTS[usize::from(mode & 7)];
    let direction = [
        ShapeDirection::Auto,
        ShapeDirection::Ltr,
        ShapeDirection::Rtl,
    ][usize::from(mode >> 5) % 3];
    let feature = FEATURES[usize::from(mode >> 3 & 3)];
    if let Ok(glyphs) = shape_with_properties(&store, font, text, 16.0, &[feature], direction, None)
    {
        for glyph in glyphs {
            assert!(text.is_char_boundary(glyph.cluster as usize));
            if let Ok(id) = u16::try_from(glyph.glyph_id) {
                let _ = store.outline_glyph(font, id);
            }
        }
    }
    let alphabet: Vec<char> = (' '..='~').collect();
    let _ = echo_glyph_set(&store, font, 16.0, feature == FEATURES[1], &alphabet);
    true
}
