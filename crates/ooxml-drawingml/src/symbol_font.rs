//! Legacy symbol faces — Symbol, Wingdings, Wingdings 2, Wingdings 3 and
//! Webdings — address glyphs by font position through a `(3, 0)` private-use cmap at
//! `U+F020..=U+F0FF`, or by the raw byte. The character a file stores for one
//! of them is a slot number, not the character to draw, so a host without the
//! face draws a Latin letter or a tofu box.
//!
//! These tables name the nearest Unicode character our bundled faces cover, so
//! a bullet drawn through a symbol face still reads as the shape it is. Each
//! slot's shape comes from the face's own glyph name (`square2`, `trianglert`)
//! and its size from the ink width of that glyph, matched against the ink width
//! of the candidates in Liberation Sans at the same em.
//!
//! Symbol uses the Adobe Symbol Encoding to Unicode table published by the
//! Unicode Consortium (`adobe-symbol.txt`, kept verbatim with its notice).
//! Its Corporate Use targets (bracket pieces, serif and sans-serif ©®™) are
//! private-use characters no face covers, so those slots count as unmapped.
//!
//! Exports use the full Wingdings and Webdings mappings of WG2 N4384, section
//! 7, kept in `wingdings-webdings.txt`, with [`common_character`] on top.

use std::sync::OnceLock;

/// A symbol face that addresses glyphs by font position.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum SymbolFont {
    Symbol,
    Wingdings,
    Wingdings2,
    Wingdings3,
    Webdings,
}

/// Stands in for a slot with no covered equivalent: still a bullet, where the
/// face's own character would be an unrelated letter or a missing glyph.
const UNKNOWN_SLOT: char = '\u{2022}';

impl SymbolFont {
    pub fn named(typeface: &str) -> Option<Self> {
        let typeface = typeface.trim();
        [
            ("symbol", Self::Symbol),
            ("wingdings", Self::Wingdings),
            ("wingdings 2", Self::Wingdings2),
            ("wingdings 3", Self::Wingdings3),
            ("webdings", Self::Webdings),
        ]
        .into_iter()
        .find_map(|(name, font)| typeface.eq_ignore_ascii_case(name).then_some(font))
    }

    fn slots(self) -> &'static [(u8, char)] {
        match self {
            Self::Symbol => adobe_symbol(),
            Self::Wingdings => &WINGDINGS,
            Self::Wingdings2 => &WINGDINGS_2,
            Self::Wingdings3 => &WINGDINGS_3,
            Self::Webdings => &WEBDINGS,
        }
    }

    /// The character to draw in place of `character`, or `None` when it is not
    /// a font position at all and so already means itself.
    pub fn substitute(self, character: char) -> Option<char> {
        symbol_slot(character)?;
        Some(self.shape(character).unwrap_or(UNKNOWN_SLOT))
    }

    /// The covered character for the slot `character` addresses, or `None`
    /// when it is not a slot this face's table names.
    pub fn shape(self, character: char) -> Option<char> {
        let slot = symbol_slot(character)?;
        self.slots()
            .iter()
            .find(|(position, _)| *position == slot)
            .map(|(_, replacement)| *replacement)
    }

    /// Run text as this face draws it: every slot the table names replaced by
    /// its covered character. A slot the table does not name stays as stored,
    /// so distinct symbols never collapse into one stand-in, and is counted.
    /// `None` when `text` addresses no slot. Every replacement is one BMP code
    /// unit, like the slot it replaces, so UTF-16 offsets into `text` hold.
    pub fn display_text(self, text: &str) -> Option<SymbolText> {
        if !text
            .chars()
            .any(|character| symbol_slot(character).is_some())
        {
            return None;
        }
        let mut unmapped = 0;
        let text = text
            .chars()
            .map(|character| match symbol_slot(character) {
                None => character,
                Some(_) => self.shape(character).unwrap_or_else(|| {
                    unmapped += 1;
                    character
                }),
            })
            .collect();
        Some(SymbolText { text, unmapped })
    }

    /// Run text for a reader without this face: every slot as its published
    /// character, or the common one of the same meaning. The UTF-16 length may
    /// change; a slot without a character stays as stored and is counted.
    #[doc(hidden)]
    pub fn export_text(self, text: &str) -> Option<SymbolText> {
        let export_slot = |character| match character {
            '\u{a0}' | '\u{ad}' => None,
            '\u{f020}' => Some(0x20),
            _ => symbol_slot(character),
        };
        if !text
            .chars()
            .any(|character| export_slot(character).is_some())
        {
            return None;
        }
        let mut unmapped = 0;
        let text = text
            .chars()
            .map(|character| {
                let Some(slot) = export_slot(character) else {
                    return character;
                };
                match (self, usize::from(slot)) {
                    (_, 0x20) => Some(' '),
                    (Self::Symbol, 0x6D) => Some('\u{3bc}'),
                    (Self::Symbol, 0xD2 | 0xE2) => Some('®'),
                    (Self::Symbol, 0xD3 | 0xE3) => Some('©'),
                    (Self::Symbol, 0xD4 | 0xE4) => Some('™'),
                    (Self::Symbol, _) => self.shape(character),
                    (Self::Webdings, index) => wingdings_webdings()[0][index],
                    (Self::Wingdings, index) => wingdings_webdings()[1][index],
                    (Self::Wingdings2, index) => wingdings_webdings()[2][index],
                    (Self::Wingdings3, index) => wingdings_webdings()[3][index],
                }
                .unwrap_or_else(|| {
                    unmapped += 1;
                    character
                })
            })
            .collect();
        Some(SymbolText { text, unmapped })
    }
}

/// Text a symbol face draws, with the number of slots its table does not name.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct SymbolText {
    pub text: String,
    pub unmapped: usize,
}

const ADOBE_SYMBOL: &str = include_str!("adobe-symbol.txt");

/// The Adobe table's non-private-use targets by Symbol slot. A slot the table
/// lists twice (space, Delta, Omega, mu, fraction) keeps its first entry.
fn adobe_symbol() -> &'static [(u8, char)] {
    static TABLE: OnceLock<Vec<(u8, char)>> = OnceLock::new();
    TABLE.get_or_init(|| {
        let mut table: Vec<(u8, char)> = Vec::new();
        for line in ADOBE_SYMBOL.lines().filter(|line| !line.starts_with('#')) {
            let mut fields = line.split('\t');
            let (Some(unicode), Some(slot)) = (fields.next(), fields.next()) else {
                continue;
            };
            let (Ok(unicode), Ok(slot)) = (
                u32::from_str_radix(unicode, 16),
                u8::from_str_radix(slot, 16),
            ) else {
                continue;
            };
            let Some(character) = char::from_u32(unicode) else {
                continue;
            };
            if (0xE000..=0xF8FF).contains(&unicode)
                || table.iter().any(|(position, _)| *position == slot)
            {
                continue;
            }
            table.push((slot, character));
        }
        table
    })
}

const WINGDINGS_WEBDINGS: &str = include_str!("wingdings-webdings.txt");

fn wingdings_webdings() -> &'static [[Option<char>; 256]; 4] {
    static TABLE: OnceLock<[[Option<char>; 256]; 4]> = OnceLock::new();
    TABLE.get_or_init(|| {
        let mut table = [[None; 256]; 4];
        for line in WINGDINGS_WEBDINGS
            .lines()
            .filter(|line| !line.starts_with('#'))
        {
            let (unicode, indexes) = line.split_once(';').expect("mapping");
            let unicode = u32::from_str_radix(unicode, 16).expect("code point");
            let character = char::from_u32(unicode).expect("Unicode character");
            for index in indexes.split(';') {
                let index = index.parse::<usize>().expect("font index");
                table[index / 1000][index % 1000] = Some(common_character(character));
            }
        }
        table
    })
}

/// A common equivalent of the published character, where one exists.
fn common_character(published: char) -> char {
    const FOUR: [char; 4] = ['←', '↑', '→', '↓'];
    const EIGHT: [char; 8] = ['←', '↑', '→', '↓', '↖', '↗', '↘', '↙'];
    let code = published as usize;
    match code {
        0x1F571 => '☠',
        0x1F57F => '☎',
        0x1F582 => '✉',
        0x1F597 => '☟',
        0x1F5F8 => '✓',
        0x1F5F4 | 0x1F5F6 => '✗',
        0x1F5D9 => '✕',
        0x1F5F9 => '☑',
        0x2BBD | 0x1F5F5 | 0x1F5F7 => '☒',
        0x1F78E..=0x1F793 => '☐',
        0x1F78C | 0x1F78D => '▪',
        0x1F784 => '●',
        0x1F53E | 0x1F53F | 0x1F785..=0x1F789 => '○',
        0x1F78A => '◉',
        0x1F799 => '◆',
        0x1F800..=0x1F81F | 0x1F838..=0x1F847 | 0x1F898..=0x1F89B => FOUR[code % 4],
        0x1F820..=0x1F837 => FOUR[code % 4 / 2 * 2],
        0x1F850..=0x1F857 | 0x1F860..=0x1F887 => EIGHT[code % 8],
        0x1F858 => '↔',
        0x1F859 => '↕',
        0x1F8A0..=0x1F8AB => ['⇦', '⇨'][code % 2],
        _ => published,
    }
}

/// The font position `character` addresses. `0x20` is the faces' own space, so
/// it stays a space rather than becoming a bullet.
fn symbol_slot(character: char) -> Option<u8> {
    match character as u32 {
        slot @ 0x21..=0xFF => Some(slot as u8),
        slot @ 0xF021..=0xF0FF => Some((slot - 0xF000) as u8),
        _ => None,
    }
}

const WINGDINGS: [(u8, char); 20] = [
    (0x6C, '●'), // circle6
    (0x6D, '○'), // circleshadowdwn
    (0x6E, '■'), // square6
    (0x6F, '□'), // box3
    (0x70, '□'), // box4
    (0x71, '□'), // boxshadowdwn
    (0x72, '□'), // boxshadowup
    (0x73, '♦'), // lozenge4
    (0x74, '♦'), // lozenge6
    (0x75, '♦'), // rhombus6
    (0x77, '♦'), // rhombus4
    (0x9E, '•'), // circle2
    (0x9F, '•'), // circle4
    (0xA0, '▪'), // square2
    (0xA6, '○'), // circleshadowup
    (0xA7, '▪'), // square4
    (0xA8, '□'), // box2
    (0xD7, '◄'), // head2left
    (0xD8, '►'), // head2right
    (0xD9, '▲'), // head2up
];

const WINGDINGS_2: [(u8, char); 21] = [
    (0x95, '•'), // circle1
    (0x96, '•'), // circle3
    (0x97, '●'), // circle5
    (0x98, '●'), // circle7
    (0x9F, '▪'), // square1
    (0xA0, '▪'), // square3
    (0xA1, '■'), // square5
    (0xA2, '■'), // square7
    (0xA3, '□'), // box1
    (0xA4, '□'), // box5
    (0xA5, '□'), // box6
    (0xA6, '□'), // box7
    (0xAB, '♦'), // rhombus1
    (0xAC, '♦'), // rhombus2
    (0xAD, '♦'), // rhombus3
    (0xAE, '♦'), // rhombus5
    (0xB4, '♦'), // lozenge1
    (0xB5, '♦'), // lozenge2
    (0xB6, '♦'), // lozenge3
    (0xB7, '♦'), // lozenge5
    (0xB8, '◊'), // lozengeopen
];

const WINGDINGS_3: [(u8, char); 19] = [
    (0x70, '▲'), // triangleup
    (0x71, '▼'), // triangledwn
    (0x72, '▲'), // triangleopenup
    (0x73, '▼'), // triangleopendwn
    (0x74, '◄'), // triangleleft
    (0x75, '►'), // trianglert
    (0x76, '◄'), // triangleopenleft
    (0x77, '►'), // triangleopenrt
    (0x7C, '◄'), // triangle45left
    (0x7D, '►'), // triangle45right
    (0x7E, '▲'), // triangle45up
    (0x80, '▼'), // triangle45down
    (0x81, '▲'), // trianglecentup
    (0x82, '▼'), // trianglecentdwn
    (0x83, '◄'), // trianglecentleft
    (0x84, '►'), // trianglecentrt
    (0x85, '◄'), // headleft
    (0x86, '►'), // headright
    (0x87, '▲'), // headup
];

const WEBDINGS: [(u8, char); 3] = [
    (0x63, '□'), // boxopen
    (0x67, '■'), // boxsolid
    (0x6E, '●'), // circlesolid
];

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_symbol_face_is_matched_by_name_only() {
        assert_eq!(SymbolFont::named("Wingdings"), Some(SymbolFont::Wingdings));
        assert_eq!(
            SymbolFont::named(" wingdings 3 "),
            Some(SymbolFont::Wingdings3)
        );
        assert_eq!(SymbolFont::named("Webdings"), Some(SymbolFont::Webdings));
        assert_eq!(SymbolFont::named("Arial"), None);
        assert_eq!(SymbolFont::named("Wingdings Pro"), None);
    }

    #[test]
    fn a_slot_resolves_from_either_its_byte_or_its_private_use_form() {
        assert_eq!(SymbolFont::Wingdings.substitute('§'), Some('▪'));
        assert_eq!(SymbolFont::Wingdings.substitute('\u{f0a7}'), Some('▪'));
        assert_eq!(SymbolFont::Wingdings.substitute('\u{f0a0}'), Some('▪'));
        assert_eq!(SymbolFont::Wingdings.substitute('l'), Some('●'));
        assert_eq!(SymbolFont::Wingdings3.substitute('\u{f075}'), Some('►'));
    }

    #[test]
    fn symbol_slots_follow_the_adobe_table_in_both_ranges() {
        assert_eq!(SymbolFont::named("Symbol"), Some(SymbolFont::Symbol));
        for (slot, expected) in [
            ('a', 'α'),
            ('p', 'π'),
            ('D', 'Δ'),
            ('W', 'Ω'),
            ('m', 'µ'),
            ('\u{a4}', '⁄'),
            ('\u{b7}', '•'),
            ('\u{ae}', '→'),
            ('\u{a3}', '≤'),
            ('\u{d6}', '√'),
            ('1', '1'),
        ] {
            let private_use = char::from_u32(0xF000 + slot as u32).expect("private-use slot");
            assert_eq!(
                SymbolFont::Symbol.substitute(slot),
                Some(expected),
                "{slot:?}"
            );
            assert_eq!(
                SymbolFont::Symbol.substitute(private_use),
                Some(expected),
                "{private_use:?}"
            );
        }
        assert_eq!(SymbolFont::Symbol.substitute(' '), None);
        assert_eq!(SymbolFont::Symbol.substitute('α'), None);
    }

    #[test]
    fn symbol_keeps_one_entry_per_slot_and_drops_corporate_use_targets() {
        let table = adobe_symbol();
        assert_eq!(table.len(), 160);
        for (index, (slot, _)) in table.iter().enumerate() {
            assert!(
                table[index + 1..].iter().all(|(other, _)| other != slot),
                "{slot:#x} listed twice"
            );
        }
        assert_eq!(SymbolFont::Symbol.shape('\u{f0e6}'), None);
        assert_eq!(SymbolFont::Symbol.substitute('\u{f0e6}'), Some('•'));
        assert_eq!(SymbolFont::Symbol.substitute('\u{f080}'), Some('•'));
    }

    #[test]
    fn every_target_is_one_bmp_code_unit_like_its_slot() {
        for face in [
            SymbolFont::Symbol,
            SymbolFont::Wingdings,
            SymbolFont::Wingdings2,
            SymbolFont::Wingdings3,
            SymbolFont::Webdings,
        ] {
            for slot in (0x21..=0xFFu32).chain(0xF021..=0xF0FF) {
                let character = char::from_u32(slot).expect("slot char");
                let drawn = face.substitute(character).expect("slot");
                assert_eq!(drawn.len_utf16(), 1, "{face:?} {slot:#x}");
                assert_eq!(drawn.len_utf16(), character.len_utf16());
                assert!(
                    !(0xE000..=0xF8FF).contains(&(drawn as u32)),
                    "{face:?} {slot:#x}"
                );
            }
        }
    }

    #[test]
    fn display_text_maps_named_slots_keeps_and_counts_the_rest() {
        let text = "a+b \u{f0b3} \u{f0e6}x日";
        let drawn = SymbolFont::Symbol.display_text(text).expect("slots");
        assert_eq!(drawn.text, "α+β ≥ \u{f0e6}ξ日");
        assert_eq!(drawn.unmapped, 1);
        assert_eq!(
            drawn.text.encode_utf16().count(),
            text.encode_utf16().count()
        );
        assert_eq!(SymbolFont::Symbol.display_text("日本 αβ"), None);
        let wingdings = SymbolFont::Wingdings
            .display_text("l\u{f0e0}\u{f0fc}")
            .expect("slots");
        assert_eq!(wingdings.text, "●\u{f0e0}\u{f0fc}");
        assert_eq!(wingdings.unmapped, 2);
    }

    #[test]
    fn every_published_index_exports_its_character() {
        let mut published = std::collections::BTreeMap::new();
        for line in WINGDINGS_WEBDINGS
            .lines()
            .filter(|line| !line.starts_with('#'))
        {
            let mut fields = line.split(';');
            let code = fields.next().expect("code point");
            let unicode = u32::from_str_radix(code, 16).expect("hex code point");
            let target = char::from_u32(unicode).expect("target");
            for index in fields {
                published.insert(
                    index.parse::<u32>().expect("font index"),
                    common_character(target),
                );
            }
        }
        assert_eq!(published.len(), 866);
        for (face, offset) in [
            (SymbolFont::Webdings, 0),
            (SymbolFont::Wingdings, 1000),
            (SymbolFont::Wingdings2, 2000),
            (SymbolFont::Wingdings3, 3000),
        ] {
            for slot in 0x21..=0xFF {
                let target = published.get(&(offset + slot)).copied();
                for code in [slot, 0xF000 + slot] {
                    let character = char::from_u32(code).expect("slot char");
                    if matches!(code, 0xA0 | 0xAD) {
                        assert_eq!(face.export_text(&character.to_string()), None);
                        continue;
                    }
                    let exported = face.export_text(&character.to_string()).expect("slot");
                    let expected = target.unwrap_or(character).to_string();
                    assert_eq!(exported.text, expected, "{face:?} {code:#x}");
                    assert_eq!(exported.unmapped, usize::from(target.is_none()));
                }
            }
        }
    }

    #[test]
    fn export_text_uses_published_or_common_characters() {
        for (face, text, expected) in [
            (
                SymbolFont::Wingdings,
                "\u{fc}\u{fb}\u{fe}\u{fd}\u{a8}o\u{e0}\u{e4}J!",
                "✓✗☑☒☐☐→↗☺\u{1f589}",
            ),
            (SymbolFont::Wingdings, "(*\u{a4}HNm\u{a6}w", "☎✉◉☟☠○○◆"),
            (SymbolFont::Wingdings2, "RSTPO\u{9a}\u{f0a0}", "☑☒☒✓✗○▪"),
            (SymbolFont::Wingdings3, "pfghijklmno", "▲←→↑↓↖↗↙↘↔↕"),
            (
                SymbolFont::Wingdings3,
                "\u{a5}\u{a6}\u{b3}\u{b4}Z[",
                "←→←→⇦⇨",
            ),
            (SymbolFont::Webdings, "ar", "✔✕"),
            (SymbolFont::Symbol, "am\u{f0b3}", "α\u{3bc}≥"),
            (
                SymbolFont::Symbol,
                "\u{d2}\u{d3}\u{d4}\u{f0e2}\u{f0e3}\u{f0e4}",
                "®©™®©™",
            ),
            (
                SymbolFont::Symbol,
                "\u{a0}\u{ad}\u{f0a0}\u{f0ad}",
                "\u{a0}\u{ad}€↑",
            ),
        ] {
            let exported = face.export_text(text).expect("slots");
            assert_eq!(exported.text, expected, "{face:?}");
            assert_eq!(exported.unmapped, 0, "{face:?}");
        }
    }

    #[test]
    fn export_text_keeps_non_slots_and_counts_only_unmapped_slots() {
        for (face, text, expected) in [
            (SymbolFont::Symbol, "a \u{f0e6}日", "α \u{f0e6}日"),
            (SymbolFont::Wingdings, "\u{f0fc} \u{f0ff}日", "✓ \u{f0ff}日"),
        ] {
            let exported = face.export_text(text).expect("slots");
            assert_eq!(exported.text, expected);
            assert_eq!(exported.unmapped, 1);
        }
    }

    #[test]
    fn exports_leave_spaces_alone_and_have_no_private_use_targets() {
        let slots: String = (0x21..=0xFFu8).map(char::from).collect();
        for face in [
            SymbolFont::Symbol,
            SymbolFont::Wingdings,
            SymbolFont::Wingdings2,
            SymbolFont::Wingdings3,
            SymbolFont::Webdings,
        ] {
            assert_eq!(face.export_text("日本 αβ"), None);
            assert_eq!(face.export_text(" \u{a0}\u{ad}"), None);
            let space = face.export_text("\u{f020}").expect("space slot");
            assert_eq!(space.text, " ");
            assert_eq!(space.unmapped, 0);
            let exported = face.export_text(&slots).expect("slots");
            for character in exported.text.chars() {
                assert!(
                    !matches!(
                        character as u32,
                        0xE000..=0xF8FF | 0xF0000..=0xFFFFD | 0x100000..=0x10FFFD
                    ),
                    "{face:?} {character:?}"
                );
            }
        }
    }

    #[test]
    fn an_unmapped_slot_still_reads_as_a_bullet_and_a_non_slot_is_left_alone() {
        assert_eq!(SymbolFont::Wingdings.substitute('\u{f0fc}'), Some('•'));
        assert_eq!(SymbolFont::Wingdings.substitute('\u{f020}'), None);
        assert_eq!(SymbolFont::Wingdings.substitute(' '), None);
        assert_eq!(SymbolFont::Wingdings.substitute('•'), None);
        assert_eq!(SymbolFont::Wingdings.substitute('\u{2013}'), None);
    }
}
