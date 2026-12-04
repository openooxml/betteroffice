//! A 5 x 7 bitmap font for the captions of compared images.

pub(crate) const GLYPH_HEIGHT: u32 = 7;
const ADVANCE: u32 = 6;

fn rows(ch: char) -> [u8; 7] {
    match ch {
        'A' => [
            0b01110, 0b10001, 0b10001, 0b11111, 0b10001, 0b10001, 0b10001,
        ],
        'B' => [
            0b11110, 0b10001, 0b10001, 0b11110, 0b10001, 0b10001, 0b11110,
        ],
        'e' => [0, 0, 0b01110, 0b10001, 0b11111, 0b10000, 0b01110],
        'f' => [
            0b00110, 0b01000, 0b11110, 0b01000, 0b01000, 0b01000, 0b01000,
        ],
        'o' => [0, 0, 0b01110, 0b10001, 0b10001, 0b10001, 0b01110],
        'r' => [0, 0, 0b10110, 0b11001, 0b10000, 0b10000, 0b10000],
        't' => [
            0b01000, 0b01000, 0b11110, 0b01000, 0b01000, 0b01001, 0b00110,
        ],
        _ => [0; 7],
    }
}

/// The lit pixels of `text` as `(column, row)` in font pixels.
pub(crate) fn dots(text: &str) -> Vec<(u32, u32)> {
    let mut lit = Vec::new();
    for (at, ch) in text.chars().enumerate() {
        for (row, bits) in rows(ch).into_iter().enumerate() {
            for column in 0..5 {
                if bits >> (4 - column) & 1 == 1 {
                    lit.push((at as u32 * ADVANCE + column, row as u32));
                }
            }
        }
    }
    lit
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_captions_are_drawn_in_a_five_by_seven_grid() {
        for text in ["Before", "After"] {
            let lit = dots(text);
            assert!(lit.len() > text.len() * 5);
            let columns = text.len() as u32 * ADVANCE - 1;
            assert!(
                lit.iter()
                    .all(|&(column, row)| column < columns && row < GLYPH_HEIGHT)
            );
        }
    }

    #[test]
    fn every_letter_of_a_caption_has_a_shape() {
        for ch in "BeforAt".chars() {
            assert!(rows(ch).iter().any(|&bits| bits != 0), "{ch}");
        }
    }
}
