//! Replays damaged copies of the test fonts through the `font-shape` fuzz input.

mod font_fuzz;

const FONTS: [&[u8]; 2] = [
    include_bytes!("fonts/LiberationSans-Regular.ttf"),
    include_bytes!("fonts/NotoSansKR-Subset.otf"),
];

#[test]
fn damaged_fonts_shape_or_are_refused() {
    for font in FONTS {
        let mut mode = u8::MAX;
        let mut run = |font: &[u8]| {
            mode = mode.wrapping_add(1);
            font_fuzz::run(&[&[mode], font].concat())
        };
        // every text with every feature and direction
        for _ in 0..96 {
            assert!(run(font));
        }
        let tables = usize::from(u16::from_be_bytes([font[4], font[5]]));
        for table in 0..tables {
            let entry = 12 + 16 * table;
            let field = |at: usize| u32::from_be_bytes(font[at..at + 4].try_into().unwrap());
            let (start, length) = (field(entry + 8) as usize, field(entry + 12) as usize);
            for at in (0..length.min(64)).step_by(2) {
                let value = [0u16, 1, 0x7fff, 0xffff][(table + at / 2) % 4];
                let mut damaged = font.to_vec();
                damaged[start + at..][..2].copy_from_slice(&value.to_be_bytes());
                run(&damaged);
            }
            for length in [0, 1, length as u32 / 2, u32::MAX] {
                let mut damaged = font.to_vec();
                damaged[entry + 12..][..4].copy_from_slice(&length.to_be_bytes());
                run(&damaged);
            }
        }
        for length in (0..font.len()).step_by(font.len() / 64) {
            run(&font[..length]);
        }
    }
}
