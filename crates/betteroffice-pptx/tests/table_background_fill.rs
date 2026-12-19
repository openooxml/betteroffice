#![cfg(feature = "raster")]
//! A table style's `a:tblBg` is painted behind the cells.
//!
//! The fixture is one 1920 x 1080 px slide with a 5 x 7 table whose style sets
//! `<a:tblBg><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></a:tblBg>`,
//! no cell fills, and `lt1` (white) text. The table's frame starts at
//! (108, 292) px and its grid is 1701 px wide.

use betteroffice_pptx::{PngTarget, Presentation, RenderOptions};

fn decode(png: &[u8]) -> (u32, u32, Vec<[u8; 3]>) {
    let decoder = png::Decoder::new(std::io::Cursor::new(png));
    let mut reader = decoder.read_info().expect("png header");
    let mut buffer = vec![0; reader.output_buffer_size().expect("frame size")];
    let info = reader.next_frame(&mut buffer).expect("png frame");
    let channels = match info.color_type {
        png::ColorType::Rgba => 4,
        png::ColorType::Rgb => 3,
        other => panic!("unexpected colour type {other:?}"),
    };
    let pixels = buffer[..info.buffer_size()]
        .chunks_exact(channels)
        .map(|pixel| [pixel[0], pixel[1], pixel[2]])
        .collect();
    (info.width, info.height, pixels)
}

fn is_accent(pixel: [u8; 3]) -> bool {
    i32::from(pixel[2]) > i32::from(pixel[0]) + 40 && pixel[2] > 120
}

fn is_white(pixel: [u8; 3]) -> bool {
    pixel.iter().all(|channel| *channel > 230)
}

#[test]
fn a_table_paints_its_style_background_behind_the_cells() {
    let bytes = include_bytes!("fixtures/table-background-fill.pptx");
    let deck = Presentation::open(bytes).expect("fixture opens");
    let rendered = deck
        .render_png(
            PngTarget { slide: 0 },
            &RenderOptions {
                scale: 1.0,
                ..RenderOptions::default()
            },
        )
        .expect("slide renders");
    let (width, height, pixels) = decode(&rendered.bytes);
    assert_eq!((width, height), (1920, 1080));

    let at = |x: u32, y: u32| pixels[(y * width + x) as usize];
    let region = |xs: std::ops::Range<u32>, ys: std::ops::Range<u32>| {
        ys.flat_map(move |y| xs.clone().map(move |x| (x, y)))
            .map(|(x, y)| at(x, y))
            .collect::<Vec<_>>()
    };

    let inside = region(140..1780, 320..900);
    let accent = inside.iter().filter(|pixel| is_accent(**pixel)).count();
    assert!(
        accent * 10 > inside.len() * 8,
        "only {accent} of {} pixels inside the table are accent-coloured",
        inside.len()
    );

    let above = region(0..width, 0..280);
    let below = region(0..width, 990..height);
    let leaked = above
        .iter()
        .chain(&below)
        .filter(|pixel| is_accent(**pixel))
        .count();
    assert_eq!(leaked, 0, "the fill leaks outside the table");

    let text = region(160..1700, 320..400);
    let white = text.iter().filter(|pixel| is_white(**pixel)).count();
    assert!(
        white * 200 > text.len() && white * 5 < text.len(),
        "{white} of {} pixels in the header row are white text on the fill",
        text.len()
    );
}
