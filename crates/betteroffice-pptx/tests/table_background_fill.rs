//! A table style's `a:tblBg` is painted behind the cells.
//!
//! `a:tblBg` holds an `a:fillRef` that resolves against the theme's
//! `fillStyleLst`, the same way a shape's `a:fillRef` does. BetterOffice parsed
//! neither it nor the fill reference, so a themed table drew its `wholeTbl` text
//! on the page background — text styled `lt1` is white, so the table was simply
//! invisible. `pptarena-001` page 9 is exactly that: a 20-row table with white
//! text, measured at ink 0.000 against the reference's 0.447, MAE 41.4. With the
//! fill painted it measures ink 0.473 and MAE 13.1.
//!
//! The fixture is a table whose style carries
//! `<a:tblBg><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></a:tblBg>`
//! with `lt1` text. `fillStyleLst` entry 1 in this deck's theme is a solid
//! `phClr` fill, so the reference resolves to a flat accent1.
//!
//! Before the fix nothing paints the background at all, so the assertion below
//! (a table-sized area of accent-coloured pixels) fails rather than measuring a
//! white page that happens to contain white text.

use betteroffice_pptx::{PngTarget, Presentation, RenderOptions};

fn decode(png: &[u8]) -> (u32, u32, usize, Vec<u8>) {
    let decoder = png::Decoder::new(std::io::Cursor::new(png));
    let mut reader = decoder.read_info().expect("png header");
    let mut buffer = vec![0; reader.output_buffer_size().expect("frame size")];
    let info = reader.next_frame(&mut buffer).expect("png frame");
    let channels = match info.color_type {
        png::ColorType::Rgba => 4,
        png::ColorType::Rgb => 3,
        png::ColorType::GrayscaleAlpha => 2,
        other => panic!("unexpected colour type {other:?}"),
    };
    (info.width, info.height, channels, buffer)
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
    let (width, height, channels, pixels) = decode(&rendered.bytes);

    // Accent1 is a blue: count pixels that are clearly blue-dominant. A white
    // page scores zero, which is precisely the failure being pinned.
    let blue = pixels
        .chunks_exact(channels)
        .filter(|pixel| {
            // Cast before comparing: `u8 + 40` wraps in release builds, which
            // makes white (255) pass this test.
            i32::from(pixel[2]) > i32::from(pixel[0]) + 40 && pixel[2] > 120
        })
        .count();
    let total = (width as usize) * (height as usize);
    assert!(
        blue * 100 > total * 2,
        "only {blue} of {total} pixels are accent-coloured: the a:tblBg fill was not painted"
    );

    // The table's text is `lt1`, so the background is what makes it legible.
    // White text over white is unreadable; white over accent1 is the design.
    let white_inside_blue = (0..height as usize)
        .flat_map(|row| (0..width as usize).map(move |column| (row, column)))
        .filter(|(row, column)| {
            let index = (row * width as usize + column) * channels;
            let pixel = &pixels[index..index + channels];
            pixel[0] > 230 && pixel[1] > 230 && pixel[2] > 230
        })
        .any(|(row, column)| {
            // A white pixel with accent-coloured neighbours is text on the fill.
            let index = (row * width as usize + column) * channels;
            let left = index.saturating_sub(channels * 6);
            pixels[left..index]
                .chunks_exact(channels)
                .any(|pixel| i32::from(pixel[2]) > i32::from(pixel[0]) + 40 && pixel[2] > 120)
        });
    assert!(
        white_inside_blue,
        "no white text was found sitting on the accent fill"
    );
}
