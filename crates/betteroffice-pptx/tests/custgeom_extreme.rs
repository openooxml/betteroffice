//! Regression: a custom-geometry path point at the float boundary below 2^31
//! used to panic the rasteriser.
//!
//! `tiny-skia` converts path coordinates to 16.16 fixed point, and a magnitude
//! at or past 2^31 wraps, which leaves a zero-length alpha run that
//! `alpha_runs.rs` unwraps — a panic in `Option::unwrap()` rather than a
//! refusal. The fixture is a one-slide deck whose only unusual content is
//! `<a:lnTo><a:pt x="-2147483648" y="200"/>` inside a `custGeom` ring; the same
//! deck with any ordinary coordinate renders in ~35 ms.
//!
//! A panic fails the test by unwinding, so the assertion is that the path was
//! still *drawn*: clamping the coordinate must pull the shape into view, not
//! drop it.

use betteroffice_pptx::{PngTarget, Presentation, RenderOptions};

const EXTREME_CUSTGEOM: &[u8] = include_bytes!("fixtures/custgeom-extreme.pptx");

fn decode(png: &[u8]) -> (u32, u32, usize, Vec<u8>) {
    let decoder = png::Decoder::new(std::io::Cursor::new(png));
    let mut reader = decoder.read_info().expect("png header");
    let mut buffer = vec![0; reader.output_buffer_size().expect("frame size")];
    let info = reader.next_frame(&mut buffer).expect("png frame");
    let channels = match info.color_type {
        png::ColorType::Rgba => 4,
        png::ColorType::Rgb => 3,
        png::ColorType::GrayscaleAlpha => 2,
        png::ColorType::Grayscale => 1,
        other => panic!("unexpected colour type {other:?}"),
    };
    (info.width, info.height, channels, buffer)
}

#[test]
fn extreme_custgeom_coordinate_renders() {
    let deck = Presentation::open(EXTREME_CUSTGEOM).expect("open deck");
    assert_eq!(deck.slides().len(), 1, "fixture should hold one slide");

    let rendered = deck
        .render_png(PngTarget { slide: 0 }, &RenderOptions::default())
        .expect("render slide 0");

    let (width, height, channels, pixels) = decode(&rendered.bytes);
    let ink = (0..(width as usize * height as usize))
        .filter(|index| {
            let start = index * channels;
            pixels[start..start + channels]
                .iter()
                .any(|byte| *byte < 235)
        })
        .count();
    assert!(
        ink > 1_000,
        "only {ink} inked pixels: the extreme coordinate was dropped instead of clamped"
    );
}
