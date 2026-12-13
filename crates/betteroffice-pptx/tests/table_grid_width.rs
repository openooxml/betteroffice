//! A table is laid out from `a:tblGrid`, not from the frame's `a:ext`.
//!
//! PowerPoint derives a table's frame from the sum of its column widths, so a
//! deck whose grid is wider than the declared frame — Google Slides exports
//! ship exactly this — still paints every column. BetterOffice used to rescale
//! the grid into the frame: five equal columns collapsed into one, the header
//! text wrapped one letter per line, and the page matched Microsoft Office's
//! reference render at MAE 30.7 instead of 2.0.
//!
//! The fixture is a slide whose table declares a 16.2 M EMU grid inside a
//! 3 M EMU frame. Ink is measured only inside the table's own vertical band,
//! because the title above it reaches across the slide and would otherwise hide
//! the difference.

use betteroffice_pptx::{PngTarget, Presentation, RenderOptions};

const EMU_PER_PX: f64 = 9_525.0;
/// The fixture's table: `a:off/@y` and `a:ext/@cy`, in EMU.
const FRAME_TOP_EMU: f64 = 2_786_306.0;
const FRAME_HEIGHT_EMU: f64 = 3_000_000.0;
/// The frame is 3 M EMU wide (≈315 px); its grid sums to 16.2 M (≈1701 px).
const FRAME_RIGHT_EMU: f64 = 1_028_700.0 + 3_000_000.0;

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

/// Rightmost column holding a non-white pixel inside `rows`.
fn rightmost_ink_in_rows(width: u32, rows: &[u32], pixels: &[u8], channels: usize) -> Option<u32> {
    (0..width).rev().find(|column| {
        rows.iter().any(|row| {
            let start = ((*row as usize) * width as usize + *column as usize) * channels;
            pixels[start..start + channels]
                .iter()
                .any(|byte| *byte < 235)
        })
    })
}

#[test]
fn a_table_paints_at_its_grid_width_not_its_frame() {
    let bytes = include_bytes!("fixtures/table-grid-wider-than-frame.pptx");
    let deck = Presentation::open(bytes).expect("fixture opens");
    let rendered = deck
        .render_png(
            PngTarget { slide: 0 },
            &RenderOptions {
                scale: 2.0,
                ..RenderOptions::default()
            },
        )
        .expect("fixture renders");

    let (width, height, channels, pixels) = decode(&rendered.bytes);
    let top = (FRAME_TOP_EMU / EMU_PER_PX * 2.0) as u32;
    let bottom = ((FRAME_TOP_EMU + FRAME_HEIGHT_EMU) / EMU_PER_PX * 2.0) as u32;
    let rows: Vec<u32> = (top.min(height - 1)..=bottom.min(height - 1)).collect();
    let right = rightmost_ink_in_rows(width, &rows, &pixels, channels).expect("table has ink");

    let frame_right_px = (FRAME_RIGHT_EMU / EMU_PER_PX * 2.0) as f32;
    // Well clear of the frame's right edge (≈631 px at scale 2) and well short
    // of the grid's (≈3402 px, clipped by the slide): a squeezed table cannot
    // reach it, a grid-width table cannot miss it.
    let threshold = 1_200.0;
    assert!(
        right as f32 > threshold,
        "rightmost table ink at {right}px, frame ends at {frame_right_px}px: the columns \
         were scaled into the frame instead of laid out at the grid width"
    );
}
