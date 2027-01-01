#![cfg(feature = "raster")]
//! A table style's `a:tblBg` is painted behind the cells.
//!
//! The fixture is one 1920 x 1080 px slide with a 5 x 7 table whose style sets
//! `<a:tblBg><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></a:tblBg>`,
//! no cell fills, and `lt1` (white) text. The table's frame starts at
//! (108, 292) px and its grid is 1701 px wide. Its own `a:tblPr` holds an
//! `a:noFill`, which each test takes out.

use betteroffice_pptx::{PngTarget, Presentation, RenderOptions};

const FIXTURE: &[u8] = include_bytes!("fixtures/table-background-fill.pptx");
const OWN_NO_FILL: &str = "<a:tblPr><a:noFill/>";

/// Renders the fixture after replacing the first match of each pair in the
/// parts whose path starts with the given prefix.
fn render(edits: &[(&str, &str, &str)]) -> Page {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    for (prefix, from, to) in edits {
        for (name, bytes) in &mut parts {
            if !name.starts_with(prefix) {
                continue;
            }
            let xml = String::from_utf8(bytes.clone()).unwrap();
            assert!(xml.contains(from), "{name} has no {from}");
            *bytes = xml.replacen(from, to, 1).into_bytes();
        }
    }
    let deck = Presentation::open(&ooxml_opc::rezip_parts(&parts).unwrap()).expect("deck opens");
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
    Page { pixels }
}

struct Page {
    pixels: Vec<[u8; 3]>,
}

impl Page {
    fn at(&self, x: usize, y: usize) -> [u8; 3] {
        self.pixels[y * 1920 + x]
    }

    fn region(&self, xs: std::ops::Range<usize>, ys: std::ops::Range<usize>) -> Vec<[u8; 3]> {
        ys.flat_map(|y| xs.clone().map(move |x| self.at(x, y)))
            .collect()
    }
}

/// Whether more than four fifths of the pixels match.
fn mostly(pixels: &[[u8; 3]], matches: fn([u8; 3]) -> bool) -> bool {
    pixels.iter().filter(|pixel| matches(**pixel)).count() * 5 > pixels.len() * 4
}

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

fn is_green(pixel: [u8; 3]) -> bool {
    pixel[1] > 150 && pixel[0] < 60 && pixel[2] < 60
}

fn is_white(pixel: [u8; 3]) -> bool {
    pixel.iter().all(|channel| *channel > 230)
}

#[test]
fn a_table_paints_its_style_background_behind_the_cells() {
    let page = render(&[("ppt/slides/slide", OWN_NO_FILL, "<a:tblPr>")]);
    assert!(
        mostly(&page.region(140..1780, 320..900), is_accent),
        "the table is not filled"
    );

    for (side, xs, ys) in [
        ("above", 0..1920, 0..280),
        ("below", 0..1920, 990..1080),
        ("left of", 0..100, 0..1080),
        ("right of", 1820..1920, 0..1080),
    ] {
        assert!(
            !page.region(xs, ys).into_iter().any(is_accent),
            "the fill leaks {side} the table"
        );
    }

    let text = page.region(160..1700, 320..400);
    let white = text.iter().filter(|pixel| is_white(**pixel)).count();
    assert!(
        white * 200 > text.len() && white * 5 < text.len(),
        "{white} of {} pixels in the header row are white text on the fill",
        text.len()
    );
}

#[test]
fn a_cells_own_fill_paints_over_the_table_background() {
    let green = r#"anchor="ctr"><a:solidFill><a:srgbClr val="00B000"/></a:solidFill></a:tcPr>"#;
    let page = render(&[
        ("ppt/slides/slide", OWN_NO_FILL, "<a:tblPr>"),
        ("ppt/slides/slide", r#"anchor="ctr"></a:tcPr>"#, green),
    ]);
    assert!(mostly(&page.region(115..440, 300..380), is_green));
    assert!(mostly(&page.region(455..780, 300..380), is_accent));
}

#[test]
fn a_gradient_background_spans_the_whole_table() {
    let gradient = r#"<a:fillStyleLst><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>"#;
    let solid = r#"<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>"#;
    let page = render(&[
        ("ppt/slides/slide", OWN_NO_FILL, "<a:tblPr>"),
        ("ppt/theme/theme", solid, gradient),
    ]);
    let reds: Vec<u8> = (300..960)
        .step_by(20)
        .map(|y| page.at(1802, y)[0])
        .collect();
    assert!(
        reds.windows(2).all(|pair| pair[1] < pair[0]),
        "the red to blue run restarts or stops: {reds:?}"
    );
}

#[test]
fn a_background_stays_out_of_a_style_whose_cell_fills_are_not_read() {
    let white = r#"<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>"#;
    let faint =
        r#"<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="40000"/></a:srgbClr></a:solidFill>"#;
    let pattern =
        r#"<a:pattFill prst="pct5"><a:fgClr><a:srgbClr val="FFFFFF"/></a:fgClr></a:pattFill>"#;
    let filled = |fill: &str| format!("<a:tcStyle><a:fill>{fill}</a:fill></a:tcStyle>");
    let reference =
        r#"<a:tcStyle><a:fillRef idx="1"><a:schemeClr val="lt1"/></a:fillRef></a:tcStyle>"#;
    for (part, cell, painted) in [
        ("firstRow", reference.to_owned(), false),
        ("firstRow", filled(pattern), false),
        ("band1V", filled(white), false),
        ("nwCell", filled(white), false),
        ("band1V", filled(faint), true),
        ("firstRow", filled(white), true),
    ] {
        let from = format!("<a:{part}><a:tcTxStyle/>");
        let to = format!("{from}{cell}");
        let page = render(&[
            ("ppt/slides/slide", OWN_NO_FILL, "<a:tblPr>"),
            ("ppt/tableStyles", from.as_str(), to.as_str()),
        ]);
        let below_the_header = page.region(140..1780, 420..900);
        assert_eq!(
            mostly(&below_the_header, is_accent),
            painted,
            "{part} {cell}"
        );
        assert!(painted || !below_the_header.into_iter().any(is_accent));
    }
}
