//! Writes synthetic PDFs, color probes, and expected page text.

use std::error::Error;
use std::fmt::Write;
use std::fs;
use std::io;
use std::path::Path as FilePath;

use ooxml_pdf::{
    Cluster, Color, Document, FillRule, Font, FontId, Glyph, GlyphRun, ImageData, ImageId,
    ImageSource, Op, Page, Paint, Path, PathSeg, Point, Rect, TextMode, WriteOptions, write,
};

const RED: [u8; 3] = [255, 0, 0];
const GREEN: [u8; 3] = [0, 255, 0];
const BLUE: [u8; 3] = [0, 0, 255];
const WHITE: [u8; 3] = [255, 255, 255];
const HALF_RED: [u8; 3] = [255, 127, 127];
const HALF_BLUE: [u8; 3] = [127, 127, 255];

fn main() -> Result<(), Box<dyn Error>> {
    let directory = std::env::args_os().nth(1).ok_or_else(|| {
        io::Error::new(
            io::ErrorKind::InvalidInput,
            "usage: write_fixtures OUTPUT_DIRECTORY",
        )
    })?;
    let directory = FilePath::new(&directory);
    fs::create_dir_all(directory)?;
    fixture(
        directory,
        "solid_shapes",
        vec![
            fill(rectangle(8.0, 8.0, 44.0, 30.0), RED, 255),
            fill(rectangle(68.0, 53.0, 111.0, 85.0), GREEN, 255),
        ],
        &[(20, 15, RED), (88, 65, GREEN), (20, 80, WHITE)],
    )?;
    fixture(
        directory,
        "translucent_overlap",
        vec![
            fill(rectangle(8.0, 8.0, 68.0, 60.0), RED, 255),
            fill(rectangle(40.0, 28.0, 100.0, 78.0), BLUE, 128),
        ],
        &[
            (20, 20, RED),
            (50, 40, [127, 0, 128]),
            (90, 50, HALF_BLUE),
            (90, 20, WHITE),
        ],
    )?;
    fixture(
        directory,
        "clipped_group",
        vec![
            Op::PushState,
            Op::Clip {
                path: rectangle(24.0, 20.0, 92.0, 76.0),
                rule: FillRule::NonZero,
            },
            Op::Group {
                opacity: 0.5,
                ops: vec![
                    fill(rectangle(10.0, 12.0, 70.0, 62.0), RED, 255),
                    fill(rectangle(45.0, 30.0, 112.0, 88.0), BLUE, 255),
                ],
            },
            Op::PopState,
        ],
        &[
            (32, 32, HALF_RED),
            (56, 44, HALF_BLUE),
            (80, 66, HALF_BLUE),
            (16, 32, WHITE),
            (96, 50, WHITE),
        ],
    )?;
    text_fixture(
        directory,
        "latin_text",
        "crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf",
        "Café A",
        &[
            (36, 0.0, 13.0),
            (66, 13.0, 10.0),
            (71, 23.0, 5.0),
            (169, 28.0, 10.0),
            (34, 48.0, 12.0),
        ],
        [12, 12, 74, 36, 20],
    )?;
    text_fixture(
        directory,
        "korean_text",
        "crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf",
        "한글",
        &[(648, 0.0, 16.56), (356, 16.56, 16.56)],
        [12, 16, 46, 35, 20],
    )?;
    image_fixture(directory)?;
    Ok(())
}

fn rectangle(left: f32, top: f32, right: f32, bottom: f32) -> Path {
    Path(vec![
        PathSeg::MoveTo(Point { x: left, y: top }),
        PathSeg::LineTo(Point { x: right, y: top }),
        PathSeg::LineTo(Point {
            x: right,
            y: bottom,
        }),
        PathSeg::LineTo(Point { x: left, y: bottom }),
        PathSeg::Close,
    ])
}

fn fill(path: Path, [r, g, b]: [u8; 3], a: u8) -> Op {
    Op::FillPath {
        path,
        rule: FillRule::NonZero,
        paint: Paint::Solid(Color { r, g, b, a }),
    }
}

fn fixture(
    directory: &FilePath,
    name: &str,
    ops: Vec<Op>,
    probes: &[(u32, u32, [u8; 3])],
) -> Result<(), Box<dyn Error>> {
    write_fixture(directory, name, &fixture_document(ops), probes, None, None)
}

fn image_fixture(directory: &FilePath) -> Result<(), Box<dyn Error>> {
    let mut doc = fixture_document(vec![
        fill(rectangle(12.0, 14.0, 76.0, 62.0), GREEN, 255),
        Op::Image {
            image: ImageId(0),
            rect: Rect {
                x: 12.0,
                y: 14.0,
                width: 64.0,
                height: 48.0,
            },
            opacity: 1.0,
            alt: None,
        },
    ]);
    doc.images.push(ImageData {
        source: ImageSource::Rgba8 {
            width: 2,
            height: 2,
            pixels: [
                20, 30, 40, 255, 255, 0, 0, 0, 0, 0, 255, 255, 255, 255, 255, 128,
            ]
            .into(),
        },
    });
    write_fixture(
        directory,
        "rgba_image",
        &doc,
        &[
            (24, 24, [20, 30, 40]),
            (64, 24, GREEN),
            (24, 50, BLUE),
            (64, 50, [128, 255, 128]),
            (80, 50, WHITE),
        ],
        None,
        Some([18, 19, 34, 32, 90]),
    )
}

fn text_fixture(
    directory: &FilePath,
    name: &str,
    font: &str,
    text: &str,
    positions: &[(u16, f32, f32)],
    ink: [u32; 5],
) -> Result<(), Box<dyn Error>> {
    let path = FilePath::new(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .join(font);
    let font = Font {
        data: fs::read(path)?.into(),
        index: 0,
        coords: Vec::new(),
    };
    let mut glyphs = Vec::new();
    let mut clusters = Vec::new();
    for ((start, ch), &(id, x, advance)) in text
        .char_indices()
        .filter(|&(_, ch)| ch != ' ')
        .zip(positions)
    {
        let index = glyphs.len() as u32;
        glyphs.push(Glyph {
            id,
            x,
            y: 0.0,
            advance,
        });
        clusters.push(Cluster {
            glyphs: index..index + 1,
            text: start as u32..(start + ch.len_utf8()) as u32,
        });
    }
    let mut doc = fixture_document(vec![Op::GlyphRun(GlyphRun {
        font: FontId(0),
        size: 18.0,
        origin: Point { x: 12.0, y: 32.0 },
        glyphs,
        clusters,
        text: text.into(),
        level: 0,
        paint: Paint::Solid(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 255,
        }),
        mode: TextMode::Fill,
        reading_index: 0,
    })]);
    doc.fonts.push(font);
    write_fixture(
        directory,
        name,
        &doc,
        &[(8, 8, WHITE)],
        Some(text),
        Some(ink),
    )
}

fn fixture_document(ops: Vec<Op>) -> Document {
    Document {
        pages: vec![Page {
            width: 128.0,
            height: 96.0,
            label: None,
            ops,
            artifacts: Vec::new(),
        }],
        ..Document::default()
    }
}

fn write_fixture(
    directory: &FilePath,
    name: &str,
    doc: &Document,
    probes: &[(u32, u32, [u8; 3])],
    text: Option<&str>,
    ink: Option<[u32; 5]>,
) -> Result<(), Box<dyn Error>> {
    let output = write(doc, &WriteOptions::default())?;
    let mut json = String::from("{\"pages\": [[\n");
    for (index, &(x, y, [r, g, b])) in probes.iter().enumerate() {
        if index > 0 {
            json.push_str(",\n");
        }
        write!(json, "  [{x}, {y}, [{r}, {g}, {b}]]")?;
    }
    json.push_str("\n]]");
    if let Some(text) = text {
        write!(json, ", \"text\": [{text:?}]")?;
    }
    if let Some(ink) = ink {
        write!(json, ", \"ink\": [[{ink:?}]]")?;
    }
    json.push_str("}\n");
    fs::write(directory.join(format!("{name}.pdf")), output.bytes)?;
    fs::write(directory.join(format!("{name}.json")), json)?;
    Ok(())
}
