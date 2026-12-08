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

include!("../tests/support/fixture_font_metrics.rs");

const TEXT_SIZE: f32 = 18.0;
const RED: [u8; 3] = [255, 0, 0];
const GREEN: [u8; 3] = [0, 255, 0];
const BLUE: [u8; 3] = [0, 0, 255];
const WHITE: [u8; 3] = [255, 255, 255];
const HALF_RED: [u8; 3] = [255, 127, 127];
const HALF_BLUE: [u8; 3] = [127, 127, 255];
const LATIN: &str = "crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf";

type GlyphPosition = (u16, f32, f32);
type TableCell<'a> = (&'a str, f32, &'a [GlyphPosition]);

const CELL_GLYPHS: [GlyphPosition; 4] = [
    (36, 0.0, 13.0),
    (70, 13.3, 10.0),
    (77, 23.1, 4.0),
    (77, 29.3, 4.0),
];

#[derive(Default)]
struct TextExpectation<'a> {
    exact: Option<&'a str>,
    words: Option<&'a [&'a str]>,
    ink: Option<[u32; 5]>,
}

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
        LATIN,
        "Café A",
        &[
            (36, 0.0, 13.0),
            (66, 13.0, 10.0),
            (71, 23.0, 5.0),
            (169, 28.0, 10.0),
            (34, 48.0, 12.0),
        ],
        TextExpectation {
            exact: Some("Café A"),
            ink: Some([12, 12, 74, 36, 20]),
            ..TextExpectation::default()
        },
    )?;
    text_fixture(
        directory,
        "korean_text",
        "crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf",
        "한글",
        &[(648, 0.0, 16.56), (356, 16.56, 16.56)],
        TextExpectation {
            exact: Some("한글"),
            ink: Some([12, 16, 46, 35, 20]),
            ..TextExpectation::default()
        },
    )?;
    image_fixture(directory)?;
    text_fixture(
        directory,
        "jittered_word",
        LATIN,
        "Cell",
        &CELL_GLYPHS,
        TextExpectation {
            ink: Some([12, 12, 52, 36, 20]),
            ..TextExpectation::default()
        },
    )?;
    table_text_fixture(directory)?;
    exact_word_fixture(directory)?;
    spaced_line_fixture(directory)?;
    wrapped_line_fixture(directory)?;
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
    write_fixture(
        directory,
        name,
        &fixture_document(ops),
        probes,
        TextExpectation::default(),
    )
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
        TextExpectation {
            ink: Some([18, 19, 34, 32, 90]),
            ..TextExpectation::default()
        },
    )
}

fn text_fixture(
    directory: &FilePath,
    name: &str,
    font: &str,
    text: &str,
    positions: &[GlyphPosition],
    expectation: TextExpectation<'_>,
) -> Result<(), Box<dyn Error>> {
    let mut doc = fixture_document(vec![text_run(text, positions, 12.0, TEXT_SIZE)]);
    doc.fonts.push(fixture_font(font)?);
    write_fixture(directory, name, &doc, &[(8, 8, WHITE)], expectation)
}

fn table_text_fixture(directory: &FilePath) -> Result<(), Box<dyn Error>> {
    const BASELINE: f32 = 32.0;

    let cells: [TableCell<'_>; 3] = [
        (
            "Row",
            10.0,
            &[(51, 0.0, 13.0), (80, 12.6, 10.0), (88, 23.2, 13.0)],
        ),
        ("Cell", 49.0, &CELL_GLYPHS),
        (
            "Data",
            88.0,
            &[
                (37, 0.0, 13.0),
                (66, 12.7, 10.0),
                (85, 23.2, 5.0),
                (66, 27.9, 10.0),
            ],
        ),
    ];
    let (left, right) = cells
        .iter()
        .flat_map(|&(_, x, positions)| {
            positions
                .iter()
                .map(move |&(_, offset, advance)| (x + offset, x + offset + advance))
        })
        .fold(
            (f32::INFINITY, f32::NEG_INFINITY),
            |(left, right), (start, end)| (left.min(start), right.max(end)),
        );
    let top = (BASELINE - TEXT_SIZE).floor() as u32;
    let bottom = (BASELINE + 4.0).ceil() as u32;
    let mut doc = fixture_document(
        cells
            .into_iter()
            .map(|(word, x, positions)| text_run_at(word, positions, x, BASELINE, TEXT_SIZE))
            .collect(),
    );
    doc.fonts.push(fixture_font(LATIN)?);
    write_fixture(
        directory,
        "table_text",
        &doc,
        &[(8, 8, WHITE)],
        TextExpectation {
            ink: Some([left.floor() as u32, top, right.ceil() as u32, bottom, 20]),
            ..TextExpectation::default()
        },
    )
}

fn exact_word_fixture(directory: &FilePath) -> Result<(), Box<dyn Error>> {
    let font = fixture_font(LATIN)?;
    let size = units_per_em(&font.data) / 64.0;
    let word = "Cell";
    let positions = horizontal_positions(&font.data, CELL_GLYPHS.map(|(id, _, _)| id), size);
    let mut doc = fixture_document(vec![text_run(word, &positions, 12.0, size)]);
    doc.fonts.push(font);
    write_fixture(
        directory,
        "exact_word",
        &doc,
        &[(8, 8, WHITE)],
        TextExpectation {
            words: Some(&[word]),
            ..TextExpectation::default()
        },
    )
}

fn spaced_line_fixture(directory: &FilePath) -> Result<(), Box<dyn Error>> {
    let font = fixture_font(LATIN)?;
    let size = units_per_em(&font.data) / 64.0;
    let text = "Row 001 alpha";
    let positions = horizontal_positions(
        &font.data,
        [51, 80, 88, 1, 17, 17, 18, 1, 66, 77, 81, 73, 66],
        size,
    );
    let mut doc = fixture_document(vec![text_run(text, &positions, 12.0, size)]);
    doc.pages[0].width = 256.0;
    doc.fonts.push(font);
    write_fixture(
        directory,
        "spaced_line",
        &doc,
        &[(8, 8, WHITE)],
        TextExpectation {
            exact: Some(text),
            words: Some(&["Row", "001", "alpha"]),
            ..TextExpectation::default()
        },
    )
}

fn wrapped_line_fixture(directory: &FilePath) -> Result<(), Box<dyn Error>> {
    let font = fixture_font(LATIN)?;
    let size = 12.0;
    let first_line = horizontal_positions(&font.data, [66], size);
    let second_line = horizontal_positions(&font.data, [78, 86], size);
    let mut doc = fixture_document(vec![
        text_run_at("a", &first_line, 498.86, 753.6, size),
        text_run_at("mu", &second_line, 107.265, 765.6, size),
    ]);
    doc.pages[0].width = 612.0;
    doc.pages[0].height = 792.0;
    doc.fonts.push(font);
    write_fixture(
        directory,
        "wrapped_line",
        &doc,
        &[(8, 8, WHITE)],
        TextExpectation {
            exact: Some("a mu"),
            words: Some(&["a", "mu"]),
            ..TextExpectation::default()
        },
    )
}

fn fixture_font(font: &str) -> io::Result<Font> {
    let path = FilePath::new(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .join(font);
    Ok(Font {
        data: fs::read(path)?.into(),
        index: 0,
        coords: Vec::new(),
    })
}

fn text_run(text: &str, positions: &[GlyphPosition], x: f32, size: f32) -> Op {
    text_run_at(text, positions, x, 32.0, size)
}

fn text_run_at(text: &str, positions: &[GlyphPosition], x: f32, y: f32, size: f32) -> Op {
    let mut glyphs = Vec::new();
    let mut clusters = Vec::new();
    let has_space_glyphs = positions.len() == text.chars().count();
    for ((start, ch), &(id, x, advance)) in text
        .char_indices()
        .filter(|&(_, ch)| has_space_glyphs || ch != ' ')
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
    Op::GlyphRun(GlyphRun {
        font: FontId(0),
        size,
        origin: Point { x, y },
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
    })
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
    expectation: TextExpectation<'_>,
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
    if let Some(text) = expectation.exact {
        write!(json, ", \"text\": [{text:?}]")?;
    }
    if let Some(words) = expectation.words {
        write!(json, ", \"words\": [{words:?}]")?;
    }
    if let Some(ink) = expectation.ink {
        write!(json, ", \"ink\": [[{ink:?}]]")?;
    }
    json.push_str("}\n");
    fs::write(directory.join(format!("{name}.pdf")), output.bytes)?;
    fs::write(directory.join(format!("{name}.json")), json)?;
    Ok(())
}
