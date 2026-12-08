//! Writes synthetic PDFs, color probes, and expected page text.

use std::error::Error;
use std::fmt::Write;
use std::fs;
use std::io;
use std::path::Path as FilePath;

use ooxml_pdf::{
    Affine, Cluster, Color, Document, FillRule, Font, FontId, Glyph, GlyphRun, GradientStop,
    ImageData, ImageId, ImageSource, LinearGradient, LinkTarget, Op, OutlineItem, Page, Paint,
    Path, PathSeg, Point, RadialGradient, Rect, TextMode, WriteOptions, write,
};
use tiny_skia::{PathBuilder, Pixmap, PixmapPaint, Shader, SpreadMode, Transform};

include!("../tests/support/fixture_font_metrics.rs");

const TEXT_SIZE: f32 = 18.0;
const RED: [u8; 3] = [255, 0, 0];
const GREEN: [u8; 3] = [0, 255, 0];
const BLUE: [u8; 3] = [0, 0, 255];
const WHITE: [u8; 3] = [255, 255, 255];
const HALF_RED: [u8; 3] = [255, 127, 127];
const HALF_BLUE: [u8; 3] = [127, 127, 255];
const LATIN: &str = "crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf";

type Probe = (u32, u32, [u8; 3]);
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
    native_floor: Option<f64>,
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
    gradient_fixtures(directory)?;
    navigation_fixture(directory)?;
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
    fill_paint(path, Paint::Solid(Color { r, g, b, a }))
}

fn fill_paint(path: Path, paint: Paint) -> Op {
    Op::FillPath {
        path,
        rule: FillRule::NonZero,
        paint,
    }
}

fn fixture(
    directory: &FilePath,
    name: &str,
    ops: Vec<Op>,
    probes: &[Probe],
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

fn gradient_stops(colors: [([u8; 3], u8); 2]) -> Vec<GradientStop> {
    [0.0, 1.0]
        .into_iter()
        .zip(colors)
        .map(|(offset, ([r, g, b], a))| GradientStop {
            offset,
            color: Color { r, g, b, a },
        })
        .collect()
}

fn gradient_fixtures(directory: &FilePath) -> Result<(), Box<dyn Error>> {
    let opaque = [(RED, 255), (BLUE, 255)];
    gradient_fixture(
        directory,
        "linear_gradient",
        vec![fill_paint(
            rectangle(8.0, 12.0, 120.0, 84.0),
            Paint::Linear(LinearGradient {
                start: Point { x: 20.5, y: 0.0 },
                end: Point { x: 108.5, y: 0.0 },
                stops: gradient_stops(opaque),
            }),
        )],
        &[(12, 48, RED), (64, 48, [128, 0, 128]), (116, 48, BLUE)],
    )?;
    let center = Point { x: 40.5, y: 40.5 };
    gradient_fixture(
        directory,
        "radial_gradient",
        vec![fill_paint(
            rectangle(8.0, 12.0, 120.0, 84.0),
            Paint::Radial(RadialGradient {
                start: center,
                start_radius: 4.0,
                end: center,
                end_radius: 36.0,
                stops: gradient_stops(opaque),
            }),
        )],
        &[(40, 40, RED), (60, 40, [128, 0, 128]), (84, 40, BLUE)],
    )?;
    let alpha = Paint::Linear(LinearGradient {
        start: Point { x: 24.5, y: 0.0 },
        end: Point { x: 88.5, y: 0.0 },
        stops: gradient_stops([(RED, 0), (RED, 255)]),
    });
    gradient_fixture(
        directory,
        "alpha_gradient",
        vec![
            fill(rectangle(8.0, 12.0, 120.0, 84.0), GREEN, 255),
            Op::Transform(Affine([1.0, 0.0, 0.0, 1.0, 4.0, 7.0])),
            fill_paint(rectangle(8.0, 12.0, 112.0, 48.0), alpha.clone()),
            Op::Group {
                opacity: 0.5,
                ops: vec![fill_paint(rectangle(8.0, 50.0, 112.0, 76.0), alpha)],
            },
        ],
        &[
            (20, 48, GREEN),
            (60, 48, [128, 128, 0]),
            (104, 48, RED),
            (20, 70, GREEN),
            (60, 70, [64, 191, 0]),
            (104, 70, [128, 128, 0]),
        ],
    )?;
    let paint = Paint::Linear(LinearGradient {
        start: Point { x: 0.0, y: 37.5 },
        end: Point { x: 0.0, y: 61.5 },
        stops: gradient_stops(opaque),
    });
    let mut doc = fixture_document(vec![painted_text_run(
        "E",
        &[(38, 0.0, 28.0)],
        Point { x: 12.0, y: 66.0 },
        48.0,
        paint,
    )]);
    doc.fonts.push(fixture_font(LATIN)?);
    write_fixture(
        directory,
        "gradient_text",
        &doc,
        &[
            (18, 37, RED),
            (18, 49, [128, 0, 128]),
            (18, 61, [5, 0, 250]),
        ],
        TextExpectation {
            exact: Some("E"),
            ..TextExpectation::default()
        },
    )
}

fn gradient_fixture(
    directory: &FilePath,
    name: &str,
    ops: Vec<Op>,
    probes: &[Probe],
) -> Result<(), Box<dyn Error>> {
    write_fixture(
        directory,
        name,
        &fixture_document(ops),
        probes,
        TextExpectation {
            native_floor: Some(0.99),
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
    painted_text_run(
        text,
        positions,
        Point { x, y },
        size,
        Paint::Solid(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 255,
        }),
    )
}

fn painted_text_run(
    text: &str,
    positions: &[GlyphPosition],
    origin: Point,
    size: f32,
    paint: Paint,
) -> Op {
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
        origin,
        glyphs,
        clusters,
        text: text.into(),
        level: 0,
        paint,
        mode: TextMode::Fill,
        reading_index: 0,
    })
}

fn fixture_document(ops: Vec<Op>) -> Document {
    Document {
        pages: vec![fixture_page(ops)],
        ..Document::default()
    }
}

fn fixture_page(ops: Vec<Op>) -> Page {
    Page {
        width: 128.0,
        height: 96.0,
        label: None,
        ops,
        artifacts: Vec::new(),
    }
}

fn navigation_fixture(directory: &FilePath) -> Result<(), Box<dyn Error>> {
    let rect = Rect {
        x: 10.0,
        y: 12.0,
        width: 48.0,
        height: 10.0,
    };
    let intro = Page {
        label: Some("Intro".into()),
        ..fixture_page(vec![
            Op::Dest {
                name: "intro".into(),
                point: Point { x: 0.0, y: 0.0 },
            },
            Op::Link {
                rects: vec![rect, Rect { y: 26.0, ..rect }],
                target: LinkTarget::Uri(r"https://example.test/a(b)\c?q=é".into()),
            },
            Op::Link {
                rects: vec![Rect { y: 40.0, ..rect }],
                target: LinkTarget::Dest("appendix".into()),
            },
        ])
    };
    let appendix = Page {
        label: Some("付録".into()),
        ..fixture_page(vec![
            Op::Dest {
                name: "appendix".into(),
                point: Point { x: 0.0, y: 0.0 },
            },
            Op::Link {
                rects: vec![rect],
                target: LinkTarget::Uri("mailto:reader@example.test".into()),
            },
        ])
    };
    let doc = Document {
        pages: vec![
            intro,
            Page {
                label: Some("Intro".into()),
                ..fixture_page(Vec::new())
            },
            fixture_page(Vec::new()),
            fixture_page(Vec::new()),
            appendix,
        ],
        outline: vec![
            OutlineItem {
                title: "Introduction".into(),
                dest: "intro".into(),
                children: vec![OutlineItem {
                    title: "Contents".into(),
                    dest: "intro".into(),
                    children: Vec::new(),
                }],
            },
            OutlineItem {
                title: "付録".into(),
                dest: "appendix".into(),
                children: Vec::new(),
            },
        ],
        ..Document::default()
    };
    write_fixture_files(
        directory,
        "navigation",
        &doc,
        r#"{
  "pages": [[], [], [], [], []],
  "links": [
    ["https://example.test/a(b)\\c?q=é", "https://example.test/a(b)\\c?q=é", null],
    [], [], [], ["mailto:reader@example.test"]
  ],
  "outline": ["Introduction", "Contents", "付録"],
  "page_labels": ["Intro", "Intro", "3", "4", "付録"]
}
"#,
    )
}

fn write_fixture_files(
    directory: &FilePath,
    name: &str,
    doc: &Document,
    json: &str,
) -> Result<(), Box<dyn Error>> {
    let output = write(doc, &WriteOptions::default())?;
    fs::write(directory.join(format!("{name}.pdf")), output.bytes)?;
    fs::write(directory.join(format!("{name}.json")), json)?;
    Ok(())
}

fn write_fixture(
    directory: &FilePath,
    name: &str,
    doc: &Document,
    probes: &[Probe],
    expectation: TextExpectation<'_>,
) -> Result<(), Box<dyn Error>> {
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
    if let Some(floor) = expectation.native_floor {
        let native = format!("{name}.native.ppm");
        write_native(&doc.pages[0], &directory.join(&native))?;
        write!(json, ", \"native\": {native:?}, \"floor\": {floor}")?;
    }
    json.push_str("}\n");
    write_fixture_files(directory, name, doc, &json)
}

fn write_native(page: &Page, path: &FilePath) -> Result<(), Box<dyn Error>> {
    let mut pixmap = Pixmap::new(page.width.ceil() as u32, page.height.ceil() as u32)
        .ok_or("invalid native page size")?;
    pixmap.fill(tiny_skia::Color::WHITE);
    rasterize_ops(&mut pixmap, &page.ops, Transform::identity())?;
    let mut ppm = format!("P6\n{} {}\n255\n", pixmap.width(), pixmap.height()).into_bytes();
    for pixel in pixmap.data().as_chunks::<4>().0 {
        ppm.extend_from_slice(&pixel[..3]);
    }
    fs::write(path, ppm)?;
    Ok(())
}

fn rasterize_ops(
    pixmap: &mut Pixmap,
    ops: &[Op],
    mut transform: Transform,
) -> Result<(), Box<dyn Error>> {
    for op in ops {
        match op {
            Op::Transform(Affine([a, b, c, d, e, f])) => {
                transform = transform.pre_concat(Transform::from_row(*a, *b, *c, *d, *e, *f));
            }
            Op::FillPath { path, rule, paint } => {
                let mut builder = PathBuilder::new();
                for segment in &path.0 {
                    match *segment {
                        PathSeg::MoveTo(p) => builder.move_to(p.x, p.y),
                        PathSeg::LineTo(p) => builder.line_to(p.x, p.y),
                        PathSeg::CubicTo(a, b, p) => builder.cubic_to(a.x, a.y, b.x, b.y, p.x, p.y),
                        PathSeg::Close => builder.close(),
                    }
                }
                let path = builder.finish().ok_or("invalid native fill path")?;
                let rule = match rule {
                    FillRule::NonZero => tiny_skia::FillRule::Winding,
                    FillRule::EvenOdd => tiny_skia::FillRule::EvenOdd,
                };
                pixmap.fill_path(&path, &native_paint(paint)?, rule, transform, None);
            }
            Op::Group { opacity, ops } => {
                let mut layer = Pixmap::new(pixmap.width(), pixmap.height())
                    .ok_or("invalid native group size")?;
                rasterize_ops(&mut layer, ops, transform)?;
                pixmap.draw_pixmap(
                    0,
                    0,
                    layer.as_ref(),
                    &PixmapPaint {
                        opacity: opacity.clamp(0.0, 1.0),
                        ..PixmapPaint::default()
                    },
                    Transform::identity(),
                    None,
                );
            }
            _ => return Err("unsupported native raster operation".into()),
        }
    }
    Ok(())
}

fn native_paint(paint: &Paint) -> Result<tiny_skia::Paint<'static>, Box<dyn Error>> {
    let color = |Color { r, g, b, a }| tiny_skia::Color::from_rgba8(r, g, b, a);
    let point = |Point { x, y }| tiny_skia::Point::from_xy(x, y);
    let stops = |stops: &[GradientStop]| {
        stops
            .iter()
            .map(|stop| tiny_skia::GradientStop::new(stop.offset, color(stop.color)))
            .collect()
    };
    let shader = match paint {
        Paint::Solid(solid) => Some(Shader::SolidColor(color(*solid))),
        Paint::Linear(gradient) => tiny_skia::LinearGradient::new(
            point(gradient.start),
            point(gradient.end),
            stops(&gradient.stops),
            SpreadMode::Pad,
            Transform::identity(),
        ),
        Paint::Radial(gradient) => tiny_skia::RadialGradient::new(
            point(gradient.start),
            gradient.start_radius,
            point(gradient.end),
            gradient.end_radius,
            stops(&gradient.stops),
            SpreadMode::Pad,
            Transform::identity(),
        ),
        _ => return Err("unsupported native raster paint".into()),
    }
    .ok_or("invalid native raster paint")?;
    Ok(tiny_skia::Paint {
        shader,
        anti_alias: true,
        ..tiny_skia::Paint::default()
    })
}
