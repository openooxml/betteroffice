use std::io::Read;
use std::sync::Arc;

use flate2::read::ZlibDecoder;
use ooxml_pdf::{
    Color, Dash, Document, FillRule, Font, FontId, GlyphRun, GradientStop, ImageId, LineCap,
    LineJoin, LinearGradient, Op, Page, Paint, Path, PathSeg, PdfError, Point, Rect, Stroke,
    TextMode, Warning, WarningKind, WriteOptions, write,
};

const RED: Color = Color {
    r: 255,
    g: 0,
    b: 0,
    a: 255,
};
const BLUE: Color = Color {
    r: 0,
    g: 0,
    b: 255,
    a: 255,
};

fn document(ops: Vec<Op>) -> Document {
    Document {
        pages: vec![Page {
            width: 120.0,
            height: 80.0,
            label: None,
            ops,
            artifacts: Vec::new(),
        }],
        fonts: Vec::new(),
        images: Vec::new(),
        outline: Vec::new(),
        lang: None,
        metadata: None,
    }
}

fn path() -> Path {
    Path(vec![
        PathSeg::MoveTo(Point { x: 2.0, y: 3.0 }),
        PathSeg::LineTo(Point { x: 12.0, y: 3.0 }),
        PathSeg::LineTo(Point { x: 12.0, y: 13.0 }),
        PathSeg::Close,
    ])
}

fn fill(paint: Paint) -> Op {
    Op::FillPath {
        path: path(),
        rule: FillRule::NonZero,
        paint,
    }
}

fn position(bytes: &[u8], needle: &[u8]) -> Option<usize> {
    bytes
        .windows(needle.len())
        .position(|window| window == needle)
}

fn streams(mut bytes: &[u8]) -> Vec<String> {
    let mut streams = Vec::new();
    while let Some(header) = position(bytes, b"\nstream\n") {
        let data = &bytes[header + b"\nstream\n".len()..];
        let length_start = bytes[..header]
            .windows(b"/Length ".len())
            .rposition(|window| window == b"/Length ")
            .unwrap()
            + b"/Length ".len();
        let length_end = bytes[length_start..]
            .iter()
            .position(|byte| !byte.is_ascii_digit())
            .unwrap()
            + length_start;
        let length: usize = std::str::from_utf8(&bytes[length_start..length_end])
            .unwrap()
            .parse()
            .unwrap();
        let mut content = String::new();
        ZlibDecoder::new(&data[..length])
            .read_to_string(&mut content)
            .unwrap();
        streams.push(content);
        assert!(data[length..].starts_with(b"\nendstream"));
        bytes = &data[length + b"\nendstream".len()..];
    }
    streams
}

fn file_id(bytes: &[u8]) -> &[u8] {
    let start = bytes
        .windows(b"/ID [".len())
        .rposition(|window| window == b"/ID [")
        .unwrap()
        + b"/ID [".len();
    let end = position(&bytes[start..], b"\n").unwrap() + start;
    &bytes[start..end]
}

#[test]
fn writes_two_pages_with_their_own_media_boxes_and_model_coordinates() {
    let mut doc = document(vec![fill(Paint::Solid(RED))]);
    doc.pages.push(Page {
        width: 70.0,
        height: 90.0,
        label: None,
        ops: Vec::new(),
        artifacts: Vec::new(),
    });
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert!(output.bytes.starts_with(b"%PDF-"));
    for value in [
        "/Count 2",
        "/MediaBox [0 0 120 80]",
        "/MediaBox [0 0 70 90]",
    ] {
        assert!(position(&output.bytes, value.as_bytes()).is_some());
    }
    let content = streams(&output.bytes);
    assert_eq!(content.len(), 2);
    assert!(content[0].starts_with("1 0 0 -1 0 80 cm\n"));
    assert!(content[0].contains("2 3 m\n12 3 l\n"));
    assert!(content[1].starts_with("1 0 0 -1 0 90 cm"));
}

#[test]
fn writes_identical_bytes_and_ids_for_identical_content() {
    let doc = document(vec![fill(Paint::Solid(RED))]);
    let opts = WriteOptions::default();
    let first = write(&doc, &opts).unwrap();
    assert_eq!(first, write(&doc, &opts).unwrap());
    let second = write(&document(vec![fill(Paint::Solid(BLUE))]), &opts).unwrap();
    assert_ne!(file_id(&first.bytes), file_id(&second.bytes));
}

#[test]
fn alpha_fill_deduplicates_resources_and_marks_the_page_transparent() {
    let paint = Paint::Solid(Color { a: 128, ..RED });
    let doc = document(vec![
        fill(paint.clone()),
        fill(paint),
        fill(Paint::Solid(BLUE)),
    ]);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert_eq!(
        output
            .bytes
            .windows(4)
            .filter(|bytes| *bytes == b"/ca ")
            .count(),
        1
    );
    for value in ["/Group <<", "/S /Transparency", "/CS /DeviceRGB"] {
        assert!(position(&output.bytes, value.as_bytes()).is_some());
    }
    let content = streams(&output.bytes);
    assert_eq!(
        content[0]
            .lines()
            .filter(|line| line.ends_with(" gs"))
            .count(),
        2
    );
    assert_eq!(content[0].lines().filter(|line| *line == "q").count(), 2);
    assert_eq!(content[0].lines().filter(|line| *line == "Q").count(), 2);
}

#[test]
fn writes_nested_isolated_forms_and_closes_saved_states() {
    let inner = Op::Group {
        opacity: 0.5,
        ops: vec![Op::PushState, fill(Paint::Solid(RED))],
    };
    let doc = document(vec![
        Op::PushState,
        Op::Group {
            opacity: 0.75,
            ops: vec![inner],
        },
    ]);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    for value in [
        "/Subtype /Form",
        "/BBox [0 0 120 80]",
        "/S /Transparency",
        "/I true",
    ] {
        assert!(position(&output.bytes, value.as_bytes()).is_some());
    }
    let content = streams(&output.bytes);
    assert_eq!(content.len(), 3);
    assert!(content[0].contains(" Do\n"));
    assert!(content[1].contains(" Do\n"));
    assert!(content[2].contains("1 0 0 rg\n"));
    for stream in content {
        assert_eq!(
            stream.lines().filter(|line| *line == "q").count(),
            stream.lines().filter(|line| *line == "Q").count()
        );
    }
}

#[test]
fn writes_even_odd_clip_and_stroke_attributes() {
    let doc = document(vec![
        Op::Clip {
            path: path(),
            rule: FillRule::EvenOdd,
        },
        Op::StrokePath {
            path: path(),
            stroke: Stroke {
                width: 2.0,
                cap: LineCap::Round,
                join: LineJoin::Bevel,
                miter_limit: 4.0,
                dash: Some(Dash {
                    array: vec![3.0, 2.0],
                    offset: 1.0,
                }),
            },
            paint: Paint::Solid(BLUE),
        },
    ]);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let content = streams(&output.bytes);
    for value in [
        "W*\nn",
        "0 0 1 RG",
        "2 w",
        "1 J",
        "2 j",
        "4 M",
        "[3 2] 1 d",
        "\nS",
    ] {
        assert!(content[0].contains(value), "missing {value:?}");
    }
}

#[test]
fn gradients_warn_and_paint_the_first_stop() {
    let gradient = Paint::Linear(LinearGradient {
        start: Point { x: 0.0, y: 0.0 },
        end: Point { x: 20.0, y: 20.0 },
        stops: vec![
            GradientStop {
                offset: 0.0,
                color: RED,
            },
            GradientStop {
                offset: 1.0,
                color: BLUE,
            },
        ],
    });
    let doc = document(vec![fill(gradient.clone()), fill(gradient)]);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert_eq!(
        output.warnings,
        vec![Warning {
            page: Some(0),
            kind: WarningKind::OpUnsupported
        }]
    );
    assert!(streams(&output.bytes)[0].contains("1 0 0 rg"));
}

#[test]
fn glyph_runs_and_document_features_warn_once_per_scope() {
    let run = Op::GlyphRun(GlyphRun {
        font: FontId(0),
        size: 12.0,
        origin: Point { x: 4.0, y: 20.0 },
        glyphs: Vec::new(),
        clusters: Vec::new(),
        text: "a".into(),
        level: 0,
        paint: Paint::Solid(RED),
        mode: TextMode::Fill,
        reading_index: 0,
    });
    let mut doc = document(vec![run.clone(), run]);
    doc.fonts.push(Font {
        data: Arc::from(&[][..]),
        index: 0,
        coords: Vec::new(),
    });
    doc.lang = Some("en".into());
    doc.pages[0].label = Some("A".into());
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert_eq!(output.warnings.len(), 2);
    for page in [Some(0), None] {
        assert!(output.warnings.contains(&Warning {
            page,
            kind: WarningKind::OpUnsupported
        }));
    }
    assert!(!streams(&output.bytes)[0].contains("BT"));
}

#[test]
fn rejects_nonfinite_coordinates_and_out_of_range_images() {
    let nan = Op::Dest {
        name: "nan".into(),
        point: Point {
            x: f32::NAN,
            y: 0.0,
        },
    };
    let image = Op::Image {
        image: ImageId(0),
        rect: Rect {
            x: 0.0,
            y: 0.0,
            width: 1.0,
            height: 1.0,
        },
        opacity: 1.0,
        alt: None,
    };
    for op in [nan, image] {
        assert!(matches!(
            write(&document(vec![op]), &WriteOptions::default().max_bytes(0)),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn rejects_stray_pops_in_their_own_scope() {
    for ops in [
        vec![Op::PopState],
        vec![
            Op::PushState,
            Op::Group {
                opacity: 1.0,
                ops: vec![Op::PopState],
            },
        ],
    ] {
        assert!(matches!(
            write(&document(ops), &WriteOptions::default()),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn enforces_output_and_page_scratch_limits() {
    let mut doc = document(vec![fill(Paint::Solid(RED))]);
    assert_eq!(
        write(&doc, &WriteOptions::default().max_bytes(100)),
        Err(PdfError::MaxBytesExceeded { limit: 100 })
    );
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let limit = streams(&output.bytes)[0].len() as u64;
    assert_eq!(
        write(&doc, &WriteOptions::default().max_memory(limit - 1)),
        Err(PdfError::MemoryBudgetExceeded { limit: limit - 1 })
    );
    doc.pages.push(doc.pages[0].clone());
    assert!(write(&doc, &WriteOptions::default().max_memory(limit)).is_ok());
}

#[test]
fn omits_info_and_creation_date_without_metadata() {
    let output = write(&document(Vec::new()), &WriteOptions::default()).unwrap();
    assert!(position(&output.bytes, b"/Info").is_none());
    assert!(position(&output.bytes, b"/CreationDate").is_none());
}
