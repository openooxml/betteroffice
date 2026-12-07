use std::hash::Hash;
use std::io::Read;
use std::sync::Arc;

use flate2::read::ZlibDecoder;
use ooxml_pdf::{
    Affine, Color, Dash, Document, FillRule, Font, FontId, GlyphRun, GradientStop, ImageId,
    LineCap, LineJoin, LinearGradient, Metadata, Op, Page, Paint, Path, PathSeg, PdfError, Point,
    Rect, Stroke, TextMode, Warning, WarningKind, WriteOptions, write,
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

fn group(opacity: f32, ops: Vec<Op>) -> Op {
    Op::Group { opacity, ops }
}

fn stroke() -> Stroke {
    Stroke {
        width: 2.0,
        cap: LineCap::Round,
        join: LineJoin::Bevel,
        miter_limit: 4.0,
        dash: Some(Dash {
            array: vec![3.0, 2.0],
            offset: 1.0,
        }),
    }
}

fn position(bytes: &[u8], needle: &[u8]) -> Option<usize> {
    bytes
        .windows(needle.len())
        .position(|window| window == needle)
}

struct StreamObject<'a> {
    dictionary: &'a str,
    content: String,
}

fn stream_objects(mut bytes: &[u8]) -> Vec<StreamObject<'_>> {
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
        let dictionary_start = bytes[..header]
            .windows(b" obj\n".len())
            .rposition(|window| window == b" obj\n")
            .unwrap()
            + b" obj\n".len();
        streams.push(StreamObject {
            dictionary: std::str::from_utf8(&bytes[dictionary_start..header]).unwrap(),
            content,
        });
        assert!(data[length..].starts_with(b"\nendstream"));
        bytes = &data[length + b"\nendstream".len()..];
    }
    streams
}

fn streams(bytes: &[u8]) -> Vec<String> {
    stream_objects(bytes)
        .into_iter()
        .map(|stream| stream.content)
        .collect()
}

fn object<'a>(bytes: &'a [u8], reference: &str) -> &'a [u8] {
    let header = format!("\n{reference} obj\n");
    let start = position(bytes, header.as_bytes()).unwrap() + header.len();
    let end = position(&bytes[start..], b"\nendobj").unwrap() + start;
    &bytes[start..end]
}

fn resource_reference<'a>(dictionary: &'a str, category: &str, name: &str) -> &'a str {
    let (_, resources) = dictionary.split_once("/Resources <<").unwrap();
    let (_, entries) = resources.split_once(category).unwrap();
    let (entries, _) = entries.split_once(">>").unwrap();
    let entry = format!("{name} ");
    let reference = entries
        .lines()
        .find_map(|line| line.trim().strip_prefix(entry.as_str()))
        .unwrap();
    reference.strip_suffix(" R").unwrap()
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
    let path = "2 3 m\n12 3 l\n12 13 l\nh\nf\n";
    let translucent = format!("q\n/GS1 gs\n1 0 0 rg\n{path}Q\n");
    assert_eq!(
        content[0],
        format!("1 0 0 -1 0 80 cm\n{translucent}{translucent}0 0 1 rg\n{path}")
    );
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
    let streams = stream_objects(&output.bytes);
    let page = std::str::from_utf8(object(&output.bytes, "3 0")).unwrap();
    assert_eq!(streams.len(), 3);
    let mut parent = page;
    let mut reset_refs = Vec::new();
    for pair in streams.windows(2) {
        let name = pair[0]
            .content
            .lines()
            .find_map(|line| line.strip_suffix(" Do"))
            .unwrap();
        let reference = resource_reference(parent, "/XObject <<", name);
        let form = pair[1].dictionary;
        assert!(object(&output.bytes, reference).starts_with(form.as_bytes()));
        for value in ["/Subtype /Form", "/BBox [0 0 120 80]"] {
            assert!(form.contains(value));
        }
        let (_, group) = form.split_once("/Group <<").unwrap();
        let (group, _) = group.split_once(">>").unwrap();
        assert!(group.contains("/S /Transparency"));
        assert!(group.contains("/I true"));
        let reset_name = pair[1]
            .content
            .lines()
            .next()
            .unwrap()
            .strip_suffix(" gs")
            .unwrap();
        let reset = resource_reference(form, "/ExtGState <<", reset_name);
        let reset_state = std::str::from_utf8(object(&output.bytes, reset)).unwrap();
        assert!(reset_state.lines().any(|line| line.trim() == "/ca 1"));
        assert!(reset_state.lines().any(|line| line.trim() == "/CA 1"));
        reset_refs.push(reset);
        parent = form;
    }
    assert_eq!(reset_refs[0], reset_refs[1]);
    assert!(streams[2].content.contains("1 0 0 rg\n"));
    for StreamObject { content, .. } in streams {
        assert_eq!(
            content.lines().filter(|line| *line == "q").count(),
            content.lines().filter(|line| *line == "Q").count()
        );
    }
}

#[test]
fn group_bounds_follow_concatenated_transforms_and_restored_states() {
    let negative_path = Path(vec![
        PathSeg::MoveTo(Point { x: -18.0, y: 3.0 }),
        PathSeg::LineTo(Point { x: -8.0, y: 3.0 }),
        PathSeg::LineTo(Point { x: -8.0, y: 13.0 }),
        PathSeg::Close,
    ]);
    let doc = document(vec![
        Op::PushState,
        Op::Transform(Affine([1.0, 0.0, 0.0, 1.0, 40.0, 0.0])),
        Op::Transform(Affine([2.0, 0.0, 0.0, 1.0, 0.0, 0.0])),
        group(
            0.5,
            vec![
                Op::FillPath {
                    path: negative_path,
                    rule: FillRule::NonZero,
                    paint: Paint::Solid(RED),
                },
                Op::Transform(Affine([1.0, 0.0, 1.0, 1.0, 0.0, 0.0])),
                group(0.5, Vec::new()),
            ],
        ),
        group(0.5, Vec::new()),
        Op::PopState,
        group(0.5, Vec::new()),
    ]);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let streams = stream_objects(&output.bytes);
    assert_eq!(streams.len(), 5);
    for (stream, bounds) in streams[1..].iter().zip([
        "/BBox [-20 0 40 80]",
        "/BBox [-100 0 40 80]",
        "/BBox [-20 0 40 80]",
        "/BBox [0 0 120 80]",
    ]) {
        assert!(stream.dictionary.contains(bounds));
    }
    assert!(streams[1].content.contains("-18 3 m\n-8 3 l\n-8 13 l\n"));
}

#[test]
fn skips_singular_groups_and_still_validates_their_children() {
    let transform = Op::Transform(Affine([1.0, 2.0, 2.0, 4.0, 10.0, 5.0]));
    let doc = document(vec![
        transform.clone(),
        group(0.5, vec![fill(Paint::Solid(RED))]),
    ]);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert_eq!(streams(&output.bytes).len(), 1);
    assert!(position(&output.bytes, b"/XObject").is_none());
    assert!(matches!(
        write(
            &document(vec![transform, group(0.5, vec![Op::PopState])]),
            &WriteOptions::default(),
        ),
        Err(PdfError::InvalidDocument(_))
    ));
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
            stroke: stroke(),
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
fn rejects_paths_that_do_not_start_with_a_move() {
    let point = Point { x: 2.0, y: 3.0 };
    for segment in [
        PathSeg::LineTo(point),
        PathSeg::CubicTo(point, point, point),
        PathSeg::Close,
    ] {
        let doc = document(vec![Op::Clip {
            path: Path(vec![segment, PathSeg::MoveTo(point)]),
            rule: FillRule::NonZero,
        }]);
        assert!(matches!(
            write(&doc, &WriteOptions::default()),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn rejects_invalid_stroke_geometry_and_dash_patterns() {
    for stroke in [
        Stroke {
            width: -1.0,
            ..stroke()
        },
        Stroke {
            miter_limit: 0.5,
            ..stroke()
        },
        Stroke {
            dash: Some(Dash {
                array: vec![1.0, -0.5],
                offset: 0.0,
            }),
            ..stroke()
        },
        Stroke {
            dash: Some(Dash {
                array: vec![0.0, -0.0],
                offset: 0.0,
            }),
            ..stroke()
        },
        Stroke {
            dash: Some(Dash {
                array: vec![1.0],
                offset: f32::INFINITY,
            }),
            ..stroke()
        },
    ] {
        let doc = document(vec![Op::StrokePath {
            path: path(),
            stroke,
            paint: Paint::Solid(RED),
        }]);
        assert!(matches!(
            write(&doc, &WriteOptions::default()),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn bounds_group_and_graphics_state_nesting() {
    let opts = WriteOptions::default();
    let mut groups = Vec::new();
    for _ in 0..64 {
        groups = vec![group(1.0, groups)];
    }
    let mut doc = document(groups);
    assert!(write(&doc, &opts).is_ok());
    doc.pages[0].ops = vec![group(1.0, std::mem::take(&mut doc.pages[0].ops))];
    assert!(matches!(
        write(&doc, &opts),
        Err(PdfError::InvalidDocument(_))
    ));

    doc.pages[0].ops = vec![Op::PushState; 1024];
    assert!(write(&doc, &opts).is_ok());
    doc.pages[0].ops.push(Op::PushState);
    assert!(matches!(
        write(&doc, &opts),
        Err(PdfError::InvalidDocument(_))
    ));

    doc.pages[0].ops.truncate(1023);
    doc.pages[0].ops.push(group(1.0, vec![Op::PushState]));
    assert!(write(&doc, &opts).is_ok());
    doc.pages[0].ops.insert(0, Op::PushState);
    assert!(matches!(
        write(&doc, &opts),
        Err(PdfError::InvalidDocument(_))
    ));
}

#[test]
fn enforces_output_and_retained_memory_limits() {
    let doc = document(vec![fill(Paint::Solid(RED))]);
    assert_eq!(
        write(&doc, &WriteOptions::default().max_bytes(100)),
        Err(PdfError::MaxBytesExceeded { limit: 100 })
    );
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let limit = output.bytes.len() as u64 - 1;
    assert_eq!(
        write(&doc, &WriteOptions::default().max_memory(limit)),
        Err(PdfError::MemoryBudgetExceeded { limit })
    );
    assert!(write(&doc, &WriteOptions::default().max_memory(limit + 1)).is_ok());
}

#[test]
fn charges_nested_streams_alongside_preceding_pdf_output() {
    let ops = vec![fill(Paint::Solid(RED)); 4096];
    let mut doc = document(vec![group(0.75, vec![group(0.5, ops)])]);
    doc.pages.insert(0, document(Vec::new()).pages.remove(0));
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let streams = streams(&output.bytes);
    let limit = streams[1..].iter().map(String::len).sum::<usize>() as u64 + 64;
    assert_eq!(
        write(&doc, &WriteOptions::default().max_memory(limit)),
        Err(PdfError::MemoryBudgetExceeded { limit })
    );
}

#[test]
fn charges_compressed_copies_while_appending_streams() {
    let doc = document(vec![fill(Paint::Solid(RED)); 4096]);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let streams = stream_objects(&output.bytes);
    let compressed_size: usize = streams[0]
        .dictionary
        .lines()
        .find_map(|line| line.trim().strip_prefix("/Length "))
        .unwrap()
        .parse()
        .unwrap();
    let page_end = position(&output.bytes, b"\n2 0 obj\n").unwrap() + 1;
    let peak = (streams[0].content.len() + page_end + compressed_size) as u64;
    let limit = peak - 16;
    assert_eq!(
        write(&doc, &WriteOptions::default().max_memory(limit)),
        Err(PdfError::MemoryBudgetExceeded { limit })
    );
    assert!(write(&doc, &WriteOptions::default().max_memory(peak + 16)).is_ok());
}

#[test]
fn charges_metadata_strings_alongside_serialized_output() {
    let mut doc = document(Vec::new());
    let title = "A".repeat(4096);
    let title_bytes = title.len() as u64;
    doc.metadata = Some(Metadata {
        title: Some(title),
        ..Metadata::default()
    });
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let limit = output.bytes.len() as u64 + title_bytes - 1;
    assert_eq!(
        write(&doc, &WriteOptions::default().max_memory(limit)),
        Err(PdfError::MemoryBudgetExceeded { limit })
    );
}

#[test]
fn canonicalizes_signed_zero_in_numbers_and_alpha_resources() {
    let make_doc = |zero| {
        document(vec![
            Op::Transform(Affine([1.0, zero, zero, 1.0, zero, zero])),
            Op::StrokePath {
                path: Path(vec![PathSeg::MoveTo(Point { x: zero, y: zero })]),
                stroke: Stroke {
                    width: zero,
                    dash: Some(Dash {
                        array: vec![1.0, zero],
                        offset: zero,
                    }),
                    ..stroke()
                },
                paint: Paint::Solid(RED),
            },
            group(zero, Vec::new()),
            group(0.0, Vec::new()),
        ])
    };
    let opts = WriteOptions::default();
    let output = write(&make_doc(-0.0), &opts).unwrap();
    assert_eq!(output, write(&make_doc(0.0), &opts).unwrap());
    let content = streams(&output.bytes);
    assert!(content[0].contains("1 0 0 1 0 0 cm\n"));
    let uses: Vec<_> = content[0]
        .lines()
        .filter(|line| line.ends_with(" gs"))
        .collect();
    assert_eq!(uses.len(), 2);
    assert_eq!(uses[0], uses[1]);
}

#[test]
fn writes_info_dates_and_includes_info_in_the_file_id() {
    let opts = WriteOptions::default();
    let mut doc = document(Vec::new());
    let without_info = write(&doc, &opts).unwrap();
    doc.metadata = Some(Metadata {
        title: Some("Example".into()),
        ..Metadata::default()
    });
    let first = write(&doc, &opts).unwrap();
    assert!(position(&first.bytes, b"/Title (Example)").is_some());
    assert_ne!(file_id(&first.bytes), file_id(&without_info.bytes));
    doc.metadata.as_mut().unwrap().title = Some("Another".into());
    let second = write(&doc, &opts).unwrap();
    assert_ne!(file_id(&first.bytes), file_id(&second.bytes));

    for (date, encoded) in [
        ("2024-02-29", "D:20240229)"),
        ("2026-01-01T12:00", "D:202601011200)"),
        ("2026-01-01T12:00:00Z", "D:20260101120000Z)"),
        ("2026-01-01T12:00-00:30", "D:20260101110000-01'30"),
        ("2026-01-01T00:45-00:30", "D:20260101011500Z)"),
        ("2026-01-01T12:00+00:30", "D:20260101120000+00'30"),
        ("2026-01-01T12:00:00+02:30", "D:20260101120000+02'30"),
    ] {
        doc.metadata.as_mut().unwrap().creation_date = Some(date.into());
        let output = write(&doc, &opts).unwrap();
        let expected = format!("/CreationDate ({encoded}");
        assert!(
            position(&output.bytes, expected.as_bytes()).is_some(),
            "{date}"
        );
        assert_ne!(file_id(&second.bytes), file_id(&output.bytes));
    }
}

#[test]
fn rejects_dates_outside_the_supported_iso_8601_forms() {
    let mut doc = document(Vec::new());
    doc.metadata = Some(Metadata::default());
    for date in [
        "D:20260101120000Z",
        "2023-02-29",
        "2026-01-01Z",
        "2026-01-01T",
        "2026-01-01T24:00",
        "2026-01-01T12:00:60Z",
        "2026-01-01T12:00:00.5Z",
        "2026-01-01T12:00+02",
        "2026-01-01T12:00+02:60",
        "2026-01-01T12:00-00:00",
        "2026-01-01T12:00Zextra",
        "2026-01-01T12:00é",
    ] {
        doc.metadata.as_mut().unwrap().creation_date = Some(date.into());
        assert!(
            matches!(
                write(&doc, &WriteOptions::default().max_bytes(0)),
                Err(PdfError::InvalidDocument(_))
            ),
            "{date}"
        );
    }
}

#[test]
fn model_values_implement_their_value_traits() {
    fn copy_eq_hash<T: Copy + Eq + Hash>(_: T) {}
    fn eq<T: Eq>(_: Option<T>) {}
    copy_eq_hash(FillRule::NonZero);
    copy_eq_hash(LineCap::Butt);
    copy_eq_hash(LineJoin::Miter);
    copy_eq_hash(RED);
    eq::<Warning>(None);
    eq::<WarningKind>(None);
    eq::<PdfError>(None);
    let mut empty = document(Vec::new());
    empty.pages.clear();
    assert_eq!(Document::default(), empty);
    assert_eq!(Metadata::default().title, None);
}

#[test]
fn omits_info_and_creation_date_without_metadata() {
    let output = write(&document(Vec::new()), &WriteOptions::default()).unwrap();
    assert!(position(&output.bytes, b"/Info").is_none());
    assert!(position(&output.bytes, b"/CreationDate").is_none());
}
