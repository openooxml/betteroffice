use std::{fs, io::Read, path::Path as FilePath};

use flate2::read::ZlibDecoder;
use ooxml_pdf::{
    Affine, Cluster, Color, Document, FillRule, Font, FontId, Glyph, GlyphRun, GradientStop,
    LineCap, LineJoin, LinearGradient, Op, Page, Paint, Path, PathSeg, PdfError, PdfOutput, Point,
    RadialGradient, Stroke, TextMode, Warning, WarningKind, WriteOptions, write,
};

const RED: Color = Color {
    r: 255,
    g: 0,
    b: 0,
    a: 255,
};
const GREEN: Color = Color {
    r: 0,
    g: 255,
    b: 0,
    a: 255,
};
const BLUE: Color = Color {
    r: 0,
    g: 0,
    b: 255,
    a: 255,
};
const START: Point = Point { x: 2.0, y: 3.0 };
const END: Point = Point { x: 12.0, y: 13.0 };

fn stops(values: &[(f32, Color)]) -> Vec<GradientStop> {
    values
        .iter()
        .map(|&(offset, color)| GradientStop { offset, color })
        .collect()
}

fn linear(values: &[(f32, Color)]) -> Paint {
    Paint::Linear(LinearGradient {
        start: START,
        end: END,
        stops: stops(values),
    })
}

fn path() -> Path {
    Path(vec![
        PathSeg::MoveTo(START),
        PathSeg::LineTo(Point {
            x: END.x,
            y: START.y,
        }),
        PathSeg::LineTo(END),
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

fn stroke() -> Stroke {
    Stroke {
        width: 2.0,
        cap: LineCap::Butt,
        join: LineJoin::Miter,
        miter_limit: 4.0,
        dash: None,
    }
}

fn document(ops: Vec<Op>) -> Document {
    Document {
        pages: vec![Page {
            width: 120.0,
            height: 80.0,
            label: None,
            ops,
            artifacts: Vec::new(),
        }],
        ..Document::default()
    }
}

fn render(ops: Vec<Op>) -> PdfOutput {
    write(&document(ops), &WriteOptions::default()).unwrap()
}

fn glyph_run(paint: Paint, mode: TextMode) -> Op {
    Op::GlyphRun(GlyphRun {
        font: FontId(0),
        size: 18.0,
        origin: END,
        glyphs: vec![Glyph {
            id: 34,
            x: 0.0,
            y: 0.0,
            advance: 12.0,
        }],
        clusters: vec![Cluster {
            glyphs: 0..1,
            text: 0..1,
        }],
        text: "A".into(),
        level: 0,
        paint,
        mode,
        reading_index: 0,
    })
}

fn base_font() -> Font {
    Font {
        data: fs::read(
            FilePath::new(env!("CARGO_MANIFEST_DIR"))
                .join("../base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf"),
        )
        .unwrap()
        .into(),
        index: 0,
        coords: Vec::new(),
    }
}

fn stream_after(bytes: &[u8], marker: &str) -> String {
    let start = if marker.is_empty() {
        0
    } else {
        bytes
            .windows(marker.len())
            .position(|window| window == marker.as_bytes())
            .unwrap()
    };
    let header = start
        + bytes[start..]
            .windows(8)
            .position(|w| w == b"\nstream\n")
            .unwrap();
    let header_text = String::from_utf8_lossy(&bytes[..header]);
    let dict = header_text.rsplit_once(" obj\n").unwrap().1;
    let length: usize = dict
        .rsplit_once("/Length ")
        .unwrap()
        .1
        .split_whitespace()
        .next()
        .unwrap()
        .parse()
        .unwrap();
    let data = &bytes[header + 8..][..length];
    let mut content = String::new();
    if dict.contains("/FlateDecode") {
        ZlibDecoder::new(data).read_to_string(&mut content).unwrap();
    } else {
        content = String::from_utf8(data.to_vec()).unwrap();
    }
    content
}

#[test]
fn axial_pattern_paints_fills_strokes_and_text() {
    let paint = linear(&[(0.0, RED), (1.0, BLUE)]);
    let mut doc = document(vec![
        fill(paint.clone()),
        Op::StrokePath {
            path: path(),
            stroke: stroke(),
            paint: paint.clone(),
        },
        glyph_run(paint, TextMode::FillStroke(stroke())),
    ]);
    doc.fonts.push(base_font());
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert!(output.warnings.is_empty(), "{:?}", output.warnings);
    let content = stream_after(&output.bytes, "");
    for (space, color) in [("cs", "scn"), ("CS", "SCN")] {
        let usage = format!("/Pattern {space}\n/");
        assert_eq!(content.matches(&usage).count(), 2);
        assert_eq!(content.matches(&format!(" {color}\n")).count(), 2);
    }
    assert!(content.contains("2 Tr\n"));
    let pdf = String::from_utf8_lossy(&output.bytes);
    for key in [
        "/Pattern <<",
        "/PatternType 2",
        "/ShadingType 2",
        "/ColorSpace /DeviceRGB",
        "/Matrix [1 0 0 -1 0 80]",
        "/Coords [2 3 12 13]",
        "/Extend [true true]",
        "/FunctionType 2",
        "/C0 [1 0 0]",
        "/C1 [0 0 1]",
        "/N 1",
    ] {
        assert!(pdf.contains(key), "missing {key}");
    }
    assert!(!pdf.contains("/FunctionType 3"));
    assert_eq!(pdf.matches("/PatternType 2").count(), 1);
}

#[test]
fn radial_pattern_uses_two_circles() {
    let output = render(vec![fill(Paint::Radial(RadialGradient {
        start: START,
        start_radius: 1.0,
        end: END,
        end_radius: 8.0,
        stops: stops(&[(0.0, RED), (1.0, BLUE)]),
    }))]);
    assert!(output.warnings.is_empty());
    assert!(stream_after(&output.bytes, "").contains(" scn\n"));
    let pdf = String::from_utf8_lossy(&output.bytes);
    for key in [
        "/ShadingType 3",
        "/Coords [2 3 1 12 13 8]",
        "/Extend [true true]",
    ] {
        assert!(pdf.contains(key), "missing {key}");
    }
}

#[test]
fn stitches_sorted_clamped_stops_and_pads_ends() {
    type StitchingCase<'a> = (&'a [(f32, Color)], &'a str, usize);
    let cases: &[StitchingCase<'_>] = &[
        (&[(1.5, BLUE), (0.5, GREEN), (-1.0, RED)], "0.5", 2),
        (&[(0.75, BLUE), (0.25, RED)], "0.25 0.75", 3),
        (&[(0.5, RED), (0.5, BLUE)], "0.5", 2),
        (&[(0.0, RED), (0.5, RED), (0.5, BLUE)], "0.5", 2),
    ];
    for &(values, bounds, segments) in cases {
        let output = render(vec![fill(linear(values))]);
        assert!(output.warnings.is_empty());
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert_eq!(pdf.matches("/FunctionType 3").count(), 1);
        assert_eq!(pdf.matches("/FunctionType 2").count(), segments);
        assert!(pdf.contains(&format!("/Bounds [{bounds}]")));
        assert!(pdf.contains(&format!("/Encode [{}]", "0 1 ".repeat(segments).trim_end())));
        assert!(pdf.contains("/C0 [1 0 0]"));
        assert!(pdf.contains("/C1 [0 0 1]"));
    }
}

#[test]
fn coincident_stops_use_a_solid_color() {
    for (values, color) in [
        ([(0.0, RED), (0.0, BLUE)], "0 0 1"),
        ([(1.0, RED), (1.0, BLUE)], "1 0 0"),
        ([(-1.0, RED), (-0.5, BLUE)], "0 0 1"),
        ([(2.0, BLUE), (1.5, RED)], "1 0 0"),
    ] {
        let output = render(vec![fill(linear(&values))]);
        assert!(output.warnings.is_empty());
        let pdf = String::from_utf8_lossy(&output.bytes);
        for key in ["/Pattern", "/FunctionType", "/Bounds"] {
            assert!(!pdf.contains(key), "unexpected {key} for {values:?}");
        }
        assert!(stream_after(&output.bytes, "").contains(&format!("{color} rg\n")));
    }
}

#[test]
fn hard_end_stops_use_one_exponential_function() {
    for (values, unused, c0, c1) in [
        ([(0.0, RED), (0.0, GREEN), (1.0, BLUE)], 0, "0 1 0", "0 0 1"),
        ([(0.0, RED), (1.0, GREEN), (1.0, BLUE)], 2, "1 0 0", "0 1 0"),
    ] {
        for alpha in [255, 0] {
            let mut values = values;
            values[unused].1.a = alpha;
            let output = render(vec![fill(linear(&values))]);
            assert!(output.warnings.is_empty());
            let pdf = String::from_utf8_lossy(&output.bytes);
            assert_eq!(pdf.matches("/FunctionType 2").count(), 1);
            for key in ["/FunctionType 3", "/Bounds", "/SMask", "/Group"] {
                assert!(!pdf.contains(key), "unexpected {key} for {values:?}");
            }
            assert!(pdf.contains(&format!("/C0 [{c0}]")));
            assert!(pdf.contains(&format!("/C1 [{c1}]")));
        }
    }
}

#[test]
fn hard_end_stops_use_the_same_colors_in_the_alpha_function() {
    let output = render(vec![fill(linear(&[
        (0.0, RED),
        (0.0, Color { a: 0, ..GREEN }),
        (1.0, BLUE),
        (1.0, Color { a: 0, ..RED }),
    ]))]);
    assert!(output.warnings.is_empty());
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/FunctionType 2").count(), 2);
    assert!(!pdf.contains("/FunctionType 3"));
    assert!(!pdf.contains("/Bounds"));
    for key in [
        "/SMask <<",
        "/C0 [0 1 0]",
        "/C1 [0 0 1]",
        "/C0 [0]",
        "/C1 [1]",
    ] {
        assert!(pdf.contains(key), "missing {key}");
    }
}

#[test]
fn alpha_stops_use_a_scoped_luminosity_mask_inside_a_group() {
    let paint = linear(&[(0.0, Color { a: 0, ..RED }), (1.0, BLUE)]);
    let mut doc = document(vec![fill(paint.clone()), fill(Paint::Solid(GREEN))]);
    let group_page = document(vec![Op::Group {
        opacity: 0.5,
        ops: vec![fill(paint), fill(Paint::Solid(GREEN))],
    }]);
    doc.pages.extend(group_page.pages);
    let output = write(&doc, &WriteOptions::default()).unwrap();
    assert!(output.warnings.is_empty());
    let pdf = String::from_utf8_lossy(&output.bytes);
    let page = pdf.split("/Type /Page\n").nth(1).unwrap();
    let page = page.split("endobj").next().unwrap();
    assert!(page.contains("/Group <<"));
    assert!(page.contains("/CS /DeviceRGB"));
    assert!(page.contains("/ExtGState <<"));
    assert!(page.contains("/Pattern <<"));
    for key in [
        "/SMask <<",
        "/S /Luminosity",
        "/G ",
        "/CS /DeviceGray",
        "/ColorSpace /DeviceGray",
        "/Shading <<",
        "/ca 0.5",
        "/C0 [0]",
        "/C1 [1]",
    ] {
        assert!(pdf.contains(key), "missing {key}");
    }
    assert_eq!(pdf.matches("/SMask <<").count(), 1);
    assert_eq!(pdf.matches("/Coords [2 3 12 13]").count(), 2);
    let form = stream_after(&output.bytes, "/CS /DeviceGray");
    assert!(form.contains(" sh\n"));
    let content = stream_after(&output.bytes, "/Type /Page\n");
    assert!(content.contains("q\n/SM"));
    assert!(content.contains("\nf\nQ\n0 1 0 rg\n"));
    assert!(pdf.contains("/Matrix [1 0 0 1 0 0]"));
}

#[test]
fn reuses_shading_across_transforms_and_patterns_across_pages() {
    let paint = linear(&[(0.0, RED), (1.0, BLUE)]);
    let mut doc = document(vec![
        fill(paint.clone()),
        Op::PushState,
        Op::Transform(Affine([2.0, 0.0, 0.0, 3.0, 4.0, 5.0])),
        Op::Transform(Affine([1.0, 0.0, 0.0, 1.0, 6.0, 7.0])),
        fill(paint.clone()),
        Op::PopState,
        fill(linear(&[(1.0, BLUE), (0.0, RED)])),
        fill(paint),
    ]);
    doc.pages.push(doc.pages[0].clone());
    let output = write(&doc, &WriteOptions::default()).unwrap();
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/PatternType 2").count(), 2);
    assert_eq!(pdf.matches("/Pattern <<").count(), 2);
    assert_eq!(pdf.matches("/ShadingType 2").count(), 1);
    assert_eq!(pdf.matches("/FunctionType 2").count(), 1);
    assert!(pdf.contains("/Matrix [1 0 0 -1 0 80]"));
    assert!(pdf.contains("/Matrix [2 0 0 -3 16 54]"));
}

#[test]
fn degenerate_geometry_uses_last_sorted_stop_and_warns() {
    let values = &[(0.5, GREEN), (1.0, BLUE), (0.0, RED)];
    for paint in [
        Paint::Linear(LinearGradient {
            start: START,
            end: START,
            stops: stops(values),
        }),
        Paint::Radial(RadialGradient {
            start: START,
            start_radius: 0.0,
            end: END,
            end_radius: 0.0,
            stops: stops(values),
        }),
        Paint::Radial(RadialGradient {
            start: START,
            start_radius: 4.0,
            end: START,
            end_radius: 4.0,
            stops: stops(values),
        }),
    ] {
        let output = render(vec![fill(paint)]);
        assert_eq!(
            output.warnings,
            vec![Warning {
                page: Some(0),
                kind: WarningKind::OpUnsupported,
            }]
        );
        assert!(stream_after(&output.bytes, "").contains("0 0 1 rg\n"));
        assert!(!String::from_utf8_lossy(&output.bytes).contains("/Pattern"));
    }
}

#[test]
fn unrepresentable_pattern_matrix_uses_last_sorted_stop_and_warns() {
    let scales: &[&[f32]] = &[&[1e-25, 1e-25], &[1e-23], &[1e20], &[1e20, 1e20]];
    for &scales in scales {
        let mut ops: Vec<_> = scales
            .iter()
            .map(|&scale| Op::Transform(Affine([scale, 0.0, 0.0, scale, 0.0, 0.0])))
            .collect();
        ops.push(fill(linear(&[(1.0, BLUE), (0.0, RED)])));
        let output = render(ops);
        assert_eq!(
            output.warnings,
            vec![Warning {
                page: Some(0),
                kind: WarningKind::OpUnsupported,
            }],
            "scale chain {scales:?}"
        );
        assert!(stream_after(&output.bytes, "").contains("0 0 1 rg\n"));
        assert!(!String::from_utf8_lossy(&output.bytes).contains("/Pattern"));
    }
}

#[test]
fn single_stop_is_solid_without_a_warning() {
    let output = render(vec![fill(linear(&[(0.25, BLUE)]))]);
    assert!(output.warnings.is_empty());
    assert!(stream_after(&output.bytes, "").contains("0 0 1 rg\n"));
    assert!(!String::from_utf8_lossy(&output.bytes).contains("/Pattern"));
}

#[test]
fn rejects_negative_radial_radii_before_writing() {
    let values = &[(0.0, RED), (1.0, BLUE)];
    let radial = |end, start_radius, end_radius, values: &[(f32, Color)]| {
        Paint::Radial(RadialGradient {
            start: START,
            start_radius,
            end,
            end_radius,
            stops: stops(values),
        })
    };
    let mut invisible = document(vec![glyph_run(
        radial(END, 2.0, -1.0, values),
        TextMode::Invisible,
    )]);
    invisible.fonts.push(base_font());
    let paint = radial(END, -1.0, 2.0, values);
    for (doc, opts) in [
        (
            document(vec![fill(radial(END, -1.0, 2.0, &[]))]),
            WriteOptions::default(),
        ),
        (
            document(vec![fill(radial(END, -1.0, 2.0, &values[..1]))]),
            WriteOptions::default(),
        ),
        (
            document(vec![fill(radial(START, -1.0, -1.0, values))]),
            WriteOptions::default(),
        ),
        (invisible, WriteOptions::default()),
        (
            document(vec![fill(paint)]),
            WriteOptions::default().max_bytes(0),
        ),
    ] {
        assert_eq!(
            write(&doc, &opts),
            Err(PdfError::InvalidDocument(
                "negative radial gradient radius".into()
            ))
        );
    }
}

#[test]
fn rejects_nonfinite_gradient_inputs() {
    for paint in [
        linear(&[(0.0, RED), (f32::NAN, BLUE)]),
        Paint::Linear(LinearGradient {
            start: START,
            end: Point {
                x: f32::INFINITY,
                ..END
            },
            stops: stops(&[(0.0, RED), (1.0, BLUE)]),
        }),
        Paint::Radial(RadialGradient {
            start: START,
            start_radius: f32::NEG_INFINITY,
            end: END,
            end_radius: 10.0,
            stops: stops(&[(0.0, RED), (1.0, BLUE)]),
        }),
    ] {
        assert!(matches!(
            write(&document(vec![fill(paint)]), &WriteOptions::default()),
            Err(PdfError::InvalidDocument(_))
        ));
    }
}

#[test]
fn charges_distinct_gradients_and_reuses_identical_gradients() {
    let limit = 512 * 1024;
    let options = WriteOptions::default().max_memory(limit);
    let values = &[(0.0, RED), (1.0, BLUE)];
    let distinct = document(
        (0..5_000)
            .map(|x| {
                fill(Paint::Linear(LinearGradient {
                    start: START,
                    end: Point { x: x as f32, ..END },
                    stops: stops(values),
                }))
            })
            .collect(),
    );
    assert_eq!(
        write(&distinct, &options),
        Err(PdfError::MemoryBudgetExceeded { limit })
    );
    let repeated = document(vec![fill(linear(values)); 5_000]);
    let output = write(&repeated, &options).unwrap();
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/PatternType 2").count(), 1);
    assert_eq!(pdf.matches("/ShadingType 2").count(), 1);
    assert_eq!(pdf.matches("/FunctionType 2").count(), 1);
    assert_eq!(
        stream_after(&output.bytes, "").matches(" scn\n").count(),
        5_000
    );

    let limit = output.bytes.len() as u64 - 1;
    assert_eq!(
        write(&repeated, &WriteOptions::default().max_bytes(limit)),
        Err(PdfError::MaxBytesExceeded { limit })
    );
}

#[test]
fn skips_a_gradient_under_a_singular_transform_without_a_warning() {
    for affine in [[0.0; 6], [1.0, 2.0, 2.0, 4.0, 10.0, 5.0]] {
        let output = render(vec![
            Op::Transform(Affine(affine)),
            fill(linear(&[(0.0, RED), (1.0, BLUE)])),
        ]);
        assert!(output.warnings.is_empty(), "{affine:?}");
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert!(!pdf.contains("/Pattern"), "{affine:?}");
        assert!(
            !stream_after(&output.bytes, "").contains(" rg\n"),
            "{affine:?}"
        );
    }
}

#[test]
fn interior_stops_with_equal_outer_colours_are_solid() {
    let cases: &[&[(f32, Color)]] = &[
        &[(0.5, RED), (0.5, RED)],
        &[(0.5, RED), (0.5, GREEN), (0.5, RED)],
    ];
    for values in cases {
        let output = render(vec![fill(linear(values))]);
        assert!(output.warnings.is_empty());
        let pdf = String::from_utf8_lossy(&output.bytes);
        assert!(!pdf.contains("/Pattern"), "{values:?}");
        assert!(stream_after(&output.bytes, "").contains("1 0 0 rg\n"));
    }
}
