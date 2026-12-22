use super::*;
use std::io::Cursor;

#[test]
fn png_encodes_demultiplied_rgba() {
    let mut pixmap = Pixmap::new(2, 1).unwrap();
    pixmap.fill(Color::from_rgba8(20, 100, 200, 128));
    let expected = pixmap.clone().take_demultiplied();
    let encoded = encode_png(pixmap, 2, 1).unwrap();
    let mut reader = png::Decoder::new(Cursor::new(encoded)).read_info().unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    assert_eq!((info.width, info.height), (2, 1));
    assert_eq!(info.color_type, png::ColorType::Rgba);
    assert_eq!(&pixels[..info.buffer_size()], expected.as_slice());
}

#[test]
fn png_rejects_invalid_dimensions() {
    assert!(encode_png(Pixmap::new(1, 1).unwrap(), 0, 1).is_err());
}

#[test]
fn png_size_requires_a_complete_ihdr() {
    let png = encode_png(Pixmap::new(2, 1).unwrap(), 2, 1).unwrap();
    assert_eq!(png_size(&png), Some((2, 1)));
    assert_eq!(png_size(&png[..24]), None);
    let mut header = png[..33].to_vec();
    header[12..16].copy_from_slice(b"IDAT");
    assert_eq!(png_size(&header), None);
    header[12..16].copy_from_slice(b"IHDR");
    header[11] = 12;
    assert_eq!(png_size(&header), None);
}

#[test]
fn png_size_rejects_invalid_color_and_bit_depth_pairs() {
    let mut header = encode_png(Pixmap::new(1, 1).unwrap(), 1, 1).unwrap();
    for (color, depth) in [
        (0, 3),
        (1, 8),
        (2, 4),
        (3, 16),
        (4, 2),
        (5, 8),
        (6, 4),
        (7, 8),
    ] {
        header[24] = depth;
        header[25] = color;
        assert_eq!(png_size(&header), None, "color {color}, depth {depth}");
    }
}

#[test]
fn crop_rejects_rectangles_outside_the_image() {
    let png = encode_png(Pixmap::new(2, 1).unwrap(), 2, 1).unwrap();
    for (x, y, width, height) in [
        (1, 0, 2, 1),
        (0, 1, 1, 1),
        (u32::MAX, 0, 1, 1),
        (0, 0, 0, 1),
    ] {
        assert!(crop_png(&png, x, y, width, height).is_err());
    }
}

#[test]
fn crop_rejects_non_rgba_pngs() {
    let mut png = Vec::new();
    let mut encoder = png::Encoder::new(&mut png, 1, 1);
    encoder.set_color(png::ColorType::Rgb);
    encoder
        .write_header()
        .unwrap()
        .write_image_data(&[0; 3])
        .unwrap();
    assert!(crop_png(&png, 0, 0, 1, 1).is_err());
}

#[test]
fn crop_rejects_a_huge_rgba_surface_before_allocating_pixels() {
    let png = encode_png(Pixmap::new(1, 1).unwrap(), 1, 1).unwrap();
    let mut oversized = Vec::new();
    let mut encoder = png::Encoder::new(&mut oversized, 32_768, 32_768);
    encoder.set_color(png::ColorType::Rgba);
    drop(encoder.write_header().unwrap());
    oversized.truncate(33);
    oversized.extend_from_slice(&png[33..]);

    assert_eq!(
        crop_png(&oversized, 0, 0, 1, 1),
        Err("source image exceeds the crop size limits".to_owned())
    );
}

#[test]
fn crop_rejects_malformed_and_oversized_headers_before_decoding() {
    let png = encode_png(Pixmap::new(1, 1).unwrap(), 1, 1).unwrap();
    let mut malformed = png[..33].to_vec();
    malformed[12..16].copy_from_slice(b"IDAT");
    assert_eq!(
        crop_png(&malformed, 0, 0, 1, 1),
        Err("invalid PNG header".to_owned())
    );

    let width = 16_385;
    let png = encode_png(Pixmap::new(width, 1).unwrap(), width, 1).unwrap();
    assert_eq!(
        crop_png(&png, 0, 0, 1, 1),
        Err("source image exceeds the crop size limits".to_owned())
    );

    let mut oversized = Vec::new();
    let mut encoder = png::Encoder::new(&mut oversized, 4097, 4096);
    encoder.set_color(png::ColorType::Rgba);
    drop(encoder.write_header().unwrap());
    assert_eq!(
        crop_png(&oversized, 0, 0, 1, 1),
        Err("source image exceeds the crop size limits".to_owned())
    );
}

#[test]
fn hex_preserves_short_and_alpha_forms() {
    for (hex, rgba) in [
        ("abc", [170, 187, 204, 255]),
        ("aBcD", [170, 187, 204, 221]),
        ("123456", [18, 52, 86, 255]),
        ("12345678", [18, 52, 86, 120]),
        ("+f0000", [15, 0, 0, 255]),
    ] {
        assert_eq!(parse_hex_rgba(hex), Some(rgba));
        assert_eq!(
            parse_hex_color(hex),
            Some(Color::from_rgba8(rgba[0], rgba[1], rgba[2], rgba[3]))
        );
    }
    for hex in ["", "12", "12345", "ggg", "#fff", "ffffffgg", "é1234"] {
        assert_eq!(parse_hex_rgba(hex), None);
        assert_eq!(parse_hex_color(hex), None);
    }
}

#[test]
fn css_preserves_channel_rounding_and_grammar() {
    for (value, expected) in [
        ("#abc", Color::from_rgba8(170, 187, 204, 255)),
        ("#abcd", Color::from_rgba8(170, 187, 204, 221)),
        ("#12345678", Color::from_rgba8(18, 52, 86, 120)),
        ("TrAnSpArEnT", Color::TRANSPARENT),
        ("rgb(100%, 0%, 20%)", Color::from_rgba8(255, 0, 51, 255)),
        ("rgb(-1, 300, 1.5)", Color::from_rgba8(0, 255, 2, 255)),
        ("rgba(1, 2, 3, 0.5)", Color::from_rgba8(1, 2, 3, 128)),
        ("rgba(1, 2, 3, 20%)", Color::from_rgba8(1, 2, 3, 51)),
    ] {
        assert_eq!(parse_css_color(value), Ok(expected));
    }
    for value in [
        "red",
        " rgb(1,2,3)",
        "RGB(1,2,3)",
        "rgb(1 2 3)",
        "rgba(1,2,3)",
        "#ggg",
    ] {
        assert_eq!(parse_css_color(value), Err(format!("bad color: {value}")));
    }
}

#[test]
fn geometry_maps_every_point_in_command_order() {
    let commands = [
        GeometryPathCommand::Move { x: 0.1, y: 0.2 },
        GeometryPathCommand::Line { x: 0.3, y: 0.4 },
        GeometryPathCommand::Quad {
            cpx: 0.5,
            cpy: 0.6,
            x: 0.7,
            y: 0.8,
        },
        GeometryPathCommand::Cubic {
            cp1x: 0.9,
            cp1y: 1.0,
            cp2x: 1.1,
            cp2y: 1.2,
            x: 1.3,
            y: 1.4,
        },
        GeometryPathCommand::Close,
    ];
    let mut mapped = Vec::new();
    let path = path_from_commands(&commands, |x, y| {
        mapped.push((x, y));
        (7.0 + x as f32 * 31.0, 11.0 + y as f32 * 43.0)
    })
    .unwrap();
    assert_eq!(
        mapped,
        vec![
            (0.1, 0.2),
            (0.3, 0.4),
            (0.5, 0.6),
            (0.7, 0.8),
            (0.9, 1.0),
            (1.1, 1.2),
            (1.3, 1.4)
        ]
    );
    let expected = mapped
        .iter()
        .map(|&(x, y)| tiny_skia::Point::from_xy(7.0 + x as f32 * 31.0, 11.0 + y as f32 * 43.0))
        .collect::<Vec<_>>();
    assert_eq!(path.points(), expected.as_slice());
    assert_eq!(segment_kinds(&path), "MLQCZ");
}

#[test]
fn geometry_preserves_empty_and_non_finite_results() {
    let cast = |x, y| (x as f32, y as f32);
    assert!(path_from_commands(&[], cast).is_none());
    assert!(path_from_commands(&[GeometryPathCommand::Move { x: 0.0, y: 0.0 }], cast).is_none());
    for value in [f64::NAN, f64::INFINITY, f64::MAX] {
        let commands = [
            GeometryPathCommand::Move { x: 0.0, y: 0.0 },
            GeometryPathCommand::Line { x: value, y: 1.0 },
        ];
        assert!(path_from_commands(&commands, cast).is_none());
        let mut calls = 0;
        let result = try_path_from_commands(&commands, |x, y| {
            calls += 1;
            let (x, y) = (x as f32, y as f32);
            if x.is_finite() && y.is_finite() {
                Ok((x, y))
            } else {
                Err("non-finite")
            }
        });
        assert_eq!(result.unwrap_err(), "non-finite");
        assert_eq!(calls, 2);
    }
    assert!(
        try_path_from_commands(&[], |_, _| Err::<(f32, f32), _>("unused"))
            .unwrap()
            .is_none()
    );
}

#[test]
fn outline_preserves_all_commands() {
    let commands = [
        PathCmd::MoveTo { x: 1.0, y: 2.0 },
        PathCmd::LineTo { x: 3.0, y: 4.0 },
        PathCmd::QuadTo {
            cx: 5.0,
            cy: 6.0,
            x: 7.0,
            y: 8.0,
        },
        PathCmd::CubicTo {
            c1x: 9.0,
            c1y: 10.0,
            c2x: 11.0,
            c2y: 12.0,
            x: 13.0,
            y: 14.0,
        },
        PathCmd::Close,
    ];
    let path = outline_path(&commands).unwrap();
    let coordinates = path.points().iter().map(|p| (p.x, p.y)).collect::<Vec<_>>();
    assert_eq!(
        coordinates,
        vec![
            (1.0, 2.0),
            (3.0, 4.0),
            (5.0, 6.0),
            (7.0, 8.0),
            (9.0, 10.0),
            (11.0, 12.0),
            (13.0, 14.0)
        ]
    );
    assert!(segment_kinds(&path).ends_with('Z'));
}

#[test]
fn outline_preserves_empty_and_non_finite_results() {
    assert!(outline_path(&[]).is_none());
    assert!(outline_path(&[PathCmd::MoveTo { x: 0.0, y: 0.0 }]).is_none());
    assert!(
        outline_path(&[
            PathCmd::MoveTo { x: 0.0, y: 0.0 },
            PathCmd::LineTo {
                x: f32::NAN,
                y: 1.0
            },
        ])
        .is_none()
    );
}

#[test]
fn premultiply_preserves_alpha_and_trailing_bytes() {
    let mut pixels = [255, 128, 1, 128, 1, 2, 3, 0, 10, 20, 30, 255, 99];
    premultiply_rgba(&mut pixels);
    assert_eq!(pixels, [128, 64, 1, 128, 0, 0, 0, 0, 10, 20, 30, 255, 99]);
    premultiply_rgba(&mut []);
    let mut short = [1, 2, 3];
    premultiply_rgba(&mut short);
    assert_eq!(short, [1, 2, 3]);
}

#[test]
fn clip_preserves_intersection_and_non_finite_behavior() {
    let rect = |x, y, w, h| RasterRect { x, y, w, h };
    assert_eq!(
        clipped_to_target(rect(-2.0, 3.0, 10.0, 20.0), 5, 10),
        Some(rect(0.0, 3.0, 5.0, 7.0))
    );
    for clip in [
        rect(10.0, 0.0, 1.0, 1.0),
        rect(0.0, 0.0, 0.0, 1.0),
        rect(0.0, 0.0, -1.0, 1.0),
        rect(f32::INFINITY, 0.0, 1.0, 1.0),
    ] {
        assert_eq!(clipped_to_target(clip, 10, 10), None);
    }
    assert_eq!(clipped_to_target(rect(0.0, 0.0, 1.0, 1.0), 0, 10), None);
    assert_eq!(
        clipped_to_target(rect(f32::NAN, 0.0, 1.0, 1.0), 10, 10),
        Some(rect(0.0, 0.0, 10.0, 1.0))
    );
}

fn segment_kinds(path: &tiny_skia::Path) -> String {
    path.segments()
        .map(|segment| match segment {
            tiny_skia::PathSegment::MoveTo(_) => 'M',
            tiny_skia::PathSegment::LineTo(_) => 'L',
            tiny_skia::PathSegment::QuadTo(..) => 'Q',
            tiny_skia::PathSegment::CubicTo(..) => 'C',
            tiny_skia::PathSegment::Close => 'Z',
        })
        .collect()
}

fn tiny_png() -> Vec<u8> {
    let mut pixmap = Pixmap::new(2, 2).unwrap();
    pixmap.fill(Color::from_rgba8(0, 0, 255, 255));
    encode_png(pixmap, 2, 2).unwrap()
}

#[test]
fn a_png_without_its_end_chunk_gets_one() {
    let whole = tiny_png();
    assert!(whole.ends_with(PNG_END));
    let cut = &whole[..whole.len() - PNG_END.len()];
    assert_eq!(png_with_end(cut).as_ref(), whole.as_slice());
}

#[test]
fn other_streams_come_back_as_they_were() {
    let whole = tiny_png();
    let cut_inside_a_chunk = &whole[..whole.len() - PNG_END.len() - 3];
    let header_only = &whole[..33];
    for bytes in [&whole[..], cut_inside_a_chunk, header_only, b"GIF89a", b""] {
        assert!(matches!(png_with_end(bytes), std::borrow::Cow::Borrowed(_)));
    }
}

fn move_to(x: f64, y: f64) -> GeometryPathCommand {
    GeometryPathCommand::Move { x, y }
}

fn line_to(x: f64, y: f64) -> GeometryPathCommand {
    GeometryPathCommand::Line { x, y }
}

fn path_of(commands: &[GeometryPathCommand]) -> Path {
    path_from_commands(commands, |x, y| (x as f32, y as f32)).unwrap()
}

/// Alpha of the commands on a 100 px square under `transform`.
fn painted(
    commands: &[GeometryPathCommand],
    stroke: Option<f32>,
    transform: tiny_skia::Transform,
) -> Vec<u8> {
    let mut pixmap = Pixmap::new(100, 100).unwrap();
    let path = path_of(commands);
    let mut paint = tiny_skia::Paint::default();
    paint.set_color(Color::BLACK);
    paint.anti_alias = true;
    let mut target = pixmap.as_mut();
    if let Some(width) = stroke {
        let stroke = tiny_skia::Stroke {
            width,
            ..Default::default()
        };
        stroke_path(&mut target, &path, &paint, &stroke, transform, None);
    } else {
        let rule = tiny_skia::FillRule::Winding;
        fill_path(&mut target, &path, &paint, rule, transform, None);
    }
    pixmap.pixels().iter().map(|pixel| pixel.alpha()).collect()
}

/// Far points round to whole pixels or worse, so an edge may shift a little:
/// up to a quarter of a pixel's coverage.
fn assert_same_paint(
    far: &[GeometryPathCommand],
    near: &[GeometryPathCommand],
    strokes: &[Option<f32>],
    label: &str,
) {
    let turned = tiny_skia::Transform::from_rotate_at(180.0, 50.0, 50.0);
    let flipped = tiny_skia::Transform::from_row(-2.0, 0.0, 0.0, 2.0, 150.0, -50.0);
    let transforms = [tiny_skia::Transform::identity(), turned, flipped];
    for stroke in strokes {
        for transform in transforms {
            let (far, near) = (
                painted(far, *stroke, transform),
                painted(near, *stroke, transform),
            );
            assert!(near.iter().any(|alpha| *alpha > 0), "{label}: empty");
            let off = far
                .iter()
                .zip(&near)
                .filter(|(far, near)| far.abs_diff(**near) > 64)
                .count();
            assert_eq!(off, 0, "{label}: pixels off, {stroke:?} {transform:?}");
        }
    }
}

const FAR: [f64; 6] = [
    536_870_912.0,
    2_147_483_000.0,
    2_147_483_520.0,
    2_147_483_648.0,
    2_863_311_530.0,
    1.0e12,
];

#[test]
fn far_points_keep_the_slope_of_the_visible_edge() {
    for far in FAR {
        for (dx, dy) in [(1.0, 0.5), (0.5, 1.0), (1.0, 1.0), (1.0, 0.0)] {
            for sign in [1.0, -1.0] {
                let shape = |reach: f64| {
                    [
                        move_to(50.0, 50.0),
                        line_to(50.0 + sign * dx * reach, 50.0 + sign * dy * reach),
                        line_to(50.0 - sign * dy * reach, 50.0 + sign * dx * reach),
                        GeometryPathCommand::Close,
                    ]
                };
                let label = format!("{far} along {dx},{dy} sign {sign}");
                let strokes = [None, Some(3.0)];
                assert_same_paint(&shape(far), &shape(1024.0), &strokes, &label);
            }
        }
    }
}

#[test]
fn an_edge_between_two_far_points_still_crosses_the_canvas() {
    for far in FAR {
        let shape = |reach: f64| {
            [
                move_to(-reach, -reach * 0.5),
                line_to(reach, reach * 0.5),
                line_to(-reach, reach * 0.5),
                GeometryPathCommand::Close,
            ]
        };
        assert_same_paint(&shape(far), &shape(1024.0), &[None], &far.to_string());
    }
}

#[test]
fn a_far_open_path_fills_along_its_implicit_closing_edge() {
    for far in FAR {
        let line = path_of(&[move_to(0.0, 0.0), line_to(far, far * 0.5)]);
        let mut mask = tiny_skia::Mask::new(100, 100).unwrap();
        let identity = tiny_skia::Transform::identity();
        if let Some((path, placed)) = fill_geometry(&line, identity) {
            mask.fill_path(&path, tiny_skia::FillRule::Winding, true, placed);
        }
        assert!(mask.data().iter().all(|alpha| *alpha == 0), "{far}");
        let shape = |reach: f64| {
            [
                move_to(50.0, 50.0),
                line_to(50.0, 50.0 + reach),
                line_to(50.0 + reach, 50.0 + reach * 0.5),
                move_to(10.0, 10.0),
                line_to(30.0, 10.0),
                line_to(10.0, 30.0),
            ]
        };
        assert_same_paint(&shape(far), &shape(1024.0), &[None], &far.to_string());
    }
}

#[test]
fn a_far_curve_keeps_its_bend_on_the_canvas() {
    // On the canvas all three trace y = 4 sqrt(x); the near one stops at 1024.
    let (reach, rise) = (2.0_f64.powi(48), 2.0_f64.powi(25));
    let near = [
        move_to(0.0, 0.0),
        GeometryPathCommand::Quad {
            cpx: 0.0,
            cpy: 64.0,
            x: 1024.0,
            y: 128.0,
        },
        line_to(1024.0, 0.0),
        GeometryPathCommand::Close,
    ];
    let quad = [
        move_to(0.0, 0.0),
        GeometryPathCommand::Quad {
            cpx: 0.0,
            cpy: rise,
            x: reach,
            y: 0.0,
        },
        GeometryPathCommand::Close,
    ];
    let cubic = [
        move_to(0.0, 0.0),
        GeometryPathCommand::Cubic {
            cp1x: 0.0,
            cp1y: rise * 2.0 / 3.0,
            cp2x: reach / 3.0,
            cp2y: rise * 2.0 / 3.0,
            x: reach,
            y: 0.0,
        },
        GeometryPathCommand::Close,
    ];
    assert_same_paint(&quad, &near, &[None], "quad");
    assert_same_paint(&cubic, &near, &[None], "cubic");
}

#[test]
fn a_far_line_fills_nothing() {
    for reach in [2.0_f64.powi(49), 2.0_f64.powi(80), 2.0_f64.powi(127)] {
        let line = path_of(&[move_to(10.0, 10.0), line_to(reach, reach)]);
        let mut pixmap = Pixmap::new(100, 100).unwrap();
        let (paint, rule) = (tiny_skia::Paint::default(), tiny_skia::FillRule::Winding);
        let identity = tiny_skia::Transform::identity();
        fill_path(&mut pixmap.as_mut(), &line, &paint, rule, identity, None);
        assert!(pixmap.data().iter().all(|byte| *byte == 0), "{reach}");
    }
}

#[test]
fn thin_lines_between_far_points_are_drawn_as_tiny_skia_draws_them() {
    let diagonal = [move_to(-4.0e8, -4.0e8), line_to(4.0e8, 4.0e8)];
    let alpha = painted(&diagonal, Some(0.75), tiny_skia::Transform::identity());
    assert!((0..100).all(|at| alpha[at * 101] > 0));
}

#[test]
fn a_stroke_wider_than_the_integer_range_covers_the_canvas() {
    let line = [move_to(10.0, 10.0), line_to(10.0, 90.0)];
    for width in [5.0e8, 2.0e9, 4_294_967_296.0] {
        let alpha = painted(&line, Some(width), tiny_skia::Transform::identity());
        assert!(alpha[50 * 100..51 * 100].iter().all(|alpha| *alpha == 255));
    }
}

#[test]
fn a_transform_that_is_not_finite_draws_nothing() {
    let commands = [
        move_to(0.0, 0.0),
        GeometryPathCommand::Quad {
            cpx: 5.0,
            cpy: 5.0,
            x: 0.0,
            y: 4.0e8,
        },
    ];
    for bad in [f32::NAN, f32::INFINITY] {
        let transform = tiny_skia::Transform::from_row(1.0, 0.0, 0.0, 1.0, bad, 0.0);
        assert!(painted(&commands, None, transform).iter().all(|a| *a == 0));
    }
}

#[test]
fn a_curve_with_a_point_that_is_not_a_number_is_not_split_forever() {
    let mut builder = PathBuilder::new();
    builder.move_to(f32::NAN, 0.0);
    builder.quad_to(0.0, 4.0e8, 0.0, 1.0);
    if let Some(path) = builder.finish() {
        assert!(fill_geometry(&path, tiny_skia::Transform::identity()).is_none());
    }
}

#[test]
fn a_turned_stroke_just_past_a_hairline_reaches_far() {
    let line = [move_to(300.0, 300.0), line_to(-3.0e9, 300.0)];
    let turned = tiny_skia::Transform::from_rotate_at(30.0, 300.0, 300.0);
    for step in 0..40 {
        let width = 1.0 / 1.116_025_4 * (1.0 + step as f32 * 1.0e-6 - 2.0e-5);
        painted(&line, Some(width), turned);
    }
}

#[test]
fn far_coordinates_never_panic() {
    let values = (20..128).flat_map(|power| {
        let value = f64::from(2.0_f32.powi(power));
        [value - 1.0, value, value * 1.4, -value, 100.0 - value]
    });
    for value in values {
        for (x, y) in [
            (value, 60.0),
            (60.0, value),
            (value, value),
            (value, -value),
        ] {
            let commands = [
                move_to(10.0, 10.0),
                line_to(90.0, 10.0),
                line_to(x, y),
                line_to(10.0, 90.0),
                GeometryPathCommand::Cubic {
                    cp1x: x,
                    cp1y: 5.0,
                    cp2x: 5.0,
                    cp2y: y,
                    x: 10.0,
                    y: 20.0,
                },
                GeometryPathCommand::Close,
            ];
            for scale in [0.25, 1.0, 4.0, 2112.0] {
                let transform = tiny_skia::Transform::from_scale(scale, scale);
                for stroke in [None, Some(2.0 / scale), Some(2.0)] {
                    painted(&commands, stroke, transform);
                }
            }
        }
    }
}

#[test]
fn a_gradient_on_a_far_shape_stays_in_place() {
    let mut paint = tiny_skia::Paint::default();
    let stops = vec![
        tiny_skia::GradientStop::new(0.0, Color::BLACK),
        tiny_skia::GradientStop::new(1.0, Color::WHITE),
    ];
    paint.shader = tiny_skia::LinearGradient::new(
        tiny_skia::Point::from_xy(0.0, 0.0),
        tiny_skia::Point::from_xy(50.0, 0.0),
        stops,
        tiny_skia::SpreadMode::Pad,
        tiny_skia::Transform::identity(),
    )
    .unwrap();
    let render = |reach: f64| {
        let path = path_of(&[
            move_to(0.0, 0.0),
            line_to(reach, 0.0),
            line_to(reach, 100.0),
            line_to(0.0, 100.0),
            GeometryPathCommand::Close,
        ]);
        let mut pixmap = Pixmap::new(100, 100).unwrap();
        let transform = tiny_skia::Transform::from_scale(2.0, 2.0);
        let rule = tiny_skia::FillRule::Winding;
        fill_path(&mut pixmap.as_mut(), &path, &paint, rule, transform, None);
        pixmap.take()
    };
    assert_eq!(render(4.0e9), render(1024.0));
}

#[test]
fn a_path_in_range_is_filled_as_it_is() {
    let path = path_of(&[
        move_to(0.0, 0.0),
        line_to(134_217_000.0, 0.0),
        line_to(0.0, 100.0),
    ]);
    let transform = tiny_skia::Transform::from_scale(-2.0, 2.0);
    let (same, placed) = fill_geometry(&path, transform).unwrap();
    assert!(matches!(same, std::borrow::Cow::Borrowed(_)));
    assert_eq!(placed, transform);
}
