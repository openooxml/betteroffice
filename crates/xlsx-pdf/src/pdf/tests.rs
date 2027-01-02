use super::*;
use image::ImageFormat;
use std::io::Cursor;
use xlsx_render::{
    GeometryPathCommand, GridMeta, HyperlinkRegion, ImageCrop, ImageTurn, PathStroke, PatternType,
};

fn text_command(text: &str, x: f32, y: f32, font_size: f32, clip: DlRect) -> DrawCmd {
    DrawCmd::Text {
        x,
        y,
        text: text.into(),
        font_size,
        color: "#000000".into(),
        clip,
        align: xlsx_render::Align::Left,
        bold: false,
        italic: false,
        underline: false,
        underline_style: None,
        strike: false,
        highlight: None,
        dashed_underline: false,
        font_family: None,
        number_format: None,
        ghost: false,
        chart: false,
        rotation_deg: None,
        rotation_box: None,
        rotation_valign: None,
        stacked: false,
        rtl: false,
        reading_order: None,
        explicit_align: false,
        wrap: None,
        runs: Vec::new(),
    }
}

fn sample_png() -> Vec<u8> {
    vec![
        137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6,
        0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 13, 73, 68, 65, 84, 120, 218, 99, 252, 207, 192, 80,
        15, 0, 4, 133, 1, 128, 132, 169, 140, 33, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
    ]
}

fn crc32(bytes: &[u8]) -> u32 {
    !bytes.iter().fold(!0u32, |crc, &byte| {
        (0..8).fold(crc ^ u32::from(byte), |crc, _| {
            if crc & 1 == 1 {
                (crc >> 1) ^ 0xEDB8_8320
            } else {
                crc >> 1
            }
        })
    })
}

/// A picture past the pixel cap, at 8200 x 4100.
fn large_picture(format: ImageFormat) -> Vec<u8> {
    let (width, height) = (8200, 4100);
    let mut row = vec![0; width / 2];
    row.resize(width, 128);
    let picture = image::GrayImage::from_raw(width as u32, height as u32, row.repeat(height));
    let mut bytes = Vec::new();
    picture
        .unwrap()
        .write_to(&mut Cursor::new(&mut bytes), format)
        .unwrap();
    bytes
}

/// The header of an interlaced PNG past the pixel cap, which no reduction reads.
fn large_interlaced_png() -> Vec<u8> {
    let image = image::GrayImage::from_fn(2, 1, |x, _| image::Luma([if x == 0 { 0 } else { 255 }]));
    let mut png = Vec::new();
    image
        .write_to(&mut Cursor::new(&mut png), ImageFormat::Png)
        .unwrap();
    png[16..20].copy_from_slice(&8200u32.to_be_bytes());
    png[20..24].copy_from_slice(&4100u32.to_be_bytes());
    png[28] = 1;
    let crc = crc32(&png[12..29]);
    png[29..33].copy_from_slice(&crc.to_be_bytes());
    png
}

const PAGE: PageGeometry = PageGeometry {
    width_pt: 120.0,
    height_pt: 60.0,
    px_per_pt: 1.0,
    black_and_white: false,
};

fn frame(commands: Vec<DrawCmd>) -> DisplayList {
    DisplayList {
        width: PAGE.width_pt,
        height: PAGE.height_pt,
        commands,
        grid: GridMeta::default(),
        hyperlinks: Vec::new(),
        charts: Vec::new(),
        pictures: Vec::new(),
        truncated: false,
    }
}

fn paint(frame: &DisplayList) -> Document {
    let fonts = PdfFonts::default();
    let images = ImageMap::new();
    let mut painter = SheetPdfPainter::default();
    painter
        .paint_print_page(frame, PAGE, &[], 0, &fonts, &images)
        .unwrap();
    let (doc, warnings) = painter.finish();
    assert!(warnings.is_empty());
    ooxml_pdf::write(&doc, &Default::default()).unwrap();
    doc
}

fn line(style: Option<&str>, width: f32, rail: Option<f32>) -> DrawCmd {
    DrawCmd::Line {
        x1: 1.25,
        x2: 90.75,
        y1: 10.25,
        y2: 10.25,
        width,
        color: "#123456".into(),
        style: style.map(Into::into),
        rail,
        clip: None,
    }
}

#[test]
fn fill_and_thin_line_keep_fractional_coordinates() {
    let doc = paint(&frame(vec![
        DrawCmd::FillRect {
            x: 2.5,
            y: 1.25,
            w: 12.0,
            h: 4.0,
            color: "#ff0000".into(),
            clip: None,
        },
        line(None, 0.25, None),
    ]));
    let [
        Op::FillPath { path, paint, .. },
        Op::StrokePath { stroke, .. },
    ] = doc.pages[0].ops.as_slice()
    else {
        panic!()
    };
    assert_eq!(*path, rectangle(2.5, 1.25, 12.0, 4.0));
    assert_eq!(*paint, solid(parse_color("#ff0000").unwrap(), false));
    assert_eq!(stroke.width, 0.25);
}

#[test]
fn double_rails_straddle_the_unsnapped_center() {
    let doc = paint(&frame(vec![line(Some("double"), 3.0, Some(0.75))]));
    let ops = &doc.pages[0].ops;
    assert_eq!(ops.len(), 2);
    for (op, y) in ops.iter().zip([9.125, 11.375]) {
        let Op::StrokePath { path, stroke, .. } = op else {
            panic!()
        };
        assert_eq!(stroke.width, 0.75);
        assert_eq!(path.0[0], PathSeg::MoveTo(Point { x: 1.25, y }));
    }
}

#[test]
fn dash_lengths_follow_the_original_pen() {
    let doc = paint(&frame(vec![line(Some("mediumDashDot"), 0.5, None)]));
    let Op::StrokePath { path, stroke, .. } = &doc.pages[0].ops[0] else {
        panic!()
    };
    assert_eq!(stroke.width, 0.5);
    assert_eq!(stroke.dash.as_ref().unwrap().array, [2.0, 1.0, 0.5, 1.0]);
    assert_eq!(path.0[0], PathSeg::MoveTo(Point { x: 1.25, y: 10.25 }));
}

const PAGE_CLIP: DlRect = DlRect {
    x: 0.0,
    y: 0.0,
    w: PAGE.width_pt,
    h: PAGE.height_pt,
};

fn number() -> DrawCmd {
    let mut label = text_command("123.45", 110.0, 28.0, 12.0, PAGE_CLIP);
    if let DrawCmd::Text {
        align,
        number_format,
        ..
    } = &mut label
    {
        *align = xlsx_render::Align::Right;
        *number_format = Some(xlsx_render::NumberFormatLayout {
            left: 10.0,
            width: 100.0,
            parts: Vec::new(),
            general: None,
            overflow: false,
        });
    }
    label
}

#[test]
fn a_pdf_number_uses_the_cell_padding_before_it_turns_into_hashes() {
    let needed = crate::measure_text("123.45", 12.0);
    for (cell_width, shown) in [(needed + 1.0, true), (needed - 1.0, false)] {
        let mut command = number();
        let DrawCmd::Text {
            number_format: Some(layout),
            clip,
            ..
        } = &mut command
        else {
            unreachable!()
        };
        layout.overflow = true;
        layout.left = 4.0;
        layout.width = cell_width - 7.0;
        clip.w = cell_width;
        let doc = paint(&frame(vec![command]));
        let run = doc.pages[0]
            .ops
            .iter()
            .find_map(|op| match op {
                Op::GlyphRun(run) => Some(run),
                _ => None,
            })
            .unwrap();
        if shown {
            assert_eq!(run.text, "123.45");
            assert_eq!(run.glyphs[0].x, 0.0);
        } else {
            assert!(run.text.chars().all(|c| c == '#'), "{}", run.text);
        }
    }
}

#[test]
fn clipping_a_spill_rebases_utf8_clusters_without_moving_glyphs() {
    let width = crate::measure_text("é", 12.0);
    let label = text_command(
        "éééé",
        0.0,
        28.0,
        12.0,
        DlRect {
            x: width,
            w: 2.0 * width,
            ..PAGE_CLIP
        },
    );
    let paint_between = |edges| {
        let mut painter = SheetPdfPainter::default();
        painter.set_spill_edges([(0, edges)].into());
        painter
            .paint_print_page(
                &frame(vec![label.clone()]),
                PAGE,
                &[],
                0,
                &PdfFonts::default(),
                &ImageMap::new(),
            )
            .unwrap();
        painter.finish().0
    };
    let cut_by_neighbours = paint_between([f32::NEG_INFINITY, f32::INFINITY]);
    let Op::GlyphRun(run) = &cut_by_neighbours.pages[0].ops[2] else {
        panic!("missing glyph run")
    };
    assert_eq!(run.text, "éééé");
    let doc = paint_between([width, 3.0 * width]);
    let Op::GlyphRun(run) = &doc.pages[0].ops[2] else {
        panic!("missing glyph run")
    };
    assert_eq!(run.text, "éé");
    assert_eq!(run.clusters[0].text, 0..2);
    assert_eq!(run.clusters[1].text, 2..4);
    assert_eq!(run.glyphs[0].x, width);
    ooxml_pdf::write(&doc, &Default::default()).unwrap();

    let split = 1.5 * width;
    let mut copied = String::new();
    for edges in [[f32::NEG_INFINITY, split], [split, f32::INFINITY]] {
        let doc = paint_between(edges);
        let ops = &doc.pages[0].ops;
        let run = ops.iter().find_map(|op| match op {
            Op::GlyphRun(run) => Some(run),
            _ => None,
        });
        let run = run.expect("missing glyph run");
        let outlines = ops.iter().filter(|op| matches!(op, Op::FillPath { .. }));
        let owned = run.glyphs.iter().any(|g| g.x == width);
        assert_eq!(outlines.count(), usize::from(!owned));
        assert!(run.clusters.iter().all(|cluster| !cluster.text.is_empty()));
        copied.push_str(&run.text);
        ooxml_pdf::write(&doc, &Default::default()).unwrap();
    }
    assert_eq!(copied, "éééé");
}

#[test]
fn right_aligned_pdf_glyphs_use_the_shaped_advances() {
    let frame = frame(vec![number()]);
    let doc = paint(&frame);
    let Op::GlyphRun(run) = &doc.pages[0].ops[2] else {
        panic!("missing glyph run")
    };
    assert_eq!(run.text, "123.45");
    assert_eq!(run.size, 16.0);
    assert_eq!(run.clusters.len(), run.text.len());
    assert_eq!(run.glyphs.len(), run.text.len());
    assert_eq!(run.clusters[3].text, 3..4);
    assert_eq!(
        run.glyphs[0].x,
        110.0 - crate::measure_text(&run.text, 12.0)
    );
    let data = &doc.fonts[run.font.0 as usize].data;
    assert!(!data.is_empty());
}

#[test]
fn rotated_synthetic_styles_and_decorations_keep_paint_order() {
    let mut label = number();
    if let DrawCmd::Text {
        rotation_deg,
        bold,
        italic,
        highlight,
        underline,
        underline_style,
        strike,
        ..
    } = &mut label
    {
        *rotation_deg = Some(30.0);
        *bold = true;
        *italic = true;
        *highlight = Some("#ffee22".into());
        *underline = true;
        *underline_style = Some(xlsx_render::RunUnderline::Double);
        *strike = true;
    }
    let doc = paint(&frame(vec![label]));
    let ops = &doc.pages[0].ops;
    let runs: Vec<_> = ops
        .iter()
        .filter_map(|op| match op {
            Op::GlyphRun(run) => Some(run),
            _ => None,
        })
        .collect();
    assert_eq!(runs.len(), 1);
    assert_eq!(runs[0].text, "123.45");
    assert!(
        runs[0]
            .clusters
            .iter()
            .all(|cluster| !cluster.text.is_empty())
    );
    let TextMode::FillStroke(stroke) = &runs[0].mode else {
        panic!("made-bold run must fill and stroke")
    };
    assert_eq!(stroke.width, runs[0].size * EMBOLDEN_EM_PER_SIDE * 2.0);
    assert_eq!(stroke.join, LineJoin::Round);
    assert_eq!(
        ops.iter()
            .filter(|op| matches!(op, Op::FillPath { .. }))
            .count(),
        4
    );
    assert!(
        ops.iter()
            .any(|op| matches!(op, Op::Transform(t) if t.0[1] != 0.0))
    );
}

#[test]
fn a_photo_is_placed_by_its_box_and_not_by_its_camera_tag() {
    let mut photo = include_bytes!("../../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
    for (orientation, w, h, rotation_deg, upright) in [
        (6, 40.0, 20.0, 0.0, false),
        (6, 30.0, 25.0, 0.0, false),
        (3, 20.0, 40.0, 0.0, false),
        (6, 20.0, 40.0, 0.0, true),
        (6, 20.0, 40.0, 90.0, false),
    ] {
        photo[30] = orientation;
        let frame = frame(vec![DrawCmd::Image {
            x: 20.0,
            y: 5.0,
            w,
            h,
            asset_id: "photo".into(),
            crop: ImageCrop::default(),
            turn: ImageTurn {
                rotation_deg,
                ..ImageTurn::default()
            },
            clip: None,
        }]);
        let images = ImageMap::from([("photo", photo.as_slice())]);
        let mut painter = SheetPdfPainter::default();
        painter
            .paint_print_page(&frame, PAGE, &[], 0, &PdfFonts::default(), &images)
            .unwrap();
        let (doc, _) = painter.finish();
        let ops = &doc.pages[0].ops;
        let at = ops
            .iter()
            .position(|op| matches!(op, Op::Image { .. }))
            .unwrap();
        let Op::Image { rect, .. } = &ops[at] else {
            unreachable!()
        };
        if upright {
            let Op::Transform(Affine([a, b, c, d, ..])) = ops[at - 1] else {
                panic!("{ops:?}")
            };
            assert_eq!([a, b, c, d], [0.0, 1.0, -1.0, 0.0]);
            assert_eq!(
                [rect.x, rect.y, rect.width, rect.height],
                [10.0, 15.0, h, w]
            );
        } else {
            let [x, y] = if rotation_deg == 0.0 {
                [20.0, 5.0]
            } else {
                [-w / 2.0, -h / 2.0]
            };
            assert_eq!([rect.x, rect.y, rect.width, rect.height], [x, y, w, h]);
        }
    }
}

#[test]
fn picture_crop_clips_the_same_encoded_asset_across_pages() {
    let png = sample_png();
    let frame = frame(vec![DrawCmd::Image {
        x: 20.0,
        y: 5.0,
        w: 40.0,
        h: 20.0,
        asset_id: "logo".into(),
        crop: ImageCrop {
            left: 0.25,
            right: 0.25,
            ..Default::default()
        },
        turn: ImageTurn::default(),
        clip: None,
    }]);
    let fonts = PdfFonts::default();
    let images = ImageMap::from([("logo", png.as_slice())]);
    let mut painter = SheetPdfPainter::default();
    for _ in 0..2 {
        painter
            .paint_print_page(&frame, PAGE, &[], 0, &fonts, &images)
            .unwrap();
    }
    let (doc, _) = painter.finish();
    assert_eq!(doc.images.len(), 1);
    assert_eq!(doc.images[0].source, ImageSource::Encoded(png.into()));
    for page in &doc.pages {
        assert_eq!(
            page.ops[1],
            clip_rect(DlRect {
                x: 20.0,
                y: 5.0,
                w: 40.0,
                h: 20.0
            })
        );
        assert_eq!(
            page.ops[2],
            picture(
                ImageId(0),
                Rect {
                    x: 0.0,
                    y: 5.0,
                    width: 80.0,
                    height: 20.0,
                }
            )
        );
    }
}

#[test]
fn pattern_uses_the_visible_piece_of_the_original_tile() {
    let doc = paint(&frame(vec![DrawCmd::PatternFill {
        x: -40.0,
        y: 0.0,
        w: 80.0,
        h: 20.0,
        origin_x: 1.0,
        origin_y: 0.0,
        fg: "#ff0000".into(),
        bg: "#ffffff".into(),
        pattern: PatternType::LightVertical,
        clip: Some(DlRect {
            x: 0.0,
            y: 0.0,
            w: 2.0,
            h: 1.0,
        }),
    }]));
    let ImageSource::Rgba8 {
        width,
        height,
        pixels,
    } = &doc.images[0].source
    else {
        panic!()
    };
    assert_eq!((*width, *height), (PATTERN_SIZE, PATTERN_SIZE));
    let stride = PATTERN_SIZE as usize * 4;
    assert_eq!(pixels.len(), stride * PATTERN_SIZE as usize);
    for start in [0, 32, stride - 32, 8 * stride] {
        assert_eq!(&pixels[start..start + 4], &[255, 0, 0, 255]);
        assert_eq!(&pixels[start + 28..start + 32], &[255, 255, 255, 255]);
    }
    let positions: Vec<_> = doc.pages[0]
        .ops
        .iter()
        .filter_map(|op| match op {
            Op::Image { rect, .. } => Some((rect.x, rect.y, rect.width, rect.height)),
            _ => None,
        })
        .collect();
    let size = PATTERN_SIZE as f32;
    assert_eq!(positions, [(-7.0, 0.0, size, size)]);
}

#[test]
fn five_thousand_pattern_sizes_use_one_tile() {
    let commands = (0..5000)
        .map(|i| DrawCmd::PatternFill {
            x: 0.0,
            y: 0.0,
            w: (i % 100 + 1) as f32,
            h: (i / 100 + 1) as f32,
            origin_x: 0.0,
            origin_y: 0.0,
            fg: "#ff0000".into(),
            bg: "#ffffff".into(),
            pattern: PatternType::LightVertical,
            clip: None,
        })
        .collect();
    let doc = paint(&frame(commands));
    assert_eq!(doc.images.len(), 1);
    assert!(matches!(
        doc.images[0].source,
        ImageSource::Rgba8 {
            width: PATTERN_SIZE,
            height: PATTERN_SIZE,
            ..
        }
    ));
    let pictures = doc.pages[0].ops.iter();
    let pictures = pictures.filter(|op| matches!(op, Op::Image { .. }));
    assert_eq!(pictures.count(), 5000);
}

#[test]
fn link_uses_the_grid_and_rejects_other_schemes() {
    let mut frame = frame(Vec::new());
    frame.grid.col_offsets = vec![3.0, 33.0];
    frame.grid.row_offsets = vec![5.0, 20.0];
    for uri in ["https://example.com", "file:///test"] {
        frame.hyperlinks.push(HyperlinkRegion {
            top: 0,
            left: 0,
            bottom: 0,
            right: 0,
            external_target: Some(uri.into()),
            location: None,
            tooltip: None,
        });
    }
    let fonts = PdfFonts::default();
    let images = ImageMap::new();
    let mut painter = SheetPdfPainter::default();
    painter
        .paint_print_page(&frame, PAGE, &[], 0, &fonts, &images)
        .unwrap();
    let (doc, warnings) = painter.finish();
    assert_eq!(warnings[0].kind, PdfWarningKind::LinkSchemeRejected);
    assert_eq!(
        doc.pages[0].ops,
        vec![Op::Link {
            rects: vec![Rect {
                x: 3.0,
                y: 5.0,
                width: 30.0,
                height: 15.0
            }],
            target: LinkTarget::Uri("https://example.com".into()),
        }]
    );
}

#[test]
fn a_control_character_rejects_only_the_visible_bad_link() {
    let mut frame = frame(Vec::new());
    for uri in [
        "https://example.com",
        "mailto:a@example.com\nb",
        "file:///x",
    ] {
        frame.hyperlinks.push(HyperlinkRegion {
            top: 0,
            left: 0,
            bottom: 0,
            right: 0,
            external_target: Some(uri.into()),
            location: None,
            tooltip: None,
        });
    }
    let rect = Some(DlRect {
        x: 1.0,
        y: 1.0,
        w: 20.0,
        h: 10.0,
    });
    let mut painter = SheetPdfPainter::default();
    let fonts = PdfFonts::default();
    for links in [[rect, None, None], [rect, rect, None]] {
        painter
            .paint_print_page(&frame, PAGE, &links, 0, &fonts, &ImageMap::new())
            .unwrap();
    }
    let (doc, warnings) = painter.finish();
    let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
    let pdf = String::from_utf8_lossy(&output.bytes);
    assert_eq!(pdf.matches("/URI (https://example.com)").count(), 2);
    assert!(!pdf.contains("mailto:"));
    assert_eq!(warnings.len(), 1);
    assert_eq!(warnings[0].page, Some(1));
    assert_eq!(warnings[0].kind, PdfWarningKind::LinkSchemeRejected);
}

#[test]
fn clipped_curve_fills_before_stroking() {
    let clip = DlRect {
        x: 0.25,
        y: 1.5,
        w: 22.0,
        h: 17.0,
    };
    let doc = paint(&frame(vec![DrawCmd::Path {
        commands: vec![
            GeometryPathCommand::Move { x: 0.0, y: 1.0 },
            GeometryPathCommand::Quad {
                cpx: 3.0,
                cpy: 7.0,
                x: 12.0,
                y: 1.0,
            },
            GeometryPathCommand::Close,
        ],
        fill: "#ffaa00".into(),
        stroke: Some(PathStroke {
            color: "#000000".into(),
            width: 0.5,
        }),
        clip: Some(clip),
    }]));
    let ops = &doc.pages[0].ops;
    assert_eq!(ops[1], clip_rect(clip));
    assert!(matches!(
        ops.as_slice(),
        [
            Op::PushState,
            Op::Clip { .. },
            Op::FillPath { .. },
            Op::StrokePath { .. },
            Op::PopState
        ]
    ));
}

#[test]
fn a_turned_picture_is_cropped_before_its_turn() {
    let png = sample_png();
    let frame = frame(vec![DrawCmd::Image {
        x: 20.0,
        y: 5.0,
        w: 40.0,
        h: 20.0,
        asset_id: "logo".into(),
        crop: ImageCrop {
            left: 0.5,
            ..Default::default()
        },
        turn: ImageTurn {
            rotation_deg: 90.0,
            ..ImageTurn::default()
        },
        clip: None,
    }]);
    let images = ImageMap::from([("logo", png.as_slice())]);
    let mut painter = SheetPdfPainter::default();
    painter
        .paint_print_page(&frame, PAGE, &[], 0, &PdfFonts::default(), &images)
        .unwrap();
    let (doc, _) = painter.finish();
    let ops = &doc.pages[0].ops;
    let at = ops
        .iter()
        .position(|op| *op == Op::Transform(Affine([0.0, 1.0, -1.0, 0.0, 40.0, 15.0])))
        .unwrap();
    let upright = DlRect {
        x: -20.0,
        y: -10.0,
        w: 40.0,
        h: 20.0,
    };
    assert_eq!(ops[at + 2], clip_rect(upright));
    let Op::Image { rect, .. } = &ops[at + 3] else {
        panic!("{:?}", ops[at + 3]);
    };
    assert_eq!(
        (rect.x, rect.y, rect.width, rect.height),
        (-60.0, -10.0, 80.0, 20.0)
    );
}

#[test]
fn a_picture_past_the_pixel_cap_is_placed_smaller_or_reported() {
    let frame = frame(vec![DrawCmd::Image {
        x: 0.0,
        y: 0.0,
        w: 40.0,
        h: 20.0,
        asset_id: "photo".into(),
        crop: ImageCrop::default(),
        turn: ImageTurn::default(),
        clip: None,
    }]);
    for (picture, placed) in [
        (large_picture(ImageFormat::Png), true),
        (large_picture(ImageFormat::Jpeg), true),
        (large_interlaced_png(), false),
    ] {
        let images = ImageMap::from([("photo", picture.as_slice())]);
        for black_and_white in [false, true] {
            let page = PageGeometry {
                black_and_white,
                ..PAGE
            };
            let mut painter = SheetPdfPainter::default();
            painter
                .paint_print_page(&frame, page, &[], 0, &PdfFonts::default(), &images)
                .unwrap();
            let (doc, warnings) = painter.finish();
            let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
            assert_eq!(warnings.len() + output.warnings.len(), usize::from(!placed));
            let image = b"/Subtype /Image";
            let drawn = output.bytes.windows(image.len()).any(|part| part == image);
            assert_eq!(drawn, placed);
        }
    }
}

#[test]
fn undecodable_picture_has_no_placeholder() {
    let frame = frame(vec![DrawCmd::Image {
        x: 0.0,
        y: 0.0,
        w: 40.0,
        h: 20.0,
        asset_id: "logo".into(),
        crop: ImageCrop::default(),
        turn: ImageTurn::default(),
        clip: None,
    }]);
    let images = ImageMap::from([("logo", b"broken".as_slice())]);
    let mut painter = SheetPdfPainter::default();
    for _ in 0..2 {
        painter
            .paint_print_page(&frame, PAGE, &[], 0, &PdfFonts::default(), &images)
            .unwrap();
    }
    let (doc, warnings) = painter.finish();
    assert!(doc.images.is_empty());
    assert!(doc.pages.iter().all(|page| page.ops.is_empty()));
    assert_eq!(warnings.len(), 2);
    for (index, warning) in warnings.iter().enumerate() {
        assert_eq!(warning.page, Some(index as u32));
        assert_eq!(pdf_warning_kind_name(&warning.kind), "image_undecodable");
    }
}

#[test]
fn rejects_excess_commands_text_and_images_before_painting() {
    let mut budget = PageBudget {
        commands: MAX_PAGE_COMMANDS,
        ..Default::default()
    };
    assert!(budget.charge(&[number()], 0).is_err());
    let mut painter = SheetPdfPainter {
        glyphs: MAX_GLYPHS - 1,
        picture_bytes: MAX_PICTURE_BYTES,
        ..Default::default()
    };
    let png = sample_png();
    let images = ImageMap::from([("logo", png.as_slice())]);
    let error = painter
        .paint_print_page(
            &frame(vec![number()]),
            PAGE,
            &[],
            0,
            &PdfFonts::default(),
            &images,
        )
        .unwrap_err();
    assert!(error.contains("glyph limit"));
    assert!(painter.asset(&"logo".into(), &images).is_err());
    assert!(painter.document.images.is_empty());
    assert!(painter.document.pages.is_empty());
    painter.commands = MAX_COMMANDS;
    let error = painter
        .paint_print_page(
            &frame(vec![line(None, 1.0, None)]),
            PAGE,
            &[],
            0,
            &PdfFonts::default(),
            &images,
        )
        .unwrap_err();
    assert!(error.contains("command limit"));
}

#[test]
fn reuses_picture_entries_at_the_memory_limit() {
    let mut painter = SheetPdfPainter::default();
    let png = sample_png();
    let images = ImageMap::from([("old", png.as_slice()), ("new", png.as_slice())]);
    let image = painter.asset(&"old".into(), &images).unwrap().unwrap();
    painter.picture_bytes = MAX_PICTURE_BYTES;
    assert_eq!(painter.asset(&"old".into(), &images).unwrap(), Some(image));
    assert!(painter.asset(&"new".into(), &images).is_err());
}

#[test]
fn oversized_text_and_number_format_fills_are_refused() {
    let mut label = number();
    if let DrawCmd::Text { text, .. } = &mut label {
        *text = "a".repeat(MAX_TEXT_BYTES + 1).into();
    }
    assert!(PageBudget::default().charge(&[label], 0).is_err());
    let mut label = number();
    if let DrawCmd::Text {
        number_format: Some(layout),
        ..
    } = &mut label
    {
        layout.width = f32::MAX;
        layout.parts.push(xlsx_model::numfmt::FormatPart {
            offset: 0,
            kind: xlsx_model::numfmt::FormatPartKind::Fill,
            character: '-',
        });
    }
    let error = place_text(&PdfFonts::default(), &label, 120, 60, MAX_GLYPHS, None).unwrap_err();
    assert!(error.contains("glyph limit"));
}

fn sans_label(text: &str, y: f32, underline: bool) -> DrawCmd {
    let mut label = text_command(text, 2.0, y, 12.0, PAGE_CLIP);
    if let DrawCmd::Text {
        font_family,
        underline: line,
        ..
    } = &mut label
    {
        *font_family = Some("Sans".into());
        *line = underline;
    }
    label
}

#[test]
fn a_cell_of_mixed_directions_stays_one_text_with_one_underline() {
    let mut fonts = PdfFonts::default();
    let sans = include_bytes!("../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
    fonts
        .register_font("Sans", false, false, sans.to_vec(), false, false)
        .unwrap();
    let long = "Aא".repeat(500);
    for (text, seen) in [
        ("א1", "1א"),
        ("A-שלום 12", "A-12 םולש"),
        ("(שלום)", "(םולש)"),
        ("שלום", "םולש"),
        (long.as_str(), long.as_str()),
    ] {
        let label = sans_label(text, 28.0, true);
        let mut painter = SheetPdfPainter::default();
        let images = ImageMap::new();
        painter
            .paint_print_page(&frame(vec![label]), PAGE, &[], 0, &fonts, &images)
            .unwrap();
        let (doc, _) = painter.finish();
        let ops = &doc.pages[0].ops;
        let runs: Vec<_> = ops
            .iter()
            .filter_map(|op| match op {
                Op::GlyphRun(run) => Some(run),
                _ => None,
            })
            .collect();
        let [run] = runs[..] else {
            panic!("{text}: {} runs", runs.len())
        };
        assert_eq!(run.text, text);
        let letters = run.clusters.iter();
        let letters = letters.map(|c| &text[c.text.start as usize..c.text.end as usize]);
        assert_eq!(letters.collect::<String>(), seen);
        assert!(run.glyphs.windows(2).all(|pair| pair[0].x < pair[1].x));
        // Only a line that reads in one direction is a right-to-left run.
        assert_eq!(run.level, u8::from(!text.starts_with(['A', '('])));
        let bars = ops.iter().filter(|op| matches!(op, Op::FillPath { .. }));
        assert_eq!(bars.count(), 1, "{text}");
    }
}

#[test]
fn the_pieces_of_a_cell_in_several_fonts_know_their_place_in_its_text() {
    let mut fonts = PdfFonts::default();
    let sans = include_bytes!("../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
    let naskh = include_bytes!("../../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf");
    for (data, fallback) in [(&sans[..], false), (&naskh[..], true)] {
        fonts
            .register_font("Sans", false, false, data.to_vec(), fallback, false)
            .unwrap();
    }
    let long = "Aא".repeat(200) + "م" + &"אA".repeat(200);
    for (text, painted) in [
        ("م1", 2),
        ("1م", 2),
        ("A-مرحبا 12", 3),
        ("שלום مرحبا 12 now", 4),
        (long.as_str(), 5),
    ] {
        let label = sans_label(text, 28.0, true);
        let mut painter = SheetPdfPainter::default();
        let images = ImageMap::new();
        painter
            .paint_print_page(&frame(vec![label]), PAGE, &[], 0, &fonts, &images)
            .unwrap();
        let (doc, _) = painter.finish();
        let ops = &doc.pages[0].ops;
        let mut runs: Vec<_> = ops
            .iter()
            .filter_map(|op| match op {
                Op::GlyphRun(run) => Some(run),
                _ => None,
            })
            .collect();
        assert_eq!(runs.len(), painted, "{text}");
        let bars = ops.iter().filter(|op| matches!(op, Op::FillPath { .. }));
        assert_eq!(bars.count(), painted, "{text}");
        let left = |run: &ooxml_pdf::GlyphRun| run.glyphs[0].x;
        assert!(runs.windows(2).all(|pair| left(pair[0]) < left(pair[1])));
        runs.sort_by_key(|run| run.reading_index);
        let letters = |run: &&ooxml_pdf::GlyphRun| run.text.clone();
        let read: String = runs.iter().map(letters).collect();
        assert_eq!(read, text);
        ooxml_pdf::write(&doc, &Default::default()).unwrap();
    }
}

#[test]
fn the_pieces_of_a_wrapped_cell_in_two_fonts_keep_the_order_of_the_cell() {
    let mut fonts = PdfFonts::default();
    let sans = include_bytes!("../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
    let naskh = include_bytes!("../../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf");
    for data in [&sans[..], &naskh[..]] {
        fonts
            .register_font("Sans", false, false, data.to_vec(), false, false)
            .unwrap();
    }
    for text in ["Aم\nBمA", "א1م\nAمאB"] {
        let mut label = sans_label(text, 14.0, false);
        if let DrawCmd::Text { wrap, .. } = &mut label {
            *wrap = Some(xlsx_render::TextWrap {
                width: 100.0,
                line_height: 16.0,
                valign: xlsx_render::TextValign::Top,
                max_lines: None,
            });
        }
        let mut painter = SheetPdfPainter::default();
        let images = ImageMap::new();
        painter
            .paint_print_page(&frame(vec![label]), PAGE, &[], 0, &fonts, &images)
            .unwrap();
        let (doc, _) = painter.finish();
        let mut runs: Vec<_> = doc.pages[0]
            .ops
            .iter()
            .filter_map(|op| match op {
                Op::GlyphRun(run) => Some((run.reading_index, run.text.as_str())),
                _ => None,
            })
            .collect();
        assert!(runs.len() > 3, "{text}");
        runs.sort_unstable();
        let read: String = runs.iter().map(|run| run.1).collect();
        assert_eq!(read, text.replace('\n', ""));
    }
}
