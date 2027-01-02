use ooxml_pdf::{LinkTarget, Op};
use serde_json::json;

use super::adapter::{Resources, paint_page};
use super::geometry::PT;
use super::{PdfAdapterError as Error, PdfWarning, PdfWarningKind};
use crate::display_list::DisplayPage;

pub(super) fn display_page(primitives: Vec<serde_json::Value>) -> DisplayPage {
    serde_json::from_value(json!({
        "pageIndex": 0, "width": 96, "height": 96, "primitives": primitives,
    }))
    .unwrap()
}

pub(super) fn shape(w: i32, h: i32) -> serde_json::Value {
    json!({
        "kind": "shape", "x": 10, "y": 10, "w": w, "h": h, "fill": "#000000",
        "geometryPath": [
            {"type": "move", "x": 10, "y": 10}, {"type": "line", "x": 20, "y": 20},
            {"type": "line", "x": 10, "y": 20}, {"type": "close"}
        ],
    })
}

fn image(reference: &str, width: f32, height: f32) -> serde_json::Value {
    json!({
        "kind": "image", "relId": reference, "x": 10, "y": 10, "w": width, "h": height,
    })
}

fn described(mut image: serde_json::Value) -> serde_json::Value {
    image["altText"] = json!("A picture");
    image
}

fn paint_display(
    page: &DisplayPage,
    resources: &mut Resources<'_>,
) -> Result<ooxml_pdf::Page, Error> {
    paint_page(page, 0, &Default::default(), &Default::default(), resources)
}

#[test]
fn each_picture_without_a_text_is_reported_with_its_page() {
    let picture = |more: serde_json::Value| {
        let mut picture = image(&inline_picture("image/png", &png_pixel()), 10.0, 10.0);
        let more = more.as_object().unwrap().clone();
        picture.as_object_mut().unwrap().extend(more);
        picture
    };
    let page = display_page(vec![
        picture(json!({})),
        picture(json!({"altText": "A cat"})),
        picture(json!({"altText": " "})),
        picture(json!({"decorative": true})),
    ]);
    let reported = |tagged: bool| {
        let mut resources = Resources::new(None, None, None);
        if !tagged {
            resources.tree = None;
        }
        paint_page(
            &page,
            3,
            &Default::default(),
            &Default::default(),
            &mut resources,
        )
        .unwrap();
        resources.warnings
    };
    let missing = PdfWarning {
        page: Some(3),
        kind: PdfWarningKind::AltTextMissing,
    };
    assert_eq!(reported(true), [missing.clone(), missing]);
    assert_eq!(reported(false), []);
}

pub(super) fn inline_picture(mime: &str, bytes: &[u8]) -> String {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    format!("data:{mime};base64,{}", STANDARD.encode(bytes))
}

pub(super) fn png_pixel() -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut encoder = png::Encoder::new(&mut bytes, 1, 1);
    encoder.set_color(png::ColorType::Rgba);
    encoder.set_depth(png::BitDepth::Eight);
    encoder
        .write_header()
        .unwrap()
        .write_image_data(&[0, 0, 0, 255])
        .unwrap();
    bytes
}

#[test]
fn a_photo_is_turned_by_its_box_and_not_by_its_camera_tag() {
    let mut bytes = include_bytes!("../../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
    for (orientation, w, h, rotation, upright) in [
        (6, 40, 20, 0, false),
        (6, 40, 20, 90, false),
        (6, 30, 25, 0, false),
        (3, 20, 40, 0, false),
        (6, 20, 40, 0, true),
        (6, 20, 40, 90, true),
    ] {
        bytes[30] = orientation;
        let mut picture = image(&inline_picture("image/jpeg", &bytes), w as f32, h as f32);
        picture["rotationDeg"] = json!(rotation);
        let mut resources = Resources::new(None, None, None);
        let page = paint_display(&display_page(vec![picture]), &mut resources).unwrap();
        let at = page
            .ops
            .iter()
            .position(|op| matches!(op, Op::Image { .. }))
            .unwrap();
        let Op::Image { rect, .. } = &page.ops[at] else {
            unreachable!()
        };
        let (w, h) = (w as f32 * PT, h as f32 * PT);
        if upright {
            let Op::Transform(ooxml_pdf::Affine([a, b, c, d, ..])) = page.ops[at - 1] else {
                panic!("{:?}", page.ops)
            };
            assert_eq!([a, b, c, d], [0.0, 1.0, -1.0, 0.0]);
            assert_eq!([rect.width, rect.height], [h, w]);
            let middle = 10.0 * PT;
            assert_eq!(
                [rect.x + h / 2.0, rect.y + w / 2.0],
                [middle + w / 2.0, middle + h / 2.0]
            );
        } else {
            assert!(!matches!(page.ops[at - 1], Op::Transform(_)));
            assert_eq!([rect.width, rect.height], [w, h]);
        }
    }
}

#[test]
fn warning_kind_names_cover_every_variant_without_duplicates() {
    let variants = [
        PdfWarningKind::TextShadowDropped,
        PdfWarningKind::EffectDropped,
        PdfWarningKind::PictureRasterized,
        PdfWarningKind::ImageUndecodable,
        PdfWarningKind::FontSubstituted,
        PdfWarningKind::FontCollectionIndexIgnored,
        PdfWarningKind::FontVariationIgnored,
        PdfWarningKind::FontEmbeddedWhole,
        PdfWarningKind::LinkSchemeRejected,
        PdfWarningKind::DestinationMissing {
            name: "bookmark".into(),
        },
        PdfWarningKind::VerticalTextUnsupported,
        PdfWarningKind::OpUnsupported,
        PdfWarningKind::TextUnmapped,
        PdfWarningKind::AltTextMissing,
        PdfWarningKind::Other,
    ];
    assert_eq!(variants.len(), super::PDF_WARNING_KIND_NAMES.len());
    for variant in &variants {
        assert!(super::PDF_WARNING_KIND_NAMES.contains(&super::pdf_warning_kind_name(variant)));
    }
    let unique: std::collections::HashSet<_> = super::PDF_WARNING_KIND_NAMES.iter().collect();
    assert_eq!(unique.len(), super::PDF_WARNING_KIND_NAMES.len());
}

#[test]
fn empty_clips_skip_invalid_primitives() {
    let mut off_page = shape(10, 10);
    off_page["fill"] = json!("invalid");
    off_page["clipGroup"] = json!({"clip": {"x": 100, "y": 0, "w": 10, "h": 10}});
    let mut zero_area = off_page.clone();
    zero_area["clipGroup"] = json!({"clip": {"x": 10, "y": 0, "w": 0, "h": 10}});
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![off_page, zero_area]), &mut resources).unwrap();
    assert_eq!(output.ops.len(), 1);
    assert!(resources.warnings.is_empty());
}

#[test]
fn shape_geometry_accepts_signed_dimensions_and_requires_a_drawable_path() {
    let mut resources = Resources::new(None, None, None);
    paint_display(&display_page(vec![shape(-10, -10)]), &mut resources).unwrap();
    let mut empty = shape(10, 10);
    empty["geometryPath"] = json!([]);
    assert!(matches!(
        paint_display(&display_page(vec![empty]), &mut resources),
        Err(Error::Render(message)) if message.contains("no drawable commands")
    ));
}

#[test]
fn degenerate_shape_gradients_return_a_render_error() {
    let mut resources = Resources::new(None, None, None);
    for (kind, w, h, angle) in [
        ("linear", 0.0, 10, 0),
        ("linear", 3.4e38, 10, 30),
        ("linear", 10.0, 0, 90),
        ("radial", 0.0, 0, 0),
        ("radial", 1e-40, 0, 0),
        ("path", -10.0, -5, 0),
    ] {
        let mut primitive = shape(0, h);
        primitive["w"] = json!(w);
        primitive["fillPaint"] = json!({"kind": "gradient", "gradientType": kind, "angle": angle});
        assert!(matches!(
            paint_display(&display_page(vec![primitive]), &mut resources),
            Err(Error::Render(message)) if message == "invalid shape gradient"
        ));
    }
}

#[test]
fn gradient_size_limit_uses_layout_pixels() {
    let mut resources = Resources::new(None, None, None);
    for (kind, width) in [("linear", 5.0 / 16384.0), ("radial", 5.0 / 8192.0)] {
        let mut primitive = shape(0, 0);
        primitive["w"] = json!(width);
        primitive["fillPaint"] = json!({"kind": "gradient", "gradientType": kind});
        paint_display(&display_page(vec![primitive]), &mut resources).unwrap();
    }
}

#[test]
fn link_whitespace_is_trimmed_and_internal_destinations_are_deferred() {
    let mut external = shape(10, 10);
    external["href"] = json!("  https://example.com/docx  ");
    external["field"] = json!({"type": "PAGE"});
    let mut internal = shape(10, 10);
    internal["href"] = json!(" #bookmark ");
    let mut other = shape(10, 10);
    other["href"] = json!("#other");
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(
        &display_page(vec![external, internal.clone(), internal.clone(), other]),
        &mut resources,
    )
    .unwrap();
    let links: Vec<_> = output
        .ops
        .iter()
        .filter_map(|op| match op {
            Op::Link { target, .. } => Some(target),
            _ => None,
        })
        .collect();
    assert_eq!(
        links,
        [&LinkTarget::Uri("https://example.com/docx".to_owned())]
    );
    assert!(output.artifacts.is_empty());

    let next = paint_page(
        &display_page(vec![internal.clone(), internal]),
        1,
        &Default::default(),
        &Default::default(),
        &mut resources,
    )
    .unwrap();
    assert!(!next.ops.iter().any(|op| matches!(op, Op::Link { .. })));
    let mut document = ooxml_pdf::Document {
        pages: vec![output, next],
        ..Default::default()
    };
    resources.navigation.painted(0);
    resources.navigation.painted(1);
    resources
        .navigation
        .finish(&mut document, &mut resources.warnings);
    assert_eq!(
        resources.warnings,
        [(0, "bookmark"), (0, "other"), (1, "bookmark")].map(|(page, name)| {
            PdfWarning {
                page: Some(page),
                kind: PdfWarningKind::DestinationMissing { name: name.into() },
            }
        })
    );
}

#[test]
fn forward_links_share_one_short_destination_and_keep_their_clip() {
    let name = "n".repeat(1 << 20);
    let mut navigation = super::Navigation::default();
    navigation.bookmark(&name, 7, 8.0, 20.0);
    let mut link = shape(10, 10);
    link["href"] = json!(format!("#{name}"));
    link["clipGroup"] = json!({"clip": {"x": 15, "y": 10, "w": 5, "h": 10}});
    let mut painter = super::PdfPainter::new(None, None, None);
    painter.set_navigation(navigation);
    let page = display_page(vec![link.clone(), link]);
    let fonts = Default::default();
    let chains = Default::default();
    painter.paint_page(&page, 3, &fonts, &chains).unwrap();
    painter
        .paint_page(&display_page(vec![]), 7, &fonts, &chains)
        .unwrap();
    let (doc, warnings) = painter.finish();
    assert!(warnings.is_empty());
    let [_, Op::Dest { name, point }] = doc.pages[1].ops.as_slice() else {
        panic!("one destination after the background")
    };
    assert!(name.len() < 32);
    assert_eq!((point.x, point.y), (6.0, 15.0));
    let mut count = 0;
    for op in &doc.pages[0].ops {
        if let Op::Link { target, rects } = op {
            assert_eq!(target, &LinkTarget::Dest(name.clone()));
            assert_eq!(rects[0].width, 5.0 * PT);
            count += 1;
        }
    }
    assert_eq!(count, 2);
}

#[test]
fn every_part_of_a_field_leads_to_the_bookmark_of_its_own_instruction() {
    let mut navigation = super::Navigation::default();
    for (instruction, name) in [
        (r"REF First \h", "First"),
        (r"REF Second \h", "Second"),
        (r"TOC \o", "First"),
        (r"TOC \o", "Second"),
    ] {
        navigation.field("p1", instruction, Some(name));
        navigation.bookmark(name, 0, 0.0, 10.0);
    }
    // A change of font inside a field shifts the start of what follows it.
    let part = |start: i64, key: &str, instruction: &str| {
        let mut part = shape(10, 10);
        part["docStart"] = json!(start);
        part["blockKey"] = json!(key);
        part["field"] = json!({"instruction": instruction});
        part
    };
    let page = display_page(vec![
        part(1, "p1", r"REF First \h"),
        part(9, "p1", r"REF First \h"),
        part(9, "p1:part4", r"REF Second \h"),
        part(20, "p1", r"TOC \o"),
        part(1, "p2", r"REF First \h"),
    ]);
    let mut painter = super::PdfPainter::new(None, None, None);
    painter.set_navigation(navigation);
    painter
        .paint_page(&page, 0, &Default::default(), &Default::default())
        .unwrap();
    let (doc, warnings) = painter.finish();
    assert!(warnings.is_empty());
    let targets: Vec<_> = doc.pages[0]
        .ops
        .iter()
        .filter_map(|op| match op {
            Op::Link { target, .. } => Some(target.clone()),
            _ => None,
        })
        .collect();
    assert_eq!(
        targets,
        ["b0", "b0", "b1"].map(|name| LinkTarget::Dest(name.into()))
    );
}

#[test]
fn many_links_to_one_of_many_bookmarks_emit_one_destination() {
    let mut navigation = super::Navigation::default();
    let frame = super::geometry::BoxPx::new(1.0, 2.0, 3.0, 4.0).unwrap();
    for index in 0..100_000 {
        navigation.bookmark(&format!("part{index}"), 0, 8.0, 20.0);
        navigation.link(0, "part99999", frame);
    }
    let mut painter = super::PdfPainter::new(None, None, None);
    painter.set_navigation(navigation);
    painter
        .paint_page(
            &display_page(vec![]),
            0,
            &Default::default(),
            &Default::default(),
        )
        .unwrap();
    let (doc, warnings) = painter.finish();
    assert!(warnings.is_empty());
    let ops = &doc.pages[0].ops;
    assert_eq!(
        ops.iter()
            .filter(|op| matches!(op, Op::Dest { .. }))
            .count(),
        1
    );
    assert_eq!(
        ops.iter()
            .filter(|op| matches!(op, Op::Link { .. }))
            .count(),
        100_000
    );
}

#[test]
fn word_deleted_picture_paints_an_author_colored_horizontal_strike() {
    let mut picture = image(&inline_picture("image/png", &png_pixel()), 20.0, 10.0);
    picture["revision"] = json!({
        "author": "Ann", "date": "", "revisionId": "1", "kind": "del",
        "revisionColor": "#0078D4",
    });
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![picture]), &mut resources).unwrap();
    let strokes: Vec<_> = output
        .ops
        .iter()
        .filter_map(|op| match op {
            Op::StrokePath {
                path,
                stroke,
                paint,
            } => Some((path, stroke.width, paint)),
            _ => None,
        })
        .collect();
    assert_eq!(
        strokes,
        [(
            &super::geometry::line((10.0, 15.0), (30.0, 15.0)),
            2.0 * PT,
            &super::geometry::paint("#0078D4", 1.0).unwrap(),
        )]
    );
}

#[test]
fn ellipse_placeholder_stroke_is_inset_and_clipped() {
    let mut oval = image("missing", 10.0, 10.0);
    oval["shapeType"] = json!("ellipse");
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![oval.clone()]), &mut resources).unwrap();
    let (clip, stroke) = output
        .ops
        .windows(2)
        .find_map(|ops| match ops {
            [
                Op::Clip { path: clip, .. },
                Op::StrokePath { path: stroke, .. },
            ] => Some((clip, stroke)),
            _ => None,
        })
        .expect("expected an oval clip and inset stroke");
    assert_ne!(clip, stroke);
    assert_eq!(
        stroke.0[0],
        ooxml_pdf::PathSeg::MoveTo(ooxml_pdf::Point {
            x: 19.5 * PT,
            y: 15.0 * PT
        })
    );
    oval["w"] = json!(1);
    let output = paint_display(&display_page(vec![oval]), &mut resources).unwrap();
    let [
        Op::FillPath {
            paint: ooxml_pdf::Paint::Solid(color),
            ..
        },
    ] = &output.ops[2..3]
    else {
        panic!("expected a solid oval placeholder");
    };
    assert_eq!((color.r, color.g, color.b, color.a), (191, 191, 191, 255));
    assert_eq!(output.ops.len(), 4);
}

#[test]
fn malformed_encoded_image_never_reaches_the_writer() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    let reference = format!(
        "data:image/png;base64,{}",
        STANDARD.encode(b"\x89PNG\r\n\x1a\n")
    );
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(
        &display_page(vec![image(&reference, 10.0, 10.0)]),
        &mut resources,
    )
    .unwrap();
    assert!(!output.ops.iter().any(|op| matches!(op, Op::Image { .. })));
    assert_eq!(resources.warnings[0].kind, PdfWarningKind::ImageUndecodable);
}

#[test]
fn a_photo_stored_on_its_side_and_a_png_without_its_closing_chunk_share_a_page() {
    let mut photo = include_bytes!("../../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
    photo[30] = 6;
    let mut png = png_pixel();
    png.truncate(png.len() - 12);
    let mut resources = Resources::new(None, None, None);
    let page = display_page(vec![
        described(image(&inline_picture("image/jpeg", &photo), 20.0, 40.0)),
        described(image(&inline_picture("image/png", &png), 20.0, 40.0)),
    ]);
    resources.document.pages = vec![paint_display(&page, &mut resources).unwrap()];
    assert!(resources.warnings.is_empty());
    let ops = &resources.document.pages[0].ops;
    let drawn: Vec<_> = (0..ops.len())
        .filter(|&at| matches!(ops[at], Op::Image { .. }))
        .map(|at| matches!(ops[at - 1], Op::Transform(_)))
        .collect();
    assert_eq!(drawn, [true, false]);
    let output = ooxml_pdf::write(&resources.document, &Default::default()).unwrap();
    assert!(output.warnings.is_empty(), "{:?}", output.warnings);
    let pictures = output
        .bytes
        .windows(b"/Subtype /Image".len())
        .filter(|window| window == b"/Subtype /Image");
    assert_eq!(pictures.count(), 2);
}

#[test]
fn a_png_without_its_closing_chunk_is_drawn_without_a_raster_helper() {
    let mut png = png_pixel();
    assert!(png.ends_with(b"IEND\xaeB`\x82"));
    png.truncate(png.len() - 12);
    let mut resources = Resources::new(None, None, None);
    let picture = image(&inline_picture("image/png", &png), 10.0, 10.0);
    let page = display_page(vec![described(picture)]);
    resources.document.pages = vec![paint_display(&page, &mut resources).unwrap()];
    assert!(resources.warnings.is_empty());
    let output = ooxml_pdf::write(&resources.document, &Default::default()).unwrap();
    assert!(output.warnings.is_empty(), "{:?}", output.warnings);
}

#[test]
fn a_page_shows_every_photo_of_twelve_megapixels() {
    let photos: Vec<_> = (0..8)
        .map(|index| {
            let (width, height) = (4000, 3000 + index);
            let mut bytes = Vec::new();
            let mut encoder = png::Encoder::new(&mut bytes, width, height);
            encoder.set_color(png::ColorType::Grayscale);
            encoder.set_depth(png::BitDepth::One);
            encoder
                .write_header()
                .unwrap()
                .write_image_data(&vec![0; (width / 8 * height) as usize])
                .unwrap();
            described(image(&inline_picture("image/png", &bytes), 10.0, 10.0))
        })
        .collect();
    let mut resources = Resources::new(None, None, None);
    let page = paint_display(&display_page(photos), &mut resources).unwrap();
    let shown = page.ops.iter().filter(|op| matches!(op, Op::Image { .. }));
    assert_eq!(shown.count(), 8);
    assert!(resources.warnings.is_empty());
}

struct SvgStub;

impl super::PictureRaster for SvgStub {
    fn begin_page(&mut self) {}

    fn is_placeholder_svg(&mut self, _bytes: &[u8]) -> bool {
        false
    }

    fn is_vector(&mut self, bytes: &[u8]) -> bool {
        std::str::from_utf8(bytes).is_ok_and(|text| text.contains("<svg"))
    }

    fn png_with_end<'a>(&mut self, bytes: &'a [u8]) -> std::borrow::Cow<'a, [u8]> {
        std::borrow::Cow::Borrowed(bytes)
    }

    fn prepare_reduced_picture(
        &mut self,
        _bytes: &[u8],
        _width: u32,
        _height: u32,
        _max_pixels: u64,
        _max_bytes: u64,
    ) -> Option<(u64, u64)> {
        None
    }

    fn decode_reduced_picture(
        &mut self,
        _bytes: &[u8],
        _max_pixels: u64,
    ) -> Option<ooxml_pdf::ImageSource> {
        None
    }

    fn prepare_raster_picture(
        &mut self,
        _bytes: &[u8],
        _fonts: &ooxml_text::FontStore,
        _pixels: u64,
        _work: u64,
    ) -> Option<(u64, u64, u64)> {
        Some((16, 128, 0))
    }

    fn render_raster_picture(&mut self) -> Option<ooxml_pdf::ImageSource> {
        Some(ooxml_pdf::ImageSource::Rgba8 {
            width: 4,
            height: 4,
            pixels: vec![0; 64].into(),
        })
    }
}

#[test]
fn retained_image_bytes_are_capped_across_pages() {
    let png = png_pixel();
    let encoded = inline_picture("image/png", &png);
    let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="4" height="4"/></svg>"#;
    let inputs = [
        ("registered".to_owned(), png.len() as u64),
        (inline_picture("image/svg+xml", svg), 64),
    ];
    let images = std::collections::HashMap::from([("registered".to_owned(), png)]);
    let mut stub = SvgStub;
    let mut resources = Resources::new(None, Some(&images), Some(&mut stub));
    resources.tree = None;
    assert_eq!(
        resources.image_bytes_left,
        super::budget::MAX_IMAGE_CACHE_BYTES
    );
    resources.image_bytes_left = inputs.iter().map(|(_, bytes)| bytes).sum();
    let fonts = Default::default();
    let chains = Default::default();
    for (index, (reference, _)) in inputs.iter().enumerate() {
        let page = display_page(vec![image(reference, 10.0, 10.0)]);
        let output = paint_page(&page, index as u32, &fonts, &chains, &mut resources).unwrap();
        assert!(output.ops.iter().any(|op| matches!(op, Op::Image { .. })));
    }
    assert_eq!(resources.image_bytes_left, 0);

    let page = display_page(vec![
        image("registered", 10.0, 10.0),
        image(&encoded, 10.0, 10.0),
    ]);
    let index = inputs.len() as u32;
    let output = paint_page(&page, index, &fonts, &chains, &mut resources).unwrap();
    assert_eq!(
        output
            .ops
            .iter()
            .filter(|op| matches!(op, Op::Image { .. }))
            .count(),
        1
    );
    assert!(output.ops.iter().any(|op| matches!(
        op, Op::FillPath { paint: ooxml_pdf::Paint::Solid(color), .. }
            if (color.r, color.g, color.b, color.a) == (242, 242, 242, 255)
    )));
    assert_eq!(resources.document.images.len(), inputs.len());
    assert_eq!(
        resources.warnings.last(),
        Some(&PdfWarning {
            page: Some(index),
            kind: PdfWarningKind::ImageUndecodable,
        })
    );
}

#[test]
fn picture_paint_nulls_use_default_crop_stretch_and_opacity() {
    let mut primitive = shape(10, 10);
    primitive["fillPaint"] = json!({
        "kind": "picture", "pictureSrc": inline_picture("image/png", &png_pixel()),
        "pictureOpacity": null, "pictureStretchRect": {"left": null},
        "pictureSrcRect": {"top": null},
    });
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![primitive]), &mut resources).unwrap();
    let rect = output
        .ops
        .iter()
        .find_map(|op| match op {
            Op::Image { rect, opacity, .. } if *opacity == 1.0 => Some(rect),
            _ => None,
        })
        .unwrap();
    assert_eq!(
        (rect.x, rect.y, rect.width, rect.height),
        (10.0 * PT, 10.0 * PT, 10.0 * PT, 10.0 * PT)
    );
}

#[cfg(feature = "base-latin")]
fn glyph(text: &str, cluster: u32) -> serde_json::Value {
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text,
        "glyphs": [{"id": 1, "x": 1, "y": 10, "cluster": cluster, "advance": 3}],
    })
}

#[cfg(feature = "base-latin")]
fn glyph_word(text: &str, doc_start: i64, x: f64) -> serde_json::Value {
    let glyphs: Vec<_> = text
        .char_indices()
        .map(|(index, _)| {
            json!({"id": 1, "x": x + index as f64 * 3.0, "y": 10, "cluster": index, "advance": 3})
        })
        .collect();
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text, "docStart": doc_start,
        "docEnd": doc_start + text.len() as i64, "lineIndex": 0, "glyphs": glyphs,
    })
}

#[cfg(feature = "base-latin")]
const BASE_LATIN: &str = "12px BetterOffice Base Latin";

fn text_run(text: &str, font: &str) -> serde_json::Value {
    json!({
        "kind": "text", "text": text, "font": font, "width": 60,
        "x": 1, "baselineY": 10, "color": "#000000",
    })
}

#[cfg(feature = "base-latin")]
fn written_page(page: &DisplayPage) -> (ooxml_pdf::Page, usize) {
    let mut resources = Resources::new(None, None, None);
    let painted = paint_display(page, &mut resources).unwrap();
    let unmapped = resources.unmapped_runs;
    let mut document = std::mem::take(&mut resources.document);
    document.pages = vec![painted.clone()];
    let output = ooxml_pdf::write(
        &document,
        &ooxml_pdf::WriteOptions::default().max_memory(super::budget::MAX_WRITER_MEMORY),
    )
    .unwrap();
    assert!(output.bytes.starts_with(b"%PDF-"));
    (painted, unmapped)
}

#[cfg(feature = "base-latin")]
fn rtl_word(text: &str, doc_start: i64, x: f64) -> serde_json::Value {
    let mut run = glyph_word(text, doc_start, x);
    run["bidiLevel"] = json!(1);
    run["rtl"] = json!(true);
    run
}

fn runs(ops: &[Op]) -> impl Iterator<Item = &ooxml_pdf::GlyphRun> {
    ops.iter().filter_map(|op| match op {
        Op::GlyphRun(run) => Some(run),
        _ => None,
    })
}

#[cfg(feature = "base-latin")]
#[test]
fn an_undirected_run_keeps_the_override_level() {
    let run = text_run("x\u{202e}AZ\u{202c}", BASE_LATIN);
    let (page, _) = written_page(&display_page(vec![run]));
    let written: Vec<_> = runs(&page.ops).collect();
    assert_eq!(
        (written[0].text.chars().next(), written[0].level),
        (Some('x'), 0)
    );
    assert!(written[1].text.contains("AZ"));
    assert_eq!(written[1].level, 1);
}

#[test]
fn an_undirected_run_is_written_in_source_order() {
    let mut fonts = ooxml_text::FontStore::new();
    let bytes = include_bytes!("../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
    let face = fonts.register_slice(bytes).unwrap();
    let chains = std::collections::HashMap::from([("face|0|0".to_owned(), vec![face])]);
    let page = display_page(vec![text_run("xאyאב 12", "12px Face")]);
    let mut res = Resources::new(None, None, None);
    let page = paint_page(&page, 0, &fonts, &chains, &mut res).unwrap();
    let written: Vec<_> = runs(&page.ops).collect();
    let pieces: Vec<_> = written
        .iter()
        .map(|run| (run.text.as_str(), run.level))
        .collect();
    assert_eq!(
        pieces,
        [("x", 0), ("א", 1), ("y", 0), ("אב ", 1), ("12", 2)]
    );
    assert!(written[4].origin.x < written[3].origin.x);
    res.document.pages.push(page);
    ooxml_pdf::write(&res.document, &Default::default()).unwrap();
}

#[allow(dead_code)]
mod measured {
    use crate as docx_layout;
    include!("../../tests/fixtures/base_latin.rs");

    #[test]
    fn a_marked_list_label_shows_its_number_on_the_right_and_copies_without_the_mark() {
        use super::{Resources, paint_page, runs};

        let mut fonts = FontStore::new();
        let latin = include_bytes!("../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        let unmarked = include_bytes!("../../../../packages/fonts/assets/OpenSans-Regular.ttf");
        let latin = fonts.register_slice(latin).unwrap();
        let unmarked = fonts.register_slice(unmarked).unwrap();
        assert!(!fonts.covers(unmarked, '\u{200e}').unwrap());
        assert!(!fonts.covers(latin, '\u{2011}').unwrap());
        let spaced = ("אבג 1.2)", "אבג \u{200e}1.2)");
        let hyphen = ("א\u{2011}1", "א\u{2011}\u{200e}1");
        for (faces, hanging, (label, drawn)) in [
            (vec![latin], 0, spaced),
            (vec![latin], 72, spaced),
            (vec![latin], 0, hyphen),
            (vec![latin], 72, hyphen),
            (vec![unmarked, latin], 0, spaced),
            (vec![unmarked, latin], 72, spaced),
        ] {
            let ids: Vec<_> = faces.iter().map(|face| face.to_u32()).collect();
            let block = json!({
                "kind": "paragraph", "id": 0,
                "attrs": {"listMarker": label, "listMarkerDrawn": drawn,
                          "listMarkerFontFamily": "Face",
                          "listMarkerFontSize": 12, "indent": {"left": hanging, "hanging": hanging}},
                "runs": [{"kind": "text", "text": "Item", "fontFamily": "Face",
                          "fontSize": 12, "pmStart": 1, "pmEnd": 5}]
            });
            let scene = measured_block(&fonts, block, json!({"face|0|0": ids}), 200);
            let chains = std::collections::HashMap::from([("face|0|0".to_owned(), faces)]);
            let mut res = Resources::new(None, None, None);
            let page = paint_page(&scene.pages[0], 0, &fonts, &chains, &mut res).unwrap();
            let mut ordered: Vec<_> = runs(&page.ops).collect();
            ordered.sort_by_key(|run| run.reading_index);
            let source: String = ordered.iter().map(|run| run.text.as_str()).collect();
            let source = source.replace(['\u{2010}', '-'], "\u{2011}");
            assert_eq!(source, format!("{label}Item"));
            let x = |text: &str| {
                let run = ordered.iter().find(|run| run.text.contains(text));
                run.unwrap().origin.x
            };
            assert!(x("א") < x("1"), "{label} {hanging} {ordered:?}");
            assert!(x("1") < x("Item"), "{label} {hanging} {ordered:?}");
            res.document.pages.push(page);
            let output = ooxml_pdf::write(&res.document, &Default::default()).unwrap();
            assert!(output.bytes.starts_with(b"%PDF-"));
        }
    }

    #[test]
    fn rtl_fields_copy_in_source_order_with_left_to_right_numbers() {
        use super::{Resources, paint_page, runs};

        let mut fonts = FontStore::new();
        let bytes = include_bytes!("../../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        let face = fonts.register_slice(bytes).unwrap();
        let chains = std::collections::HashMap::from([("face|0|0".to_owned(), vec![face])]);
        for (text, shadow) in [("12", false), ("אבג 12", false), ("אבג 12", true)] {
            let block = json!({
                "kind": "paragraph", "id": 0, "attrs": {"bidi": true},
                "runs": [{"kind": "field", "fieldType": "OTHER", "fallback": text,
                          "fontFamily": "Face", "fontSize": 12, "textShadow": shadow,
                          "pmStart": 1, "pmEnd": 2}]
            });
            let scene = measured_block(&fonts, block, json!({"face|0|0": [face.to_u32()]}), 200);
            let mut res = Resources::new(None, None, None);
            let page = paint_page(&scene.pages[0], 0, &fonts, &chains, &mut res).unwrap();
            let mut ordered: Vec<_> = runs(&page.ops).collect();
            ordered.sort_by_key(|run| run.reading_index);
            let source: String = ordered.iter().map(|run| run.text.as_str()).collect();
            assert_eq!(source, text);
            let number = ordered.last().unwrap();
            assert_eq!(number.text, "12");
            assert_eq!(number.level % 2, 0);
            assert_eq!(number.clusters[0].text, 0..1);
            assert_eq!(number.clusters[1].text, 1..2);
            if text != "12" {
                assert!(number.origin.x < ordered[0].origin.x);
            }
            res.document.pages.push(page);
            let output = ooxml_pdf::write(&res.document, &Default::default()).unwrap();
            assert!(output.bytes.starts_with(b"%PDF-"));
        }
    }

    #[test]
    fn justified_east_asian_text_keeps_its_source_at_the_gap_limit() {
        use super::{PT, Resources, paint_page, runs};

        let mut fonts = FontStore::new();
        let bytes =
            include_bytes!("../../../../packages/fonts-cjk/assets/NotoSansJP-Regular.otf.zst");
        let face = fonts
            .register(betteroffice_fonts::decode(bytes, None, 64 << 20).unwrap())
            .unwrap();
        let block = json!({
            "kind": "paragraph", "id": 0, "attrs": {"alignment": "justify"},
            "runs": [{"kind": "text", "text": "中文日本", "fontFamily": "Face",
                      "fontSize": 18.75, "pmStart": 1, "pmEnd": 5}]
        });
        let scene = measured_block(&fonts, block, json!({"face|0|0": [face.to_u32()]}), 52);
        let mut res = Resources::new(None, None, None);
        let page = paint_page(&scene.pages[0], 0, &fonts, &Default::default(), &mut res).unwrap();
        let first = runs(&page.ops).next().unwrap();
        assert_eq!(first.text, "中文");
        assert_eq!(first.clusters[0].text, 0..3);
        assert_eq!(first.clusters[1].text, 3..6);
        assert_eq!(first.glyphs[0].advance, 27.0 * PT);
        assert_eq!(first.glyphs[1].x, 27.0 * PT);
        let text: String = runs(&page.ops).map(|run| run.text.as_str()).collect();
        assert_eq!(text, "中文日本");
        res.document.pages.push(page);
        let output = ooxml_pdf::write(&res.document, &Default::default()).unwrap();
        let pdf = String::from_utf8_lossy(&output.bytes).to_ascii_uppercase();
        for ch in "中文日本".encode_utf16() {
            assert!(pdf.contains(&format!("> <{ch:04X}>")));
        }
    }
}

#[test]
fn justified_wrap_space_is_written_at_the_margin_without_marks() {
    use ooxml_pdf::PathSeg::{LineTo, MoveTo};

    let mut fonts = ooxml_text::FontStore::new();
    let scene = measured::justified_wrap(&mut fonts);
    let mut res = Resources::new(None, None, None);
    let page = paint_page(&scene.pages[0], 0, &fonts, &Default::default(), &mut res).unwrap();
    assert_eq!(res.unmapped_runs, 0);
    let space = runs(&page.ops).nth(3).unwrap();
    assert_eq!((space.text.as_str(), space.origin.x), (" ", 34.5));
    let glyph = &space.glyphs[0];
    assert!(glyph.advance > 0.0);
    assert_eq!(glyph.advance, 0.00225);
    for op in &page.ops {
        if let Op::FillPath { path, .. } | Op::StrokePath { path, .. } = op {
            assert!(matches!(&path.0[..], [MoveTo(a), LineTo(b), ..] if b.x - a.x > 0.01));
        }
    }
    let mapping = format!("<{:04X}> <0020>", glyph.id);
    res.document.pages.push(page);
    let output = ooxml_pdf::write(&res.document, &Default::default()).unwrap();
    assert!(String::from_utf8_lossy(&output.bytes).contains(&mapping));
}

#[cfg(feature = "base-latin")]
fn painted(primitives: Vec<serde_json::Value>) -> ooxml_pdf::Page {
    let mut resources = Resources::new(None, None, None);
    paint_display(&display_page(primitives), &mut resources).unwrap()
}

#[cfg(feature = "base-latin")]
#[test]
fn adjacent_glyph_runs_merge_into_one_run() {
    let (page, _) = written_page(&display_page(vec![
        glyph_word("ab", 0, 1.0),
        glyph_word("cd", 2, 7.0),
        glyph_word("ef", 4, 13.0),
    ]));
    let placed: Vec<_> = runs(&page.ops).collect();
    assert_eq!(placed.len(), 1);
    let run = placed[0];
    assert_eq!(run.text, "abcdef");
    assert_eq!(run.reading_index, 0);
    assert_eq!(
        run.glyphs
            .iter()
            .map(|glyph| (
                (run.origin.x + glyph.x) / PT,
                (run.origin.y + glyph.y) / PT,
                glyph.advance / PT
            ))
            .collect::<Vec<_>>(),
        [1.0, 4.0, 7.0, 10.0, 13.0, 16.0]
            .into_iter()
            .map(|x| (x, 10.0, 3.0))
            .collect::<Vec<_>>()
    );
    assert_eq!(
        run.clusters,
        (0..6)
            .map(|index| ooxml_pdf::Cluster {
                glyphs: index..index + 1,
                text: index..index + 1,
            })
            .collect::<Vec<_>>()
    );
}

#[cfg(feature = "base-latin")]
fn slanted(mut run: serde_json::Value) -> serde_json::Value {
    run["syntheticItalic"] = json!(true);
    run
}

#[cfg(feature = "base-latin")]
#[test]
fn adjacent_slanted_runs_merge_under_one_balanced_transform() {
    fn positions(page: &ooxml_pdf::Page) -> Vec<(f32, f32)> {
        let [Op::FillPath { .. }, Op::PushState, body @ .., Op::PopState] = &page.ops[..] else {
            panic!("expected one primitive");
        };
        let [
            Op::PushState,
            Op::Transform(matrix),
            Op::GlyphRun(run),
            Op::PopState,
        ] = body
        else {
            panic!("expected one isolated slant");
        };
        let [a, b, c, d, e, f] = matrix.0;
        run.glyphs
            .iter()
            .map(|glyph| {
                let x = run.origin.x + glyph.x;
                let y = run.origin.y + glyph.y;
                (a * x + c * y + e, b * x + d * y + f)
            })
            .collect()
    }

    let first = slanted(glyph_word("ab", 0, 1.0));
    let mut second = slanted(glyph_word("cd", 2, 7.0));
    second["glyphs"][1]["y"] = json!(7);
    let mut expected = positions(&painted(vec![first.clone()]));
    expected.extend(positions(&painted(vec![second.clone()])));
    let (page, _) = written_page(&display_page(vec![first, second]));
    let actual = positions(&page);
    assert_eq!(runs(&page.ops).next().unwrap().text, "abcd");
    assert_eq!(actual.len(), expected.len());
    for ((x, y), (px, py)) in actual.into_iter().zip(expected) {
        assert!((x - px).abs() < 1e-4 && (y - py).abs() < 1e-4);
    }
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_between_slanted_and_upright_runs() {
    let page = painted(vec![
        slanted(glyph_word("ab", 0, 1.0)),
        glyph_word("cd", 2, 7.0),
    ]);
    assert_eq!(runs(&page.ops).count(), 2);
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_matching_outer_transforms_around_a_slant() {
    for (key, value) in [("rotationDeg", 45), ("horizontalScale", 80)] {
        let mut first = slanted(glyph_word("a", 0, 1.0));
        let mut second = slanted(glyph_word("b", 1, 1.0));
        first[key] = json!(value);
        second[key] = json!(value);
        assert_eq!(runs(&painted(vec![first, second]).ops).count(), 2);
    }
}

#[cfg(feature = "base-latin")]
#[test]
fn slanted_rtl_runs_merge_in_reading_order() {
    let mut left = slanted(rtl_word("ב", 1, 1.0));
    let mut right = slanted(rtl_word("א", 0, 4.0));
    left["docEnd"] = json!(2);
    right["docEnd"] = json!(1);
    let (page, _) = written_page(&display_page(vec![left, right]));
    let placed: Vec<_> = runs(&page.ops).collect();
    assert_eq!(placed.len(), 1);
    let run = placed[0];
    assert_eq!(run.text, "אב");
    assert_eq!(run.level, 1);
    assert_eq!(run.reading_index, 0);
    assert_eq!(run.clusters[0].text, 2..4);
    assert_eq!(run.clusters[1].text, 0..2);
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_different_font() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["fontId"] = json!(ooxml_text::FontId::base_latin(true, false).to_u32());
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_different_size() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["size"] = json!(13);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_different_colour() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["color"] = json!("#ff0000");
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_different_baseline_or_line() {
    let mut baseline = glyph_word("cd", 2, 7.0);
    for glyph in baseline["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(20);
    }
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), baseline]).ops).count(),
        2
    );
    let mut line = glyph_word("cd", 2, 7.0);
    line["lineIndex"] = json!(1);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), line]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_different_cell_or_clip() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut first = glyph_word("ab", 0, 1.0);
    first["cell"] = cell(0);
    let mut second = glyph_word("cd", 2, 7.0);
    second["cell"] = cell(1);
    assert_eq!(runs(&painted(vec![first, second]).ops).count(), 2);
    let mut clipped = glyph_word("cd", 2, 7.0);
    clipped["clipGroup"] = json!({"clip": {"x": 0, "y": 0, "w": 50, "h": 20}});
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), clipped]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_different_transform() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["rotationDeg"] = json!(45);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_different_level() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["bidiLevel"] = json!(1);
    second["rtl"] = json!(true);
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_across_a_link() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["href"] = json!("https://example.com/docx");
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_across_a_field_boundary() {
    let mut second = glyph_word("cd", 2, 7.0);
    second["field"] = json!({"type": "PAGE"});
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), second]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_non_contiguous_source() {
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, 1.0), glyph_word("cd", 10, 7.0)]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn touching_pieces_with_one_position_merge_and_a_repeated_header_does_not() {
    let at = |start: i64, end: i64, mut run: serde_json::Value| {
        run["docStart"] = json!(start);
        run["docEnd"] = json!(end);
        run
    };
    let texts = |primitives| {
        let page = painted(primitives);
        runs(&page.ops)
            .map(|run| run.text.clone())
            .collect::<Vec<_>>()
    };
    let mark = |text: &str, x: f64| at(2, 3, glyph_word(text, 2, x));
    assert_eq!(
        texts(vec![
            glyph_word("ab", 0, 1.0),
            mark("1", 7.0),
            mark("0", 10.0),
            mark("4", 13.0),
            glyph_word("cd", 3, 16.0),
        ]),
        ["ab104cd"]
    );
    assert_eq!(
        texts(vec![
            rtl_word("d", 3, 1.0),
            at(2, 3, rtl_word("c", 2, 4.0)),
            at(2, 3, rtl_word("b", 2, 7.0)),
            rtl_word("a", 1, 10.0),
        ]),
        ["abcd"]
    );
    assert_eq!(
        texts(vec![mark("1", 7.0), shape(10, 10), mark("0", 10.0)]),
        ["1", "0"]
    );
    assert_eq!(
        texts(vec![
            glyph_word("Name", 3, 80.0),
            glyph_word("Name", 3, 300.0)
        ]),
        ["Name", "Name"]
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_with_another_op_between() {
    assert_eq!(
        runs(
            &painted(vec![
                glyph_word("ab", 0, 1.0),
                shape(10, 10),
                glyph_word("cd", 2, 7.0),
            ])
            .ops
        )
        .count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_across_artifact_ranges() {
    let mut page = display_page(vec![glyph_word("ab", 0, 1.0), glyph_word("cd", 2, 7.0)]);
    page.watermark_primitive_count = Some(2);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&page, &mut resources).unwrap();
    assert_eq!(runs(&output.ops).count(), 2);
    assert_eq!(output.artifacts.len(), 2);
    for artifact in &output.artifacts {
        let ops = &output.ops[artifact.ops.clone()];
        assert!(matches!(ops.first(), Some(Op::PushState)));
        assert!(matches!(ops.last(), Some(Op::PopState)));
        assert_eq!(runs(ops).count(), 1);
    }
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_when_emitted_text_is_trimmed() {
    let trimmed = |doc_start: i64, x: f64| {
        let mut run = glyph("éx", 2);
        run["docStart"] = json!(doc_start);
        run["docEnd"] = json!(doc_start + 2);
        run["lineIndex"] = json!(0);
        run["glyphs"][0]["x"] = json!(x);
        run
    };
    let page = painted(vec![trimmed(0, 1.0), trimmed(2, 4.0)]);
    let placed: Vec<_> = runs(&page.ops).collect();
    assert_eq!(placed.len(), 2);
    assert!(placed.iter().all(|run| run.text == "x"));
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_for_mismatched_or_misplaced_gap() {
    let gap = |doc_start: i64| {
        let mut run = glyph_word(" ", doc_start, 16.0);
        run["glyphs"] = json!([]);
        run
    };
    let mut other_line = gap(5);
    other_line["lineIndex"] = json!(1);
    let mut separated = gap(5);
    separated["separatorBefore"] = json!("\n");
    let mut other_cell = gap(5);
    other_cell["cell"] = json!({"row": 0, "col": 1, "rowSpan": 1, "colSpan": 1});
    let mut other_para = gap(5);
    other_para["paraId"] = json!("other");
    let mut rtl_gap = gap(5);
    rtl_gap["bidiLevel"] = json!(1);
    rtl_gap["rtl"] = json!(true);
    for gap in [other_line, separated, other_cell, other_para, rtl_gap] {
        assert_eq!(
            runs(
                &painted(vec![
                    glyph_word("hello", 0, 1.0),
                    gap,
                    glyph_word("world", 6, 19.0),
                ])
                .ops
            )
            .count(),
            2
        );
    }
    for words in [
        vec![
            glyph_word("hello", 0, 1.0),
            gap(10),
            glyph_word("world", 5, 19.0),
        ],
        vec![
            glyph_word("hello", 1, 1.0),
            gap(0),
            glyph_word("world", 6, 19.0),
        ],
    ] {
        assert_eq!(runs(&painted(words).ops).count(), 2);
    }
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_when_rebased_glyph_overflows() {
    assert_eq!(
        runs(&painted(vec![glyph_word("ab", 0, -3e38), glyph_word("cd", 2, 3e38),]).ops).count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn merge_refused_across_note_separator_region() {
    let mut page = display_page(vec![]);
    page.note_areas = serde_json::from_value(json!([{
        "separatorPrimitives": [glyph_word("ab", 0, 1.0)],
        "primitives": [glyph_word("cd", 2, 7.0)],
    }]))
    .unwrap();
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&page, &mut resources).unwrap();
    assert_eq!(runs(&output.ops).count(), 2);
}

#[cfg(feature = "base-latin")]
#[test]
fn glyphless_source_space_is_kept_in_the_merged_run() {
    let mut space = glyph_word(" ", 5, 16.0);
    space["glyphs"] = json!([]);
    let (page, _) = written_page(&display_page(vec![
        glyph_word("hello", 0, 1.0),
        space,
        glyph_word("world", 6, 19.0),
    ]));
    let placed: Vec<_> = runs(&page.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].text, "hello world");
    assert_eq!(
        placed[0]
            .glyphs
            .iter()
            .map(|glyph| (placed[0].origin.x + glyph.x) / PT)
            .collect::<Vec<_>>(),
        [1.0, 4.0, 7.0, 10.0, 13.0, 19.0, 22.0, 25.0, 28.0, 31.0]
    );
    assert!(placed[0].clusters.contains(&ooxml_pdf::Cluster {
        glyphs: 5..5,
        text: 5..6,
    }));
}

#[cfg(feature = "base-latin")]
#[test]
fn words_in_two_languages_are_one_run_that_names_the_second() {
    let word = |text: &str, start: i64, x: f64, lang: &str| {
        let mut word = glyph_word(text, start, x);
        word["lang"] = json!(lang);
        word
    };
    let told = |words: Vec<serde_json::Value>| {
        let mut resources = Resources::new(None, None, None);
        let page = paint_display(&display_page(words), &mut resources).unwrap();
        let mut texts = runs(&page.ops).map(|run| run.text.clone());
        let text = texts.next().unwrap();
        assert!(texts.next().is_none());
        let languages = resources.tree.unwrap().finish(&[]).languages;
        assert!(languages.iter().all(|part| part.page == 0
            && matches!(&page.ops[part.op], Op::GlyphRun(run) if run.text == text)));
        let parts = languages.into_iter();
        let parts = parts.map(|part| (part.text, part.lang));
        (text, parts.collect::<Vec<_>>())
    };
    let mut space = word(" ", 5, 16.0, "en");
    space["glyphs"] = json!([]);
    let (hello, world) = (word("hello", 0, 1.0, "en"), word("world", 6, 19.0, "de"));
    assert_eq!(
        told(vec![hello.clone(), space, world]),
        ("hello world".to_owned(), vec![(6..11, "de".to_owned())])
    );
    let touching = [
        hello,
        word("world", 5, 16.0, "de"),
        word("again", 10, 31.0, "en"),
    ];
    assert_eq!(
        told(touching.to_vec()),
        ("helloworldagain".to_owned(), vec![(5..10, "de".to_owned())])
    );
    let mut blank = word(" ", 8, 25.0, "en");
    blank["glyphs"] = json!([]);
    let phrase = vec![
        word("hello", 0, 1.0, "en"),
        word("das", 5, 16.0, "de"),
        blank,
        word("M", 9, 28.0, "de"),
        word("eer", 10, 31.0, "de"),
        word("again", 13, 40.0, "en"),
    ];
    assert_eq!(
        told(phrase),
        (
            "hellodas Meeragain".to_owned(),
            vec![(5..13, "de".to_owned())]
        )
    );
    let unnamed_first = vec![
        glyph_word("hello", 0, 1.0),
        word("world", 5, 16.0, "de"),
        glyph_word("again", 10, 31.0),
    ];
    assert_eq!(
        told(unnamed_first),
        ("helloworldagain".to_owned(), vec![(5..10, "de".to_owned())])
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn runs_that_join_keep_their_places_in_the_structure() {
    let word = |index: i64, decorative: bool, color: &str| {
        let mut word = glyph_word("ab", index * 2, 1.0 + 6.0 * index as f64);
        word["blockKey"] = json!("p");
        word["color"] = json!(color);
        if decorative {
            word["decorative"] = json!(true);
        }
        word
    };
    let pieces = |words: Vec<serde_json::Value>| {
        let mut painter = super::PdfPainter::new(None, None, None);
        let (fonts, chains) = Default::default();
        painter
            .paint_page(&display_page(words), 0, &fonts, &chains)
            .unwrap();
        let (document, _) = painter.finish();
        ooxml_pdf::write(&document, &ooxml_pdf::WriteOptions::default()).unwrap();
        let structure = document.structure.unwrap();
        let ops = &document.pages[0].ops;
        let kids = structure.elements.iter().flat_map(|element| &element.kids);
        kids.map(|kid| match kid {
            ooxml_pdf::Kid::Content { ops: range, .. } => runs(&ops[range.clone()])
                .map(|run| run.text.clone())
                .collect::<Vec<_>>(),
            kid => panic!("{kid:?}"),
        })
        .collect::<Vec<_>>()
    };
    let (red, blue) = ("#ff0000", "#0000ff");
    let words = (0..12).map(|index| word(index, false, if index % 6 < 3 { red } else { blue }));
    assert_eq!(pieces(words.collect()), [vec!["ababab"; 4]]);
    let mixed = vec![word(0, false, red), word(1, true, red), word(2, false, red)];
    assert_eq!(pieces(mixed), [vec!["ab"], vec!["ab"]]);
    let mixed = vec![word(0, true, red), word(1, false, red), word(2, false, red)];
    assert_eq!(pieces(mixed), [vec!["abab"]]);
}

/// What the structure of `pages` tells of each paragraph: its words, and each picture in brackets.
#[cfg(feature = "base-latin")]
fn told_paragraphs(pages: Vec<Vec<serde_json::Value>>) -> Vec<String> {
    fn told(document: &ooxml_pdf::Document, id: ooxml_pdf::ElementId) -> String {
        let element = &document.structure.as_ref().unwrap().elements[id.0 as usize];
        if let Some(said) = element.words.as_ref().or(element.alt.as_ref()) {
            return if element.words.is_some() {
                said.clone()
            } else {
                format!("[{said}]")
            };
        }
        let kids = element.kids.iter().map(|kid| match kid {
            ooxml_pdf::Kid::Element(id) => told(document, *id),
            ooxml_pdf::Kid::Content { page, ops } => {
                runs(&document.pages[*page as usize].ops[ops.clone()])
                    .map(|run| run.text.as_str())
                    .collect()
            }
            ooxml_pdf::Kid::Link { .. } => String::new(),
        });
        kids.collect()
    }
    let mut painter = super::PdfPainter::new(None, None, None);
    let (fonts, chains) = Default::default();
    for (index, words) in pages.into_iter().enumerate() {
        painter
            .paint_page(&display_page(words), index as u32, &fonts, &chains)
            .unwrap();
    }
    let (document, _) = painter.finish();
    ooxml_pdf::write(&document, &ooxml_pdf::WriteOptions::default()).unwrap();
    let blocks = document.structure.as_ref().unwrap().kids.iter();
    blocks.map(|&id| told(&document, id)).collect()
}

#[cfg(feature = "base-latin")]
fn in_block(mut primitive: serde_json::Value, block: &str) -> serde_json::Value {
    primitive["blockKey"] = json!(block);
    primitive
}

#[cfg(feature = "base-latin")]
#[test]
fn a_break_is_told_where_another_paragraph_is_read_between_its_lines() {
    let mut next = in_block(rtl_word("cd", 3, 1.0), "p");
    next["separatorBefore"] = json!("\n");
    let pages = vec![
        vec![
            in_block(rtl_word("ab", 0, 1.0), "p"),
            in_block(glyph_word("note", 50, 1.0), "n"),
        ],
        vec![next],
    ];
    assert_eq!(told_paragraphs(pages), ["ab\ncd", "note"]);
}

#[cfg(feature = "base-latin")]
#[test]
fn a_tab_beside_a_picture_is_told_on_its_own_side() {
    let told = |picture: i64, number: i64, tabs: &str| {
        let image = json!({
            "kind": "image", "relId": inline_picture("image/png", &png_pixel()), "altText": "$",
            "x": 20, "y": 1, "w": 5, "h": 5, "docStart": picture, "docEnd": picture + 1,
        });
        let mut number = glyph_word("10", number, 30.0);
        number["separatorBefore"] = json!(tabs);
        let line = [glyph_word("Price", 0, 1.0), image, number];
        told_paragraphs(vec![line.map(|part| in_block(part, "p")).to_vec()])
    };
    assert_eq!(told(6, 7, "\t"), ["Price\t[$]10"]);
    assert_eq!(told(5, 7, "\t"), ["Price[$]\t10"]);
    assert_eq!(told(6, 8, "\t\t"), ["Price\t[$]\t10"]);
}

/// The words that elements of `pages` carry.
#[cfg(feature = "base-latin")]
fn carried_words(pages: Vec<Vec<serde_json::Value>>) -> Vec<String> {
    let mut painter = super::PdfPainter::new(None, None, None);
    let (fonts, chains) = Default::default();
    for (index, page) in pages.into_iter().enumerate() {
        painter
            .paint_page(&display_page(page), index as u32, &fonts, &chains)
            .unwrap();
    }
    let elements = painter.finish().0.structure.unwrap().elements;
    elements.into_iter().filter_map(|part| part.words).collect()
}

#[cfg(feature = "base-latin")]
#[test]
fn the_shorter_of_two_plain_texts_carries_the_gap_and_others_as_they_did() {
    let text = |text: &str, start: i64, x: f64, marks: &str| {
        let mut word = in_block(glyph_word(text, start, x), "p");
        if !marks.is_empty() {
            word["separatorBefore"] = json!(marks);
        }
        word
    };
    let picture = |name: &str, start: i64| {
        let picture = json!({
            "kind": "image", "relId": inline_picture("image/png", &png_pixel()), "altText": name,
            "x": 20, "y": 1, "w": 5, "h": 5, "docStart": start, "docEnd": start + 1,
        });
        in_block(picture, "p")
    };
    let without_place = |mut part: serde_json::Value| {
        part.as_object_mut().unwrap().remove("docStart");
        part.as_object_mut().unwrap().remove("docEnd");
        part
    };
    let linked = |mut part: serde_json::Value| {
        part["href"] = json!("https://example.com/");
        part
    };
    let german = |mut part: serde_json::Value| {
        part["lang"] = json!("de");
        part
    };
    let raised = |mut part: serde_json::Value| {
        part["glyphs"][0]["y"] = json!(6);
        part
    };
    let line = [
        text("1", 0, 1.0, ""),
        text("Title", 2, 20.0, "\t"),
        text("13", 8, 50.0, "\t"),
    ];
    assert_eq!(told_paragraphs(vec![line.to_vec()]), ["1\tTitle\t13"]);
    assert_eq!(carried_words(vec![line.to_vec()]), ["1\t", "\t13"]);

    let bilingual = [
        text("hello", 8, 1.0, "\n"),
        german(text("Welt", 13, 16.0, "")),
    ];
    let pages = vec![line[..2].to_vec(), bilingual.to_vec()];
    assert_eq!(told_paragraphs(pages), ["1\tTitle\nhelloWelt"]);

    let mut decorative = picture("", 1);
    decorative["decorative"] = json!(true);
    let first = || text("A", 0, 1.0, "");
    let told = [
        vec![
            vec![first()],
            vec![picture("X", 1), text("B", 3, 40.0, "\t")],
        ],
        vec![vec![
            first(),
            picture("X", 2),
            without_place(picture("Y", 3)),
            text("B", 4, 40.0, "\t"),
        ]],
        vec![
            vec![first(), decorative, picture("X", 2)],
            vec![text("B", 4, 1.0, "\n")],
        ],
        vec![
            vec![first()],
            vec![without_place(picture("X", 1))],
            vec![text("B", 3, 1.0, "\t")],
        ],
        vec![
            [first(), picture("X", 1), text("B", 3, 40.0, "\t")]
                .map(without_place)
                .to_vec(),
        ],
    ];
    assert_eq!(
        told.map(|pages| told_paragraphs(pages).concat()),
        ["A[X]\tB", "A\t[X][Y]B", "A[X]\nB", "A[X]\tB", "A[X]\tB"]
    );

    let power = [
        text("1", 0, 1.0, ""),
        linked(text("m", 2, 20.0, "\t")),
        linked(raised(text("2", 3, 23.0, ""))),
    ];
    let caption = [
        linked(picture("Logo", 0)),
        linked(text("Go", 2, 30.0, "\t")),
        text("Details", 5, 50.0, "\t"),
    ];
    let cell = power.clone().map(without_place);
    let pages = vec![power[..2].to_vec(), vec![without_place(power[2].clone())]];
    for pages in [vec![power.to_vec()], vec![cell.to_vec()], pages] {
        assert_eq!(carried_words(pages), ["\tm2"]);
    }
    assert_eq!(carried_words(vec![caption.to_vec()]), ["\tDetails"]);
}

#[cfg(feature = "base-latin")]
#[test]
fn a_tab_between_a_number_and_a_picture_is_told_by_the_number() {
    let picture = json!({
        "kind": "image", "relId": inline_picture("image/png", &png_pixel()), "altText": "$",
        "x": 20, "y": 1, "w": 5, "h": 5, "docStart": 2, "docEnd": 3,
    });
    let mut text = glyph_word("Price", 3, 40.0);
    text["separatorBefore"] = json!("\t");
    let number = json!({"listMarker": true, "fragmentDocStart": 0});
    let mut marker = glyph_word("1", 0, 1.0);
    for key in ["docStart", "docEnd", "lineIndex"] {
        marker.as_object_mut().unwrap().remove(key);
    }
    marker
        .as_object_mut()
        .unwrap()
        .extend(number.as_object().unwrap().clone());
    let line = [marker, picture, text].map(|part| in_block(part, "p"));
    assert_eq!(told_paragraphs(vec![line.to_vec()]), ["1\t[$]Price"]);
}

#[cfg(feature = "base-latin")]
#[test]
fn a_number_in_two_fonts_is_told_in_one_piece() {
    let marker = |text: &str, x: f64, color: &str| {
        let mut marker = in_block(glyph_word(text, 0, x), "p");
        let attrs = marker.as_object_mut().unwrap();
        attrs.remove("docStart");
        attrs.remove("docEnd");
        attrs.remove("lineIndex");
        marker["listMarker"] = json!(true);
        marker["fragmentDocStart"] = json!(0);
        marker["color"] = json!(color);
        marker
    };
    let number = [marker("A", 1.0, "#ff0000"), marker("1", 4.0, "#0000ff")];
    let line = |word: serde_json::Value| {
        let mut word = in_block(word, "p");
        word["fragmentDocStart"] = json!(0);
        told_paragraphs(vec![[number.to_vec(), vec![word]].concat()])
    };
    assert_eq!(line(glyph_word("Scope", 0, 20.0)), ["A1 Scope"]);
    assert_eq!(line(rtl_word("epocS", 0, 20.0)), ["A1 epocS"]);
}

#[cfg(feature = "base-latin")]
#[test]
fn overlapping_glyph_clusters_use_one_full_span_cluster() {
    let mut primitive = glyph("ab", 0);
    primitive["glyphs"].as_array_mut().unwrap().extend([
        json!({"id": 2, "x": 4, "y": 10, "cluster": 1, "advance": 3}),
        json!({"id": 3, "x": 7, "y": 10, "cluster": 0, "advance": 3}),
    ]);
    let page = display_page(vec![primitive.clone(), primitive]);
    let mut resources = Resources::new(None, None, None);
    for index in 0..2 {
        let output = paint_page(
            &page,
            index,
            &Default::default(),
            &Default::default(),
            &mut resources,
        )
        .unwrap();
        let placed: Vec<_> = runs(&output.ops).collect();
        assert_eq!(placed.len(), 2);
        for run in placed {
            assert_eq!(run.text, "ab");
            assert_eq!(
                run.glyphs.iter().map(|glyph| glyph.id).collect::<Vec<_>>(),
                [1, 2, 3]
            );
            assert_eq!(
                run.clusters,
                [ooxml_pdf::Cluster {
                    glyphs: 0..3,
                    text: 0..2,
                }]
            );
        }
    }
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
}

#[cfg(feature = "base-latin")]
#[test]
fn single_segment_text_is_limited_to_its_source_span() {
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![glyph("éx", 2)]), &mut resources).unwrap();
    let run = runs(&output.ops).next().unwrap();
    assert_eq!(run.text, "x");
    assert_eq!(run.clusters[0].text, 0..1);
}

#[cfg(feature = "base-latin")]
#[test]
fn default_ignorable_text_is_not_unmapped() {
    for text in ["\u{200b}", "\u{ad}", "\u{200f}", "\u{feff}"] {
        let mut primitive = glyph(text, 0);
        primitive["glyphs"] = json!([]);
        let mut resources = Resources::new(None, None, None);
        paint_display(&display_page(vec![primitive]), &mut resources).unwrap();
        assert_eq!(resources.unmapped_runs, 0, "{text:?}");
        assert!(resources.warnings.is_empty());
    }
    let mut resources = Resources::new(None, None, None);
    paint_display(
        &display_page(vec![text_run("\u{200b}\u{ad}", BASE_LATIN)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.unmapped_runs, 0);
    assert!(resources.warnings.is_empty());
}

#[cfg(feature = "base-latin")]
#[test]
fn text_counts_separate_written_soft_hyphens_and_unmapped() {
    let mut emoji = glyph("\u{1f600}", 0);
    emoji["glyphs"][0]["cluster"] = json!(99);
    let mut notdef = glyph("c", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    let mut resources = Resources::new(None, None, None);
    paint_display(
        &display_page(vec![glyph("a\u{ad}b", 0), emoji, notdef]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.text_counts, vec![[5, 2, 1, 2]]);
    let [source, written, soft, unmapped] = resources.text_counts[0];
    assert_eq!(source, written + soft + unmapped);
    assert!(
        resources
            .warnings
            .iter()
            .any(|warning| warning.kind == PdfWarningKind::TextUnmapped)
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn agreement_recording_requires_opt_in() {
    let mut resources = Resources::new(None, None, None);
    paint_display(&display_page(vec![glyph("a", 0)]), &mut resources).unwrap();
    assert!(resources.agreement.is_empty());
    resources.collect_agreement = true;
    paint_display(&display_page(vec![glyph("a", 0)]), &mut resources).unwrap();
    assert_eq!(resources.agreement.len(), 1);
    assert_eq!(resources.agreement[0].len(), 1);
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_some());
}

#[cfg(feature = "base-latin")]
#[test]
fn scaled_font_views_share_embedded_bytes_and_keep_their_glyph_positions() {
    let mut fonts = ooxml_text::FontStore::new();
    let owner = fonts
        .register_slice(ooxml_text::base_latin_face(false, false))
        .unwrap();
    let view = fonts
        .register_named_substitute(owner, "Lucida Bright")
        .unwrap();
    let scale = fonts.advance_scale(view).unwrap();
    assert_ne!(scale, 1.0);
    let mut original = glyph("a", 0);
    original["fontId"] = json!(owner.to_u32());
    let mut scaled = original.clone();
    scaled["fontId"] = json!(view.to_u32());
    scaled["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 0, "advance": 3}));
    let mut resources = Resources::new(None, None, None);
    let output = paint_page(
        &display_page(vec![original, scaled]),
        0,
        &fonts,
        &Default::default(),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.document.fonts.len(), 1);
    let run = runs(&output.ops).nth(1).unwrap();
    assert!(output.ops.iter().any(|op| matches!(
        op, Op::Transform(affine) if affine.0 == [scale, 0.0, 0.0, 1.0, run.origin.x * (1.0 - scale), 0.0]
    )));
    assert!((run.origin.x + run.glyphs[1].x * scale - 4.0 * PT).abs() < 0.0001);
}

#[cfg(feature = "base-latin")]
#[test]
fn forbidden_embedding_returns_the_facade_font_error() {
    let mut bytes = ooxml_text::base_latin_face(false, false).to_vec();
    let table_count = usize::from(u16::from_be_bytes(bytes[4..6].try_into().unwrap()));
    let (records, _) = bytes[12..12 + table_count * 16].as_chunks::<16>();
    let record = records.iter().find(|entry| &entry[..4] == b"OS/2").unwrap();
    let offset = u32::from_be_bytes(record[8..12].try_into().unwrap()) as usize;
    bytes[offset + 8..offset + 10].copy_from_slice(&0x0002u16.to_be_bytes());
    let mut fonts = ooxml_text::FontStore::new();
    let font = fonts.register(bytes).unwrap();
    let mut primitive = glyph("a", 0);
    primitive["fontId"] = json!(font.to_u32());
    let mut resources = Resources::new(None, None, None);
    assert!(matches!(
        paint_page(&display_page(vec![primitive]), 0, &fonts, &Default::default(), &mut resources),
        Err(Error::Font(error)) if error.contains("cannot be embedded")
    ));
    assert!(resources.document.fonts.is_empty());
}

#[cfg(feature = "base-latin")]
#[test]
fn adjacent_runs_with_the_same_cell_clip_share_one_clip() {
    let clip = |x| json!({"clip": {"x": x, "y": 0, "w": 50, "h": 20}});
    let mut first = glyph("a", 0);
    first["clipGroup"] = clip(0);
    let mut second = glyph("b", 0);
    second["clipGroup"] = clip(0);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![first, second]), &mut resources).unwrap();
    let clips: Vec<usize> = output
        .ops
        .iter()
        .enumerate()
        .filter_map(|(index, op)| matches!(op, Op::Clip { .. }).then_some(index))
        .collect();
    assert_eq!(clips.len(), 1);
    assert!(matches!(output.ops[clips[0] - 1], Op::PushState));
    let placed: Vec<usize> = output
        .ops
        .iter()
        .enumerate()
        .filter_map(|(index, op)| matches!(op, Op::GlyphRun(_)).then_some(index))
        .collect();
    assert_eq!(placed.len(), 2);
    assert!(placed.iter().all(|index| *index > clips[0]));
    assert!(matches!(output.ops.last(), Some(Op::PopState)));

    let mut first = glyph("a", 0);
    first["clipGroup"] = clip(0);
    let mut second = glyph("b", 0);
    second["clipGroup"] = clip(10);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![first, second]), &mut resources).unwrap();
    assert_eq!(
        output
            .ops
            .iter()
            .filter(|op| matches!(op, Op::Clip { .. }))
            .count(),
        2
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn reading_order_follows_the_story_with_watermark_after_body() {
    let glyph_at = |text, pos| {
        let mut run = glyph(text, 0);
        run["docStart"] = json!(pos);
        run
    };
    let mut rtl_marker = glyph("RTL marker", 0);
    rtl_marker["listMarker"] = json!(true);
    rtl_marker["fragmentDocStart"] = json!(29);
    let mut section = display_page(vec![
        glyph("watermark", 0),
        glyph_at("later", 20),
        glyph("marker", 0),
        glyph_at("paragraph", 10),
        rtl_marker,
        glyph_at("RTL last", 32),
        glyph_at("RTL first", 30),
    ]);
    section.watermark_primitive_count = Some(1);
    let mut page_field = glyph_at("second header", 2);
    page_field["field"] = json!({"type": "PAGE"});
    section.header = Some(
        serde_json::from_value(json!({
            "rId": "h", "kind": "header", "y": 0, "height": 10,
            "primitives": [page_field, glyph_at("first header", 1)],
        }))
        .unwrap(),
    );
    section.note_areas = serde_json::from_value(json!([{
        "primitives": [glyph_at("second note", 2), glyph_at("first note", 1)],
    }]))
    .unwrap();
    let footer_run = |text, order| {
        let mut run = glyph(text, 0);
        run["logicalOrder"] = json!(order);
        run
    };
    section.footer = Some(
        serde_json::from_value(json!({
            "rId": "f", "kind": "footer", "y": 80, "height": 10,
            "primitives": [footer_run("second footer", 1), footer_run("first footer", 0)],
        }))
        .unwrap(),
    );
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&section, &mut resources).unwrap();
    let mut ordered: Vec<_> = runs(&output.ops).collect();
    ordered.sort_by_key(|run| run.reading_index);
    assert_eq!(
        ordered
            .iter()
            .map(|run| run.text.as_str())
            .collect::<Vec<_>>(),
        [
            "marker",
            "paragraph",
            "later",
            "RTL marker",
            "RTL first",
            "RTL last",
            "watermark",
            "first header",
            "second header",
            "first footer",
            "second footer",
            "first note",
            "second note"
        ],
    );
    assert_eq!(output.artifacts[0].kind, ooxml_pdf::ArtifactKind::Other);
    assert_eq!(
        output.artifacts[1].kind,
        ooxml_pdf::ArtifactKind::PageNumber
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn rtl_glyph_clusters_follow_drawing_order() {
    let mut malformed = glyph("éx", 2);
    malformed["bidiLevel"] = json!(2);
    malformed["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 0, "advance": 3}));
    let mut valid = malformed.clone();
    valid["bidiLevel"] = json!(1);
    valid["rtl"] = json!(true);
    valid["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 4, "x": 4, "y": 10, "cluster": 0, "advance": 0}));
    malformed["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 3, "x": 7, "y": 10, "cluster": 1, "advance": 3}));
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![malformed, valid]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed[0].level, 2);
    assert!(placed[0].text.is_empty());
    assert_eq!(
        placed[0].clusters,
        [ooxml_pdf::Cluster {
            glyphs: 0..3,
            text: 0..0,
        }]
    );
    assert_eq!(placed[0].glyphs.len(), 3);
    assert_eq!(
        resources.warnings,
        [PdfWarning {
            page: Some(0),
            kind: PdfWarningKind::TextUnmapped,
        }]
    );
    assert_eq!(resources.unmapped_runs, 1);
    assert_eq!(placed[1].text, "éx");
    assert_eq!(placed[1].level, 1);
    assert_eq!(
        placed[1]
            .glyphs
            .iter()
            .map(|glyph| glyph.id)
            .collect::<Vec<_>>(),
        [1, 2, 4]
    );
    assert_eq!(
        placed[1].clusters,
        [
            ooxml_pdf::Cluster {
                glyphs: 0..1,
                text: 2..3,
            },
            ooxml_pdf::Cluster {
                glyphs: 1..3,
                text: 0..2,
            },
        ]
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn rtl_merge_uses_logical_separator_and_minimum_reading_rank() {
    let merged = painted(vec![rtl_word("cd", 2, 7.0), rtl_word("ab", 0, 1.0)]);
    let placed: Vec<_> = runs(&merged.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].text, "abcd");

    let mut separated = rtl_word("cd", 2, 7.0);
    separated["separatorBefore"] = json!("\n");
    assert_eq!(
        runs(&painted(vec![separated, rtl_word("ab", 0, 1.0)]).ops).count(),
        2
    );

    let mut middle = text_run("z", BASE_LATIN);
    middle["docStart"] = json!(1);
    let output = painted(vec![middle, rtl_word("cd", 2, 7.0), rtl_word("ab", 0, 1.0)]);
    let mut ordered: Vec<_> = runs(&output.ops).collect();
    ordered.sort_by_key(|run| run.reading_index);
    assert_eq!(
        ordered
            .iter()
            .map(|run| run.text.as_str())
            .collect::<Vec<_>>(),
        ["abcd", "z"]
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn rtl_segments_keep_paint_order_and_receive_logical_reading_indices() {
    let mut rtl = text_run("aB", BASE_LATIN);
    rtl["rtl"] = json!(true);
    rtl["smallCaps"] = json!(true);
    rtl["bidiLevel"] = json!(3);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![rtl]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed.len(), 2);
    assert_eq!(
        (placed[0].text.as_str(), placed[1].text.as_str()),
        ("B", "a")
    );
    assert!(placed[0].reading_index > placed[1].reading_index);
    assert!(placed.iter().all(|run| run.level == 3));
}

#[cfg(feature = "base-latin")]
#[test]
fn translucent_synthetic_bold_uses_an_isolated_round_stroke() {
    let mut bold = glyph("a", 0);
    bold["syntheticBold"] = json!(true);
    bold["opacity"] = json!(0.5);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![bold]), &mut resources).unwrap();
    let (opacity, run) = output
        .ops
        .iter()
        .find_map(|op| match op {
            Op::Group { opacity, ops } => Some((opacity, runs(ops).next().unwrap())),
            _ => None,
        })
        .unwrap();
    assert_eq!(*opacity, 0.5);
    assert!(
        matches!(&run.mode, ooxml_pdf::TextMode::FillStroke(stroke) if stroke.join == ooxml_pdf::LineJoin::Round)
    );
    assert!(matches!(&run.paint, ooxml_pdf::Paint::Solid(color) if color.a == 255));
}

#[cfg(feature = "base-latin")]
#[test]
fn synthetic_italic_shears_pdf_glyph_run_about_its_baseline() {
    let plain = glyph("a", 0);
    let mut italic = plain.clone();
    italic["syntheticItalic"] = json!(true);
    let mut resources = Resources::new(None, None, None);
    let plain_page = paint_display(&display_page(vec![plain]), &mut resources).unwrap();
    assert!(
        !plain_page
            .ops
            .iter()
            .any(|op| matches!(op, Op::Transform(_)))
    );

    let italic_page = paint_display(&display_page(vec![italic]), &mut resources).unwrap();
    let run = runs(&italic_page.ops).next().unwrap();
    let transform = italic_page
        .ops
        .iter()
        .find_map(|op| match op {
            Op::Transform(affine) => Some(*affine),
            _ => None,
        })
        .expect("synthetic italic emits a shear transform");
    assert_eq!(transform.0[0], 1.0);
    assert_eq!(transform.0[1], 0.0);
    assert_eq!(transform.0[2], -0.21);
    assert_eq!(transform.0[3], 1.0);
    assert!((transform.0[4] - 0.21 * run.origin.y).abs() < 1e-4);
    assert_eq!(transform.0[5], 0.0);

    resources.document.pages.push(italic_page);
    let pdf = ooxml_pdf::write(&resources.document, &ooxml_pdf::WriteOptions::default())
        .expect("sheared glyph run writes a valid PDF");
    assert!(pdf.bytes.starts_with(b"%PDF-"));
}

#[cfg(feature = "base-latin")]
#[test]
fn synthetic_italic_preserves_off_baseline_glyph_positions() {
    let apply_affine = |affine: ooxml_pdf::Affine, x: f32, y: f32| {
        let [a, b, c, d, e, f] = affine.0;
        (a * x + c * y + e, b * x + d * y + f)
    };

    let mut run_prim = json!({
        "kind": "glyphRun",
        "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12,
        "color": "#000000",
        "text": "a\u{0301}",
        "syntheticItalic": true,
        "glyphs": [
            {"id": 1, "x": 12.0, "y": 20.0, "cluster": 0, "advance": 6.0},
            {"id": 2, "x": 15.0, "y": 12.0, "cluster": 0, "advance": 0.0}
        ],
    });
    let mut resources = Resources::new(None, None, None);
    let page = paint_display(&display_page(vec![run_prim.clone()]), &mut resources).unwrap();
    let run = runs(&page.ops).next().unwrap();
    let transform = page
        .ops
        .iter()
        .find_map(|op| match op {
            Op::Transform(affine) => Some(*affine),
            _ => None,
        })
        .expect("synthetic italic emits a shear transform");

    let expected = [
        (12.0_f32 * PT, 20.0_f32 * PT),
        (15.0_f32 * PT, 12.0_f32 * PT),
    ];
    assert_eq!(run.glyphs.len(), expected.len());
    for (glyph, (expected_x, expected_y)) in run.glyphs.iter().zip(expected) {
        let (tx, ty) = apply_affine(transform, run.origin.x + glyph.x, run.origin.y + glyph.y);
        assert!(
            (tx - expected_x).abs() < 1e-4,
            "transformed x {tx} != expected {expected_x}"
        );
        assert!(
            (ty - expected_y).abs() < 1e-4,
            "transformed y {ty} != expected {expected_y}"
        );
    }

    resources.document.pages.push(page);
    let pdf = ooxml_pdf::write(&resources.document, &ooxml_pdf::WriteOptions::default())
        .expect("sheared glyph run with combining mark writes a valid PDF");
    assert!(pdf.bytes.starts_with(b"%PDF-"));

    let mut fonts = ooxml_text::FontStore::new();
    let owner = fonts
        .register_slice(ooxml_text::base_latin_face(false, false))
        .unwrap();
    let view = fonts
        .register_named_substitute(owner, "Lucida Bright")
        .unwrap();
    assert_ne!(fonts.advance_scale(view).unwrap(), 1.0);
    run_prim["fontId"] = json!(view.to_u32());
    let mut scaled_resources = Resources::new(None, None, None);
    let scaled_page = paint_page(
        &display_page(vec![run_prim]),
        0,
        &fonts,
        &Default::default(),
        &mut scaled_resources,
    )
    .unwrap();
    let scaled_run = runs(&scaled_page.ops).next().unwrap();
    let scaled_transform = scaled_page
        .ops
        .iter()
        .find_map(|op| match op {
            Op::Transform(affine) => Some(*affine),
            _ => None,
        })
        .expect("scaled synthetic italic emits a combined transform");
    for (glyph, (expected_x, expected_y)) in scaled_run.glyphs.iter().zip(expected) {
        let (tx, ty) = apply_affine(
            scaled_transform,
            scaled_run.origin.x + glyph.x,
            scaled_run.origin.y + glyph.y,
        );
        assert!(
            (tx - expected_x).abs() < 1e-4,
            "scaled transformed x {tx} != expected {expected_x}"
        );
        assert!(
            (ty - expected_y).abs() < 1e-4,
            "scaled transformed y {ty} != expected {expected_y}"
        );
    }
    scaled_resources.document.pages.push(scaled_page);
    let scaled_pdf = ooxml_pdf::write(
        &scaled_resources.document,
        &ooxml_pdf::WriteOptions::default(),
    )
    .expect("scaled sheared glyph run with combining mark writes a valid PDF");
    assert!(scaled_pdf.bytes.starts_with(b"%PDF-"));
}

#[cfg(feature = "base-latin")]
#[test]
fn glyph_budget_is_cumulative_and_resets_per_page() {
    let mut leader = text_run("\t", BASE_LATIN);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 600_000, "advance": 0});
    let single = display_page(vec![leader.clone()]);
    let mut resources = Resources::new(None, None, None);
    paint_display(&single, &mut resources).unwrap();
    paint_display(&single, &mut resources).unwrap();
    assert!(matches!(
        paint_display(&display_page(vec![leader.clone(), leader]), &mut resources),
        Err(Error::Render(error)) if error.contains("glyph budget")
    ));
}

#[cfg(feature = "base-latin")]
#[test]
fn leader_stamps_without_source_have_one_empty_cluster() {
    let mut leader = text_run("\t", BASE_LATIN);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 1, "advance": 4});
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![leader]), &mut resources).unwrap();
    let run = runs(&output.ops).next().unwrap();
    assert!(!run.glyphs.is_empty());
    assert!(run.text.is_empty());
    assert_eq!(
        run.clusters,
        [ooxml_pdf::Cluster {
            glyphs: 0..run.glyphs.len() as u32,
            text: 0..0,
        }]
    );
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
}

#[cfg(feature = "base-latin")]
#[test]
fn leader_level_uses_the_leaders_direction() {
    let mut leader = text_run(".", BASE_LATIN);
    leader["rtl"] = json!(true);
    leader["bidiLevel"] = json!(1);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 1, "advance": 4});
    let mut rtl = leader.clone();
    rtl["rtl"] = json!(false);
    rtl["bidiLevel"] = json!(0);
    rtl["leaderGlyphs"]["rtl"] = json!(true);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![leader, rtl]), &mut resources).unwrap();
    assert_eq!(
        runs(&output.ops).map(|run| run.level).collect::<Vec<_>>(),
        [0, 1]
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn leader_agreement_matches_pdf_text() {
    let mut mapped = text_run("...", BASE_LATIN);
    mapped["leaderGlyphs"] = json!({"glyph": ".", "count": 3, "advance": 4});
    let mut unmapped = text_run("\t", BASE_LATIN);
    unmapped["leaderGlyphs"] = json!({"glyph": ".", "count": 1, "advance": 4});
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    let output = paint_display(&display_page(vec![mapped, unmapped]), &mut resources).unwrap();
    let pdf_text: String = runs(&output.ops).map(|run| run.text.as_str()).collect();
    assert_eq!(pdf_text, "...");
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
    assert_eq!(resources.agreement.len(), 1);
    let texts: Vec<_> = resources.agreement[0]
        .iter()
        .map(|entry| entry.text.as_str())
        .collect();
    assert_eq!(texts, ["...", ""]);
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_some())
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn height_clipped_text_records_no_ink_box() {
    let mut clipped = glyph("a", 0);
    clipped["clipGroup"] = json!({"clip": {"x": 0, "y": 0, "w": 50, "h": 5}});
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![clipped]), &mut resources).unwrap();
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_none());

    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![glyph("a", 0)]), &mut resources).unwrap();
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_some());
}

#[cfg(feature = "base-latin")]
#[test]
fn clipped_run_keeps_its_text_counts() {
    let mut clipped = glyph("a", 0);
    clipped["clipGroup"] = json!({"clip": {"x": 0, "y": 0, "w": 50, "h": 5}});
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![clipped]), &mut resources).unwrap();
    assert_eq!(resources.text_counts, vec![[1, 1, 0, 0]]);
    assert_eq!(resources.agreement[0][0].text, "a");
    assert!(resources.agreement[0][0].ink.is_none());
}

#[cfg(feature = "base-latin")]
#[test]
fn unmapped_emoji_is_omitted_from_agreement_text() {
    let mut emoji = glyph("\u{1f600}", 0);
    emoji["glyphs"][0]["cluster"] = json!(99);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(
        &display_page(vec![glyph("a", 0), emoji, glyph("b", 0)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(
        resources.warnings,
        [PdfWarning {
            page: Some(0),
            kind: PdfWarningKind::TextUnmapped,
        }]
    );
    assert_eq!(resources.unmapped_runs, 1);
    assert_eq!(
        resources.agreement[0]
            .iter()
            .map(|entry| entry.text.as_str())
            .collect::<String>(),
        "ab"
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn notdef_segment_is_omitted_from_agreement_text() {
    let mut notdef = glyph("a", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![notdef]), &mut resources).unwrap();
    assert_eq!(
        resources.agreement[0]
            .iter()
            .map(|entry| entry.text.as_str())
            .collect::<String>(),
        ""
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn rtl_notdef_segment_keeps_agreement_text() {
    let mut notdef = glyph("a", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    notdef["bidiLevel"] = json!(1);
    notdef["rtl"] = json!(true);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![notdef]), &mut resources).unwrap();
    assert_eq!(
        resources.agreement[0]
            .iter()
            .map(|entry| entry.text.as_str())
            .collect::<String>(),
        "a"
    );
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_none())
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn unmapped_only_run_records_no_ink_box() {
    let mut emoji = glyph("\u{1f600}", 0);
    emoji["glyphs"][0]["cluster"] = json!(99);
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    paint_display(&display_page(vec![emoji]), &mut resources).unwrap();
    assert_eq!(resources.unmapped_runs, 1);
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_none())
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn soft_hyphen_is_always_dropped() {
    let run = |advance| {
        let mut primitive = glyph("a\u{ad}", 0);
        primitive["glyphs"]
            .as_array_mut()
            .unwrap()
            .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 1, "advance": advance}));
        primitive
    };
    for advance in [0, 3] {
        let mut resources = Resources::new(None, None, None);
        let output = paint_display(&display_page(vec![run(advance)]), &mut resources).unwrap();
        assert_eq!(
            runs(&output.ops)
                .map(|run| run.text.as_str())
                .collect::<String>(),
            "a"
        );
    }
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![glyph("a\u{ad}", 0)]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].text, "a");
    assert_eq!(
        placed[0].clusters,
        [ooxml_pdf::Cluster {
            glyphs: 0..1,
            text: 0..1,
        }]
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn unpainted_and_notdef_text_count_as_unmapped() {
    let mut empty = glyph("\u{1f600}", 0);
    empty["glyphs"] = json!([]);
    let mut notdef = glyph("\u{1f600}", 0);
    notdef["glyphs"][0]["id"] = json!(0);
    let mut resources = Resources::new(None, None, None);
    let output = paint_display(&display_page(vec![empty, notdef]), &mut resources).unwrap();
    let placed: Vec<_> = runs(&output.ops).collect();
    assert_eq!(placed.len(), 1);
    assert_eq!(placed[0].glyphs[0].id, 0);
    assert_eq!(resources.unmapped_runs, 2);
    assert!(resources.unmapped_pages.contains(&0));
    assert_eq!(
        resources.warnings,
        [PdfWarning {
            page: Some(0),
            kind: PdfWarningKind::TextUnmapped,
        }]
    );

    let mut resources = Resources::new(None, None, None);
    let output = paint_display(
        &display_page(vec![text_run("\u{1f600}", BASE_LATIN)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(resources.unmapped_runs, 1);
    for run in runs(&output.ops) {
        assert!(run.glyphs.iter().all(|glyph| glyph.id == 0));
    }
}

#[cfg(feature = "base-latin")]
#[test]
fn empty_or_whitespace_glyph_run_is_not_unmapped_and_has_no_ink() {
    let mut resources = Resources::new(None, None, None);
    resources.collect_agreement = true;
    let output = paint_display(
        &display_page(vec![glyph("", 0), glyph(" ", 0), glyph("  ", 0)]),
        &mut resources,
    )
    .unwrap();
    assert_eq!(runs(&output.ops).count(), 3);
    assert!(resources.warnings.is_empty());
    assert_eq!(resources.unmapped_runs, 0);
    assert!(resources.unmapped_pages.is_empty());
    assert_eq!(resources.agreement.len(), 1);
    assert!(
        resources.agreement[0]
            .iter()
            .all(|entry| entry.ink.is_none())
    );
}

#[cfg(feature = "base-latin")]
#[test]
fn writer_accepts_a_leader_line() {
    let mut leader = text_run("\t", BASE_LATIN);
    leader["leaderGlyphs"] = json!({"glyph": ".", "count": 3, "advance": 4});
    let (page, unmapped) = written_page(&display_page(vec![leader]));
    let run = runs(&page.ops).next().unwrap();
    assert_eq!(run.clusters[0].glyphs, 0..run.glyphs.len() as u32);
    assert_eq!(run.clusters[0].text, 0..0);
    assert_eq!(unmapped, 0);
}

#[cfg(feature = "base-latin")]
#[test]
fn writer_accepts_a_run_with_a_glyph_lacking_source() {
    let mut primitive = glyph("a", 0);
    primitive["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 99, "advance": 3}));
    let (page, unmapped) = written_page(&display_page(vec![primitive]));
    let run = runs(&page.ops).next().unwrap();
    assert!(run.text.is_empty());
    assert_eq!(run.clusters.len(), 1);
    assert_eq!(run.clusters[0].glyphs, 0..run.glyphs.len() as u32);
    assert_eq!(run.clusters[0].text, 0..0);
    assert_eq!(unmapped, 1);
}

#[cfg(feature = "base-latin")]
#[test]
fn writer_accepts_overlapping_clusters() {
    let mut primitive = glyph("ab", 0);
    primitive["glyphs"].as_array_mut().unwrap().extend([
        json!({"id": 2, "x": 4, "y": 10, "cluster": 1, "advance": 3}),
        json!({"id": 3, "x": 7, "y": 10, "cluster": 0, "advance": 3}),
    ]);
    let (page, unmapped) = written_page(&display_page(vec![primitive]));
    let run = runs(&page.ops).next().unwrap();
    assert_eq!(run.text, "ab");
    assert_eq!(run.clusters[0].glyphs, 0..3);
    assert_eq!(unmapped, 0);
}

#[cfg(feature = "base-latin")]
#[test]
fn writer_accepts_an_rtl_run() {
    let mut valid = glyph("éx", 2);
    valid["bidiLevel"] = json!(1);
    valid["rtl"] = json!(true);
    valid["glyphs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id": 2, "x": 4, "y": 10, "cluster": 0, "advance": 3}));
    let (page, _) = written_page(&display_page(vec![valid]));
    let run = runs(&page.ops).next().unwrap();
    assert_eq!(run.text, "éx");
    assert_eq!(run.level, 1);
}

#[cfg(feature = "base-latin")]
#[test]
fn writer_accepts_an_empty_segment() {
    let empty = json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": "a", "glyphs": [],
    });
    let (page, _) = written_page(&display_page(vec![empty, glyph("a", 0)]));
    assert_eq!(runs(&page.ops).count(), 1);
}

#[test]
fn text_counts_skip_default_ignorables_and_count_each_character_once() {
    assert_eq!(
        super::text::text_counts("a\u{200b}\u{ad}b c", &[0..1, 0..1, 6..7]),
        [4, 2, 1, 1]
    );
    assert_eq!(
        super::text::text_counts("\u{200b}\u{feff}", &[]),
        [0, 0, 0, 0]
    );
}
