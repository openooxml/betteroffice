#![cfg(feature = "pdf")]

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use std::collections::HashSet;

use betteroffice_pptx::{
    EditCtx, OpenOptions, PdfOptions, PdfWarning, PdfWarningKind, Presentation,
};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

const BLIPS: &[u8] = include_bytes!("../../pptx-render/tests/fixtures/blip-effects.pptx");

#[test]
fn the_facade_reports_picture_effects_only_when_dropped() {
    let output = open(BLIPS).export_pdf(&PdfOptions::default()).unwrap();
    assert!(contains(&output.bytes, b"/Subtype /Image"));
    assert!(contains(&output.bytes, b"/Interpolate true"));
    assert_eq!(
        output
            .warnings
            .iter()
            .any(|w| w.kind == PdfWarningKind::EffectDropped),
        !cfg!(feature = "raster")
    );
}

#[cfg(feature = "raster")]
mod pictures {
    use ooxml_pdf::{Document, ImageSource, Op};
    use pptx_render::pdf::{PdfBuilder, PdfSlide, PdfWarning};
    use pptx_render::{SlideRenderer, SurfaceDisplayList};
    use serde_json::{Value, json};

    use super::{BLIPS, PdfOptions, PdfWarningKind, contains, open};

    fn document(items: Value, bytes: &[u8], pages: u32) -> (Document, Vec<PdfWarning>) {
        let list: SurfaceDisplayList = serde_json::from_value(json!({
            "contractVersion": 1, "width": 10000, "height": 10000,
            "primitives": items
        }))
        .unwrap();
        let renderer = SlideRenderer::new();
        let mut builder = PdfBuilder::new();
        let mut pictures = pptx_raster::PdfPictures::default();
        for index in 0..pages {
            let slide = PdfSlide {
                list: &list,
                fonts: renderer.fonts(),
                media: &|_| Some(bytes.to_vec()),
                index,
                destination: &|_| None,
            };
            builder
                .add_slide_with_pictures(slide, Some(&mut pictures), None)
                .unwrap();
        }
        builder.finish()
    }

    fn image() -> Value {
        json!({
            "kind": "image", "objectId": 0, "name": "Background",
            "x": 0, "y": 0, "w": 16, "h": 4, "assetId": "picture"
        })
    }

    #[test]
    fn a_picture_past_the_pixel_cap_is_drawn_smaller() {
        let (width, height) = (8200, 4100);
        let mut bytes = Vec::new();
        let mut encoder = png::Encoder::new(&mut bytes, width, height);
        encoder.set_color(png::ColorType::Grayscale);
        let mut writer = encoder.write_header().unwrap();
        writer
            .write_image_data(&vec![90; (width * height) as usize])
            .unwrap();
        drop(writer);
        let (doc, warnings) = document(json!([image()]), &bytes, 2);
        assert!(warnings.is_empty());
        assert_eq!(doc.images.len(), 1);
        let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
        assert!(output.warnings.is_empty(), "{:?}", output.warnings);
        assert!(contains(&output.bytes, b"/Width 4096"));
        assert!(contains(&output.bytes, b"/Height 2048"));

        let cut = &bytes[..bytes.len() / 2];
        let (doc, _) = document(json!([image()]), cut, 1);
        let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
        assert_eq!(output.warnings.len(), 1);
        assert!(!contains(&output.bytes, b"/Subtype /Image"));
    }

    #[test]
    fn duotone_pixels_match_png_and_are_shared_across_slides() {
        let deck = open(BLIPS);
        let list = deck.render_slide(0).unwrap().display_list;
        let duo = list.primitives.iter().find(
            |item| matches!(item, pptx_render::Primitive::Image { name, .. } if name == "Duotone"),
        );
        let duo = duo.unwrap();
        let (doc, warnings) = document(json!([duo]), &deck.media()[0].bytes, 2);
        assert!(warnings.is_empty());
        assert_eq!(doc.images.len(), 1);
        let ImageSource::Rgba8 { pixels, .. } = &doc.images[0].source else {
            panic!("expected duotone pixels");
        };
        assert_eq!(&pixels[..4], &[216, 216, 216, 255]);
        for page in doc.pages {
            assert!(
                page.ops
                    .iter()
                    .any(|op| matches!(op, Op::Image { image, .. } if image.0 == 0))
            );
        }
    }

    #[test]
    fn jpeg_stays_encoded_under_a_crop_and_opacity() {
        let jpeg = include_bytes!("../../ooxml-raster/tests/fixtures/progressive-444.jpg");
        let mut crop = image();
        crop["crop"] = json!({"left": 0.25});
        crop["effects"] = json!([{"kind": "alpha", "amount": 0.5}]);
        let (doc, warnings) = document(json!([image(), crop]), jpeg, 1);
        assert!(warnings.is_empty());
        assert_eq!(doc.images.len(), 1);
        assert!(
            doc.pages[0]
                .ops
                .iter()
                .any(|op| matches!(op, Op::Image { opacity: 0.5, .. }))
        );
        let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
        assert!(contains(&output.bytes, jpeg));
    }

    #[test]
    fn a_png_without_its_closing_chunk_is_drawn() {
        let mut png = Vec::new();
        let mut encoder = png::Encoder::new(&mut png, 1, 1);
        encoder.set_color(png::ColorType::Rgb);
        let mut writer = encoder.write_header().unwrap();
        writer.write_image_data(&[24, 80, 160]).unwrap();
        drop(writer);
        assert!(png.ends_with(b"IEND\xaeB`\x82"));
        png.truncate(png.len() - 12);
        let (doc, warnings) = document(json!([image()]), &png, 1);
        assert!(warnings.is_empty());
        let output = ooxml_pdf::write(&doc, &Default::default()).unwrap();
        assert!(output.warnings.is_empty(), "{:?}", output.warnings);
        assert!(contains(&output.bytes, b"/Subtype /Image"));
    }

    #[test]
    fn svg_and_its_cropped_tile_have_distinct_pixels() {
        let svg = br##"<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="2" height="4" fill="#ff0000"/></svg>"##;
        let mut tile = image();
        tile["crop"] = json!({"right": 0.5});
        tile["tile"] = json!({"scaleX": 1, "scaleY": 1});
        let (doc, warnings) = document(json!([image(), tile]), svg, 1);
        assert_eq!(warnings.len(), 1);
        assert_eq!(warnings[0].kind, PdfWarningKind::PictureRasterized);
        assert_eq!(doc.images.len(), 2);
        let ImageSource::Rgba8 {
            width,
            height,
            pixels,
        } = &doc.images[1].source
        else {
            panic!("expected tile pixels");
        };
        assert_eq!((*width, *height), (32, 8));
        assert!(
            pixels
                .as_chunks::<4>()
                .0
                .iter()
                .all(|p| p[0] == 255 && p[3] > 250)
        );
        assert!(doc.pages[0].ops.iter().any(|op| {
            matches!(op, Op::Image { image, rect, .. } if image.0 == 1 && rect.width == 12.0)
        }));
    }

    #[test]
    fn only_unexpanded_metafiles_warn() {
        let paths = include_bytes!("../../pptx-render/tests/fixtures/metafile-pictures.pptx");
        let fallback =
            include_bytes!("../../pptx-render/tests/fixtures/metafile-svg-pictures.pptx");
        for (bytes, rasterized) in [(paths.as_slice(), false), (fallback.as_slice(), true)] {
            let output = open(bytes).export_pdf(&PdfOptions::default()).unwrap();
            assert_eq!(
                output
                    .warnings
                    .iter()
                    .any(|w| w.kind == PdfWarningKind::PictureRasterized),
                rasterized
            );
            assert_eq!(contains(&output.bytes, b"/Subtype /Image"), rasterized);
        }
    }

    fn shadowed_shape() -> Value {
        json!({
            "kind": "shape", "objectId": 2, "name": "card", "geometry": "rect",
            "x": 50, "y": 50, "w": 40, "h": 10,
            "transform": {"rotationDeg": 90},
            "path": [{"type":"move","x":0,"y":0},{"type":"line","x":1,"y":0},
                     {"type":"line","x":1,"y":1},{"type":"line","x":0,"y":1},{"type":"close"}],
            "fill": {"kind":"solid","color":"#000000"},
            "shadow": {"color":"#00000080","blur":2,"dx":5}
        })
    }

    #[test]
    fn shadow_reuse_ignores_shape_identity_but_preserves_each_paint_change() {
        let mut card = shadowed_shape();
        card["transform"] = json!({});
        let mut renamed = card.clone();
        renamed["objectId"] = json!(17);
        renamed["shapeId"] = json!("copy");
        renamed["name"] = json!("Copy");
        for (field, value) in [
            ("/shadow/blur", json!(5)),
            ("/shadow/color", json!("#FF000080")),
            ("/x", json!(51)),
            ("/fill/color", json!("#00000040")),
            ("/path/1/x", json!(0.5)),
            ("/transform", json!({"rotationDeg": 90})),
        ] {
            let mut changed = card.clone();
            *changed.pointer_mut(field).unwrap() = value;
            let (doc, warnings) = document(json!([card, renamed, changed]), &[], 2);
            assert!(warnings.is_empty(), "{field}: {warnings:?}");
            assert_eq!(doc.images.len(), 2, "{field}");
            let layers: Vec<_> = doc.pages[0]
                .ops
                .iter()
                .filter_map(|op| match op {
                    Op::Image { image, rect, .. } => Some((&doc.images[image.0 as usize], rect)),
                    _ => None,
                })
                .collect();
            assert_eq!(layers[0], layers[1], "{field}");
            assert_ne!(layers[0], layers[2], "{field}");
            assert_eq!(doc.pages[0].ops[1..], doc.pages[1].ops[1..]);
        }
    }

    #[test]
    fn a_picture_shadow_depends_on_opacity_crop_and_source() {
        let mut original = image();
        original["shadow"] = json!({"color":"#00000080", "blur":2, "dy":5});
        let mut faded = original.clone();
        faded["effects"] = json!([{"kind":"alpha","amount":0.5}]);
        let mut cropped = original.clone();
        cropped["crop"] = json!({"left":0.25});
        let mut other = original.clone();
        other["assetId"] = json!("other");
        let jpeg = include_bytes!("../../ooxml-raster/tests/fixtures/progressive-444.jpg");
        let (doc, warnings) = document(json!([original, faded, cropped, other]), jpeg, 2);
        assert!(warnings.is_empty());
        assert_eq!(doc.images.len(), 6);
        assert_ne!(doc.images[1], doc.images[2]);
        assert_eq!(doc.pages[0].ops[1..], doc.pages[1].ops[1..]);
    }

    #[test]
    fn rotated_shadow_is_already_in_page_space() {
        let (doc, warnings) = document(json!([shadowed_shape()]), &[], 1);
        assert!(warnings.is_empty());
        let ops = &doc.pages[0].ops;
        let pos = ops
            .iter()
            .position(|op| matches!(op, Op::Image { .. }))
            .unwrap();
        let Op::Image { rect, .. } = &ops[pos] else {
            unreachable!()
        };
        assert!(rect.height > rect.width);
        assert!((rect.x + rect.width / 2.0 - 75.0 * 0.75).abs() < 0.5);
        let Op::Transform(inverse) = &ops[pos - 1] else {
            panic!("missing inverse")
        };
        assert!((inverse.0[1] + 1.0).abs() < 0.001);
        assert!(matches!(ops[pos + 2], Op::FillPath { .. }));
    }

    #[test]
    fn oversized_shadows_and_refused_vectors_leave_the_shape() {
        let mut card = shadowed_shape();
        card["w"] = json!(9000);
        card["h"] = json!(9000);
        let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="9999999" height="9999999"/>"#;
        let (doc, warnings) = document(json!([card, image()]), svg, 1);
        let kinds: Vec<_> = warnings.into_iter().map(|w| w.kind).collect();
        assert!(kinds.contains(&PdfWarningKind::EffectDropped));
        assert!(kinds.contains(&PdfWarningKind::ImageUndecodable));
        assert!(doc.images.is_empty());
        let fills = doc.pages[0]
            .ops
            .iter()
            .filter(|op| matches!(op, Op::FillPath { .. }));
        assert_eq!(fills.count(), 2);
    }

    #[test]
    fn a_refused_tile_does_not_hide_the_next_picture_or_its_shadow() {
        let mut tile = image();
        tile["tile"] = json!({"scaleX":1, "scaleY":1});
        tile["w"] = json!(100000);
        let mut mark = image();
        mark["shadow"] = json!({"color":"#00000080", "blur":2, "dy":5});
        let deck = open(BLIPS);
        let (doc, warnings) = document(json!([tile, mark]), &deck.media()[0].bytes, 1);
        assert_eq!(warnings.len(), 1);
        assert_eq!(warnings[0].kind, PdfWarningKind::ImageUndecodable);
        let mut images = doc.pages[0].ops.iter().filter_map(|op| match op {
            Op::Image { image, .. } => Some(&doc.images[image.0 as usize].source),
            _ => None,
        });
        assert!(matches!(images.next(), Some(ImageSource::Rgba8 { .. })));
        assert!(matches!(images.next(), Some(ImageSource::Encoded(_))));
    }
}

fn open(bytes: &[u8]) -> Presentation {
    with_fonts(Presentation::open(bytes).unwrap())
}

fn with_fonts(mut presentation: Presentation) -> Presentation {
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

fn deck() -> Presentation {
    open(FIXTURE)
}

/// Counts page objects without counting the `/Pages` node.
fn page_count(pdf: &[u8]) -> usize {
    let needle = b"/Type /Page";
    let mut count = 0;
    let mut start = 0;
    while let Some(offset) = pdf[start..]
        .windows(needle.len())
        .position(|window| window == needle)
    {
        let after = start + offset + needle.len();
        if pdf.get(after) != Some(&b's') {
            count += 1;
        }
        start = after;
    }
    count
}

fn contains(pdf: &[u8], needle: &[u8]) -> bool {
    pdf.windows(needle.len()).any(|window| window == needle)
}

fn deck_with_hidden_second_slide() -> Presentation {
    open(&linked_deck(&[("a", false), ("b", true), ("c", false)]))
}

fn page_links(pdf: &str) -> Vec<&str> {
    pdf.split("\nendobj")
        .filter(|page| page.contains("/Type /Page\n"))
        .map(|page| {
            let Some((_, refs)) = page.split_once("/Annots [") else {
                return "";
            };
            let (id, _) = refs.split_once(" R").unwrap();
            let (_, object) = pdf.split_once(&format!("\n{id} obj\n")).unwrap();
            let (annotation, _) = object.split_once("\nendobj").unwrap();
            let (_, uri) = annotation.split_once("/URI (https://example.com/").unwrap();
            uri.split_once(')').unwrap().0
        })
        .collect()
}

fn assert_pages(deck: &Presentation, visible: &[&str], all: &[&str]) {
    let reopened = open(&deck.save().unwrap());
    for (include_hidden, expected) in [(false, visible), (true, all)] {
        let options = PdfOptions::default().include_hidden(include_hidden);
        for presentation in [deck, &reopened] {
            let export = presentation.export_pdf(&options).unwrap();
            assert_eq!(
                page_links(&String::from_utf8_lossy(&export.bytes)),
                expected
            );
        }
    }
}

#[test]
fn moving_a_hidden_slide_to_the_front() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    deck.move_slide(&EditCtx::local("pdf"), &ids[1], 0).unwrap();
    assert_pages(&deck, &["a", "c"], &["b", "a", "c"]);
}

#[test]
fn hiding_one_slide_and_showing_another() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    let ctx = EditCtx::local("pdf");
    deck.set_slide_hidden(&ctx, &ids[0], true).unwrap();
    assert_pages(&deck, &["c"], &["a", "b", "c"]);
    deck.set_slide_hidden(&ctx, &ids[1], false).unwrap();
    assert_pages(&deck, &["b", "c"], &["a", "b", "c"]);
}

#[test]
fn a_copy_stays_hidden_after_deleting_the_original() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    let ctx = EditCtx::local("pdf");
    deck.duplicate_slide(&ctx, &ids[1], 3).unwrap();
    deck.delete_slide(&ctx, &ids[1]).unwrap();
    assert_pages(&deck, &["a", "c"], &["a", "c", "b"]);
}

#[test]
fn inserting_a_slide_before_a_hidden_slide() {
    let deck = deck_with_hidden_second_slide();
    deck.insert_slide(&EditCtx::local("pdf"), 1, None).unwrap();
    assert_pages(&deck, &["a", "", "c"], &["a", "", "b", "c"]);
    let export = deck
        .export_pdf(&PdfOptions::default().slides([3, 2]))
        .unwrap();
    assert_eq!(page_links(&String::from_utf8_lossy(&export.bytes)), ["c"]);
    assert!(contains(&export.bytes, b"(slide-3)"));
}

#[test]
fn deleting_a_visible_slide_before_a_hidden_slide() {
    let deck = deck_with_hidden_second_slide();
    let ids = deck.slide_ids().unwrap();
    deck.delete_slide(&EditCtx::local("pdf"), &ids[0]).unwrap();
    assert_pages(&deck, &["c"], &["b", "c"]);
}

#[test]
fn a_legacy_session_warns_for_each_slide_of_unknown_visibility() {
    let update =
        include_bytes!("../../pptx-edit/tests/fixtures/deck-schema-v2-connectors.update.bin");
    let deck = with_fonts(Presentation::open_from_update(update, 87, None).unwrap());
    let count = deck.slide_ids().unwrap().len();
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(page_count(&export.bytes), count);
    let pages: Vec<_> = export
        .warnings
        .iter()
        .filter(|warning| warning.kind == PdfWarningKind::VisibilityUnknown)
        .map(|warning| warning.page)
        .collect();
    assert_eq!(pages, (0..count as u32).map(Some).collect::<Vec<_>>());
}

#[test]
fn every_slide_becomes_one_vector_page() {
    let presentation = deck();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert!(export.bytes.starts_with(b"%PDF-"));
    assert_eq!(page_count(&export.bytes), presentation.slides().len());
    assert!(
        export.warnings.is_empty(),
        "unexpected warnings: {:?}",
        export.warnings
    );
}

#[test]
fn text_is_embedded_and_mapped_back_to_characters() {
    let export = deck().export_pdf(&PdfOptions::default()).unwrap();
    assert!(
        contains(&export.bytes, b"/FontFile"),
        "the PDF embeds no font program"
    );
    assert!(
        contains(&export.bytes, b"/ToUnicode"),
        "the PDF maps no glyph back to text, so the text is not selectable"
    );
}

#[test]
fn only_the_requested_slides_are_exported() {
    let export = deck()
        .export_pdf(&PdfOptions::default().slides([2, 0]))
        .unwrap();
    assert_eq!(page_count(&export.bytes), 2);
}

#[test]
fn a_slide_past_the_deck_is_refused() {
    let error = deck()
        .export_pdf(&PdfOptions::default().slides([9]))
        .unwrap_err()
        .to_string();
    assert!(error.contains("out of range"), "{error}");
}

#[test]
fn hidden_slides_are_left_out_unless_requested() {
    let presentation = deck_with_hidden_second_slide();
    let visible = presentation.slides().len() - 1;
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert_eq!(page_count(&export.bytes), visible);
    let export = presentation
        .export_pdf(&PdfOptions::default().include_hidden(true))
        .unwrap();
    assert_eq!(page_count(&export.bytes), visible + 1);
}

fn assert_bookmarks(bytes: &[u8], expected: &[(usize, &str)]) {
    let pdf = String::from_utf8_lossy(bytes);
    let items: Vec<_> = pdf
        .split("\nendobj")
        .filter(|item| item.contains("/Title "))
        .collect();
    assert_eq!(items.len(), expected.len());
    assert_eq!(pdf.matches("/XYZ ").count(), expected.len());
    for (item, (index, title)) in items.iter().zip(expected) {
        assert!(item.contains(&format!("/Title ({title})")), "{item}");
        assert!(item.contains(&format!("/Dest (slide-{index})")), "{item}");
        assert!(!item.contains("/First "));
        assert_eq!(pdf.matches(&format!("(slide-{index}) [")).count(), 1);
    }
}

#[test]
fn bookmarks_follow_edited_titles_and_deck_positions() {
    let field = support::field("slidenum", "99");
    let title = support::placeholder(
        2,
        "ctrTitle",
        &format!("<a:p><a:r><a:t>  Part</a:t></a:r><a:br/>{field}</a:p>"),
        false,
    );
    let hidden = support::placeholder(
        2,
        "title",
        &(support::text("Hidden") + &support::text("title  ")),
        false,
    );
    let body = plain_shape("Body only");
    let deck = open(&support::deck(
        &[(&title, false), (&hidden, true), (&body, false)],
        "",
        "",
        "",
        Some(7),
    ));
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    assert_bookmarks(&export.bytes, &[(0, "Part 7"), (2, "Slide 3")]);
    let ctx = EditCtx::local("pdf");
    let slide = &deck.snapshot().unwrap().slides[0];
    let story = &slide.shapes[0].text_stories[0];
    deck.insert_text(&ctx, &story.id, 0, "New ", &Default::default())
        .unwrap();
    deck.move_slide(&ctx, &slide.id, 2).unwrap();
    let export = deck
        .export_pdf(&PdfOptions::default().include_hidden(true))
        .unwrap();
    assert_bookmarks(
        &export.bytes,
        &[(0, "Hidden title"), (1, "Slide 2"), (2, "New Part 9")],
    );
}

#[test]
fn a_bookmark_is_the_title_as_typed_and_the_first_that_has_text() {
    let titled = |id, kind: &str, caps: &str, text: &str| {
        let run = format!(r#"<a:p><a:r><a:rPr cap="{caps}"/><a:t>{text}</a:t></a:r></a:p>"#);
        support::placeholder(id, kind, &run, false)
    };
    let all = titled(2, "title", "all", "Quarterly Review");
    let small = titled(2, "ctrTitle", "small", "Annual Report");
    let empty = support::placeholder(2, "title", "<a:p/>", false);
    let second = empty + &titled(3, "title", "none", "Second title");
    let deck = open(&support::deck(
        &[(&all, false), (&small, false), (&second, false)],
        "",
        "",
        "",
        None,
    ));
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    assert_bookmarks(
        &export.bytes,
        &[
            (0, "Quarterly Review"),
            (1, "Annual Report"),
            (2, "Second title"),
        ],
    );
}

#[test]
fn a_bookmark_shows_symbol_letters_and_leaves_out_titles_of_the_master() {
    let symbols = r#"<a:p><a:r><a:rPr cap="all"><a:latin typeface="Symbol"/></a:rPr><a:t>abc</a:t></a:r><a:r><a:t> rays</a:t></a:r></a:p>"#;
    let title = support::placeholder(2, "title", symbols, false);
    let frame =
        r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>"#;
    let template = support::placeholder(11, "title", &support::text("Template"), false)
        .replace("<p:spPr/>", frame);
    let body = plain_shape("Body only");
    let deck = open(&support::deck(
        &[(&title, false), (&body, false)],
        "",
        "",
        &support::group(&template),
        None,
    ));
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes).to_uppercase();
    assert!(pdf.contains("/TITLE <FEFF03B103B203C700200072006100790073>"));
    assert!(pdf.contains("/TITLE (SLIDE 2)"));
    assert!(!pdf.contains("(TEMPLATE)"));
}

#[test]
fn pdf_language_uses_the_deck_default_then_first_level_master_styles() {
    let title = r#"<p:titleStyle><a:lvl1pPr><a:defRPr lang="de-CH"/></a:lvl1pPr></p:titleStyle>"#;
    let body = r#"<p:bodyStyle><a:lvl1pPr><a:defRPr lang="fr"/></a:lvl1pPr></p:bodyStyle>"#;
    let master = format!("<p:txStyles>{title}{body}</p:txStyles>");
    let export_with = |lang: Option<&str>, styles: &str, place: &str| {
        let mut bytes = support::deck(&[("", false)], "", styles, "", None);
        if let Some(lang) = lang {
            let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
            let (_, xml) = parts
                .iter_mut()
                .find(|(name, _)| name == "ppt/presentation.xml")
                .unwrap();
            let style = format!(
                r#"<p:defaultTextStyle><a:{place}><a:defRPr lang="{lang}"/></a:{place}></p:defaultTextStyle>"#
            );
            *xml = String::from_utf8_lossy(xml)
                .replace("</p:presentation>", &format!("{style}</p:presentation>"))
                .into_bytes();
            bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        }
        let output = open(&bytes).export_pdf(&PdfOptions::default()).unwrap();
        output.bytes
    };
    let export = |lang: Option<&str>, styles: &str| export_with(lang, styles, "defPPr");
    assert!(contains(&export(Some("en-US"), &master), b"/Lang (en-US)"));
    for unusable in ["", "x-none", "0409", "en_US"] {
        let bytes = export(Some(unusable), &master);
        assert!(contains(&bytes, b"/Lang (de-CH)"), "{unusable}");
    }
    assert!(contains(
        &export(Some(" it-IT "), &master),
        b"/Lang (it-IT)"
    ));
    let first_level = export_with(Some("ja"), &master, "lvl1pPr");
    assert!(contains(&first_level, b"/Lang (ja)"));
    let other = r#"<p:otherStyle><a:lvl1pPr><a:defRPr lang="nl"/></a:lvl1pPr></p:otherStyle>"#;
    let other = format!("<p:txStyles>{other}</p:txStyles>");
    assert!(contains(&export(Some("x-none"), &other), b"/Lang (nl)"));
    assert!(contains(&export(None, &master), b"/Lang (de-CH)"));
    let body_only = format!("<p:txStyles>{body}</p:txStyles>");
    assert!(contains(&export(None, &body_only), b"/Lang (fr)"));
    assert!(!contains(&export(None, ""), b"/Lang "));
    assert!(!contains(&export(Some("en_US"), ""), b"/Lang "));
}

#[test]
fn selecting_only_a_hidden_slide_has_nothing_to_write() {
    let presentation = deck_with_hidden_second_slide();
    let error = presentation
        .export_pdf(&PdfOptions::default().slides([1]))
        .unwrap_err()
        .to_string();
    assert!(error.contains("no visible slides"), "{error}");
}

#[test]
fn max_bytes_is_enforced() {
    let presentation = deck();
    let error = presentation
        .export_pdf(&PdfOptions::default().max_bytes(16))
        .unwrap_err()
        .to_string();
    assert!(error.contains("limit"), "{error}");
}

#[test]
fn metadata_lands_in_the_document_info() {
    let export = deck()
        .export_pdf(
            &PdfOptions::default()
                .title("Quarterly review")
                .author("Rune"),
        )
        .unwrap();
    assert!(contains(&export.bytes, b"Quarterly review"));
    assert!(contains(&export.bytes, b"Rune"));
}

fn fontless_deck() -> Presentation {
    let options = OpenOptions::default();
    #[cfg(feature = "fonts")]
    let options = OpenOptions {
        font_source: betteroffice_pptx::fonts::FontSource::Backstop,
        ..options
    };
    Presentation::open_with_options(FIXTURE, &options).unwrap()
}

#[cfg(any(not(feature = "raster"), target_arch = "wasm32"))]
#[test]
fn a_deck_without_a_font_is_refused_without_a_backstop() {
    use betteroffice_pptx::{Error, RenderError};

    let error = fontless_deck()
        .export_pdf(&PdfOptions::default())
        .unwrap_err();
    assert!(matches!(error, Error::Render(RenderError::NoFont)));
    assert!(error.to_string().contains("no font"), "{error}");
}

#[cfg(all(feature = "raster", not(target_arch = "wasm32")))]
#[test]
fn a_deck_without_a_font_reports_the_substitution() {
    let presentation = fontless_deck();
    let export = presentation.export_pdf(&PdfOptions::default()).unwrap();
    assert!(
        export
            .warnings
            .iter()
            .any(|warning| warning.kind == PdfWarningKind::FontSubstituted),
        "expected a substitution warning, got {:?}",
        export.warnings
    );
}

const HYPERLINK_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const SLIDE_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";

fn text_shape(paragraphs: &str) -> String {
    support::placeholder(2, "body", paragraphs, false)
        .replace(r#"<p:ph type="body"/>"#, "")
        .replace(
            "<p:spPr/>",
            r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
        )
}

fn plain_shape(text: &str) -> String {
    support::placeholder(
        2,
        "body",
        &format!(r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>{text}</a:t></a:r></a:p>"#),
        false,
    )
}

fn with_slide_relationship(bytes: Vec<u8>, slide: usize, relationship: &str) -> Vec<u8> {
    let name = format!("ppt/slides/_rels/slide{slide}.xml.rels");
    with_relationship(bytes, &name, relationship)
}

fn with_relationship(bytes: Vec<u8>, name: &str, relationship: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let rels = parts.iter_mut().find(|(part, _)| part == name).unwrap();
    let xml = String::from_utf8(std::mem::take(&mut rels.1)).unwrap();
    rels.1 = xml
        .replacen(
            "</Relationships>",
            &format!("{relationship}</Relationships>"),
            1,
        )
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn linked_deck(slides: &[(&str, bool)]) -> Vec<u8> {
    let run = r#"<a:r><a:rPr lang="en-US" sz="2400"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Example site</a:t></a:r>"#;
    let shape = text_shape(&format!("<a:p>{run}</a:p>"));
    let shapes: Vec<_> = slides
        .iter()
        .map(|&(_, hidden)| (shape.as_str(), hidden))
        .collect();
    let mut bytes = support::deck(&shapes, "", "", "", None);
    for (index, (path, _)) in slides.iter().enumerate() {
        bytes = with_slide_relationship(
            bytes,
            index + 1,
            &format!(
                r#"<Relationship Id="rId2" Type="{HYPERLINK_REL}" Target="https://example.com/{path}" TargetMode="External"/>"#
            ),
        );
    }
    bytes
}

#[test]
fn shape_and_text_links_prefer_the_original_then_the_surviving_copy() {
    let click = r#"<a:hlinkClick r:id="go" action="ppaction://hlinksldjump"/>"#;
    let shape = text_shape(&format!(
        r#"<a:p><a:r><a:rPr sz="2400">{click}</a:rPr><a:t>Go</a:t></a:r></a:p>"#
    ))
    .replace(
        r#"name="body"/>"#,
        &format!(r#"name="body">{click}</p:cNvPr>"#),
    );
    let bytes = with_slide_relationship(
        support::deck(&[(&shape, false), ("", false)], "", "", "", None),
        1,
        &format!(r#"<Relationship Id="go" Type="{SLIDE_REL}" Target="slide2.xml"/>"#),
    );
    let deck = open(&bytes);
    let ctx = EditCtx::local("pdf");
    let original = &deck.slide_ids().unwrap()[1];
    deck.duplicate_slide(&ctx, original, 0).unwrap();
    let check = |options, target| {
        let export = deck.export_pdf(&options).unwrap();
        let pdf = String::from_utf8_lossy(&export.bytes);
        assert_eq!(pdf.matches("/Subtype /Link").count(), 2);
        assert_eq!(pdf.matches(&format!("/D (slide-{target})")).count(), 2);
    };
    check(PdfOptions::default(), 2);
    check(PdfOptions::default().slides([1, 2]), 2);
    deck.delete_slide(&ctx, original).unwrap();
    check(PdfOptions::default(), 0);
    deck.delete_slide(&ctx, &deck.slide_ids().unwrap()[0])
        .unwrap();
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    assert!(!contains(&export.bytes, b"/Subtype /Link"));
    let warnings: Vec<_> = export
        .warnings
        .iter()
        .filter(|w| {
            matches!(
                w.kind,
                PdfWarningKind::DestinationMissing { .. } | PdfWarningKind::LinkSchemeRejected
            )
        })
        .collect();
    assert_eq!(warnings.len(), 1);
    assert_eq!(warnings[0].page, Some(0));
    assert!(matches!(
        warnings[0].kind,
        PdfWarningKind::DestinationMissing { .. }
    ));
}

#[test]
fn diagram_clicks_use_drawing_relationships_and_skip_the_split_label() {
    let frame = r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Diagram"/></p:nvGraphicFramePr>
      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></p:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
        <dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="dm"/>
      </a:graphicData></a:graphic></p:graphicFrame>"#;
    let bytes = with_slide_relationship(
        support::deck(&[(frame, false)], "", "", "", None),
        1,
        &format!(
            r#"<Relationship Id="dm" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
               <Relationship Id="first" Type="{HYPERLINK_REL}" Target="https://example.com/wrong" TargetMode="External"/>"#
        ),
    );
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let shape = |x, link: &str, body: &str| {
        format!(
            r#"<dsp:sp modelId="{x}"><dsp:nvSpPr><dsp:cNvPr id="0" name="">{link}</dsp:cNvPr></dsp:nvSpPr>
               <dsp:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></dsp:spPr>{body}</dsp:sp>"#
        )
    };
    let label = r#"<dsp:txXfrm><a:off x="0" y="457200"/><a:ext cx="914400" cy="457200"/></dsp:txXfrm>
      <dsp:txBody><a:bodyPr/><a:p><a:r><a:t>Go</a:t></a:r></a:p></dsp:txBody>"#;
    let first = shape(0, r#"<a:hlinkClick r:id="first"/>"#, label);
    let middle = shape(914400, "", "");
    let last = shape(1828800, r#"<a:hlinkClick r:id="last"/>"#, "");
    parts.push((
        "ppt/diagrams/drawing1.xml".into(),
        format!(
            r#"<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
               xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
               <dsp:spTree>{first}{middle}{last}</dsp:spTree></dsp:drawing>"#
        )
        .into_bytes(),
    ));
    parts.push((
        "ppt/diagrams/_rels/drawing1.xml.rels".into(),
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
               <Relationship Id="first" Type="{HYPERLINK_REL}" Target="https://example.com/first" TargetMode="External"/>
               <Relationship Id="last" Type="{HYPERLINK_REL}" Target="https://example.com/last" TargetMode="External"/>
               </Relationships>"#
        )
        .into_bytes(),
    ));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let deck = open(&bytes);
    assert_eq!(deck.package().diagram_drawings[0].shapes.len(), 4);
    for copies in 1..=2 {
        if copies == 2 {
            deck.duplicate_slide(&EditCtx::local("pdf"), &deck.slide_ids().unwrap()[0], 1)
                .unwrap();
        }
        let export = deck.export_pdf(&PdfOptions::default()).unwrap();
        let pdf = String::from_utf8_lossy(&export.bytes);
        assert_eq!(pdf.matches("/Subtype /Link").count(), 2 * copies);
        for (link, rect) in [("first", "[72 261 144 333]"), ("last", "[216 261 288 333]")] {
            let uri = format!("/URI (https://example.com/{link})");
            let rect = format!("/Rect {rect}");
            assert_eq!(
                pdf.split("\nendobj")
                    .filter(|obj| obj.contains(&uri) && obj.contains(&rect))
                    .count(),
                copies
            );
        }
    }
    let missing = with_slide_relationship(
        bytes,
        1,
        r#"<Relationship Id="drawing" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing99.xml"/>"#,
    );
    let export = open(&missing).export_pdf(&PdfOptions::default()).unwrap();
    assert!(!contains(&export.bytes, b"/Subtype /Link"));
    assert!(export.warnings.contains(&PdfWarning {
        page: Some(0),
        kind: PdfWarningKind::OpUnsupported,
    }));
}

#[test]
fn straight_connector_clicks_have_width_and_broken_relationships_follow_text() {
    let connector = |id, cx, cy, click: &str| {
        format!(
            r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{id}" name="Line"><a:hlinkClick {click}/></p:cNvPr></p:nvCxnSpPr>
               <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
               <a:prstGeom prst="straightConnector1"/></p:spPr></p:cxnSp>"#
        )
    };
    let go = r#"r:id="go""#;
    let lines = connector(2, 914400, 0, go) + &connector(3, 0, 914400, go);
    let broken = connector(4, 914400, 0, r#"r:id="missing""#);
    let action = connector(5, 0, 0, r#"action="ppaction://macro""#);
    let empty = connector(6, 0, 0, go);
    let slides = [
        (&lines[..], false),
        (&broken[..], false),
        (&action[..], false),
        (&empty[..], false),
    ];
    let rel = format!(
        r#"<Relationship Id="go" Type="{HYPERLINK_REL}" Target="https://example.com/line" TargetMode="External"/>"#
    );
    let bytes = with_slide_relationship(support::deck(&slides, "", "", "", None), 1, &rel);
    let export = open(&with_slide_relationship(bytes, 4, &rel))
        .export_pdf(&PdfOptions::default())
        .unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 2);
    assert!(pdf.contains("/Rect [72 330.75 144 335.25]"));
    assert!(pdf.contains("/Rect [69.75 261 74.25 333]"));
    assert_eq!(
        export.warnings,
        [
            PdfWarning {
                page: Some(2),
                kind: PdfWarningKind::LinkSchemeRejected,
            },
            PdfWarning {
                page: Some(3),
                kind: PdfWarningKind::OpUnsupported,
            },
        ]
    );
}

#[test]
fn shape_click_tracks_the_edited_frame_and_survives_a_slide_copy() {
    let shape = text_shape("<a:p/>").replace(
        r#"name="body"/>"#,
        r#"name="body"><a:hlinkClick r:id="go"/></p:cNvPr>"#,
    );
    let bytes = with_slide_relationship(
        support::deck(&[(&shape, false), ("", false)], "", "", "", None),
        1,
        &format!(r#"<Relationship Id="go" Type="{SLIDE_REL}" Target="slide2.xml"/>"#),
    );
    let deck = open(&bytes);
    let ctx = EditCtx::local("pdf");
    let slide = &deck.snapshot().unwrap().slides[0];
    let id = &slide.shapes[0].id;
    deck.move_shape(&ctx, &slide.id, id, 914400, 914400)
        .unwrap();
    deck.resize_shape(&ctx, &slide.id, id, 1828800, 914400)
        .unwrap();
    deck.duplicate_slide(&ctx, &slide.id, 1).unwrap();
    deck.remove_shape(&ctx, &slide.id, id).unwrap();
    let restored =
        Presentation::open_from_update(&deck.encode_state_as_update_v1(), 42, Some(&bytes))
            .map(with_fonts)
            .unwrap();
    let export = restored.export_pdf(&PdfOptions::default()).unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 1);
    assert!(pdf.contains("/Rect [72 261 216 333]"));
    assert!(pdf.contains("/D (slide-2)"));
}

#[test]
fn a_rotated_frame_link_is_below_its_text_link() {
    let shape = text_shape(
        r#"<a:p><a:r><a:rPr sz="2400"><a:hlinkClick r:id="text"/></a:rPr><a:t>Go</a:t></a:r></a:p>"#,
    )
    .replace(
        r#"name="body"/>"#,
        r#"name="body"><a:hlinkClick r:id="frame"/></p:cNvPr>"#,
    )
    .replace("<a:xfrm>", r#"<a:xfrm rot="1800000">"#);
    let bytes = with_slide_relationship(
        support::deck(&[(&shape, false)], "", "", "", None),
        1,
        &format!(
            r#"<Relationship Id="frame" Type="{HYPERLINK_REL}" Target="https://example.com/frame" TargetMode="External"/>
               <Relationship Id="text" Type="{HYPERLINK_REL}" Target="mailto:a@example.com" TargetMode="External"/>"#
        ),
    );
    let export = open(&bytes).export_pdf(&PdfOptions::default()).unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 2);
    assert_eq!(pdf.matches("/QuadPoints").count(), 2);
    assert!(pdf.find("https://example.com/frame").unwrap() < pdf.find("mailto:a@").unwrap());
}

#[test]
fn a_picture_link_lies_over_the_link_of_its_group() {
    let shapes = r#"<p:grpSp>
      <p:nvGrpSpPr><p:cNvPr id="2" name="Group"><a:hlinkClick action="ppaction://hlinkshowjump?jump=nextslide"/></p:cNvPr></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="914400" y="0"/><a:ext cx="1828800" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>
      <p:pic><p:nvPicPr><p:cNvPr id="3" name="Photo"><a:hlinkClick r:id="photo"/></p:cNvPr></p:nvPicPr>
      <p:blipFill><a:blip r:embed="img"/></p:blipFill>
      <p:spPr><a:xfrm><a:off x="457200" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr></p:pic>
    </p:grpSp>"#;
    let bytes = with_slide_relationship(
        support::deck(&[(shapes, false), ("", false)], "", "", "", None),
        1,
        &format!(
            r#"<Relationship Id="photo" Type="{HYPERLINK_REL}" Target="http://example.com/photo" TargetMode="External"/>
               <Relationship Id="img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/photo.jpg"/>"#
        ),
    );
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let jpeg = include_bytes!("../../ooxml-raster/tests/fixtures/progressive-444.jpg");
    parts.push(("ppt/media/photo.jpg".into(), jpeg.to_vec()));
    let export = open(&ooxml_opc::rezip_parts(&parts).unwrap())
        .export_pdf(&PdfOptions::default())
        .unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert_eq!(pdf.matches("/Subtype /Link").count(), 2);
    assert!(pdf.contains("/D (slide-1)"));
    assert!(pdf.contains("/Rect [72 333 216 405]"));
    assert!(pdf.contains("/URI (http://example.com/photo)"));
    assert!(pdf.contains("/Rect [144 333 288 405]"));
}

#[test]
fn master_and_layout_clicks_follow_show_master_shapes() {
    let parent = text_shape("<a:p/>").replace(
        r#"name="body"/>"#,
        r#"name="body"><a:hlinkClick action="ppaction://hlinkshowjump?jump=lastslide"/></p:cNvPr>"#,
    );
    let bytes = support::deck(&[("", false), ("", false)], "", "", &parent, None);
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    for (name, data) in &mut parts {
        if name == "ppt/slides/slide2.xml" {
            *data = String::from_utf8_lossy(data)
                .replace("<p:sld ", r#"<p:sld showMasterSp="0" "#)
                .into_bytes();
        }
    }
    let deck = open(&ooxml_opc::rezip_parts(&parts).unwrap());
    for (index, expected) in [(0, 2), (1, 0)] {
        let export = deck
            .export_pdf(&PdfOptions::default().slides([index]))
            .unwrap();
        let pdf = String::from_utf8_lossy(&export.bytes);
        assert_eq!(pdf.matches("/D (slide-").count(), expected);
    }
}

#[test]
fn hidden_clicks_are_skipped_and_unsupported_actions_warn() {
    let shape = text_shape("<a:p/>").replace(
        r#"name="body"/>"#,
        r#"name="body"><a:hlinkClick action="ppaction://macro"/></p:cNvPr>"#,
    );
    let hidden = shape.replace(r#"id="2""#, r#"id="2" hidden="1""#);
    let slides = [(&hidden[..], false), (&shape[..], false)];
    let deck = open(&support::deck(&slides, "", "", "", None));
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    assert!(!contains(&export.bytes, b"/Subtype /Link"));
    let pages: Vec<_> = export
        .warnings
        .iter()
        .filter(|warning| warning.kind == PdfWarningKind::LinkSchemeRejected)
        .map(|warning| warning.page)
        .collect();
    assert_eq!(pages, [Some(1)]);
}

#[test]
fn video_clicks_and_shapes_sharing_an_id_give_no_link() {
    let click = |action: &str| {
        text_shape("<a:p/>").replace(
            r#"name="body"/>"#,
            &format!(r#"name="body"><a:hlinkClick r:id="" action="{action}"/></p:cNvPr>"#),
        )
    };
    let twins = click("ppaction://hlinkshowjump?jump=firstslide") + &text_shape("<a:p/>");
    let media = click("ppaction://media");
    let deck = open(&support::deck(
        &[(&twins, false), (&media, false)],
        "",
        "",
        "",
        None,
    ));
    let export = deck.export_pdf(&PdfOptions::default()).unwrap();
    assert!(!contains(&export.bytes, b"/Subtype /Link"));
    assert!(
        export
            .warnings
            .iter()
            .all(|warning| warning.kind != PdfWarningKind::LinkSchemeRejected)
    );
}

#[test]
fn repeated_master_links_warn_once_per_hidden_target_in_slide_order() {
    let runs = [4, 2]
        .map(|n| {
            format!(
                r#"<a:r><a:rPr sz="1200"><a:latin typeface="Arial"/><a:hlinkClick r:id="rId{n}" action="ppaction://hlinksldjump"/></a:rPr><a:t>Go</a:t></a:r>"#
            )
        })
        .concat()
        .repeat(8);
    let master = text_shape(&format!("<a:p>{runs}</a:p>"));
    let mut slides = [("", false); 8];
    slides[1].1 = true;
    slides[3].1 = true;
    let relationships = [2, 4]
        .map(|n| {
            format!(
                r#"<Relationship Id="rId{n}" Type="{SLIDE_REL}" Target="../slides/slide{n}.xml"/>"#
            )
        })
        .concat();
    let bytes = with_relationship(
        support::deck(&slides, "", "", &master, None),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels",
        &relationships,
    );
    let export = open(&bytes).export_pdf(&PdfOptions::default()).unwrap();
    let expected: Vec<_> = [0, 2, 4, 5, 6, 7]
        .into_iter()
        .flat_map(|slide| {
            [3, 1].map(|target| PdfWarning {
                page: Some(slide),
                kind: PdfWarningKind::DestinationMissing {
                    name: format!("slide-{target}"),
                },
            })
        })
        .collect();
    let mut seen = HashSet::new();
    assert!(export.warnings.iter().all(|item| seen.insert(item)));
    assert_eq!(export.warnings, expected);
}

#[test]
fn a_text_hyperlink_becomes_a_link_annotation() {
    let export = open(&linked_deck(&[("pdf", false)]))
        .export_pdf(&PdfOptions::default())
        .unwrap();
    assert!(
        contains(&export.bytes, b"/URI"),
        "no link action in the PDF"
    );
    assert!(
        contains(&export.bytes, b"https://example.com/pdf"),
        "the link target is missing from the PDF"
    );
}

#[test]
fn a_link_in_a_later_paragraph_survives() {
    let intro = r#"<a:r><a:rPr lang="en-US" sz="2400"/><a:t>Intro text</a:t></a:r>"#;
    let site = r#"<a:r><a:rPr lang="en-US" sz="2400"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Website</a:t></a:r>"#;
    let shape = text_shape(&format!("<a:p>{intro}</a:p><a:p>{site}</a:p>"));
    let bytes = with_slide_relationship(
        support::deck(&[(&shape, false)], "", "", "", None),
        1,
        &format!(
            r#"<Relationship Id="rId2" Type="{HYPERLINK_REL}" Target="https://example.com/later" TargetMode="External"/>"#
        ),
    );
    let export = open(&bytes).export_pdf(&PdfOptions::default()).unwrap();
    assert!(
        contains(&export.bytes, b"https://example.com/later"),
        "the link of the second paragraph is missing"
    );
}

/// Three slides; the second one links to the third by slide index.
fn slide_link_deck(action: Option<&str>) -> Vec<u8> {
    let attributes = match action {
        Some(action) => format!(r#" r:id="rId2" action="{action}""#),
        None => r#" action="ppaction://hlinkshowjump?jump=nextslide""#.to_owned(),
    };
    let run = format!(
        r#"<a:r><a:rPr lang="en-US" sz="2400"><a:hlinkClick{attributes}/></a:rPr><a:t>Go on</a:t></a:r>"#
    );
    let first = plain_shape("Cover");
    let second = text_shape(&format!("<a:p>{run}</a:p>"));
    let third = plain_shape("Last");
    let bytes = support::deck(
        &[(&first, false), (&second, false), (&third, false)],
        "",
        "",
        "",
        None,
    );
    match action {
        Some(_) => with_slide_relationship(
            bytes,
            2,
            &format!(r#"<Relationship Id="rId2" Type="{SLIDE_REL}" Target="slide3.xml"/>"#),
        ),
        None => bytes,
    }
}

#[test]
fn a_slide_link_keeps_pointing_at_its_slide_in_a_partial_export() {
    let deck = open(&slide_link_deck(Some("ppaction://hlinksldjump")));
    deck.insert_slide(&EditCtx::local("pdf"), 0, None).unwrap();
    let export = deck
        .export_pdf(&PdfOptions::default().slides([2, 3]))
        .unwrap();
    assert_eq!(page_count(&export.bytes), 2);
    assert_bookmarks(&export.bytes, &[(2, "Slide 3"), (3, "Slide 4")]);
    assert!(
        !export.warnings.iter().any(|warning| {
            matches!(
                warning.kind,
                PdfWarningKind::DestinationMissing { .. } | PdfWarningKind::OpUnsupported
            )
        }),
        "the link should resolve: {:?}",
        export.warnings
    );
    assert!(contains(&export.bytes, b"/D (slide-3)"));
}

#[test]
fn a_navigation_link_resolves_to_the_next_exported_slide() {
    let export = open(&slide_link_deck(None))
        .export_pdf(&PdfOptions::default().slides([1, 2]))
        .unwrap();
    assert!(
        !export
            .warnings
            .iter()
            .any(|warning| matches!(warning.kind, PdfWarningKind::DestinationMissing { .. })),
        "the jump should resolve: {:?}",
        export.warnings
    );
    assert!(contains(&export.bytes, b"/D (slide-2)"));
}

#[test]
fn a_navigation_link_with_nowhere_to_go_is_reported() {
    let export = open(&slide_link_deck(None))
        .export_pdf(&PdfOptions::default().slides([1]))
        .unwrap();
    assert!(
        export.warnings.iter().any(|warning| {
            warning.page == Some(1)
                && matches!(&warning.kind, PdfWarningKind::DestinationMissing { .. })
        }),
        "expected a destination warning, got {:?}",
        export.warnings
    );
}

#[test]
fn a_linked_group_keeps_its_link_where_it_is_drawn_when_it_is_grouped_again() {
    let square = |id: u32, x: u32, y: u32| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Square {id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
               <p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="914400" cy="914400"/></a:xfrm>
               <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>"#
        )
    };
    let shapes = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Linked"><a:hlinkClick r:id="go"/></p:cNvPr>
           <p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="914400" y="914400"/>
           <a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/>
           </a:xfrm></p:grpSpPr>{}</p:grpSp>{}"#,
        square(6, 0, 0),
        square(7, 2743200, 914400)
    );
    let bytes = with_slide_relationship(
        support::deck(&[(&shapes, false)], "", "", "", None),
        1,
        &format!(
            r#"<Relationship Id="go" Type="{HYPERLINK_REL}" Target="https://example.com/group" TargetMode="External"/>"#
        ),
    );
    let deck = open(&bytes);
    let linked = |deck: &Presentation, rect: &str| {
        let export = deck.export_pdf(&PdfOptions::default()).unwrap();
        let pdf = String::from_utf8_lossy(&export.bytes);
        assert_eq!(pdf.matches("/Subtype /Link").count(), 1);
        assert!(pdf.contains(&format!("/Rect {rect}")), "{rect}");
    };
    let (here, moved) = ("[72 261 144 333]", "[144 261 216 333]");
    linked(&deck, here);

    let ctx = EditCtx::local("pdf");
    let slide = deck.slide_ids().unwrap()[0].clone();
    let shapes = deck.snapshot().unwrap().slides[0].shapes.clone();
    let ids: Vec<_> = shapes.iter().map(|shape| shape.id.clone()).collect();
    let made = deck.group_shapes(&ctx, &slide, &ids).unwrap().shape_id;
    linked(&deck, here);
    deck.move_shape(&ctx, &slide, &made, 1828800, 914400)
        .unwrap();
    linked(&deck, moved);
    linked(&open(&deck.save().unwrap()), moved);
    deck.ungroup_shapes(&ctx, &slide, &made).unwrap();
    linked(&deck, moved);
    linked(&open(&deck.save().unwrap()), moved);
}
