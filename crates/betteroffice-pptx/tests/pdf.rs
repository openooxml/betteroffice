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
    assert!(
        !export
            .warnings
            .iter()
            .any(|warning| matches!(warning.kind, PdfWarningKind::DestinationMissing { .. })),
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
