#![cfg(feature = "raster")]

use betteroffice_agents::pptx::{Anchor, LabelLevel};
use betteroffice_agents::{LabelStyle, PptxAgentPresentation, Rect, RenderLabeled, open_pptx};
use betteroffice_pptx::{EditCtx, HitTestResult, PngTarget, RenderOptions, ShapeRect, TextRange};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

/// The first slide of the fixture with `content` in front.
fn deck_with(content: &str) -> PptxAgentPresentation {
    let mut parts = ooxml_opc::unzip_parts(FIXTURE).unwrap();
    for (name, from, new) in [
        ("ppt/slides/slide1.xml", "</p:spTree>", content),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            "</Relationships>",
            r#"<Relationship Id="rIdVector" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/vector.emf"/>"#,
        ),
        (
            "[Content_Types].xml",
            "<Override ",
            r#"<Default Extension="emf" ContentType="image/x-emf"/>"#,
        ),
    ] {
        let (_, bytes) = parts.iter_mut().find(|(path, _)| path == name).unwrap();
        let xml = String::from_utf8(std::mem::take(bytes)).unwrap();
        assert!(xml.contains(from), "{name}");
        *bytes = xml.replacen(from, &format!("{new}{from}"), 1).into_bytes();
    }
    parts.push(("ppt/media/vector.emf".into(), triangle()));
    open_pptx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

/// A metafile of one filled triangle.
fn triangle() -> Vec<u8> {
    let mut header = vec![0u8; 88];
    for (offset, value) in [
        (0, 1),
        (4, 88),
        (16, 99),
        (20, 99),
        (32, 10_000),
        (36, 10_000),
        (40, 0x464D_4520),
        (56, 4),
        (72, 100),
        (76, 100),
        (80, 100),
        (84, 100),
    ] {
        header[offset..offset + 4].copy_from_slice(&i32::to_le_bytes(value));
    }
    let words = |words: &[i32]| -> Vec<u8> { words.iter().flat_map(|w| w.to_le_bytes()).collect() };
    let points = [0i16, 0, 50, 0, 0, 100];
    let mut polygon = words(&[0, 0, 0, 0, 3]);
    polygon.extend(points.iter().flat_map(|at| at.to_le_bytes()));
    for (kind, body) in [
        (39, words(&[1, 0, 0, 0])),
        (37, words(&[1])),
        (86, polygon),
        (14, words(&[0, 0, 0])),
    ] {
        header.extend(words(&[kind, 8 + body.len() as i32]));
        header.extend(body);
    }
    header
}

fn request(level: LabelLevel) -> RenderLabeled<LabelLevel> {
    RenderLabeled {
        level,
        ..RenderLabeled::new(1)
    }
}

fn middle(rect: &Rect) -> (f64, f64) {
    (rect.x + rect.width / 2.0, rect.y + rect.height / 2.0)
}

fn shape_of(anchor: &Anchor) -> &str {
    match anchor {
        Anchor::Shape(target) => &target.shape_id,
        Anchor::Text(range) => &range.shape_id,
    }
}

#[test]
fn shapes_and_paragraphs_are_where_their_anchors_are() {
    let deck = open_pptx(FIXTURE).unwrap();
    for (level, prefix) in [(LabelLevel::Shape, 's'), (LabelLevel::Paragraph, 'p')] {
        let slide = deck.render_labeled(&request(level)).unwrap();
        assert!(!slide.regions.is_empty());
        for (index, region) in slide.regions.iter().enumerate() {
            assert_eq!(region.label, format!("{prefix}{}", index + 1));
            deck.anchor_at(1, shape_of(&region.anchor)).unwrap();
            let found = deck.locate(&region.anchor).unwrap();
            assert_eq!(found.bounds, region.bounds, "{}", region.label);
        }
    }
}

#[test]
fn a_point_finds_the_word_it_is_on() {
    let deck = open_pptx(FIXTURE).unwrap();
    let slide = deck
        .render_labeled(&request(LabelLevel::Paragraph))
        .unwrap();
    let Anchor::Text(paragraph) = &slide.regions[0].anchor else {
        panic!("a text range")
    };
    let story = deck.presentation().story(&paragraph.story_id).unwrap();
    let text = story.plain_text();
    let word = text.split(' ').next().unwrap();
    assert!(word.chars().all(char::is_alphanumeric), "{word}");
    let mut expected = paragraph.clone();
    expected.end = expected.start + word.encode_utf16().count() as u32;
    let expected = Anchor::Text(expected);
    let found = deck.locate(&expected).unwrap();
    let (x, y) = middle(&found.rects[0]);
    assert_eq!(deck.hit_test(1, x, y).unwrap(), Some(expected));
}

#[test]
fn the_shape_in_front_is_hit_and_empty_places_are_not() {
    let deck = open_pptx(FIXTURE).unwrap();
    let id = deck.presentation().slide_ids().unwrap().remove(0);
    let context = EditCtx::local("Editor");
    let rect = |x, y, size| ShapeRect {
        x,
        y,
        width: size,
        height: size,
    };
    let add = |rect| {
        let draft = serde_json::json!({
            "name": "Box", "text": "Hi", "style": {}, "rect": rect
        });
        let draft = serde_json::from_value(draft).unwrap();
        let added = deck.presentation().add_text_box(&context, &id, &draft);
        added.unwrap().shape_id
    };
    let small = add(rect(914_400, 914_400, 914_400));
    let large = add(rect(457_200, 457_200, 1_828_800));
    let off_slide = add(rect(-1_828_800, 0, 914_400));
    // The middle of the small box, which the large one covers.
    let hit = deck.hit_test(1, 144.0, 144.0).unwrap().unwrap();
    assert_eq!(shape_of(&hit), large);
    assert!(matches!(hit, Anchor::Shape(_)));
    for (x, y) in [(-150.0, 10.0), (1e9, 0.0), (f64::NAN, 5.0)] {
        assert_eq!(deck.hit_test(1, x, y).unwrap(), None);
    }
    let slide = deck.render_labeled(&request(LabelLevel::Shape)).unwrap();
    let labeled = |id: &str| slide.regions.iter().any(|r| shape_of(&r.anchor) == id);
    assert!(labeled(&small) && labeled(&large) && labeled(&off_slide));
}

#[test]
fn a_word_in_a_table_cell_is_hit() {
    let cell = |text: &str| {
        format!(
            "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>"
        )
    };
    let deck = deck_with(&format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="900" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="6000000" cy="1000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="3000000"/><a:gridCol w="3000000"/></a:tblGrid><a:tr h="1000000">{}{}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#,
        cell("Left"),
        cell("Far right")
    ));
    let slide = deck.presentation().snapshot().unwrap().slides.remove(0);
    let table = slide.shapes.last().unwrap();
    let word = Anchor::Text(TextRange {
        slide_id: slide.id.clone(),
        shape_id: table.id.clone(),
        story_id: table.text_stories[1].id.clone(),
        start: 4,
        end: 9,
    });
    let (x, y) = middle(&deck.locate(&word).unwrap().rects[0]);
    assert_eq!(deck.hit_test(1, x, y).unwrap(), Some(word));
    let bounds = deck.locate(&deck.anchor_at(1, &table.id).unwrap()).unwrap();
    let (x, y) = (bounds.bounds.x + 2.0, bounds.bounds.y + 2.0);
    let hit = deck.hit_test(1, x, y).unwrap().unwrap();
    assert!(matches!(&hit, Anchor::Shape(shape) if shape.shape_id == table.id));
}

#[test]
fn a_vector_picture_has_a_label() {
    let deck = deck_with(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="901" name="Vector"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdVector"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="1000000" y="1000000"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
    );
    let slide = deck.presentation().snapshot().unwrap().slides.remove(0);
    let picture = &slide.shapes.last().unwrap().id;
    let labeled = deck.render_labeled(&request(LabelLevel::Shape)).unwrap();
    let last = labeled.regions.last().unwrap();
    assert_eq!(shape_of(&last.anchor), picture);
    assert_eq!(last.label, format!("s{}", labeled.regions.len()));
    let (x, y) = middle(&last.bounds);
    let hit = deck.hit_test(1, x, y).unwrap();
    assert_eq!(hit.as_ref(), Some(&last.anchor));
}

#[test]
fn what_the_master_draws_is_not_hit() {
    let deck = open_pptx(FIXTURE).unwrap();
    let hit = |x, y| {
        let rendered = deck.presentation().render_slide(0).unwrap();
        match rendered.hit_test(x, y).unwrap() {
            HitTestResult::Shape { shape_id } | HitTestResult::Text { shape_id, .. } => shape_id,
        }
    };
    // Its line above the footer and its text below it.
    for (x, y) in [(500.0, 656.5), (110.0, 680.0)] {
        assert!(hit(x as f32, y as f32).starts_with("master:"));
        assert_eq!(deck.hit_test(1, x, y).unwrap(), None);
    }
}

#[test]
fn a_plain_style_gives_the_slide_itself() {
    let deck: PptxAgentPresentation = open_pptx(FIXTURE).unwrap();
    let mut request = request(LabelLevel::Shape);
    request.style = LabelStyle::None;
    let slide = deck.render_labeled(&request).unwrap();
    let plain = deck
        .presentation()
        .render_png(PngTarget { slide: 0 }, &RenderOptions::default())
        .unwrap();
    assert_eq!(slide.area.png, plain.bytes);
    request.style = LabelStyle::Both;
    let drawn = deck.render_labeled(&request).unwrap();
    assert_ne!(drawn.area.png, plain.bytes);
    assert_eq!(drawn.regions, slide.regions);
}

#[test]
fn a_slide_that_does_not_exist_is_refused() {
    let deck = open_pptx(FIXTURE).unwrap();
    for page in [0, 10_000] {
        let error = deck
            .render_labeled(&RenderLabeled::<LabelLevel>::new(page))
            .unwrap_err();
        assert_eq!(error.code, "PAGE_OUT_OF_RANGE");
        assert_eq!(
            deck.hit_test(page, 0.0, 0.0).unwrap_err().code,
            "PAGE_OUT_OF_RANGE"
        );
    }
}

#[test]
fn a_scale_that_gives_no_image_is_refused() {
    let deck = open_pptx(FIXTURE).unwrap();
    let refused = |scale: f32| {
        let request = RenderLabeled {
            scale,
            ..RenderLabeled::<LabelLevel>::new(1)
        };
        deck.render_labeled(&request).unwrap_err().code
    };
    for scale in [0.0, -1.0, f32::NAN, f32::INFINITY] {
        assert_eq!(refused(scale), "INVALID_SCALE");
    }
    assert_eq!(refused(1000.0), "PAGE_TOO_LARGE");
}
