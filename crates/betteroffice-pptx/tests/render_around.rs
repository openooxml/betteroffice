#![cfg(feature = "raster")]

use betteroffice_pptx::{
    Anchor, Margin, PngTarget, Presentation, Rect, RenderAround, RenderOptions, ShapeSnapshot,
    ShapeTarget, TextRange,
};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

fn deck() -> Presentation {
    let mut presentation = Presentation::open(FIXTURE).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

fn decode(bytes: &[u8]) -> (u32, u32, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width, info.height, pixels)
}

fn cut(slide: &[u8], bounds: &Rect, scale: f32) -> (u32, u32, Vec<u8>) {
    let (width, _, pixels) = decode(slide);
    let scale = f64::from(scale);
    let (x, y) = (
        (bounds.x * scale).round() as usize,
        (bounds.y * scale).round() as usize,
    );
    let (w, h) = (
        (bounds.width * scale).round() as usize,
        (bounds.height * scale).round() as usize,
    );
    let mut out = Vec::new();
    for row in 0..h {
        let start = ((y + row) * width as usize + x) * 4;
        out.extend_from_slice(&pixels[start..start + w * 4]);
    }
    (w as u32, h as u32, out)
}

fn inside(outer: &Rect, inner: &Rect) -> bool {
    inner.x >= outer.x - 1e-6
        && inner.y >= outer.y - 1e-6
        && inner.x + inner.width <= outer.x + outer.width + 1e-6
        && inner.y + inner.height <= outer.y + outer.height + 1e-6
}

fn first_text_shape(presentation: &Presentation) -> (usize, String, ShapeSnapshot) {
    let snapshot = presentation.snapshot().unwrap();
    for (index, slide) in snapshot.slides.iter().enumerate() {
        if let Some(shape) = slide
            .shapes
            .iter()
            .find(|shape| shape.text_stories.iter().any(|story| story.length > 3))
        {
            return (index, slide.id.clone(), shape.clone());
        }
    }
    panic!("the demo deck has no text shape");
}

#[test]
fn a_shape_crop_is_the_cut_of_the_full_slide() {
    let presentation = deck();
    let (index, slide_id, shape) = first_text_shape(&presentation);
    let anchor = Anchor::Shape(ShapeTarget {
        slide_id,
        shape_id: shape.id.clone(),
    });
    let located = presentation.locate(&anchor).unwrap();
    assert_eq!(located.len(), 1);
    assert_eq!(located[0].slide as usize, index);

    let scale = 2.0;
    let area = presentation
        .render_around(&RenderAround {
            anchor,
            margin: Margin::Px(12.0),
            scale,
            max_width: None,
            max_height: None,
        })
        .unwrap();
    assert_eq!(area.page, Some(index as u32));
    for rect in &area.anchor_bounds {
        assert!(inside(&area.bounds, rect));
    }
    assert!(area.bounds.width < 1280.0 && area.bounds.height < 720.0);

    let full = presentation
        .render_png(
            PngTarget { slide: index },
            &RenderOptions {
                scale,
                ..RenderOptions::default()
            },
        )
        .unwrap();
    assert_eq!(decode(&area.png), cut(&full.bytes, &area.bounds, scale));
}

#[test]
fn a_text_range_is_located_inside_its_shape_and_cut_from_the_slide() {
    let presentation = deck();
    let (index, slide_id, shape) = first_text_shape(&presentation);
    let story = shape
        .text_stories
        .iter()
        .find(|story| story.length > 3)
        .unwrap();
    let frame = presentation
        .locate(&Anchor::Shape(ShapeTarget {
            slide_id: slide_id.clone(),
            shape_id: shape.id.clone(),
        }))
        .unwrap()[0]
        .bounds;
    let anchor = Anchor::Text(TextRange {
        slide_id,
        shape_id: shape.id.clone(),
        story_id: story.id.clone(),
        start: 0,
        end: 3,
    });
    let hit = presentation.locate(&anchor).unwrap().remove(0);
    assert_eq!(hit.slide as usize, index);
    assert!(hit.bounds.width < frame.width + 1.0);
    assert!(hit.bounds.height <= frame.height + 1.0);

    let scale = 1.5;
    let area = presentation
        .render_around(&RenderAround {
            anchor,
            margin: Margin::Lines(1.0),
            scale,
            max_width: Some(400),
            max_height: Some(300),
        })
        .unwrap();
    let (width, height, _) = decode(&area.png);
    assert!(width <= 400 && height <= 300);
    let full = presentation
        .render_png(
            PngTarget { slide: index },
            &RenderOptions {
                scale: area.scale,
                ..RenderOptions::default()
            },
        )
        .unwrap();
    assert_eq!(
        decode(&area.png),
        cut(&full.bytes, &area.bounds, area.scale)
    );
    assert!(area.scale <= scale);
}

#[test]
fn an_unknown_anchor_is_refused() {
    let presentation = deck();
    let slide_id = presentation.snapshot().unwrap().slides[0].id.clone();
    let missing = Anchor::Shape(ShapeTarget {
        slide_id,
        shape_id: "missing".to_owned(),
    });
    assert!(presentation.locate(&missing).is_err());
    let gone = Anchor::Shape(ShapeTarget {
        slide_id: "gone".to_owned(),
        shape_id: "x".to_owned(),
    });
    assert!(presentation.locate(&gone).is_err());
}

fn deck_with(content: &str) -> Presentation {
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>"#.to_owned()),
        ("ppt/presentation.xml", r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="slide"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/></p:presentation>"#.to_owned()),
        ("ppt/_rels/presentation.xml.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="slide" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#.to_owned()),
        ("ppt/slides/slide1.xml", format!(r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{content}</p:spTree></p:cSld></p:sld>"#)),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
        .collect();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut presentation = Presentation::open(&bytes).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

fn textbox(id: u32, xfrm_attrs: &str, height: u32, paragraphs: &[&str]) -> String {
    let body: String = paragraphs
        .iter()
        .map(|text| {
            format!(r#"<a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>{text}</a:t></a:r></a:p>"#)
        })
        .collect();
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Text{id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm{xfrm_attrs}><a:off x="1000000" y="2000000"/><a:ext cx="3000000" cy="{height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{body}</p:txBody></p:sp>"#
    )
}

#[test]
fn a_group_is_located_and_cropped_through_its_children() {
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="4000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="4000000"/></a:xfrm></p:grpSpPr>{}</p:grpSp>"#,
        textbox(3, "", 600_000, &["Grouped"])
    );
    let presentation = deck_with(&group);
    let snapshot = presentation.snapshot().unwrap();
    let anchor = Anchor::Shape(ShapeTarget {
        slide_id: snapshot.slides[0].id.clone(),
        shape_id: snapshot.slides[0].shapes[0].id.clone(),
    });
    let hit = presentation.locate(&anchor).unwrap().remove(0);
    assert!(hit.bounds.width > 100.0);
    presentation
        .render_around(&RenderAround {
            anchor,
            margin: Margin::Px(4.0),
            scale: 1.0,
            max_width: None,
            max_height: None,
        })
        .unwrap();
}

fn lines_of(presentation: &Presentation) -> Vec<(u32, u32, f32)> {
    let rendered = presentation.render_slide(0).unwrap();
    let json = serde_json::to_value(&rendered.display_list).unwrap();
    let mut lines = Vec::new();
    for primitive in json["primitives"].as_array().unwrap() {
        for line in primitive["lines"].as_array().into_iter().flatten() {
            lines.push((
                line["start"].as_u64().unwrap() as u32,
                line["end"].as_u64().unwrap() as u32,
                line["height"].as_f64().unwrap() as f32,
            ));
        }
    }
    lines
}

#[test]
fn a_range_ending_at_a_line_start_stays_on_its_own_lines() {
    let presentation = deck_with(&textbox(2, "", 2_000_000, &["Alpha", "Beta"]));
    let story = presentation.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    let lines = lines_of(&presentation);
    assert!(lines.len() >= 2, "{lines:?}");
    let (second_start, height) = (lines[1].0, lines[0].2);
    let rendered = presentation.render_slide(0).unwrap();
    let rects = rendered.story_bounds(&story, 0, second_start);
    assert_eq!(rects.len(), 1, "{rects:?}");
    assert!(rects[0][3] <= height + 0.5);
}

#[test]
fn overflowing_text_of_a_flipped_shape_stays_inside_its_bounds() {
    let presentation = deck_with(&textbox(
        2,
        r#" flipV="1""#,
        300_000,
        &["One", "Two", "Three", "Four"],
    ));
    let snapshot = presentation.snapshot().unwrap();
    let shape = &snapshot.slides[0].shapes[0];
    let rendered = presentation.render_slide(0).unwrap();
    let bounds = rendered.shape_bounds(&shape.id).unwrap();
    let story = &shape.text_stories[0];
    let rects = rendered.story_bounds(&story.id, 0, story.length);
    assert!(!rects.is_empty());
    for rect in rects {
        assert!(
            rect[0] >= bounds[0] - 0.5 && rect[1] >= bounds[1] - 0.5,
            "{rect:?} {bounds:?}"
        );
        assert!(
            rect[0] + rect[2] <= bounds[0] + bounds[2] + 0.5,
            "{rect:?} {bounds:?}"
        );
        assert!(
            rect[1] + rect[3] <= bounds[1] + bounds[3] + 0.5,
            "{rect:?} {bounds:?}"
        );
    }
}
