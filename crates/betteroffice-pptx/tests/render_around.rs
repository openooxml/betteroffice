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
