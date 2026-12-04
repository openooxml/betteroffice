#![cfg(feature = "raster")]

use betteroffice_pptx::{
    Anchor, EditRequest, LabelLevel, LabelOptions, LabelStyle, PngTarget, Presentation, Region,
    RenderOptions, RenderedPng, ShapeSnapshot, TextRange, TextTarget,
};
use serde_json::json;

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const TAG_FILL: [u8; 4] = [255, 214, 10, 255];

fn deck() -> Presentation {
    let mut presentation = Presentation::open(FIXTURE).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

fn labelled(level: LabelLevel, style: LabelStyle, scale: f32) -> RenderOptions {
    RenderOptions {
        scale,
        labels: Some(LabelOptions { level, style }),
        ..RenderOptions::default()
    }
}

fn render(presentation: &Presentation, slide: usize, options: &RenderOptions) -> RenderedPng {
    presentation
        .render_png(PngTarget { slide }, options)
        .unwrap()
}

fn decode(bytes: &[u8]) -> (usize, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width as usize, pixels)
}

fn shape_count(shapes: &[ShapeSnapshot]) -> usize {
    shapes
        .iter()
        .map(|shape| {
            usize::from(shape.width > 1 && shape.height > 1) + shape_count(&shape.children)
        })
        .sum()
}

fn pixels_in<'a>(
    width: usize,
    pixels: &'a [u8],
    region: &Region,
) -> impl Iterator<Item = (usize, usize, &'a [u8])> {
    let bounds = region.bounds;
    let x0 = bounds.x.floor().max(0.0) as usize;
    let y0 = bounds.y.floor().max(0.0) as usize;
    let x1 = ((bounds.x + bounds.width).ceil() as usize).min(width);
    let y1 = ((bounds.y + bounds.height).ceil() as usize).min(pixels.len() / (width * 4));
    (y0..y1).flat_map(move |y| {
        (x0..x1).map(move |x| (x, y, &pixels[(y * width + x) * 4..(y * width + x) * 4 + 4]))
    })
}

#[test]
fn a_labelled_slide_has_one_region_per_shape_with_its_label_inside_the_bounds() {
    let presentation = deck();
    let snapshot = presentation.snapshot().unwrap();
    for (slide, snap) in snapshot.slides.iter().enumerate() {
        let options = labelled(LabelLevel::Shape, LabelStyle::Tag, 1.0);
        let drawn = render(&presentation, slide, &options);
        let plain = render(&presentation, slide, &RenderOptions::default());
        assert_eq!(drawn.regions, plain.regions);
        assert_eq!(
            drawn.regions.len(),
            shape_count(&snap.shapes),
            "slide {slide}"
        );
        for (index, region) in drawn.regions.iter().enumerate() {
            assert_eq!(region.label, format!("s{}", index + 1));
            assert!(matches!(&region.anchor, Anchor::Shape(target) if target.slide_id == snap.id));
        }
        assert_ne!(drawn.bytes, plain.bytes);

        let (width, with) = decode(&drawn.bytes);
        let (_, without) = decode(&plain.bytes);
        for (at, (a, b)) in with.chunks(4).zip(without.chunks(4)).enumerate() {
            if a != b {
                let (x, y) = ((at % width) as f32, (at / width) as f32);
                assert!(
                    drawn.regions.iter().any(|region| {
                        let b = region.bounds;
                        x + 1.0 > b.x && x < b.x + b.width && y + 1.0 > b.y && y < b.y + b.height
                    }),
                    "slide {slide} drew outside every region at {x},{y}"
                );
            }
        }
        for region in &drawn.regions {
            let tag = pixels_in(width, &with, region)
                .filter(|(.., pixel)| *pixel == TAG_FILL)
                .count();
            assert!(tag > 0, "slide {slide}: no tag inside {}", region.label);
        }
    }
}

#[test]
fn an_unlabelled_render_leaves_the_pixels_and_returns_the_regions() {
    let presentation = deck();
    let plain = render(&presentation, 0, &RenderOptions::default());
    let sizes = decode(&plain.bytes);
    let reference = presentation
        .render_png(
            PngTarget { slide: 0 },
            &RenderOptions {
                labels: None,
                scale: 1.0,
                ..RenderOptions::default()
            },
        )
        .unwrap();
    assert_eq!(decode(&reference.bytes), sizes);
    assert!(!plain.regions.is_empty());
    for region in &plain.regions {
        assert!(region.bounds.width > 0.0 && region.bounds.height > 0.0);
    }
}

#[test]
fn hit_testing_a_regions_centre_returns_its_anchor() {
    let presentation = deck();
    for scale in [1.0, 2.0] {
        for slide in 0..3 {
            let rendered = render(
                &presentation,
                slide,
                &RenderOptions {
                    scale,
                    ..RenderOptions::default()
                },
            );
            let mut isolated = 0;
            for region in &rendered.regions {
                let (x, y) = region.bounds.center();
                let smallest = rendered
                    .regions
                    .iter()
                    .filter(|other| other.bounds.contains(x, y))
                    .min_by(|a, b| a.bounds.area().total_cmp(&b.bounds.area()))
                    .unwrap();
                let hit = rendered.hit_test(x, y).unwrap();
                if smallest.bounds.area() == region.bounds.area() {
                    isolated += 1;
                    assert_eq!(hit, region.anchor, "{} at scale {scale}", region.label);
                } else {
                    assert_eq!(hit, smallest.anchor);
                }
            }
            assert!(isolated > 0);
            assert_eq!(rendered.hit_test(-5.0, -5.0), None);
            assert_eq!(rendered.hit_test(f32::NAN, 0.0), None);
        }
    }
}

fn word_centre(presentation: &Presentation, range: &TextRange, scale: f32) -> (f32, f32) {
    let located = presentation.locate(&Anchor::Text(range.clone())).unwrap();
    let bounds = located[0].rects[0];
    (
        (bounds.x + bounds.width / 2.0) as f32 * scale,
        (bounds.y + bounds.height / 2.0) as f32 * scale,
    )
}

fn first_long_paragraph(rendered: &RenderedPng) -> TextRange {
    rendered
        .regions
        .iter()
        .find_map(|region| match &region.anchor {
            Anchor::Text(range) if range.end - range.start > 12 => Some(range.clone()),
            _ => None,
        })
        .unwrap()
}

fn words(presentation: &Presentation, paragraph: &TextRange) -> Vec<TextRange> {
    let story = presentation
        .story(&paragraph.story_id)
        .unwrap()
        .plain_text();
    let units: Vec<u16> = story.encode_utf16().collect();
    let text =
        String::from_utf16(&units[paragraph.start as usize..paragraph.end as usize]).unwrap();
    let mut found = Vec::new();
    let mut offset = 0usize;
    for word in text.split_inclusive(' ') {
        let trimmed = word.trim_end();
        let len = trimmed.encode_utf16().count();
        if trimmed.chars().all(char::is_alphanumeric) && len > 2 {
            found.push(TextRange {
                start: paragraph.start + offset as u32,
                end: paragraph.start + (offset + len) as u32,
                ..paragraph.clone()
            });
        }
        offset += word.encode_utf16().count();
    }
    found
}

#[test]
fn a_word_hit_returns_the_text_range_of_that_word() {
    let presentation = deck();
    let scale = 1.5;
    let options = labelled(LabelLevel::Paragraph, LabelStyle::Both, scale);
    let rendered = render(&presentation, 0, &options);
    assert!(
        rendered
            .regions
            .iter()
            .all(|region| region.label.starts_with('p'))
    );
    let found = words(&presentation, &first_long_paragraph(&rendered));
    assert!(found.len() >= 2);
    for word_range in &found {
        let (x, y) = word_centre(&presentation, word_range, scale);
        assert_eq!(
            rendered.hit_test(x, y),
            Some(Anchor::Text(word_range.clone()))
        );
    }
}

fn story_text(presentation: &Presentation, story_id: &str) -> Vec<u16> {
    presentation
        .story(story_id)
        .unwrap()
        .plain_text()
        .encode_utf16()
        .collect()
}

#[test]
fn replacing_text_at_a_hit_test_result_applies() {
    let presentation = deck();
    let options = labelled(LabelLevel::Paragraph, LabelStyle::Outline, 1.0);
    let rendered = render(&presentation, 0, &options);
    let first = words(&presentation, &first_long_paragraph(&rendered)).remove(0);
    let (x, y) = word_centre(&presentation, &first, 1.0);
    let Some(Anchor::Text(range)) = rendered.hit_test(x, y) else {
        panic!("no text under the first word");
    };
    let before = story_text(&presentation, &range.story_id);
    let word = String::from_utf16(&before[range.start as usize..range.end as usize]).unwrap();
    assert!(!word.is_empty());

    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": presentation.version(),
        "steps": [{
            "op": "replaceText",
            "target": TextTarget::Range(range.clone()),
            "text": "REPLACED",
            "expect": {"text": word},
        }],
    }))
    .unwrap();
    let outcome = presentation.apply_edits(&request).unwrap();
    assert!(outcome.is_ok(), "{outcome:?}");

    let mut expected: Vec<u16> = before[..range.start as usize].to_vec();
    expected.extend("REPLACED".encode_utf16());
    expected.extend(&before[range.end as usize..]);
    assert_eq!(story_text(&presentation, &range.story_id), expected);
}

#[test]
fn a_shape_hit_applies_in_an_edit_batch() {
    let presentation = deck();
    let rendered = render(&presentation, 0, &RenderOptions::default());
    let region = rendered
        .regions
        .iter()
        .find(|region| region.bounds.width > 40.0 && region.bounds.height > 40.0)
        .unwrap();
    let (x, y) = region.bounds.center();
    let Some(Anchor::Shape(target)) = rendered.hit_test(x, y) else {
        panic!("no shape at the centre of a region");
    };
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": presentation.version(),
        "steps": [{"op": "setShapeFill", "target": target, "color": "#FF0000"}],
    }))
    .unwrap();
    let outcome = presentation.apply_edits(&request).unwrap();
    assert!(outcome.is_ok(), "{outcome:?}");
    let snapshot = presentation.snapshot().unwrap();
    let mut pending: Vec<&ShapeSnapshot> = snapshot.slides[0].shapes.iter().collect();
    let mut filled = None;
    while let Some(shape) = pending.pop() {
        pending.extend(&shape.children);
        if shape.id == target.shape_id {
            filled = shape.resolved_fill_color.clone();
        }
    }
    assert_eq!(filled.as_deref(), Some("#FF0000"));
}
