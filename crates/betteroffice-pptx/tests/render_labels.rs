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

fn tag_boxes(width: usize, pixels: &[u8]) -> Vec<[usize; 4]> {
    let height = pixels.len() / (width * 4);
    let is_fill = |at: usize| pixels[at * 4..at * 4 + 4] == TAG_FILL;
    let mut seen = vec![false; width * height];
    let mut boxes = Vec::new();
    for start in 0..width * height {
        if seen[start] || !is_fill(start) {
            continue;
        }
        seen[start] = true;
        let mut found = [width, height, 0, 0];
        let mut pending = vec![start];
        while let Some(at) = pending.pop() {
            let (x, y) = (at % width, at / width);
            found = [
                found[0].min(x),
                found[1].min(y),
                found[2].max(x + 1),
                found[3].max(y + 1),
            ];
            for (nx, ny) in [
                (x.wrapping_sub(1), y),
                (x + 1, y),
                (x, y.wrapping_sub(1)),
                (x, y + 1),
            ] {
                if nx < width && ny < height && !seen[ny * width + nx] && is_fill(ny * width + nx) {
                    seen[ny * width + nx] = true;
                    pending.push(ny * width + nx);
                }
            }
        }
        boxes.push(found);
    }
    let all = boxes.clone();
    boxes.retain(|tag| {
        !all.iter().any(|other| {
            other != tag
                && other[0] <= tag[0]
                && other[1] <= tag[1]
                && other[2] >= tag[2]
                && other[3] >= tag[3]
        })
    });
    boxes
}

fn gap_between(tag: &[usize; 4], region: &Region) -> f32 {
    let b = region.bounds;
    let dx = (b.x - tag[2] as f32)
        .max(tag[0] as f32 - (b.x + b.width))
        .max(0.0);
    let dy = (b.y - tag[3] as f32)
        .max(tag[1] as f32 - (b.y + b.height))
        .max(0.0);
    dx.hypot(dy)
}

fn covers(tag: &[usize; 4], region: &Region) -> bool {
    let b = region.bounds;
    (tag[0] as f32) < b.x + b.width - 1.0
        && (tag[2] as f32) > b.x + 1.0
        && (tag[1] as f32) < b.y + b.height - 1.0
        && (tag[3] as f32) > b.y + 1.0
}

fn assert_tags_sit_beside_their_regions(
    width: usize,
    pixels: &[u8],
    regions: &[Region],
    scale: f32,
) {
    let boxes = tag_boxes(width, pixels);
    assert_eq!(boxes.len(), regions.len(), "tags overlap or are missing");
    let reach = 6.0 * 9.0 * (scale * 2.0).round();
    for region in regions {
        assert!(
            boxes.iter().any(|tag| gap_between(tag, region) <= reach),
            "no tag near {}",
            region.label
        );
    }
}

fn shape_count(shapes: &[ShapeSnapshot]) -> usize {
    shapes
        .iter()
        .map(|shape| {
            usize::from(shape.width > 1 && shape.height > 1) + shape_count(&shape.children)
        })
        .sum()
}

#[test]
fn a_labelled_slide_has_one_region_per_shape_with_its_tag_beside_it() {
    let presentation = deck();
    let snapshot = presentation.snapshot().unwrap();
    for (slide, snap) in snapshot.slides.iter().enumerate() {
        let options = labelled(LabelLevel::Shape, LabelStyle::Tag, 1.5);
        let drawn = render(&presentation, slide, &options);
        let unlabelled = RenderOptions {
            scale: 1.5,
            ..RenderOptions::default()
        };
        let plain = render(&presentation, slide, &unlabelled);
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
        let boxes = tag_boxes(width, &with);
        let (_, without) = decode(&plain.bytes);
        for (at, (a, b)) in with.chunks(4).zip(without.chunks(4)).enumerate() {
            if a != b {
                let (x, y) = (at % width, at / width);
                assert!(
                    boxes
                        .iter()
                        .any(|tag| x >= tag[0] && x < tag[2] && y >= tag[1] && y < tag[3]),
                    "slide {slide} drew outside every tag at {x},{y}"
                );
            }
        }
        assert_tags_sit_beside_their_regions(width, &with, &drawn.regions, 1.5);
    }
}

#[test]
fn a_tag_leaves_the_content_of_a_region_with_room_uncovered() {
    let presentation = deck();
    let drawn = render(
        &presentation,
        0,
        &labelled(LabelLevel::Paragraph, LabelStyle::Tag, 1.5),
    );
    let (width, pixels) = decode(&drawn.bytes);
    let boxes = tag_boxes(width, &pixels);
    let mut checked = 0;
    for region in &drawn.regions {
        let alone = !drawn.regions.iter().any(|other| {
            other.label != region.label
                && other.bounds.x < region.bounds.x + region.bounds.width
                && other.bounds.x + other.bounds.width > region.bounds.x
                && other.bounds.y < region.bounds.y + region.bounds.height
                && other.bounds.y + other.bounds.height > region.bounds.y
        });
        if alone && region.bounds.y > 40.0 && region.bounds.x > 40.0 {
            checked += 1;
            assert!(
                boxes.iter().all(|tag| !covers(tag, region)),
                "a tag covers {}",
                region.label
            );
        }
    }
    assert!(checked > 5, "only {checked} regions had room");
}

#[test]
fn tags_do_not_overlap_each_other_on_the_demo_slide() {
    let presentation = deck();
    for level in [LabelLevel::Shape, LabelLevel::Paragraph] {
        for scale in [1.0, 1.5, 2.0] {
            let drawn = render(&presentation, 0, &labelled(level, LabelStyle::Tag, scale));
            let (width, pixels) = decode(&drawn.bytes);
            let boxes = tag_boxes(width, &pixels);
            assert_eq!(
                boxes.len(),
                drawn.regions.len(),
                "{level:?} at scale {scale}"
            );
        }
    }
}

#[test]
fn a_tag_grows_with_the_render_scale() {
    let presentation = deck();
    let tallest = |scale: f32| {
        let drawn = render(
            &presentation,
            0,
            &labelled(LabelLevel::Paragraph, LabelStyle::Tag, scale),
        );
        let (width, pixels) = decode(&drawn.bytes);
        tag_boxes(width, &pixels)
            .iter()
            .map(|tag| tag[3] - tag[1])
            .max()
            .unwrap()
    };
    let (one, wide, two) = (tallest(1.0), tallest(1.5), tallest(2.0));
    assert!(one < wide && wide < two, "{one} {wide} {two}");
    assert!(wide >= 24, "a 1.5x tag is {wide}px tall");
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
