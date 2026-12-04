#![cfg(feature = "raster")]

use betteroffice_pptx::{
    Anchor, ChangeRef, CompareOptions, CompareView, Compared, EditHistory, EditRequest, EditSource,
    EditStep, Error, Margin, PictureDraft, PixelRect, Presentation, PresetShapeDraft, ProposalEdit,
    ProposalRequest, ProposalShapeOrder, RenderAround, ShapeRect, ShapeTarget, TargetEdge,
    TextParagraphDraft, TextRange, TextRunDraft, TextStyle, TextTarget,
};
use ooxml_raster::{CAPTION, FRAME, GUTTER, OUTLINE, OUTLINE_WIDTH};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const SCALE: f32 = 1.0;

fn deck() -> Presentation {
    let mut presentation = Presentation::open(FIXTURE).unwrap();
    for bold in [false, true] {
        presentation
            .register_font("Arial", bold, false, FONT)
            .unwrap();
    }
    presentation
}

struct Target {
    slide_id: String,
    shape_id: String,
    story_id: String,
}

fn target(presentation: &Presentation) -> Target {
    let snapshot = presentation.snapshot().unwrap();
    for slide in &snapshot.slides {
        for shape in &slide.shapes {
            if let Some(story) = shape.text_stories.iter().find(|story| story.length > 3) {
                return Target {
                    slide_id: slide.id.clone(),
                    shape_id: shape.id.clone(),
                    story_id: story.id.clone(),
                };
            }
        }
    }
    panic!("the demo deck has no text shape");
}

fn around(target: &Target, margin: f64) -> RenderAround {
    RenderAround {
        anchor: Anchor::Shape(ShapeTarget {
            slide_id: target.slide_id.clone(),
            shape_id: target.shape_id.clone(),
        }),
        margin: Margin::Px(margin),
        scale: SCALE,
        max_width: None,
        max_height: None,
    }
}

fn batch(presentation: &Presentation, target: &Target) -> EditRequest {
    EditRequest {
        expect_version: presentation.version(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps: vec![EditStep::InsertText {
            target: TextTarget::Range(TextRange {
                slide_id: target.slide_id.clone(),
                shape_id: target.shape_id.clone(),
                story_id: target.story_id.clone(),
                start: 0,
                end: 0,
            }),
            at: TargetEdge::Start,
            text: "Reviewed: ".into(),
            expect: None,
        }],
    }
}

fn proposal(story_id: &str) -> ProposalRequest {
    ProposalRequest {
        agent_id: "agent".into(),
        note: None,
        edits: vec![ProposalEdit::SetStoryParagraphs {
            story_id: story_id.to_owned(),
            paragraphs: vec![TextParagraphDraft {
                alignment: None,
                bullet: None,
                runs: vec![TextRunDraft {
                    text: "A proposed headline".into(),
                    style: TextStyle::default(),
                }],
            }],
        }],
    }
}

fn decode(bytes: &[u8]) -> (u32, u32, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width, info.height, pixels)
}

fn columns(image: &(u32, u32, Vec<u8>), from: u32, to: u32) -> Vec<u8> {
    let (width, height, pixels) = image;
    let mut out = Vec::new();
    for row in 0..*height as usize {
        let start = (row * *width as usize + from as usize) * 4;
        out.extend_from_slice(&pixels[start..start + (to - from) as usize * 4]);
    }
    out
}

fn rows(image: &(u32, u32, Vec<u8>), from: u32, to: u32) -> Vec<u8> {
    let (width, _, pixels) = image;
    let row = *width as usize * 4;
    pixels[from as usize * row..to as usize * row].to_vec()
}

const FILL: [u8; 4] = [224, 224, 224, 255];

fn region(image: &(u32, u32, Vec<u8>), at: PixelRect) -> Vec<[u8; 4]> {
    let mut out = Vec::new();
    for y in at.y..at.y + at.height {
        let start = (y * image.0 + at.x) as usize * 4;
        out.extend_from_slice(
            image.2[start..start + at.width as usize * 4]
                .as_chunks::<4>()
                .0,
        );
    }
    out
}

fn pixels(image: &(u32, u32, Vec<u8>)) -> Vec<[u8; 4]> {
    image.2.as_chunks::<4>().0.to_vec()
}

fn check_options(
    composed: &[u8],
    compared: Compared,
    before: &(u32, u32, Vec<u8>),
    after: &(u32, u32, Vec<u8>),
    options: &CompareOptions,
) {
    let image = decode(composed);
    let first = compared.before.unwrap_or(compared.after);
    assert_eq!(first.x > 0, options.borders);
    let edge = first.x;
    assert_eq!(first.y > edge, options.labels);
    let band = first.y - edge;

    let before_at = compared.before.unwrap();
    assert_eq!((before_at.width, before_at.height), (before.0, before.1));
    assert_eq!(region(&image, before_at), pixels(before));

    assert_eq!(
        (compared.after.width, compared.after.height),
        (after.0, after.1)
    );
    let mut outlined = 0;
    for (shown, plain) in region(&image, compared.after).iter().zip(pixels(after)) {
        if *shown != plain {
            assert_eq!(*shown, OUTLINE);
            outlined += 1;
        }
    }
    assert_eq!(outlined > 0, options.changes);

    for half in [before_at, compared.after] {
        let (left, top) = (half.x - edge, half.y - edge - band);
        let (width, height) = (half.width + 2 * edge, half.height + 2 * edge);
        let mut captions = 0;
        for y in top..top + band {
            for x in left..left + width {
                let at = (y * image.0 + x) as usize * 4;
                let pixel: [u8; 4] = image.2[at..at + 4].try_into().unwrap();
                if pixel == CAPTION {
                    captions += 1;
                } else {
                    assert_eq!(pixel, FILL, "band pixel at ({x}, {y})");
                }
            }
        }
        assert_eq!(captions > 0, options.labels);
        if options.borders {
            for y in top + band..top + band + height {
                for x in left..left + width {
                    let inside = x >= half.x
                        && x < half.x + half.width
                        && y >= half.y
                        && y < half.y + half.height;
                    if !inside {
                        let at = (y * image.0 + x) as usize * 4;
                        assert_eq!(image.2[at..at + 4], FRAME, "frame pixel at ({x}, {y})");
                    }
                }
            }
        }
    }
}

fn every_option() -> Vec<CompareOptions> {
    (0..8u8)
        .map(|bits| CompareOptions {
            labels: bits & 1 != 0,
            borders: bits & 2 != 0,
            changes: bits & 4 != 0,
        })
        .collect()
}

#[test]
fn a_proposal_side_by_side_is_the_current_render_and_the_proposed_one() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 24.0);
    let id = presentation.propose(proposal(&target.story_id)).unwrap().id;
    let accepted = deck();
    let accepted_id = accepted.propose(proposal(&target.story_id)).unwrap().id;
    accepted.accept_proposal(&accepted_id, false).unwrap();

    let before = decode(&presentation.render_around(&request).unwrap().png);
    let after = decode(&accepted.render_around(&request).unwrap().png);
    assert_ne!(before, after);
    let index = presentation
        .slide_ids()
        .unwrap()
        .iter()
        .position(|slide| *slide == target.slide_id)
        .unwrap();
    assert_eq!(
        presentation
            .render_proposal(&id, index)
            .unwrap()
            .display_list,
        accepted.render_slide(index).unwrap().display_list
    );

    let area = presentation
        .render_change_with(
            ChangeRef::Proposal(id.clone()),
            &request,
            CompareView::SideBySide,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    let joined = decode(&area.png);
    assert_eq!(joined.0, before.0 + GUTTER + after.0);
    assert_eq!(columns(&joined, 0, before.0), columns(&before, 0, before.0));
    assert_eq!(
        columns(&joined, before.0 + GUTTER, joined.0),
        columns(&after, 0, after.0)
    );
    assert_eq!(area.page, Some(index as u32));

    let stacked = decode(
        &presentation
            .render_change_with(
                ChangeRef::Proposal(id),
                &request,
                CompareView::Stacked,
                &CompareOptions::PLAIN,
            )
            .unwrap()
            .png,
    );
    assert_eq!(rows(&stacked, 0, before.1), rows(&before, 0, before.1));
    assert_eq!(
        rows(&stacked, before.1 + GUTTER, stacked.1),
        rows(&after, 0, after.1)
    );
}

#[test]
fn a_batch_renders_as_applying_it_would_and_changes_nothing() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 24.0);
    let edits = batch(&presentation, &target);
    let version = presentation.version();
    let saved = presentation.save().unwrap();
    let before = decode(&presentation.render_around(&request).unwrap().png);

    let joined = decode(
        &presentation
            .render_change_with(
                ChangeRef::Batch(edits.clone()),
                &request,
                CompareView::SideBySide,
                &CompareOptions::PLAIN,
            )
            .unwrap()
            .png,
    );
    assert_eq!(presentation.version(), version);
    assert!(!presentation.can_undo());
    assert_eq!(presentation.save().unwrap(), saved);
    assert_eq!(columns(&joined, 0, before.0), columns(&before, 0, before.0));

    assert!(presentation.apply_edits(&edits).unwrap().unwrap().applied);
    let after = decode(&presentation.render_around(&request).unwrap().png);
    assert_ne!(before, after);
    assert_eq!(
        columns(&joined, before.0 + GUTTER, joined.0),
        columns(&after, 0, after.0)
    );
}

#[test]
fn a_highlight_outlines_the_changed_shape_and_nothing_else() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 4000.0);
    let edits = batch(&presentation, &target);
    let frame = presentation.locate(&request.anchor).unwrap()[0].bounds;

    let highlighted = decode(
        &presentation
            .render_change_with(
                ChangeRef::Batch(edits.clone()),
                &request,
                CompareView::Highlight,
                &CompareOptions::PLAIN,
            )
            .unwrap()
            .png,
    );
    presentation.apply_edits(&edits).unwrap().unwrap();
    let plain = decode(&presentation.render_around(&request).unwrap().png);
    assert_eq!((highlighted.0, highlighted.1), (plain.0, plain.1));

    let width = highlighted.0 as usize;
    let grow = f64::from(OUTLINE_WIDTH);
    let mut outlined = 0;
    for (at, (marked, original)) in highlighted
        .2
        .as_chunks::<4>()
        .0
        .iter()
        .zip(plain.2.as_chunks::<4>().0.iter())
        .enumerate()
    {
        if marked == original {
            continue;
        }
        outlined += 1;
        assert_eq!(*marked, OUTLINE);
        let (x, y) = ((at % width) as f64, (at / width) as f64);
        assert!(
            x >= frame.x - grow - 1.0
                && x <= frame.x + frame.width + grow + 1.0
                && y >= frame.y - grow - 1.0
                && y <= frame.y + frame.height + grow + 1.0,
            "an outline pixel at ({x}, {y}) lies away from {frame:?}"
        );
    }
    assert!(outlined > 0);
}

#[test]
fn nothing_is_outlined_when_nothing_changed() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 24.0);
    let plain = decode(&presentation.render_around(&request).unwrap().png);
    let same = presentation
        .render_change_with(
            ChangeRef::Since(presentation.version()),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    assert_eq!(decode(&same.png), plain);
}

#[test]
fn what_cannot_be_rendered_is_a_typed_error() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 24.0);
    let mut stale = batch(&presentation, &target);
    stale.expect_version = "not-a-version".into();
    assert!(matches!(
        presentation.render_change_with(
            ChangeRef::Batch(stale),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::ChangeRefused(_))
    ));
    assert!(matches!(
        presentation.render_change_with(
            ChangeRef::Since("older".into()),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::UnsupportedChange(_))
    ));
    assert!(
        presentation
            .render_change_with(
                ChangeRef::Proposal("missing".into()),
                &request,
                CompareView::Highlight,
                &CompareOptions::PLAIN
            )
            .is_err()
    );
}

#[test]
fn every_option_toggles_on_its_own_in_both_views() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 24.0);
    let edits = batch(&presentation, &target);
    let before = decode(&presentation.render_around(&request).unwrap().png);
    let mut composed = Vec::new();
    for view in [CompareView::SideBySide, CompareView::Stacked] {
        for options in every_option() {
            let area = presentation
                .render_change_with(ChangeRef::Batch(edits.clone()), &request, view, &options)
                .unwrap();
            composed.push((area.png, area.compared.unwrap(), options));
        }
    }
    presentation.apply_edits(&edits).unwrap().unwrap();
    let after = decode(&presentation.render_around(&request).unwrap().png);
    assert_ne!(before, after);
    for (png, compared, options) in composed {
        check_options(&png, compared, &before, &after, &options);
    }
}

#[test]
fn the_default_views_caption_frame_and_outline_each_half() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 24.0);
    let edits = batch(&presentation, &target);
    let before = decode(&presentation.render_around(&request).unwrap().png);
    let area = presentation
        .render_change(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::SideBySide,
        )
        .unwrap();
    let explicit = presentation
        .render_change_with(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::SideBySide,
            &CompareOptions::default(),
        )
        .unwrap();
    assert_eq!(area.png, explicit.png);
    let compared = area.compared.unwrap();
    assert_eq!(compared, explicit.compared.unwrap());

    let highlight = presentation
        .render_change(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::Highlight,
        )
        .unwrap();
    let marked = highlight.compared.unwrap();
    assert_eq!(marked.before, None);
    presentation.apply_edits(&edits).unwrap().unwrap();
    let after = decode(&presentation.render_around(&request).unwrap().png);
    check_options(
        &area.png,
        compared,
        &before,
        &after,
        &CompareOptions::default(),
    );

    let image = decode(&highlight.png);
    assert!(marked.after.y > marked.after.x && marked.after.x > 0);
    assert_eq!(marked.after.width, after.0);
    let outlined = region(&image, marked.after)
        .iter()
        .zip(pixels(&after))
        .filter(|(shown, plain)| *shown != plain)
        .inspect(|(shown, _)| assert_eq!(**shown, OUTLINE))
        .count();
    assert!(outlined > 0);
    let band = &image.2[..marked.after.y as usize * image.0 as usize * 4];
    assert!(band.as_chunks::<4>().0.contains(&CAPTION));
}

fn red_png() -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut encoder = png::Encoder::new(&mut bytes, 1, 1);
    encoder.set_color(png::ColorType::Rgba);
    encoder.set_depth(png::BitDepth::Eight);
    encoder
        .write_header()
        .unwrap()
        .write_image_data(&[255, 0, 0, 255])
        .unwrap();
    bytes
}

fn agent(edits: Vec<ProposalEdit>) -> ProposalRequest {
    ProposalRequest {
        agent_id: "agent".into(),
        note: None,
        edits,
    }
}

#[test]
fn a_proposed_picture_renders_from_the_proposal() {
    let presentation = deck();
    let target = target(&presentation);
    let request = around(&target, 4000.0);
    let id = presentation
        .propose(agent(vec![ProposalEdit::AddPicture {
            reference: None,
            slide_id: target.slide_id.clone(),
            draft: PictureDraft {
                name: "Proposed picture".into(),
                rect: ShapeRect {
                    x: 0,
                    y: 0,
                    width: 1_000_000,
                    height: 1_000_000,
                },
                content_type: "image/png".into(),
                media_bytes: red_png(),
            },
        }]))
        .unwrap()
        .id;
    let area = presentation
        .render_change_with(
            ChangeRef::Proposal(id),
            &request,
            CompareView::SideBySide,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    assert_eq!(area.unavailable_images, 0);
    let compared = area.compared.unwrap();
    let image = decode(&area.png);
    let red = |at: PixelRect| {
        region(&image, at)
            .iter()
            .filter(|pixel| **pixel == [255, 0, 0, 255])
            .count()
    };
    assert_eq!(red(compared.before.unwrap()), 0);
    assert!(red(compared.after) > 0);
}

#[test]
fn bringing_a_shape_over_another_is_outlined() {
    let presentation = deck();
    let target = target(&presentation);
    let square = |name: &str, x: i64, fill: &str| ProposalEdit::AddShape {
        reference: None,
        slide_id: target.slide_id.clone(),
        draft: PresetShapeDraft {
            name: name.into(),
            geometry: "rect".into(),
            rect: ShapeRect {
                x,
                y: 0,
                width: 1_000_000,
                height: 1_000_000,
            },
            fill: Some(fill.into()),
        },
    };
    let setup = presentation
        .propose(agent(vec![
            square("Under", 0, "#0000FF"),
            square("Over", 500_000, "#00FF00"),
        ]))
        .unwrap()
        .id;
    presentation.accept_proposal(&setup, false).unwrap();
    let snapshot = presentation.snapshot().unwrap();
    let slide = snapshot
        .slides
        .iter()
        .find(|slide| slide.id == target.slide_id)
        .unwrap();
    let under = slide
        .shapes
        .iter()
        .find(|shape| shape.name == "Under")
        .unwrap()
        .id
        .clone();
    let request = RenderAround {
        anchor: Anchor::Shape(ShapeTarget {
            slide_id: target.slide_id.clone(),
            shape_id: under.clone(),
        }),
        ..around(&target, 8.0)
    };
    let reorder = presentation
        .propose(agent(vec![ProposalEdit::ReorderShape {
            slide_id: target.slide_id.clone(),
            shape_id: under,
            to: ProposalShapeOrder::Front,
        }]))
        .unwrap()
        .id;
    let area = presentation
        .render_change_with(
            ChangeRef::Proposal(reorder.clone()),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    presentation.accept_proposal(&reorder, false).unwrap();
    let plain = decode(&presentation.render_around(&request).unwrap().png);
    let highlighted = decode(&area.png);
    assert_ne!(highlighted.2, plain.2);
    assert!(
        highlighted
            .2
            .as_chunks::<4>()
            .0
            .iter()
            .zip(plain.2.as_chunks::<4>().0)
            .all(|(marked, original)| marked == original || *marked == OUTLINE)
    );
}
