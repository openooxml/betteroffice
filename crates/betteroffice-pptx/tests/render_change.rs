#![cfg(feature = "raster")]

use betteroffice_pptx::{
    Anchor, ChangeRef, CompareView, EditHistory, EditRequest, EditSource, EditStep, Error, Margin,
    Presentation, ProposalEdit, ProposalRequest, RenderAround, ShapeTarget, TargetEdge,
    TextParagraphDraft, TextRange, TextRunDraft, TextStyle, TextTarget,
};
use ooxml_raster::{GUTTER, OUTLINE, OUTLINE_WIDTH};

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
        .render_change(
            ChangeRef::Proposal(id.clone()),
            &request,
            CompareView::SideBySide,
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
            .render_change(ChangeRef::Proposal(id), &request, CompareView::Stacked)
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
            .render_change(
                ChangeRef::Batch(edits.clone()),
                &request,
                CompareView::SideBySide,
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
            .render_change(
                ChangeRef::Batch(edits.clone()),
                &request,
                CompareView::Highlight,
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
        .render_change(
            ChangeRef::Since(presentation.version()),
            &request,
            CompareView::Highlight,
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
        presentation.render_change(ChangeRef::Batch(stale), &request, CompareView::Highlight),
        Err(Error::ChangeRefused(_))
    ));
    assert!(matches!(
        presentation.render_change(
            ChangeRef::Since("older".into()),
            &request,
            CompareView::Highlight
        ),
        Err(Error::UnsupportedChange(_))
    ));
    assert!(
        presentation
            .render_change(
                ChangeRef::Proposal("missing".into()),
                &request,
                CompareView::Highlight
            )
            .is_err()
    );
}
