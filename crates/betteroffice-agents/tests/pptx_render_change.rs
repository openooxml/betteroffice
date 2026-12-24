#![cfg(feature = "raster")]

use betteroffice_agents::pptx::{Anchor, Proposal};
use betteroffice_agents::{
    ChangeView, PptxAgentPresentation, RenderAround, RenderChange, RenderedArea, RenderedChange,
    open_pptx,
};
use betteroffice_pptx::{PngTarget, RenderOptions, ShapeTarget, TextRange};
use serde_json::{Value, json};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const DOT: &str =
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

fn propose(deck: &mut PptxAgentPresentation, edit: Value) -> Proposal {
    let request = json!({ "author": "Agent", "edits": [edit] });
    deck.propose(serde_json::from_value(request).unwrap())
        .unwrap()
}

fn render(
    deck: &PptxAgentPresentation,
    proposal: &Proposal,
    anchor: Anchor,
) -> RenderedChange<RenderedArea> {
    deck.render_change(&RenderChange {
        proposal: proposal.id.clone(),
        around: RenderAround::new(anchor),
        view: ChangeView::SideBySide,
    })
    .unwrap()
}

fn shape(slide: &str, shape: &str) -> Anchor {
    Anchor::Shape(ShapeTarget {
        slide_id: slide.into(),
        shape_id: shape.into(),
    })
}

fn decode(bytes: &[u8]) -> (usize, usize, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width as usize, info.height as usize, pixels)
}

fn assert_is_cut_from_slide(area: &RenderedArea, deck: &PptxAgentPresentation) {
    let target = PngTarget {
        slide: area.page as usize - 1,
    };
    let slide = deck
        .presentation()
        .render_png(target, &RenderOptions::default());
    let (full, _, slide) = decode(&slide.unwrap().bytes);
    let (width, height, pixels) = decode(&area.png);
    let (x, y) = (area.bounds.x as usize, area.bounds.y as usize);
    let cut: Vec<u8> = (y..y + height)
        .flat_map(|line| &slide[(line * full + x) * 4..(line * full + x + width) * 4])
        .copied()
        .collect();
    assert!(pixels == cut, "the area is not what the slide shows");
}

fn first(deck: &PptxAgentPresentation) -> (String, String) {
    let slide = deck.presentation().snapshot().unwrap().slides.remove(0);
    let shape = slide
        .shapes
        .iter()
        .find(|shape| !shape.text_stories.is_empty());
    (slide.id.clone(), shape.unwrap().id.clone())
}

#[test]
fn a_moved_shape_is_shown_at_both_places_and_the_deck_stays() {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let file = deck.export(None).unwrap();
    let (slide_id, shape_id) = first(&deck);
    let snapshot = deck.presentation().snapshot().unwrap();
    let old = snapshot.slides[0].shapes.iter().find(|s| s.id == shape_id);
    let old = old.unwrap();
    let proposal = propose(
        &mut deck,
        json!({
            "type": "setShapeRect", "slideId": slide_id, "shapeId": shape_id,
            "rect": {
                "x": old.x + 400_000, "y": old.y + 400_000,
                "width": old.width, "height": old.height
            }
        }),
    );
    let shown = render(&deck, &proposal, shape(&slide_id, &shape_id));
    let (before, after) = (&shown.before.unwrap().area, &shown.after.unwrap().area);
    assert_eq!(before.bounds, after.bounds);
    assert_ne!(before.anchor_bounds, after.anchor_bounds);
    assert!(!shown.changed.is_empty());
    assert_is_cut_from_slide(before, &deck);
    assert_eq!(deck.export(None).unwrap(), file);
    deck.accept(&proposal.id).unwrap();
    assert_is_cut_from_slide(after, &deck);
}

#[test]
fn a_new_picture_is_drawn_before_anything_is_accepted() {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let (slide_id, _) = first(&deck);
    let proposal = propose(
        &mut deck,
        json!({ "type": "addPicture", "slideId": slide_id, "draft": {
            "name": "Dot", "contentType": "image/png", "mediaBase64": DOT,
            "rect": { "x": 0, "y": 0, "width": 500_000, "height": 500_000 }
        } }),
    );
    let picture = shape(&slide_id, &proposal.changes[0].reference);
    let shown = render(&deck, &proposal, picture);
    let before = &shown.before.unwrap().area;
    let after = &shown.after.unwrap().area;
    assert!(before.anchor_bounds.is_empty() && !after.anchor_bounds.is_empty());
    assert_eq!(before.bounds, after.bounds);
    assert_is_cut_from_slide(before, &deck);
    deck.accept(&proposal.id).unwrap();
    assert_is_cut_from_slide(after, &deck);
}

#[test]
fn a_removed_shape_and_a_deleted_slide_leave_their_place() {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let (slide_id, shape_id) = first(&deck);
    let anchor = shape(&slide_id, &shape_id);
    let removed = propose(
        &mut deck,
        json!({ "type": "removeShape", "slideId": slide_id, "shapeId": shape_id }),
    );
    let shown = render(&deck, &removed, anchor.clone());
    assert!(shown.after.unwrap().area.anchor_bounds.is_empty());
    assert!(!shown.changed.is_empty());
    let deleted = propose(
        &mut deck,
        json!({ "type": "deleteSlide", "slideId": slide_id }),
    );
    let shown = render(&deck, &deleted, anchor);
    assert!(shown.before.is_some() && shown.after.is_none());
    assert_eq!(shown.changed.len(), 1);
}

#[test]
fn a_replaced_text_range_falls_back_to_its_shape() {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let (slide_id, shape_id) = first(&deck);
    let snapshot = deck.presentation().snapshot().unwrap();
    let found = snapshot.slides[0].shapes.iter().find(|s| s.id == shape_id);
    let story_id = found.unwrap().text_stories[0].id.clone();
    let length = deck.presentation().story(&story_id).unwrap().length;
    let proposal = propose(
        &mut deck,
        json!({
            "type": "replaceText", "storyId": story_id, "start": 0, "end": length - 1,
            "text": "", "style": null
        }),
    );
    let mut range = TextRange {
        slide_id: slide_id.clone(),
        shape_id,
        story_id,
        start: length - 2,
        end: length - 1,
    };
    let shown = render(&deck, &proposal, Anchor::Text(range.clone()));
    assert!(!shown.after.unwrap().area.anchor_bounds.is_empty());

    range.end = length;
    let request = RenderChange {
        proposal: proposal.id,
        around: RenderAround::new(Anchor::Text(range)),
        view: ChangeView::Highlight,
    };
    let error = deck.render_change(&request).unwrap_err();
    assert_eq!(error.code, "INVALID_RANGE");
}

/// The first shape with text, which then says `text`, and the range `at` of it.
fn deck_saying(text: &str, at: [u32; 2]) -> (PptxAgentPresentation, TextRange) {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let (slide_id, shape_id) = first(&deck);
    let slide = deck.presentation().snapshot().unwrap().slides.remove(0);
    let shape = slide.shapes.iter().find(|s| s.id == shape_id).unwrap();
    let story = &shape.text_stories[0];
    let written = propose(&mut deck, replace(&story.id, [0, story.length - 1], text));
    deck.accept(&written.id).unwrap();
    let range = TextRange {
        slide_id,
        shape_id,
        story_id: story.id.clone(),
        start: at[0],
        end: at[1],
    };
    (deck, range)
}

fn replace(story: &str, [start, end]: [u32; 2], text: &str) -> Value {
    json!({
        "type": "replaceText", "storyId": story, "start": start, "end": end,
        "text": text, "style": null
    })
}

#[test]
fn a_word_is_followed_through_a_change_before_it() {
    let (mut deck, mut range) = deck_saying("one two", [4, 7]);
    let proposal = propose(&mut deck, replace(&range.story_id, [0, 3], "three"));
    let shown = render(&deck, &proposal, Anchor::Text(range.clone()));
    let after = shown.after.unwrap().area.anchor_bounds;
    deck.accept(&proposal.id).unwrap();
    (range.start, range.end) = (6, 9);
    assert_eq!(deck.locate(&Anchor::Text(range)).unwrap().rects, after);
}

#[test]
fn a_deleted_word_is_not_mistaken_for_its_twin() {
    let (mut deck, range) = deck_saying("cat cat", [0, 3]);
    let proposal = propose(&mut deck, replace(&range.story_id, [0, 4], ""));
    let shown = render(&deck, &proposal, Anchor::Text(range));
    assert!(!shown.changed.is_empty());
}

#[test]
fn an_id_that_another_new_shape_took_is_refused() {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let (slide_id, _) = first(&deck);
    let add = |deck: &mut PptxAgentPresentation| {
        let edit = json!({ "type": "addPicture", "slideId": slide_id, "draft": {
            "name": "Dot", "contentType": "image/png", "mediaBase64": DOT,
            "rect": { "x": 0, "y": 0, "width": 500_000, "height": 500_000 }
        } });
        propose(deck, edit)
    };
    let (taken, moved, later) = (add(&mut deck), add(&mut deck), add(&mut deck));
    let old = moved.changes[0].reference.clone();
    assert_eq!(taken.changes[0].reference, old);
    deck.accept(&taken.id).unwrap();
    let code = |deck: &PptxAgentPresentation, id: &str| {
        let request = RenderChange {
            proposal: moved.id.clone(),
            around: RenderAround::new(shape(&slide_id, id)),
            view: ChangeView::SideBySide,
        };
        deck.render_change(&request).err().map(|error| error.code)
    };
    assert_eq!(code(&deck, &old).unwrap(), "STALE_TARGET");
    let now = deck.review(&moved.id).unwrap().changes[0].reference.clone();
    let shown = render(&deck, &moved, shape(&slide_id, &now));
    assert!(shown.before.unwrap().area.anchor_bounds.is_empty());
    assert!(!shown.after.unwrap().area.anchor_bounds.is_empty());

    deck.accept(&later.id).unwrap();
    assert_eq!(code(&deck, &now).unwrap(), "STALE_TARGET");
    let last = deck.review(&moved.id).unwrap().changes[0].reference.clone();
    assert_eq!(code(&deck, &last), None);
}

#[test]
fn an_anchor_in_neither_state_is_refused() {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let (slide_id, shape_id) = first(&deck);
    let story = Anchor::Text(TextRange {
        slide_id: slide_id.clone(),
        shape_id: shape_id.clone(),
        story_id: "story:none".into(),
        start: 0,
        end: 1,
    });
    let proposal = propose(
        &mut deck,
        json!({ "type": "setShapeRect", "slideId": slide_id, "shapeId": shape_id, "rect": {
            "x": 0, "y": 0, "width": 500_000, "height": 500_000
        } }),
    );
    for (anchor, code) in [
        (story, "UNKNOWN_STORY"),
        (shape(&slide_id, "shape:none"), "UNKNOWN_SHAPE"),
        (shape("slide:none", &shape_id), "UNKNOWN_SLIDE"),
    ] {
        let request = RenderChange {
            proposal: proposal.id.clone(),
            around: RenderAround::new(anchor),
            view: ChangeView::Highlight,
        };
        assert_eq!(deck.render_change(&request).unwrap_err().code, code);
    }
}
