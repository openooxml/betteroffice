use std::collections::BTreeMap;

use betteroffice_pptx::{
    AcceptOptions, CommentFlavor, Presentation, ProposalEdit, ProposalRequest, ShapeRect,
};

const SHAPES: &[u8] = include_bytes!("../../pptx-edit/tests/fixtures/proposal-shapes.pptx");
const MODERN: &[u8] = include_bytes!("../../pptx-edit/tests/fixtures/modern-comments.pptx");
const DATE: &str = "2024-01-31T09:30:00Z";

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

/// Proposes a text change on the first shape and a move of the second, then accepts it.
fn accept(fixture: &[u8], options: &AcceptOptions) -> (Presentation, Vec<u8>) {
    let presentation = Presentation::open(fixture).unwrap();
    let slide = presentation.snapshot().unwrap().slides[0].clone();
    let text = slide
        .shapes
        .iter()
        .find(|shape| !shape.text_stories.is_empty())
        .unwrap();
    let moved = slide
        .shapes
        .iter()
        .find(|shape| shape.id != text.id)
        .unwrap();
    let story = &text.text_stories[0];
    let proposal = presentation
        .propose(ProposalRequest {
            agent_id: "review-agent".into(),
            note: None,
            edits: vec![
                ProposalEdit::ReplaceText {
                    story_id: story.id.clone(),
                    start: 0,
                    end: 0,
                    text: "New ".into(),
                    style: None,
                },
                ProposalEdit::SetShapeRect {
                    slide_id: slide.id.clone(),
                    shape_id: moved.id.clone(),
                    rect: ShapeRect {
                        x: moved.x + 127_000,
                        y: moved.y,
                        width: moved.width,
                        height: moved.height,
                    },
                },
            ],
        })
        .unwrap();
    let accepted = presentation
        .accept_proposal_with(&proposal.id, options)
        .unwrap();
    assert_eq!(accepted.snapshot, presentation.snapshot().unwrap());
    let saved = presentation.save().unwrap();
    (presentation, saved)
}

fn assert_attributed(fixture: &[u8], expected_parts: &[&str]) {
    let flavor = Presentation::open(fixture)
        .unwrap()
        .comment_flavor()
        .unwrap();
    let existing = Presentation::open(fixture).unwrap().comments().unwrap();
    let (plain, plain_bytes) = accept(fixture, &AcceptOptions::default());
    let (attributed, attributed_bytes) = accept(fixture, &AcceptOptions::attributed(DATE));
    assert_eq!(plain.comments().unwrap(), existing);

    let added: Vec<_> = attributed
        .comments()
        .unwrap()
        .into_iter()
        .filter(|comment| !existing.contains(comment))
        .collect();
    assert_eq!(added.len(), 2, "{added:?}");
    let slide = &attributed.snapshot().unwrap().slides[0];
    for comment in &added {
        assert_eq!(comment.author, "review-agent");
        assert_eq!(comment.initials, "RA");
        assert_eq!(comment.created.as_deref(), Some(DATE));
        assert_eq!(comment.slide_id, slide.id);
    }
    assert!(
        added
            .iter()
            .any(|comment| comment.text.starts_with("Changed from "))
    );
    assert!(
        added
            .iter()
            .any(|comment| comment.text.starts_with("Moved from ") && comment.text.ends_with(" pt"))
    );

    let reopened = Presentation::open(&attributed_bytes).unwrap();
    assert_eq!(reopened.comment_flavor().unwrap(), flavor);
    let reopened_comments = reopened.comments().unwrap();
    assert_eq!(reopened_comments.len(), existing.len() + 2);
    assert_eq!(
        reopened_comments
            .iter()
            .filter(|comment| comment.author == "review-agent")
            .count(),
        2
    );
    assert_eq!(
        reopened.snapshot().unwrap().slides,
        Presentation::open(&plain_bytes)
            .unwrap()
            .snapshot()
            .unwrap()
            .slides
    );

    let plain_parts = parts(&plain_bytes);
    let attributed_parts = parts(&attributed_bytes);
    let mut changed = Vec::new();
    for (name, bytes) in &attributed_parts {
        if plain_parts.get(name) != Some(bytes) {
            changed.push(name.clone());
        }
    }
    for name in plain_parts.keys() {
        if !attributed_parts.contains_key(name) {
            changed.push(name.clone());
        }
    }
    changed.sort();
    assert_eq!(changed, expected_parts);
}

#[test]
fn attributed_accepts_add_one_comment_per_changed_shape() {
    assert_attributed(
        SHAPES,
        &[
            "[Content_Types].xml",
            "ppt/_rels/presentation.xml.rels",
            "ppt/commentAuthors.xml",
            "ppt/comments/comment1.xml",
            "ppt/slides/_rels/slide1.xml.rels",
        ],
    );
}

#[test]
fn attribution_follows_a_modern_comment_deck() {
    assert_eq!(
        Presentation::open(MODERN)
            .unwrap()
            .comment_flavor()
            .unwrap(),
        CommentFlavor::Modern
    );
    assert_attributed(
        MODERN,
        &[
            "ppt/authors.xml",
            "ppt/comments/modernComment_256_499602D2.xml",
        ],
    );
}

#[test]
fn plain_accepts_match_the_force_flag_entry_point() {
    let presentation = Presentation::open(SHAPES).unwrap();
    let (_, with) = accept(SHAPES, &AcceptOptions::default());
    let slide = presentation.snapshot().unwrap().slides[0].clone();
    let text = slide
        .shapes
        .iter()
        .find(|shape| !shape.text_stories.is_empty())
        .unwrap();
    let moved = slide
        .shapes
        .iter()
        .find(|shape| shape.id != text.id)
        .unwrap();
    let proposal = presentation
        .propose(ProposalRequest {
            agent_id: "review-agent".into(),
            note: None,
            edits: vec![
                ProposalEdit::ReplaceText {
                    story_id: text.text_stories[0].id.clone(),
                    start: 0,
                    end: 0,
                    text: "New ".into(),
                    style: None,
                },
                ProposalEdit::SetShapeRect {
                    slide_id: slide.id.clone(),
                    shape_id: moved.id.clone(),
                    rect: ShapeRect {
                        x: moved.x + 127_000,
                        y: moved.y,
                        width: moved.width,
                        height: moved.height,
                    },
                },
            ],
        })
        .unwrap();
    presentation.accept_proposal(&proposal.id, false).unwrap();
    assert_eq!(presentation.save().unwrap(), with);
}

#[test]
fn attributed_accepts_refuse_a_bad_date_and_keep_the_proposal() {
    let presentation = Presentation::open(SHAPES).unwrap();
    let slide = presentation.snapshot().unwrap().slides[0].clone();
    let shape = &slide.shapes[0];
    let proposal = presentation
        .propose(ProposalRequest {
            agent_id: "review-agent".into(),
            note: None,
            edits: vec![ProposalEdit::SetShapeRect {
                slide_id: slide.id.clone(),
                shape_id: shape.id.clone(),
                rect: ShapeRect {
                    x: shape.x + 1,
                    y: shape.y,
                    width: shape.width,
                    height: shape.height,
                },
            }],
        })
        .unwrap();
    let before = presentation.snapshot().unwrap();
    assert!(
        presentation
            .accept_proposal_with(&proposal.id, &AcceptOptions::attributed("31/01/2024"))
            .is_err()
    );
    assert_eq!(presentation.snapshot().unwrap(), before);
    assert_eq!(presentation.proposals().unwrap().len(), 1);
    presentation
        .accept_proposal_with(&proposal.id, &AcceptOptions::attributed(DATE))
        .unwrap();
    assert!(presentation.undo());
    assert_eq!(presentation.snapshot().unwrap(), before);
}
