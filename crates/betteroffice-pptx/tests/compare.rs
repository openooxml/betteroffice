use betteroffice_pptx::{
    CompareDiagnostic, CompareLimits, CompareOptions, EditCtx, EditFailureCode, Error,
    Presentation, PresetShapeDraft, ShapeRect, ShapeSnapshot, compare_pptx,
};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn ctx() -> EditCtx {
    EditCtx::local("editor")
}

fn options() -> CompareOptions {
    CompareOptions::new("compare-agent")
}

fn edited(edit: impl FnOnce(&Presentation)) -> Vec<u8> {
    let presentation = Presentation::open(DECK).unwrap();
    edit(&presentation);
    presentation.save().unwrap()
}

fn text_shape(shapes: &[ShapeSnapshot], skip: usize) -> &ShapeSnapshot {
    shapes
        .iter()
        .filter(|shape| {
            shape
                .text_stories
                .first()
                .is_some_and(|story| !story.plain_text().is_empty())
        })
        .nth(skip)
        .unwrap()
}

/// A shape's source id, text and rect.
type ShapeContent = (u32, String, i64, i64, i64, i64);

/// Text, position and notes of every shape on every slide, keyed by source ids.
fn content(bytes: &[u8]) -> Vec<(String, Vec<ShapeContent>, String)> {
    fn walk(shapes: &[ShapeSnapshot], out: &mut Vec<ShapeContent>) {
        for shape in shapes {
            out.push((
                shape.source_id,
                shape
                    .text_stories
                    .iter()
                    .map(|story| story.plain_text())
                    .collect::<Vec<_>>()
                    .join("|"),
                shape.x,
                shape.y,
                shape.width,
                shape.height,
            ));
            walk(&shape.children, out);
        }
    }
    let snapshot = Presentation::open(bytes).unwrap().snapshot().unwrap();
    snapshot
        .slides
        .iter()
        .map(|slide| {
            let mut shapes = Vec::new();
            walk(&slide.shapes, &mut shapes);
            (
                slide.id.rsplit(':').next().unwrap().to_owned(),
                shapes,
                slide.notes.clone(),
            )
        })
        .collect()
}

#[test]
fn identical_decks_have_no_proposals() {
    let result = compare_pptx(DECK, DECK, &options()).unwrap();
    assert!(result.proposals.is_empty());
    assert!(result.diagnostics.is_empty(), "{:?}", result.diagnostics);
    assert!(result.presentation.proposals().unwrap().is_empty());
}

#[test]
fn accepting_every_proposal_reproduces_text_and_positions() {
    let revised = edited(|presentation| {
        let snapshot = presentation.snapshot().unwrap();
        let first = &snapshot.slides[0];
        let story = &text_shape(&first.shapes, 0).text_stories[0];
        let paragraph: String = story.paragraphs[0]
            .runs
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        presentation
            .insert_text(
                &ctx(),
                &story.id,
                paragraph.encode_utf16().count() as u32,
                " (revised)",
                &Default::default(),
            )
            .unwrap();
        let moved = text_shape(&first.shapes, 1);
        presentation
            .move_shape(
                &ctx(),
                &first.id,
                &moved.id,
                moved.x + 254_000,
                moved.y + 127_000,
            )
            .unwrap();
        let second = &snapshot.slides[1];
        let resized = &second.shapes[0];
        presentation
            .set_shape_rect(
                &ctx(),
                &second.id,
                &resized.id,
                ShapeRect {
                    x: resized.x,
                    y: resized.y,
                    width: resized.width / 2,
                    height: resized.height,
                },
            )
            .unwrap();
        let last = second.shapes.last().unwrap();
        presentation
            .remove_shape(&ctx(), &second.id, &last.id)
            .unwrap();
        presentation
            .set_slide_notes(&ctx(), &second.id, "Speaker notes")
            .unwrap();
        let third = text_shape(&snapshot.slides[2].shapes, 0);
        presentation
            .insert_paragraph_break(&ctx(), &third.text_stories[0].id, 2)
            .unwrap();
    });
    let result = compare_pptx(DECK, &revised, &options()).unwrap();
    let third = &Presentation::open(DECK).unwrap().snapshot().unwrap().slides[2];
    assert_eq!(
        result.diagnostics,
        [CompareDiagnostic::TextFormattingChanged {
            slide: third.id.clone(),
            shape: text_shape(&third.shapes, 0).id.clone(),
        }],
        "the rebuilt paragraphs set an explicit alignment where the revised one inherits it"
    );
    assert_eq!(result.proposals.len(), 3);
    let pending = result.presentation.proposals().unwrap();
    assert!(pending.iter().all(|p| p.agent_id == "compare-agent"));
    for id in &result.proposals {
        result.presentation.accept_proposal(id, false).unwrap();
    }
    let saved = result.presentation.save().unwrap();
    assert_eq!(content(&saved), content(&revised));
    assert!(
        compare_pptx(&saved, &revised, &options())
            .unwrap()
            .proposals
            .is_empty()
    );
}

#[test]
fn slide_deletion_and_order_are_proposed() {
    let revised = edited(|presentation| {
        let snapshot = presentation.snapshot().unwrap();
        presentation
            .delete_slide(&ctx(), &snapshot.slides[0].id)
            .unwrap();
        presentation
            .move_slide(&ctx(), &snapshot.slides[2].id, 0)
            .unwrap();
    });
    let result = compare_pptx(DECK, &revised, &options()).unwrap();
    assert!(result.diagnostics.is_empty(), "{:?}", result.diagnostics);
    assert_eq!(result.proposals.len(), 1);
    result
        .presentation
        .accept_proposal(&result.proposals[0], false)
        .unwrap();
    assert_eq!(
        content(&result.presentation.save().unwrap()),
        content(&revised)
    );
}

#[test]
fn unsupported_differences_are_diagnostics() {
    let revised = edited(|presentation| {
        let snapshot = presentation.snapshot().unwrap();
        let slide = &snapshot.slides[0];
        let shape = text_shape(&slide.shapes, 0);
        presentation
            .set_shape_fill(&ctx(), &slide.id, &shape.id, Some("FF0000"))
            .unwrap();
        presentation
            .add_shape(
                &ctx(),
                &slide.id,
                &PresetShapeDraft {
                    name: "Added".into(),
                    geometry: "rect".into(),
                    rect: ShapeRect {
                        x: 0,
                        y: 0,
                        width: 914_400,
                        height: 914_400,
                    },
                    fill: None,
                },
            )
            .unwrap();
        presentation.insert_slide(&ctx(), 3, None).unwrap();
    });
    let result = compare_pptx(DECK, &revised, &options()).unwrap();
    let slide = result.presentation.snapshot().unwrap().slides[0].id.clone();
    let shape = text_shape(&result.presentation.snapshot().unwrap().slides[0].shapes, 0)
        .id
        .clone();
    assert!(
        result
            .diagnostics
            .contains(&CompareDiagnostic::ShapeFormattingChanged {
                slide: slide.clone(),
                shape,
            }),
        "{:?}",
        result.diagnostics
    );
    assert!(result.diagnostics.iter().any(|diagnostic| matches!(
        diagnostic,
        CompareDiagnostic::ShapeAdded { slide: on, .. } if *on == slide
    )));
    assert!(
        result
            .diagnostics
            .iter()
            .any(|diagnostic| matches!(diagnostic, CompareDiagnostic::SlideAdded { .. }))
    );
    assert!(result.proposals.is_empty());
    assert_eq!(
        serde_json::to_string(&CompareDiagnostic::SlideAdded { index: 3 }).unwrap(),
        r#"{"code":"slide-added","index":3}"#
    );
}

#[test]
fn limits_and_options_refuse_before_registering_anything() {
    let revised = edited(|presentation| {
        let snapshot = presentation.snapshot().unwrap();
        for slide in &snapshot.slides {
            let shape = &slide.shapes[0];
            presentation
                .move_shape(&ctx(), &slide.id, &shape.id, shape.x + 1, shape.y)
                .unwrap();
        }
    });
    let refused = |limits: CompareLimits| {
        let mut options = options();
        options.limits = limits;
        match compare_pptx(DECK, &revised, &options) {
            Err(Error::Refused { code, message }) => (code, message),
            Err(error) => panic!("unexpected {error}"),
            Ok(_) => panic!("accepted"),
        }
    };
    let mut limits = CompareLimits::default();
    limits.max_changes = 2;
    let (code, message) = refused(limits);
    assert_eq!(code, EditFailureCode::LimitExceeded);
    assert!(message.starts_with("limits.maxChanges"), "{message}");
    let mut limits = CompareLimits::default();
    limits.max_proposals = 2;
    assert!(refused(limits).1.starts_with("limits.maxProposals"));
    let mut limits = CompareLimits::default();
    limits.max_slides = 2;
    assert!(refused(limits).1.starts_with("limits.maxSlides"));
    let mut limits = CompareLimits::default();
    limits.max_shapes = 2;
    assert!(refused(limits).1.starts_with("limits.maxShapes"));
    let mut limits = CompareLimits::default();
    limits.max_input_bytes = 2;
    assert!(refused(limits).1.starts_with("limits.maxInputBytes"));
    let mut limits = CompareLimits::default();
    limits.max_diagnostics = 0;
    assert_eq!(refused(limits).0, EditFailureCode::InvalidStep);
    assert!(matches!(
        compare_pptx(DECK, &revised, &CompareOptions::new("")),
        Err(Error::Refused {
            code: EditFailureCode::InvalidStep,
            ..
        })
    ));
}

fn formatting_diagnosed(revised: &[u8]) -> bool {
    let result = compare_pptx(DECK, revised, &options()).unwrap();
    let snapshot = result.presentation.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = text_shape(&slide.shapes, 0);
    result
        .diagnostics
        .contains(&CompareDiagnostic::TextFormattingChanged {
            slide: slide.id.clone(),
            shape: shape.id.clone(),
        })
}

#[test]
fn text_and_bold_changes_report_the_formatting() {
    let revised = edited(|presentation| {
        let snapshot = presentation.snapshot().unwrap();
        let story = &text_shape(&snapshot.slides[0].shapes, 0).text_stories[0];
        presentation
            .insert_text(&ctx(), &story.id, 0, "Now ", &Default::default())
            .unwrap();
        presentation
            .format_text(
                &ctx(),
                &story.id,
                0,
                3,
                &betteroffice_pptx::TextStylePatch {
                    bold: Some(true),
                    ..Default::default()
                },
            )
            .unwrap();
    });
    assert!(formatting_diagnosed(&revised));
}

#[test]
fn bullet_only_changes_report_the_formatting() {
    let revised = edited(|presentation| {
        let snapshot = presentation.snapshot().unwrap();
        let story = &text_shape(&snapshot.slides[0].shapes, 0).text_stories[0];
        let paragraphs: Vec<_> = story
            .paragraphs
            .iter()
            .map(|paragraph| betteroffice_pptx::TextParagraphDraft {
                alignment: paragraph.alignment.clone(),
                bullet: Some(true),
                runs: paragraph
                    .runs
                    .iter()
                    .map(|run| betteroffice_pptx::TextRunDraft {
                        text: run.text.clone(),
                        style: run.style.clone(),
                    })
                    .collect(),
            })
            .collect();
        presentation
            .set_story_paragraphs(&ctx(), &story.id, &paragraphs)
            .unwrap();
    });
    let before = Presentation::open(DECK).unwrap().snapshot().unwrap();
    let after = Presentation::open(&revised).unwrap().snapshot().unwrap();
    let story = |snapshot: &betteroffice_pptx::DeckSnapshot| {
        text_shape(&snapshot.slides[0].shapes, 0).text_stories[0].clone()
    };
    assert_eq!(story(&before).plain_text(), story(&after).plain_text());
    assert_ne!(
        story(&before).paragraphs[0].bullet_json,
        story(&after).paragraphs[0].bullet_json
    );
    assert!(formatting_diagnosed(&revised));
}

/// Appends plain text to the first text shape of the original slide `slide`, after `shift`
/// moves slides or removes shapes, and optionally bolds the appended text.
fn shifted_text_edit(slide: usize, shift: impl Fn(&Presentation), bold: bool) -> Vec<u8> {
    edited(|presentation| {
        let snapshot = presentation.snapshot().unwrap();
        let target = &snapshot.slides[slide];
        let story = &text_shape(&target.shapes, 0).text_stories[0];
        let first: String = story.paragraphs[0]
            .runs
            .iter()
            .map(|run| run.text.as_str())
            .collect();
        let end = first.encode_utf16().count() as u32;
        let style = story.paragraphs[0].runs.last().unwrap().style.clone();
        presentation
            .insert_text(&ctx(), &story.id, end, " more", &style)
            .unwrap();
        if bold {
            presentation
                .format_text(
                    &ctx(),
                    &story.id,
                    end + 1,
                    end + 5,
                    &betteroffice_pptx::TextStylePatch {
                        bold: Some(style.bold != Some(true)),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        shift(presentation);
    })
}

fn formatting_codes(revised: &[u8]) -> Vec<CompareDiagnostic> {
    compare_pptx(DECK, revised, &options())
        .unwrap()
        .diagnostics
        .into_iter()
        .filter(|diagnostic| matches!(diagnostic, CompareDiagnostic::TextFormattingChanged { .. }))
        .collect()
}

#[test]
fn moved_slides_and_removed_shapes_keep_text_checks_on_their_story() {
    let move_last_first = |presentation: &Presentation| {
        let snapshot = presentation.snapshot().unwrap();
        presentation
            .move_slide(&ctx(), &snapshot.slides[2].id, 0)
            .unwrap();
    };
    let remove_first_shape = |presentation: &Presentation| {
        let snapshot = presentation.snapshot().unwrap();
        let slide = &snapshot.slides[1];
        let text = text_shape(&slide.shapes, 0);
        let earlier = slide
            .shapes
            .iter()
            .take_while(|shape| shape.id != text.id)
            .last()
            .expect("a shape before the text shape");
        presentation
            .remove_shape(&ctx(), &slide.id, &earlier.id)
            .unwrap();
    };
    assert_eq!(
        formatting_codes(&shifted_text_edit(2, move_last_first, false)),
        []
    );
    assert_eq!(
        formatting_codes(&shifted_text_edit(1, remove_first_shape, false)),
        []
    );
    assert_eq!(
        formatting_codes(&shifted_text_edit(2, move_last_first, true)).len(),
        1
    );
    assert_eq!(
        formatting_codes(&shifted_text_edit(1, remove_first_shape, true)).len(),
        1
    );
}
