use betteroffice_pptx::{
    ChangeItemKind, DocumentVersion, EditFailureCode, EditHistory, EditRequest, EditSource,
    EditStep, Presentation, ReadRequest, ShapeTarget, SummaryOptions, TargetEdge, TextRange,
    TextTarget,
};
use pptx_edit::ShapeRect;

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn request(version: DocumentVersion, steps: Vec<EditStep>) -> EditRequest {
    EditRequest {
        expect_version: version,
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps,
    }
}

fn prefix(range: TextRange, text: &str) -> EditStep {
    EditStep::InsertText {
        target: TextTarget::Range(TextRange {
            start: 0,
            end: 0,
            ..range
        }),
        at: TargetEdge::Start,
        text: text.into(),
        expect: None,
    }
}

fn range(story: &betteroffice_pptx::StoryText) -> TextRange {
    TextRange {
        slide_id: story.slide_id.clone(),
        shape_id: story.shape_id.clone(),
        story_id: story.story_id.clone(),
        start: 0,
        end: 0,
    }
}

fn first_two_stories(presentation: &Presentation) -> (TextRange, TextRange) {
    let read = presentation
        .read_content(&ReadRequest::default())
        .unwrap()
        .unwrap();
    let mut distinct = read.stories.iter();
    let first = distinct.next().unwrap();
    let second = distinct
        .find(|story| story.shape_id != first.shape_id || story.slide_id != first.slide_id)
        .unwrap();
    (range(first), range(second))
}

#[test]
fn a_batch_lists_one_item_per_changed_shape_with_a_slide_label() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let before = presentation.version();
    let (first, second) = first_two_stories(&presentation);
    let moved = ShapeTarget {
        slide_id: first.slide_id.clone(),
        shape_id: first.shape_id.clone(),
    };
    let steps = vec![
        prefix(first.clone(), "Draft: "),
        prefix(second.clone(), "Note: "),
        EditStep::SetShapeRect {
            target: moved,
            rect: ShapeRect {
                x: 914_400,
                y: 914_400,
                width: 1_828_800,
                height: 914_400,
            },
            expect: None,
        },
    ];
    presentation
        .apply_edits(&request(before.clone(), steps))
        .unwrap()
        .unwrap();
    let summary = presentation
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    assert!(!summary.truncated);
    let text = |shape: &str, slide: &str| {
        summary
            .items
            .iter()
            .find(|item| {
                item.anchor.shape_id.as_deref() == Some(shape)
                    && item.anchor.slide_id == slide
                    && !item.location.ends_with("(position)")
            })
            .unwrap_or_else(|| panic!("{:?}", summary.items))
    };
    let draft = text(&first.shape_id, &first.slide_id);
    assert_eq!(draft.kind, ChangeItemKind::Modified);
    assert_eq!(draft.after.as_deref(), Some("Draft: "));
    assert!(draft.location.starts_with("Slide "), "{}", draft.location);
    let note = text(&second.shape_id, &second.slide_id);
    assert_eq!(note.after.as_deref(), Some("Note: "));
    let position = summary
        .items
        .iter()
        .find(|item| item.location.ends_with("(position)"))
        .unwrap();
    assert!(position.after.as_deref().unwrap().contains("at (1, 1) in"));
    assert_eq!(summary.counts.modified, summary.items.len());
}

#[test]
fn the_current_version_is_empty_and_an_unknown_one_is_stale() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let (first, _) = first_two_stories(&presentation);
    let before = presentation.version();
    presentation
        .apply_edits(&request(before.clone(), vec![prefix(first, "X")]))
        .unwrap()
        .unwrap();
    let options = SummaryOptions::default();
    let now = presentation
        .changes_since(&presentation.version(), &options)
        .unwrap()
        .unwrap();
    assert_eq!(now.counts.total, 0);
    let refusal = presentation
        .changes_since(&DocumentVersion::from("nope"), &options)
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);
    assert_eq!(refusal.version, presentation.version());
}

#[test]
fn caps_set_truncated_while_counts_stay_whole() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let before = presentation.version();
    let (first, second) = first_two_stories(&presentation);
    presentation
        .apply_edits(&request(
            before.clone(),
            vec![prefix(first, "One "), prefix(second, "Two ")],
        ))
        .unwrap()
        .unwrap();
    let options = SummaryOptions {
        max_items: 1,
        max_text_chars: 3,
    };
    let summary = presentation
        .changes_since(&before, &options)
        .unwrap()
        .unwrap();
    assert!(summary.truncated);
    assert_eq!(summary.items.len(), 1);
    assert_eq!(summary.counts.total, 2);
    assert!(summary.items[0].after.as_deref().unwrap().ends_with('…'));
}

#[test]
fn a_move_below_the_label_precision_is_still_reported() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let (first, _) = first_two_stories(&presentation);
    let target = ShapeTarget {
        slide_id: first.slide_id.clone(),
        shape_id: first.shape_id.clone(),
    };
    let place = |x: i64| EditStep::SetShapeRect {
        target: target.clone(),
        rect: ShapeRect {
            x,
            y: 914_400,
            width: 1_828_800,
            height: 914_400,
        },
        expect: None,
    };
    let version = presentation.version();
    presentation
        .apply_edits(&request(version, vec![place(914_400)]))
        .unwrap()
        .unwrap();
    let before = presentation.version();
    presentation
        .apply_edits(&request(before.clone(), vec![place(914_400 + 3000)]))
        .unwrap()
        .unwrap();
    let summary = presentation
        .changes_since(&before, &SummaryOptions::default())
        .unwrap()
        .unwrap();
    assert_eq!(summary.items.len(), 1);
    assert!(summary.items[0].location.ends_with("(position)"));
}

#[test]
fn the_base_of_the_eighth_most_recent_batch_stays_summarisable() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let (first, _) = first_two_stories(&presentation);
    let mut bases = Vec::new();
    for round in 0..9 {
        let base = presentation.version();
        bases.push(base.clone());
        presentation
            .apply_edits(&request(
                base,
                vec![prefix(first.clone(), &format!("{round} "))],
            ))
            .unwrap()
            .unwrap();
    }
    let options = SummaryOptions::default();
    let summary =
        |version: &DocumentVersion| presentation.changes_since(version, &options).unwrap();
    assert!(summary(&bases[1]).is_ok());
    assert_eq!(
        summary(&bases[0]).unwrap_err().failure.code,
        EditFailureCode::StaleVersion
    );
}
