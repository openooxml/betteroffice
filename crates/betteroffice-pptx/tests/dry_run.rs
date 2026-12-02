use std::cell::Cell;
use std::rc::Rc;

use betteroffice_pptx::{
    DryRunOptions, EditHistory, EditRequest, EditSource, EditStep, Presentation, ReadRequest,
    TargetEdge, TextRange, TextTarget,
};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn request(presentation: &Presentation) -> (EditRequest, String) {
    let read = presentation
        .read_content(&ReadRequest::default())
        .unwrap()
        .unwrap();
    let story = &read.stories[0];
    let range = |start, end| {
        TextTarget::Range(TextRange {
            slide_id: story.slide_id.clone(),
            shape_id: story.shape_id.clone(),
            story_id: story.story_id.clone(),
            start,
            end,
        })
    };
    let request = EditRequest {
        expect_version: read.version.clone(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps: vec![EditStep::InsertText {
            target: range(0, 0),
            at: TargetEdge::Start,
            text: "Draft: ".into(),
            expect: None,
        }],
    };
    (request, story.story_id.clone())
}

#[test]
fn a_dry_run_predicts_what_apply_writes() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let (request, story) = request(&presentation);
    let before = presentation.story(&story).unwrap().plain_text();
    let dry = presentation
        .dry_run(&request, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.base_version, presentation.version());
    assert_eq!(dry.steps[0].matches, 1);
    assert_eq!(dry.steps[0].changes[0].after, "Draft: ");
    assert_eq!(dry.steps[0].changes[0].before, "");
    assert_eq!(dry.affected.len(), 1);
    assert!(dry.calculation.is_none() && dry.save_report.is_none());

    let applied = presentation.apply_edits(&request).unwrap().unwrap();
    assert!(applied.applied);
    let after = presentation.story(&story).unwrap().plain_text();
    assert_eq!(after, format!("{}{before}", dry.steps[0].changes[0].after));
    assert_eq!(
        dry.affected
            .iter()
            .map(|slide| &slide.slide_id)
            .collect::<Vec<_>>(),
        applied.changed_slides.iter().collect::<Vec<_>>()
    );
}

#[test]
fn a_dry_run_leaves_version_history_and_peers_alone() {
    let presentation = Presentation::open_collaborative(FIXTURE, 101).unwrap();
    let updates = Rc::new(Cell::new(0));
    let observed = Rc::clone(&updates);
    let _subscription = presentation
        .observe_update_v1(move |_| observed.set(observed.get() + 1))
        .unwrap();
    let (request, story) = request(&presentation);
    let version = presentation.version();
    let snapshot = presentation.snapshot().unwrap();
    let text = presentation.story(&story).unwrap().plain_text();
    let dry = presentation
        .dry_run(&request, &DryRunOptions::default())
        .unwrap()
        .unwrap();
    assert!(dry.would_apply);
    assert_eq!(updates.get(), 0);
    assert_eq!(presentation.version(), version);
    assert!(!presentation.can_undo());
    assert_eq!(presentation.snapshot().unwrap(), snapshot);
    assert_eq!(presentation.story(&story).unwrap().plain_text(), text);

    presentation.apply_edits(&request).unwrap().unwrap();
    assert_eq!(updates.get(), 1);
    assert!(presentation.can_undo());
}

#[test]
fn text_can_be_left_out() {
    let presentation = Presentation::open(FIXTURE).unwrap();
    let (request, _) = request(&presentation);
    let options = DryRunOptions {
        text: false,
        ..DryRunOptions::default()
    };
    let dry = presentation.dry_run(&request, &options).unwrap().unwrap();
    assert_eq!(dry.steps[0].matches, 1);
    assert!(dry.steps[0].changes.is_empty());
}
