#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use betteroffice_agents::pptx::{ProposalChange, ProposalChangeKind as Kind};
use betteroffice_agents::{PptxAgentPresentation, open_pptx};
use betteroffice_pptx::{EditCtx, EditHistory, EditRequest, EditSource, EditStep, SlideSnapshot};
use serde_json::{Value, json};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn steps(steps: Value) -> Vec<EditStep> {
    serde_json::from_value(steps).unwrap()
}

fn first_slide(deck: &PptxAgentPresentation) -> SlideSnapshot {
    deck.presentation().snapshot().unwrap().slides.remove(0)
}

/// The first shape with text: its id, its story and its text.
fn texted(slide: &SlideSnapshot) -> (String, String, String) {
    let texts = slide.shapes.iter().find_map(|shape| {
        let story = shape.text_stories.first()?;
        let text = story.plain_text();
        (!text.is_empty()).then(|| (shape.id.clone(), story.id.clone(), text))
    });
    texts.unwrap()
}

fn seen(change: &ProposalChange) -> (&str, Option<Kind>, &str, &str) {
    (
        &change.reference,
        change.kind,
        &change.old_text,
        &change.new_text,
    )
}

#[test]
fn it_tells_what_applying_then_does_and_leaves_the_deck() {
    let deck = open_pptx(FIXTURE).unwrap();
    let file = deck.export(None).unwrap();
    let version = deck.presentation().version();
    let slide = first_slide(&deck);
    let (shape, story, text) = texted(&slide);
    let edits = steps(json!([
        { "op": "insertText", "at": "start", "text": "Draft: ", "target": {
            "kind": "range", "slideId": slide.id, "shapeId": shape, "storyId": story,
            "start": 0, "end": 0 } },
        { "op": "setSlideNotes", "target": { "slideId": slide.id }, "text": "Say hello" },
    ]));
    let dry = deck.dry_run(edits.clone()).unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.base_version, version.to_string());
    let changes: Vec<_> = dry.changes.iter().map(seen).collect();
    let after = format!("Draft: {text}");
    assert_eq!(
        changes,
        [
            (slide.id.as_str(), None, slide.notes.as_str(), "Say hello"),
            (shape.as_str(), None, text.as_str(), after.as_str()),
        ]
    );
    assert!(dry.changes.iter().all(|change| change.slide == 1));
    assert_eq!(deck.presentation().version(), version);
    assert_eq!(deck.export(None).unwrap(), file);

    let request = EditRequest {
        expect_version: version,
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps: edits,
    };
    let applied = deck.presentation().apply_edits(&request).unwrap().unwrap();
    assert_eq!(applied.receipts, dry.receipts);
    let now = first_slide(&deck);
    assert_eq!((texted(&now).2, now.notes.as_str()), (after, "Say hello"));
}

#[test]
fn a_move_is_listed_with_unchanged_text() {
    let deck = open_pptx(FIXTURE).unwrap();
    let slide = first_slide(&deck);
    let (shape, _, text) = texted(&slide);
    let edits = steps(json!([{ "op": "setShapeRect",
        "target": { "slideId": slide.id, "shapeId": shape },
        "rect": { "x": 100_000, "y": 200_000, "width": 3_000_000, "height": 900_000 } }]));
    let dry = deck.dry_run(edits).unwrap();
    let changes: Vec<_> = dry.changes.iter().map(seen).collect();
    assert_eq!(
        changes,
        [(shape.as_str(), None, text.as_str(), text.as_str())]
    );
}

#[test]
fn clearing_a_pattern_background_changes_the_slide() {
    let bytes = support::deck(&[("", false)], "", "", "", None);
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let mut entries = parts.iter_mut();
    let (_, slide) = entries.find(|(p, _)| p == "ppt/slides/slide1.xml").unwrap();
    let pattern = r#"<p:cSld><p:bg><p:bgPr><a:pattFill prst="pct5">
        <a:fgClr><a:srgbClr val="000000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr>
        </a:pattFill></p:bgPr></p:bg>"#;
    *slide = std::str::from_utf8(slide)
        .unwrap()
        .replace("<p:cSld>", pattern)
        .into_bytes();
    let mut deck = open_pptx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let id = first_slide(&deck).id;
    let step = json!({ "op": "setSlideBackground", "target": { "slideId": id },
        "background": null });
    check_change(&mut deck, step, &id);
}

#[test]
fn choosing_a_links_existing_run_color_changes_the_shape() {
    let link = r#"<a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill>
        <a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>
        </a:rPr><a:t>Next</a:t></a:r></a:p>"#;
    let shape = support::placeholder(2, "body", link, false);
    let bytes = support::deck(&[(&shape, false)], "", "", "", None);
    let mut deck = open_pptx(&bytes).unwrap();
    let slide = first_slide(&deck);
    let (shape, story, _) = texted(&slide);
    let step = json!({ "op": "formatText", "patch": { "color": "#112233" },
        "target": { "kind": "range", "slideId": slide.id, "shapeId": shape,
            "storyId": story, "start": 0, "end": 4 } });
    check_change(&mut deck, step, &shape);
}

fn check_change(deck: &mut PptxAgentPresentation, step: Value, id: &str) {
    let start = deck.checkpoint().unwrap();
    let edits = steps(json!([step]));
    let dry = deck.dry_run(edits.clone()).unwrap();
    assert_eq!(dry.changes.len(), 1);
    assert_eq!(dry.changes[0].reference, id);
    let request = EditRequest {
        expect_version: deck.presentation().version(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps: edits,
    };
    deck.presentation().apply_edits(&request).unwrap().unwrap();
    assert_eq!(deck.changes_since(&start.id).unwrap().changes, dry.changes);
}

#[test]
fn nothing_to_change_and_refusals() {
    let deck = open_pptx(FIXTURE).unwrap();
    let slide = first_slide(&deck);
    let notes = |id: &str, text: &str| json!([{ "op": "setSlideNotes", "target": { "slideId": id }, "text": text }]);
    let dry = deck.dry_run(steps(notes(&slide.id, &slide.notes))).unwrap();
    assert!(!dry.would_apply);
    assert!(dry.changes.is_empty());
    let refused = deck.dry_run(steps(notes("slide:none", "x"))).unwrap_err();
    assert_eq!(refused.code, "missing-target");
}

#[test]
fn hiding_a_slide_is_a_change() {
    let mut deck = open_pptx(FIXTURE).unwrap();
    let slide = first_slide(&deck);
    assert_eq!(slide.hidden, None);
    let start = deck.checkpoint().unwrap();
    let hide = |hidden: bool| {
        steps(json!([
            { "op": "setSlideHidden", "target": { "slideId": slide.id }, "hidden": hidden },
        ]))
    };
    let dry = deck.dry_run(hide(true)).unwrap();
    assert!(dry.would_apply);
    assert_eq!(dry.changes.len(), 1);
    assert_eq!(dry.changes[0].reference, slide.id);
    assert!(deck.dry_run(hide(false)).unwrap().changes.is_empty());

    let context = EditCtx::local("test");
    let presentation = deck.presentation();
    presentation
        .set_slide_hidden(&context, &slide.id, true)
        .unwrap();
    assert_eq!(first_slide(&deck).hidden, Some(true));
    assert_eq!(deck.changes_since(&start.id).unwrap().changes.len(), 1);
    let saved = open_pptx(&deck.export(None).unwrap()).unwrap();
    assert_eq!(first_slide(&saved).hidden, Some(true));
}
