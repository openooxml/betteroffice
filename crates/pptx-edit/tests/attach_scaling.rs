#[path = "../../pptx-parse/tests/common/strikethrough.rs"]
mod strikethrough;

use pptx_edit::engine::{Document, Host};
use pptx_edit::test_counters::{self, AttachWork};
use pptx_edit::{DeckSession, EditCtx, SlideSnapshot, TextRunSnapshot, TextStyle, TextStylePatch};
use yrs::updates::decoder::Decode;
use yrs::{Doc, Map, ReadTxn, StateVector, Transact, Update};

const DEFAULTS_SOURCE: &[u8] = include_bytes!("fixtures/deck-schema-v2.1-defaults.pptx");
const DEMO: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const DEFAULTS_SLIDE: &str = "ppt/slides/slide1.xml";
const META: &str = "pptx:meta";
const STORY_COUNTS: [usize; 3] = [40, 160, 640];
const DELETIONS_PER_STORY: u32 = 6;

fn hydrated(update: &[u8]) -> Doc {
    let doc = Doc::new();
    doc.transact_mut()
        .apply_update(Update::decode_v1(update).unwrap())
        .unwrap();
    doc
}

fn restamped(update: &[u8], version: f64) -> Vec<u8> {
    let doc = hydrated(update);
    let meta = doc.transact().get_map(META).unwrap();
    meta.insert(&mut doc.transact_mut(), "schemaVersion", version);
    doc.transact()
        .encode_state_as_update_v1(&StateVector::default())
}

fn without_keys(value: &mut serde_json::Value, keys: &[&str]) {
    match value {
        serde_json::Value::Object(map) => {
            for key in keys {
                map.remove(*key);
            }
            for value in map.values_mut() {
                without_keys(value, keys);
            }
        }
        serde_json::Value::Array(values) => values
            .iter_mut()
            .for_each(|value| without_keys(value, keys)),
        _ => {}
    }
}

fn legacy_seed(source: &[u8], client_id: u64) -> Vec<u8> {
    let mut value = serde_json::to_value(pptx_parse::parse_pptx(source).unwrap()).unwrap();
    without_keys(&mut value, &["caps", "colorMap", "colorMapOverride"]);
    let package = serde_json::from_value(value).unwrap();
    let legacy = DeckSession::from_package_with_source(package, source, client_id).unwrap();
    restamped(&restamped(&legacy.encode_state_as_update_v1(), 2.0), 2.1)
}

fn with_copies(count: usize) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(DEFAULTS_SOURCE).unwrap();
    let (_, bytes) = parts
        .iter_mut()
        .find(|(name, _)| name == DEFAULTS_SLIDE)
        .unwrap();
    let slide = String::from_utf8(bytes.clone()).unwrap();
    let start = slide
        .find(r#"<p:sp><p:nvSpPr><p:cNvPr id="10" name="Direct all caps"/>"#)
        .unwrap();
    let end = start + slide[start..].find("</p:sp>").unwrap() + "</p:sp>".len();
    let template = &slide[start..end];
    let copies: String = (0..count)
        .map(|index| {
            template.replace(
                r#"id="10" name="Direct all caps""#,
                &format!(r#"id="{}" name="Copy {index}""#, 1000 + index),
            )
        })
        .collect();
    *bytes = slide
        .replacen("</p:spTree>", &format!("{copies}</p:spTree>"), 1)
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn attach_work(count: usize) -> (usize, AttachWork) {
    let source = with_copies(count);
    let doc = hydrated(&legacy_seed(&source, 44500));
    let fresh = DeckSession::open(&source, 44501).unwrap();
    let stories: Vec<_> = fresh.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .flat_map(|shape| shape.text_stories.iter().map(|story| story.id.clone()))
        .collect();
    {
        let mut txn = doc.transact_mut();
        let map = txn.get_map("pptx:stories").unwrap();
        for story in &stories {
            let text = map
                .get(&txn, story)
                .unwrap()
                .cast::<yrs::TextRef>()
                .unwrap();
            for index in (0..DELETIONS_PER_STORY).rev() {
                yrs::Text::remove_range(&text, &mut txn, index * 2, 1);
            }
        }
    }
    for story in &stories {
        for index in (0..DELETIONS_PER_STORY).rev() {
            fresh
                .delete_text(&EditCtx::local("fixture"), story, index * 2, index * 2 + 1)
                .unwrap();
        }
    }
    let update = doc
        .transact()
        .encode_state_as_update_v1(&StateVector::default());
    test_counters::take();
    let attached = DeckSession::open_from_update_with_source(&update, &source, 44502).unwrap();
    let work = test_counters::take();
    for story in &stories {
        assert_eq!(attached.story(story).unwrap(), fresh.story(story).unwrap());
    }
    (stories.len(), work)
}

#[test]
fn a_selected_shape_reads_only_its_slide() {
    let host = Host {
        entropy: || 0,
        timer_ms: || 0.0,
    };
    let document = Document::open_collaborative(&strikethrough::deck(), 44513.0, host).unwrap();
    let session = document.session();
    let first = session.slide_ids().unwrap()[0].clone();
    for index in 1..4 {
        session
            .duplicate_slide(&EditCtx::local("fixture"), &first, index)
            .unwrap();
    }
    let slides = session.slide_ids().unwrap();
    assert_eq!(slides.len(), 4);
    let read = |id: &str| -> serde_json::Value {
        serde_json::from_str(&document.change_snapshot_json(Some(id)).unwrap()).unwrap()
    };
    test_counters::take_slides_read();
    for id in &slides {
        let alone = read(id);
        assert_eq!(test_counters::take_slides_read(), 1);
        assert_eq!(alone["slides"].as_array().unwrap().len(), 1);
        assert_eq!(alone["slides"][0]["id"], id.as_str());
    }
    assert_eq!(read("nobody")["slides"], serde_json::json!([]));
    assert_eq!(test_counters::take_slides_read(), 0);
}

#[test]
fn a_save_reads_only_the_slides_changed_since_the_one_before() {
    let context = EditCtx::local("fixture");
    let session = DeckSession::open(DEMO, 44514).unwrap();
    let slides = session.slide_ids().unwrap();
    assert_eq!(slides.len(), 3);
    let read = || {
        test_counters::take_slides_read();
        test_counters::take_source_slides_read();
        session.save().unwrap();
        (
            test_counters::take_slides_read(),
            test_counters::take_source_slides_read(),
        )
    };
    assert_eq!(read(), (3, 3));
    assert_eq!(read(), (0, 0));
    session
        .set_slide_notes(&context, &slides[1], "Notes")
        .unwrap();
    assert_eq!(read(), (1, 1));
    assert_eq!(read(), (1, 1), "it still differs from the source");
    session.duplicate_slide(&context, &slides[0], 1).unwrap();
    assert_eq!(read(), (3, 2), "a copy is compared with its source");
}

#[test]
fn saving_after_enter_writes_the_seed_again_only_when_a_letter_of_it_is_gone() {
    let source = include_bytes!("fixtures/deck-schema-v2.1-edits.pptx");
    let context = EditCtx::local("fixture");
    let session = DeckSession::open(source, 44514).unwrap();
    let story = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    session.delete_text(&context, &story, 0, 1).unwrap();
    session.insert_paragraph_break(&context, &story, 4).unwrap();
    // A restored session no longer holds the deleted letter.
    let update = session.encode_state_as_update_v1();
    let restored = DeckSession::open_from_update_with_source(&update, source, 44515).unwrap();
    for (session, written_again) in [(session, false), (restored, true)] {
        test_counters::take();
        let saved = session.save().unwrap();
        assert_eq!(test_counters::take().replayed_reads > 0, written_again);
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let (_, slide) = parts
            .iter()
            .find(|(path, _)| path == DEFAULTS_SLIDE)
            .unwrap();
        let slide = std::str::from_utf8(slide).unwrap();
        let line = slide.split("<a:p>").nth(1).unwrap();
        assert!(line.contains("<a:t>lpha</a:t>"), "{line}");
        assert!(line.contains(r#"lang="en-US""#), "{line}");
    }
}

#[test]
fn splitting_and_joining_a_paragraph_reads_only_its_slide() {
    let context = EditCtx::local("fixture");
    let session = DeckSession::open(&strikethrough::deck(), 44512).unwrap();
    let first = session.snapshot().unwrap().slides[0].id.clone();
    for index in 1..4 {
        session.duplicate_slide(&context, &first, index).unwrap();
    }
    let before = session.snapshot().unwrap();
    let story = &before.slides[2].shapes[0].text_stories[0].id;
    test_counters::take_slides_read();
    session.insert_paragraph_break(&context, story, 1).unwrap();
    assert_eq!(test_counters::take_slides_read(), 1);
    session.delete_paragraph_break(&context, story, 1).unwrap();
    assert_eq!(test_counters::take_slides_read(), 1);
}

#[test]
fn migrating_and_attaching_reads_each_story_once_and_builds_snapshots_once() {
    let runs: Vec<_> = STORY_COUNTS.into_iter().map(attach_work).collect();
    println!("{runs:?}");
    let once = |work: &AttachWork| {
        (
            work.visible_builds,
            work.replay_seeds,
            work.seeded_snapshots,
            work.live_snapshots,
        )
    };
    let base = |copies: usize, reads: usize| reads.checked_sub(copies);
    let (_, first) = &runs[0];
    for (copies, (_, work)) in STORY_COUNTS.into_iter().zip(&runs) {
        assert_eq!(once(work), once(first), "{runs:?}");
        assert!(base(copies, work.story_reads).is_some(), "{runs:?}");
        assert_eq!(
            base(copies, work.story_reads),
            base(STORY_COUNTS[0], first.story_reads),
            "{runs:?}"
        );
        assert_eq!(
            base(copies, work.replayed_reads),
            base(STORY_COUNTS[0], first.replayed_reads),
            "{runs:?}"
        );
    }
}

#[test]
fn clearing_a_strike_reads_only_the_slide_of_its_text() {
    let context = EditCtx::local("fixture");
    let session = DeckSession::open(&strikethrough::deck(), 44510).unwrap();
    let first = session.snapshot().unwrap().slides[0].id.clone();
    for index in 1..4 {
        session.duplicate_slide(&context, &first, index).unwrap();
    }
    let slides = session.snapshot().unwrap().slides;
    let strike = Some("noStrike".to_owned());
    let typed = TextStyle {
        strike: strike.clone(),
        ..TextStyle::default()
    };
    let patch = TextStylePatch {
        strike,
        ..TextStylePatch::default()
    };
    test_counters::take_slides_read();
    let mut edits = 0;
    for shape in slides.iter().flat_map(|slide| &slide.shapes) {
        let story = &shape.text_stories[0].id;
        session
            .insert_text(&context, story, 1, "X", &typed)
            .unwrap();
        session.format_text(&context, story, 0, 1, &patch).unwrap();
        edits += 2;
    }
    let read = test_counters::take_slides_read();
    let edited = session.snapshot().unwrap().slides;
    let runs = |slide: &SlideSnapshot| -> Vec<Vec<TextRunSnapshot>> {
        let shapes = slide.shapes.iter();
        shapes
            .map(|shape| shape.text_stories[0].paragraphs[0].runs.clone())
            .collect()
    };
    for slide in &edited {
        assert_eq!(runs(slide), runs(&edited[0]));
        let struck = |shape: usize| {
            let shapes = runs(slide);
            let typed = shapes[shape].iter().find(|run| run.text.contains('X'));
            typed.unwrap().style.strike.clone()
        };
        assert_eq!(struck(1).as_deref(), Some("noStrike"));
        assert_eq!(struck(3), None);
    }
    assert_eq!((edited.len(), read), (4, edits));
}

#[test]
fn listing_no_proposals_reads_no_slide() {
    let session = DeckSession::open(&strikethrough::deck(), 44511).unwrap();
    test_counters::take_slides_read();
    assert!(session.proposals().unwrap().is_empty());
    assert_eq!(test_counters::take_slides_read(), 0);
}
