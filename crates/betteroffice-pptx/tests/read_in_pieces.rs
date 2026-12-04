use betteroffice_pptx::{
    Budget, EditFailureCode, EditRequest, FindQuery, FindScope, Location, OutlineKind,
    OutlineOptions, PptxAnchor, PptxExportOptions, Presentation, ReadFormat, ReadRange,
    ReadRequest, TextRange,
};
use serde_json::json;

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn export_options() -> PptxExportOptions {
    PptxExportOptions {
        include_hidden_slides: Some(true),
        include_notes: Some(true),
        ..PptxExportOptions::default()
    }
}

fn read_all(
    deck: &Presentation,
    format: ReadFormat,
    budget: Budget,
) -> (String, usize, Vec<PptxAnchor>) {
    let mut content = String::new();
    let mut pages = 0;
    let mut from = None;
    let mut anchors = Vec::new();
    loop {
        let page = deck
            .read(&ReadRange {
                from: from.clone(),
                to: None,
                budget,
                format,
            })
            .unwrap()
            .unwrap();
        assert!(!page.anchors.is_empty());
        assert_eq!(page.truncated, page.next.is_some());
        anchors.extend(page.anchors.iter().map(|anchor| anchor.anchor.clone()));
        content.push_str(&page.content);
        pages += 1;
        match page.next {
            Some(next) => {
                assert_ne!(Some(&next), from.as_ref());
                from = Some(next);
            }
            None => return (content, pages, anchors),
        }
    }
}

#[test]
fn the_outline_lists_every_slide_with_an_anchor_read_accepts() {
    let deck = Presentation::open(DECK).unwrap();
    let outline = deck.outline(&OutlineOptions::default()).unwrap().unwrap();
    assert_eq!(outline.version, deck.version());
    assert_eq!(outline.entries.len(), 3);
    assert!(!outline.truncated);
    for (index, entry) in outline.entries.iter().enumerate() {
        assert_eq!(entry.kind, OutlineKind::Slide);
        assert_eq!(entry.page_or_slide, Some(index as u32 + 1));
        assert!(!entry.text.is_empty());
        assert!(entry.detail.shape_count >= 10);
        assert!(!entry.detail.has_notes);
        let page = deck
            .read(&ReadRange {
                from: Some(entry.anchor.clone()),
                budget: Budget::Chars(10),
                ..ReadRange::default()
            })
            .unwrap()
            .unwrap();
        assert_eq!(page.anchors[0].anchor, entry.anchor);
        assert!(page.content.starts_with(&format!("[Slide {}]", index + 1)));
    }
    let limited = deck
        .outline(&OutlineOptions {
            limit: Some(2),
            ..OutlineOptions::default()
        })
        .unwrap()
        .unwrap();
    assert_eq!(limited.entries.len(), 2);
    assert!(limited.truncated);
}

#[test]
fn following_next_reproduces_the_markdown_export_without_gaps_or_repeats() {
    let deck = Presentation::open(DECK).unwrap();
    let expected = deck
        .export_markdown(&export_options())
        .unwrap()
        .unwrap()
        .content
        .markdown;
    for budget in [Budget::Chars(1), Budget::Chars(300), Budget::Tokens(100)] {
        let (content, pages, _) = read_all(&deck, ReadFormat::Markdown, budget);
        assert_eq!(content, expected, "{budget:?}");
        assert!(pages > 1);
    }
}

#[test]
fn text_and_structured_pages_cover_every_slide_once() {
    let deck = Presentation::open(DECK).unwrap();
    let (whole, one, _) = read_all(&deck, ReadFormat::Text, Budget::Chars(1_000_000));
    assert_eq!(one, 1);
    for number in 1..=3 {
        assert_eq!(whole.matches(&format!("[Slide {number}]\n")).count(), 1);
    }
    assert!(whole.contains("Office files,\nwithout the office.\n"));
    assert!(whole.contains("Layer\tRust owner\tContract\tResult\n"));

    let (paged, pages, anchors) = read_all(&deck, ReadFormat::Text, Budget::Chars(200));
    assert_eq!(paged, whole);
    assert!(pages > 3);
    for anchor in anchors.iter().step_by(7) {
        let page = deck
            .read(&ReadRange {
                from: Some(anchor.clone()),
                budget: Budget::Chars(1_000_000),
                ..ReadRange::default()
            })
            .unwrap()
            .unwrap();
        assert!(whole.ends_with(&page.content));
    }

    let (structured, ..) = read_all(&deck, ReadFormat::Structured, Budget::Chars(1));
    let slides: Vec<Vec<serde_json::Value>> = serde_json::Deserializer::from_str(&structured)
        .into_iter()
        .collect::<Result<_, _>>()
        .unwrap();
    assert_eq!(slides.len(), 3);
    assert!(slides.iter().all(|page| page.len() == 1));
}

#[test]
fn to_stops_a_read_before_its_unit() {
    let deck = Presentation::open(DECK).unwrap();
    let outline = deck.outline(&OutlineOptions::default()).unwrap().unwrap();
    let first = deck
        .read(&ReadRange {
            from: Some(outline.entries[0].anchor.clone()),
            to: Some(outline.entries[1].anchor.clone()),
            budget: Budget::Chars(1_000_000),
            format: ReadFormat::Text,
        })
        .unwrap()
        .unwrap();
    assert!(first.content.starts_with("[Slide 1]"));
    assert!(!first.content.contains("[Slide 2]"));
    assert!(first.next.is_none());

    let missing = deck
        .read(&ReadRange {
            from: Some(PptxAnchor::Slide {
                slide_id: "slide:9:9".to_owned(),
            }),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap_err();
    assert_eq!(missing.failure.code, EditFailureCode::MissingTarget);
}

fn story_text(deck: &Presentation, range: &TextRange) -> String {
    let read = deck
        .read_content(&ReadRequest {
            slide_ids: Some(vec![range.slide_id.clone()]),
        })
        .unwrap()
        .unwrap();
    read.stories
        .into_iter()
        .find(|story| story.story_id == range.story_id)
        .unwrap()
        .text
}

#[test]
fn every_match_replaces_exactly_the_matched_text() {
    let deck = Presentation::open(DECK).unwrap();
    let mut query = FindQuery::<FindScope>::new("e");
    query.whole_word = false;
    query.match_case = true;
    let found = deck.find(&query).unwrap().unwrap();
    assert_eq!(found.version, deck.version());
    assert!(found.matches.len() > 20);
    for found in found.matches.iter().step_by(5) {
        let fresh = Presentation::open(DECK).unwrap();
        let PptxAnchor::Range(range) = &found.anchor else {
            panic!("a match is a range anchor");
        };
        let before: Vec<u16> = story_text(&fresh, range).encode_utf16().collect();
        assert_eq!(
            String::from_utf16(&before[range.start as usize..range.end as usize]).unwrap(),
            found.text
        );
        let request: EditRequest = serde_json::from_value(json!({
            "expectVersion": fresh.version().as_str(),
            "steps": [{
                "op": "replaceText",
                "target": { "kind": "range", "slideId": range.slide_id, "shapeId": range.shape_id,
                    "storyId": range.story_id, "start": range.start, "end": range.end },
                "text": "<<>>",
            }],
        }))
        .unwrap();
        fresh.apply_edits(&request).unwrap().unwrap();
        let mut expected = before[..range.start as usize].to_vec();
        expected.extend("<<>>".encode_utf16());
        expected.extend_from_slice(&before[range.end as usize..]);
        assert_eq!(
            story_text(&fresh, range),
            String::from_utf16(&expected).unwrap()
        );
    }
}

#[test]
fn find_honours_regex_scope_limit_and_reports_the_slide() {
    let deck = Presentation::open(DECK).unwrap();
    let mut query = FindQuery::<FindScope>::new(r"\bPP?TX\b");
    query.regex = true;
    query.match_case = true;
    let found = deck.find(&query).unwrap().unwrap();
    assert!(found.matches.iter().all(|m| m.text == "PPTX"));
    assert!(found.matches.iter().any(|m| m.page_or_slide == Some(1)));
    assert!(found.matches.iter().all(|m| m.context.contains("PPTX")));

    let slide_ids = deck.slide_ids().unwrap();
    let mut scoped = FindQuery::new("e");
    scoped.within = Some(FindScope {
        slide_id: slide_ids[2].clone(),
        shape_id: None,
        story_id: None,
    });
    let scoped = deck.find(&scoped).unwrap().unwrap();
    assert!(!scoped.matches.is_empty());
    assert!(scoped.matches.iter().all(|m| m.page_or_slide == Some(3)));

    let mut limited = FindQuery::<FindScope>::new("e");
    limited.limit = Some(3);
    let limited = deck.find(&limited).unwrap().unwrap();
    assert_eq!(limited.matches.len(), 3);
    assert!(limited.truncated);

    let mut broken = FindQuery::<FindScope>::new("(");
    broken.regex = true;
    assert_eq!(
        deck.find(&broken).unwrap().unwrap_err().failure.code,
        EditFailureCode::InvalidStep
    );
}

#[test]
fn a_slide_and_shape_location_anchors_an_edit_target() {
    let deck = Presentation::open(DECK).unwrap();
    let snapshot = deck.snapshot().unwrap();
    let shape = snapshot.slides[1].shapes[0].id.clone();
    let anchor = deck
        .anchor_at(&Location::Slide {
            slide: 2,
            shape: Some(shape.clone()),
        })
        .unwrap()
        .unwrap();
    let PptxAnchor::Shape { slide_id, shape_id } = &anchor else {
        panic!("a shape location is a shape anchor");
    };
    assert_eq!((slide_id, shape_id), (&snapshot.slides[1].id, &shape));
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": deck.version().as_str(),
        "steps": [{
            "op": "setShapeFill",
            "target": { "slideId": slide_id, "shapeId": shape_id },
            "color": "#112233",
        }],
    }))
    .unwrap();
    assert!(deck.apply_edits(&request).unwrap().unwrap().applied);

    let slide = deck
        .anchor_at(&Location::Slide {
            slide: 3,
            shape: None,
        })
        .unwrap()
        .unwrap();
    assert_eq!(
        slide,
        PptxAnchor::Slide {
            slide_id: snapshot.slides[2].id.clone()
        }
    );
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": deck.version().as_str(),
        "steps": [{
            "op": "setSlideNotes",
            "target": { "slideId": snapshot.slides[2].id },
            "text": "Speaker notes",
        }],
    }))
    .unwrap();
    deck.apply_edits(&request).unwrap().unwrap();
    assert!(
        deck.outline(&OutlineOptions::default())
            .unwrap()
            .unwrap()
            .entries[2]
            .detail
            .has_notes
    );

    for location in [
        Location::Slide {
            slide: 4,
            shape: None,
        },
        Location::Slide {
            slide: 0,
            shape: None,
        },
        Location::Slide {
            slide: 1,
            shape: Some("nope".to_owned()),
        },
    ] {
        assert_eq!(
            deck.anchor_at(&location).unwrap().unwrap_err().failure.code,
            EditFailureCode::MissingTarget
        );
    }
    assert_eq!(
        deck.anchor_at(&Location::Page { page: 1, offset: 0 })
            .unwrap()
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::Unsupported
    );
}

#[test]
fn a_read_after_an_edit_shows_the_edit() {
    let deck = Presentation::open(DECK).unwrap();
    let text = |deck: &Presentation| {
        deck.read(&ReadRange {
            budget: Budget::Chars(1 << 20),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap()
    };
    let before = text(&deck);
    let found = deck
        .find(&FindQuery::<FindScope>::new("e"))
        .unwrap()
        .unwrap();
    let PptxAnchor::Range(range) = &found.matches[0].anchor else {
        panic!("a match is a range anchor");
    };
    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": deck.version().as_str(),
        "steps": [{
            "op": "replaceText",
            "target": { "kind": "range", "slideId": range.slide_id, "shapeId": range.shape_id,
                "storyId": range.story_id, "start": range.start, "end": range.end },
            "text": "<<edited>>",
        }],
    }))
    .unwrap();
    deck.apply_edits(&request).unwrap().unwrap();
    let after = text(&deck);
    assert!(!before.content.contains("<<edited>>"));
    assert!(after.content.contains("<<edited>>"));
    assert_eq!(after.version, deck.version());
}
