use betteroffice_agents::pptx::ProposalStatus;
use betteroffice_agents::{PptxAgentPresentation, open_pptx};
use betteroffice_pptx::UndoCaptureMode;
use serde_json::{Value, json};

const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DATE: &str = "2024-01-31T10:30:00+01:00";

fn deck() -> PptxAgentPresentation {
    let ns = format!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{RELS}""#
    );
    let place = |x: u32, y: u32| {
        format!(r#"<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="5000" cy="1000"/></a:xfrm>"#)
    };
    let shape = |id: u32, name: &str, kind: &str, place: &str| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr/><p:nvPr>{kind}</p:nvPr></p:nvSpPr><p:spPr>{place}</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Old</a:t></a:r></a:p></p:txBody></p:sp>"#
        )
    };
    let tree = |shapes: String| {
        format!(
            r#"<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld>"#
        )
    };
    let title = r#"<p:ph type="title"/>"#;
    let rels = |links: String| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#
        )
    };
    let rel = |id: &str, kind: &str, target: &str| {
        format!(r#"<Relationship Id="{id}" Type="{RELS}/{kind}" Target="{target}"/>"#)
    };
    let kind = |part: &str, kind: &str| {
        format!(
            r#"<Override PartName="/ppt/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.{kind}+xml"/>"#
        )
    };
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{}{}{}{}{}</Types>"#,
                kind("presentation", "presentation.main"),
                kind("slides/slide1", "slide"),
                kind("slides/slide2", "slide"),
                kind("slides/slide3", "slide"),
                kind("slideLayouts/slideLayout1", "slideLayout"),
            ),
        ),
        (
            "_rels/.rels".to_owned(),
            rels(rel("doc", "officeDocument", "ppt/presentation.xml")),
        ),
        (
            "ppt/presentation.xml".to_owned(),
            format!(
                r#"<p:presentation {ns}><p:sldIdLst><p:sldId id="256" r:id="s1"/><p:sldId id="257" r:id="s2"/><p:sldId id="258" r:id="s3"/></p:sldIdLst><p:sldSz cx="6096000" cy="3429000"/></p:presentation>"#
            ),
        ),
        (
            "ppt/_rels/presentation.xml.rels".to_owned(),
            rels(
                (1..=3)
                    .map(|n| rel(&format!("s{n}"), "slide", &format!("slides/slide{n}.xml")))
                    .collect(),
            ),
        ),
        (
            "ppt/slideLayouts/slideLayout1.xml".to_owned(),
            format!(
                "<p:sldLayout {ns}>{}</p:sldLayout>",
                tree(shape(2, "Title", title, &place(38_100, 50_800)))
            ),
        ),
    ];
    for n in 1..=3 {
        let shapes = shape(2, "Box", "", &place(12_700, 25_400)) + &shape(3, "Title", title, "");
        parts.push((
            format!("ppt/slides/slide{n}.xml"),
            format!("<p:sld {ns}>{}</p:sld>", tree(shapes)),
        ));
        parts.push((
            format!("ppt/slides/_rels/slide{n}.xml.rels"),
            rels(rel(
                "layout",
                "slideLayout",
                "../slideLayouts/slideLayout1.xml",
            )),
        ));
    }
    let parts = parts.into_iter();
    let parts: Vec<_> = parts.map(|(name, xml)| (name, xml.into_bytes())).collect();
    open_pptx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn propose(deck: &mut PptxAgentPresentation, edits: Value) -> String {
    let request = json!({ "author": "Ann Lee", "edits": edits });
    deck.propose(serde_json::from_value(request).unwrap())
        .unwrap()
        .id
}

/// Slide, place and text of each comment.
fn comments(deck: &PptxAgentPresentation) -> Vec<(String, i64, i64, String)> {
    let comments = deck.presentation().snapshot().unwrap().comments;
    for comment in &comments {
        assert_eq!((&*comment.author, &*comment.initials), ("Ann Lee", "AL"));
        assert_eq!(comment.created.as_deref(), Some("2024-01-31T09:30:00Z"));
    }
    let slide = |id: String| id.rsplit(':').next().unwrap().to_owned();
    let mut comments: Vec<_> = comments
        .into_iter()
        .map(|c| (slide(c.slide_id), c.x_emu, c.y_emu, c.text))
        .collect();
    comments.sort_by(|a, b| (&a.0, &a.3).cmp(&(&b.0, &b.3)));
    comments
}

fn replace(slide: usize, shape: usize, text: &str) -> Value {
    let id = format!("story:slide:{slide}:{}:shape:{shape}:0", 256 + slide);
    json!({ "type": "replaceText", "storyId": id, "start": 0, "end": 3, "text": text })
}

#[test]
fn each_change_gets_a_comment_and_one_undo_takes_all_back() {
    let mut deck = deck();
    let before = deck.presentation().snapshot().unwrap();
    let rect = json!({ "x": 88_900, "y": 101_600, "width": 5_000, "height": 1_000 });
    let edits = json!([
        replace(0, 0, "New"),
        replace(0, 1, &"n".repeat(200)),
        { "type": "setShapeRect", "slideId": "slide:0:256", "shapeId": "slide:0:256:shape:0", "rect": rect },
        { "type": "setSlideNotes", "slideId": "slide:0:256", "text": "Slowly" },
        { "type": "addTextBox", "slideId": "slide:0:256", "draft": {
            "name": "Note", "text": "Hi", "style": {}, "rect": { "x": 114_300, "y": 127_000, "width": 10_000, "height": 5_000 }
        } },
        { "type": "setShapeRect", "slideId": "slide:2:258", "shapeId": "slide:2:258:shape:1",
          "rect": { "x": 38_100, "y": 50_800, "width": 10_000, "height": 1_000 } },
        { "type": "removeShape", "slideId": "slide:2:258", "shapeId": "slide:2:258:shape:0" },
        { "type": "moveSlide", "slideId": "slide:2:258", "afterSlideId": null },
        { "type": "deleteSlide", "slideId": "slide:1:257" }
    ]);
    let id = propose(&mut deck, edits);
    assert_eq!(
        deck.accept_attributed(&id, DATE).unwrap().status,
        ProposalStatus::Accepted
    );
    let long = format!("Changed \"Old\" to \"{}…\"", "n".repeat(120));
    let expected = [
        ("256", 114_300, 127_000, "Added \"Note\""),
        ("256", 0, 0, "Changed \"\" to \"Slowly\""),
        (
            "256",
            88_900,
            101_600,
            "Changed \"Old\" to \"New\"; Moved \"Box\"",
        ),
        ("256", 38_100, 50_800, &long),
        ("258", 0, 0, "Moved the slide"),
        ("258", 12_700, 25_400, "Removed \"Box\""),
        ("258", 38_100, 50_800, "Resized \"Title\""),
    ];
    let expected = expected.map(|(slide, x, y, text)| (slide.to_owned(), x, y, text.to_owned()));
    assert_eq!(comments(&deck), expected);
    let saved = open_pptx(&deck.export(None).unwrap()).unwrap();
    assert_eq!(comments(&saved), expected);

    assert!(deck.presentation().undo());
    assert_eq!(deck.presentation().snapshot().unwrap(), before);
    assert!(!deck.presentation().can_undo());
}

#[test]
fn a_long_quote_shows_the_changed_word_between_ellipses() {
    let mut deck = deck();
    let line = format!("{}Old{}", "界".repeat(150), "é".repeat(150));
    let id = propose(&mut deck, json!([replace(0, 0, &line)]));
    deck.accept(&id).unwrap();
    let mut edit = replace(0, 0, "New");
    edit["start"] = json!(150);
    edit["end"] = json!(153);
    let id = propose(&mut deck, json!([edit]));
    deck.accept_attributed(&id, DATE).unwrap();
    let quote = |word: &str| format!("…{}{word}{}…", "界".repeat(60), "é".repeat(57));
    let expected = format!("Changed \"{}\" to \"{}\"", quote("Old"), quote("New"));
    assert_eq!(comments(&deck)[0].3, expected);
}

#[test]
fn moving_a_placeholder_at_its_inherited_size_only_reports_a_move() {
    let mut deck = deck();
    let edits = json!([{
        "type": "setShapeRect", "slideId": "slide:0:256", "shapeId": "slide:0:256:shape:1",
        "rect": { "x": 88_900, "y": 50_800, "width": 5_000, "height": 1_000 }
    }]);
    let id = propose(&mut deck, edits);
    deck.accept_attributed(&id, DATE).unwrap();
    assert_eq!(
        comments(&deck),
        [(
            "256".to_owned(),
            88_900,
            50_800,
            "Moved \"Title\"".to_owned()
        )]
    );
}

#[test]
fn a_change_that_changes_nothing_gets_no_comment() {
    let mut deck = deck();
    let id = propose(
        &mut deck,
        json!([replace(0, 0, "New"), replace(0, 1, "Old")]),
    );
    deck.accept_attributed(&id, DATE).unwrap();
    assert_eq!(comments(&deck).len(), 1);
}

#[test]
fn an_invalid_date_leaves_the_deck_unchanged_and_the_proposal_pending() {
    let mut deck = deck();
    let id = propose(&mut deck, json!([replace(0, 0, "New")]));
    let before = deck.presentation().snapshot().unwrap();
    let long = format!("2024-01-31T09:30:00.{}Z", "1".repeat(100_000));
    for date in [
        "",
        "2024-01-31",
        "2024-01-31T09:30:00",
        "2024-01-31T09:30:60Z",
        "0000-01-01T00:00:00Z",
        "2023-02-29T00:00:00Z",
        &long,
    ] {
        assert_eq!(
            deck.accept_attributed(&id, date).unwrap_err().code,
            "INVALID_ARGUMENT"
        );
        assert_eq!(deck.presentation().snapshot().unwrap(), before);
        assert_eq!(deck.review(&id).unwrap().status, ProposalStatus::Pending);
    }
    assert_eq!(
        deck.accept_attributed("proposal9", DATE).unwrap_err().code,
        "UNKNOWN_PROPOSAL"
    );
}

#[test]
fn a_slide_that_got_the_layout_it_had_gets_no_comment() {
    let mut deck = deck();
    let layout = "ppt/slideLayouts/slideLayout1.xml";
    let same =
        json!({ "type": "setSlideLayout", "slideId": "slide:1:257", "layoutPartPath": layout });
    let id = propose(&mut deck, json!([replace(0, 0, "New"), same]));
    deck.accept_attributed(&id, DATE).unwrap();
    assert_eq!(comments(&deck).len(), 1);
}

#[test]
fn a_change_of_only_the_east_asian_font_gets_a_comment() {
    let mut deck = deck();
    let arial = |end: u32| {
        json!({ "type": "formatText", "storyId": "story:slide:0:256:shape:0:0",
            "start": 0, "end": end, "patch": { "fontFamily": "Arial" } })
    };
    let id = propose(&mut deck, json!([arial(3), replace(0, 0, "Old 中文")]));
    deck.accept(&id).unwrap();
    let before = deck.presentation().snapshot().unwrap();
    let id = propose(&mut deck, json!([arial(6)]));
    deck.accept_attributed(&id, DATE).unwrap();
    let after = deck.presentation().snapshot().unwrap();
    assert_eq!(after.slides, before.slides);
    let comment = ("256".into(), 12_700, 25_400, "Changed \"Box\"".into());
    assert_eq!(comments(&deck), [comment]);
}

#[test]
fn one_undo_leaves_an_earlier_edit_with_manual_undo_steps() {
    let mut deck = deck();
    deck.presentation()
        .set_undo_capture_mode(UndoCaptureMode::Manual);
    let id = propose(&mut deck, json!([replace(1, 0, "Own")]));
    deck.accept(&id).unwrap();
    let before = deck.presentation().snapshot().unwrap();
    let id = propose(&mut deck, json!([replace(0, 0, "New")]));
    deck.accept_attributed(&id, DATE).unwrap();
    assert!(deck.presentation().undo());
    assert_eq!(deck.presentation().snapshot().unwrap(), before);
    assert!(deck.presentation().can_undo());
}
