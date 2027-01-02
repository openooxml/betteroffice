use std::collections::BTreeSet;

use betteroffice_agents::pptx::{Anchor, CommentPlace, List, NewComment};
use betteroffice_agents::{
    CommentBy, CommentOptions, CommentThread, DocumentToolError, PptxAgentPresentation, ReadFrom,
    attach_pptx, open_pptx,
};
use betteroffice_pptx::{EditCtx, Presentation, ShapeTarget};
use serde_json::json;

const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MODERN: &str = "http://schemas.microsoft.com/office/2018/10/relationships";

fn rels(links: &[(&str, &str, &str)]) -> String {
    let links = links.iter().map(|(id, kind, target)| {
        let kind = if kind.starts_with("http") {
            (*kind).to_owned()
        } else {
            format!("{RELS}/{kind}")
        };
        format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#)
    });
    let links: String = links.collect();
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#
    )
}

fn shape(id: u32, name: &str, paragraphs: &[&str]) -> String {
    let text: String = (paragraphs.iter())
        .map(|text| format!("<a:p><a:r><a:t>{text}</a:t></a:r></a:p>"))
        .collect();
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{}" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/>{text}</p:txBody></p:sp>"#,
        id * 1_000_000
    )
}

/// A comment that is on what `marks` names. `at` counts from there, not from the slide.
fn comment(
    id: &str,
    author: &str,
    day: u32,
    status: &str,
    marks: &str,
    text: &str,
    more: &str,
) -> String {
    format!(
        r#"<p188:cm id="{id}" authorId="{author}" created="2026-01-{day:02}T09:00:00.000"{status}>{marks}<p188:pos x="1000100" y="100"/>{more}<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p188:txBody></p188:cm>"#
    )
}

fn on(list: &str, marks: &str) -> String {
    format!(
        r#"<ac:{list} xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command"><pc:docMk xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"/><pc:sldMk xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command" cId="7" sldId="256"/>{marks}</ac:{list}>"#
    )
}

const ANN: &str = "{AAAAAAAA-0000-4000-8000-000000000001}";
const BEN: &str = "{BBBBBBBB-0000-4000-8000-000000000002}";

fn deck() -> Vec<u8> {
    let names = format!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{RELS}""#
    );
    let tree = |shapes: &str| {
        format!(
            r#"<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld>"#
        )
    };
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="2000000"/><a:ext cx="9000000" cy="900000"/><a:chOff x="0" y="0"/><a:chExt cx="9000000" cy="900000"/></a:xfrm></p:grpSpPr>{}{}</p:grpSp>"#,
        shape(6, "Left", &["Left"]),
        shape(7, "Right", &["Right"]),
    );
    let first = [
        shape(2, "Sales", &["Sales rose by 4 percent.", "In all regions."]),
        shape(3, "Costs", &["Costs stayed flat."]),
        group,
    ]
    .concat();
    let slide = |shapes: &str| format!("<p:sld {names}>{}</p:sld>", tree(shapes)).into_bytes();
    let reply = format!(
        r#"<p188:replyLst><p188:reply id="{{00000000-0000-4000-8000-0000000000A1}}" authorId="{BEN}" created="2026-01-03T10:00:00.000"><p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>It is 5.</a:t></a:r></a:p></p188:txBody></p188:reply></p188:replyLst>"#
    );
    let sp = |id: u32| {
        format!(r#"<ac:spMk id="{id}" creationId="{{00000000-0000-0000-0000-000000000000}}"/>"#)
    };
    let words = r#"<ac:txMk cp="14" len="9"><ac:context len="41" hash="1"/></ac:txMk>"#;
    let slide_only = r#"<pc:sldMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="7" sldId="256"/></pc:sldMkLst>"#;
    let list = |comments: String| {
        format!(
            r#"<p188:cmLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{RELS}" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main">{comments}</p188:cmLst>"#
        )
        .into_bytes()
    };
    let id = |n: u32| format!("{{00000000-0000-4000-8000-{n:012}}}");
    let of_first = [
        comment(
            &id(1),
            ANN,
            2,
            "",
            &on("deMkLst", &sp(3)),
            "Really flat?",
            "",
        ),
        comment(
            &id(2),
            ANN,
            1,
            "",
            &on("txMkLst", &(sp(2) + words)),
            "Check this number.",
            &reply,
        ),
        comment(
            &id(3),
            BEN,
            4,
            r#" status="resolved""#,
            slide_only,
            "Nice slide.",
            "",
        ),
        comment(
            &id(4),
            BEN,
            5,
            "",
            &on("deMkLst", &(r#"<ac:grpSpMk id="5"/>"#.to_owned() + &sp(7))),
            "Swap these.",
            "",
        ),
        comment(
            &id(5),
            BEN,
            6,
            "",
            &on("deMkLst", r#"<ac:grpSpMk id="5"/>"#),
            "Too wide.",
            "",
        ),
        comment(
            &id(6),
            BEN,
            7,
            "",
            &on("deMkLst", &sp(99)),
            "This one goes.",
            "",
        ),
    ]
    .concat();
    let of_second = comment(
        &id(1),
        ANN,
        1,
        "",
        &on("deMkLst", &sp(2)),
        "Same ID, other slide.",
        "",
    );
    let kind = |part: &str, kind: &str| {
        format!(r#"<Override PartName="/ppt/{part}.xml" ContentType="application/{kind}+xml"/>"#)
    };
    let deck = "vnd.openxmlformats-officedocument.presentationml";
    let types = [
        kind("presentation", &format!("{deck}.presentation.main")),
        kind("slides/slide1", &format!("{deck}.slide")),
        kind("slides/slide2", &format!("{deck}.slide")),
        kind("slideLayouts/slideLayout1", &format!("{deck}.slideLayout")),
        kind("authors", "vnd.ms-powerpoint.authors"),
        kind("comments/modernComment_100_0", "vnd.ms-powerpoint.comments"),
        kind("comments/modernComment_101_0", "vnd.ms-powerpoint.comments"),
    ]
    .concat();
    let comments = format!("{MODERN}/comments");
    let of_slide = |target: &str| {
        rels(&[
            ("r1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
            ("r2", &comments, target),
        ])
        .into_bytes()
    };
    let parts: Vec<(&str, Vec<u8>)> = vec![
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{types}</Types>"#).into_bytes()),
        ("_rels/.rels", rels(&[("r1", "officeDocument", "ppt/presentation.xml")]).into_bytes()),
        ("ppt/presentation.xml", format!(r#"<p:presentation {names}><p:sldIdLst><p:sldId id="256" r:id="r1"/><p:sldId id="257" r:id="r2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>"#).into_bytes()),
        ("ppt/_rels/presentation.xml.rels", rels(&[("r1", "slide", "slides/slide1.xml"), ("r2", "slide", "slides/slide2.xml"), ("r3", &format!("{MODERN}/authors"), "authors.xml")]).into_bytes()),
        ("ppt/slides/slide1.xml", slide(&first)),
        ("ppt/slides/slide2.xml", slide(&shape(2, "Outlook", &["Next year"]))),
        ("ppt/slides/_rels/slide1.xml.rels", of_slide("../comments/modernComment_100_0.xml")),
        ("ppt/slides/_rels/slide2.xml.rels", of_slide("../comments/modernComment_101_0.xml")),
        ("ppt/slideLayouts/slideLayout1.xml", format!("<p:sldLayout {names}>{}</p:sldLayout>", tree("")).into_bytes()),
        ("ppt/authors.xml", format!(r#"<p188:authorLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"><p188:author id="{ANN}" name="Ann Lee" initials="AL" userId="ann" providerId="None"/><p188:author id="{BEN}" name="Ben Ode" initials="BO" userId="ben" providerId="None"/></p188:authorLst>"#).into_bytes()),
        ("ppt/comments/modernComment_100_0.xml", list(of_first)),
        ("ppt/comments/modernComment_101_0.xml", list(of_second)),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, bytes)| (name.to_owned(), bytes))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

type Thread = CommentThread<CommentPlace>;

fn all(deck: &PptxAgentPresentation) -> Vec<Thread> {
    let list = deck.comments(&CommentOptions::default()).unwrap();
    assert_eq!((list.total, list.next_offset), (list.threads.len(), None));
    list.threads
}

fn on_shape(thread: &Thread) -> Option<&str> {
    match thread.place.anchor.as_ref()? {
        Anchor::Shape(shape) => Some(&shape.shape_id),
        other => panic!("{other:?}"),
    }
}

fn quotes(threads: &[Thread]) -> Vec<(&str, &str)> {
    threads
        .iter()
        .map(|thread| (thread.text.as_str(), thread.place.quote.as_str()))
        .collect()
}

const EXPECTED: [(&str, &str); 7] = [
    (
        "Check this number.",
        "Sales rose by 4 percent.\nIn all regions.",
    ),
    ("Really flat?", "Costs stayed flat."),
    ("Nice slide.", ""),
    ("Swap these.", "Right"),
    ("Too wide.", "Left\nRight"),
    ("This one goes.", ""),
    ("Same ID, other slide.", "Next year"),
];

#[test]
fn a_comment_is_read_with_the_shape_the_file_names() {
    let bytes = deck();
    for deck in [
        open_pptx(&bytes).unwrap(),
        attach_pptx(Presentation::open(&bytes).unwrap()),
    ] {
        let threads = all(&deck);
        assert_eq!(quotes(&threads), EXPECTED);
        for thread in &threads {
            assert_eq!(on_shape(thread).is_some(), !thread.place.quote.is_empty());
        }
        let first = &threads[0];
        assert_eq!(
            (first.place.slide, first.place.slide_id.as_str()),
            (1, "slide:0:256")
        );
        assert_eq!((first.author.as_str(), first.resolved), ("Ann Lee", false));
        assert_eq!(first.date.as_deref(), Some("2026-01-01T09:00:00.000"));
        let replies: Vec<_> = first
            .replies
            .iter()
            .map(|r| (r.author.as_str(), r.text.as_str()))
            .collect();
        assert_eq!(replies, [("Ben Ode", "It is 5.")]);
        assert!(threads[2].resolved);
        assert_eq!(threads[6].place.slide, 2);
        // The anchor is one the other methods take.
        let from = ReadFrom {
            from: threads[1].place.anchor.clone(),
            max_chars: Some(1),
            ..Default::default()
        };
        assert_eq!(
            deck.read_from(&from).unwrap().text.trim_end(),
            "Costs stayed flat."
        );
    }
}

#[test]
fn threads_are_chosen_and_paged() {
    let deck = open_pptx(&deck()).unwrap();
    let ask = |options: serde_json::Value| {
        let options: CommentOptions = serde_json::from_value(options).unwrap();
        deck.comments(&options)
    };
    let texts = |options| -> (Vec<String>, usize, Option<usize>) {
        let list = ask(options).unwrap();
        (
            list.threads.into_iter().map(|thread| thread.text).collect(),
            list.total,
            list.next_offset,
        )
    };
    assert_eq!(texts(json!({ "resolved": true })).0, ["Nice slide."]);
    assert_eq!(texts(json!({ "resolved": false })).1, 6);
    assert_eq!(texts(json!({ "author": "Ann Lee" })).1, 3);
    let page = texts(json!({ "author": "Ann Lee", "offset": 1, "limit": 1 }));
    assert_eq!(page, (vec!["Really flat?".to_owned()], 3, Some(2)));
    assert_eq!(texts(json!({ "offset": 7 })), (vec![], 7, None));
    for refused in [
        json!({ "offset": 8 }),
        json!({ "limit": 0 }),
        json!({ "limit": 101 }),
    ] {
        assert_eq!(ask(refused).unwrap_err().code, "INVALID_ARGUMENT");
    }
}

#[test]
fn a_comment_stays_on_its_shape_through_edits() {
    let mut deck = open_pptx(&deck()).unwrap();
    let before = all(&deck);
    let costs = ShapeTarget {
        slide_id: "slide:0:256".into(),
        shape_id: on_shape(&before[1]).unwrap().to_owned(),
    };
    let context = EditCtx::default();
    let engine = deck.presentation_mut();
    engine
        .remove_shape(&context, &costs.slide_id, &costs.shape_id)
        .unwrap();
    let new = engine.add_comment(
        &context,
        "slide:1:257",
        "Cleo",
        "C",
        "New.",
        "2026-02-01T09:00:00Z",
        2_000_000,
        0,
    );
    let new = new.unwrap().comment_id;
    let after = all(&deck);
    let mut expected = EXPECTED.to_vec();
    expected[1].1 = "";
    expected.push(("New.", ""));
    assert_eq!(quotes(&after), expected);
    assert_eq!(
        (after[7].id.as_str(), on_shape(&after[7])),
        (new.as_str(), None)
    );

    let saved = deck.presentation().save().unwrap();
    assert_eq!(quotes(&all(&open_pptx(&saved).unwrap())), expected);
}

#[test]
fn the_comments_of_a_copied_slide_are_on_the_copied_shapes() {
    let mut deck = open_pptx(&deck()).unwrap();
    let before = all(&deck);
    let context = EditCtx::default();
    let copy = deck
        .presentation_mut()
        .duplicate_slide(&context, "slide:0:256", 1)
        .unwrap()
        .slide_id;
    let threads = all(&deck);
    let copied: Vec<_> = threads
        .iter()
        .filter(|thread| thread.place.slide_id == copy)
        .cloned()
        .collect();
    assert_eq!(quotes(&copied), quotes(&before)[..6]);
    for (copied, own) in copied.iter().zip(&before) {
        assert_eq!(copied.replies.len(), own.replies.len());
        assert_eq!(on_shape(copied).is_some(), on_shape(own).is_some());
        if let Some(Anchor::Shape(shape)) = &copied.place.anchor {
            assert_eq!(shape.slide_id, copy);
            assert_ne!(Some(shape.shape_id.as_str()), on_shape(own));
        }
    }
    let saved = open_pptx(&deck.export(None).unwrap()).unwrap();
    assert_eq!(quotes(&all(&saved)), quotes(&threads));
}

#[test]
fn a_session_without_its_file_still_lists_its_comments() {
    let deck = Presentation::open(&deck()).unwrap();
    let update = deck.encode_state_as_update_v1();
    let deck = attach_pptx(Presentation::open_from_update(&update, 7, None).unwrap());
    let threads = all(&deck);
    let texts: Vec<_> = threads.iter().map(|thread| thread.text.as_str()).collect();
    assert_eq!(texts, EXPECTED.map(|(text, _)| text));
    assert!(threads.iter().all(|thread| thread.place.anchor.is_none()));
    assert_eq!(threads[0].replies.len(), 1);
}

#[test]
fn a_damaged_comment_part_costs_no_more_than_it_does_the_engine() {
    let bytes = deck();
    let part = "ppt/comments/modernComment_100_0.xml";
    let parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let own = &parts.iter().find(|(name, _)| name == part).unwrap().1;
    let xml = std::str::from_utf8(own).unwrap();
    let wide = |text: &str| -> Vec<u8> {
        let units = text.encode_utf16().flat_map(u16::to_le_bytes);
        [0xff, 0xfe].into_iter().chain(units).collect()
    };
    let cases = [
        (
            "undeclared prefix",
            xml.replacen("<p188:pos ", "<odd:mark/><p188:pos ", 1)
                .into_bytes(),
        ),
        (
            "undeclared attribute",
            xml.replacen("<p188:cm ", r#"<p188:cm odd:mark="1" "#, 1)
                .into_bytes(),
        ),
        (
            "a < in an attribute",
            xml.replacen("<p188:cm ", r#"<p188:cm title="5 < 6" "#, 1)
                .into_bytes(),
        ),
        (
            "UTF-16",
            wide(&format!(r#"<?xml version="1.0" encoding="UTF-16"?>{xml}"#)),
        ),
        ("byte mark", [&[0xef, 0xbb, 0xbf], own.as_slice()].concat()),
        ("cut in half", own[..own.len() / 2].to_vec()),
        (
            "deep",
            xml.replacen(
                "<p188:pos ",
                &format!(
                    "{}{}<p188:pos ",
                    "<a:x>".repeat(3_000),
                    "</a:x>".repeat(3_000)
                ),
                1,
            )
            .into_bytes(),
        ),
        ("empty", Vec::new()),
    ];
    for (case, damaged) in cases {
        let parts: Vec<_> = (parts.iter().cloned())
            .map(|(name, held)| {
                if name == part {
                    (name, damaged.clone())
                } else {
                    (name, held)
                }
            })
            .collect();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let (engine, agent) = (Presentation::open(&bytes), open_pptx(&bytes));
        let engine = match (engine, &agent) {
            (Ok(engine), Ok(_)) => engine,
            (Err(engine), Err(agent)) => {
                assert_eq!(agent, &DocumentToolError::from(engine), "{case}");
                continue;
            }
            (engine, agent) => panic!("{case}: {:?} {:?}", engine.err(), agent.as_ref().err()),
        };
        let agent = agent.unwrap();
        let listed = all(&agent);
        let first = engine
            .comments()
            .unwrap()
            .iter()
            .filter(|one| one.parent_id.is_none())
            .count();
        let on_shapes = listed
            .iter()
            .filter(|thread| thread.place.anchor.is_some())
            .count();
        assert_eq!(listed.len(), first, "{case}");
        // The part of the other slide is whole.
        assert!(on_shapes >= 1, "{case}");
        assert_eq!(all(&attach_pptx(engine)).len(), first, "{case}");
    }
}

#[test]
fn a_deck_with_legacy_comments_names_no_shape() {
    let mut deck = Presentation::open(&deck_without_comments()).unwrap();
    let context = EditCtx::default();
    deck.add_comment(
        &context,
        "slide:0:256",
        "Ann Lee",
        "AL",
        "Old kind.",
        "2026-01-01T09:00:00Z",
        2_000_100,
        100,
    )
    .unwrap();
    deck = Presentation::open(&deck.save().unwrap()).unwrap();
    let threads = all(&attach_pptx(deck));
    assert_eq!(quotes(&threads), [("Old kind.", "")]);
    assert_eq!((threads[0].place.slide, on_shape(&threads[0])), (1, None));
}

fn deck_without_comments() -> Vec<u8> {
    let parts = ooxml_opc::unzip_parts(&deck()).unwrap().into_iter();
    let parts = parts.filter(|(name, _)| !name.contains("omment") && name != "ppt/authors.xml");
    let parts = parts.map(|(name, bytes)| {
        let text = String::from_utf8(bytes).unwrap();
        let kept = text.split_inclusive("/>").filter(|tag| {
            !(tag.contains("<Relationship ") || tag.contains("<Override "))
                || !(tag.contains("omment") || tag.contains("authors"))
        });
        let text = if name.ends_with(".rels") || name.contains("Types") {
            kept.collect()
        } else {
            text
        };
        (name, text.into_bytes())
    });
    ooxml_opc::rezip_parts(&parts.collect::<Vec<_>>()).unwrap()
}

fn cleo() -> CommentBy {
    CommentBy {
        author: "Cleo".into(),
        date: "2026-02-01T10:00:00+01:00".into(),
    }
}

#[test]
fn a_reply_joins_its_thread_and_a_thread_is_resolved_and_opened() {
    let mut deck = open_pptx(&deck()).unwrap();
    let before = all(&deck);
    let first = &before[0];
    let reply = deck
        .reply_comment(&first.replies[0].id, "Changed to 5.", &cleo())
        .unwrap();
    deck.resolve_comment(&first.id, true, &cleo()).unwrap();
    deck.resolve_comment(&before[2].id, false, &cleo()).unwrap();
    let after = all(&deck);
    assert_eq!(quotes(&after), quotes(&before));
    let last = after[0].replies.last().unwrap();
    assert_eq!(
        (last.id.as_str(), last.author.as_str(), last.text.as_str()),
        (reply.as_str(), "Cleo", "Changed to 5.")
    );
    assert!(after[0].resolved && !after[2].resolved);
    let saved = all(&open_pptx(&deck.export(None).unwrap()).unwrap());
    assert_eq!(quotes(&saved), quotes(&after));
    let told = |threads: &[Thread]| -> Vec<(bool, Vec<(String, String)>)> {
        let replies = |thread: &Thread| {
            thread
                .replies
                .iter()
                .map(|one| (one.author.clone(), one.text.clone()))
                .collect()
        };
        threads
            .iter()
            .map(|thread| (thread.resolved, replies(thread)))
            .collect()
    };
    assert_eq!(told(&saved), told(&after));
    assert_eq!(on_shape(&saved[0]), on_shape(&after[0]));
    assert_eq!(
        deck.reply_comment("comment:9", "a", &cleo())
            .unwrap_err()
            .code,
        "UNKNOWN_REF"
    );
    assert_eq!(
        deck.reply_comment(&first.id, " ", &cleo())
            .unwrap_err()
            .code,
        "INVALID_ARGUMENT"
    );
}

/// A deck with one comment of the kind before threads.
fn legacy() -> Vec<u8> {
    let deck = Presentation::open(&deck_without_comments()).unwrap();
    let context = EditCtx::default();
    deck.add_comment(
        &context,
        "slide:0:256",
        "Ann Lee",
        "AL",
        "Old kind.",
        "2026-01-01T09:00:00Z",
        0,
        0,
    )
    .unwrap();
    deck.save().unwrap()
}

#[test]
fn a_long_list_of_comments_goes_on_in_parts() {
    let deck = open_pptx(&legacy()).unwrap();
    let context = EditCtx::default();
    for number in 1..100 {
        let text = format!("{number} {}", "x".repeat(200));
        let (author, date) = ("Ann Lee", "2026-01-01T09:00:00Z");
        deck.presentation()
            .add_comment(&context, "slide:0:256", author, "AL", &text, date, 0, 0)
            .unwrap();
    }
    let (mut ids, mut pages, mut offset) = (BTreeSet::new(), 0, Some(0));
    while let Some(at) = offset {
        let options = json!({ "story": "comments", "offset": at, "limit": 100 });
        let page = deck
            .list(&serde_json::from_value(options).unwrap())
            .unwrap();
        let List::Comments(page) = page else {
            panic!("not the comments")
        };
        assert_eq!(page.total, 100);
        assert_eq!(
            serde_json::to_string(&page.items[0].position).unwrap(),
            r#"{"x":0,"y":0}"#
        );
        assert!(page.items.iter().all(|one| one.status.is_none()));
        assert!(serde_json::to_string(&page.items).unwrap().len() < 24_200);
        ids.extend(page.items.into_iter().map(|one| one.id));
        (pages, offset) = (pages + 1, page.next_offset);
    }
    assert_eq!((ids.len(), pages > 1), (100, true));
}

#[test]
fn every_reply_is_kept_when_the_deck_is_saved_and_opened_in_between() {
    for bytes in [deck(), legacy()] {
        let replies = |bytes: &[u8]| -> Vec<String> {
            let threads = all(&open_pptx(bytes).unwrap());
            (threads[0].replies.iter())
                .map(|one| one.text.clone())
                .collect()
        };
        let (mut bytes, mut told) = (bytes.clone(), replies(&bytes));
        for text in ["One.", "Two.", "Three."] {
            let mut deck = open_pptx(&bytes).unwrap();
            let first = all(&deck)[0].id.clone();
            deck.reply_comment(&first, text, &cleo()).unwrap();
            bytes = deck.export(None).unwrap();
            told.push(text.to_owned());
            assert_eq!(replies(&bytes), told);
        }
    }
}

/// The name and initials of each author in the file.
fn authors(bytes: &[u8]) -> Vec<(String, String)> {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let is_list = |name: &str| name == "ppt/authors.xml" || name == "ppt/commentAuthors.xml";
    let list = parts.iter().find(|(name, _)| is_list(name)).unwrap();
    let xml = String::from_utf8(list.1.clone()).unwrap();
    let value = |element: &str, name: &str| {
        let (_, rest) = element.split_once(&format!(" {name}=\"")).unwrap();
        rest.split('"').next().unwrap().to_owned()
    };
    let authors = xml.split('<').filter(|element| element.contains(" name="));
    authors
        .map(|author| (value(author, "name"), value(author, "initials")))
        .collect()
}

/// The ID of the author of the comment or reply with `text`.
fn author_of(bytes: &[u8], text: &str) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let held = |bytes: &[u8]| String::from_utf8_lossy(bytes).contains(text);
    let part = parts
        .iter()
        .find(|(name, bytes)| name.contains("omment") && held(bytes));
    let xml = String::from_utf8(part.unwrap().1.clone()).unwrap();
    let (before, _) = xml.split_once(text).unwrap();
    let (_, id) = before.rsplit_once("authorId=\"").unwrap();
    id.split('"').next().unwrap().to_owned()
}

#[test]
fn an_author_of_the_deck_is_not_listed_twice() {
    let (mary, ben) = (("Mary Smith", "mas", false), ("Ben Ode", "BO", false));
    let other = ("Mary Smith", "", false);
    for (people, thread, id) in [
        ([mary, ben], Some("Check this number."), ANN),
        ([mary, ben], Some("Nice slide."), ANN),
        ([mary, ben], None, ANN),
        ([mary, other], Some("Really flat?"), ANN),
        ([mary, other], Some("Nice slide."), BEN),
        ([mary, other], None, ANN),
    ] {
        let bytes = deck_by(people);
        let saved = by_mary(&bytes, thread, "My answer.");
        assert_eq!(authors(&saved), authors(&bytes), "{people:?} {thread:?}");
        let by = author_of(&saved, r#"created="2026-02-01T09:00"#);
        assert_eq!(by, id, "{people:?} {thread:?}");
    }
    let saved = by_mary(&deck(), Some("Nice slide."), "My answer.");
    assert_eq!(
        authors(&saved).pop().unwrap(),
        ("Mary Smith".into(), "MS".into())
    );

    let old = Presentation::open(&deck_without_comments()).unwrap();
    let (slide, date) = ("slide:0:256", "2026-01-01T09:00:00Z");
    old.add_comment(
        &EditCtx::default(),
        slide,
        "Mary Smith",
        "mas",
        "Old kind.",
        date,
        0,
        0,
    )
    .unwrap();
    let saved = by_mary(&old.save().unwrap(), Some("Old kind."), "My answer.");
    assert_eq!(
        authors(&saved),
        [("Mary Smith".to_owned(), "mas".to_owned())]
    );
}

/// `deck` with other names, initials and accounts for the authors of its comments.
fn deck_by(people: [(&str, &str, bool); 2]) -> Vec<u8> {
    let parts = ooxml_opc::unzip_parts(&deck()).unwrap().into_iter();
    let parts = parts.map(|(name, bytes)| {
        if name != "ppt/authors.xml" {
            return (name, bytes);
        }
        let mut xml = String::from_utf8(bytes).unwrap();
        for (old, new) in [("Ann Lee", "AL", "ann"), ("Ben Ode", "BO", "ben")]
            .into_iter()
            .zip(people)
        {
            let (name, initials, user) = old;
            let old =
                format!(r#"name="{name}" initials="{initials}" userId="{user}" providerId="None""#);
            assert_eq!(xml.matches(&old).count(), 1);
            let (name, initials, account) = new;
            let provider = if account { "AD" } else { "None" };
            let new = format!(
                r#"name="{name}" initials="{initials}" userId="{user}" providerId="{provider}""#
            );
            xml = xml.replace(&old, &new);
        }
        (name, xml.into_bytes())
    });
    ooxml_opc::rezip_parts(&parts.collect::<Vec<_>>()).unwrap()
}

/// The deck after an answer of Mary Smith in `thread`, or a change of hers that is accepted.
fn by_mary(bytes: &[u8], thread: Option<&str>, text: &str) -> Vec<u8> {
    let mut deck = open_pptx(bytes).unwrap();
    let Some(thread) = thread else {
        let edit = json!({ "type": "replaceText", "storyId": "story:slide:0:256:shape:0:0", "start": 0, "end": 1, "text": "X" });
        let request = json!({ "author": "Mary Smith", "edits": [edit] });
        let id = deck
            .propose(serde_json::from_value(request).unwrap())
            .unwrap()
            .id;
        deck.accept_attributed(&id, "2026-02-01T09:00:00Z").unwrap();
        return deck.export(None).unwrap();
    };
    let threads = all(&deck);
    let thread = threads.iter().find(|one| one.text == thread).unwrap();
    let mary = CommentBy {
        author: "Mary Smith".into(),
        ..cleo()
    };
    deck.reply_comment(&thread.id, text, &mary).unwrap();
    deck.export(None).unwrap()
}

#[test]
fn a_comment_never_stands_under_an_account_by_its_name_alone() {
    let mary = |initials, account| ("Mary Smith", initials, account);
    let ben = ("Ben Ode", "BO", false);
    let cases = [
        ([mary("MS", true), ben], "MS2"),
        ([mary("mas", true), ben], "MS"),
        ([mary("mas", true), mary("MS", true)], "MS2"),
        ([mary("", true), mary("", true)], "MS"),
        ([mary("MS", true), mary("MS", false)], "MS2"),
        ([mary("MS", true), mary("mas", false)], "mas"),
    ];
    for (people, initials) in cases {
        let bytes = deck_by(people);
        for thread in [Some("Really flat?"), Some("Nice slide."), None] {
            let saved = by_mary(&bytes, thread, "My answer.");
            let id = author_of(&saved, r#"created="2026-02-01T09:00"#);
            let listed = authors(&saved);
            let case = format!("{people:?} {thread:?} {listed:?}");
            if initials == "mas" {
                assert!(id == BEN && listed.len() == 2, "{case}");
            } else {
                assert!(id != ANN && id != BEN && listed.len() == 3, "{case}");
                assert_eq!(listed[2], ("Mary Smith".into(), initials.into()), "{case}");
            }
            let again = by_mary(&saved, Some("Swap these."), "And again.");
            assert_eq!(author_of(&again, "And again."), id, "{case}");
            assert_eq!(authors(&again), listed, "{case}");
        }
    }
}

/// Older decks have the account of an author in an extension.
#[test]
fn nor_under_one_of_an_older_deck() {
    let old = Presentation::open(&deck_without_comments()).unwrap();
    let (slide, date) = ("slide:0:256", "2026-01-01T09:00:00Z");
    old.add_comment(
        &EditCtx::default(),
        slide,
        "Mary Smith",
        "mas",
        "Old kind.",
        date,
        0,
        0,
    )
    .unwrap();
    let bytes = old.save().unwrap();
    for (provider, own) in [("AD", true), ("Windows Live", true), ("None", false)] {
        let list = format!(
            r#"<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cmAuthor id="0" name="Mary Smith" initials="mas" lastIdx="1" clrIdx="0"><p:extLst><p:ext uri="{{19B8F6BF-5375-455C-9EA6-DF929625EA0E}}"><p15:presenceInfo xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" userId="S::mary@example.com::1" providerId="{provider}"/></p:ext></p:extLst></p:cmAuthor></p:cmAuthorLst>"#
        );
        let parts = ooxml_opc::unzip_parts(&bytes).unwrap().into_iter();
        let parts = parts.map(|(name, held)| match &*name {
            "ppt/commentAuthors.xml" => (name, list.clone().into_bytes()),
            _ => (name, held),
        });
        let bytes = ooxml_opc::rezip_parts(&parts.collect::<Vec<_>>()).unwrap();
        assert!(authors(&bytes) == [("Mary Smith".into(), "mas".into())]);
        for thread in [Some("Old kind."), None] {
            let saved = by_mary(&bytes, thread, "My answer.");
            let id = author_of(&saved, r#"dt="2026-02-01T09:00"#);
            assert_eq!(id != "0", own, "{provider} {thread:?}");
            assert_eq!(
                authors(&saved).len(),
                1 + usize::from(own),
                "{provider} {thread:?}"
            );
            let again = by_mary(&saved, Some("Old kind."), "And again.");
            assert_eq!(author_of(&again, "And again."), id, "{provider} {thread:?}");
        }
    }
}

fn new_comment(author: &str, initials: Option<&str>) -> NewComment {
    let request = json!({
        "slide": "slide:1:257", "author": author, "initials": initials, "text": "Brand new.",
        "date": "2026-02-01T10:00:00+01:00", "position": { "x": 10.5, "y": 20 }
    });
    serde_json::from_value(request).unwrap()
}

#[test]
fn a_new_comment_starts_a_thread_on_its_slide() {
    for bytes in [deck(), deck_without_comments(), legacy()] {
        let before = all(&open_pptx(&bytes).unwrap());
        let mut deck = open_pptx(&bytes).unwrap();
        let id = deck.add_comment(&new_comment("Cleo", None)).unwrap();
        let reply = deck.reply_comment(&id, "And an answer.", &cleo()).unwrap();
        assert_ne!(id, reply);
        let places = [&deck, &open_pptx(&deck.export(None).unwrap()).unwrap()].map(|deck| {
            let threads = all(deck);
            assert_eq!(threads.len(), before.len() + 1);
            for old in &before {
                let words = (&old.text, &old.place.quote, old.replies.len());
                let kept = |one: &Thread| (&one.text, &one.place.quote, one.replies.len()) == words;
                assert!(threads.iter().any(kept), "{words:?}");
            }
            let new = threads.iter().find(|one| one.text == "Brand new.").unwrap();
            assert_eq!((new.place.slide, on_shape(new)), (2, None));
            assert_eq!((new.author.as_str(), new.resolved), ("Cleo", false));
            assert_eq!(new.replies[0].text, "And an answer.");
            let options = json!({ "story": "comments", "limit": 100 });
            let listed = deck
                .list(&serde_json::from_value(options).unwrap())
                .unwrap();
            let listed = json!(listed)["items"].as_array().unwrap().clone();
            let listed = listed.into_iter().find(|one| one["id"] == new.id.as_str());
            let listed = listed.unwrap();
            assert_eq!(listed["initials"], "C");
            (listed["position"].clone(), listed["date"].clone())
        });
        assert_eq!(places[0], places[1]);
        assert_eq!(places[0].0, json!({ "x": 10.5, "y": 20 }));
    }
}

#[test]
fn a_new_comment_has_the_initials_asked_for_but_never_an_account() {
    let ben = ("Ben Ode", "BO", false);
    for (people, asked, own, initials) in [
        ([("Ann Lee", "AL", false), ben], Some("mas"), true, "mas"),
        ([("Mary Smith", "mas", false), ben], None, false, "mas"),
        ([("Mary Smith", "MS", true), ben], Some("MS"), true, "MS2"),
        ([("Mary Smith", "MS", true), ben], None, true, "MS2"),
    ] {
        let bytes = deck_by(people);
        let mut deck = open_pptx(&bytes).unwrap();
        deck.add_comment(&new_comment("Mary Smith", asked)).unwrap();
        let saved = deck.export(None).unwrap();
        let (id, listed) = (author_of(&saved, "Brand new."), authors(&saved));
        assert_eq!(id != ANN, own, "{people:?} {asked:?}");
        assert_eq!(listed.len(), 2 + usize::from(own), "{people:?} {asked:?}");
        let mary = ("Mary Smith".to_owned(), initials.to_owned());
        assert!(listed.contains(&mary), "{people:?} {asked:?} {listed:?}");
    }
}

#[test]
fn a_new_comment_takes_what_the_npm_package_takes() {
    let mut deck = open_pptx(&deck()).unwrap();
    let mut request = new_comment(&"A".repeat(200), Some(&"B".repeat(32)));
    request.position = serde_json::from_value(json!({ "x": -0.005, "y": 0.005 })).unwrap();
    deck.add_comment(&request).unwrap();
    let saved = open_pptx(&deck.export(None).unwrap()).unwrap();
    for deck in [&deck, &saved] {
        let options = json!({ "story": "comments", "limit": 100 });
        let listed = json!(
            deck.list(&serde_json::from_value(options).unwrap())
                .unwrap()
        );
        let items = listed["items"].as_array().unwrap();
        let new = items
            .iter()
            .find(|one| one["text"] == "Brand new.")
            .unwrap();
        assert_eq!(new["position"]["x"], json!(-63.0 / 12_700.0));
        assert_eq!(new["position"]["y"], json!(64.0 / 12_700.0));
        assert_eq!(new["initials"], "B".repeat(32));
    }
}

#[test]
fn a_new_comment_that_no_deck_can_hold_changes_nothing() {
    let mut deck = open_pptx(&deck()).unwrap();
    let before = deck.export(None).unwrap();
    let good = new_comment("Cleo", None);
    for (change, code, pointer) in [
        (
            json!({ "slide": "slide:9:999" }),
            "UNKNOWN_SLIDE",
            Some("/slide"),
        ),
        (json!({ "slide": "2" }), "UNKNOWN_SLIDE", Some("/slide")),
        (
            json!({ "position": { "x": 0, "y": 100_001 } }),
            "INVALID_ARGUMENT",
            Some("/position"),
        ),
        (json!({ "text": " " }), "INVALID_ARGUMENT", None),
        (json!({ "author": "" }), "INVALID_ARGUMENT", None),
        (
            json!({ "author": "A".repeat(201) }),
            "INVALID_ARGUMENT",
            None,
        ),
        (
            json!({ "initials": "A".repeat(33) }),
            "INVALID_ARGUMENT",
            Some("/initials"),
        ),
        (json!({ "date": "yesterday" }), "INVALID_ARGUMENT", None),
    ] {
        let mut request = json!(good);
        let fields = change.as_object().unwrap().clone();
        request.as_object_mut().unwrap().extend(fields);
        let request = serde_json::from_value(request).unwrap();
        let error = deck.add_comment(&request).unwrap_err();
        assert_eq!(error.code, code, "{change}");
        let named = error
            .details
            .as_ref()
            .and_then(|held| held["pointer"].as_str());
        assert_eq!(named, pointer, "{change}");
    }
    assert_eq!(deck.export(None).unwrap(), before);
}

#[test]
fn a_legacy_comment_takes_a_reply_and_is_not_resolved() {
    let mut deck = open_pptx(&legacy()).unwrap();
    let id = all(&deck)[0].id.clone();
    assert_eq!(
        deck.resolve_comment(&id, true, &cleo()).unwrap_err().code,
        "UNSUPPORTED"
    );
    deck.reply_comment(&id, "Yes.", &cleo()).unwrap();
    let saved = all(&open_pptx(&deck.export(None).unwrap()).unwrap());
    assert_eq!(
        (saved.len(), saved[0].replies[0].text.as_str()),
        (1, "Yes.")
    );
}
