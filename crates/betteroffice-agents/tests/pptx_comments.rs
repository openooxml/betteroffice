use betteroffice_agents::pptx::{Anchor, CommentPlace};
use betteroffice_agents::{
    CommentOptions, CommentThread, DocumentToolError, PptxAgentPresentation, ReadFrom, attach_pptx,
    open_pptx,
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
