use crate::owner_lookup_tests::SplitMix;
use crate::story::LINE_BY_LINE;
use crate::{DeckSession, EditCtx, ShapeSnapshot, StorySnapshot, TextStyle};

const CLIENT: u64 = 7811;

fn deck() -> Vec<u8> {
    let body = |paragraphs: &str| format!("<a:bodyPr/><a:lstStyle/>{paragraphs}");
    let frame = r#"<a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="900000"/></a:xfrm>"#;
    let shape = |id: u32, properties: &str, paragraphs: &str| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Text {id}"/><p:cNvSpPr/><p:nvPr>{properties}</p:nvPr></p:nvSpPr><p:spPr>{frame}</p:spPr><p:txBody>{}</p:txBody></p:sp>"#,
            body(paragraphs)
        )
    };
    let styled = r#"<a:p><a:pPr marL="342900" indent="-342900" algn="ctr"><a:buChar char="&#8226;"/><a:defRPr strike="sngStrike"/></a:pPr><a:r><a:rPr lang="en-US" sz="2000"/><a:t>plain </a:t></a:r><a:r><a:rPr lang="en-US" b="1" kern="1200"/><a:t>bold</a:t></a:r><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId9"/></a:rPr><a:t>linked text</a:t></a:r><a:r><a:rPr lang="en-US" strike="sngStrike"/><a:t>struck</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:endParaRPr lang="en-US" sz="1200"/></a:p><a:p><a:r><a:rPr lang="ja-JP"><a:latin typeface="Arial"/><a:ea typeface="Meiryo"/></a:rPr><a:t>last 漢字</a:t></a:r></a:p>"#;
    let field = r#"<a:p><a:r><a:t>before</a:t></a:r></a:p><a:p><a:r><a:t>Page </a:t></a:r><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr/><a:t>1</a:t></a:fld></a:p>"#;
    let one =
        |text: &str| format!("<a:p><a:r><a:rPr lang=\"en-US\"/><a:t>{text}</a:t></a:r></a:p>");
    let cell = |text: &str| {
        format!(
            "<a:tc><a:txBody>{}</a:txBody><a:tcPr/></a:tc>",
            body(&one(text))
        )
    };
    let table = format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="400000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1000000"/><a:gridCol w="1000000"/></a:tblGrid><a:tr h="400000">{}{}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#,
        cell("A1"),
        cell("B1")
    );
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{}</p:grpSp>"#,
        shape(21, "", &one("grouped"))
    );
    let shapes = [
        shape(2, r#"<p:ph type="title"/>"#, &one("Title")),
        shape(3, "", styled),
        shape(4, "", field),
        table,
        group,
    ]
    .concat();
    let slide = format!(
        r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>"#
    );
    let relationships = |body: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>"#
        )
    };
    let office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            relationships(&format!(
                r#"<Relationship Id="rId1" Type="{office}/officeDocument" Target="ppt/presentation.xml"/>"#
            )),
        ),
        (
            "ppt/presentation.xml",
            r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>"#.to_owned(),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            relationships(&format!(
                r#"<Relationship Id="rId1" Type="{office}/slide" Target="slides/slide1.xml"/>"#
            )),
        ),
        ("ppt/slides/slide1.xml", slide),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            relationships(&format!(
                r#"<Relationship Id="rId9" Type="{office}/hyperlink" Target="https://example.com/" TargetMode="External"/>"#
            )),
        ),
    ]
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn stories(session: &DeckSession) -> Vec<StorySnapshot> {
    fn walk(shapes: &[ShapeSnapshot], stories: &mut Vec<StorySnapshot>) {
        for shape in shapes {
            stories.extend(shape.text_stories.iter().cloned());
            walk(&shape.children, stories);
        }
    }
    let mut found = Vec::new();
    for slide in session.snapshot().unwrap().slides {
        walk(&slide.shapes, &mut found);
    }
    found
}

fn styles() -> [TextStyle; 5] {
    let plain = TextStyle {
        font_family: Some("Arial".into()),
        font_size_pt: Some(18.0),
        ..TextStyle::default()
    };
    [
        TextStyle::default(),
        plain.clone(),
        TextStyle {
            strike: Some("noStrike".into()),
            bold: Some(true),
            ..plain.clone()
        },
        TextStyle {
            strike: Some("sngStrike".into()),
            color: Some("#FF0000".into()),
            ..plain.clone()
        },
        TextStyle {
            font_family: Some("Meiryo".into()),
            underline: Some("sng".into()),
            italic: Some(false),
            ..plain
        },
    ]
}

/// A random range of a story, never inside a character.
fn range(session: &DeckSession, random: &mut SplitMix, story: &str) -> std::ops::Range<u32> {
    let text = session.story(story).unwrap().plain_text();
    let ends = text.chars().scan(0, |at, character| {
        *at += character.len_utf16() as u32;
        Some(*at)
    });
    let places: Vec<_> = std::iter::once(0).chain(ends).collect();
    let (a, b) = (random.pick(&places).unwrap(), random.pick(&places).unwrap());
    if random.below(2) == 0 {
        a..a
    } else {
        a.min(b)..a.max(b)
    }
}

/// Up to three edits that leave joined, split and restyled paragraphs behind.
fn prepare(session: &DeckSession, random: &mut SplitMix, story: &str) {
    let context = EditCtx::local("test");
    for _ in 0..random.below(4) {
        let range = range(session, random, story);
        let (start, end) = (range.start, range.end);
        let _ = match random.below(4) {
            0 => session.insert_paragraph_break(&context, story, start),
            1 => session.delete_text_joining_paragraphs(&context, story, start, end),
            2 => {
                let style = &styles()[1];
                session.replace_input(&context, story, start..start, "a\n\nb", style, false)
            }
            _ => session.delete_text(&context, story, start, end),
        };
    }
}

#[test]
fn lines_inserted_together_are_the_same_as_one_by_one() {
    let context = EditCtx::local("test");
    let deck = deck();
    let pieces = ["", "", "x", "two words", "漢字", "a😀b", " "];
    let mut inserted = 0;
    // In these the first insertion stands beside a link; the next one over its lines showed the marks
    // it had left behind.
    let beside_a_link = [
        1007252, 1011608, 1015479, 2015409, 4011876, 6005204, 6017126,
    ];
    for seed in (0..120).chain(beside_a_link) {
        let run = |line_by_line: bool| {
            let mut random = SplitMix(seed);
            let session = DeckSession::open(&deck, CLIENT).unwrap();
            let story = if seed < 120 {
                random.pick(&stories(&session)).unwrap().id
            } else {
                stories(&session)[1].id.clone()
            };
            prepare(&session, &mut random, &story);
            // A later insertion over an earlier one depends on what the earlier one left behind.
            let insertions: Vec<_> = (0..3)
                .map(|_| {
                    let range = range(&session, &mut random, &story);
                    let most = random.pick(&[9, 9, 9, 40]).unwrap();
                    let lines: Vec<_> = (0..2 + random.below(most))
                        .map(|_| random.pick(&pieces).unwrap())
                        .collect();
                    let style = random.pick(&styles()).unwrap();
                    let (text, chosen) = (lines.join("\n"), random.below(3) == 0);
                    let before = session.save().unwrap();
                    session.add_undo_barrier();
                    LINE_BY_LINE.set(line_by_line);
                    let receipt =
                        session.replace_input(&context, &story, range, &text, &style, chosen);
                    LINE_BY_LINE.set(false);
                    session.add_undo_barrier();
                    if let Ok(receipt) = &receipt {
                        session
                            .insert_text(&context, &story, receipt.end, "typed", &style)
                            .unwrap();
                        let after = session.save().unwrap();
                        assert!(session.undo() && session.undo(), "seed {seed}");
                        assert_eq!(session.save().unwrap(), before, "seed {seed}: one undo");
                        assert!(session.redo() && session.redo(), "seed {seed}");
                        assert_eq!(session.save().unwrap(), after, "seed {seed}: redo");
                    }
                    let receipt = receipt.map_err(|error| error.to_string());
                    (
                        receipt,
                        session.snapshot().unwrap(),
                        session.save().unwrap(),
                    )
                })
                .collect();
            insertions
        };
        let (together, apart) = (run(false), run(true));
        for (step, (together, apart)) in together.iter().zip(&apart).enumerate() {
            assert!(
                together == apart,
                "seed {seed}, insertion {step}: {:?}",
                apart.0
            );
            inserted += usize::from(apart.0.is_ok());
        }
    }
    assert!(inserted > 300, "{inserted}");
}

#[test]
fn typing_inside_a_character_takes_all_of_it() {
    let context = EditCtx::local("test");
    for (range, text, expected) in [
        (2..2, "x", "ax\u{1F642}b"),
        (1..2, "x", "axb"),
        (2..3, "y\nz", "ay\nzb"),
        (2..2, "\n", "a\n\u{1F642}b"),
    ] {
        let session = DeckSession::open(&deck(), CLIENT).unwrap();
        let story = stories(&session)[0].id.clone();
        let type_in = |range, text: &str| {
            session.replace_input(&context, &story, range, text, &styles()[0], false)
        };
        type_in(0..5, "a\u{1F642}b").unwrap();
        let receipt = type_in(range.clone(), text).unwrap();
        assert_eq!(receipt.start, 1, "{range:?}");
        assert_eq!(receipt.end, 1 + text.len() as u32, "{range:?}");
        type_in(receipt.end..receipt.end, "!").unwrap();
        type_in(0..0, "(").unwrap();
        let typed = expected.replacen(text, &format!("{text}!"), 1);
        let shown = session.story(&story).unwrap().plain_text();
        assert_eq!(shown, format!("({typed}"), "{range:?}");
        session.save().unwrap();
    }
}

#[test]
fn a_replacement_inside_a_linked_character_is_the_one_in_front_of_it() {
    let context = EditCtx::local("test");
    let mut parts = ooxml_opc::unzip_parts(&deck()).unwrap();
    for (_, part) in &mut parts {
        let xml = String::from_utf8(part.clone()).unwrap();
        *part = xml.replace("linked text", "\u{1F642}").into_bytes();
    }
    let deck = ooxml_opc::rezip_parts(&parts).unwrap();
    // The linked emoji is on 10..12.
    let saved = |range: std::ops::Range<u32>, expected: &str| {
        let session = DeckSession::open(&deck, CLIENT).unwrap();
        let story = stories(&session)[1].id.clone();
        session
            .replace_text(&context, &story, range.start, range.end, "x", &styles()[0])
            .unwrap();
        let text = session.story(&story).unwrap().plain_text();
        assert!(text.starts_with(expected), "{range:?}: {text}");
        let parts = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
        let slide = parts
            .into_iter()
            .find(|(path, _)| path == "ppt/slides/slide1.xml");
        String::from_utf8(slide.unwrap().1).unwrap()
    };
    let in_front = saved(10..10, "plain boldx\u{1F642}struck");
    let linked = |slide: &str| slide.matches("<a:hlinkClick").count();
    assert_eq!(linked(&in_front), 1);
    assert_eq!(saved(11..11, "plain boldx\u{1F642}struck"), in_front);
    let whole = saved(10..12, "plain boldxstruck");
    assert_eq!(linked(&whole), 1);
    for half in [10..11, 11..12] {
        assert_eq!(saved(half, "plain boldxstruck"), whole);
    }
}

#[test]
fn a_long_insertion_grows_with_its_lines_only() {
    let context = EditCtx::local("test");
    let session = DeckSession::open(&deck(), CLIENT).unwrap();
    let story = stories(&session)[0].id.clone();
    let lines: Vec<_> = (0..10_000).map(|line| format!("line {line}")).collect();
    let before = session.save().unwrap();
    let receipt = session
        .replace_input(
            &context,
            &story,
            2..2,
            &lines.join("\n"),
            &styles()[2],
            false,
        )
        .unwrap();
    let after = session.story(&story).unwrap();
    assert_eq!(after.paragraphs.len(), 10_000);
    assert_eq!(after.length, receipt.end - 2 + "Title".len() as u32 + 1);
    let ids: std::collections::HashSet<_> = after.paragraphs.iter().map(|it| &it.id).collect();
    assert_eq!(ids.len(), 10_000);
    assert!(session.undo());
    assert_eq!(session.save().unwrap(), before);
}

#[test]
fn two_people_who_insert_lines_at_one_place_keep_both_whole() {
    let context = EditCtx::local("test");
    let deck = deck();
    for (first, second) in [(11, 12), (12, 11)] {
        let sessions = [first, second].map(|client| {
            let seed = DeckSession::open(&deck, 1).unwrap();
            DeckSession::open_from_update(&seed.encode_state_as_update_v1(), client).unwrap()
        });
        let story = stories(&sessions[0])[0].id.clone();
        for (session, name) in sessions.iter().zip(["a", "b"]) {
            let lines: Vec<_> = (0..40).map(|line| format!("{name}{line}")).collect();
            let text = lines.join("\n");
            session
                .replace_input(&context, &story, 2..2, &text, &styles()[1], false)
                .unwrap();
        }
        let updates = sessions
            .each_ref()
            .map(|session| session.encode_state_as_update_v1());
        sessions[0].apply_update_v1(&updates[1]).unwrap();
        sessions[1].apply_update_v1(&updates[0]).unwrap();
        let texts = sessions
            .each_ref()
            .map(|session| session.story(&story).unwrap().plain_text());
        assert_eq!(texts[0], texts[1]);
        for name in ["a", "b"] {
            let whole: Vec<_> = (0..40).map(|line| format!("{name}{line}")).collect();
            assert!(texts[0].contains(&whole.join("\n")), "{}", texts[0]);
        }
    }
}
