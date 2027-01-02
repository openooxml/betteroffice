use pptx_edit::{DeckSession, EditCtx, TextStyle, TextStylePatch};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

/// The demo deck with one box on slide 1 that holds `line`.
fn deck(line: &str) -> Vec<u8> {
    let slide = format!(
        r#"<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{line}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#
    );
    let mut parts = ooxml_opc::unzip_parts(DECK).unwrap();
    for (path, bytes) in &mut parts {
        if path == "ppt/slides/slide1.xml" {
            *bytes = slide.clone().into_bytes();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn run(properties: &str, text: &str) -> String {
    format!("<a:r><a:rPr {properties}/><a:t>{text}</a:t></a:r>")
}

const PLAIN: &str = r#"lang="en-US" sz="1800""#;

fn open(source: &[u8]) -> (DeckSession, String) {
    let session = DeckSession::open(source, 7).unwrap();
    let snapshot = session.snapshot().unwrap();
    let id = snapshot.slides[0].shapes[0].text_stories[0].id.clone();
    (session, id)
}

/// Every character of the box with its look.
fn looks(session: &DeckSession, id: &str) -> Vec<(char, TextStyle)> {
    let story = session.story(id).unwrap();
    let mut looks = Vec::new();
    for run in story.paragraphs.iter().flat_map(|line| &line.runs) {
        looks.extend(run.text.chars().map(|letter| (letter, run.style.clone())));
    }
    looks
}

fn saved_slide(session: &DeckSession) -> String {
    let parts = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let slide = parts
        .into_iter()
        .find(|(path, _)| path == "ppt/slides/slide1.xml");
    String::from_utf8(slide.unwrap().1).unwrap()
}

fn patch(json: serde_json::Value) -> TextStylePatch {
    serde_json::from_value(json).unwrap()
}

fn format(line: &str, (from, to): (u32, u32), patch: &TextStylePatch) -> (DeckSession, String) {
    let (session, id) = open(&deck(line));
    let context = EditCtx::local("test");
    session.format_text(&context, &id, from, to, patch).unwrap();
    (session, id)
}

/// Characters `from..to` get the size, and the deck is saved and opened again.
fn assert_size_saved(line: &str, range: (u32, u32), size: f64) {
    let size = patch(serde_json::json!({ "fontSizePt": size }));
    let (session, id) = format(line, range, &size);
    let (again, again_id) = open(&session.save().unwrap());
    let (set, saved) = (looks(&session, &id), looks(&again, &again_id));
    assert_eq!(saved, set, "{range:?}: {}", saved_slide(&session));
}

#[test]
fn a_size_given_to_a_line_break_is_saved() {
    for properties in [
        "",
        r#"<a:rPr lang="en-US"/>"#,
        r#"<a:rPr lang="en-US" sz="1800"/>"#,
        r#"<a:rPr sz="2400" b="1"><a:latin typeface="Arial"/></a:rPr>"#,
    ] {
        let (title, below) = (run(PLAIN, "Title"), run(PLAIN, "below"));
        let line = format!("{title}<a:br>{properties}</a:br>{below}");
        // Alone, with the line below, with the letter and the line in front, with both, and all.
        for range in [(5, 6), (5, 11), (4, 6), (0, 6), (4, 7), (0, 11)] {
            for size in [60.0, 12.0] {
                assert_size_saved(&line, range, size);
            }
        }
    }
}

#[test]
fn a_size_given_to_one_of_two_line_breaks_is_saved_on_that_one() {
    let line_break =
        |language: &str| format!(r#"<a:br><a:rPr lang="{language}" sz="1800"/></a:br>"#);
    let breaks = line_break("en-US") + &line_break("de-DE");
    for line in [
        format!("{}{breaks}{}", run(PLAIN, "A"), run(PLAIN, "B")),
        format!("{breaks}{}", run(PLAIN, "AB")),
        format!("{}{breaks}", run(PLAIN, "AB")),
    ] {
        for from in 0..4 {
            for to in from + 1..=4 {
                assert_size_saved(&line, (from, to), 60.0);
            }
        }
    }
}

/// A line break of the file that says more about itself than the document knows: a language, a
/// colour that is half clear, an outline and a font for another script.
const OWN: &str = r#"<a:br><a:rPr dirty="0" lang="de-DE" sz="1800"><a:ln w="9525"><a:noFill/></a:ln><a:solidFill><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:solidFill><a:cs typeface="David"/></a:rPr></a:br>"#;

fn own_line() -> String {
    format!("{}{OWN}{}", run(PLAIN, "Title"), run(PLAIN, "below"))
}

/// The looks that draw nothing on it are given to the break alone, to the text beside it and to
/// both, and letters are typed on both sides.
#[test]
fn a_line_break_without_another_size_stays_as_the_file_has_it() {
    for look in [
        serde_json::json!({ "bold": true }),
        serde_json::json!({ "italic": true }),
        serde_json::json!({ "underline": "sng" }),
        serde_json::json!({ "strike": "sngStrike" }),
        serde_json::json!({ "baselinePct": 30.0 }),
        serde_json::json!({ "color": "#FF0000" }),
        serde_json::json!({ "fontFamily": "Georgia" }),
    ] {
        for range in [(0, 5), (4, 5), (5, 6), (0, 6), (5, 11), (6, 7), (6, 11)] {
            let (session, _) = format(&own_line(), range, &patch(look.clone()));
            let xml = saved_slide(&session);
            assert!(xml.contains(OWN), "{range:?} {look}: {xml}");
        }
    }
    for range in [(0, 5), (4, 5), (6, 7), (6, 11)] {
        let size = patch(serde_json::json!({ "fontSizePt": 60.0 }));
        let (session, _) = format(&own_line(), range, &size);
        let xml = saved_slide(&session);
        assert!(xml.contains(OWN), "{range:?}: {xml}");
    }
    for at in [0, 3, 5, 6, 11] {
        let (session, id) = open(&deck(&own_line()));
        let style = looks(&session, &id)[0].1.clone();
        let context = EditCtx::local("test");
        session.insert_text(&context, &id, at, "X", &style).unwrap();
        let xml = saved_slide(&session);
        assert!(xml.contains(OWN), "{at}: {xml}");
    }
}

/// The paragraph of the box as it is saved.
fn saved_line(session: &DeckSession) -> String {
    let xml = saved_slide(session);
    let (_, line) = xml.split_once("<a:lstStyle/><a:p>").unwrap();
    line.split("</a:p>").next().unwrap().to_owned()
}

/// Only the size is set in the break of the file, in front of whatever it holds, and nothing beside
/// it is written anew.
#[test]
fn a_line_break_that_gets_a_size_differs_from_the_file_in_that_alone() {
    let sized = |size: &str| OWN.replace(r#"sz="1800""#, &format!(r#"sz="{size}""#));
    let size = serde_json::json!({ "fontSizePt": 60.0 });
    let both = serde_json::json!({ "fontSizePt": 60.0, "bold": true });
    let bare = "<a:br/>".to_owned();
    let new = r#"<a:br><a:rPr sz="6000"/></a:br>"#.to_owned();
    let unread = OWN.replace(r#"sz="1800""#, r#"sz="far""#);
    for (own, set) in [
        (OWN.to_owned(), sized("6000")),
        (bare, new),
        (unread.clone(), sized("6000")),
    ] {
        let line = |line_break: &str| {
            format!("{}{line_break}{}", run(PLAIN, "Title"), run(PLAIN, "below"))
        };
        for look in [&size, &both] {
            let (session, _) = format(&line(&own), (5, 6), &patch(look.clone()));
            assert_eq!(saved_line(&session), line(&set), "{look}");
        }
    }
    // A size that is not read, or has more places than the document keeps, is left alone.
    for own in [unread, sized("1849"), sized("1850.4")] {
        let line = format!("{}{own}{}", run(PLAIN, "Title"), run(PLAIN, "below"));
        let bold = patch(serde_json::json!({ "bold": true }));
        for range in [(5, 6), (0, 6), (0, 5)] {
            let (session, _) = format(&line, range, &bold);
            assert!(saved_line(&session).contains(&own), "{range:?} {own}");
        }
    }
}

/// The break declares its own prefix, which the slide does not know.
#[test]
fn a_line_break_with_a_prefix_of_its_own_keeps_it() {
    let declared = r#"xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main""#;
    for inner in [r#"<d:rPr sz="1800"/>"#, ""] {
        let own = format!("<d:br {declared}>{inner}</d:br>");
        let line = format!("{}{own}{}", run(PLAIN, "Title"), run(PLAIN, "below"));
        assert_size_saved(&line, (5, 6), 60.0);
        let size = patch(serde_json::json!({ "fontSizePt": 60.0 }));
        let (session, _) = format(&line, (5, 6), &size);
        let set = format!(r#"<d:br {declared}><d:rPr sz="6000"/></d:br>"#);
        let xml = saved_line(&session);
        assert!(xml.contains(&set), "{xml}");
    }
}

/// It holds properties in two versions, those of an extension in front of its own, two of them, an
/// extension, or is itself something else with the same name.
#[test]
fn a_line_break_that_holds_more_than_its_properties_stays_as_the_file_has_it() {
    let declared = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:x="urn:example""#;
    let own = r#"<a:rPr sz="1800"/>"#;
    for (name, inner) in [
        (
            "a:br",
            format!(
                r#"<mc:AlternateContent><mc:Choice Requires="a14">{own}</mc:Choice><mc:Fallback>{own}</mc:Fallback></mc:AlternateContent>"#
            ),
        ),
        ("a:br", format!(r#"<x:rPr sz="custom"/>{own}"#)),
        ("a:br", r#"<x:rPr sz="custom"/>"#.to_owned()),
        ("a:br", format!("{own}{own}")),
        ("a:br", format!("{own}<x:more/>")),
        ("x:br", own.to_owned()),
    ] {
        let line_break = format!("<{name} {declared}>{inner}</{name}>");
        let (title, below) = (run(PLAIN, "Title"), run(PLAIN, "below"));
        let line = format!("{title}{line_break}{below}");
        let size = patch(serde_json::json!({ "fontSizePt": 60.0 }));
        let (session, _) = format(&line, (5, 6), &size);
        assert_eq!(saved_line(&session), line);
    }
}

#[test]
fn a_slide_number_in_front_of_a_line_break_stays_one() {
    let field = r#"<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US" sz="1800"/><a:t>12</a:t></a:fld>"#;
    let line_break = r#"<a:br><a:rPr lang="en-US" sz="1800"/></a:br>"#;
    let line = format!("{field}{line_break}{}", run(PLAIN, "below"));
    let (session, id) = open(&deck(&line));
    let context = EditCtx::local("test");
    let mut style = looks(&session, &id)[0].1.clone();
    style.bold = Some(true);
    session.insert_text(&context, &id, 0, "1", &style).unwrap();
    let size = patch(serde_json::json!({ "fontSizePt": 60.0 }));
    session.format_text(&context, &id, 3, 4, &size).unwrap();
    let xml = saved_line(&session);
    assert!(xml.contains(field), "{xml}");
    let sized = line_break.replace("1800", "6000");
    assert!(xml.contains(&sized), "{xml}");
}

/// The colour has a name that is not read, so the document does not know it.
#[test]
fn a_word_between_two_line_breaks_keeps_its_colour() {
    let word = r#"<a:r><a:rPr sz="6000"><a:solidFill><a:prstClr val="orange"/></a:solidFill></a:rPr><a:t>A</a:t></a:r>"#;
    let line_break = r#"<a:br><a:rPr lang="en-US" sz="1800"/></a:br>"#;
    let line = format!("{line_break}{word}{line_break}");
    let size = patch(serde_json::json!({ "fontSizePt": 60.0 }));
    for range in [(0, 3), (0, 1), (2, 3), (0, 2), (1, 3)] {
        let (session, _) = format(&line, range, &size);
        let sized = |at: u32| {
            let given = range.0 <= at && at < range.1;
            line_break.replace("1800", if given { "6000" } else { "1800" })
        };
        let expected = format!("{}{word}{}", sized(0), sized(2));
        assert_eq!(saved_line(&session), expected, "{range:?}");
    }
}
