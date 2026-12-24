use pptx_edit::{
    DeckSession, EditCtx, TableInsertPosition, TextParagraphDraft, TextRunDraft, TextStyle,
    TextStylePatch,
};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const ACCENT: &str = r#"<a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:solidFill></a:rPr>"#;
const FILL: &str = r#"<a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>"#;

/// The demo deck with a title placeholder, a box with `paragraphs` and nothing else on slide 1.
fn deck(paragraphs: &str) -> Vec<u8> {
    let slide = format!(
        r#"<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="2000000"/><a:ext cx="3000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#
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
    format!("<a:r>{properties}<a:t>{text}</a:t></a:r>")
}

fn open(paragraphs: &str) -> DeckSession {
    DeckSession::open(&deck(paragraphs), 7).unwrap()
}

fn story(deck: &DeckSession, shape: usize) -> String {
    let snapshot = deck.snapshot().unwrap();
    snapshot.slides[0].shapes[shape].text_stories[0].id.clone()
}

fn local() -> EditCtx {
    EditCtx::local("test")
}

fn saved(deck: &DeckSession) -> String {
    let parts = ooxml_opc::unzip_parts(&deck.save().unwrap()).unwrap();
    let slide = parts
        .into_iter()
        .find(|(path, _)| path == "ppt/slides/slide1.xml");
    String::from_utf8(slide.unwrap().1).unwrap()
}

fn count(xml: &str, needle: &str) -> usize {
    xml.matches(needle).count()
}

/// The style an editor sends for text typed at `index`: everything resolved.
fn resolved_style(deck: &DeckSession, shape: usize) -> TextStyle {
    let snapshot = deck.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[shape];
    let story = deck
        .story_formatting(&slide.id, &shape.id, &shape.text_stories[0].id)
        .unwrap();
    story.paragraphs[0].runs[0].style.clone()
}

#[test]
fn an_untouched_deck_saves_the_same_bytes() {
    let source = deck(&format!("<a:p>{}</a:p>", run(ACCENT, "Hello")));
    let session = DeckSession::open(&source, 7).unwrap();
    assert_eq!(session.save().unwrap(), source);
}

#[test]
fn splitting_a_paragraph_keeps_the_theme_colour_on_both_halves() {
    let session = open(&format!("<a:p>{}</a:p>", run(ACCENT, "HelloWorld")));
    let id = story(&session, 0);
    session.insert_paragraph_break(&local(), &id, 5).unwrap();
    let xml = saved(&session);
    assert_eq!(count(&xml, FILL), 2, "{xml}");
    assert!(!xml.contains("srgbClr"), "{xml}");

    assert!(session.undo());
    assert!(session.redo());
    assert_eq!(count(&saved(&session), FILL), 2);
    let update = session.encode_state_as_update_v1();
    let source = deck(&format!("<a:p>{}</a:p>", run(ACCENT, "HelloWorld")));
    let peer = DeckSession::open_from_update_with_source(&update, &source, 8).unwrap();
    assert_eq!(count(&saved(&peer), FILL), 2);
}

#[test]
fn text_typed_next_to_a_theme_coloured_run_keeps_the_theme_colour() {
    let session = open(&format!("<a:p>{}</a:p>", run(ACCENT, "Hello")));
    let id = story(&session, 0);
    let style = resolved_style(&session, 0);
    assert!(style.color.as_deref().unwrap().starts_with('#'));
    session.insert_text(&local(), &id, 5, "!", &style).unwrap();
    session.insert_paragraph_break(&local(), &id, 6).unwrap();
    session
        .insert_text(&local(), &id, 7, "Next", &style)
        .unwrap();
    let xml = saved(&session);
    assert!(!xml.contains("srgbClr"), "{xml}");
    assert!(xml.contains("Next"), "{xml}");
}

#[test]
fn text_typed_in_a_placeholder_keeps_the_inherited_colour_and_font() {
    let session = open("<a:p/>");
    let id = story(&session, 1);
    let style = resolved_style(&session, 1);
    assert_eq!(style.font_family.as_deref(), Some("Arial"));
    session
        .insert_text(&local(), &id, 5, " more", &style)
        .unwrap();
    let xml = saved(&session);
    assert!(!xml.contains("srgbClr"), "{xml}");
    assert!(!xml.contains(r#"typeface="Arial""#), "{xml}");
    assert!(xml.contains(r#"<a:schemeClr val="dk1"/>"#), "{xml}");
    assert!(xml.contains(r#"typeface="+mj-lt""#), "{xml}");
}

#[test]
fn a_chosen_colour_and_font_replace_the_theme() {
    let session = open(&format!("<a:p>{}</a:p>", run(ACCENT, "Hello")));
    let id = story(&session, 0);
    let patch = TextStylePatch {
        color: Some("#FF0000".into()),
        font_family: Some("Georgia".into()),
        ..TextStylePatch::default()
    };
    session.format_text(&local(), &id, 0, 2, &patch).unwrap();
    let mut style = resolved_style(&session, 0);
    style.color = Some("#00FF00".into());
    session.insert_text(&local(), &id, 5, "!", &style).unwrap();
    let xml = saved(&session);
    assert!(xml.contains(r#"<a:srgbClr val="FF0000"/>"#), "{xml}");
    assert!(xml.contains(r#"<a:srgbClr val="00FF00"/>"#), "{xml}");
    assert!(xml.contains(r#"typeface="Georgia""#), "{xml}");
    assert_eq!(count(&xml, FILL), 1, "{xml}");
}

#[test]
fn replacing_a_story_keeps_the_theme_colour_of_the_text_that_shows_it() {
    let session = open(&format!(
        "<a:p>{}</a:p><a:p>{}</a:p>",
        run(ACCENT, "First"),
        run(ACCENT, "Second")
    ));
    let id = story(&session, 0);
    let style = session.story(&id).unwrap().paragraphs[0].runs[0]
        .style
        .clone();
    let paragraph = |text: &str| TextParagraphDraft {
        runs: vec![TextRunDraft {
            text: text.into(),
            style: style.clone(),
        }],
        alignment: None,
        bullet: None,
    };
    let drafts = ["New", "words", "here"].map(paragraph);
    session
        .set_story_paragraphs(&local(), &id, &drafts)
        .unwrap();
    let xml = saved(&session);
    assert!(!xml.contains("srgbClr"), "{xml}");
    assert!(count(&xml, FILL) >= 2, "{xml}");
}

#[test]
fn a_copied_slide_keeps_theme_colours_after_an_edit() {
    let session = open(&format!("<a:p>{}</a:p>", run(ACCENT, "HelloWorld")));
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    let copy = session.duplicate_slide(&local(), &slide, 1).unwrap();
    let snapshot = session.snapshot().unwrap();
    let copied = snapshot
        .slides
        .iter()
        .find(|slide| slide.id == copy.slide_id)
        .unwrap();
    let id = &copied.shapes[0].text_stories[0].id;
    session.insert_paragraph_break(&local(), id, 5).unwrap();
    let parts = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let total: usize = parts
        .iter()
        .filter(|(path, _)| path.starts_with("ppt/slides/slide"))
        .map(|(_, bytes)| count(std::str::from_utf8(bytes).unwrap(), FILL))
        .sum();
    assert_eq!(total, 3);
}

#[test]
fn a_filled_in_table_row_keeps_the_theme_colour_of_the_row_it_copies() {
    let cell = format!(
        "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>{}</a:p></a:txBody><a:tcPr/></a:tc>",
        run(ACCENT, "Cell")
    );
    let table = format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="400000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1000000"/><a:gridCol w="1000000"/></a:tblGrid><a:tr h="400000">{cell}{cell}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree>"#
    );
    let mut parts = ooxml_opc::unzip_parts(&deck("<a:p/>")).unwrap();
    for (path, bytes) in &mut parts {
        if path == "ppt/slides/slide1.xml" {
            let xml = String::from_utf8(bytes.clone()).unwrap();
            *bytes = xml.replace("</p:spTree>", &table).into_bytes();
        }
    }
    let session = DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 7).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = snapshot.slides[0].id.clone();
    let shape = &snapshot.slides[0].shapes[2];
    let style = shape.text_stories[0].paragraphs[0].runs[0].style.clone();
    let texts = ["New".to_owned(), String::new()];
    session
        .insert_table_row(
            &local(),
            &slide,
            &shape.id,
            0,
            TableInsertPosition::After,
            &texts,
        )
        .unwrap();
    let snapshot = session.snapshot().unwrap();
    let empty = snapshot.slides[0].shapes[2].text_stories[3].id.clone();
    session
        .insert_text(&local(), &empty, 0, "Typed", &style)
        .unwrap();
    let xml = saved(&session);
    assert_eq!(count(&xml, FILL), 4, "{xml}");
    assert!(!xml.contains("srgbClr"), "{xml}");
}
