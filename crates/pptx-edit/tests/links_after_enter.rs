//! Letters that have a link in the session have it in the saved file, also where a line was split,
//! joined or shortened and its runs are written anew. No link is taken away or given twice.

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use pptx_edit::{
    DeckSession, EditCtx, TextParagraphDraft, TextRunDraft, TextStyle, TextStylePatch,
};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DOCS: &str = r#"r:id="docs" tooltip="Help""#;
const NEXT: &str = r#"r:id="" action="ppaction://hlinkshowjump?jump=nextslide""#;

fn run(text: &str, link: &str) -> String {
    let link = if link.is_empty() {
        String::new()
    } else {
        format!("<a:hlinkClick {link}/>")
    };
    format!(r#"<a:r><a:rPr lang="en-US" sz="1800">{link}</a:rPr><a:t>{text}</a:t></a:r>"#)
}

fn deck(paragraphs: &[&[(&str, &str)]]) -> Vec<u8> {
    let xml: String = paragraphs
        .iter()
        .map(|runs| {
            let runs: String = runs.iter().map(|(text, link)| run(text, link)).collect();
            format!(r#"<a:p>{runs}<a:endParaRPr sz="1800"/></a:p>"#)
        })
        .collect();
    deck_of(&xml)
}

fn deck_of(paragraphs: &str) -> Vec<u8> {
    let shape = support::placeholder(2, "body", paragraphs, false);
    let bytes = support::deck(&[(&shape, false), ("", false)], "", "", "", None);
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(path, _)| path == "ppt/slides/_rels/slide1.xml.rels")
        .unwrap();
    let link = format!(
        r#"<Relationship Id="docs" Type="{REL}/hyperlink" Target="https://example.com/docs" TargetMode="External"/></Relationships>"#
    );
    *xml = String::from_utf8(xml.clone())
        .unwrap()
        .replace("</Relationships>", &link)
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open(bytes: &[u8]) -> (DeckSession, String) {
    let session = DeckSession::open(bytes, 7).unwrap();
    let story = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    (session, story)
}

/// Every line's text with its links in brackets: `See [docs]`, and `{next}` for the action.
fn shown(session: &DeckSession) -> Vec<String> {
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let links = session.slide_links(slide).unwrap();
    let story = &slide.shapes[0].text_stories[0];
    let lines = story.paragraphs.iter().enumerate().map(|(index, line)| {
        let text: String = line.runs.iter().map(|run| run.text.as_str()).collect();
        let mut targets = vec![None; text.len()];
        let mut at = 0;
        let spans = links
            .paragraph(&story.id, index)
            .map_or(&[][..], |links| links.spans());
        for (length, link) in spans {
            let target = link.as_ref().map(|link| link.target().0 == Some("docs"));
            targets[at..at + length].fill(target);
            at += length;
        }
        let mut shown = String::new();
        let mut open = None;
        for (offset, letter) in text.char_indices() {
            if targets[offset] != open {
                shown.push_str(match open {
                    None => "",
                    Some(true) => "]",
                    Some(false) => "}",
                });
                open = targets[offset];
                shown.push_str(match open {
                    None => "",
                    Some(true) => "[",
                    Some(false) => "{",
                });
            }
            shown.push(letter);
        }
        shown.push_str(match open {
            None => "",
            Some(true) => "]",
            Some(false) => "}",
        });
        shown
    });
    lines.collect()
}

fn slide_xml(bytes: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, xml) = parts
        .into_iter()
        .find(|(path, _)| path == "ppt/slides/slide1.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

#[track_caller]
fn assert_saved(session: &DeckSession, expected: &[&str]) {
    assert_eq!(shown(session), expected, "on the screen");
    let saved = session.save().unwrap();
    assert_eq!(shown(&open(&saved).0), expected, "in the file");
}

#[test]
fn a_split_line_keeps_the_links_of_both_halves() {
    let ctx = EditCtx::local("test");
    let line: &[(&str, &str)] = &[("See ", ""), ("docs", DOCS), (" or ", ""), ("next", NEXT)];
    for (at, expected) in [
        (0, ["", "See [docs] or {next}"]),
        (2, ["Se", "e [docs] or {next}"]),
        (4, ["See ", "[docs] or {next}"]),
        (6, ["See [do]", "[cs] or {next}"]),
        (8, ["See [docs]", " or {next}"]),
        (10, ["See [docs] o", "r {next}"]),
        (14, ["See [docs] or {ne}", "{xt}"]),
        (16, ["See [docs] or {next}", ""]),
    ] {
        let (session, story) = open(&deck(&[line]));
        session.insert_paragraph_break(&ctx, &story, at).unwrap();
        assert_saved(&session, &expected);
        let xml = slide_xml(&session.save().unwrap());
        assert_eq!(
            xml.matches("tooltip=\"Help\"").count(),
            if at == 6 { 2 } else { 1 }
        );

        assert!(session.undo());
        assert_saved(&session, &["See [docs] or {next}"]);
        assert!(session.redo());
        assert_saved(&session, &expected);
        session.delete_paragraph_break(&ctx, &story, at).unwrap();
        assert_saved(&session, &["See [docs] or {next}"]);
    }
}

#[test]
fn a_split_after_a_save_and_by_a_second_person_keeps_the_links() {
    let ctx = EditCtx::local("test");
    let bytes = deck(&[&[("See ", ""), ("docs", DOCS)], &[("next", NEXT)]]);
    let (left, story) = open(&bytes);
    left.insert_paragraph_break(&ctx, &story, 8).unwrap();
    left.save().unwrap();
    left.insert_text(&ctx, &story, 9, "new", &TextStyle::default())
        .unwrap();
    let right = DeckSession::open_from_update_with_source(
        &DeckSession::open(&bytes, 8)
            .unwrap()
            .encode_state_as_update_v1(),
        &bytes,
        9,
    )
    .unwrap();
    right.insert_paragraph_break(&ctx, &story, 11).unwrap();
    let state = left.encode_state_as_update_v1();
    left.apply_update_v1(&right.encode_state_as_update_v1())
        .unwrap();
    right.apply_update_v1(&state).unwrap();
    assert_eq!(shown(&left), shown(&right));
    for session in [&left, &right] {
        assert_saved(session, &["See [docs]", "new", "{ne}", "{xt}"]);
    }
}

#[test]
fn breaks_fields_and_wide_letters_before_and_in_a_link_do_not_move_it() {
    let ctx = EditCtx::local("test");
    let field =
        r#"<a:fld id="{A}" type="slidenum"><a:rPr lang="en-US" sz="1800"/><a:t>1</a:t></a:fld>"#;
    let line_break = r#"<a:br><a:rPr lang="en-US" sz="1800"/></a:br>"#;
    let paragraph = format!(
        r#"<a:p>{}{field}{line_break}{}{line_break}{}{}<a:endParaRPr sz="1800"/></a:p>"#,
        run("\u{1F642}ü", ""),
        run("do", DOCS),
        run("cs", DOCS),
        run("!", ""),
    );
    let bytes = deck_of(&paragraph);
    let (session, story) = open(&bytes);
    let whole = shown(&session).remove(0);
    let length = session.story(&story).unwrap().length - 1;
    assert_saved(&session, &[&whole]);
    let plain = session.story(&story).unwrap().plain_text();
    for at in 0..=length {
        let (session, story) = open(&bytes);
        if session.insert_paragraph_break(&ctx, &story, at).is_err() {
            continue;
        }
        let lines = shown(&session);
        assert_eq!(
            session.story(&story).unwrap().plain_text().len(),
            plain.len() + 1
        );
        assert_saved(
            &session,
            &lines.iter().map(String::as_str).collect::<Vec<_>>(),
        );
    }
}

#[test]
fn a_link_takes_the_namespaces_declared_around_it_along() {
    let ctx = EditCtx::local("test");
    let link = |declared: &str| {
        format!(
            r#"<a:p><a:r><a:rPr sz="1800"{declared}><a:hlinkClick rel:id="docs"/></a:rPr><a:t>docs</a:t></a:r></a:p>"#
        )
    };
    let declaration = format!(r#" xmlns:rel="{REL}""#);
    let on_the_line = link("").replace("<a:p>", &format!("<a:p{declaration}>"));
    for paragraph in [link(&declaration), on_the_line] {
        let (session, story) = open(&deck_of(&paragraph));
        assert_eq!(shown(&session), ["[docs]"]);
        session.insert_paragraph_break(&ctx, &story, 4).unwrap();
        assert_saved(&session, &["[docs]", ""]);
        session.delete_text(&ctx, &story, 0, 1).unwrap();
        session.insert_paragraph_break(&ctx, &story, 1).unwrap();
        assert_saved(&session, &["[o]", "[cs]", ""]);
    }
}

#[test]
fn a_line_takes_the_tip_of_its_own_link_before_that_of_another_line() {
    let ctx = EditCtx::local("test");
    let other = r#"r:id="docs" tooltip="Other""#;
    let (session, story) = open(&deck(&[&[("one", DOCS)], &[("two", other), (" x", "")]]));
    session.delete_text(&ctx, &story, 6, 7).unwrap();
    let xml = slide_xml(&session.save().unwrap());
    let tips: Vec<_> = xml
        .match_indices("tooltip=\"")
        .map(|(at, _)| &xml[at + 9..at + 14])
        .collect();
    assert_eq!(tips, ["Help\"", "Other"]);
}

#[test]
fn a_link_without_an_underline_stays_without_one() {
    let ctx = EditCtx::local("test");
    let paragraph = r#"<a:p><a:r><a:rPr sz="1800"><a:uFill><a:noFill/></a:uFill><a:latin typeface="Arial"/><a:hlinkClick r:id="docs"/></a:rPr><a:t>docs</a:t></a:r></a:p>"#;
    let (session, story) = open(&deck_of(paragraph));
    session.insert_paragraph_break(&ctx, &story, 4).unwrap();
    assert_saved(&session, &["[docs]", ""]);
    let xml = slide_xml(&session.save().unwrap());
    let place = |name: &str| xml.find(name).unwrap();
    assert!(place("<a:uFill>") < place("<a:latin") && place("<a:latin") < place("<a:hlinkClick"));
}

#[test]
fn a_split_link_keeps_its_tip_where_no_other_link_has_its_target() {
    let ctx = EditCtx::local("test");
    let other = r#"r:id="docs" tooltip="Other""#;
    for (first, tips) in [(NEXT, 2), (other, 3), (DOCS, 1)] {
        let (session, story) = open(&deck(&[&[("one", first)], &[("two", other)]]));
        session.insert_paragraph_break(&ctx, &story, 5).unwrap();
        let xml = slide_xml(&session.save().unwrap());
        assert_eq!(xml.matches("hlinkClick").count(), 3);
        assert_eq!(xml.matches("Other").count(), tips);
    }
}

#[test]
fn a_link_that_is_left_when_its_line_is_replaced_takes_no_tip_of_the_next_line() {
    let ctx = EditCtx::local("test");
    let other = r#"r:id="docs" tooltip="Other""#;
    let (session, story) = open(&deck(&[&[("AB", DOCS)], &[("C", other)]]));
    session.insert_paragraph_break(&ctx, &story, 1).unwrap();
    let lines = session.story(&story).unwrap().paragraphs;
    let draft = |line: usize| TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: vec![TextRunDraft {
            text: lines[line].runs[0].text.clone(),
            style: lines[line].runs[0].style.clone(),
        }],
    };
    session
        .set_story_paragraphs(&ctx, &story, &[draft(0), draft(2)])
        .unwrap();
    let xml = slide_xml(&session.save().unwrap());
    assert_eq!(xml.matches("Other").count(), 1, "{xml}");
}

#[test]
fn many_links_and_a_long_target_are_kept_in_a_split_line() {
    let ctx = EditCtx::local("test");
    let long = format!(
        r#"r:id="" action="ppaction://macro?name={}""#,
        "m".repeat(1_200)
    );
    let (session, story) = open(&deck(&[&[("AB", &long)]]));
    session.insert_paragraph_break(&ctx, &story, 1).unwrap();
    assert_saved(&session, &["{A}", "{B}"]);

    let pairs = [("a", DOCS), ("b", NEXT)].repeat(10_000);
    let (session, story) = open(&deck(&[&pairs]));
    session
        .insert_paragraph_break(&ctx, &story, 20_000)
        .unwrap();
    let xml = slide_xml(&session.save().unwrap());
    assert_eq!(xml.matches("hlinkClick").count(), 20_000);
}

#[test]
fn a_link_does_not_take_the_tip_or_sound_of_another_with_its_target() {
    let ctx = EditCtx::local("test");
    let click = |text: &str, tip: &str, sound: &str| {
        format!(
            r#"<a:r><a:rPr sz="1800"><a:hlinkClick r:id="docs" tooltip="{tip}">{sound}</a:hlinkClick></a:rPr><a:t>{text}</a:t></a:r>"#
        )
    };
    let paragraph = format!(
        "<a:p>{}{}{}</a:p>",
        click("one", "One", r#"<a:snd r:embed="docs" name="chime"/>"#),
        run(" ", ""),
        click("two", "Two", "")
    );
    let (session, story) = open(&deck_of(&paragraph));
    session.delete_text(&ctx, &story, 0, 4).unwrap();
    session.insert_paragraph_break(&ctx, &story, 3).unwrap();
    assert_saved(&session, &["[two]", ""]);
    let xml = slide_xml(&session.save().unwrap());
    assert!(!xml.contains("chime") && !xml.contains("tooltip"), "{xml}");

    let paragraphs = ["ABC", "D"].map(|text| format!("<a:p>{}</a:p>", click(text, text, "")));
    let (session, story) = open(&deck_of(&paragraphs.concat()));
    session.insert_paragraph_break(&ctx, &story, 2).unwrap();
    session.insert_paragraph_break(&ctx, &story, 1).unwrap();
    session.delete_paragraph_break(&ctx, &story, 3).unwrap();
    assert_saved(&session, &["[A]", "[BC]", "[D]"]);
    let xml = slide_xml(&session.save().unwrap());
    assert_eq!(xml.matches(r#"tooltip="D""#).count(), 1);
}

#[test]
fn recoloured_text_that_reads_as_its_source_keeps_the_links_of_the_file() {
    let ctx = EditCtx::local("test");
    let (session, story) = open(&deck(&[&[("a", ""), ("aa", DOCS)]]));
    let style = session.story(&story).unwrap().paragraphs[0].runs[0]
        .style
        .clone();
    session.delete_text(&ctx, &story, 0, 1).unwrap();
    session.insert_text(&ctx, &story, 1, "a", &style).unwrap();
    let green = TextStylePatch {
        color: Some("#00FF00".into()),
        ..TextStylePatch::default()
    };
    session.format_text(&ctx, &story, 0, 3, &green).unwrap();
    let saved = session.save().unwrap();
    assert_eq!(shown(&open(&saved).0), ["a[aa]"]);
}

#[test]
fn clicks_that_are_no_links_stay_on_their_text_alone() {
    let ctx = EditCtx::local("test");
    let click = |text: &str, click: &str| {
        format!(r#"<a:r><a:rPr sz="1800">{click}</a:rPr><a:t>{text}</a:t></a:r>"#)
    };
    let sound = r#"<a:hlinkClick r:id=""><a:snd r:embed="docs" name="chime"/></a:hlinkClick>"#;
    let tip = r#"<a:hlinkClick r:id="" tooltip="Hint"/>"#;
    let paragraph = format!(
        "<a:p>{}{}{}</a:p>",
        click("ding ", sound),
        click("hint ", tip),
        run("docs", DOCS)
    );
    for edit in 0..3 {
        let (session, story) = open(&deck_of(&paragraph));
        assert_eq!(shown(&session), ["ding hint [docs]"]);
        match edit {
            0 => session.delete_text(&ctx, &story, 12, 13).unwrap(),
            1 => session.delete_text(&ctx, &story, 10, 14).unwrap(),
            _ => session.insert_paragraph_break(&ctx, &story, 12).unwrap(),
        };
        let xml = slide_xml(&session.save().unwrap());
        assert_eq!(
            xml.matches("tooltip=\"Hint\"").count(),
            usize::from(edit < 2)
        );
        assert_eq!(xml.matches("name=\"chime\"").count(), usize::from(edit < 2));
    }
}

#[test]
fn a_linked_field_or_a_tip_beside_equal_letters_is_not_doubled_or_lost() {
    let ctx = EditCtx::local("test");
    let field = format!(
        r#"<a:fld id="{{A}}" type="slidenum"><a:rPr lang="en-US" sz="1800"><a:hlinkClick {DOCS}/></a:rPr><a:t>1</a:t></a:fld>"#
    );
    let number = format!("<a:p>{field}{}</a:p>", run("1", ""));
    let tip = r#"r:id="" tooltip="Hint""#;
    let hint = format!(
        "<a:p>{}{}{}</a:p>",
        run("AA", DOCS),
        run("A", tip),
        run("A", "")
    );
    for (paragraph, text, at, delete, kept) in [
        (&number, "1", 0, None, "hlinkClick"),
        (&number, "1", 0, Some(2), "hlinkClick"),
        (&hint, "A", 1, None, "tooltip=\"Hint\""),
        (&hint, "A", 1, Some(4), "tooltip=\"Hint\""),
    ] {
        let (session, story) = open(&deck_of(paragraph));
        let style = session.story(&story).unwrap().paragraphs[0].runs[0]
            .style
            .clone();
        session.insert_text(&ctx, &story, at, text, &style).unwrap();
        if let Some(at) = delete {
            session.delete_text(&ctx, &story, at, at + 1).unwrap();
        }
        let xml = slide_xml(&session.save().unwrap());
        assert_eq!(xml.matches(kept).count(), 1, "{at} {delete:?}");
    }
}

#[test]
fn text_typed_behind_a_link_leaves_the_link_where_it_is() {
    let ctx = EditCtx::local("test");
    let (session, story) = open(&deck(&[&[("See ", ""), ("docs", DOCS)]]));
    let style = session.story(&story).unwrap().paragraphs[0].runs[0]
        .style
        .clone();
    session.insert_text(&ctx, &story, 8, "new", &style).unwrap();
    session.insert_paragraph_break(&ctx, &story, 11).unwrap();
    assert_saved(&session, &["See [docs]new", ""]);
}

#[test]
fn of_two_equal_letters_the_one_that_is_left_keeps_the_link() {
    let ctx = EditCtx::local("test");
    let (session, story) = open(&deck(&[&[("A", ""), ("A", DOCS)]]));
    session.delete_text(&ctx, &story, 0, 1).unwrap();
    assert_saved(&session, &["[A]"]);
    session.insert_paragraph_break(&ctx, &story, 1).unwrap();
    assert_saved(&session, &["[A]", ""]);
}

#[test]
fn a_link_that_stays_on_an_equal_word_is_not_given_twice() {
    let ctx = EditCtx::local("test");
    let (session, story) = open(&deck(&[&[("Go ", ""), ("Go", DOCS), (" Go", "")]]));
    session.delete_text(&ctx, &story, 0, 3).unwrap();
    assert_eq!(shown(&session), ["[Go] Go"]);
    let xml = slide_xml(&session.save().unwrap());
    assert_eq!(xml.matches("hlinkClick").count(), 1);
}

#[test]
fn a_link_without_a_mark_in_the_session_stays_in_the_file() {
    let ctx = EditCtx::local("test");
    let (session, story) = open(&deck(&[&[("docs", DOCS), (" or ", ""), ("next", NEXT)]]));
    session.delete_text(&ctx, &story, 0, 4).unwrap();
    session
        .insert_text(&ctx, &story, 0, "docs", &TextStyle::default())
        .unwrap();
    assert_eq!(shown(&session), ["docs or {next}"]);
    let saved = session.save().unwrap();
    assert_eq!(shown(&open(&saved).0), ["[docs] or {next}"]);
}
