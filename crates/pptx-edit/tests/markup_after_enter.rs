//! Enter turns the letters in front of the caret into a new line. In the saved file they keep what
//! the session does not hold: their language, highlight, outline and shadow.

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use pptx_edit::{DeckSession, EditCtx, TextStyle, TextStylePatch, UndoCaptureMode};

const GERMAN: &str = concat!(
    r#"<a:rPr lang="de-DE" noProof="1" sz="1800"><a:ln w="9525"><a:solidFill><a:srgbClr val="112233"/>"#,
    r#"</a:solidFill></a:ln><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:effectLst>"#,
    r#"<a:outerShdw blurRad="38100"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>"#,
    r#"<a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr>"#,
);
const FRENCH: &str = r#"<a:rPr lang="fr-FR" sz="1800"><a:cs typeface="David"/><a:sym typeface="Wingdings"/></a:rPr>"#;
const PLAIN: &str = r#"<a:rPr sz="1800"/>"#;
const GRADIENT: &str = concat!(
    r#"<a:rPr lang="it-IT" sz="1800"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>"#,
    r#"<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill></a:rPr>"#,
);

fn run(properties: &str, text: &str) -> String {
    format!("<a:r>{properties}<a:t>{text}</a:t></a:r>")
}

fn deck(runs: &[String]) -> Vec<u8> {
    let line = format!(r#"<a:p>{}<a:endParaRPr sz="1800"/></a:p>"#, runs.concat());
    let shape = support::placeholder(2, "body", &line, false);
    support::deck(&[(&shape, false), ("", false)], "", "", "", None)
}

fn open() -> (DeckSession, String) {
    open_with(&[run(GERMAN, "Hallo "), run(FRENCH, "monde")])
}

fn open_with(runs: &[String]) -> (DeckSession, String) {
    let session = DeckSession::open(&deck(runs), 7).unwrap();
    let story = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    (session, story)
}

fn slide(session: &DeckSession) -> String {
    let parts = ooxml_opc::unzip_parts(&session.save().unwrap()).unwrap();
    let mut parts = parts.into_iter();
    let (_, xml) = parts
        .find(|(path, _)| path == "ppt/slides/slide1.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

/// The runs of each saved line, as they stand in the file.
fn saved(session: &DeckSession) -> Vec<String> {
    let xml = slide(session);
    let body = xml.split("<p:txBody>").nth(1).unwrap();
    body.split("<a:p>")
        .skip(1)
        .map(|line| {
            let start = line.find("<a:r>").unwrap_or(0);
            let end = line.rfind("</a:r>").map_or(0, |end| end + "</a:r>".len());
            line[start..end].to_owned()
        })
        .collect()
}

fn enter(session: &DeckSession, story: &str, index: u32) {
    let context = EditCtx::local("test");
    session
        .insert_paragraph_break(&context, story, index)
        .unwrap();
}

fn format(session: &DeckSession, story: &str, (start, end): (u32, u32), patch: &TextStylePatch) {
    let context = EditCtx::local("test");
    session
        .format_text(&context, story, start, end, patch)
        .unwrap();
}

fn letters(session: &DeckSession, story: &str, index: u32, text: &str) {
    let context = EditCtx::local("test");
    session
        .insert_text(&context, story, index, text, &TextStyle::default())
        .unwrap();
}

#[test]
fn enter_at_the_end_of_a_line_keeps_the_runs_of_the_whole_line() {
    let (session, story) = open();
    let before = saved(&session);
    enter(&session, &story, 11);
    assert_eq!(saved(&session), [before[0].as_str(), ""]);
    letters(&session, &story, 12, "neu");
    assert_eq!(saved(&session)[0], before[0]);
    enter(&session, &story, 15);
    let lines = saved(&session);
    assert_eq!(lines[0], before[0]);
    assert!(!lines[1].contains("lang="), "new text has no language");
}

#[test]
fn enter_in_a_line_leaves_each_letter_its_run() {
    let (session, story) = open();
    enter(&session, &story, 8);
    enter(&session, &story, 3);
    let lines = saved(&session);
    assert_eq!(lines[0], run(GERMAN, "Hal"));
    assert_eq!(lines[1], run(GERMAN, "lo ") + &run(FRENCH, "mo"));
    assert_eq!(lines[2], run(FRENCH, "nde"));
}

#[test]
fn enter_taken_back_leaves_the_file_as_it_was() {
    let (session, story) = open();
    let before = slide(&session);
    session.add_undo_barrier();
    enter(&session, &story, 8);
    assert_ne!(slide(&session), before);
    assert!(session.undo());
    assert_eq!(slide(&session), before);
}

#[test]
fn equal_letters_that_came_later_take_nothing_from_the_letters_of_the_file() {
    // In front of the letters of the file.
    let (session, story) = open();
    letters(&session, &story, 0, "Hallo ");
    enter(&session, &story, 6);
    enter(&session, &story, 13);
    let lines = saved(&session);
    assert!(!lines[0].contains("lang="), "{}", lines[0]);
    assert_eq!(lines[1], run(GERMAN, "Hallo "));
    assert_eq!(lines[2], run(FRENCH, "monde"));
    // Between them.
    let (session, story) = open();
    enter(&session, &story, 6);
    letters(&session, &story, 7, "monde");
    enter(&session, &story, 12);
    let lines = saved(&session);
    assert_eq!(lines[0], run(GERMAN, "Hallo "));
    assert!(!lines[1].contains("lang="), "{}", lines[1]);
    assert_eq!(lines[2], run(FRENCH, "monde"));
}

#[test]
fn a_new_letter_with_the_number_of_one_in_the_file_takes_nothing_from_it() {
    let (session, story) = open_with(&[run(GERMAN, "AAAA")]);
    // Every author counts from zero, so the new letters pass the numbers of the letters in the file.
    letters(&session, &story, 4, &"A".repeat(3000));
    enter(&session, &story, 3004);
    let line = saved(&session).remove(0);
    assert!(line.starts_with(&run(GERMAN, "AAAA")), "{line}");
    assert_eq!(line.matches("lang=").count(), 1);
}

#[test]
fn inside_a_line_every_letter_keeps_its_own_run_and_a_new_one_takes_none() {
    let runs = [run(GERMAN, "A"), run(PLAIN, "A")];
    let (session, story) = open_with(&runs);
    letters(&session, &story, 0, "A");
    enter(&session, &story, 3);
    let line = saved(&session).remove(0);
    assert!(line.ends_with(&runs.concat()), "{line}");
    assert_eq!(line.matches("<a:t>").count(), 3);
    assert_eq!(line.matches("lang=").count(), 1);
}

#[test]
fn a_deleted_letter_leaves_its_run_to_nobody_also_in_a_restored_session() {
    let runs = [run(GERMAN, "A"), run(PLAIN, "A"), run(FRENCH, "monde")];
    let (session, story) = open_with(&runs);
    let context = EditCtx::local("test");
    session.delete_text(&context, &story, 0, 1).unwrap();
    let update = session.encode_state_as_update_v1();
    let restored = DeckSession::open_from_update_with_source(&update, &deck(&runs), 9).unwrap();
    for session in [session, restored] {
        enter(&session, &story, 6);
        assert_eq!(saved(&session)[0], runs[1..].concat());
    }
}

#[test]
fn letters_that_undo_puts_back_find_their_runs_again() {
    let runs = [run(GERMAN, "AAAA"), run(PLAIN, "AAAA"), run(FRENCH, "AAAA")];
    let (session, story) = open_with(&runs);
    let context = EditCtx::local("test");
    enter(&session, &story, 12);
    let whole = slide(&session);
    assert_eq!(saved(&session)[0], runs.concat());
    // Each deletion cuts the pieces that the undo before it put back.
    for (start, end) in [(2, 10), (3, 5), (0, 12), (4, 9), (5, 6), (1, 11), (0, 3)] {
        session.add_undo_barrier();
        session.delete_text(&context, &story, start, end).unwrap();
        session.add_undo_barrier();
        let cut = slide(&session);
        assert_ne!(cut, whole);
        for _ in 0..2 {
            assert!(session.undo());
            assert_eq!(slide(&session), whole, "{start}..{end}: undo");
            assert!(session.redo());
            assert_eq!(slide(&session), cut, "{start}..{end}: redo");
        }
        assert!(session.undo());
    }
    session.delete_text(&context, &story, 5, 6).unwrap();
    letters(&session, &story, 5, "A");
    let line = saved(&session)[0].clone();
    assert!(
        line.starts_with(&(run(GERMAN, "AAAA") + &run(PLAIN, "A"))),
        "{line}"
    );
    assert!(
        line.ends_with(&(run(PLAIN, "AA") + &run(FRENCH, "AAAA"))),
        "{line}"
    );
}

#[test]
fn undo_as_the_first_thing_that_writes_keeps_the_runs() {
    let runs = [run(GERMAN, "AA"), run(PLAIN, "A"), run(FRENCH, "AA")];
    for (start, end) in [(0, 1), (1, 2), (0, 2), (1, 3), (2, 4), (0, 5)] {
        let (session, story) = open_with(&runs);
        let context = EditCtx::local("test");
        session.delete_text(&context, &story, start, end).unwrap();
        assert!(session.undo());
        enter(&session, &story, 5);
        assert_eq!(saved(&session)[0], runs.concat(), "{start}..{end}");
    }
}

#[test]
fn undo_as_the_first_thing_somebody_does_in_a_shared_deck_keeps_the_runs() {
    let runs = [run(GERMAN, "AA"), run(FRENCH, "AA")];
    let (host, story) = open_with(&runs);
    enter(&host, &story, 4);
    let shared = host.encode_state_as_update_v1();
    let context = EditCtx::local("test");
    let join = |client, (start, end), again| {
        let bytes = deck(&runs);
        let guest = DeckSession::open_from_update_with_source(&shared, &bytes, client).unwrap();
        guest.delete_text(&context, &story, start, end).unwrap();
        assert!(guest.undo());
        for _ in 0..again {
            assert!(guest.redo() && guest.undo());
        }
        assert_eq!(saved(&guest)[0], runs.concat(), "{start}..{end}, {again}");
        guest
    };
    for again in 0..3 {
        for range in [(0, 1), (3, 4), (0, 2), (1, 3), (0, 4)] {
            join(8, range, again);
        }
    }
    // Two at once: in the own file each keeps what the own undo brought back.
    let (first, last) = (join(8, (0, 1), 0), join(9, (3, 4), 0));
    let states = [&first, &last].map(|guest| guest.encode_state_as_update_v1());
    first.apply_update_v1(&states[1]).unwrap();
    last.apply_update_v1(&states[0]).unwrap();
    let (first, last) = (saved(&first).remove(0), saved(&last).remove(0));
    assert!(first.starts_with(&run(GERMAN, "AA")), "{first}");
    assert!(last.ends_with(&run(FRENCH, "AA")), "{last}");
}

#[test]
fn letters_put_back_beside_a_new_one_find_their_runs() {
    // To the session all letters look alike, so the new one grows together with those put back.
    let runs = ["de-DE", "fr-FR"].map(|lang| run(&format!(r#"<a:rPr lang="{lang}"/>"#), "AA"));
    for (start, end) in [(1, 2), (1, 3), (1, 5), (0, 3)] {
        let (session, story) = open_with(&runs);
        let context = EditCtx::local("test");
        letters(&session, &story, 0, "A");
        for _ in 0..2 {
            session.add_undo_barrier();
            session.delete_text(&context, &story, start, end).unwrap();
            session.add_undo_barrier();
            assert!(session.undo());
        }
        enter(&session, &story, 5);
        let line = saved(&session).remove(0);
        assert!(line.ends_with(&runs.concat()), "{start}..{end}: {line}");
        assert_eq!(line.matches("lang=").count(), 2);
    }
}

#[test]
fn undo_finds_the_runs_behind_a_step_that_left_nothing() {
    let runs = [run(GERMAN, "A"), run(PLAIN, "A")];
    let (session, story) = open_with(&runs);
    session.set_undo_capture_mode(UndoCaptureMode::Manual);
    let context = EditCtx::local("test");
    enter(&session, &story, 2);
    for _ in 0..2 {
        session.add_undo_barrier();
        session.delete_text(&context, &story, 0, 1).unwrap();
        session.add_undo_barrier();
        letters(&session, &story, 0, "X");
        session.delete_text(&context, &story, 0, 1).unwrap();
        session.add_undo_barrier();
        assert!(session.undo());
        assert_eq!(saved(&session)[0], runs.concat());
    }
}

#[test]
fn a_colour_chosen_in_the_session_stands_for_what_the_file_paints_with() {
    let (session, story) = open_with(&[run(GRADIENT, "ABC")]);
    for color in ["#00FF00", "#FF0000"] {
        let color = TextStylePatch {
            color: Some(color.into()),
            ..Default::default()
        };
        format(&session, &story, (1, 2), &color);
    }
    enter(&session, &story, 3);
    let line = saved(&session).remove(0);
    assert!(!line.contains("gradFill"), "{line}");
    assert!(
        line.contains(r#"<a:srgbClr val="FF0000"/></a:solidFill>"#),
        "{line}"
    );
    assert!(line.contains(r#"lang="it-IT""#), "{line}");
}

#[test]
fn an_emoji_beside_the_caret_keeps_its_run() {
    let runs = [run(GERMAN, "😀B"), run(FRENCH, "a😎")];
    for (caret, front, behind) in [
        (2, run(GERMAN, "😀"), run(GERMAN, "B") + &runs[1]),
        (4, runs[0].clone() + &run(FRENCH, "a"), run(FRENCH, "😎")),
        (6, runs.concat(), String::new()),
    ] {
        let (session, story) = open_with(&runs);
        enter(&session, &story, caret);
        assert_eq!(saved(&session), [front, behind], "{caret}");
    }
}

/// Other programs write line breaks between the elements.
#[test]
fn the_outline_stays_in_front_of_the_fill_in_a_file_with_line_breaks() {
    const OUTLINE: &str = r#"<a:ln w="9525"><a:noFill/></a:ln>"#;
    let gradient = GRADIENT.split_once('>').unwrap().1;
    let fills = [
        r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill>"#,
        r#"<a:solidFill><a:srgbClr val="112233"><a:alpha val="50000"/></a:srgbClr></a:solidFill>"#,
        gradient.strip_suffix("</a:rPr>").unwrap(),
    ];
    for fill in fills {
        let properties =
            format!("<a:rPr lang=\"de-DE\" sz=\"1800\">\n  {OUTLINE}\n  {fill}\n</a:rPr>");
        for (caret, coloured) in [
            (None, true),
            (Some(5), false),
            (Some(5), true),
            (Some(2), true),
        ] {
            let (session, story) = open_with(&[run(&properties, "Hallo")]);
            if let Some(caret) = caret {
                enter(&session, &story, caret);
            }
            if coloured {
                let color = Some("#00FF00".to_owned());
                let patch = TextStylePatch {
                    color,
                    ..Default::default()
                };
                format(&session, &story, (0, 5), &patch);
            }
            let xml = saved(&session).concat();
            let runs: Vec<_> = xml.split("<a:rPr").skip(1).collect();
            assert!(!runs.is_empty(), "{xml}");
            for run in runs {
                let (before, behind) = run.split_once(OUTLINE).unwrap();
                assert!(!before.contains("Fill"), "{xml}");
                let behind = behind.split_once("</a:rPr>").unwrap().0;
                assert!(behind.contains("Fill"), "{xml}");
            }
        }
    }
}

#[test]
fn a_slide_number_a_tab_and_a_break_before_it_do_not_move_a_line_from_its_runs() {
    let number = concat!(
        r#"<a:p><a:fld id="{A}" type="slidenum"><a:rPr lang="en-US" sz="1800"/><a:t>100</a:t></a:fld>"#,
        r#"<a:r><a:rPr sz="1800"/><a:t>&#9;x</a:t></a:r><a:br><a:rPr sz="1800"/></a:br></a:p>"#,
        r#"<a:p><a:endParaRPr sz="1800"/></a:p>"#,
    );
    let (session, story) = {
        let line = format!(
            "{number}<a:p>{}{}</a:p>",
            run(GERMAN, "AA"),
            run(PLAIN, "AA")
        );
        let shape = support::placeholder(2, "body", &line, false);
        let bytes = support::deck(&[(&shape, false), ("", false)], "", "", "", None);
        let session = DeckSession::open(&bytes, 7).unwrap();
        let story = open().1;
        (session, story)
    };
    enter(&session, &story, 7 + 1 + 3);
    let lines = saved(&session);
    assert_eq!(lines[2], run(GERMAN, "AA") + &run(PLAIN, "A"));
}

#[test]
fn a_look_chosen_before_enter_stands_beside_what_the_file_has() {
    let (session, story) = open();
    let bold = TextStylePatch {
        bold: Some(true),
        ..Default::default()
    };
    format(&session, &story, (0, 3), &bold);
    enter(&session, &story, 11);
    let line = saved(&session).remove(0);
    assert_eq!(line.matches(r#"b="1""#).count(), 1);
    assert_eq!(line.matches(r#"lang="de-DE""#).count(), 2);
    assert_eq!(line.matches("<a:highlight>").count(), 2);
}
