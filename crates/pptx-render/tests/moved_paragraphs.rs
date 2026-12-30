//! A line keeps the indent, spacing, marker and size of its own paragraph when lines come and go
//! above it: a slide is drawn as its saved file is.

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use pptx_edit::{DeckSession, EditCtx, TextParagraphDraft, TextRunDraft, TextStyle};
use pptx_render::{PositionedTextLine, Primitive, SlideRenderer};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const PARAGRAPHS: [(&str, &str, &str); 4] = [
    ("Alpha", r#" marL="0" indent="0""#, "<a:buNone/>"),
    (
        "Beta",
        r#" marL="914400" indent="-457200""#,
        r#"<a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:buChar char="•"/>"#,
    ),
    (
        "Gamma",
        r#" marL="1828800" indent="-457200""#,
        r#"<a:spcBef><a:spcPts val="2400"/></a:spcBef><a:buAutoNum type="arabicPeriod"/>"#,
    ),
    ("Delta", r#" algn="r""#, ""),
];

fn source() -> Vec<u8> {
    let paragraphs: String = PARAGRAPHS
        .iter()
        .map(|(text, attributes, children)| {
            format!(
                r#"<a:p><a:pPr{attributes}>{children}</a:pPr><a:r><a:rPr sz="3200"/><a:t>{text}</a:t></a:r><a:endParaRPr sz="3200"/></a:p>"#
            )
        })
        .collect();
    let shape = support::placeholder(2, "body", &paragraphs, false).replace(
        "<p:spPr/>",
        r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9000000" cy="6000000"/></a:xfrm></p:spPr>"#,
    );
    support::deck(&[(&shape, false)], "", "", "", None)
}

fn open(client: u64) -> (DeckSession, String) {
    let session = DeckSession::open(&source(), client).unwrap();
    let story = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    (session, story)
}

fn drawn(session: &DeckSession) -> Vec<PositionedTextLine> {
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, FONT).unwrap();
    renderer
        .layout_slide(session.package(), &session.snapshot().unwrap(), 0)
        .unwrap()
        .display_list
        .primitives
        .into_iter()
        .find_map(|primitive| match primitive {
            Primitive::TextBox { lines, .. } => Some(lines),
            _ => None,
        })
        .unwrap()
}

/// Every line's marker, text and left edge.
fn places(session: &DeckSession) -> Vec<(String, String, f32)> {
    drawn(session)
        .iter()
        .map(|line| {
            let text = |marker: bool| {
                let runs = line.runs.iter();
                runs.filter(|run| (run.start == run.end) == marker)
                    .map(|run| run.text.as_str())
                    .collect()
            };
            (text(true), text(false), line.x)
        })
        .collect()
}

fn place(session: &DeckSession, text: &str) -> (String, String, f32) {
    let mut places = places(session).into_iter();
    places.find(|(_, line, _)| line == text).unwrap()
}

fn assert_drawn_as_saved(session: &DeckSession, case: &str) {
    let saved = DeckSession::open(&session.save().unwrap(), 99).unwrap();
    assert_eq!(drawn(session), drawn(&saved), "{case}");
}

/// `lines` as drafts: a line the story has keeps its formatting, so it counts as unchanged.
fn drafts(session: &DeckSession, story: &str, lines: &[&str]) -> Vec<TextParagraphDraft> {
    let paragraphs = session.story(story).unwrap().paragraphs;
    let run = |line: &str| {
        let mut runs = paragraphs.iter().flat_map(|paragraph| &paragraph.runs);
        TextRunDraft {
            text: line.to_owned(),
            style: runs
                .find(|run| run.text == line)
                .map_or_else(TextStyle::default, |run| run.style.clone()),
        }
    };
    lines
        .iter()
        .map(|line| TextParagraphDraft {
            alignment: None,
            bullet: None,
            runs: vec![run(line)],
        })
        .collect()
}

#[test]
fn a_new_line_leaves_the_lines_below_it_as_they_were() {
    let ctx = EditCtx::local("test");
    let (untouched, _) = open(1);
    assert_drawn_as_saved(&untouched, "untouched");
    let before = places(&untouched);
    assert_eq!(
        before.iter().map(|place| &place.0).collect::<Vec<_>>(),
        ["", "•", "1.", ""]
    );
    for (at, case) in [
        (0, "in front"),
        (5, "behind the first"),
        (10, "behind the second"),
    ] {
        let (session, story) = open(1);
        session.insert_paragraph_break(&ctx, &story, at).unwrap();
        for expected in &before {
            assert_eq!(&place(&session, &expected.1), expected, "{case}");
        }
        assert_drawn_as_saved(&session, case);
        session
            .insert_text(&ctx, &story, at, "New", &TextStyle::default())
            .unwrap();
        assert_drawn_as_saved(&session, case);
    }
}

#[test]
fn both_halves_of_a_split_line_keep_its_indent() {
    let (session, story) = open(1);
    let beta = place(&session, "Beta");
    session
        .insert_paragraph_break(&EditCtx::local("test"), &story, 8)
        .unwrap();
    for half in ["Be", "ta"] {
        let place = place(&session, half);
        assert_eq!((&place.0, place.2), (&beta.0, beta.2), "{half}");
    }
    assert_drawn_as_saved(&session, "split");
}

#[test]
fn an_empty_line_in_front_is_as_tall_as_the_line_it_came_from() {
    let (session, story) = open(1);
    session
        .insert_paragraph_break(&EditCtx::local("test"), &story, 0)
        .unwrap();
    let lines = drawn(&session);
    assert_eq!(lines[0].height, lines[1].height);
    assert_drawn_as_saved(&session, "empty");
}

#[test]
fn removed_joined_and_moved_lines_are_drawn_as_saved() {
    let ctx = EditCtx::local("test");
    let (untouched, _) = open(1);
    for lines in [
        &["Beta", "Gamma", "Delta"][..],
        &["Alpha", "Gamma", "Delta"],
        &["Gamma", "Alpha", "Beta", "Delta"],
        &["Alpha", "One", "Two", "Beta", "Gamma", "Delta"],
    ] {
        let (session, story) = open(1);
        session
            .set_story_paragraphs(&ctx, &story, &drafts(&session, &story, lines))
            .unwrap();
        assert_drawn_as_saved(&session, &format!("{lines:?}"));
        let delta = place(&untouched, "Delta");
        assert_eq!(place(&session, "Delta"), delta, "{lines:?}");
    }
    let (session, story) = open(1);
    session.delete_text(&ctx, &story, 0, 5).unwrap();
    assert_drawn_as_saved(&session, "emptied");
    session.delete_paragraph_break(&ctx, &story, 0).unwrap();
    assert_eq!(place(&session, "Gamma"), place(&untouched, "Gamma"));
    assert_drawn_as_saved(&session, "joined");
}

#[test]
fn a_marker_or_alignment_turned_off_is_gone_wherever_its_line_stands() {
    let ctx = EditCtx::local("test");
    for lines in [
        &["Alpha", "Beta", "Gamma", "Delta"][..],
        &["Beta", "Gamma", "Delta"],
    ] {
        let (session, story) = open(1);
        let set = |bullet: Option<bool>| {
            let mut drafts = drafts(&session, &story, lines);
            for draft in &mut drafts {
                let listed = matches!(draft.runs[0].text.as_str(), "Beta" | "Gamma");
                draft.bullet = bullet.filter(|_| listed);
            }
            session.set_story_paragraphs(&ctx, &story, &drafts).unwrap();
        };
        set(None);
        let moved = places(&session);
        for (bullet, marker) in [(true, "•"), (false, "")] {
            set(Some(bullet));
            for line in ["Beta", "Gamma"] {
                assert_eq!(place(&session, line).0, marker, "{lines:?} {line}");
            }
            assert_drawn_as_saved(&session, &format!("{lines:?} {bullet}"));
        }
        let end = session.story(&story).unwrap().length - 1;
        session
            .set_paragraph_alignment(&ctx, &story, end, end, None)
            .unwrap();
        assert!(place(&session, "Delta").2 < moved.last().unwrap().2);
        assert_drawn_as_saved(&session, &format!("{lines:?} aligned"));
    }
}

#[test]
fn undo_and_a_second_person_see_the_same_lines() {
    let ctx = EditCtx::local("test");
    let (left, story) = open(1);
    let before = drawn(&left);
    left.insert_paragraph_break(&ctx, &story, 0).unwrap();
    let after = drawn(&left);
    assert!(left.undo());
    assert_eq!(drawn(&left), before);
    assert!(left.redo());
    assert_eq!(drawn(&left), after);

    let (right, _) = open(2);
    right.insert_paragraph_break(&ctx, &story, 16).unwrap();
    let state = left.encode_state_as_update_v1();
    left.apply_update_v1(&right.encode_state_as_update_v1())
        .unwrap();
    right.apply_update_v1(&state).unwrap();
    assert_eq!(drawn(&left), drawn(&right));
    for session in [&left, &right] {
        assert_eq!(place(session, "Gamma"), place(&open(3).0, "Gamma"));
        assert_drawn_as_saved(session, "two people");
    }
}
