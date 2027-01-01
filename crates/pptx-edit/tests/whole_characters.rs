//! An edit at a place between the two UTF-16 units of a character takes the whole character, and
//! the text goes on being editable.

#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use pptx_edit::{DeckSession, EditCtx, EditResult, TextReceipt, TextStyle, TextStylePatch};

fn open(bytes: &[u8]) -> (DeckSession, String) {
    let session = DeckSession::open(bytes, 7).unwrap();
    let shape = &session.snapshot().unwrap().slides[0].shapes[0];
    let story = shape.text_stories[0].id.clone();
    (session, story)
}

/// `a🙂b` with the emoji at 1..3, then `next`.
fn deck() -> Vec<u8> {
    let line = |text: &str| format!(r#"<a:p><a:r><a:rPr sz="1800"/><a:t>{text}</a:t></a:r></a:p>"#);
    let lines = line("a\u{1F642}b") + &line("next");
    let shape = support::placeholder(2, "body", &lines, false);
    support::deck(&[(&shape, false), ("", false)], "", "", "", None)
}

type Edit = fn(&DeckSession, &str) -> EditResult<TextReceipt>;

const BOLD: TextStylePatch = TextStylePatch {
    bold: Some(true),
    italic: None,
    underline: None,
    strike: None,
    color: None,
    font_family: None,
    font_size_pt: None,
    spacing_pt: None,
    baseline_pct: None,
};

#[test]
fn an_edit_inside_a_character_takes_all_of_it() {
    let edits: [(&str, Edit, (u32, u32), &str); 9] = [
        (
            "insert",
            |session, story| {
                let context = EditCtx::local("test");
                session.insert_text(&context, story, 2, "x", &TextStyle::default())
            },
            (1, 2),
            "ax\u{1F642}b\nnext",
        ),
        (
            "insert an emoji",
            |session, story| {
                let context = EditCtx::local("test");
                session.insert_text(&context, story, 2, "\u{1F600}", &TextStyle::default())
            },
            (1, 3),
            "a\u{1F600}\u{1F642}b\nnext",
        ),
        (
            "break the line",
            |session, story| session.insert_paragraph_break(&EditCtx::local("test"), story, 2),
            (1, 2),
            "a\n\u{1F642}b\nnext",
        ),
        (
            "delete its first half",
            |session, story| session.delete_text(&EditCtx::local("test"), story, 1, 2),
            (1, 3),
            "ab\nnext",
        ),
        (
            "delete its second half",
            |session, story| session.delete_text(&EditCtx::local("test"), story, 2, 4),
            (1, 4),
            "a\nnext",
        ),
        (
            "delete nothing",
            |session, story| session.delete_text(&EditCtx::local("test"), story, 2, 2),
            (1, 1),
            "a\u{1F642}b\nnext",
        ),
        (
            "delete over the line end",
            |session, story| {
                let context = EditCtx::local("test");
                session.delete_text_joining_paragraphs(&context, story, 2, 6)
            },
            (1, 6),
            "aext",
        ),
        (
            "format its first half",
            |session, story| session.format_text(&EditCtx::local("test"), story, 1, 2, &BOLD),
            (1, 3),
            "a\u{1F642}b\nnext",
        ),
        (
            "format its second half",
            |session, story| session.format_text(&EditCtx::local("test"), story, 2, 3, &BOLD),
            (1, 3),
            "a\u{1F642}b\nnext",
        ),
    ];
    let bytes = deck();
    let context = EditCtx::local("test");
    for (name, edit, range, expected) in edits {
        let (session, story) = open(&bytes);
        let receipt = edit(&session, &story).unwrap();
        assert_eq!((receipt.start, receipt.end), range, "{name}");
        assert_eq!(
            session.story(&story).unwrap().plain_text(),
            expected,
            "{name}"
        );
        let (saved, reopened) = open(&session.save().unwrap());
        assert_eq!(
            saved.story(&reopened).unwrap().plain_text(),
            expected,
            "{name}"
        );

        let end = expected.encode_utf16().count() as u32;
        for (at, text) in [(end, "!"), (1, "-"), (0, "(")] {
            let style = TextStyle::default();
            session
                .insert_text(&context, &story, at, text, &style)
                .unwrap();
        }
        session
            .format_text(&context, &story, 0, end, &BOLD)
            .unwrap();
        let later = format!("(a-{}!", &expected[1..]);
        assert_eq!(session.story(&story).unwrap().plain_text(), later, "{name}");
        let (saved, reopened) = open(&session.save().unwrap());
        assert_eq!(
            saved.story(&reopened).unwrap().plain_text(),
            later,
            "{name}"
        );
    }
}

#[test]
fn a_format_inside_a_character_leaves_its_neighbours_alone() {
    let (session, story) = open(&deck());
    let context = EditCtx::local("test");
    session.format_text(&context, &story, 2, 3, &BOLD).unwrap();
    let line = &session.story(&story).unwrap().paragraphs[0];
    let runs = line
        .runs
        .iter()
        .map(|run| (run.text.as_str(), run.style.bold));
    let bold = runs.map(|(text, bold)| (text, bold == Some(true)));
    let expected = [("a", false), ("\u{1F642}", true), ("b", false)];
    assert_eq!(bold.collect::<Vec<_>>(), expected);
}
