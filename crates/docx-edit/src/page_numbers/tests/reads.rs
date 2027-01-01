//! What reads of a contents line give for its page number, which is one story unit.

use super::*;
use crate::structured::{ExportOptions, RevisionView};
use crate::{EditTextView, Loc, LocRange, NavDirection, NavUnit, OpError, TextView};

fn line(doc: &EditingDoc) -> String {
    doc.search_text("Intro", true, None).unwrap()[0]
        .para_id
        .clone()
}

fn found(doc: &EditingDoc, query: &str) -> Vec<(u32, u32, String)> {
    doc.search_text(query, true, None)
        .unwrap()
        .into_iter()
        .map(|found| (found.start, found.end, found.text))
        .collect()
}

#[test]
fn a_search_finds_whole_page_numbers_of_contents_lines() {
    let doc = seed(&linked(&["12"]));
    assert_eq!(found(&doc, "12"), [(6, 7, "12".to_owned())]);
    assert_eq!(found(&doc, "Intro\t12"), [(0, 7, "Intro\t12".to_owned())]);
    assert!(found(&doc, "1").is_empty());
    assert!(found(&doc, "2").is_empty());
    type_at(&doc, line_start(&doc, 1) + 7, " x");
    assert_eq!(found(&doc, "12 x"), [(6, 9, "12 x".to_owned())]);
    assert_eq!(found(&doc, "x"), [(8, 9, "x".to_owned())]);
    let paragraph = &doc.paragraphs(BODY).unwrap()[1];
    assert_eq!(
        (paragraph.text.as_str(), &paragraph.page_numbers[..]),
        ("Intro\t12 x", &[[6, 8]][..])
    );
}

#[test]
fn the_text_of_a_contents_line_holds_its_page_number() {
    let doc = seed(&linked(&["12"]));
    let para = line(&doc);
    let at = |offset| Loc::new(BODY, para.clone(), offset);
    let whole = LocRange {
        start: at(0),
        end: at(7),
    };
    assert_eq!(
        doc.text_between(&whole, TextView::Raw).unwrap(),
        "Intro\t12"
    );
    assert_eq!(
        doc.text_between(&whole, TextView::Vanilla).unwrap(),
        "Intro12"
    );
    let number = doc
        .resolve_search(BODY, None, "12", TextView::Vanilla)
        .unwrap();
    assert_eq!((number.start, number.end), (at(6), at(7)));
    assert!(matches!(
        doc.resolve_search(BODY, None, "2", TextView::Vanilla),
        Err(OpError::SearchNotFound(_))
    ));
    for unit in [NavUnit::Grapheme, NavUnit::Word] {
        assert_eq!(
            doc.nav_boundary(&at(6), unit, NavDirection::Next).unwrap(),
            at(7)
        );
        assert_eq!(
            doc.nav_boundary(&at(7), unit, NavDirection::Prev).unwrap(),
            at(6)
        );
    }
}

#[test]
fn the_markdown_of_a_contents_line_has_its_page_number_in_one_link() {
    let options = ExportOptions::new(RevisionView::Accepted);
    let read = seed(&linked(&["12"])).export_markdown(&options).unwrap();
    let line = "[**Intro**](#Entry0)[\t](#Entry0)[**12**](#Entry0)";
    let text = read.content.markdown;
    assert!(text.contains(line), "{text}");
}

#[test]
fn the_preview_of_a_deleted_contents_line_shows_its_page_number() {
    let doc = seed(&linked(&["12"]));
    let start = line_start(&doc, 1);
    doc.delete_range(
        &EditCtx::local("Ada", "2026-01-01T00:00:00Z").suggesting(),
        StoryRange::new(BODY, start, start + 7),
    )
    .unwrap();
    let previews: Vec<_> = doc
        .list_revisions()
        .unwrap()
        .into_iter()
        .map(|revision| revision.preview)
        .collect();
    assert_eq!(previews, ["Intro\t12"]);
    assert_eq!(found(&doc, "Intro\t12"), [(0, 7, "Intro\t12".to_owned())]);
}

#[test]
fn the_preview_of_a_deleted_contents_line_follows_its_page_number() {
    let alone = unlinked(&contents(&["12"], 1), false, false);
    for bytes in [linked(&["12"]), Package::new(&alone).bytes()] {
        let doc = seed(&bytes);
        let start = line_start(&doc, 1);
        doc.delete_range(
            &EditCtx::local("Ada", "2026-01-01T00:00:00Z").suggesting(),
            StoryRange::new(BODY, start, start + 7),
        )
        .unwrap();
        let preview = || doc.list_revisions().unwrap()[0].preview.clone();
        assert_eq!(preview(), "Intro\t12");
        assert_eq!(write(&doc, &["13"]), 1);
        assert_eq!(preview(), "Intro\t13");
    }
}

#[test]
fn the_preview_of_a_deleted_first_contents_line_reads_like_the_line() {
    let body = contents(&["12"], 1);
    for (name, body) in [
        ("in a link", body.replacen("</w:p><w:p>", "", 1)),
        ("a field of its own", unlinked(&body, false, true)),
        ("a simple field", unlinked(&body, true, true)),
    ] {
        let doc = seed(&Package::new(&body).bytes());
        doc.delete_range(
            &EditCtx::local("Ada", "2026-01-01T00:00:00Z").suggesting(),
            StoryRange::new(BODY, 0, line_start(&doc, 1) - 1),
        )
        .unwrap();
        let listed = doc.list_revisions().unwrap();
        let previews: Vec<_> = listed.iter().map(|listed| &listed.preview[..]).collect();
        assert_eq!(previews, ["Intro\t12"], "{name}");
    }
}

#[test]
fn a_selection_shows_its_page_numbers_and_the_texts_beside_it_keep_offsets() {
    let doc = seed(&linked(&["12", "345"]));
    let paragraphs = doc.paragraphs(BODY).unwrap();
    let read = |from: (usize, u32), to: (usize, u32)| {
        let at = |(index, offset): (usize, u32)| {
            Loc::new(BODY, paragraphs[index].para_id.clone(), offset)
        };
        let range = LocRange {
            start: at(from),
            end: at(to),
        };
        doc.selection_text(&range, EditTextView::Accepted).unwrap()
    };
    let number = read((1, 6), (1, 7));
    assert_eq!(number.selected_text, "12");
    assert_eq!(number.before, "Intro\t");
    assert_eq!(number.paragraph_text, "Intro\t\u{FFFC}");
    assert_eq!(read((1, 0), (1, 6)).selected_text, "Intro\t");
    assert_eq!(read((1, 0), (1, 6)).after, "\u{FFFC}");
    assert_eq!(read((1, 7), (1, 7)).before, "Intro\t\u{FFFC}");
    let lines = read((1, 3), (2, 7)).selected_text;
    assert!(
        lines.starts_with("ro\t12\n") && lines.ends_with("\t345"),
        "{lines:?}"
    );
}
