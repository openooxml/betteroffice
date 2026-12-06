//! Tracked changes are marked in the line as Word marks them: an insertion's words in the
//! revision color and underlined with one solid rule, a deletion's words in the revision color
//! and struck through. When the review metadata knows the change's author, the words, the rule
//! and the strike all take that author's color.

use docx_layout::display_list::{
    DecoKind, DisplayList, Primitive, RevisionKind, build_display_list_json,
};
use serde_json::{Value, json};

const INSERTED: &str = "June";
const DELETED: &str = "May";

/// One line holding a deleted run and an inserted run by `Ada`, with these comment authors.
fn display_list(authors: Value) -> DisplayList {
    let input = json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 9, "runs": [
                { "kind": "text", "text": DELETED, "pmStart": 1, "pmEnd": 4,
                  "isDeletion": true, "changeAuthor": "Ada", "changeDate": "2026", "changeRevisionId": 1 },
                { "kind": "text", "text": INSERTED, "pmStart": 4, "pmEnd": 8,
                  "isInsertion": true, "changeAuthor": "Ada", "changeDate": "2026", "changeRevisionId": 2 }
            ] },
            "measure": { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": 1, "tailChar": 4,
                  "width": 80.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
            ] }
        }],
        "options": {},
        "commentAuthors": authors,
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 9 }
            ] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    serde_json::from_str(&json).expect("valid display list")
}

/// The color the run holding `text` paints its words in.
fn words_color(dl: &DisplayList, text: &str) -> String {
    dl.pages[0]
        .primitives
        .iter()
        .find_map(|p| match p {
            Primitive::Text(t) if t.text == text => Some(t.color.clone()),
            Primitive::GlyphRun(g) if g.text == text => Some(g.color.clone()),
            _ => None,
        })
        .unwrap_or_else(|| panic!("no text primitive for {text:?}"))
}

/// The underline or strike drawn for the change of `kind`: its color, and whether it is broken.
fn rule(dl: &DisplayList, deco: DecoKind, kind: RevisionKind) -> (String, bool) {
    dl.pages[0]
        .primitives
        .iter()
        .find_map(|p| match p {
            Primitive::Decoration(d)
                if d.deco == deco && d.attrs.revision.as_ref().map(|r| r.kind) == Some(kind) =>
            {
                Some((d.color.clone(), d.dashed || d.dotted))
            }
            _ => None,
        })
        .unwrap_or_else(|| panic!("no {deco:?} decoration for the {kind:?} change"))
}

#[test]
fn an_insertion_is_marked_as_strongly_as_a_deletion() {
    let dl = display_list(json!([]));
    let inserted = words_color(&dl, INSERTED);
    let (underline, broken) = rule(&dl, DecoKind::Underline, RevisionKind::Ins);
    assert_ne!(
        inserted, "#000000",
        "an insertion's words are in the revision color, not black"
    );
    assert_eq!(
        underline, inserted,
        "an insertion's rule is in its words' color"
    );
    assert!(!broken, "an insertion is underlined with one solid rule");

    let deleted = words_color(&dl, DELETED);
    let (strike, broken) = rule(&dl, DecoKind::Strike, RevisionKind::Del);
    assert_ne!(
        deleted, "#000000",
        "a deletion's words are in the revision color"
    );
    assert_eq!(
        strike, deleted,
        "a deletion's strike is in its words' color"
    );
    assert!(!broken, "a deletion is struck with one solid rule");
}

#[test]
fn a_known_author_colors_each_change_words_rule_and_strike() {
    let dl = display_list(json!([{ "id": "reviewer-1", "name": "Ada", "color": "#123456" }]));
    assert_eq!(words_color(&dl, INSERTED), "#123456");
    assert_eq!(
        rule(&dl, DecoKind::Underline, RevisionKind::Ins).0,
        "#123456"
    );
    assert_eq!(words_color(&dl, DELETED), "#123456");
    assert_eq!(rule(&dl, DecoKind::Strike, RevisionKind::Del).0, "#123456");
}
