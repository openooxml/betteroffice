//! Tracked changes are marked in the line as Word marks them: an insertion's words in the
//! revision color and underlined with one solid rule, a deletion's words in the revision color
//! and struck through. When the review metadata knows the change's author, the words, the rule
//! and the strike all take that author's color.

use docx_layout::display_list::{
    DecoKind, DisplayBorderStyle, DisplayList, Primitive, RevisionKind, build_display_list_json,
    build_display_list_json_with_fonts,
};
use ooxml_text::FontStore;
use serde_json::{Value, json};

const LIBERATION: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

const INSERTED: &str = "June";
const DELETED: &str = "May";
const ADA: &str = "#123456";

/// One line of `runs`, numbered from position 1, with these comment authors; in a registered
/// face, so its words are shaped glyph runs, when `shaped`.
fn line(mut runs: Value, authors: Value, shaped: bool) -> DisplayList {
    let mut at = 1;
    for run in runs.as_array_mut().unwrap() {
        let len = run["text"]
            .as_str()
            .map_or(1, |text| text.chars().count() as i64);
        run["pmStart"] = json!(at);
        run["pmEnd"] = json!(at + len);
        at += len;
        if shaped {
            run["fontFamily"] = json!("Liberation Sans");
            run["fontSize"] = json!(12.0);
        }
    }
    let tail = runs.as_array().unwrap().len() - 1;
    let tail_char = runs[tail]["text"]
        .as_str()
        .map_or(1, |text| text.chars().count());
    let mut input = json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": at + 1, "runs": runs,
                "attrs": { "tabs": [{ "val": "left", "pos": 3000, "leader": "dot" }] } },
            "measure": { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": tail, "tailChar": tail_char,
                  "width": 160.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
            ] }
        }],
        "options": {},
        "commentAuthors": authors,
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 300.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": at + 1 }
            ] }
        ] }
    });
    let json = if shaped {
        let mut fonts = FontStore::new();
        let font = fonts
            .register(LIBERATION.to_vec())
            .expect("fixture registers");
        input["fontChains"] = json!({ "liberation sans|0|0": [font.to_u32()] });
        build_display_list_json_with_fonts(&input.to_string(), &fonts)
    } else {
        build_display_list_json(&input.to_string())
    };
    serde_json::from_str(&json.expect("builds")).expect("valid display list")
}

/// A run of `kind` ("text" with `text`, or "tab") that `change` ("isInsertion" or "isDeletion")
/// marks as Ada's, with `extra` fields.
fn changed(kind: &str, text: &str, change: &str, extra: Value) -> Value {
    let mut run = json!({ "kind": kind, change: true, "changeAuthor": "Ada", "changeDate": "2026",
        "changeRevisionId": 5 });
    if kind == "text" {
        run["text"] = json!(text);
    } else {
        run["width"] = json!(40.0);
    }
    for (key, value) in extra.as_object().unwrap() {
        run[key] = value.clone();
    }
    run
}

/// Ada's deletion, then her insertion.
fn deleted_then_inserted() -> Value {
    json!([
        changed("text", DELETED, "isDeletion", json!({})),
        changed("text", INSERTED, "isInsertion", json!({}))
    ])
}

/// Comment authors that name Ada and her review color.
fn ada_is_known() -> Value {
    json!([{ "id": "reviewer-1", "name": "Ada", "color": ADA }])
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

/// The underlines drawn from document position `at`: each one's color and style.
fn underlines_at(dl: &DisplayList, at: i64) -> Vec<(String, Option<DisplayBorderStyle>)> {
    dl.pages[0]
        .primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Decoration(d)
                if d.deco == DecoKind::Underline && d.attrs.doc_start == Some(at) =>
            {
                Some((d.color.clone(), d.attrs.style))
            }
            _ => None,
        })
        .collect()
}

#[test]
fn an_insertion_is_marked_as_strongly_as_a_deletion() {
    let dl = line(deleted_then_inserted(), json!([]), false);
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
    let dl = line(deleted_then_inserted(), ada_is_known(), false);
    assert_eq!(words_color(&dl, INSERTED), ADA);
    assert_eq!(rule(&dl, DecoKind::Underline, RevisionKind::Ins).0, ADA);
    assert_eq!(words_color(&dl, DELETED), ADA);
    assert_eq!(rule(&dl, DecoKind::Strike, RevisionKind::Del).0, ADA);
}

#[test]
fn an_inserted_runs_own_underline_keeps_its_style_and_named_color() {
    let named = json!({ "underline": { "style": "double", "color": "#ff0000" } });
    let runs = json!([
        changed("text", "Named", "isInsertion", named),
        changed("text", "Auto", "isInsertion", json!({ "underline": true }))
    ]);
    let dl = line(runs, json!([]), false);
    // one rule under each run: its own underline, and no insertion rule beside it.
    assert_eq!(
        underlines_at(&dl, 1),
        [("#ff0000".to_owned(), Some(DisplayBorderStyle::Double))]
    );
    assert_eq!(
        underlines_at(&dl, 6),
        [(words_color(&dl, "Auto"), Some(DisplayBorderStyle::Solid))]
    );
}

#[test]
fn a_known_author_colors_shaped_words_too() {
    let dl = line(deleted_then_inserted(), ada_is_known(), true);
    let shaped: Vec<(String, String)> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::GlyphRun(g) => Some((g.text.to_string(), g.color.to_string())),
            _ => None,
        })
        .collect();
    assert_eq!(
        shaped,
        [
            (DELETED.to_owned(), ADA.to_owned()),
            (INSERTED.to_owned(), ADA.to_owned())
        ]
    );
}

#[test]
fn a_known_author_colors_a_changed_tab_leader_and_underline_as_its_words() {
    for change in ["isInsertion", "isDeletion"] {
        // an underlined tab whose dot leader is drawn as a rule, or as the glyphs a browser
        // measured.
        for glyphs in [
            json!({}),
            json!({ "leaderGlyphs": { "glyph": ".", "count": 3, "advance": 5.0 } }),
        ] {
            let mut tab = changed("tab", "", change, glyphs.clone());
            tab["underline"] = json!(true);
            let runs = json!([
                changed("text", "June", change, json!({})),
                tab,
                changed("text", "July", change, json!({}))
            ]);
            let dl = line(runs, ada_is_known(), false);
            assert_eq!(words_color(&dl, "June"), ADA, "{change}");
            let leader: Vec<(String, Option<String>)> = dl.pages[0]
                .primitives
                .iter()
                .filter_map(|p| match p {
                    Primitive::Decoration(d) if d.dotted => Some((d.color.clone(), None)),
                    Primitive::Text(t) if t.attrs.leader_glyphs.is_some() => Some((
                        t.color.clone(),
                        t.attrs.leader_glyphs.as_ref().unwrap().color.clone(),
                    )),
                    _ => None,
                })
                .collect();
            let painted = if glyphs["leaderGlyphs"].is_null() {
                (ADA.to_owned(), None)
            } else {
                (ADA.to_owned(), Some(ADA.to_owned()))
            };
            assert_eq!(leader, [painted], "{change} {glyphs}");

            // the tab follows "June", at 5; its leader's rule there has no style.
            let solid = Some(DisplayBorderStyle::Solid);
            let tab_underline: Vec<_> = underlines_at(&dl, 5)
                .into_iter()
                .filter(|(_, style)| *style == solid)
                .collect();
            assert_eq!(
                tab_underline,
                [(ADA.to_owned(), solid)],
                "{change} {glyphs}"
            );
        }
    }
}

#[test]
fn a_format_change_keeps_its_words_own_color() {
    let format = json!({ "author": "Ada", "date": "2026", "revisionId": "3", "kind": "format" });
    let runs = json!([{ "kind": "text", "text": "Bold", "color": "#445566",
        "formatChange": format }]);
    for shaped in [false, true] {
        let dl = line(runs.clone(), ada_is_known(), shaped);
        assert_eq!(words_color(&dl, "Bold"), "#445566", "shaped: {shaped}");
    }
}

#[test]
fn an_insertion_colors_words_that_have_their_own_color_or_a_link() {
    let link = json!({ "hyperlink": { "href": "https://example.com" } });
    let runs = json!([
        changed("text", "Plain", "isInsertion", json!({})),
        changed("text", "Own", "isInsertion", json!({ "color": "#445566" })),
        changed("text", "Link", "isInsertion", link)
    ]);
    let dl = line(runs, json!([]), false);
    let inserted = words_color(&dl, "Plain");
    assert_ne!(inserted, "#000000");
    assert_eq!(words_color(&dl, "Own"), inserted);
    assert_eq!(words_color(&dl, "Link"), inserted);
}
