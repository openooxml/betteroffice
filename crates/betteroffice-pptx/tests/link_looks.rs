#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use betteroffice_pptx::{
    DisplayTextParagraph, DisplayTextRun, EditCtx, Presentation, Primitive, TextParagraphDraft,
    TextRunDraft, TextStyle, TextStylePatch,
};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const SECOND: &str = "ppt/slideLayouts/slideLayout2.xml";
const RED: &str = "#DD1122";
const SCHEME: &str = r#"<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>"#;
const OWN: &str = r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill>"#;
const TX: &str = r#"<a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}">
    <ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor"
    val="tx"/></a:ext></a:extLst>"#;

fn run(text: &str, kind: &str) -> String {
    if text.is_empty() {
        return String::new();
    }
    let fill = match kind {
        "own" | "tx" => OWN,
        "scheme" => SCHEME,
        "hidden" => "<a:uFill><a:noFill/></a:uFill>",
        _ => "",
    };
    let choice = if kind == "tx" { TX } else { "" };
    let link = if kind == "plain" {
        String::new()
    } else {
        format!(
            r#"<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide">
            {choice}</a:hlinkClick>"#
        )
    };
    format!(r#"<a:r><a:rPr>{fill}<a:latin typeface="Arial"/>{link}</a:rPr><a:t>{text}</a:t></a:r>"#)
}

fn deck(runs: &str) -> Vec<u8> {
    let shape = support::placeholder(2, "body", &format!("<a:p>{runs}</a:p>"), false)
        .replace(r#"<p:ph type="body"/>"#, "")
        .replace(
            "<p:spPr/>",
            r#"<p:spPr><a:xfrm><a:off x="0" y="0"/>
            <a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
        );
    let bytes = support::deck(&[(&shape, false)], "", "", "", Some(7));
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let mapping = r#"<p:clrMapOvr><a:overrideClrMapping tx1="lt1" hlink="accent1"/>
        </p:clrMapOvr></p:sldLayout>"#;
    for (path, xml) in parts.clone() {
        if path.starts_with("ppt/slideLayouts/") {
            let xml = String::from_utf8(xml)
                .unwrap()
                .replace("</p:sldLayout>", mapping);
            parts.push((path.replace("Layout1", "Layout2"), xml.into_bytes()));
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open(bytes: &[u8]) -> Presentation {
    let mut deck = Presentation::open(bytes).unwrap();
    for bold in [false, true] {
        deck.register_font("Arial", bold, false, FONT).unwrap();
    }
    deck
}

fn story(deck: &Presentation) -> String {
    deck.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone()
}

fn move_layout(deck: &Presentation) {
    let id = &deck.snapshot().unwrap().slides[0].id;
    deck.set_slide_layout(&EditCtx::local("test"), id, SECOND, &[])
        .unwrap();
}

fn paragraphs(deck: &Presentation) -> Vec<DisplayTextParagraph> {
    let slide = deck.render_slide(0).unwrap();
    for primitive in slide.display_list.primitives {
        if let Primitive::TextBox { paragraphs, .. } = primitive {
            return paragraphs;
        }
    }
    panic!("no text box");
}

fn drawn(deck: &Presentation) -> DisplayTextParagraph {
    let mut paragraphs = paragraphs(deck);
    assert_eq!(paragraphs.len(), 1);
    paragraphs.remove(0)
}

fn run_look(run: &DisplayTextRun) -> (&str, &str, bool) {
    (&run.text, &run.color, run.underline)
}

fn assert_look(paragraph: &DisplayTextParagraph, text: &str, color: &str, underline: bool) {
    assert_eq!(
        looks(paragraph),
        text.chars()
            .map(|ch| (ch, color, underline, false))
            .collect::<Vec<_>>()
    );
}

fn looks(paragraph: &DisplayTextParagraph) -> Vec<(char, &str, bool, bool)> {
    paragraph
        .runs
        .iter()
        .flat_map(|run| {
            run.text
                .chars()
                .map(move |ch| (ch, run.color.as_str(), run.underline, run.bold))
        })
        .collect()
}

const OPERATIONS: &[&str] = &[
    "none",
    "start",
    "middle",
    "end",
    "repeat",
    "more",
    "dear",
    "replace",
    "delete",
    "delete-before",
    "delete-the",
    "bold",
    "recolour",
    "part",
    "then-type",
    "plain",
    "undo",
    "layout",
];

fn edit(deck: &Presentation, op: &str, start: u32, end: u32) {
    let ctx = EditCtx::local("test");
    let id = story(deck);
    let insert = |at, text: &str| {
        let style = TextStyle {
            color: Some("#334455".into()),
            font_size_pt: Some(18.0),
            font_family: Some("Arial".into()),
            bold: Some(false),
            italic: Some(false),
            ..TextStyle::default()
        };
        deck.insert_text(&ctx, &id, at, text, &style).unwrap();
    };
    let delete = |a, b| {
        deck.delete_text(&ctx, &id, a, b).unwrap();
    };
    let format = |a, b| {
        let patch = TextStylePatch {
            bold: (op == "bold").then_some(true),
            color: (op != "bold").then(|| RED.to_owned()),
            ..TextStylePatch::default()
        };
        deck.format_text(&ctx, &id, a, b, &patch).unwrap();
    };
    match op {
        "none" => {}
        "start" => insert(start, "X"),
        "middle" => insert(start + 2, "X"),
        "end" => insert(end, "X"),
        "repeat" => insert(end, "s"),
        "more" => insert(end, " more"),
        "dear" => insert(start, "dear "),
        "replace" => {
            delete(start, end);
            insert(start, "help");
        }
        "delete" => delete(start + 1, start + 3),
        "delete-before" => delete(0, start),
        "delete-the" => delete(5, 9),
        "bold" | "recolour" => format(start, end),
        "part" => format(start + 1, start + 3),
        "then-type" => {
            format(start, end);
            insert(start + 2, "X");
        }
        "plain" => format(0, start),
        "undo" => {
            format(start, end);
            assert!(deck.undo());
        }
        "layout" => move_layout(deck),
        _ => unreachable!(),
    }
}

#[test]
fn link_looks_survive_save() {
    for kind in ["no-fill", "own", "scheme", "tx", "hidden"] {
        for (before, text, after, tail) in [
            ("", "docs", "", "plain"),
            ("", "docs", " now", "plain"),
            ("Read the ", "the docs", "", "plain"),
            ("See ", "docs", " now", "plain"),
            ("", "docs", " more", kind),
        ] {
            let start = before.len();
            let end = start + text.len();
            let last = run(after, tail).replace("nextslide", "previousslide");
            let runs = run(before, "plain") + &run(text, kind) + &last;
            let bytes = deck(&runs);
            for &op in OPERATIONS {
                if (matches!(op, "plain" | "delete-before") && start == 0)
                    || (op == "delete-the" && before != "Read the ")
                {
                    continue;
                }
                let row = format!("{op} {kind} {before:?} {text:?} {after:?}");
                let deck = open(&bytes);
                edit(&deck, op, start as u32, end as u32);
                let live = drawn(&deck);
                let saved = deck.save().unwrap();
                let (_, xml) = ooxml_opc::unzip_parts(&saved)
                    .unwrap()
                    .into_iter()
                    .find(|(path, _)| path == "ppt/slides/slide1.xml")
                    .unwrap();
                let xml = String::from_utf8(xml).unwrap();
                let links = xml.matches("<a:hlinkClick").count();
                let choices = xml.matches("hlinkClr").count();
                if kind == "tx" {
                    assert_eq!(choices, links, "{row}");
                } else {
                    assert_eq!(
                        choices > 0,
                        matches!(op, "recolour" | "part" | "then-type"),
                        "{row}"
                    );
                }
                if op == "none" {
                    assert_eq!(saved, bytes, "{row}");
                }
                let reopened = drawn(&open(&saved));
                let (a, b) = (looks(&live), looks(&reopened));
                let typed = match op {
                    "start" => start..start + 1,
                    "dear" => start..start + 5,
                    "end" | "repeat" => end..end + 1,
                    "more" => end..end + 5,
                    "replace" => start..start + 4,
                    _ => 0..0,
                };
                if op == "delete-the" && matches!(kind, "no-fill" | "hidden") {
                    assert_eq!(live.links[0].start, 5, "{row}");
                    assert_eq!(reopened.links[0].start, 9, "{row}");
                    assert_eq!(a[9..], b[9..], "{row}");
                } else if typed.is_empty() {
                    assert_eq!(live.links, reopened.links, "{row}");
                    assert_eq!(a, b, "{row}");
                } else {
                    assert_eq!(a.len(), b.len(), "{row}");
                    assert_eq!(a[..typed.start], b[..typed.start], "{row}");
                    assert_eq!(a[typed.end..], b[typed.end..], "{row}");
                }
                for (i, &(_, color, line, _)) in a.iter().enumerate() {
                    let linked = live
                        .links
                        .iter()
                        .any(|link| (link.start..link.end).contains(&(i as u32)));
                    if typed.contains(&i) {
                        assert!(!linked && !line, "{row} at {i}");
                    }
                    if op == "delete-the" && kind == "own" {
                        assert_eq!(line, i >= 5, "{row} at {i}");
                    }
                    if linked {
                        assert_eq!(line, kind != "hidden", "{row} at {i}");
                        let chosen = match op {
                            "recolour" => (start..end).contains(&i),
                            "part" => (start + 1..start + 3).contains(&i),
                            "then-type" => (start..end + 1).contains(&i),
                            _ => false,
                        };
                        if chosen {
                            let typed = op == "then-type" && i == start + 2;
                            assert_eq!(color, if typed { "#334455" } else { RED }, "{row} at {i}");
                        } else if kind != "tx" {
                            let theme = if op == "layout" { "#4472C4" } else { "#0563C1" };
                            assert_eq!(color, theme, "{row} at {i}");
                        }
                    }
                    if op == "plain" && i < start {
                        assert_eq!((color, b[i].1), (RED, RED), "{row} at {i}");
                    }
                }
            }
        }
    }
}

#[test]
fn joining_replaced_paragraphs_does_not_borrow_a_deleted_link() {
    let runs = [run("A", "plain"), run("B", "plain"), run("docs", "no-fill")].join("</a:p><a:p>");
    let deck = open(&deck(&runs));
    assert_look(&paragraphs(&deck)[2], "docs", "#0563C1", true);
    let ctx = EditCtx::local("test");
    let id = story(&deck);
    let snapshot = deck.snapshot().unwrap();
    let source = &snapshot.slides[0].shapes[0].text_stories[0];
    let drafts = ["A", "B"].map(|text| TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: vec![TextRunDraft {
            text: text.to_owned(),
            style: source.paragraphs[0].runs[0].style.clone(),
        }],
    });
    deck.set_story_paragraphs(&ctx, &id, &drafts).unwrap();
    deck.delete_paragraph_break(&ctx, &id, 1).unwrap();
    assert_look(&drawn(&deck), "AB", "#000000", false);
    assert_look(&drawn(&open(&deck.save().unwrap())), "AB", "#000000", false);
}

#[test]
fn typing_over_a_slide_number_keeps_the_live_link_style() {
    let runs = support::field("slidenum", "9") + &run("docs", "own");
    let deck = open(&deck(&runs));
    let before = drawn(&deck);
    assert_eq!(before.runs[0].text, "7");
    assert_eq!(run_look(&before.runs[1]), ("docs", "#0563C1", true));
    let ctx = EditCtx::local("test");
    let id = story(&deck);
    deck.delete_text(&ctx, &id, 0, 1).unwrap();
    deck.insert_text(&ctx, &id, 0, "X", &TextStyle::default())
        .unwrap();
    let paragraph = drawn(&deck);
    assert_eq!(paragraph.runs[0].text, "X");
    assert_eq!(run_look(&paragraph.runs[1]), ("docs", "#0563C1", true));
}

#[test]
fn deleting_a_link_leaves_its_twin_with_a_different_east_asian_font_plain() {
    let font = |kind, family| {
        let ea = format!(r#"<a:ea typeface="{family}"/>"#);
        run("docs", kind).replace("<a:rPr>", &format!("<a:rPr>{ea}"))
    };
    let runs = font("no-fill", "SimSun") + &font("plain", "Meiryo");
    let deck = open(&deck(&runs));
    let before = drawn(&deck);
    assert_eq!(run_look(&before.runs[0]), ("docs", "#0563C1", true));
    assert_eq!(run_look(&before.runs[1]), ("docs", "#000000", false));
    deck.delete_text(&EditCtx::local("test"), &story(&deck), 0, 4)
        .unwrap();
    assert_look(&drawn(&deck), "docs", "#000000", false);
}

#[test]
fn unmarked_replacement_preserves_the_source_link_and_hidden_underline() {
    let bytes = deck(&run("docs", "hidden"));
    let deck = open(&bytes);
    let ctx = EditCtx::local("test");
    let id = story(&deck);
    deck.delete_text(&ctx, &id, 0, 4).unwrap();
    deck.insert_text(&ctx, &id, 0, "plain", &TextStyle::default())
        .unwrap();
    let patch = TextStylePatch {
        underline: Some("sng".into()),
        ..Default::default()
    };
    deck.format_text(&ctx, &id, 0, 5, &patch).unwrap();
    let saved = deck.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let (_, part) = parts
        .iter()
        .find(|(path, _)| path == "ppt/slides/slide1.xml")
        .unwrap();
    let xml = std::str::from_utf8(part).unwrap();
    assert!(xml.contains("hlinkClick"));
    assert!(xml.contains("uFill"));
    assert!(xml.contains(r#"u="sng""#));
    assert_look(&drawn(&deck), "plain", "#000000", true);
    assert_look(&drawn(&open(&saved)), "plain", "#0563C1", false);
}

#[test]
fn empty_relationship_without_action_is_plain_and_preserved() {
    let runs =
        run("docs", "no-fill").replace(r#" action="ppaction://hlinkshowjump?jump=nextslide""#, "");
    let bytes = deck(&runs);
    let deck = open(&bytes);
    assert_look(&drawn(&deck), "docs", "#000000", false);
    assert_eq!(deck.save().unwrap(), bytes);
    let patch = TextStylePatch {
        bold: Some(true),
        ..Default::default()
    };
    deck.format_text(&EditCtx::local("test"), &story(&deck), 0, 4, &patch)
        .unwrap();
    let parts = ooxml_opc::unzip_parts(&deck.save().unwrap()).unwrap();
    let (_, part) = parts
        .iter()
        .find(|(path, _)| path == "ppt/slides/slide1.xml")
        .unwrap();
    assert!(
        std::str::from_utf8(part)
            .unwrap()
            .contains(r#"<a:hlinkClick r:id="""#)
    );
}

#[test]
fn joining_a_split_link_keeps_both_halves_linked() {
    let deck = open(&deck(&run("docs", "no-fill")));
    let ctx = EditCtx::local("test");
    let id = story(&deck);
    deck.insert_paragraph_break(&ctx, &id, 2).unwrap();
    let split = paragraphs(&deck);
    assert_look(&split[0], "do", "#0563C1", true);
    assert_look(&split[1], "cs", "#0563C1", true);
    let saved = paragraphs(&open(&deck.save().unwrap()));
    assert_look(&saved[0], "do", "#000000", false);
    assert_look(&saved[1], "cs", "#0563C1", true);
    deck.delete_paragraph_break(&ctx, &id, 2).unwrap();
    let live = drawn(&deck);
    assert_eq!(looks(&live).len(), 4);
    assert!(
        live.runs
            .iter()
            .all(|run| run.underline && run.color == "#0563C1")
    );
    let reopened = open(&deck.save().unwrap());
    assert!(drawn(&reopened).runs.iter().all(|run| run.underline));
}

#[test]
fn a_mixed_hebrew_run_in_a_left_to_right_paragraph_stays_whole() {
    let runs = run("שלום ", "plain") + &run("עולם", "no-fill");
    let paragraph = drawn(&open(&deck(&runs)));
    assert_eq!(paragraph.runs.len(), 1);
    assert_eq!(
        run_look(&paragraph.runs[0]),
        ("שלום עולם", "#000000", false)
    );
    let whole = drawn(&open(&deck(&run("שלום עולם", "no-fill"))));
    assert_eq!(run_look(&whole.runs[0]), ("שלום עולם", "#0563C1", true));
    let runs = run("שלום ", "no-fill") + &run("עולם", "no-fill");
    let linked = drawn(&open(&deck(&runs)));
    assert_eq!(linked.runs.len(), 1);
    assert_eq!(linked.runs[0].text, "שלום עולם");
    assert!(linked.runs[0].underline);
}

#[test]
fn a_link_inside_rtl_brackets_does_not_split_the_run() {
    let rtl = r#"<a:pPr rtl="1"/>"#;
    let runs = run("(", "plain") + &run("docs", "no-fill") + &run(")", "plain");
    let mixed = drawn(&open(&deck(&format!("{rtl}{runs}"))));
    assert_eq!(mixed.runs.len(), 1);
    assert_look(&mixed, "(docs)", "#000000", false);
    assert_eq!((mixed.links[0].start, mixed.links[0].end), (1, 5));
    let bytes = deck(&format!("{rtl}{runs}"));
    assert_eq!(open(&bytes).save().unwrap(), bytes);
    let runs = run("(docs)", "no-fill");
    let whole = drawn(&open(&deck(&format!("{rtl}{runs}"))));
    assert_eq!(whole.runs.len(), 1);
    assert_look(&whole, "(docs)", "#0563C1", true);
}

#[test]
fn inserted_slide_number_uses_the_new_layout_color_map() {
    let field = format!(
        r#"<a:fld id="{{00000000-0000-0000-0000-000000000001}}" type="slidenum">
        <a:rPr>{SCHEME}<a:latin typeface="Arial"/></a:rPr><a:t/></a:fld>"#
    );
    let deck = open(&deck(&field));
    move_layout(&deck);
    let paragraph = drawn(&deck);
    assert_eq!(looks(&paragraph), [('7', "#FFFFFF", false, false)]);
    let reopened = drawn(&open(&deck.save().unwrap()));
    assert_eq!(looks(&reopened), looks(&paragraph));
}
