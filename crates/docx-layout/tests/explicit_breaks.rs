use docx_layout::display_list::{DisplayList, build_display_list_json};
use docx_layout::hit::{VerticalDirection, caret_rect, hit_test, vertical_move};
use serde_json::{Value, json};

/// A paragraph fragment showing lines `[from_line, to_line)` at column `x`.
fn fragment(from_line: usize, to_line: usize, x: u32) -> Value {
    json!({
        "kind": "paragraph",
        "blockId": "breaks",
        "x": x,
        "y": 20,
        "width": 120,
        "height": 20 * (to_line - from_line),
        "fromLine": from_line,
        "toLine": to_line,
        "pmStart": 0,
        "pmEnd": 14
    })
}

fn page(fragments: Vec<Value>) -> Value {
    json!({
        "number": 1,
        "size": { "w": 300, "h": 400 },
        "margins": { "top": 20, "right": 20, "bottom": 20, "left": 20 },
        "fragments": fragments
    })
}

/// "Ab", two line breaks, "Cd", a tab and "Ef gh" soft-wrapped after "Ef ",
/// laid out as `pages`.
fn display(pages: Vec<Value>) -> Value {
    let line = |head: (usize, usize), tail: (usize, usize)| {
        json!({
            "headRun": head.0, "headChar": head.1, "tailRun": tail.0, "tailChar": tail.1,
            "width": 60, "ascent": 14, "descent": 4, "lineHeight": 20
        })
    };
    let input = json!({
        "contractVersion": 1,
        "measured": [{
            "block": {
                "kind": "paragraph",
                "id": "breaks",
                "runs": [
                    { "kind": "text", "text": "Ab", "pmStart": 1, "pmEnd": 3 },
                    { "kind": "lineBreak", "pmStart": 3, "pmEnd": 4 },
                    { "kind": "lineBreak", "pmStart": 4, "pmEnd": 5 },
                    { "kind": "text", "text": "Cd", "pmStart": 5, "pmEnd": 7 },
                    { "kind": "tab", "pmStart": 7, "pmEnd": 8, "width": 20 },
                    { "kind": "text", "text": "Ef gh", "pmStart": 8, "pmEnd": 13 }
                ],
                "pmStart": 0,
                "pmEnd": 14
            },
            "measure": {
                "kind": "paragraph",
                "totalHeight": 80,
                "lines": [
                    line((0, 0), (1, 0)),
                    line((2, 0), (2, 0)),
                    line((3, 0), (5, 3)),
                    line((5, 3), (5, 5))
                ]
            }
        }],
        "options": {},
        "layout": { "pages": pages }
    });
    serde_json::from_str(&build_display_list_json(&input.to_string()).expect("display list builds"))
        .expect("valid display JSON")
}

/// `(docStart, "before" | "after", separator)` for every marked primitive of `page`.
fn marked(output: &Value, page: usize) -> Vec<(i64, &'static str, String)> {
    let mut out = Vec::new();
    for primitive in output["pages"][page]["primitives"]
        .as_array()
        .expect("primitive array")
    {
        let Some(start) = primitive["docStart"].as_i64() else {
            continue;
        };
        for (key, side) in [("separatorBefore", "before"), ("separatorAfter", "after")] {
            if let Some(separator) = primitive.get(key).and_then(Value::as_str) {
                out.push((start, side, separator.to_owned()));
            }
        }
    }
    out
}

#[test]
fn explicit_breaks_and_tabs_mark_the_next_text_but_soft_wraps_do_not() {
    let output = display(vec![page(vec![fragment(0, 4, 20)])]);
    let texts: Vec<(i64, &str)> = output["pages"][0]["primitives"]
        .as_array()
        .expect("primitive array")
        .iter()
        .filter(|primitive| primitive["kind"] == "text" || primitive["kind"] == "glyphRun")
        .filter_map(|primitive| {
            Some((primitive["docStart"].as_i64()?, primitive["text"].as_str()?))
        })
        .collect();
    assert!(
        texts
            .iter()
            .any(|&(start, text)| start == 11 && text.starts_with('g')),
        "{texts:?}"
    );
    assert_eq!(
        marked(&output, 0),
        vec![
            (5, "before", "\n\n".to_owned()),
            (8, "before", "\t".to_owned())
        ]
    );
}

#[test]
fn breaks_that_end_a_fragment_read_after_its_last_text_on_that_page_only() {
    let output = display(vec![
        page(vec![fragment(0, 2, 20)]),
        page(vec![fragment(2, 4, 20)]),
    ]);
    assert_eq!(marked(&output, 0), vec![(4, "after", "\n\n".to_owned())]);
    assert_eq!(marked(&output, 1), vec![(8, "before", "\t".to_owned())]);
}

#[test]
fn a_paragraph_continued_in_the_next_column_keeps_its_break_between_the_columns() {
    let output = display(vec![page(vec![fragment(0, 2, 20), fragment(2, 4, 160)])]);
    assert_eq!(
        marked(&output, 0),
        vec![
            (4, "after", "\n\n".to_owned()),
            (8, "before", "\t".to_owned())
        ]
    );
}

/// `text` and `breaks` line breaks that end its paragraph, above a paragraph "Cd".
/// `edge` positions follow the last break, as where a content control closes.
fn closed_by_breaks(text: &str, breaks: usize, edge: usize) -> DisplayList {
    let first = 1 + text.len();
    let end = first + breaks + edge;
    let mut runs = Vec::new();
    if !text.is_empty() {
        runs.push(json!({ "kind": "text", "text": text, "pmStart": 1, "pmEnd": first }));
    }
    let head = runs.len();
    runs.extend(
        (first..first + breaks)
            .map(|at| json!({ "kind": "lineBreak", "pmStart": at, "pmEnd": at + 1 })),
    );
    let line = |head: usize, tail: usize, tail_char: usize| {
        json!({
            "headRun": head, "headChar": 0, "tailRun": tail, "tailChar": tail_char,
            "width": 20, "ascent": 14, "descent": 4, "lineHeight": 20
        })
    };
    let mut lines = vec![line(0, head, 0)];
    lines.extend((head + 1..=head + breaks).map(|run| line(run, run, 0)));
    let input = json!({
        "contractVersion": 1,
        "measured": [
            {
                "block": { "kind": "paragraph", "id": "broken", "runs": runs, "pmStart": 0, "pmEnd": end + 1 },
                "measure": { "kind": "paragraph", "totalHeight": 20 * lines.len(), "lines": lines }
            },
            {
                "block": {
                    "kind": "paragraph", "id": "next",
                    "runs": [{ "kind": "text", "text": "Cd", "pmStart": end + 2, "pmEnd": end + 4 }],
                    "pmStart": end + 1, "pmEnd": end + 5
                },
                "measure": { "kind": "paragraph", "totalHeight": 20, "lines": [line(0, 0, 2)] }
            }
        ],
        "options": {},
        "layout": { "pages": [page(vec![
            json!({
                "kind": "paragraph", "blockId": "broken", "x": 20, "y": 20, "width": 120,
                "height": 20 * lines.len(), "fromLine": 0, "toLine": lines.len(), "pmStart": 0, "pmEnd": end + 1
            }),
            json!({
                "kind": "paragraph", "blockId": "next", "x": 20, "y": 20 + 20 * lines.len(), "width": 120,
                "height": 20, "fromLine": 0, "toLine": 1, "pmStart": end + 1, "pmEnd": end + 5
            })
        ])] }
    });
    serde_json::from_str(&build_display_list_json(&input.to_string()).expect("display list builds"))
        .expect("valid display list")
}

#[test]
fn the_empty_line_after_a_closing_break_holds_the_end_of_the_paragraph() {
    for (text, breaks, edge, end) in [
        ("Ab", 1, 0, 4),
        ("Ab", 3, 0, 6),
        ("Ab", 1, 1, 5),
        ("", 1, 0, 2),
    ] {
        let display = closed_by_breaks(text, breaks, edge);
        let caret = |position| {
            caret_rect(&display, position)
                .unwrap_or_else(|| panic!("{text:?}, {breaks} breaks: no caret at {position}"))
        };
        let last = caret(end);
        assert_eq!(last.y - caret(1).y, 20.0 * breaks as f64);
        assert_eq!(
            hit_test(&display, 0, 100.0, last.y + last.height / 2.0),
            Some(end)
        );
        let step =
            |from, direction| vertical_move(&display, from, direction, None).map(|to| to.position);
        assert_eq!(step(end, VerticalDirection::Down), Some(end + 2));
        assert_eq!(step(end + 2, VerticalDirection::Up), Some(end));
    }
}
