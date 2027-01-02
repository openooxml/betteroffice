//! Clicks, caret, selection and line movement in table cells with a text direction, checked
//! against where the painters put each letter.

use docx_layout::display_list::{DisplayList, DocAttrs, Primitive};
use docx_layout::hit::{
    CaretRect, RangeRect, RangeRectIndex, RangeRectPages, RegionScope, VerticalDirection,
    caret_rect, hit_test, hit_test_regions, range_rects, range_rects_in_region, vertical_move,
};
use docx_layout::measure_blocks::{MeasurementConfig, measure_blocks};
use docx_layout::types::{Input, LayoutBlock, LayoutOptions, MeasuredBlock};
use serde_json::{Value, json};
use std::collections::BTreeMap;

const DIRECTIONS: [Option<&str>; 3] = [None, Some("btLr"), Some("tbRl")];
const TURNED: [Option<&str>; 2] = [Some("btLr"), Some("tbRl")];
/// The runs of [`page`].
const TEXTS: [&str; 9] = [
    "abcde",
    "fghij",
    "klmnopqrst",
    "uvw",
    "one",
    "two",
    "xyz",
    "three",
    "below the table",
];

/// Paragraphs of runs, numbered on from `at`.
fn paragraphs(at: &mut i64, texts: &[&[&str]]) -> Value {
    texts
        .iter()
        .map(|runs| {
            let start = *at;
            *at += 1;
            let runs: Vec<Value> = runs
                .iter()
                .map(|text| {
                    let from = *at;
                    *at += text.len() as i64;
                    json!({"kind": "text", "text": text, "fontFamily": "Liberation Sans",
                        "fontSize": 12, "bold": from % 2 == 0, "pmStart": from, "pmEnd": *at})
                })
                .collect();
            *at += 1;
            json!({"kind": "paragraph", "id": format!("p{start}"), "paraId": format!("p{start}"),
                "pmStart": start, "pmEnd": *at, "runs": runs})
        })
        .collect()
}

/// Two rows of a turned and an upright cell, then a paragraph, painted with glyphs.
fn page(direction: Option<&str>) -> DisplayList {
    page_painted(direction, true)
}

/// Without `glyphs` the list holds text for the browser to shape.
fn page_painted(direction: Option<&str>, glyphs: bool) -> DisplayList {
    let mut at = 3;
    let mut cell = |id: &str, texts: &[&[&str]], direction: Option<&str>| {
        let mut cell = json!({"id": id, "blocks": paragraphs(&mut at, texts),
            "padding": {"left": 4, "right": 4, "top": 4, "bottom": 4}});
        if let Some(direction) = direction {
            cell["textDirection"] = json!(direction);
        }
        at += 2;
        cell
    };
    let rows = json!([
        {"id": "r0", "height": 160, "heightRule": "exact", "cells": [
            cell("a", &[&["abcde", "fghij"], &["klmnopqrst"], &["uvw"]], direction),
            cell("b", &[&["one"], &["two"]], None)]},
        {"id": "r1", "height": 60, "heightRule": "exact", "cells": [
            cell("c", &[&["xyz"]], direction),
            cell("d", &[&["three"]], None)]},
    ]);
    let mut blocks =
        vec![json!({"kind": "table", "id": "table", "columnWidths": [160, 120], "rows": rows})];
    at += 4;
    blocks.extend(
        paragraphs(&mut at, &[&["below the table"]])
            .as_array()
            .unwrap()
            .clone(),
    );
    painted(blocks, glyphs)
}

fn painted(blocks: Vec<Value>, glyphs: bool) -> DisplayList {
    let font = docx_layout::register_measure_font(include_bytes!(
        "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
    ))
    .unwrap();
    let korean = docx_layout::register_measure_font(include_bytes!(
        "../../ooxml-text/tests/fonts/NotoSansKR-Subset.otf"
    ))
    .unwrap();
    let config = MeasurementConfig {
        font_chains: BTreeMap::from([
            ("liberation sans|0|0".to_owned(), vec![font, korean]),
            ("liberation sans|1|0".to_owned(), vec![font, korean]),
        ]),
        defaults: json!({"fontFamily": "Liberation Sans", "fontSize": 12}),
        authoritative_shaping: true,
        ..MeasurementConfig::default()
    };
    let mut blocks: Vec<LayoutBlock> = serde_json::from_value(Value::Array(blocks)).unwrap();
    let measured = measure_blocks(&mut blocks, 400.0, &config).unwrap();
    let mut input = Input {
        measured: blocks
            .into_iter()
            .zip(measured)
            .map(|(block, measure)| MeasuredBlock { block, measure })
            .collect(),
        options: LayoutOptions::default(),
    };
    let layout = docx_layout::compute_layout_input(&mut input).unwrap();
    let extras = if glyphs {
        json!({"fontChains": config.font_chains})
    } else {
        json!({})
    };
    docx_layout::build_display_list_value_from_resident(&input, &layout, &extras.to_string())
        .unwrap()
}

/// One painted letter: its position and the page points of its two edges and its middle, at
/// half the height the painters turn the run about.
#[derive(Clone, Copy, Debug)]
struct Letter {
    position: i64,
    start: (f64, f64),
    middle: (f64, f64),
    end: (f64, f64),
    size: f64,
}

/// The painted letters of each text. The list may hold a text in several pieces.
fn letters(list: &DisplayList) -> BTreeMap<&'static str, Vec<Letter>> {
    let mut all = Vec::new();
    for primitive in &list.pages[0].primitives {
        let Primitive::GlyphRun(run) = primitive else {
            assert!(!matches!(primitive, Primitive::Text(text) if !text.text.is_empty()));
            continue;
        };
        let (first, last) = (run.glyphs.first().unwrap(), run.glyphs.last().unwrap());
        let center = (
            (first.x + last.x + last.advance) / 2.0,
            first.y - run.size * 0.2,
        );
        let degrees = run
            .rotation_deg
            .as_ref()
            .map_or(0.0, |deg| deg.as_f64().unwrap());
        let (sin, cos) = degrees.to_radians().sin_cos();
        let painted = |x: f64| {
            let dx = x - center.0;
            (center.0 + cos * dx, center.1 + sin * dx)
        };
        let attrs: &DocAttrs = &run.attrs;
        all.extend(run.glyphs.iter().map(|glyph| {
            let letter = Letter {
                position: attrs.doc_start.unwrap() + i64::from(glyph.cluster),
                start: painted(glyph.x),
                middle: painted(glyph.x + glyph.advance * 0.3),
                end: painted(glyph.x + glyph.advance),
                size: run.size,
            };
            (
                char::from(run.text.as_bytes()[glyph.cluster as usize]),
                letter,
            )
        }));
    }
    all.sort_by_key(|(_, letter)| letter.position);
    let painted: String = all.iter().map(|(char, _)| char).collect();
    TEXTS
        .into_iter()
        .map(|text| {
            let at = painted.find(text).unwrap();
            let letters = all[at..at + text.len()].iter().map(|(_, letter)| *letter);
            (text, letters.collect())
        })
        .collect()
}

fn near(actual: (f64, f64), expected: (f64, f64)) -> bool {
    (actual.0 - expected.0).abs() < 0.01 && (actual.1 - expected.1).abs() < 0.01
}

/// The ends of the painted caret line.
fn caret_ends(caret: &CaretRect) -> [(f64, f64); 2] {
    match caret.width {
        Some(width) => [(caret.x, caret.y), (caret.x + width, caret.y)],
        None => [(caret.x, caret.y), (caret.x, caret.y + caret.height)],
    }
}

fn contains(rect: &RangeRect, point: (f64, f64)) -> bool {
    point.0 >= rect.x - 0.01
        && point.0 <= rect.x + rect.width + 0.01
        && point.1 >= rect.y - 0.01
        && point.1 <= rect.y + rect.height + 0.01
}

#[test]
fn a_click_on_a_letter_puts_the_caret_at_it() {
    for direction in DIRECTIONS {
        let list = page(direction);
        for letter in letters(&list).values().flatten() {
            let (x, y) = letter.middle;
            assert_eq!(
                hit_test(&list, 0, x, y),
                Some(letter.position),
                "{direction:?} {letter:?}"
            );
            let region = hit_test_regions(&list, 0, x, y).unwrap();
            assert_eq!(
                region.pos,
                Some(letter.position),
                "{direction:?} {letter:?}"
            );
        }
    }
}

#[test]
fn the_caret_stands_across_the_line_at_its_letter() {
    for direction in DIRECTIONS {
        let list = page(direction);
        for (text, letters) in letters(&list) {
            let turned =
                direction.is_some() && !["one", "two", "three", "below the table"].contains(&text);
            let after = letters
                .last()
                .map(|letter| (letter.position + 1, letter.end));
            // "abcde" ends inside its line, where the next run answers with the same place.
            for (position, edge) in letters.iter().map(|l| (l.position, l.start)).chain(after) {
                let caret = caret_rect(&list, position).unwrap();
                assert_eq!(caret.width.is_some(), turned, "{direction:?} {text}");
                let [a, b] = caret_ends(&caret);
                let length = letters[0].size * 1.25;
                if turned {
                    assert!(
                        (a.1 - edge.1).abs() < 0.01 && (b.0 - a.0 - length).abs() < 0.01,
                        "{direction:?} {text} {position} {caret:?} {edge:?}"
                    );
                    assert!(a.0 < edge.0 && edge.0 < b.0, "{caret:?} {edge:?}");
                    assert_eq!(caret.height, length / 2.0);
                } else {
                    assert!(
                        (a.0 - edge.0).abs() < 0.01 && (b.1 - a.1 - length).abs() < 0.01,
                        "{direction:?} {text} {position} {caret:?} {edge:?}"
                    );
                }
            }
        }
    }
}

#[test]
fn a_selection_covers_its_letters_with_one_box_per_line() {
    for direction in DIRECTIONS {
        let list = page(direction);
        let letters = letters(&list);
        let turn = match direction {
            Some("btLr") => Some(-90.0),
            Some(_) => Some(90.0),
            None => None,
        };
        let line: Vec<Letter> = [&letters["abcde"][..], &letters["fghij"][..]].concat();
        for (from, to) in [(0, 9), (2, 7), (6, 6)] {
            let picked = &line[from..=to];
            let (start, end) = (picked[0].position, picked[picked.len() - 1].position + 1);
            let rects = range_rects(&list, start, end);
            let [rect] = &rects[..] else {
                panic!("{direction:?} {rects:?}");
            };
            assert_eq!(rect.rotation_deg, turn);
            let length = (picked[0].start.0 - picked[picked.len() - 1].end.0)
                .hypot(picked[0].start.1 - picked[picked.len() - 1].end.1);
            let (along, across) = if turn.is_some() {
                (rect.height, rect.width)
            } else {
                (rect.width, rect.height)
            };
            assert!(
                (along - length).abs() < 0.01 && (across - line[0].size * 1.25).abs() < 0.01,
                "{direction:?} {rect:?}"
            );
            assert!(
                picked
                    .iter()
                    .all(|l| contains(rect, l.start) && contains(rect, l.end))
            );
            for other in letters["klmnopqrst"].iter().chain(&letters["one"]) {
                assert!(
                    !contains(rect, other.middle),
                    "{direction:?} {rect:?} {other:?}"
                );
            }
        }
        // The whole table in reading order, upright lines first.
        let all = range_rects(&list, 0, letters["three"][4].position + 1);
        assert_eq!(all.len(), 7, "{direction:?} {all:?}");
        let turns: Vec<_> = all.iter().map(|rect| rect.rotation_deg).collect();
        let upright = if turn.is_some() { 3 } else { 7 };
        assert!(
            turns[..upright].iter().all(Option::is_none)
                && turns[upright..].iter().all(|t| *t == turn)
        );
    }
}

#[test]
fn every_range_query_answers_the_same_boxes() {
    let mut kept = RangeRectPages::default();
    // The same document with its cells turned between the queries.
    for direction in DIRECTIONS.into_iter().chain(DIRECTIONS.into_iter().rev()) {
        let list = page(direction);
        let end = letters(&list)["below the table"][14].position + 1;
        let ranges: Vec<(i64, i64)> = (0..end)
            .flat_map(|from| [(from, from + 1), (from, from + 9), (from, end)])
            .collect();
        let index = RangeRectIndex::new(&list.pages[0].primitives, 0);
        let pages = kept.rects(&list.pages, &ranges);
        for (&(from, to), pages) in ranges.iter().zip(&pages) {
            let expected = range_rects(&list, from, to);
            assert_eq!(
                index.rects(from, to),
                expected,
                "{direction:?} {from}..{to}"
            );
            assert_eq!(pages, &expected, "{direction:?} {from}..{to}");
            assert_eq!(
                range_rects_in_region(&list, RegionScope::Body, from, to),
                expected
            );
        }
    }
}

/// A cell with one field of Hebrew letters and a number, which is painted in two pieces.
fn field_page(direction: Option<&str>, rtl: bool, percent: f64) -> DisplayList {
    let mut cell = json!({"id": "a", "padding": {"left": 4, "right": 4, "top": 4, "bottom": 4},
        "blocks": [{"kind": "paragraph", "id": "p", "paraId": "p", "pmStart": 3, "pmEnd": 6,
            "attrs": {"bidi": rtl}, "runs": [{"kind": "field", "fieldType": "OTHER",
                "fallback": "אבג 12", "fontFamily": "Liberation Sans", "fontSize": 12,
                "horizontalScale": percent, "pmStart": 4, "pmEnd": 5}]}]});
    if let Some(direction) = direction {
        cell["textDirection"] = json!(direction);
    }
    let rows = json!([{"id": "r", "height": 160, "heightRule": "exact", "cells": [cell]}]);
    painted(
        vec![json!({"kind": "table", "id": "table", "columnWidths": [160], "rows": rows})],
        true,
    )
}

#[test]
fn a_field_in_both_directions_is_one_box_in_a_turned_cell() {
    for direction in DIRECTIONS {
        for (rtl, percent) in [
            (true, 100.0),
            (false, 100.0),
            (true, 50.0),
            (false, 50.0),
            (true, 200.0),
        ] {
            let case = format!("{direction:?} rtl {rtl} {percent}");
            let list = field_page(direction, rtl, percent);
            let degrees: f64 = match direction {
                Some("btLr") => -90.0,
                Some(_) => 90.0,
                None => 0.0,
            };
            let (sin, cos) = degrees.to_radians().sin_cos();
            // How far along the line a page point lies.
            let along = |(x, y): (f64, f64)| cos * x + sin * y;
            let mut ends = Vec::new();
            for primitive in &list.pages[0].primitives {
                let Primitive::GlyphRun(run) = primitive else {
                    continue;
                };
                let turned = run.rotation_deg.as_ref().and_then(|deg| deg.as_f64());
                assert_eq!(turned.unwrap_or(0.0), degrees, "{case}");
                let glyphs = || run.glyphs.iter();
                let left = glyphs().map(|glyph| glyph.x).fold(f64::MAX, f64::min);
                let right = glyphs().map(|glyph| glyph.x + glyph.advance);
                let width = right.fold(f64::MIN, f64::max) - left;
                let center = (left + width / 2.0, run.glyphs[0].y - run.size * 0.2);
                for end in [0.0, width * percent / 100.0] {
                    let from_center = end - width / 2.0;
                    ends.push((center.0 + cos * from_center, center.1 + sin * from_center));
                }
            }
            assert_eq!(ends.len(), 4, "{case}");
            ends.sort_by(|a, b| along(*a).total_cmp(&along(*b)));
            let (first, last) = (ends[0], ends[3]);
            let (start, end) = if rtl { (last, first) } else { (first, last) };
            for (position, edge) in [(4, start), (5, end)] {
                let caret = caret_rect(&list, position).unwrap();
                let [a, b] = caret_ends(&caret);
                assert_eq!(caret.width.is_some(), direction.is_some(), "{case}");
                assert!(
                    (along(a) - along(edge)).abs() < 0.01 && (along(b) - along(edge)).abs() < 0.01,
                    "{case} {position} {caret:?} {edge:?}"
                );
            }
            for share in [0.05, 0.3, 0.45, 0.55, 0.7, 0.95] {
                let (x, y) = (
                    start.0 + (end.0 - start.0) * share,
                    start.1 + (end.1 - start.1) * share,
                );
                let expected = Some(if share < 0.5 { 4 } else { 5 });
                assert_eq!(hit_test(&list, 0, x, y), expected, "{case} {share}");
                let region = hit_test_regions(&list, 0, x, y).unwrap();
                assert_eq!(region.pos, expected, "{case} {share}");
            }
            let rects = range_rects(&list, 4, 5);
            let [rect] = &rects[..] else {
                panic!("{case} {rects:?}");
            };
            assert_eq!(rect.rotation_deg.unwrap_or(0.0), degrees, "{case}");
            assert!(contains(rect, first) && contains(rect, last), "{case}");
            let length = if direction.is_some() {
                rect.height
            } else {
                rect.width
            };
            assert!(
                (length - (along(last) - along(first))).abs() < 0.01,
                "{case}"
            );
            let index = RangeRectIndex::new(&list.pages[0].primitives, 0);
            assert_eq!(index.rects(4, 5), rects, "{case}");
            let mut kept = RangeRectPages::default();
            for _ in 0..2 {
                assert_eq!(kept.rects(&list.pages, &[(4, 5)])[0], rects, "{case}");
            }
        }
    }
}

#[test]
fn a_click_in_the_free_space_of_a_turned_cell_takes_its_nearest_line() {
    for direction in TURNED {
        let list = page(direction);
        let letters = letters(&list);
        for text in ["klmnopqrst", "uvw", "xyz"] {
            let line = &letters[text];
            let (first, last) = (line[0], line[line.len() - 1]);
            let step = (last.end.1 - first.start.1).signum();
            let beyond = (last.end.0, last.end.1 + step * 9.0);
            assert_eq!(
                hit_test(&list, 0, beyond.0, beyond.1),
                Some(last.position + 1),
                "{direction:?} {text}"
            );
        }
        // Far beside the last line, at the height of its second letter.
        let second = letters["uvw"][1];
        let away = if direction == Some("btLr") {
            60.0
        } else {
            -60.0
        };
        assert_eq!(
            hit_test(&list, 0, second.middle.0 + away, second.middle.1),
            Some(second.position),
            "{direction:?}"
        );
    }
}

#[test]
fn a_click_outside_a_turned_cell_stays_out_of_it() {
    for direction in TURNED {
        let list = page(direction);
        let letters = letters(&list);
        let below = &letters["below the table"];
        let turned = [
            &letters["abcde"],
            &letters["klmnopqrst"],
            &letters["uvw"],
            &letters["xyz"],
        ];
        for line in turned {
            // Below the paragraph, under the turned line.
            let hit = hit_test(&list, 0, line[0].start.0, below[0].start.1 + 40.0).unwrap();
            assert!(hit >= below[0].position, "{direction:?} {hit}");
        }
        // Beside the upright neighbours, at the height of the turned text.
        for text in ["one", "two", "three"] {
            let last = *letters[text].last().unwrap();
            assert_eq!(
                hit_test(&list, 0, last.end.0 + 20.0, last.end.1),
                Some(last.position + 1),
                "{direction:?} {text}"
            );
        }
    }
}

/// A field does not break, so a long one runs out of a low cell, over the page above or below.
/// The lines there stand at the right edge, so only the field could take these clicks.
#[test]
fn a_click_beside_the_table_ignores_what_its_turned_cell_cuts_off() {
    for direction in TURNED {
        let mut at = 1;
        let line = |at: &mut i64, text: &str| {
            let mut line = paragraphs(at, &[&[text]])[0].clone();
            line["attrs"] = json!({"alignment": "right"});
            line
        };
        let above = at + 1;
        let first = line(&mut at, "above");
        let date = at + 4;
        let field = json!({"kind": "field", "fieldType": "DATE", "fontFamily": "Liberation Sans",
            "fallback": "Wednesday, September 30, 2026", "fontSize": 12,
            "pmStart": date, "pmEnd": date + 1});
        let cell = json!({"id": "a", "textDirection": direction,
            "padding": {"left": 4, "right": 4, "top": 4, "bottom": 4},
            "blocks": [{"kind": "paragraph", "id": "field", "paraId": "field",
                "pmStart": date - 1, "pmEnd": date + 2, "runs": [field]}]});
        let rows = json!([{"id": "r", "height": 30, "heightRule": "exact", "cells": [cell]}]);
        let table = json!({"kind": "table", "id": "table", "columnWidths": [60], "rows": rows});
        at += 9;
        let below = at + 1;
        let last = line(&mut at, "below");
        let list = painted(vec![first, table, last], true);
        let glyph_run = |start: i64| {
            let runs = list.pages[0].primitives.iter();
            let mut runs = runs.filter_map(|primitive| match primitive {
                Primitive::GlyphRun(run) => Some(run),
                _ => None,
            });
            let run = runs.find(|run| run.attrs.doc_start == Some(start));
            run.unwrap_or_else(|| panic!("no text at {start}"))
        };
        let field = glyph_run(date);
        let end = field.glyphs.last().unwrap();
        // Where the painter turns it: far outside the cell of 30 px.
        let middle = (
            (field.glyphs[0].x + end.x + end.advance) / 2.0,
            field.glyphs[0].y - field.size * 0.2,
        );
        let (above_y, below_y) = (
            glyph_run(above).glyphs[0].y - 4.0,
            glyph_run(below).glyphs[0].y - 4.0,
        );
        let cut_off = if direction == Some("tbRl") {
            assert!(middle.1 > below_y + 40.0, "{middle:?}");
            below
        } else {
            assert!(middle.1 < above_y - 40.0, "{middle:?}");
            above
        };
        for (y, expected) in [(above_y, above), (below_y, below), (middle.1, cut_off)] {
            let position = hit_test(&list, 0, middle.0, y);
            assert_eq!(position, Some(expected), "{direction:?} {y}");
        }
    }
}

/// Gives the table another name and moves every position on by 1000.
fn make_another_table(value: &mut Value) {
    match value {
        Value::Object(fields) => {
            for (key, value) in fields {
                match key.as_str() {
                    "tableId" => *value = json!("another"),
                    "docStart" | "docEnd" | "fragmentDocStart" | "fragmentDocEnd" => {
                        *value = json!(value.as_i64().unwrap() + 1000);
                    }
                    _ => make_another_table(value),
                }
            }
        }
        Value::Array(values) => values.iter_mut().for_each(make_another_table),
        _ => {}
    }
}

/// A click on a letter of the table behind takes that letter, turned or not.
#[test]
fn a_click_beside_the_text_takes_the_front_one_of_two_overlapping_tables() {
    for (front, back) in DIRECTIONS
        .into_iter()
        .flat_map(|front| DIRECTIONS.map(|back| (front, back)))
    {
        let alone = page(front);
        let behind = page(back);
        let letters_behind: Vec<Letter> = letters(&behind).into_values().flatten().collect();
        let mut behind = serde_json::to_value(behind).unwrap();
        make_another_table(&mut behind);
        let mut both: DisplayList = serde_json::from_value(behind).unwrap();
        let in_front = page(front).pages.remove(0).primitives;
        both.pages[0].primitives.extend(in_front);

        let mut asked = 0;
        for x in (100..370).step_by(9).map(f64::from) {
            for y in (100..310).step_by(9).map(f64::from) {
                let is_beside = |letter: &Letter| {
                    let (dx, dy) = (letter.middle.0 - x, letter.middle.1 - y);
                    dx.abs().max(dy.abs()) > letter.size * 1.25
                };
                if !letters_behind.iter().all(is_beside) {
                    continue;
                }
                let expected = hit_test(&alone, 0, x, y);
                let message = format!("{front:?} in front of {back:?} at {x}, {y}");
                assert_eq!(hit_test(&both, 0, x, y), expected, "{message}");
                let region = hit_test_regions(&both, 0, x, y).unwrap();
                assert_eq!(region.pos, expected, "{message}");
                asked += 1;
            }
        }
        assert!(
            asked > 300,
            "{front:?} in front of {back:?}: {asked} points"
        );
    }
}

#[test]
fn up_and_down_step_through_the_lines_of_a_turned_cell() {
    use VerticalDirection::{Down, Up};
    for direction in DIRECTIONS {
        let list = page(direction);
        let letters = letters(&list);
        let step = |position, way, goal| vertical_move(&list, position, way, goal).unwrap();
        let place = |text: &str, letter: usize| letters[text][letter].position;
        // "c" and "m" stand at about the same place of their lines.
        let down = step(place("abcde", 2), Down, None);
        let in_second = place("klmnopqrst", 0)..=place("klmnopqrst", 0) + 10;
        assert!(
            (place("klmnopqrst", 1)..=place("klmnopqrst", 3)).contains(&down.position),
            "{direction:?} {down:?}"
        );
        assert_eq!(
            step(place("abcde", 0), Down, None).position,
            place("klmnopqrst", 0)
        );
        assert_eq!(
            step(place("klmnopqrst", 0), Down, None).position,
            place("uvw", 0)
        );
        assert_eq!(
            step(place("uvw", 0), Up, None).position,
            place("klmnopqrst", 0)
        );
        assert_eq!(
            step(place("klmnopqrst", 0), Up, None).position,
            place("abcde", 0)
        );
        assert!(in_second.contains(&step(place("fghij", 4) + 1, Down, None).position));
        // Out of the cell: the row below in the same column, then the paragraph.
        let out = step(place("uvw", 1), Down, None);
        assert!(
            (place("xyz", 0)..=place("xyz", 2) + 1).contains(&out.position),
            "{direction:?} {out:?}"
        );
        let after = step(out.position, Down, Some(out.goal_x));
        assert!(
            after.position >= place("below the table", 0),
            "{direction:?} {after:?}"
        );
        let back = step(after.position, Up, Some(after.goal_x));
        assert!(
            (place("xyz", 0)..=place("xyz", 2) + 1).contains(&back.position),
            "{direction:?} {back:?}"
        );
        // The upright neighbour keeps its own lines.
        assert_eq!(step(place("one", 0), Down, None).position, place("two", 0));
        assert_eq!(
            step(place("two", 0), Down, None).position,
            place("three", 0)
        );
    }
}

/// Upright and turned text may stand in one cell, as with a shape behind the text. A click as far
/// from one as from the other gets a place that one of them alone would give.
#[test]
fn a_click_between_upright_and_turned_text_reads_each_its_own_way() {
    let mut upright = page(None);
    let text = letters(&upright).remove("klmnopqrst").unwrap();
    let is_upright = |primitive: &Primitive| {
        matches!(primitive, Primitive::GlyphRun(run)
            if text.iter().any(|letter| run.attrs.doc_start == Some(letter.position)))
    };
    // Below the middle of the text, x and y are the same number, so reading one as the other shows.
    let y = text[5].middle.0;
    let primitives = &mut upright.pages[0].primitives;
    primitives.retain(|p| is_upright(p) || !matches!(p, Primitive::GlyphRun(_)));
    let mut first = None;
    for primitive in primitives {
        if let Primitive::GlyphRun(run) = primitive {
            run.glyphs.iter_mut().for_each(|glyph| glyph.y = y - 10.0);
            first.get_or_insert_with(|| run.clone());
        }
    }
    let mut turned = first.unwrap();
    turned.text = "k".to_owned();
    turned.glyphs.truncate(1);
    turned.attrs.doc_start = Some(1000);
    turned.attrs.doc_end = Some(1001);
    let left = turned.glyphs[0].x;
    for degrees in [90, -90] {
        turned.rotation_deg = Some(degrees.into());
        let mut answers = [0; 2];
        for step in 0..120 {
            turned.glyphs[0].x = left + f64::from(step) * 0.5;
            let mut both = upright.clone();
            let primitives = &mut both.pages[0].primitives;
            primitives.insert(0, Primitive::GlyphRun(turned.clone()));
            let mut alone = both.clone();
            alone.pages[0].primitives.retain(|p| !is_upright(p));
            for letter in &text {
                let x = letter.middle.0;
                let position = hit_test(&both, 0, x, y).unwrap();
                let is_turned = position >= 1000;
                let expected = if is_turned {
                    hit_test(&alone, 0, x, y).unwrap()
                } else {
                    letter.position
                };
                assert_eq!(position, expected, "{degrees} {step} {x}");
                answers[usize::from(is_turned)] += 1;
            }
        }
        assert!(answers.iter().all(|times| *times > 0), "{answers:?}");
    }
}

/// A turned line is a narrow band in its cell, so the nearest text may belong to a neighbour.
#[test]
fn up_and_down_into_a_row_with_turned_text_keep_the_column() {
    use VerticalDirection::Up;
    for direction in TURNED {
        let list = page(direction);
        let letters = letters(&list);
        let holds = |text: &str, position: i64| {
            let line = &letters[text];
            (line[0].position..=line[line.len() - 1].position + 1).contains(&position)
        };
        let border = letters["three"][0].start.0 - 4.0;
        for step in 1..28 {
            let goal = border - 160.0 + f64::from(step) * 10.0 - 0.5;
            let up = |from| vertical_move(&list, from, Up, Some(goal)).unwrap().position;
            let first = up(letters["below the table"][0].position);
            let second = up(first);
            let (below, above): (&str, &[&str]) = if goal < border {
                ("xyz", &["abcde", "fghij", "klmnopqrst", "uvw"])
            } else {
                ("three", &["one", "two"])
            };
            assert!(holds(below, first), "{direction:?} {goal} {first}");
            assert!(
                above.iter().any(|text| holds(text, second)),
                "{direction:?} {goal} {second}"
            );
        }
    }
}

/// A turned label merged over a low and a high row, with upright text at the top of each.
#[test]
fn up_and_down_beside_a_merged_turned_cell_visit_every_row() {
    use VerticalDirection::{Down, Up};
    for direction in TURNED {
        for heights in [[30, 100], [100, 30]] {
            let mut at = 1;
            let paragraph = |at: &mut i64, text: &str| paragraphs(at, &[&[text]])[0].clone();
            let above = paragraph(&mut at, "above the table");
            let mut starts = Vec::new();
            let mut cell = |text: &str| {
                at += 2;
                starts.push(at + 1);
                let block = paragraph(&mut at, text);
                json!({"id": text, "blocks": [block],
                    "padding": {"left": 4, "right": 4, "top": 4, "bottom": 4}})
            };
            let mut label = cell("a");
            label["rowSpan"] = json!(2);
            label["textDirection"] = json!(direction);
            let row = |cells: Vec<Value>, height: i64| {
                json!({"id": format!("r{height}"), "height": height, "heightRule": "exact",
                    "cells": cells})
            };
            let rows = vec![
                row(vec![label, cell("one")], heights[0]),
                row(vec![cell("two")], heights[1]),
            ];
            at += 4;
            starts.push(at + 1);
            let below = paragraph(&mut at, "below the table");
            let table = json!({"kind": "table", "id": "table", "columnWidths": [40, 120],
                "rows": rows});
            let list = painted(vec![above, table, below], true);
            let [label, one, two, below] = starts[..] else {
                panic!("{starts:?}");
            };
            let beside = caret_rect(&list, one).unwrap().x;
            let step = |from, direction, goal| {
                vertical_move(&list, from, direction, Some(goal))
                    .unwrap()
                    .position
            };
            let case = format!("{direction:?} {heights:?}");
            let path = |from, direction| {
                let mut path = vec![from];
                for _ in 0..3 {
                    path.push(step(*path.last().unwrap(), direction, beside));
                }
                path
            };
            assert_eq!(path(below, Up)[..3], [below, two, one], "{case}");
            assert_eq!(path(one, Down)[..2], [one, two], "{case}");
            assert!(path(two, Down)[1] >= below, "{case}");
            let up = step(below, Up, 20.0);
            assert!((label..=label + 1).contains(&up), "{case} {up}");
            assert!(step(label, Down, 20.0) >= below, "{case}");
            assert!(step(label, Up, 20.0) < label - 2, "{case}");
            let down = step(2, Down, 20.0);
            assert!((label..=label + 1).contains(&down), "{case} {down}");
            assert_eq!(step(2, Down, beside), one, "{case}");
        }
    }
}

/// One paragraph over three lines of a turned cell, each of another length, between two paragraphs.
#[test]
fn up_and_down_visit_every_line_of_a_wrapped_turned_label() {
    use VerticalDirection::{Down, Up};
    for direction in TURNED {
        let mut at = 1;
        let above = paragraphs(&mut at, &[&["above the table"]])[0].clone();
        at += 2;
        let inside = at + 1;
        let label = paragraphs(&mut at, &[&["first seconds third"]]);
        let rows = json!([{"id": "r0", "height": 72, "heightRule": "exact", "cells": [
            {"id": "a", "blocks": label, "textDirection": direction,
                "padding": {"left": 4, "right": 4, "top": 4, "bottom": 4}}]}]);
        at += 2;
        let after = at + 1;
        let below = paragraphs(&mut at, &[&["below the table"]])[0].clone();
        let table = json!({"kind": "table", "id": "table", "columnWidths": [160], "rows": rows});
        let list = painted(vec![above, table, below], true);
        let line = |position| {
            let caret = caret_rect(&list, position).unwrap();
            (caret.x + caret.width.unwrap() / 2.0).round() as i64
        };
        let mut lines: Vec<i64> = (inside..=inside + 19).map(line).collect();
        lines.dedup();
        assert_eq!(lines.len(), 3, "{direction:?} {lines:?}");
        let visited = |from, way| {
            let (mut at, mut goal) = (from, None);
            let mut visited = Vec::new();
            for _ in 0..3 {
                let moved = vertical_move(&list, at, way, goal).unwrap();
                (at, goal) = (moved.position, Some(moved.goal_x));
                assert!(
                    (inside..=inside + 19).contains(&at),
                    "{direction:?} {from} {at}"
                );
                visited.push(line(at));
            }
            (
                visited,
                vertical_move(&list, at, way, goal).unwrap().position,
            )
        };
        for letter in 0..15 {
            let (down, out) = visited(2 + letter, Down);
            assert_eq!(down, lines, "{direction:?} {letter}");
            assert!(out >= after, "{direction:?} {letter} {out}");
            let (mut up, out) = visited(after + letter, Up);
            up.reverse();
            assert_eq!(up, lines, "{direction:?} {letter}");
            assert!(out < inside - 2, "{direction:?} {letter} {out}");
        }
    }
}

/// A field over two fonts is painted in two pieces, the second without a position of its own.
#[test]
fn up_and_down_stay_at_the_ends_of_a_field_over_two_fonts() {
    use VerticalDirection::{Down, Up};
    for direction in TURNED {
        let mut at = 1;
        let above = paragraphs(&mut at, &[&["above the table"]])[0].clone();
        at += 3;
        let field = at;
        let runs = json!([{"kind": "field", "fieldType": "OTHER", "fallback": "A가",
            "fontFamily": "Liberation Sans", "fontSize": 12, "pmStart": field, "pmEnd": field + 1}]);
        let block = json!({"kind": "paragraph", "id": "f", "paraId": "f", "pmStart": field - 1,
            "pmEnd": field + 2, "runs": runs});
        let cell = json!({"id": "a", "blocks": [block], "textDirection": direction,
            "padding": {"left": 4, "right": 4, "top": 4, "bottom": 4}});
        let rows = json!([{"id": "r", "height": 120, "heightRule": "exact", "cells": [cell]}]);
        at += 5;
        let after = at + 1;
        let below = paragraphs(&mut at, &[&["below the table"]])[0].clone();
        let table = json!({"kind": "table", "id": "table", "columnWidths": [160], "rows": rows});
        let list = painted(vec![above, table, below], true);
        let pieces = list.pages[0].primitives.iter().filter(|primitive| {
            matches!(primitive, Primitive::GlyphRun(run)
                if run.attrs.doc_start >= Some(field) && run.attrs.doc_end == Some(field + 1))
        });
        assert_eq!(pieces.count(), 2, "{direction:?}");
        // From above, text that goes up is met at its end and text that goes down at its start.
        let (top, bottom) = match direction {
            Some("btLr") => (field + 1, field),
            _ => (field, field + 1),
        };
        for letter in 0..15 {
            let moved = |from, way| vertical_move(&list, from, way, None).unwrap().position;
            assert_eq!(moved(2 + letter, Down), top, "{direction:?} {letter}");
            assert_eq!(moved(after + letter, Up), bottom, "{direction:?} {letter}");
        }
    }
}

/// An upright cell merged over two rows, its text at the bottom, beside a short turned label.
#[test]
fn up_beside_a_merged_upright_cell_enters_the_turned_label() {
    for direction in TURNED {
        let mut at = 3;
        let mut starts = Vec::new();
        let mut cell = |text: &str| {
            starts.push(at + 1);
            let blocks = paragraphs(&mut at, &[&[text]]);
            at += 2;
            json!({"id": text, "blocks": blocks,
                "padding": {"left": 4, "right": 4, "top": 4, "bottom": 12}})
        };
        let mut merged = cell("merged");
        merged["rowSpan"] = json!(2);
        merged["verticalAlign"] = json!("bottom");
        let upper = cell("upper");
        let mut label = cell("ab");
        label["textDirection"] = json!(direction);
        let (left, lower) = (cell("left"), cell("lower"));
        let row = |id: &str, cells: Vec<Value>| json!({"id": id, "height": 80, "heightRule": "exact", "cells": cells});
        let rows = vec![
            row("r0", vec![merged, upper]),
            row("r1", vec![label]),
            row("r2", vec![left, lower]),
        ];
        let table = json!({"kind": "table", "id": "table", "columnWidths": [120, 120],
            "rows": rows});
        let list = painted(vec![table], true);
        let [merged, upper, label, left, lower] = starts[..] else {
            panic!("{starts:?}");
        };
        let up = |from| {
            let moved = vertical_move(&list, from, VerticalDirection::Up, None).unwrap();
            moved.position
        };
        assert!((label..=label + 2).contains(&up(lower)), "{direction:?}");
        assert!((upper..=upper + 5).contains(&up(label)), "{direction:?}");
        assert!((merged..=merged + 6).contains(&up(left)), "{direction:?}");
    }
}

/// The text above stands at the far edge of its cell, the turned label nearer to the caret.
#[test]
fn up_beside_a_merged_turned_cell_stays_in_its_column() {
    for direction in TURNED {
        let mut at = 3;
        let mut starts = Vec::new();
        let mut cell = |text: &str, alignment: &str| {
            starts.push(at + 1);
            let mut blocks = paragraphs(&mut at, &[&[text]]);
            blocks[0]["attrs"] = json!({"alignment": alignment});
            at += 2;
            json!({"id": text, "blocks": blocks,
                "padding": {"left": 4, "right": 4, "top": 4, "bottom": 4}})
        };
        let mut label = cell("a", "left");
        label["rowSpan"] = json!(2);
        label["textDirection"] = json!(direction);
        let rows = json!([
            {"id": "r0", "height": 40, "heightRule": "exact",
                "cells": [label, cell("one", "right")]},
            {"id": "r1", "height": 40, "heightRule": "exact", "cells": [cell("two", "left")]},
        ]);
        let table = json!({"kind": "table", "id": "table", "columnWidths": [40, 300],
            "rows": rows});
        let list = painted(vec![table], true);
        let moved = vertical_move(&list, starts[2], VerticalDirection::Up, None).unwrap();
        assert_eq!(moved.position, starts[1], "{direction:?} {starts:?}");
    }
}

/// A click just outside a low cell, whose wide margins leave no room for its turned text.
#[test]
fn a_click_beside_the_table_ignores_turned_text_that_nobody_sees() {
    for direction in TURNED {
        let mut at = 1;
        let mut starts = Vec::new();
        let mut line = |text: &str| {
            starts.push(at + 1);
            let mut line = paragraphs(&mut at, &[&[text]])[0].clone();
            line["attrs"] = json!({"alignment": "right"});
            at += 3;
            line
        };
        let (above, hidden, below) = (line("above"), line("x"), line("below"));
        let cell = json!({"id": "a", "textDirection": direction, "blocks": [hidden],
            "padding": {"left": 32, "right": 32, "top": 32, "bottom": 32}});
        let rows = json!([{"id": "r", "height": 12, "heightRule": "exact", "cells": [cell]}]);
        let table = json!({"kind": "table", "id": "table", "columnWidths": [100], "rows": rows});
        let list = painted(vec![above, table, below], true);
        let mut runs = list.pages[0]
            .primitives
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::GlyphRun(run) => Some(run),
                _ => None,
            });
        let hidden = runs.find(|run| run.attrs.doc_start == Some(starts[1]));
        let hidden = hidden.unwrap();
        let clip = hidden.attrs.clip_group.as_ref().unwrap();
        let clip = clip.clip.as_ref().unwrap();
        let edge = |edge: &Option<serde_json::Number>| edge.as_ref().unwrap().as_f64().unwrap();
        let (top, height) = (edge(&clip.y), edge(&clip.h));
        // Outside the table, and nearer to its edge than to the middle of the line there.
        for (line, y) in [(starts[0], top - 0.3), (starts[2], top + height + 0.3)] {
            let position = hit_test(&list, 0, hidden.glyphs[0].x, y);
            assert_eq!(position, Some(line), "{direction:?} {y}");
        }
    }
}

/// Without cell margins the text of a cell starts on the border to the cell before it.
#[test]
fn up_and_down_from_the_border_of_a_cell_stay_in_its_column() {
    use VerticalDirection::{Down, Up};
    let mut at = 3;
    let mut starts = Vec::new();
    let rows: Vec<Value> = TURNED
        .into_iter()
        .flat_map(|direction| [direction, None, direction])
        .map(|direction| {
            let mut cells = Vec::new();
            for text in ["abc", "def", "ghi"] {
                starts.push(at + 1);
                let blocks = paragraphs(&mut at, &[&[text]]);
                let padding = json!({"left": 0, "right": 0, "top": 0, "bottom": 0});
                cells.push(json!({"id": format!("c{at}"), "blocks": blocks, "padding": padding}));
                at += 2;
            }
            if let Some(direction) = direction {
                cells[2]["textDirection"] = json!(direction);
            }
            json!({"id": format!("r{at}"), "height": 60, "heightRule": "exact", "cells": cells})
        })
        .collect();
    let table =
        json!({"kind": "table", "id": "table", "columnWidths": [100, 100, 100], "rows": rows});
    let list = painted(vec![table], true);
    for row in [1, 4] {
        for column in 0..2 {
            let from = starts[row * 3 + column];
            for (direction, to) in [(Up, row - 1), (Down, row + 1)] {
                let moved = vertical_move(&list, from, direction, None).unwrap();
                let expected = starts[to * 3 + column];
                assert_eq!(moved.position, expected, "{row} {column} {direction:?}");
            }
        }
        let border = vertical_move(&list, starts[row * 3 + 1], Down, None).unwrap();
        for (direction, to) in [(Up, row - 1), (Down, row + 1)] {
            for (column, letters) in [(0, 3), (1, 0)] {
                let from = starts[row * 3 + column];
                let moved = vertical_move(&list, from, direction, Some(border.goal_x)).unwrap();
                let expected = starts[to * 3 + column] + letters;
                assert_eq!(moved.position, expected, "{row} {column} {direction:?}");
            }
        }
    }
}

#[test]
fn the_hidden_fields_are_absent_for_upright_text() {
    let list = page(None);
    let position = letters(&list)["klmnopqrst"][3].position;
    let rect = serde_json::to_value(&range_rects(&list, position, position + 1)[0]).unwrap();
    let caret = serde_json::to_value(caret_rect(&list, position).unwrap()).unwrap();
    let keys = |value: &Value| {
        value
            .as_object()
            .unwrap()
            .keys()
            .cloned()
            .collect::<Vec<_>>()
            .join(" ")
    };
    assert_eq!(keys(&rect), "height pageIndex width x y");
    assert_eq!(keys(&caret), "height pageIndex x y");
    assert!(near(
        (rect["x"].as_f64().unwrap(), 0.0),
        (caret["x"].as_f64().unwrap(), 0.0)
    ));
}

#[test]
fn turned_text_the_browser_shapes_has_its_ends_where_it_is_painted() {
    for direction in DIRECTIONS {
        let list = page_painted(direction, false);
        let mut seen = 0;
        for primitive in &list.pages[0].primitives {
            let Primitive::Text(text) = primitive else {
                continue;
            };
            let (Some(from), Some(to)) = (text.attrs.doc_start, text.attrs.doc_end) else {
                continue;
            };
            if text.text.is_empty() {
                continue;
            }
            let number = |value: &serde_json::Number| value.as_f64().unwrap();
            let half = number(&text.width) / 2.0;
            let size = text
                .font
                .split_whitespace()
                .find_map(|part| part.strip_suffix("px")?.parse::<f64>().ok())
                .unwrap();
            let middle = (
                number(&text.x) + half,
                number(&text.baseline_y) - size * 0.2,
            );
            let (sin, cos) = text
                .rotation_deg
                .as_ref()
                .map_or(0.0, number)
                .to_radians()
                .sin_cos();
            let along = |step: f64| (middle.0 + cos * step, middle.1 + sin * step);
            for (position, edge, inside) in [
                (from, along(-half), along(1.0 - half)),
                (to, along(half), along(half - 1.0)),
            ] {
                assert_eq!(hit_test(&list, 0, inside.0, inside.1), Some(position));
                let [start, end] = caret_ends(&caret_rect(&list, position).unwrap());
                let (dx, dy) = (end.0 - start.0, end.1 - start.1);
                let beside = dx * (edge.1 - start.1) - dy * (edge.0 - start.0);
                assert!(
                    beside.abs() < 0.1 * dx.hypot(dy),
                    "{direction:?} {:?} {position}: {start:?} {end:?} {edge:?}",
                    text.text
                );
            }
            seen += 1;
        }
        assert!(seen >= 8, "{direction:?}: {seen} runs");
    }
}
