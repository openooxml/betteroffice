//! Display-list contract, determinism, and interaction gates.
//!
//! Three kinds of test live here.
//!
//! **Contract** — the demo fixture must round-trip through the serde types
//! without losing or renaming a field, and parse-then-serialize must be
//! idempotent. A new output field that is not wired into the types shows up
//! here first.
//!
//! **Determinism and snapshots** — every fixture is built twice and the two
//! JSON strings must be byte-identical, then compared against a committed
//! snapshot. Fixtures pinning only `{ measured, options }` have their golden
//! canonical layout spliced in as the `layout` the builder consumes; fixtures
//! that already carry one are used verbatim. A fixture the builder cannot
//! handle is reported as a gap rather than a failure, so coverage can grow
//! without the suite going red. Snapshots regenerate only under
//! `DL_SNAPSHOT_UPDATE=1`, which keeps drift a deliberate act.
//!
//! **Behaviour** — the remaining tests pin individual emission rules against
//! hand-computed geometry: hit testing and caret movement, table cell identity
//! and vertical-merge continuations, indents and justification, tracked-change
//! decorations, watermarks, floats, charts, shapes and text boxes.

use docx_layout::display_list::{
    DecoKind, DecorationPrimitive, DisplayList, DocAttrs, MAX_ALT_TEXT_CHARS, Primitive,
    RevisionKind, ShapePathCommand, StructuralRevisionKind, StructuralRevisionScope, TableCellRef,
    build_display_list_json,
};
use docx_layout::hit::{
    HoverTarget, VerticalDirection, caret_rect, hit_test, hit_test_regions, range_rects,
    vertical_move,
};

#[path = "fixtures/nested_table_cell_window.rs"]
mod nested_table_cell_window;

const DEMO_FIXTURE: &str =
    include_str!("../../../packages/docx/src/layout/render/__fixtures__/displayList.demo.json");

const SCENARIOS: &[&str] = &[
    "single-page-multi-paragraph",
    "multi-page-paragraph-overflow",
];

fn fixture_path(name: &str, suffix: &str) -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("tests/fixtures")
        .join(format!("{name}.{suffix}.json"))
}

// numeric-tolerant deep equality: serde_json distinguishes 96 from 96.0, but
// the contract doesn't — compare numbers as f64
fn value_eq(a: &serde_json::Value, b: &serde_json::Value) -> bool {
    use serde_json::Value::*;
    match (a, b) {
        (Number(x), Number(y)) => {
            (x.as_f64().unwrap_or(f64::NAN) - y.as_f64().unwrap_or(f64::NAN)).abs() < 1e-9
        }
        (Array(x), Array(y)) => x.len() == y.len() && x.iter().zip(y).all(|(a, b)| value_eq(a, b)),
        (Object(x), Object(y)) => {
            x.len() == y.len()
                && x.iter()
                    .all(|(k, v)| y.get(k).is_some_and(|w| value_eq(v, w)))
        }
        _ => a == b,
    }
}

#[test]
fn demo_fixture_round_trips_through_serde_types() {
    let typed: DisplayList = serde_json::from_str(DEMO_FIXTURE).expect("fixture parses");
    assert!(
        typed
            .pages
            .iter()
            .all(|page| page.watermark_primitive_count.is_none())
    );

    // no field loss: re-serialized output is value-identical to the fixture
    let out = serde_json::to_string(&typed).expect("serializes");
    let original: serde_json::Value = serde_json::from_str(DEMO_FIXTURE).unwrap();
    let round_tripped: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert!(
        value_eq(&original, &round_tripped),
        "round-trip dropped or renamed fields:\n{out}"
    );

    // byte-stable: parse -> serialize is idempotent and deterministic
    let typed2: DisplayList = serde_json::from_str(&out).expect("own output parses");
    let out2 = serde_json::to_string(&typed2).unwrap();
    assert_eq!(out, out2, "serialization is not byte-stable");
    assert_eq!(typed, typed2);
}

#[test]
fn list_free_display_list_matches_body_line_boxes() {
    use docx_layout::display_list::build_display_list_value_from_resident_with_fonts;
    use docx_layout::measure_blocks::{MeasurementConfig, measure_blocks};
    use docx_layout::types::{BlockExtent, Input, LayoutBlock, MeasuredBlock};
    use ooxml_text::{
        CompatFlags, FontStore, LineSpacingRule, apply_spacing_rule, single_line_box,
    };
    use serde_json::json;

    let mut fonts = FontStore::new();
    let sans = fonts
        .register_slice(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
    let serif = fonts
        .register_slice(include_bytes!(
            "../../../packages/fonts/assets/LiberationSerif-Regular.ttf"
        ))
        .unwrap();
    let config = MeasurementConfig {
        font_chains: serde_json::from_value(json!({
            "liberation sans|0|0": [sans.to_u32()], "liberation serif|0|0": [serif.to_u32()]
        }))
        .unwrap(),
        defaults: json!({"fontFamily": "Liberation Sans", "fontSize": 12}),
        authoritative_shaping: true,
        ..Default::default()
    };
    let paragraph = |id, start, spacing| {
        json!({
            "kind": "paragraph", "id": id, "attrs": {"spacing": spacing},
            "pmStart": start, "pmEnd": start + 5,
            "runs": [
                {"kind": "text", "text": "Ab", "fontFamily": "Liberation Sans", "fontSize": 10,
                 "pmStart": start, "pmEnd": start + 2},
                {"kind": "text", "text": "Cd", "fontFamily": "Liberation Serif", "fontSize": 14,
                 "pmStart": start + 2, "pmEnd": start + 4}
            ]
        })
    };
    let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
        paragraph("single", 1, json!({"lineRule": "auto", "lineUnit": "multiplier", "line": 1})),
        paragraph(
            "multiple",
            6,
            json!({"lineRule": "auto", "lineUnit": "multiplier", "line": 1.15}),
        ),
        {"kind": "table", "id": "table", "layoutMode": "fixed", "columnWidths": [120],
         "rows": [{"id": "row", "cells": [{"id": "cell", "blocks": [
             paragraph(
                 "cell-text",
                 11,
                 json!({"lineRule": "atLeast", "lineUnit": "px", "line": 26}),
             )
         ]}]}]},
        paragraph("exact", 16, json!({"lineRule": "exact", "lineUnit": "px", "line": 24}))
    ]))
    .unwrap();
    let measures = docx_layout::with_measure_font_store(&mut fonts, || {
        measure_blocks(&mut blocks, 220.0, &config)
    })
    .unwrap();
    let input = Input {
        measured: blocks
            .into_iter()
            .zip(measures)
            .map(|(block, measure)| MeasuredBlock { block, measure })
            .collect(),
        options: serde_json::from_value(json!({
            "pageSize": {"w": 320, "h": 300},
            "margins": {"top": 50, "right": 50, "bottom": 50, "left": 50}
        }))
        .unwrap(),
    };
    let mut expected = input.clone();
    let compat = CompatFlags::default();
    let sans_box = single_line_box(fonts.metrics(sans).unwrap(), 10.0 * 96.0 / 72.0, &compat);
    let serif_box = single_line_box(fonts.metrics(serif).unwrap(), 14.0 * 96.0 / 72.0, &compat);
    let content = ooxml_text::LineBox {
        ascent: sans_box.ascent.max(serif_box.ascent),
        descent: sans_box.descent.max(serif_box.descent),
        leading: 0.0,
    };
    let rules = [
        LineSpacingRule::Auto { line_240ths: 240 },
        LineSpacingRule::Auto { line_240ths: 276 },
        LineSpacingRule::AtLeast { px: 26.0 },
        LineSpacingRule::Exact { px: 24.0 },
    ];
    for (block, rule) in expected.measured.iter_mut().zip(rules) {
        let extent = match &mut block.measure {
            BlockExtent::Table(table) => &mut table.rows[0].cells[0].blocks[0],
            extent => extent,
        };
        let BlockExtent::Paragraph(paragraph) = extent else {
            panic!("expected a paragraph extent");
        };
        let [line] = paragraph.lines.as_mut_slice() else {
            panic!("expected a single line");
        };
        assert!(line.glyph_runs.is_some());
        let ruled = apply_spacing_rule(content, &rule);
        line.ascent = f64::from(ruled.ascent);
        line.descent = f64::from(ruled.descent);
        line.line_height = f64::from(ruled.height());
        paragraph.total_height = line.line_height;
    }
    let extras = json!({"fontChains": config.font_chains}).to_string();
    let render = |mut input: Input| {
        let layout = docx_layout::compute_layout_input(&mut input).unwrap();
        let list =
            build_display_list_value_from_resident_with_fonts(&input, &layout, &extras, &fonts)
                .unwrap();
        serde_json::to_string(&list).unwrap()
    };
    assert_eq!(render(input), render(expected));
}

#[test]
fn paragraph_scenarios_snapshot_and_determinism() {
    let update = std::env::var("DL_SNAPSHOT_UPDATE").as_deref() == Ok("1");

    for name in SCENARIOS {
        let input = std::fs::read_to_string(fixture_path(name, "input"))
            .unwrap_or_else(|_| panic!("missing input fixture for {name}"));

        // determinism gate: two runs are byte-identical
        let a = build_display_list_json(&input).expect("builds");
        let b = build_display_list_json(&input).expect("builds");
        assert_eq!(a, b, "{name}: display list build is not deterministic");

        let snapshot_file = fixture_path(name, "displaylist");
        if update {
            let pretty: serde_json::Value = serde_json::from_str(&a).unwrap();
            std::fs::write(
                &snapshot_file,
                format!("{}\n", serde_json::to_string_pretty(&pretty).unwrap()),
            )
            .expect("write snapshot");
            continue;
        }

        let expected = std::fs::read_to_string(&snapshot_file).unwrap_or_else(|_| {
            panic!(
                "missing snapshot for {name}; run DL_SNAPSHOT_UPDATE=1 cargo test -p docx-layout"
            )
        });
        let pretty: serde_json::Value = serde_json::from_str(&a).unwrap();
        let actual = format!("{}\n", serde_json::to_string_pretty(&pretty).unwrap());
        assert_eq!(
            actual, expected,
            "{name}: display list drifted from snapshot"
        );
    }
}

/// Verifies deterministic snapshots across the full golden corpus.
#[test]
fn golden_corpus_display_list_determinism_and_snapshot() {
    let update = std::env::var("DL_SNAPSHOT_UPDATE").as_deref() == Ok("1");
    let fixtures = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures");

    let mut names: Vec<String> = std::fs::read_dir(&fixtures)
        .expect("fixtures dir exists")
        .filter_map(|e| {
            let n = e.ok()?.file_name().into_string().ok()?;
            n.strip_suffix(".input.json").map(str::to_string)
        })
        .collect();
    names.sort();
    assert!(!names.is_empty(), "no fixtures in {fixtures:?}");

    let mut snapshotted: Vec<String> = Vec::new();
    let mut unsupported: Vec<String> = Vec::new();
    let mut failures: Vec<String> = Vec::new();

    for name in &names {
        let input = std::fs::read_to_string(fixture_path(name, "input")).unwrap();
        // Paginator-only fixtures pin `{ measured, options }`; splice the golden
        // canonical layout in as the `layout` the display-list builder consumes.
        // Fixtures that already carry their own `layout` (the paragraph pair)
        // are used verbatim, so their snapshot matches `SCENARIOS`.
        let composed = {
            let mut v: serde_json::Value = serde_json::from_str(&input).unwrap();
            if v.get("layout").is_none() {
                let golden = std::fs::read_to_string(fixture_path(name, "golden")).unwrap();
                v["layout"] = serde_json::from_str(&golden).unwrap();
            }
            v.to_string()
        };

        let a = match build_display_list_json(&composed) {
            Ok(json) => json,
            Err(_) => {
                unsupported.push(name.clone());
                continue;
            }
        };
        let b = build_display_list_json(&composed).expect("second build");
        if a != b {
            failures.push(format!("{name}: display-list build is not deterministic"));
            continue;
        }

        let snapshot_file = fixture_path(name, "displaylist");
        let pretty: serde_json::Value = serde_json::from_str(&a).unwrap();
        let actual = format!("{}\n", serde_json::to_string_pretty(&pretty).unwrap());
        if update {
            std::fs::write(&snapshot_file, &actual).expect("write snapshot");
            snapshotted.push(name.clone());
            continue;
        }
        match std::fs::read_to_string(&snapshot_file) {
            Ok(expected) if expected == actual => snapshotted.push(name.clone()),
            Ok(_) => failures.push(format!(
                "{name}: display list drifted from committed snapshot \
                 (regenerate deliberately: DL_SNAPSHOT_UPDATE=1)"
            )),
            Err(_) => failures.push(format!(
                "{name}: missing snapshot; run DL_SNAPSHOT_UPDATE=1 cargo test -p docx-layout"
            )),
        }
    }

    println!(
        "\n display-list determinism: {} snapshotted [{}]\n  unsupported (builder gap, not a failure): {} [{}]",
        snapshotted.len(),
        snapshotted.join(", "),
        unsupported.len(),
        unsupported.join(", "),
    );
    assert!(failures.is_empty(), "\n{}", failures.join("\n"));
}

fn build(name: &str) -> DisplayList {
    let input = std::fs::read_to_string(fixture_path(name, "input")).unwrap();
    let json = build_display_list_json(&input).unwrap();
    serde_json::from_str(&json).unwrap()
}

fn snapshot(name: &str) -> DisplayList {
    let json = std::fs::read_to_string(fixture_path(name, "displaylist")).unwrap();
    serde_json::from_str(&json).unwrap()
}

// single-page-multi-paragraph: three one-line paragraphs at y 96/120/144,
// x 96, widths 120/130/120, doc spans [1,16] [18,34] [36,51]
#[test]
fn hit_test_resolves_clicks_to_nearest_text_position() {
    let dl = build("single-page-multi-paragraph");
    assert_eq!(dl.pages.len(), 1);

    // click at the very start of the first line lands on its first position
    assert_eq!(hit_test(&dl, 0, 96.0, 110.0), Some(1));

    // click inside the first line resolves proportionally within its doc span
    let mid = hit_test(&dl, 0, 156.0, 110.0).unwrap();
    assert!((1..=16).contains(&mid), "mid-line hit out of span: {mid}");
    assert!(mid > 1, "mid-line hit should advance past the run start");

    // click right of the line's end snaps to the line end (nearest-span rule)
    assert_eq!(hit_test(&dl, 0, 400.0, 110.0), Some(16));

    // click in the second paragraph's band resolves into its span
    let second = hit_test(&dl, 0, 100.0, 133.0).unwrap();
    assert!(
        (18..=34).contains(&second),
        "second-paragraph hit: {second}"
    );

    // out-of-range page yields nothing
    assert_eq!(hit_test(&dl, 5, 100.0, 100.0), None);
}

// column-break-in-multi-column: two column boxes, x 96..396 and x 420..720,
// inside one content box of x 96..720 / y 96..960
#[test]
fn hover_target_covers_the_gutter_between_laid_out_columns() {
    let dl = snapshot("column-break-in-multi-column");
    let gutter = hit_test_regions(&dl, 0, 408.0, 300.0).unwrap();

    // a click in the gutter lands in one of the columns, so it is typeable
    assert!(gutter.pos.is_some());
    assert_eq!(gutter.target, HoverTarget::Text);
    assert_eq!(
        hit_test_regions(&dl, 0, 40.0, 300.0).unwrap().target,
        HoverTarget::None
    );
}

// same fixture: an 816x1056 page whose single column box is x 96..720,
// y 96..960
#[test]
fn hover_target_separates_the_typeable_column_from_the_margins() {
    let dl = build("single-page-multi-paragraph");
    let target = |x: f64, y: f64| hit_test_regions(&dl, 0, x, y).unwrap().target;

    // over the glyphs, right of a short line, and below the last paragraph
    assert_eq!(target(120.0, 110.0), HoverTarget::Text);
    assert_eq!(target(600.0, 110.0), HoverTarget::Text);
    assert_eq!(target(300.0, 900.0), HoverTarget::Text);

    // every margin, where a click still resolves a position
    for (x, y) in [
        (40.0, 110.0),
        (780.0, 110.0),
        (300.0, 40.0),
        (300.0, 1000.0),
    ] {
        assert_eq!(target(x, y), HoverTarget::None, "margin ({x},{y})");
        assert!(
            hit_test(&dl, 0, x, y).is_some(),
            "margin ({x},{y}) position"
        );
    }
}

#[test]
fn hit_test_reaches_content_on_later_pages() {
    let dl = build("multi-page-paragraph-overflow");
    assert_eq!(dl.pages.len(), 2);

    // page 2's first paragraph is block 8 (positions 121..133), painted at y 96
    let pos = hit_test(&dl, 1, 100.0, 150.0).unwrap();
    assert!(pos >= 121, "page-2 hit resolved into page-1 content: {pos}");
}

#[test]
fn vertical_move_follows_wrapped_lines_and_preserves_goal_x() {
    let dl = snapshot("mixed-run-line-segments");
    let down = vertical_move(&dl, 4, VerticalDirection::Down, None).unwrap();
    assert!((10..=26).contains(&down.position));

    let up = vertical_move(&dl, down.position, VerticalDirection::Up, Some(down.goal_x)).unwrap();
    assert_eq!(up.position, 4);
    assert_eq!(up.goal_x, down.goal_x);
}

#[test]
fn vertical_move_crosses_paragraphs_columns_and_pages() {
    let paragraphs = snapshot("single-page-multi-paragraph");
    let second = vertical_move(&paragraphs, 8, VerticalDirection::Down, None).unwrap();
    assert!((18..=34).contains(&second.position));

    let columns = snapshot("column-break-in-multi-column");
    let right_column = vertical_move(&columns, 5, VerticalDirection::Down, None).unwrap();
    assert!((14..=26).contains(&right_column.position));

    let pages = snapshot("multi-page-paragraph-overflow");
    let next_page = vertical_move(&pages, 112, VerticalDirection::Down, None).unwrap();
    assert!((121..=132).contains(&next_page.position));
}

#[test]
fn vertical_move_maps_utf16_and_rtl_edges() {
    let line =
        |text: &str, baseline: f64, doc_start: i64, doc_end: i64, line_index: u64, rtl: bool| {
            serde_json::json!({
                "kind": "text",
                "text": text,
                "x": 100,
                "baselineY": baseline,
                "width": if line_index == 0 { 10 } else { 90 },
                "font": "400 16px Calibri",
                "color": "#000000",
                "docStart": doc_start,
                "docEnd": doc_end,
                "blockId": 1,
                "lineIndex": line_index,
                "rtl": rtl
            })
        };
    let display_list = |target: serde_json::Value| -> DisplayList {
        serde_json::from_value(serde_json::json!({
            "pages": [{
                "pageIndex": 0,
                "width": 500,
                "height": 500,
                "columnBounds": [{"x": 80, "y": 80, "width": 340, "height": 340}],
                "primitives": [
                    line("x", 100.0, 1, 2, 0, false),
                    target
                ]
            }]
        }))
        .unwrap()
    };

    let surrogate = display_list(line("😀a", 130.0, 6, 9, 1, false));
    let into_surrogate =
        vertical_move(&surrogate, 1, VerticalDirection::Down, Some(160.0)).unwrap();
    assert_eq!(into_surrogate.position, 8);
    assert_eq!(hit_test(&surrogate, 0, 160.0, 130.0), Some(8));

    let rtl = display_list(line("אבג", 130.0, 6, 9, 1, true));
    let into_rtl = vertical_move(&rtl, 1, VerticalDirection::Down, Some(100.0)).unwrap();
    assert_eq!(into_rtl.position, 9);
    assert_eq!(hit_test(&rtl, 0, 100.0, 130.0), Some(9));
    assert_eq!(caret_rect(&rtl, 6).unwrap().x, 190.0);
    assert_eq!(caret_rect(&rtl, 9).unwrap().x, 100.0);
}

#[test]
fn hit_test_does_not_split_grapheme_clusters() {
    let dl: DisplayList = serde_json::from_value(serde_json::json!({
        "pages": [{
            "pageIndex": 0,
            "width": 500,
            "height": 500,
            "primitives": [{
                "kind": "text",
                "text": "a\u{0301}b",
                "x": 100,
                "baselineY": 130,
                "width": 90,
                "font": "400 16px Calibri",
                "color": "#000000",
                "docStart": 6,
                "docEnd": 9,
                "blockId": 1,
                "lineIndex": 0
            }]
        }]
    }))
    .unwrap();

    assert_eq!(hit_test(&dl, 0, 128.0, 130.0), Some(8));
}

#[test]
fn vertical_move_keeps_shifted_runs_on_their_resolved_line() {
    let dl: DisplayList = serde_json::from_value(serde_json::json!({
        "pages": [{
            "pageIndex": 0,
            "width": 500,
            "height": 500,
            "columnBounds": [{"x": 80, "y": 80, "width": 340, "height": 340}],
            "primitives": [
                {
                    "kind": "text", "text": "a", "x": 100, "baselineY": 100, "width": 40,
                    "font": "400 16px Calibri", "color": "#000000",
                    "docStart": 1, "docEnd": 2, "blockId": 1, "lineIndex": 0
                },
                {
                    "kind": "text", "text": "b", "x": 140, "baselineY": 94, "width": 40,
                    "font": "400 10px Calibri", "color": "#000000",
                    "docStart": 2, "docEnd": 3, "blockId": 1, "lineIndex": 0
                },
                {
                    "kind": "text", "text": "c", "x": 100, "baselineY": 130, "width": 80,
                    "font": "400 16px Calibri", "color": "#000000",
                    "docStart": 4, "docEnd": 5, "blockId": 1, "lineIndex": 1
                }
            ]
        }]
    }))
    .unwrap();

    let down = vertical_move(&dl, 2, VerticalDirection::Down, None).unwrap();
    assert!((4..=5).contains(&down.position));
}

#[test]
fn display_list_stamps_resolved_line_indices() {
    let dl = build("single-page-multi-paragraph");
    let positioned: Vec<&DocAttrs> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(doc_attrs)
        .filter(|attrs| attrs.doc_start.is_some())
        .collect();
    assert!(!positioned.is_empty());
    assert!(positioned.iter().all(|attrs| attrs.line_index.is_some()));
}

#[test]
fn vertical_move_uses_table_rows_as_visual_lines() {
    let text = |value: &str,
                x: f64,
                baseline: f64,
                doc_start: i64,
                doc_end: i64,
                cell: Option<(u64, u64)>| {
        let mut primitive = serde_json::json!({
            "kind": "text",
            "text": value,
            "x": x,
            "baselineY": baseline,
            "width": 80,
            "font": "400 16px Calibri",
            "color": "#000000",
            "docStart": doc_start,
            "docEnd": doc_end,
            "blockId": doc_start,
            "lineIndex": 0
        });
        if let Some((row, col)) = cell {
            primitive["cell"] = serde_json::json!({
                "row": row,
                "col": col,
                "rowSpan": 1,
                "colSpan": 1
            });
            primitive["table"] = serde_json::json!({
                "tableId": "table-1",
                "rowStart": 0,
                "rowEnd": 2,
                "rowCount": 2,
                "columnCount": 2
            });
        }
        primitive
    };
    let dl: DisplayList = serde_json::from_value(serde_json::json!({
        "pages": [{
            "pageIndex": 0,
            "width": 500,
            "height": 500,
            "columnBounds": [{"x": 80, "y": 80, "width": 340, "height": 340}],
            "primitives": [
                text("left", 100.0, 120.0, 1, 5, Some((0, 0))),
                text("below", 100.0, 150.0, 20, 25, Some((1, 0))),
                text("right", 220.0, 127.0, 10, 15, Some((0, 1))),
                text("below", 220.0, 158.0, 30, 35, Some((1, 1))),
                text("after", 100.0, 190.0, 40, 45, None)
            ]
        }]
    }))
    .unwrap();

    let next_row = vertical_move(&dl, 2, VerticalDirection::Down, None).unwrap();
    assert!((20..=25).contains(&next_row.position));

    let after_table = vertical_move(&dl, 32, VerticalDirection::Down, None).unwrap();
    assert!((40..=45).contains(&after_table.position));

    let into_table = vertical_move(
        &dl,
        after_table.position,
        VerticalDirection::Up,
        Some(240.0),
    )
    .unwrap();
    assert!((30..=35).contains(&into_table.position));
}

#[test]
fn range_rects_cover_selected_lines() {
    let dl = build("single-page-multi-paragraph");

    // selecting the whole first paragraph yields one rect over its line
    let rects = range_rects(&dl, 1, 16);
    assert_eq!(rects.len(), 1);
    let r = &rects[0];
    assert_eq!(r.page_index, 0);
    assert!((r.x - 96.0).abs() < 0.001, "rect x: {}", r.x);
    assert!((r.width - 120.0).abs() < 0.001, "rect width: {}", r.width);
    assert!(r.y > 90.0 && r.y < 120.0, "rect y: {}", r.y);

    // a sub-range shrinks the rect proportionally and keeps it inside the line
    let sub = range_rects(&dl, 4, 10);
    assert_eq!(sub.len(), 1);
    assert!(sub[0].x > 96.0 && sub[0].x + sub[0].width < 96.0 + 120.0 + 0.001);

    // a cross-paragraph range emits one rect per affected line
    let cross = range_rects(&dl, 1, 40);
    assert_eq!(cross.len(), 3);

    // collapsed range selects nothing
    assert!(range_rects(&dl, 5, 5).is_empty());
}

#[test]
fn caret_rect_uses_forward_and_trailing_edges() {
    let dl = build("single-page-multi-paragraph");
    let start = caret_rect(&dl, 1).unwrap();
    assert_eq!(start.page_index, 0);
    assert!((start.x - 96.0).abs() < 0.001);

    let end = caret_rect(&dl, 16).unwrap();
    assert_eq!(end.page_index, 0);
    assert!((end.x - 216.0).abs() < 0.001);
    assert_eq!(start.y, end.y);
    assert_eq!(start.height, end.height);
}

#[test]
fn caret_rect_preserves_inline_image_edges() {
    let dl: DisplayList = serde_json::from_value(serde_json::json!({
        "pages": [{
            "pageIndex": 0,
            "width": 500,
            "height": 500,
            "primitives": [{
                "kind": "image",
                "relId": "rId1",
                "x": 100,
                "y": 120,
                "w": 40,
                "h": 30,
                "docStart": 4,
                "docEnd": 5
            }]
        }]
    }))
    .unwrap();

    assert_eq!(caret_rect(&dl, 4).unwrap().x, 100.0);
    assert_eq!(caret_rect(&dl, 5).unwrap().x, 140.0);
}

#[test]
fn range_rects_span_pages() {
    let dl = build("multi-page-paragraph-overflow");
    // blocks 0..9 at positions i*15+1..i*15+13; select across the page break
    let rects = range_rects(&dl, 1, 148);
    let pages: std::collections::BTreeSet<usize> = rects.iter().map(|r| r.page_index).collect();
    assert_eq!(pages.into_iter().collect::<Vec<_>>(), vec![0, 1]);
    assert_eq!(rects.len(), 10);
}

#[test]
fn page_geometry_metadata_uses_authored_margins_and_columns() {
    let input = serde_json::json!({
        "measured": [],
        "options": {},
        "layout": { "pages": [{
            "size": { "w": 500.0, "h": 700.0 },
            "margins": { "top": 60.0, "right": 40.0, "bottom": 80.0, "left": 50.0 },
            "columns": {
                "count": 3,
                "gap": 12.0,
                "equalWidth": false,
                "columns": [
                    { "width": 100.0, "space": 10.0 },
                    { "width": 140.0, "space": 20.0 },
                    {}
                ]
            },
            "fragments": []
        }] }
    });
    let json = build_display_list_json(&input.to_string()).expect("display list builds");
    let dl: DisplayList = serde_json::from_str(&json).expect("display list parses");
    let page = &dl.pages[0];
    let content = page
        .content_bounds
        .as_ref()
        .expect("content bounds emitted");
    assert_eq!(content.x.as_f64(), Some(50.0));
    assert_eq!(content.y.as_f64(), Some(60.0));
    assert_eq!(content.width.as_f64(), Some(410.0));
    assert_eq!(content.height.as_f64(), Some(560.0));

    let columns: Vec<(f64, f64)> = page
        .column_bounds
        .iter()
        .map(|bounds| (bounds.x.as_f64().unwrap(), bounds.width.as_f64().unwrap()))
        .collect();
    // The missing third width receives the remaining authored content budget:
    // 410 - gaps(10+20) - known widths(100+140) = 140.
    assert_eq!(columns, vec![(50.0, 100.0), (160.0, 140.0), (320.0, 140.0)]);
}

// ---------------------------------------------------------------------------
// block identity for string ids (blockKey), table cell structure, alt text
// ---------------------------------------------------------------------------

fn doc_attrs(p: &Primitive) -> Option<&DocAttrs> {
    match p {
        Primitive::Text(t) => Some(&t.attrs),
        Primitive::GlyphRun(g) => Some(&g.attrs),
        Primitive::Rect(r) => Some(&r.attrs),
        Primitive::Image(i) => Some(&i.attrs),
        Primitive::Shape(s) => Some(&s.attrs),
        Primitive::Decoration(d) => Some(&d.attrs),
        Primitive::Line(_) => None,
    }
}

fn chart_text_prims(prims: &[Primitive]) -> Vec<&docx_layout::display_list::TextRunPrimitive> {
    prims
        .iter()
        .filter_map(|p| match p {
            Primitive::Text(t) => Some(t),
            _ => None,
        })
        .collect()
}

fn line_prims(prims: &[Primitive]) -> Vec<&docx_layout::display_list::LinePrimitive> {
    prims
        .iter()
        .filter_map(|p| match p {
            Primitive::Line(l) => Some(l),
            _ => None,
        })
        .collect()
}

fn chart_display_list(chart_type: &str) -> DisplayList {
    let input = serde_json::json!({
        "measured": [{
            "block": {
                "kind": "chart",
                "id": 42,
                "width": 260.0,
                "height": 180.0,
                "docStart": 4,
                "docEnd": 5,
                "chart": {
                    "type": "chart",
                    "chartType": chart_type,
                    "title": if chart_type == "pie" { "Share" } else { "Revenue" },
                    "legend": { "position": "right", "visible": true },
                    "series": [{
                        "name": "North",
                        "categories": ["Q1", "Q2"],
                        "values": [10.0, 20.0],
                        "color": "#4472C4"
                    }],
                    "axes": { "value": { "min": 0.0, "max": 25.0 } }
                }
            },
            "measure": { "kind": "chart", "width": 260.0, "height": 180.0 }
        }],
        "options": {},
        "layout": { "pages": [{
            "size": { "w": 400.0, "h": 300.0 },
            "margins": {},
            "fragments": [{
                "kind": "chart",
                "blockId": 42,
                "x": 50.0,
                "y": 40.0,
                "width": 260.0,
                "height": 180.0,
                "docStart": 4,
                "docEnd": 5
            }]
        }] }
    });
    let json = build_display_list_json(&input.to_string()).expect("chart display list builds");
    serde_json::from_str(&json).unwrap()
}

#[test]
fn chart_column_block_emits_axes_bars_title_and_a11y_label() {
    let dl = chart_display_list("column");
    let prims = &dl.pages[0].primitives;
    let rects = rect_prims(prims);
    let texts = chart_text_prims(prims);
    let lines = line_prims(prims);

    assert!(
        rects.len() >= 4,
        "background, bars, and legend swatch should be rect primitives"
    );
    assert!(
        lines.len() >= 6,
        "column charts should emit axes and gridline primitives"
    );
    assert!(
        texts.iter().any(|t| t.text == "Revenue"),
        "chart title missing"
    );
    assert!(
        texts.iter().any(|t| t.text == "Q1") && texts.iter().any(|t| t.text == "Q2"),
        "category labels missing"
    );

    let chart_attrs = doc_attrs(&prims[0])
        .and_then(|a| a.chart.as_ref())
        .expect("chart primitives carry an accessibility label");
    assert_eq!(
        chart_attrs.label,
        "Revenue, column chart, 1 series, 2 categories"
    );
}

#[test]
fn chart_pie_block_emits_wedge_shapes_and_category_legend() {
    let dl = chart_display_list("pie");
    let prims = &dl.pages[0].primitives;
    let shapes = shape_prims(prims);
    let texts = chart_text_prims(prims);

    assert!(
        shapes.len() >= 2,
        "pie chart should emit one shape per wedge"
    );
    assert!(
        shapes.iter().all(|s| s
            .geometry_path
            .iter()
            .any(|cmd| matches!(cmd, ShapePathCommand::Close))),
        "pie wedges should be closed shape paths"
    );
    assert!(
        texts.iter().any(|t| t.text == "Share"),
        "pie chart title missing"
    );
    assert!(
        texts.iter().any(|t| t.text == "Q1") && texts.iter().any(|t| t.text == "Q2"),
        "pie legend should use category labels"
    );

    let label = shapes[0].attrs.chart.as_ref().map(|c| c.label.as_str());
    assert_eq!(label, Some("Share, pie chart, 1 series, 2 categories"));
}

/// live-pipeline inputs use compound STRING block ids (`block-N`); the
/// contract carries them as `blockKey` while numeric ids keep `blockId` —
/// identical geometry, only the identity field changes
#[test]
fn string_block_ids_carry_block_key() {
    let input = std::fs::read_to_string(fixture_path("single-page-multi-paragraph", "input"))
        .expect("input fixture");
    let mut v: serde_json::Value = serde_json::from_str(&input).unwrap();

    // rewrite every numeric block id to the live pipeline's `block-N` shape
    for mb in v["measured"].as_array_mut().unwrap() {
        let id = mb["block"]["id"].clone();
        mb["block"]["id"] = serde_json::json!(format!("block-{id}"));
    }
    for page in v["layout"]["pages"].as_array_mut().unwrap() {
        for frag in page["fragments"].as_array_mut().unwrap() {
            let id = frag["blockId"].clone();
            frag["blockId"] = serde_json::json!(format!("block-{id}"));
        }
    }

    let numeric_out = build_display_list_json(&input).unwrap();
    let string_out = build_display_list_json(&v.to_string()).unwrap();

    let numeric: DisplayList = serde_json::from_str(&numeric_out).unwrap();
    let string: DisplayList = serde_json::from_str(&string_out).unwrap();

    let mut checked = 0;
    for (np, sp) in numeric.pages[0]
        .primitives
        .iter()
        .zip(&string.pages[0].primitives)
    {
        let (Some(na), Some(sa)) = (doc_attrs(np), doc_attrs(sp)) else {
            continue;
        };
        let id = na.block_id.as_ref().expect("numeric build carries blockId");
        assert_eq!(na.block_key, None, "numeric build must not emit blockKey");
        assert_eq!(
            sa.block_key.as_deref(),
            Some(format!("block-{id}").as_str()),
            "string build carries the raw id as blockKey"
        );
        assert_eq!(sa.block_id, None, "string ids have no numeric identity");
        checked += 1;
    }
    assert!(checked > 0, "no attributed primitives compared");

    // identity fields are the ONLY delta: strip them and the builds match
    let strip = |json: &str| -> serde_json::Value {
        let mut v: serde_json::Value = serde_json::from_str(json).unwrap();
        fn walk(v: &mut serde_json::Value) {
            match v {
                serde_json::Value::Object(o) => {
                    o.remove("blockId");
                    o.remove("blockKey");
                    for x in o.values_mut() {
                        walk(x);
                    }
                }
                serde_json::Value::Array(a) => {
                    for x in a {
                        walk(x);
                    }
                }
                _ => {}
            }
        }
        walk(&mut v);
        v
    };
    assert_eq!(strip(&numeric_out), strip(&string_out));
}

/// compose the `{ measured, options, layout }` build input for a golden
/// scenario whose fixture pins only the paginator pair
fn compose_input(name: &str) -> String {
    let input = std::fs::read_to_string(fixture_path(name, "input")).expect("input fixture");
    let golden = std::fs::read_to_string(fixture_path(name, "golden")).expect("golden fixture");
    let mut v: serde_json::Value = serde_json::from_str(&input).unwrap();
    v["layout"] = serde_json::from_str(&golden).unwrap();
    v.to_string()
}

// vertically-merged-cell-continuation: table 60, colw [100,100]; cell (0,0)
// spans 3 rows in column 0, cells (0,1)/(1,0)/(2,0) land in column 1
#[test]
fn cell_structure_rides_on_table_cell_primitives() {
    let json = build_display_list_json(&compose_input("vertically-merged-cell-continuation"))
        .expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    assert_eq!(dl.pages.len(), 2);

    let cells_on = |page: usize| -> Vec<TableCellRef> {
        dl.pages[page]
            .primitives
            .iter()
            .filter_map(doc_attrs)
            .filter_map(|a| a.cell.as_deref().cloned())
            .collect()
    };

    let page0 = cells_on(0);
    assert!(!page0.is_empty(), "page 0 emits cell-attributed primitives");
    // the vmerge anchor: row 0, column 0, spanning 3 rows
    assert!(
        page0.iter().any(|c| c.row == 0
            && c.col == 0
            && c.row_span == 3
            && c.col_span == 1
            && c.continuation.is_none()),
        "anchor cell (0,0) rowSpan 3 missing: {page0:?}"
    );
    // vmerge pushes the row-1 and row-2 cells onto the column-1 grid slot
    for (row, col) in [(0, 1), (1, 1), (2, 1)] {
        assert!(
            page0
                .iter()
                .any(|c| c.row == row && c.col == col && c.row_span == 1),
            "cell ({row},{col}) missing on page 0: {page0:?}"
        );
    }

    // continuation page: the visible content is the vmerge cell's clipped
    // slice — every ref keeps the anchor's (0,0) grid slot, spans, and the
    // continuation flag (row 2's own one-line cell sits above the clip window)
    let page1 = cells_on(1);
    assert!(!page1.is_empty(), "continuation page emits cell refs");
    for c in &page1 {
        assert_eq!(
            (c.row, c.col, c.row_span, c.col_span, c.continuation),
            (0, 0, 3, 1, Some(true)),
            "continuation slice must keep the anchor cell's grid slot"
        );
    }
}

/// a vertically-merged cell whose span crosses the page break re-paints on
/// the continuation page flagged `continuation: true` with doc positions
/// stripped — the data-vmerge-continuation analogue
#[test]
fn vmerge_continuation_slice_is_flagged_and_unselectable() {
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 7, "rows": [
                { "cells": [
                    { "rowSpan": 2, "background": "#ffcc00",
                      "blocks": [{ "kind": "paragraph", "id": 700, "pmStart": 2, "pmEnd": 6,
                                   "runs": [{ "kind": "text", "text": "span", "pmStart": 2 }] }] },
                    { "blocks": [{ "kind": "paragraph", "id": 701, "pmStart": 8, "pmEnd": 10,
                                   "runs": [{ "kind": "text", "text": "b", "pmStart": 8 }] }] }
                ] },
                { "cells": [
                    { "blocks": [{ "kind": "paragraph", "id": 702, "pmStart": 12, "pmEnd": 14,
                                   "runs": [{ "kind": "text", "text": "c", "pmStart": 12 }] }] }
                ] }
            ] },
            "measure": { "kind": "table", "columnWidths": [100.0, 100.0], "totalHeight": 48.0,
                "rows": [
                    { "height": 24.0, "cells": [
                        { "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 4,
                                        "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] },
                        { "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                        "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }
                    ] },
                    { "height": 24.0, "cells": [
                        { "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                        "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }
                    ] }
                ] }
        }],
        "options": {},
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "table", "blockId": 7, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "rowStart": 0, "rowEnd": 1, "carriedToNext": true } ] },
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "table", "blockId": 7, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "rowStart": 1, "rowEnd": 2, "carriedFromPrev": true } ] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();

    // page 1: the anchor paints normally, no continuation flag anywhere
    let page0_flagged = dl.pages[0]
        .primitives
        .iter()
        .filter_map(doc_attrs)
        .filter_map(|a| a.cell.as_ref())
        .any(|c| c.continuation == Some(true));
    assert!(!page0_flagged, "anchor page must not flag continuation");

    // page 2: the re-painted vmerge slice keeps the anchor's row/col, is
    // flagged, and carries no doc positions (not selectable)
    let cont: Vec<&DocAttrs> = dl.pages[1]
        .primitives
        .iter()
        .filter_map(doc_attrs)
        .filter(|a| {
            a.cell
                .as_ref()
                .is_some_and(|c| c.continuation == Some(true))
        })
        .collect();
    assert!(!cont.is_empty(), "continuation slice emitted no primitives");
    for a in &cont {
        let c = a.cell.as_ref().unwrap();
        assert_eq!((c.row, c.col, c.row_span, c.col_span), (0, 0, 2, 1));
        assert_eq!(a.doc_start, None, "continuation slices are not selectable");
        assert_eq!(a.doc_end, None);
    }

    // the row the continuation page actually owns is selectable and unflagged
    assert!(
        dl.pages[1]
            .primitives
            .iter()
            .filter_map(doc_attrs)
            .any(|a| a.doc_start.is_some()
                && a.cell
                    .as_ref()
                    .is_some_and(|c| c.row == 1 && c.col == 1 && c.continuation.is_none())),
        "row-1 cell content missing on page 2"
    );
}

#[test]
fn diagonal_borders_keep_their_slope_across_a_page_break() {
    let diagonal = serde_json::json!({ "style": "single", "width": 1, "color": "#000000" });
    let empty = serde_json::json!({ "blocks": [] });
    let fragment = |row: u32| {
        serde_json::json!({ "size": { "w": 400, "h": 200 }, "margins": {}, "fragments": [{
            "kind": "table", "blockId": 7, "x": 50, "y": 50, "width": 200, "height": 24,
            "rowStart": row, "rowEnd": row + 1,
            "carriedToNext": row == 0, "carriedFromPrev": row == 1
        }] })
    };
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 7, "rows": [
                { "cells": [
                    { "rowSpan": 2, "blocks": [],
                      "borders": { "tl2br": diagonal, "tr2bl": diagonal } },
                    empty
                ] },
                { "cells": [empty] }
            ] },
            "measure": { "kind": "table", "columnWidths": [100, 100], "totalHeight": 48,
                "rows": [
                    { "height": 24, "cells": [empty, empty] },
                    { "height": 24, "cells": [empty] }
                ] }
        }],
        "options": {},
        "layout": { "pages": [fragment(0), fragment(1)] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let display: serde_json::Value = serde_json::from_str(&json).unwrap();
    let slanted = |page: usize| -> Vec<[f64; 4]> {
        display["pages"][page]["primitives"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|p| p["kind"] == "line" && p["x1"] != p["x2"] && p["y1"] != p["y2"])
            .map(|p| ["x1", "y1", "x2", "y2"].map(|key| p[key].as_f64().unwrap()))
            .collect()
    };
    assert_eq!(
        slanted(0),
        [[50.0, 50.0, 100.0, 74.0], [150.0, 50.0, 100.0, 74.0]]
    );
    assert_eq!(
        slanted(1),
        [[100.0, 50.0, 150.0, 74.0], [100.0, 50.0, 50.0, 74.0]]
    );
}

#[test]
fn a_diagonal_border_crosses_a_row_broken_inside_its_cells_once() {
    let diagonal = serde_json::json!({ "style": "single", "width": 1, "color": "#000000" });
    let fragment = |height: u32, clips: [[u32; 2]; 2], edges: serde_json::Value| {
        let mut table = serde_json::json!({
            "kind": "table", "blockId": 7, "x": 50, "y": 50, "width": 200, "height": height,
            "rowStart": 0, "rowEnd": 1,
            "cellClips": [
                { "row": 0, "cell": 0, "top": clips[0][0], "bottom": clips[0][1] },
                { "row": 0, "cell": 1, "top": clips[1][0], "bottom": clips[1][1] }
            ]
        });
        table
            .as_object_mut()
            .unwrap()
            .extend(edges.as_object().unwrap().clone());
        serde_json::json!({ "size": { "w": 400, "h": 200 }, "margins": {}, "fragments": [table] })
    };
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 7, "rows": [{ "cells": [
                { "blocks": [] },
                { "blocks": [], "borders": { "tl2br": diagonal, "tr2bl": diagonal } }
            ] }] },
            "measure": { "kind": "table", "columnWidths": [100, 100], "totalHeight": 100,
                "rows": [{ "height": 100, "cells": [
                    { "blocks": [], "height": 60 }, { "blocks": [], "height": 100 }
                ] }] }
        }],
        "options": {},
        "layout": { "pages": [
            fragment(40, [[0, 40], [0, 30]], serde_json::json!({ "clipBottom": 40, "carriedToNext": true })),
            fragment(40, [[40, 60], [30, 70]], serde_json::json!({
                "clipTop": 40, "clipBottom": 80, "carriedFromPrev": true, "carriedToNext": true
            })),
            fragment(30, [[60, 60], [70, 100]], serde_json::json!({ "clipTop": 80, "carriedFromPrev": true }))
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let display: serde_json::Value = serde_json::from_str(&json).unwrap();
    let slanted = |page: usize| -> Vec<[f64; 4]> {
        display["pages"][page]["primitives"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|p| p["kind"] == "line" && p["x1"] != p["x2"] && p["y1"] != p["y2"])
            .map(|p| ["x1", "y1", "x2", "y2"].map(|key| p[key].as_f64().unwrap()))
            .collect()
    };
    let pages = [slanted(0), slanted(1), slanted(2)];
    for (line, (start, end)) in [(150.0, 250.0), (250.0, 150.0)].into_iter().enumerate() {
        let parts = pages.each_ref().map(|page| page[line]);
        assert_eq!((parts[0][0], parts[2][2]), (start, end), "{parts:?}");
        assert_eq!(parts[0][2], parts[1][0], "{parts:?}");
        assert_eq!(parts[1][2], parts[2][0], "{parts:?}");
        assert_eq!(
            parts.map(|part| (part[1], part[3])),
            [(50.0, 90.0), (50.0, 90.0), (50.0, 80.0)]
        );
    }
}

#[test]
fn diagonal_borders_are_clipped_to_a_cell_that_has_a_size() {
    let diagonal = serde_json::json!({ "style": "single", "width": 8, "color": "#000000" });
    let lines = |width: f64, height: f64| -> Vec<serde_json::Value> {
        let input = serde_json::json!({
            "measured": [{
                "block": { "kind": "table", "id": 7, "rows": [{ "cells": [
                    { "blocks": [], "borders": { "tl2br": diagonal, "tr2bl": diagonal } }
                ] }] },
                "measure": { "kind": "table", "columnWidths": [width], "totalHeight": height,
                    "rows": [{ "height": height, "cells": [{ "blocks": [] }] }] }
            }],
            "options": {},
            "layout": { "pages": [{
                "size": { "w": 400, "h": 200 }, "margins": {}, "fragments": [{
                    "kind": "table", "blockId": 7, "x": 50, "y": 50, "width": width,
                    "height": height, "rowStart": 0, "rowEnd": 1
                }]
            }] }
        });
        let json = build_display_list_json(&input.to_string()).expect("builds");
        let display: serde_json::Value = serde_json::from_str(&json).unwrap();
        let primitives = display["pages"][0]["primitives"].as_array().unwrap();
        let line = |p: &&serde_json::Value| p["kind"] == "line";
        primitives.iter().filter(line).cloned().collect()
    };
    let painted = lines(100.0, 24.0);
    assert_eq!(painted.len(), 2);
    for line in painted {
        let clip = &line["clipGroup"]["clip"];
        assert_eq!(
            ["x", "y", "w", "h"].map(|key| clip[key].as_f64().unwrap()),
            [50.0, 50.0, 100.0, 24.0]
        );
    }
    assert!(lines(0.0, 24.0).is_empty());
    assert!(lines(100.0, 0.0).is_empty());
}

#[test]
fn continued_cells_paint_below_repeated_headers() {
    let paragraph = |id: u64, texts: &[&str]| {
        serde_json::json!({
            "kind": "paragraph", "id": id, "pmStart": id, "pmEnd": id + 80,
            "runs": texts.iter().enumerate().map(|(i, text)| serde_json::json!({
                "kind": "text", "text": text, "pmStart": id + i as u64 * 20
            })).collect::<Vec<_>>()
        })
    };
    let paragraph_measure = |texts: &[&str]| {
        serde_json::json!({
            "kind": "paragraph", "totalHeight": texts.len() * 24,
            "lines": texts.iter().enumerate().map(|(i, text)| serde_json::json!({
                "headRun": i, "headChar": 0, "tailRun": i, "tailChar": text.len(),
                "width": 80, "ascent": 12, "descent": 4, "lineHeight": 24
            })).collect::<Vec<_>>()
        })
    };
    let cell = |id, texts: &[&str]| serde_json::json!({ "blocks": [paragraph(id, texts)] });
    let cell_measure = |texts: &[&str]| serde_json::json!({ "blocks": [paragraph_measure(texts)] });
    let continued = [
        "consumed-one",
        "consumed-two",
        "continued-one",
        "continued-two",
    ];
    for split_row in [false, true] {
        for repeat_headers in [false, true] {
            let mut spanning_cell = cell(700, &continued);
            spanning_cell["rowSpan"] = serde_json::json!(if split_row { 1 } else { 2 });
            spanning_cell["background"] = serde_json::json!("#ffee99");
            spanning_cell["borders"] = serde_json::json!({
                "left": { "width": 1, "color": "#000000" },
                "right": { "width": 1, "color": "#000000" }
            });
            let header_count = if repeat_headers { 2 } else { 0 };
            let body_top = 50.0 + header_count as f64 * 24.0;
            let mut input = serde_json::json!({
                "measured": [{
                    "block": { "kind": "table", "id": 7, "rows": [
                        { "isHeader": true, "cells": [cell(100, &["header-one"])] },
                        { "isHeader": true, "cells": [cell(200, &["header-two"])] },
                        { "cells": [spanning_cell, cell(800, &["first-body"])] },
                        { "cells": [cell(900, &["next-body"])] }
                    ] },
                    "measure": { "kind": "table", "columnWidths": [100, 100],
                        "totalHeight": if split_row { 192 } else { 144 }, "rows": [
                            { "height": 24, "cells": [cell_measure(&["header-one"])] },
                            { "height": 24, "cells": [cell_measure(&["header-two"])] },
                            { "height": if split_row { 96 } else { 48 }, "cells": [
                                cell_measure(&continued), cell_measure(&["first-body"])
                            ] },
                            { "height": 48, "cells": [cell_measure(&["next-body"])] }
                        ] }
                }],
                "options": {},
                "layout": { "pages": [
                    { "size": { "w": 400, "h": 200 }, "margins": {}, "fragments": [
                        { "kind": "table", "blockId": 7, "x": 50, "y": 50,
                          "width": 200, "height": 96, "rowStart": 0, "rowEnd": 3,
                          "carriedToNext": true }
                    ] },
                    { "size": { "w": 400, "h": 200 }, "margins": {}, "fragments": [
                        { "kind": "table", "blockId": 7, "x": 50, "y": 50,
                          "width": 200, "height": 48 + header_count * 24,
                          "rowStart": if split_row { 2 } else { 3 },
                          "rowEnd": if split_row { 3 } else { 4 },
                          "clipTop": if split_row { 48 } else { 0 },
                          "headerRowCount": header_count, "carriedFromPrev": true }
                    ] }
                ] }
            });
            if split_row {
                input["layout"]["pages"][0]["fragments"][0]["clipBottom"] = serde_json::json!(48);
            }
            let json = build_display_list_json(&input.to_string()).expect("builds");
            let dl: DisplayList = serde_json::from_str(&json).unwrap();
            let texts = |page: usize| {
                dl.pages[page]
                    .primitives
                    .iter()
                    .filter_map(|p| match p {
                        Primitive::Text(t) => Some(t.text.as_str()),
                        _ => None,
                    })
                    .collect::<Vec<_>>()
            };
            let first = texts(0);
            for text in [
                "header-one",
                "header-two",
                "consumed-one",
                "consumed-two",
                "first-body",
            ] {
                assert!(first.contains(&text), "first-page text missing: {text}");
            }
            let next = texts(1);
            assert!(!next.contains(&"consumed-one"));
            assert!(!next.contains(&"consumed-two"));
            for text in ["continued-one", "continued-two"] {
                assert!(next.contains(&text), "continued text missing: {text}");
            }
            if !split_row {
                assert!(next.contains(&"next-body"));
            }
            for text in ["header-one", "header-two"] {
                assert_eq!(next.contains(&text), repeat_headers);
            }
            let mut continued_primitives = 0;
            for primitive in &dl.pages[1].primitives {
                let Some(attrs) = doc_attrs(primitive) else {
                    continue;
                };
                let Some(cell) = &attrs.cell else { continue };
                let clip = attrs.clip_group.as_ref().unwrap().clip.as_ref().unwrap();
                let top = clip.y.as_ref().unwrap().as_f64().unwrap();
                if cell.row >= 2 {
                    assert!(
                        top >= body_top,
                        "body cell paints into repeated header: {primitive:?}"
                    );
                } else {
                    assert!(top < body_top, "repeated header was clipped away");
                }
                if cell.row == 2 && cell.col == 0 {
                    continued_primitives += 1;
                    assert_eq!(cell.continuation, (!split_row).then_some(true));
                }
            }
            assert!(continued_primitives > 0);
        }
    }
}

/// Cell floats preserve cell-relative geometry and paint order.
#[test]
fn cell_anchored_floating_images_paint_at_cell_relative_geometry() {
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 9, "rows": [
                { "cells": [
                    { "blocks": [{ "kind": "paragraph", "id": 900, "pmStart": 2, "pmEnd": 5, "runs": [
                        { "kind": "text", "text": "hi", "pmStart": 2, "pmEnd": 4 },
                        // flush-right square wrap (front layer)
                        { "kind": "image", "src": "rIdFront", "width": 40.0, "height": 30.0,
                          "wrapType": "square", "cssFloat": "right", "alt": "front logo",
                          "pmStart": 4, "pmEnd": 5 },
                        // top-left behind-doc float (behind layer)
                        { "kind": "image", "src": "rIdBehind", "width": 30.0, "height": 20.0,
                          "wrapType": "behind",
                          "position": { "horizontal": { "align": "left" },
                                        "vertical": { "align": "top" } },
                          "pmStart": 5, "pmEnd": 6 }
                    ] }] }
                ] }
            ] },
            "measure": { "kind": "table", "columnWidths": [200.0], "totalHeight": 100.0,
                "rows": [
                    { "height": 100.0, "cells": [
                        { "width": 200.0, "height": 24.0, "blocks": [{ "kind": "paragraph",
                            "totalHeight": 24.0,
                            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 2,
                                        "width": 14.0, "ascent": 12.0, "descent": 4.0,
                                        "lineHeight": 24.0 }] }] }
                    ] }
                ] }
        }],
        "options": {},
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
                { "kind": "table", "blockId": 9, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 100.0, "rowStart": 0, "rowEnd": 1 } ] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    let prims = &dl.pages[0].primitives;

    let image = |rel: &str| {
        prims
            .iter()
            .find_map(|p| match p {
                Primitive::Image(i) if i.rel_id == rel => Some(i),
                _ => None,
            })
            .unwrap_or_else(|| panic!("cell float {rel} not emitted"))
    };
    let nf = |n: &serde_json::Number| n.as_f64().unwrap();

    let front = image("rIdFront");
    assert!(
        (nf(&front.x) - 203.0).abs() < 0.001,
        "front x {:?}",
        front.x
    );
    assert!((nf(&front.y) - 50.0).abs() < 0.001, "front y {:?}", front.y);
    assert!((nf(&front.w) - 40.0).abs() < 0.001);
    assert!((nf(&front.h) - 30.0).abs() < 0.001);
    assert_eq!(front.alt_text.as_deref(), Some("front logo"));
    let fc = front
        .attrs
        .cell
        .as_ref()
        .expect("front float carries a cell ref");
    assert_eq!((fc.row, fc.col, fc.col_span), (0, 0, 1));
    // a selectable cell keeps the run's doc positions
    assert_eq!(front.attrs.doc_start, Some(4));
    assert_eq!(front.attrs.doc_end, Some(5));

    // behind float sits at the cell content-box top-left
    let behind = image("rIdBehind");
    assert!(
        (nf(&behind.x) - 57.0).abs() < 0.001,
        "behind x {:?}",
        behind.x
    );
    assert!(
        (nf(&behind.y) - 50.0).abs() < 0.001,
        "behind y {:?}",
        behind.y
    );
    assert!(
        behind.attrs.cell.is_some(),
        "behind float carries a cell ref"
    );

    // paint order: behind float under the cell text, front float over it
    let pos = |pred: &dyn Fn(&Primitive) -> bool| prims.iter().position(pred).unwrap();
    let behind_idx = pos(&|p| matches!(p, Primitive::Image(i) if i.rel_id == "rIdBehind"));
    let front_idx = pos(&|p| matches!(p, Primitive::Image(i) if i.rel_id == "rIdFront"));
    let text_idx = pos(&|p| matches!(p, Primitive::Text(t) if t.text == "hi"));
    assert!(
        behind_idx < text_idx,
        "behind float must paint under the cell text"
    );
    assert!(
        front_idx > text_idx,
        "front float must paint over the cell text"
    );

    // inline text is unaffected — the floating runs never paint in the line flow
    assert_eq!(
        prims
            .iter()
            .filter(|p| matches!(p, Primitive::Text(_)))
            .count(),
        1,
        "the two floating image runs must not paint inline"
    );
}

/// the measured line window rides on paragraph fragments the mirror surfaces as
/// a paragraph wrapper (body/HF/text box) via `fromLine`/`toLine`; table-cell
/// paragraphs omit it (rendered as ARIA cells, no fragment node)
#[test]
fn paragraph_line_range_stamps_body_but_not_cells() {
    let input = serde_json::json!({
        "measured": [
            { "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 4,
                  "runs": [{ "kind": "text", "text": "body", "pmStart": 1, "pmEnd": 5 }] },
              "measure": { "kind": "paragraph", "totalHeight": 24.0,
                  "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 4,
                              "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] } },
            { "block": { "kind": "table", "id": 2, "rows": [
                  { "cells": [{ "blocks": [{ "kind": "paragraph", "id": 200, "pmStart": 8, "pmEnd": 10,
                      "runs": [{ "kind": "text", "text": "c", "pmStart": 8, "pmEnd": 9 }] }] }] } ] },
              "measure": { "kind": "table", "columnWidths": [100.0], "totalHeight": 24.0, "rows": [
                  { "height": 24.0, "cells": [{ "width": 100.0, "height": 24.0, "blocks": [
                      { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                          { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                            "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] } ] } }
        ],
        "options": {},
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 4 },
                { "kind": "table", "blockId": 2, "x": 50.0, "y": 80.0, "width": 100.0,
                  "height": 24.0, "rowStart": 0, "rowEnd": 1 }
            ] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();

    // body paragraph text carries the fragment's line window
    let body = dl.pages[0]
        .primitives
        .iter()
        .find_map(|p| match p {
            Primitive::Text(t) if t.text == "body" => Some(&t.attrs),
            _ => None,
        })
        .expect("body text emitted");
    assert_eq!(body.from_line, Some(0), "body fragment carries fromLine");
    assert_eq!(body.to_line, Some(1), "body fragment carries toLine");

    // table-cell paragraph text does NOT (surfaces as an ARIA cell)
    let cell = dl.pages[0]
        .primitives
        .iter()
        .find_map(|p| match p {
            Primitive::Text(t) if t.text == "c" => Some(&t.attrs),
            _ => None,
        })
        .expect("cell text emitted");
    assert_eq!(cell.from_line, None, "cell paragraphs omit the line range");
    assert_eq!(cell.to_line, None);
    assert!(cell.cell.is_some(), "cell text still carries its grid ref");
}

/// image alt text (`wp:docPr` descr → ImageRun/ImageBlock `alt`) threads onto
/// image primitives as `altText`, empty values drop, oversized values cap
#[test]
fn image_alt_text_threads_and_caps() {
    let long_alt: String = "a".repeat(MAX_ALT_TEXT_CHARS + 500);
    let input = serde_json::json!({
        "measured": [
            { "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 3, "runs": [
                  { "kind": "image", "src": "rId9", "width": 40.0, "height": 20.0,
                    "alt": "Chart of quarterly revenue", "pmStart": 1, "pmEnd": 2 } ] },
              "measure": { "kind": "paragraph", "totalHeight": 24.0,
                  "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 0,
                              "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] } },
            { "block": { "kind": "image", "id": 2, "src": "rId10", "alt": long_alt },
              "measure": { "kind": "image", "width": 60.0, "height": 30.0 } },
            { "block": { "kind": "image", "id": 3, "src": "rId11", "alt": "" },
              "measure": { "kind": "image", "width": 10.0, "height": 10.0 } }
        ],
        "options": {},
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 3 },
                { "kind": "image", "blockId": 2, "x": 50.0, "y": 80.0, "width": 60.0, "height": 30.0 },
                { "kind": "image", "blockId": 3, "x": 50.0, "y": 120.0, "width": 10.0, "height": 10.0 }
            ] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();

    let images: Vec<_> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Image(i) => Some(i),
            _ => None,
        })
        .collect();
    assert_eq!(images.len(), 3);

    let inline = images.iter().find(|i| i.rel_id == "rId9").unwrap();
    assert_eq!(
        inline.alt_text.as_deref(),
        Some("Chart of quarterly revenue")
    );

    let capped = images.iter().find(|i| i.rel_id == "rId10").unwrap();
    assert_eq!(
        capped.alt_text.as_ref().map(|s| s.chars().count()),
        Some(MAX_ALT_TEXT_CHARS),
        "oversized alt text must cap at MAX_ALT_TEXT_CHARS"
    );

    let empty = images.iter().find(|i| i.rel_id == "rId11").unwrap();
    assert_eq!(
        empty.alt_text, None,
        "an empty alt attribute resolves to None"
    );
}

/// a picture's relationship id threads onto image primitives as
/// `relationshipId`, also when its source is empty; an absent or oversized
/// one is left out of the primitive and its JSON
#[test]
fn image_relationship_id_threads_and_drops_oversized() {
    let max = docx_layout::display_list::MAX_RELATIONSHIP_ID_CHARS;
    let input = serde_json::json!({
        "measured": [
            { "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 3, "runs": [
                  { "kind": "image", "src": "", "relationshipId": "rIdLost", "width": 40.0,
                    "height": 20.0, "pmStart": 1, "pmEnd": 2 } ] },
              "measure": { "kind": "paragraph", "totalHeight": 24.0,
                  "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 0,
                              "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] } },
            { "block": { "kind": "image", "id": 2, "src": "b", "relationshipId": "r".repeat(max) },
              "measure": { "kind": "image", "width": 60.0, "height": 30.0 } },
            { "block": { "kind": "image", "id": 3, "src": "c", "relationshipId": "r".repeat(max + 1) },
              "measure": { "kind": "image", "width": 10.0, "height": 10.0 } },
            { "block": { "kind": "image", "id": 4, "src": "d" },
              "measure": { "kind": "image", "width": 10.0, "height": 10.0 } }
        ],
        "options": {},
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 3 },
                { "kind": "image", "blockId": 2, "x": 50.0, "y": 80.0, "width": 60.0, "height": 30.0 },
                { "kind": "image", "blockId": 3, "x": 50.0, "y": 120.0, "width": 10.0, "height": 10.0 },
                { "kind": "image", "blockId": 4, "x": 80.0, "y": 120.0, "width": 10.0, "height": 10.0 }
            ] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    let mut named: Vec<(&str, Option<usize>)> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Image(i) => Some((
                i.rel_id.as_str(),
                i.relationship_id.as_ref().map(|id| id.chars().count()),
            )),
            _ => None,
        })
        .collect();
    named.sort();
    assert_eq!(
        named,
        vec![("", Some(7)), ("b", Some(max)), ("c", None), ("d", None)],
        "a relationship id past MAX_RELATIONSHIP_ID_CHARS is dropped, not cut"
    );
    assert_eq!(
        json.matches("\"relationshipId\"").count(),
        2,
        "a picture without a relationship id serializes as before"
    );
}

#[test]
fn text_watermark_emits_rotated_translucent_text_primitive() {
    let input = serde_json::json!({
        "measured": [],
        "options": {},
        "headersFooters": {
            "variants": [],
            "watermark": {
                "kind": "text",
                "text": "DRAFT",
                "font": "Calibri",
                "color": "#C0C0C0",
                "semitransparent": true,
                "layout": "diagonal"
            }
        },
        "layout": { "pages": [
            { "number": 1, "size": { "w": 816.0, "h": 1056.0 },
              "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
              "fragments": [] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    assert_eq!(dl.pages[0].primitives.len(), 1);
    assert_eq!(dl.pages[0].watermark_primitive_count, Some(1));
    let Primitive::Text(t) = &dl.pages[0].primitives[0] else {
        panic!("watermark should emit text");
    };
    assert_eq!(t.text, "DRAFT");
    assert_eq!(t.color, "#C0C0C0");
    assert_eq!(t.font, "400 180px Calibri, sans-serif");
    assert_eq!(t.opacity.as_ref().and_then(|n| n.as_f64()), Some(0.5));
    assert_eq!(
        t.rotation_deg.as_ref().and_then(|n| n.as_f64()),
        Some(-45.0)
    );
    assert_eq!(t.x.as_f64(), Some(129.0));
    assert_eq!(t.baseline_y.as_f64(), Some(564.0));
    assert_eq!(t.width.as_f64(), Some(558.0));
    assert_eq!(t.attrs.doc_start, None);
}

#[test]
fn text_watermark_paints_its_face_unbolded_at_its_fill_opacity() {
    for (semitransparent, opacity) in [(true, Some(0.5)), (false, None)] {
        let input = serde_json::json!({
            "measured": [],
            "options": {},
            "headersFooters": {
                "variants": [],
                "watermark": {
                    "kind": "text",
                    "text": "SAMPLE",
                    "font": "Arial",
                    "color": "#808080",
                    "semitransparent": semitransparent,
                    "layout": "diagonal"
                }
            },
            "layout": { "pages": [
                { "number": 1, "size": { "w": 816.0, "h": 1056.0 },
                  "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
                  "fragments": [] }
            ] }
        });
        let json = build_display_list_json(&input.to_string()).expect("builds");
        let dl: DisplayList = serde_json::from_str(&json).unwrap();
        let Primitive::Text(t) = &dl.pages[0].primitives[0] else {
            panic!("watermark should emit text");
        };
        assert_eq!(t.font, "400 180px Arial, sans-serif");
        assert!(!t.text_outline);
        assert_eq!(t.opacity.as_ref().and_then(|n| n.as_f64()), opacity);
    }
}

#[test]
fn picture_watermark_emits_decorative_washout_image_primitive() {
    let input = serde_json::json!({
        "measured": [],
        "options": {},
        "headersFooters": {
            "variants": [],
            "watermark": {
                "kind": "picture",
                "dataUrl": "data:image/png;base64,abc",
                "relId": "rId9",
                "scale": 0.5,
                "washout": true,
                "widthEmu": 1828800,
                "heightEmu": 914400
            }
        },
        "layout": { "pages": [
            { "number": 1, "size": { "w": 816.0, "h": 1056.0 },
              "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
              "fragments": [] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    assert_eq!(dl.pages[0].primitives.len(), 1);
    assert_eq!(dl.pages[0].watermark_primitive_count, Some(1));
    let Primitive::Image(img) = &dl.pages[0].primitives[0] else {
        panic!("watermark should emit image");
    };
    assert_eq!(img.rel_id, "data:image/png;base64,abc");
    assert_eq!(img.x.as_f64(), Some(360.0));
    assert_eq!(img.y.as_f64(), Some(504.0));
    assert_eq!(img.w.as_f64(), Some(96.0));
    assert_eq!(img.h.as_f64(), Some(48.0));
    assert_eq!(img.opacity.as_ref().and_then(|n| n.as_f64()), Some(0.5));
    assert_eq!(img.filter.as_deref(), Some("brightness(1.4) contrast(0.4)"));
    assert!(img.decorative);
    assert_eq!(img.alt_text, None);
}

#[test]
fn header_text_watermark_paints_on_the_pages_its_header_heads() {
    let page = |number: u64| {
        serde_json::json!({
            "number": number, "sectionIndex": 0, "sectionPageIndex": number - 1,
            "size": { "w": 816.0, "h": 1056.0 },
            "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
            "fragments": []
        })
    };
    let input = serde_json::json!({
        "measured": [],
        "options": {},
        "headersFooters": {
            "titlePg": true,
            "variants": [
                { "rId": "rId8", "kind": "header", "type": "default", "watermark": {
                    "kind": "text",
                    "text": "SAMPLE",
                    "font": "Liberation Serif",
                    "color": "silver",
                    "semitransparent": true,
                    "layout": "diagonal",
                    "widthEmu": 6550025,
                    "heightEmu": 1871345
                } },
                { "rId": "rId11", "kind": "header", "type": "first" }
            ]
        },
        "layout": { "pages": [page(1), page(2)] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    assert!(dl.pages[0].primitives.is_empty());
    assert_eq!(dl.pages[0].watermark_primitive_count, None);
    assert_eq!(dl.pages[1].watermark_primitive_count, Some(1));
    let Primitive::Text(t) = &dl.pages[1].primitives[0] else {
        panic!("watermark should emit text");
    };
    let n = |value: &serde_json::Number| value.as_f64().unwrap();
    assert_eq!(t.text, "SAMPLE");
    assert_eq!(t.color, "silver");
    assert_eq!(t.opacity.as_ref().map(n), Some(0.5));
    assert_eq!(t.rotation_deg.as_ref().map(n), Some(-45.0));
    assert_eq!(t.font, "400 180px Liberation Serif, sans-serif");
    assert_eq!(t.horizontal_scale, None);
    assert_eq!(n(&t.x), 73.2);
    assert_eq!(n(&t.baseline_y), 564.0);
    assert_eq!(n(&t.width), 669.6);
}

#[test]
fn a_page_whose_header_has_no_watermark_ignores_the_document_watermark() {
    let watermark = serde_json::json!({"kind": "text", "text": "SAMPLE", "layout": "diagonal"});
    let page = |number: u64| {
        serde_json::json!({
            "number": number, "sectionIndex": 0, "sectionPageIndex": number - 1,
            "size": { "w": 816.0, "h": 1056.0 },
            "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
            "fragments": []
        })
    };
    let input = serde_json::json!({
        "measured": [],
        "options": {},
        "headersFooters": {
            "titlePg": true,
            "watermark": watermark,
            "variants": [
                { "rId": "rId8", "kind": "header", "type": "default", "watermark": watermark },
                { "rId": "rId11", "kind": "header", "type": "first" }
            ]
        },
        "layout": { "pages": [page(1), page(2)] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    assert_eq!(dl.pages[0].watermark_primitive_count, None);
    assert_eq!(dl.pages[1].watermark_primitive_count, Some(1));
}

#[test]
fn header_text_keeps_the_picture_fallback_for_other_headers() {
    let input = serde_json::json!({
        "measured": [], "options": {},
        "headersFooters": {
            "watermark": {"kind": "picture", "relId": "photo", "decorative": false},
            "variants": [
                {"rId": "a", "kind": "header", "type": "default",
                    "watermark": {"kind": "text", "text": "DRAFT"}},
                {"rId": "b", "kind": "header", "type": "default"}
            ]
        },
        "layout": {"pages": [
            {"number": 1, "size": {"w": 400, "h": 500}, "headerFooterRefs": {"headerDefault": "a"}},
            {"number": 2, "size": {"w": 400, "h": 500}, "headerFooterRefs": {"headerDefault": "b"}}
        ]}
    });
    let display = build_dl(&input.to_string());
    assert!(matches!(&display.pages[0].primitives[0], Primitive::Text(run) if run.text == "DRAFT"));
    assert!(
        matches!(&display.pages[1].primitives[0], Primitive::Image(image) if image.rel_id == "photo" && !image.decorative)
    );
}

#[test]
fn border_color_ignores_invalid_members_independently() {
    use serde_json::json;
    for (color, expected) in [
        (json!("ABCDEF"), "#ABCDEF"),
        (json!({"rgb":"123456","auto":true}), "#000000"),
        (
            json!({"rgb":"123456","auto":"true","themeTint":false}),
            "#123456",
        ),
        (json!({"auto":false,"rgb":"transparent"}), "transparent"),
        (json!({"themeColor":"accent1"}), "#000000"),
        (json!({"rgb":false}), "#000000"),
        (json!([{"rgb":"123456"}]), "#000000"),
        (json!(42), "#000000"),
        (json!(null), "#000000"),
    ] {
        let input = json!({
            "measured": [], "options": {"pageBorders": {"top": {"color": color}}},
            "layout": {"pages": [{"size": {"w": 300, "h": 300}, "fragments": []}]}
        });
        let dl = build_dl(&input.to_string());
        assert_eq!(
            dl.pages[0].page_borders[0].top.as_ref().unwrap().color,
            expected
        );
    }
}

#[test]
fn a_header_picture_watermark_paints_only_through_the_document_watermark() {
    let input = serde_json::json!({
        "measured": [],
        "options": {},
        "headersFooters": {
            "variants": [
                { "rId": "rId8", "kind": "header", "type": "default", "watermark": {
                    "kind": "picture",
                    "dataUrl": "data:image/png;base64,abc",
                    "relId": "rId9",
                    "washout": true,
                    "widthEmu": 1828800,
                    "heightEmu": 914400
                } }
            ]
        },
        "layout": { "pages": [
            { "number": 1, "size": { "w": 816.0, "h": 1056.0 },
              "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
              "fragments": [] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    assert_eq!(dl.pages[0].watermark_primitive_count, None);
}

#[test]
fn tracked_change_runs_emit_revision_washes_and_rules() {
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 18, "runs": [
                { "kind": "text", "text": "inserted", "pmStart": 1, "pmEnd": 9,
                  "isInsertion": true, "changeAuthor": "A", "changeDate": "2026", "changeRevisionId": 5 },
                { "kind": "text", "text": "deleted", "pmStart": 9, "pmEnd": 16,
                  "isDeletion": true, "changeAuthor": "A", "changeDate": "2026", "changeRevisionId": 6 }
            ] },
            "measure": { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": 1, "tailChar": 7,
                  "width": 120.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
            ] }
        }],
        "options": {},
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 18 }
            ] }
        ] }
    });

    // determinism: the same input builds byte-identically
    let a = build_display_list_json(&input.to_string()).expect("builds");
    let b = build_display_list_json(&input.to_string()).expect("builds");
    assert_eq!(a, b, "tracked-change build is not deterministic");

    let dl: DisplayList = serde_json::from_str(&a).unwrap();
    let decos: Vec<&DecorationPrimitive> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Decoration(d) => Some(d),
            _ => None,
        })
        .collect();

    // insertion: green wash (behind glyphs) + green dashed underline
    let ins_wash = decos
        .iter()
        .find(|d| d.deco == DecoKind::Highlight && d.color == "rgba(52, 168, 83, 0.08)")
        .expect("insertion green wash decoration missing");
    assert!(!ins_wash.dashed, "a wash is never dashed");
    assert_eq!(
        ins_wash.attrs.revision.as_ref().map(|r| r.kind),
        Some(RevisionKind::Ins),
        "the wash must carry the run's insertion revision for hit-testing"
    );

    let ins_rule = decos
        .iter()
        .find(|d| d.deco == DecoKind::Underline && d.color == "#2e7d32")
        .expect("insertion green underline decoration missing");
    assert!(ins_rule.dashed, "insertion underline must be dashed");

    // deletion: red wash (the red text + strike carry the deletion otherwise)
    assert!(
        decos
            .iter()
            .any(|d| d.deco == DecoKind::Highlight && d.color == "rgba(211, 47, 47, 0.08)"),
        "deletion red wash decoration missing"
    );
    assert!(
        decos
            .iter()
            .any(|d| d.deco == DecoKind::Strike && d.color == "#c62828"),
        "deletion strike decoration missing"
    );

    // the washes sit behind their text run: each wash precedes the text
    // primitive carrying the same revision id
    let order: Vec<&Primitive> = dl.pages[0].primitives.iter().collect();
    let wash_idx = order
        .iter()
        .position(|p| matches!(p, Primitive::Decoration(d) if d.color == "rgba(52, 168, 83, 0.08)"))
        .unwrap();
    let text_idx = order
        .iter()
        .position(|p| matches!(p, Primitive::Text(t) if t.text == "inserted"))
        .unwrap();
    assert!(
        wash_idx < text_idx,
        "insertion wash must paint behind the glyphs"
    );
}

#[derive(Debug, PartialEq)]
struct StructuralPin {
    visual: &'static str,
    scope: &'static str,
    kind: &'static str,
    revision_id: String,
    row_index: Option<u64>,
    col_index: Option<u64>,
    text: Option<String>,
    fill: Option<String>,
    x: f64,
    y: f64,
    w: f64,
    h: f64,
}

fn scope_name(scope: StructuralRevisionScope) -> &'static str {
    match scope {
        StructuralRevisionScope::Pmark => "pmark",
        StructuralRevisionScope::Table => "table",
        StructuralRevisionScope::Row => "row",
        StructuralRevisionScope::Cell => "cell",
    }
}

fn structural_kind_name(kind: StructuralRevisionKind) -> &'static str {
    match kind {
        StructuralRevisionKind::Ins => "ins",
        StructuralRevisionKind::Del => "del",
        StructuralRevisionKind::Merge => "merge",
    }
}

fn structural_pin(p: &Primitive) -> Option<StructuralPin> {
    let attrs = doc_attrs(p)?;
    let rev = attrs.structural_revision.as_ref()?;
    match p {
        Primitive::Rect(r) => Some(StructuralPin {
            visual: "rect",
            scope: scope_name(rev.scope),
            kind: structural_kind_name(rev.kind),
            revision_id: rev.revision_id.clone(),
            row_index: rev.row_index,
            col_index: rev.col_index,
            text: None,
            fill: Some(r.fill.clone()),
            x: r.x.as_f64().unwrap(),
            y: r.y.as_f64().unwrap(),
            w: r.w.as_f64().unwrap(),
            h: r.h.as_f64().unwrap(),
        }),
        Primitive::Text(t) => Some(StructuralPin {
            visual: "text",
            scope: scope_name(rev.scope),
            kind: structural_kind_name(rev.kind),
            revision_id: rev.revision_id.clone(),
            row_index: rev.row_index,
            col_index: rev.col_index,
            text: Some(t.text.clone()),
            fill: Some(t.color.clone()),
            x: t.x.as_f64().unwrap(),
            y: t.baseline_y.as_f64().unwrap(),
            w: t.width.as_f64().unwrap(),
            h: 0.0,
        }),
        _ => None,
    }
}

/// Structural tracked changes are display-list primitives, not CSS-only DOM
/// side effects: paragraph-mark changes emit a margin bar plus pilcrow, row and
/// whole-table changes emit the painter's left-margin bar, and cell changes
/// emit the top inset marker. This pins the primitives that canvas and mirror
/// consume for review/sidebar workflows.
#[test]
fn structural_revisions_emit_pinned_primitives() {
    let para = serde_json::json!({
        "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 2,
            "attrs": { "pPrIns": { "revisionId": 10, "author": "Ada", "date": "2026-01-01T00:00:00Z" } },
            "runs": [{ "kind": "text", "text": "A", "pmStart": 1, "pmEnd": 2 }] },
        "measure": { "kind": "paragraph", "totalHeight": 24.0,
            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                        "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }
    });
    let structural_table = serde_json::json!({
        "block": { "kind": "table", "id": 2, "rows": [
            { "trackedIns": { "revisionId": 20, "author": "Ada", "date": "2026-01-02T00:00:00Z" },
              "cells": [{ "blocks": [{ "kind": "paragraph", "id": 20, "pmStart": 10, "pmEnd": 11,
                  "runs": [{ "kind": "text", "text": "R", "pmStart": 10, "pmEnd": 11 }] }] }] },
            { "cells": [{ "trackedMarker": { "kind": "del",
                    "info": { "revisionId": 21, "author": "Ada", "date": "2026-01-03T00:00:00Z" } },
                "blocks": [{ "kind": "paragraph", "id": 21, "pmStart": 12, "pmEnd": 13,
                  "runs": [{ "kind": "text", "text": "C", "pmStart": 12, "pmEnd": 13 }] }] }] }
        ] },
        "measure": { "kind": "table", "columnWidths": [80.0], "totalHeight": 48.0,
            "rows": [
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] },
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] }
            ] }
    });
    let whole_table = serde_json::json!({
        "block": { "kind": "table", "id": 3, "rows": [
            { "trackedDel": { "revisionId": 30, "author": "Ada", "date": "2026-01-04T00:00:00Z" },
              "cells": [{ "blocks": [{ "kind": "paragraph", "id": 30, "pmStart": 20, "pmEnd": 21,
                  "runs": [{ "kind": "text", "text": "T", "pmStart": 20, "pmEnd": 21 }] }] }] },
            { "trackedDel": { "revisionId": 31, "author": "Ada", "date": "2026-01-04T00:00:00Z" },
              "cells": [{ "blocks": [{ "kind": "paragraph", "id": 31, "pmStart": 22, "pmEnd": 23,
                  "runs": [{ "kind": "text", "text": "U", "pmStart": 22, "pmEnd": 23 }] }] }] }
        ] },
        "measure": { "kind": "table", "columnWidths": [80.0], "totalHeight": 48.0,
            "rows": [
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] },
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] }
            ] }
    });
    let input = serde_json::json!({
        "measured": [para, structural_table, whole_table],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
            { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 100.0,
              "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 2 },
            { "kind": "table", "blockId": 2, "x": 50.0, "y": 90.0, "width": 80.0,
              "height": 48.0, "rowStart": 0, "rowEnd": 2 },
            { "kind": "table", "blockId": 3, "x": 50.0, "y": 150.0, "width": 80.0,
              "height": 48.0, "rowStart": 0, "rowEnd": 2 }
        ] }] }
    });

    let a = build_display_list_json(&input.to_string()).expect("builds");
    let b = build_display_list_json(&input.to_string()).expect("builds");
    assert_eq!(
        a, b,
        "structural revision display list is not deterministic"
    );

    let dl: DisplayList = serde_json::from_str(&a).unwrap();
    let pins: Vec<StructuralPin> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(structural_pin)
        .collect();
    assert_eq!(
        pins,
        vec![
            StructuralPin {
                visual: "rect",
                scope: "pmark",
                kind: "ins",
                revision_id: "10".to_string(),
                row_index: None,
                col_index: None,
                text: None,
                fill: Some("#2e7d32".to_string()),
                x: 40.0,
                y: 50.0,
                w: 2.0,
                h: 24.0,
            },
            StructuralPin {
                visual: "text",
                scope: "pmark",
                kind: "ins",
                revision_id: "10".to_string(),
                row_index: None,
                col_index: None,
                text: Some("¶".to_string()),
                fill: Some("#2e7d32".to_string()),
                x: 62.0,
                y: 62.0,
                w: 8.0,
                h: 0.0,
            },
            StructuralPin {
                visual: "rect",
                scope: "row",
                kind: "ins",
                revision_id: "20".to_string(),
                row_index: Some(0),
                col_index: None,
                text: None,
                fill: Some("#2e7d32".to_string()),
                x: 40.0,
                y: 90.0,
                w: 2.0,
                h: 24.0,
            },
            StructuralPin {
                visual: "rect",
                scope: "cell",
                kind: "del",
                revision_id: "21".to_string(),
                row_index: Some(1),
                col_index: Some(0),
                text: None,
                fill: Some("#c62828".to_string()),
                x: 50.0,
                y: 114.0,
                w: 80.0,
                h: 3.0,
            },
            StructuralPin {
                visual: "rect",
                scope: "table",
                kind: "del",
                revision_id: "30".to_string(),
                row_index: None,
                col_index: None,
                text: None,
                fill: Some("#c62828".to_string()),
                x: 40.0,
                y: 150.0,
                w: 2.0,
                h: 48.0,
            },
        ]
    );
}

// ---------------------------------------------------------------------------
// Hand-computed geometry origins.
// ---------------------------------------------------------------------------

fn build_dl(input: &str) -> DisplayList {
    let json = build_display_list_json(input).expect("builds");
    serde_json::from_str(&json).unwrap()
}

/// (text, x, width, baselineY, wordSpacing) for every ink-bearing text primitive
fn text_prims(prims: &[Primitive]) -> Vec<(String, f64, f64, f64, Option<f64>)> {
    prims
        .iter()
        .filter_map(|p| match p {
            Primitive::Text(t) if !t.text.is_empty() => Some((
                t.text.clone(),
                t.x.as_f64().unwrap(),
                t.width.as_f64().unwrap(),
                t.baseline_y.as_f64().unwrap(),
                t.word_spacing.as_ref().and_then(|n| n.as_f64()),
            )),
            _ => None,
        })
        .collect()
}

#[test]
fn hanging_list_first_line_body_sits_at_the_text_indent() {
    // indent_left 40, hanging 20, frag.x 100 → body text at 100 + 40 = 140 on
    // every line (the 20px hang holds the — unemitted — marker)
    let with_marker = |marker: serde_json::Value| {
        serde_json::json!({
            "measured": [{
                "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 30,
                    "attrs": { "indent": { "left": 40.0, "hanging": 20.0 }, "listMarker": marker },
                    "runs": [{ "kind": "text", "text": "alpha bravo", "pmStart": 1, "pmEnd": 12 }] },
                "measure": { "kind": "paragraph", "totalHeight": 48.0, "lines": [
                    { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 6,
                      "width": 60.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 },
                    { "headRun": 0, "headChar": 6, "tailRun": 0, "tailChar": 11,
                      "width": 50.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
                ] }
            }],
            "options": {},
            "layout": { "pages": [{ "size": { "w": 700.0, "h": 400.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 100.0, "y": 50.0, "width": 500.0,
                  "height": 48.0, "fromLine": 0, "toLine": 2, "pmStart": 1, "pmEnd": 30 }
            ] }] }
        })
        .to_string()
    };

    let dl = build_dl(&with_marker(serde_json::json!("\u{2022}")));
    let xs: Vec<f64> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Text(text)
                if !text.text.is_empty() && text.attrs.list_marker != Some(true) =>
            {
                Some(text.x.as_f64().unwrap())
            }
            _ => None,
        })
        .collect();
    assert_eq!(xs.len(), 2, "two body lines emitted");
    assert!(
        (xs[0] - 140.0).abs() < 0.01,
        "first line x {} (want 140)",
        xs[0]
    );
    assert!(
        (xs[1] - 140.0).abs() < 0.01,
        "body line x {} (want 140)",
        xs[1]
    );

    // no marker: a plain hanging paragraph pulls the first line left by the hang
    // (100 + 40 - 20 = 120), body lines still at 140
    let dl2 = build_dl(&with_marker(serde_json::Value::Null));
    let xs2: Vec<f64> = text_prims(&dl2.pages[0].primitives)
        .iter()
        .map(|t| t.1)
        .collect();
    assert!(
        (xs2[0] - 120.0).abs() < 0.01,
        "plain first line x {} (want 120)",
        xs2[0]
    );
    assert!(
        (xs2[1] - 140.0).abs() < 0.01,
        "plain body line x {} (want 140)",
        xs2[1]
    );
}

#[test]
fn inherited_list_indents_match_measured_text_and_marker_positions() {
    use serde_json::{Value, json};

    let mut fonts = ooxml_text::FontStore::new();
    let font = fonts
        .register(
            include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf").to_vec(),
        )
        .unwrap();
    for left_twips in [-720, 720] {
        let left = f64::from(left_twips) / 15.0;
        let hanging = 360.0 / 15.0;
        let block = json!({
            "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 8,
            "attrs": {
                "styleId": "Heading1", "effectiveStyleId": "Heading1",
                "indent": {"left": left, "hanging": hanging},
                "listMarker": "1.", "listMarkerFontFamily": "Liberation Sans",
                "listMarkerFontSize": 12
            },
            "runs": [{"kind": "text", "text": "heading", "pmStart": 1, "pmEnd": 8}]
        });
        let request = json!({
            "block": block, "maxWidth": 500,
            "fontChains": {"liberation sans|0|0": [font.to_u32()]},
            "defaults": {"fontFamily": "Liberation Sans", "fontSize": 12}
        });
        let measure: Value = serde_json::from_str(
            &ooxml_text::measure_paragraph_json(&fonts, &request.to_string()).unwrap(),
        )
        .unwrap();
        assert_eq!(measure["lines"].as_array().unwrap().len(), 1);
        let line = &measure["lines"][0];
        let measured_start = 100.0 + left + line["markerTabOffset"].as_f64().unwrap_or(0.0);
        assert_eq!(measured_start, if left_twips < 0 { 52.0 } else { 148.0 });
        let input = json!({
            "measured": [{"block": block, "measure": measure}],
            "options": {},
            "layout": {"pages": [{"size": {"w": 700, "h": 400}, "margins": {},
                "fragments": [{"kind": "paragraph", "blockId": 1, "x": 100, "y": 50,
                    "width": 500, "height": measure["totalHeight"],
                    "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 8}]
            }]}
        });
        let dl = build_dl(&input.to_string());
        let body = dl.pages[0]
            .primitives
            .iter()
            .find_map(|primitive| match primitive {
                Primitive::Text(text) if text.text == "heading" => Some(text),
                _ => None,
            })
            .unwrap();
        let marker = dl.pages[0]
            .primitives
            .iter()
            .find_map(|primitive| match primitive {
                Primitive::Text(text) if text.attrs.list_marker == Some(true) => Some(text),
                _ => None,
            })
            .unwrap();
        assert_eq!(body.x.as_f64(), Some(measured_start), "left {left_twips}");
        assert_eq!(
            marker.x.as_f64(),
            Some(measured_start - hanging),
            "left {left_twips}"
        );
        assert_eq!(marker.width.as_f64(), Some(hanging));
        assert!((body.width.as_f64().unwrap() - line["width"].as_f64().unwrap()).abs() < 0.001);
    }
}

#[test]
fn signed_paragraph_indents_keep_first_and_continuation_line_positions() {
    use serde_json::json;

    for (left, hanging, first_line, marker, hidden, expected) in [
        (-48, 24, 0, true, false, [52.0, 52.0]),
        (-48, 24, 0, true, true, [28.0, 52.0]),
        (-48, 24, 0, false, false, [28.0, 52.0]),
        (-48, 0, 12, false, false, [64.0, 52.0]),
        (48, 0, -12, false, false, [136.0, 148.0]),
        (48, -12, 0, false, false, [160.0, 148.0]),
        (48, 24, -12, false, false, [112.0, 148.0]),
        (48, 24, -12, true, false, [148.0, 148.0]),
        (48, 24, 0, true, false, [148.0, 148.0]),
        (0, 24, 0, true, false, [124.0, 124.0]),
        (12, 24, 0, true, false, [124.0, 112.0]),
    ] {
        let indent = json!({"left": left, "hanging": hanging, "firstLine": first_line});
        let input = json!({
            "measured": [{
                "block": {"kind": "paragraph", "id": 1,
                    "attrs": {"indent": indent, "listMarker": marker.then_some("1."),
                        "listMarkerHidden": hidden},
                    "runs": [{"kind": "text", "text": "firstsecond"}]},
                "measure": {"kind": "paragraph", "totalHeight": 40, "lines": [
                    {"headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                        "width": 30, "ascent": 14, "descent": 4, "lineHeight": 20},
                    {"headRun": 0, "headChar": 5, "tailRun": 0, "tailChar": 11,
                        "width": 36, "ascent": 14, "descent": 4, "lineHeight": 20}
                ]}
            }],
            "options": {},
            "layout": {"pages": [{"size": {"w": 700, "h": 400}, "margins": {},
                "fragments": [{"kind": "paragraph", "blockId": 1, "x": 100, "y": 50,
                    "width": 500, "height": 40, "fromLine": 0, "toLine": 2}]
            }]}
        });
        let dl = build_dl(&input.to_string());
        let positions: Vec<_> = dl.pages[0]
            .primitives
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::Text(text) if text.attrs.list_marker != Some(true) => {
                    Some(text.x.as_f64().unwrap())
                }
                _ => None,
            })
            .collect();
        assert_eq!(
            positions, expected,
            "{indent}, marker {marker}, hidden {hidden}"
        );
    }
}

#[test]
fn negative_right_indent_expands_the_painted_alignment_width() {
    use serde_json::json;

    for (alignment, expected_x) in [("center", 371.0), ("right", 594.0)] {
        let input = json!({
            "measured": [{
                "block": {"kind": "paragraph", "id": 1,
                    "attrs": {"alignment": alignment, "indent": {"left": 48, "right": -24}},
                    "runs": [{"kind": "text", "text": "heading"}]},
                "measure": {"kind": "paragraph", "totalHeight": 20, "lines": [
                    {"headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 7,
                        "width": 30, "ascent": 14, "descent": 4, "lineHeight": 20}
                ]}
            }],
            "options": {},
            "layout": {"pages": [{"size": {"w": 700, "h": 400}, "margins": {},
                "fragments": [{"kind": "paragraph", "blockId": 1, "x": 100, "y": 50,
                    "width": 500, "height": 20, "fromLine": 0, "toLine": 1}]
            }]}
        });
        let dl = build_dl(&input.to_string());
        let text = text_prims(&dl.pages[0].primitives);
        assert_eq!(text.len(), 1);
        assert_eq!(text[0].1, expected_x, "{alignment}");
    }
}

/// `jc=both` stretches expandable spaces to fill the usable width. A
/// non-last line reaches the right margin and carries the per-space add as
/// `wordSpacing`; the paragraph's closing line stays at natural width.
#[test]
fn justified_lines_stretch_to_the_usable_width() {
    // frag.x 96, width 600, no indent → usable width 600. Line 0 "a b c"
    // (natural 40, 2 spaces): slack 560, share 280, stretched width 600 →
    // right edge 96 + 600 = 696. Line 1 "d e f" is the last line → no stretch.
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 13,
                "attrs": { "alignment": "justify" },
                "runs": [{ "kind": "text", "text": "a b c d e f", "pmStart": 1, "pmEnd": 12 }] },
            "measure": { "kind": "paragraph", "totalHeight": 48.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                  "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 },
                { "headRun": 0, "headChar": 6, "tailRun": 0, "tailChar": 11,
                  "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
            ] }
        }],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 800.0, "h": 400.0 }, "margins": {}, "fragments": [
            { "kind": "paragraph", "blockId": 1, "x": 96.0, "y": 50.0, "width": 600.0,
              "height": 48.0, "fromLine": 0, "toLine": 2, "pmStart": 1, "pmEnd": 13 }
        ] }] }
    })
    .to_string();

    let dl = build_dl(&input);
    let t = text_prims(&dl.pages[0].primitives);
    assert_eq!(t.len(), 2);

    let (l0_text, l0_x, l0_w, _, l0_ws) = &t[0];
    assert_eq!(l0_text, "a b c");
    assert!((l0_x - 96.0).abs() < 0.01, "line0 x {}", l0_x);
    assert!(
        (l0_w - 600.0).abs() < 0.01,
        "line0 stretched width {} (want 600)",
        l0_w
    );
    assert!(
        (l0_x + l0_w - 696.0).abs() < 0.01,
        "line0 right edge {} (want 696)",
        l0_x + l0_w
    );
    assert_eq!(*l0_ws, Some(280.0), "line0 per-space wordSpacing");

    let (l1_text, l1_x, l1_w, _, l1_ws) = &t[1];
    assert_eq!(l1_text, "d e f");
    assert!((l1_x - 96.0).abs() < 0.01, "line1 x {}", l1_x);
    assert!(
        (l1_w - 40.0).abs() < 0.01,
        "last line stays natural width {} (want 40)",
        l1_w
    );
    assert_eq!(*l1_ws, None, "the last line is not justified");
}

#[test]
fn soft_return_justifies_the_final_line() {
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 13,
                "attrs": { "alignment": "justify" },
                "runs": [
                    { "kind": "text", "text": "a b c", "pmStart": 1, "pmEnd": 6 },
                    { "kind": "lineBreak", "pmStart": 6, "pmEnd": 7 }
                ] },
            "measure": { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                  "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
            ] }
        }],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 800.0, "h": 400.0 }, "margins": {}, "fragments": [
            { "kind": "paragraph", "blockId": 1, "x": 96.0, "y": 50.0, "width": 600.0,
              "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 13 }
        ] }] }
    })
    .to_string();

    let dl = build_dl(&input);
    let t = text_prims(&dl.pages[0].primitives);
    assert_eq!(t.len(), 1);
    // the only line is the last, but the trailing <w:br> makes it justify
    assert!(
        (t[0].2 - 600.0).abs() < 0.01,
        "soft-return line width {} (want 600)",
        t[0].2
    );
    assert_eq!(t[0].4, Some(280.0), "soft-return line carries wordSpacing");
}

/// A table cell insets its content by the box-sizing left-border width
/// (leftmost column only) and offsets it vertically per w:vAlign. Constructed
/// so the two effects are isolable: the left cell has a 1px left border and
/// bottom vAlign, the right cell has neither.
#[test]
fn table_cell_content_insets_border_and_honors_valign() {
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 7, "rows": [{ "cells": [
                { "verticalAlign": "bottom",
                  "padding": { "top": 1.0, "bottom": 1.0, "left": 7.0, "right": 7.0 },
                  "borders": { "left": { "style": "single", "width": 1.0, "color": "#000000" } },
                  "blocks": [{ "kind": "paragraph", "id": 70, "pmStart": 2, "pmEnd": 5,
                               "runs": [{ "kind": "text", "text": "sig", "pmStart": 2 }] }] },
                { "padding": { "top": 1.0, "bottom": 1.0, "left": 7.0, "right": 7.0 },
                  "blocks": [{ "kind": "paragraph", "id": 71, "pmStart": 7, "pmEnd": 11,
                               "runs": [{ "kind": "text", "text": "date", "pmStart": 7 }] }] }
            ] }] },
            "measure": { "kind": "table", "columnWidths": [100.0, 100.0], "totalHeight": 60.0,
                "rows": [{ "height": 60.0, "cells": [
                    { "height": 20.0, "blocks": [{ "kind": "paragraph", "totalHeight": 20.0,
                        "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 3,
                                    "width": 20.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] }] },
                    { "height": 20.0, "blocks": [{ "kind": "paragraph", "totalHeight": 20.0,
                        "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 4,
                                    "width": 24.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] }] }
                ] }] }
        }],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
            { "kind": "table", "blockId": 7, "x": 50.0, "y": 50.0, "width": 200.0,
              "height": 60.0, "rowStart": 0, "rowEnd": 1 }
        ] }] }
    })
    .to_string();

    let dl = build_dl(&input);
    let t = text_prims(&dl.pages[0].primitives);
    let sig = t.iter().find(|x| x.0 == "sig").expect("sig cell text");
    let date = t.iter().find(|x| x.0 == "date").expect("date cell text");

    // left cell: cx 50 + left-border 1 + padLeft 7 = 58. vAlign bottom:
    // avail = 60 - 1 - 1 = 58, content 20 → offset 38; content top =
    // 50 + padTop 1 + 38 = 89; baseline = 89 + ascent 12 = 101.
    assert!(
        (sig.1 - 58.0).abs() < 0.01,
        "sig x {} (want 58: cx+border+pad)",
        sig.1
    );
    assert!(
        (sig.3 - 101.0).abs() < 0.01,
        "sig baseline {} (want 101: bottom vAlign)",
        sig.3
    );

    // right cell: cx 150 + no border + padLeft 7 = 157; top-anchored →
    // content top 50 + 1 = 51; baseline = 51 + 12 = 63.
    assert!(
        (date.1 - 157.0).abs() < 0.01,
        "date x {} (want 157: no left border)",
        date.1
    );
    assert!(
        (date.3 - 63.0).abs() < 0.01,
        "date baseline {} (want 63: top-anchored)",
        date.3
    );
}

#[test]
fn nested_floating_table_offsets_are_relative_to_the_cell_content() {
    use serde_json::json;

    for (floating, expected_x) in [
        (json!({ "horzAnchor": "margin", "tblpX": 28.0 }), 85.0),
        (json!({ "horzAnchor": "text", "tblpX": 20.0 }), 77.0),
        (json!({ "tblpX": 0.0 }), 57.0),
        (json!({ "horzAnchor": "text", "tblpX": -5.0 }), 52.0),
        (json!({ "tblpXSpec": "left", "tblpX": 30.0 }), 57.0),
        (json!({ "tblpXSpec": "center", "tblpX": 30.0 }), 110.0),
        (json!({ "tblpXSpec": "right" }), 163.0),
        (json!({ "horzAnchor": "page", "tblpXSpec": "center" }), 67.0),
        (json!({ "tblpXSpec": "inside" }), 67.0),
        (json!({ "tblpXSpec": "outside" }), 67.0),
        (serde_json::Value::Null, 67.0),
    ] {
        let nested_measure = json!({ "kind": "table", "columnWidths": [80.0], "totalHeight": 40.0,
            "rows": [{ "height": 40.0, "cells": [{ "width": 80.0, "height": 20.0,
                "blocks": [{ "kind": "paragraph", "totalHeight": 20.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 4,
                        "width": 24.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }]
                }]
            }] }]
        });
        let input = json!({
            "measured": [{
                "block": { "kind": "table", "id": 7, "rows": [{ "cells": [{
                    "padding": { "left": 7.0, "right": 7.0 },
                    "blocks": [{ "kind": "table", "id": 8, "indent": 10.0,
                        "floating": floating, "rows": [{ "cells": [{
                            "padding": { "left": 0.0, "right": 0.0 },
                            "blocks": [{ "kind": "paragraph", "id": 80,
                                "runs": [{ "kind": "text", "text": "logo" }] }]
                        }] }]
                    }]
                }] }] },
                "measure": { "kind": "table", "columnWidths": [200.0], "totalHeight": 60.0,
                    "rows": [{ "height": 60.0, "cells": [{ "width": 200.0, "height": 40.0,
                        "blocks": [nested_measure]
                    }] }]
                }
            }],
            "options": {},
            "layout": { "pages": [{ "size": { "w": 400.0, "h": 200.0 }, "margins": {},
                "fragments": [{ "kind": "table", "blockId": 7, "x": 50.0, "y": 50.0,
                    "width": 200.0, "height": 60.0, "rowStart": 0, "rowEnd": 1 }]
            }] }
        });

        let dl = build_dl(&input.to_string());
        let text = text_prims(&dl.pages[0].primitives);
        let logo = text.iter().find(|primitive| primitive.0 == "logo").unwrap();
        assert!(
            (logo.1 - expected_x).abs() < 0.01,
            "logo x {} != {expected_x}",
            logo.1
        );
    }
}

#[test]
fn carried_table_borders_preserve_cell_content_across_slices() {
    use serde_json::json;

    for (alignment, fragment_heights, first_baseline) in [
        ("top", [90.0, 60.0, 80.0], 12.0),
        ("center", [90.0, 88.0, 52.0], 40.0),
        ("bottom", [90.0, 96.0, 44.0], 68.0),
    ] {
        let paragraphs: Vec<_> = (0..4)
            .map(|index| {
                json!({ "kind": "paragraph", "id": 70 + index,
                    "runs": [{ "kind": "text", "text": index.to_string() }] })
            })
            .collect();
        let paragraph_measure = json!({ "kind": "paragraph", "totalHeight": 20.0,
            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                "width": 8.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] });
        let mut input = json!({
            "measured": [{
                "block": { "kind": "table", "id": 7, "rows": [
                    { "id": 0, "cells": [{ "id": 0, "blocks": [] }] },
                    { "id": 1, "cells": [{ "id": 1, "verticalAlign": alignment,
                        "borders": { "top": { "style": "single", "width": 8.0 },
                            "bottom": { "style": "single", "width": 4.0 } },
                        "blocks": paragraphs }] }
                ] },
                "measure": { "kind": "table", "columnWidths": [100.0],
                    "totalWidth": 100.0, "totalHeight": 230.0, "rows": [
                        { "height": 90.0, "cells": [{ "width": 100.0, "height": 0.0, "blocks": [] }] },
                        { "height": 140.0, "cells": [{ "width": 100.0, "height": 80.0,
                            "blocks": vec![paragraph_measure; 4] }] }
                    ] }
            }],
            "options": { "pageSize": { "w": 200.0, "h": 100.0 },
                "margins": { "top": 0.0, "right": 0.0, "bottom": 0.0, "left": 0.0 } }
        });
        input["layout"] = serde_json::from_str(
            &docx_layout::layout_to_canonical_json(&input.to_string()).unwrap(),
        )
        .unwrap();
        let dl = build_dl(&input.to_string());
        assert_eq!(dl.pages.len(), fragment_heights.len(), "{alignment}");
        for (page_index, expected_height) in fragment_heights.iter().enumerate() {
            let fragment = &input["layout"]["pages"][page_index]["fragments"][0];
            assert_eq!(
                fragment["height"].as_f64(),
                Some(*expected_height),
                "{alignment}, page {page_index}"
            );
        }
        assert!(
            text_prims(&dl.pages[0].primitives).is_empty(),
            "{alignment}"
        );
        assert_eq!(input["layout"]["pages"][0]["fragments"][0]["rowEnd"], 1);
        assert_eq!(input["layout"]["pages"][1]["fragments"][0]["rowStart"], 1);
        assert_eq!(
            input["layout"]["pages"][1]["fragments"][0]["clipTop"]
                .as_f64()
                .unwrap_or(0.0),
            0.0,
            "{alignment}"
        );
        assert!(dl.pages[1].primitives.iter().any(|primitive| {
            matches!(primitive, Primitive::Line(line)
                if line.role == Some(docx_layout::display_list::LineRole::TableBorder)
                    && line.attrs.cell.as_ref().is_some_and(|cell|
                        cell.row == 1 && cell.col == 0
                            && cell.owns_top_border == Some(true))
                    && line.stroke_width.as_f64() == Some(8.0)
                    && line.y1 == line.y2 && line.y1.as_f64() == Some(0.0))
        }));
        let last_fragment =
            input["layout"]["pages"].as_array().unwrap().last().unwrap()["fragments"][0].clone();
        let bottom_y =
            last_fragment["y"].as_f64().unwrap() + last_fragment["height"].as_f64().unwrap() - 2.0;
        assert!(dl.pages.last().unwrap().primitives.iter().any(|primitive| {
            matches!(primitive, Primitive::Line(line)
                if line.role == Some(docx_layout::display_list::LineRole::TableBorder)
                    && line.y1 == line.y2 && line.y1.as_f64() == Some(bottom_y))
        }));
        let mut seen = Vec::new();
        for (page_index, page) in dl.pages.iter().enumerate().skip(1) {
            let fragment = &input["layout"]["pages"][page_index]["fragments"][0];
            let clipped = fragment["clipTop"].as_f64().unwrap_or(0.0);
            let height = fragment["height"].as_f64().unwrap();
            for (text, _, _, baseline, _) in text_prims(&page.primitives) {
                let index = text.parse::<usize>().unwrap();
                assert_eq!(
                    baseline + clipped,
                    first_baseline + index as f64 * 20.0,
                    "{alignment}, page {page_index}, line {index}"
                );
                if baseline - 12.0 >= height || baseline + 8.0 <= 0.0 {
                    continue;
                }
                assert!(
                    baseline >= 12.0 && baseline + 8.0 <= height,
                    "{alignment}, line {index} crosses the fragment clip"
                );
                seen.push(index);
            }
        }
        assert_eq!(seen, vec![0, 1, 2, 3], "{alignment}");
    }
}

/// Cell paragraphs use max-collapsed inter-paragraph spacing.
#[test]
fn cell_paragraphs_stack_with_collapsed_spacing() {
    // a: after 10; b: before 25 (wins over prev after 10) + after 30; c: before
    // 5 (loses to prev after 30). Line box 20 (ascent 12, descent 4, the rest
    // leading below → baseline = lineTop + 12). content top = cy 50 + padTop 1 = 51.
    let para = |id: u64, ch: &str, before: f64, after: f64, pm: i64| {
        serde_json::json!({
            "kind": "paragraph", "id": id, "pmStart": pm, "pmEnd": pm + 3,
            "attrs": { "spacing": { "before": before, "after": after } },
            "runs": [{ "kind": "text", "text": ch, "pmStart": pm }]
        })
    };
    let pmeasure = || {
        serde_json::json!({ "kind": "paragraph", "totalHeight": 20.0, "lines": [
            { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
              "width": 8.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] })
    };
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 9, "rows": [{ "cells": [
                { "padding": { "top": 1.0, "bottom": 1.0, "left": 7.0, "right": 7.0 },
                  "blocks": [
                    para(90, "a", 0.0, 10.0, 2),
                    para(91, "b", 25.0, 30.0, 6),
                    para(92, "c", 5.0, 0.0, 10)
                  ] }
            ] }] },
            "measure": { "kind": "table", "columnWidths": [100.0], "totalHeight": 200.0,
                "rows": [{ "height": 200.0, "cells": [
                    { "height": 117.0, "blocks": [pmeasure(), pmeasure(), pmeasure()] }
                ] }] }
        }],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
            { "kind": "table", "blockId": 9, "x": 50.0, "y": 50.0, "width": 100.0,
              "height": 200.0, "rowStart": 0, "rowEnd": 1 }
        ] }] }
    })
    .to_string();

    let dl = build_dl(&input);
    let t = text_prims(&dl.pages[0].primitives);
    let base = |ch: &str| {
        t.iter()
            .find(|x| x.0 == ch)
            .unwrap_or_else(|| panic!("{ch} cell text"))
            .3
    };

    // a: top 0 → baseline 51 + 12 = 63.
    assert!(
        (base("a") - 63.0).abs() < 0.01,
        "a baseline {} (want 63)",
        base("a")
    );
    // b: gap max(after 10, before 25) = 25 → top 20 + 25 = 45 → baseline
    // 51 + 45 + 12 = 108 (before wins the collapse).
    assert!(
        (base("b") - 108.0).abs() < 0.01,
        "b baseline {} (want 108)",
        base("b")
    );
    // c: gap max(after 30, before 5) = 30 → top 45 + 20 + 30 = 95 → baseline
    // 51 + 95 + 12 = 158 (after wins). The old line-height-only stack put it at
    // 51 + 40 + 12 = 103, one after-spacing block too high.
    assert!(
        (base("c") - 158.0).abs() < 0.01,
        "c baseline {} (want 158)",
        base("c")
    );
}

/// A centered footer line carrying a PAGE field re-centers per page from
/// the supplied per-page field widths, instead of holding the once-measured
/// (fallback "1") position on every page. Covers both a per-digit glyph-width
/// change (page 8 → 9) and a char-count jump (page 9 → 10), and pins that the
/// field renders at its resolved width, not the char-distributed fallback.
#[test]
fn centered_hf_field_line_recenters_per_page() {
    // widths of the PAGE field's resolved text per page index (0 = page 1):
    // pages 1..8 identical, page 9 a wider single glyph, page 10 two digits.
    let per_page = [10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 14.0, 26.0];

    let pages: Vec<serde_json::Value> = (0..per_page.len())
        .map(|i| {
            serde_json::json!({
                "size": { "w": 200.0, "h": 300.0 },
                "margins": { "left": 0.0, "right": 0.0, "footer": 20.0 },
                "number": i + 1,
                "fragments": []
            })
        })
        .collect();

    // footer paragraph: "Page " + PAGE field, centered. Measured line.width 50 =
    // text "Page " + fallback "1" (10); pool = 50 - 10 = 40 over the 5 text chars.
    let footer_variant = serde_json::json!({
        "rId": "rId9", "kind": "footer", "type": "default", "height": 20.0,
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 20,
                "attrs": { "alignment": "center" },
                "runs": [
                    { "kind": "text", "text": "Page ", "pmStart": 1 },
                    { "kind": "field", "fieldType": "PAGE", "fallback": "1", "pmStart": 6 }
                ] },
            "measure": { "kind": "paragraph", "totalHeight": 20.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": 1, "tailChar": 1,
                  "width": 50.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] }
        }],
        "fieldWidths": [
            { "pmStart": 6, "fallbackWidth": 10.0, "perPage": per_page.to_vec() }
        ]
    });

    let input = serde_json::json!({
        "measured": [], "options": {},
        "layout": { "pages": pages },
        "headersFooters": { "variants": [footer_variant] }
    })
    .to_string();

    let dl = build_dl(&input);

    // left edge of "Page " = align_shift = (usable 200 - (pool 40 + resolved))/2.
    // The line re-centers as the resolved digit widens: pages 8/9/10 → 75/73/67.
    // (Without the fix align_shift is (200 - line.width 50)/2 = 75 on every page.)
    let left_of = |page_idx: usize| -> f64 {
        let footer = dl.pages[page_idx].footer.as_ref().expect("footer region");
        text_prims(&footer.primitives)
            .iter()
            .find(|x| x.0 == "Page ")
            .expect("Page text")
            .1
    };
    assert!(
        (left_of(7) - 75.0).abs() < 0.01,
        "page 8 left {} (want 75)",
        left_of(7)
    );
    assert!(
        (left_of(8) - 73.0).abs() < 0.01,
        "page 9 left {} (want 73: wider glyph)",
        left_of(8)
    );
    assert!(
        (left_of(9) - 67.0).abs() < 0.01,
        "page 10 left {} (want 67: two digits)",
        left_of(9)
    );

    // the field renders at its supplied resolved width (char-count-independent):
    // page 10's "10" is 26 wide, page 8's "8" is 10.
    let field_w = |page_idx: usize, text: &str| -> f64 {
        let footer = dl.pages[page_idx].footer.as_ref().unwrap();
        text_prims(&footer.primitives)
            .iter()
            .find(|x| x.0 == text)
            .unwrap_or_else(|| panic!("field text {text}"))
            .2
    };
    assert!(
        (field_w(7, "8") - 10.0).abs() < 0.01,
        "page 8 field width {}",
        field_w(7, "8")
    );
    assert!(
        (field_w(9, "10") - 26.0).abs() < 0.01,
        "page 10 field width {}",
        field_w(9, "10")
    );
}

/// The header of page 10, 200 px wide with an end stop at its edge, with `runs` as measured.
fn header_of_page_ten(
    runs: serde_json::Value,
    advances: &[(usize, usize, f64)],
    field_widths: serde_json::Value,
) -> DisplayList {
    let width: f64 = advances.iter().map(|(_, _, advance)| advance).sum();
    let (last, end, _) = *advances.last().unwrap();
    let advances: Vec<_> = advances
        .iter()
        .map(|(run, end, advance)| {
            serde_json::json!({ "runIndex": run, "startChar": 0, "endChar": end, "advance": advance })
        })
        .collect();
    build_dl(
        &serde_json::json!({
            "measured": [], "options": {},
            "layout": { "pages": [{
                "size": { "w": 200.0, "h": 300.0 },
                "margins": { "left": 0.0, "right": 0.0, "header": 20.0 },
                "number": 10, "fragments": []
            }] },
            "headersFooters": { "variants": [{
                "rId": "rId9", "kind": "header", "type": "default", "height": 20.0,
                "measured": [{
                    "block": { "kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 20, "runs": runs,
                        "attrs": { "tabs": [{ "val": "end", "pos": 3000 }] } },
                    "measure": { "kind": "paragraph", "totalHeight": 20.0, "lines": [
                        { "headRun": 0, "headChar": 0, "tailRun": last, "tailChar": end, "runAdvances": advances,
                          "width": width, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] }
                }],
                "fieldWidths": field_widths
            }] }
        })
        .to_string(),
    )
}

fn left_of_page_ten(dl: &DisplayList) -> f64 {
    let header = dl.pages[0].header.as_ref().expect("header region");
    text_prims(&header.primitives)
        .iter()
        .find(|x| x.0 == "10")
        .expect("page number")
        .1
}

/// A floating picture can stand where the number would go.
#[test]
fn a_floating_picture_leaves_the_tabs_of_its_header_as_measured() {
    let dl = header_of_page_ten(
        serde_json::json!([
            { "kind": "field", "fieldType": "NUMPAGES", "fallback": "12", "pmStart": 1 },
            { "kind": "tab", "pmStart": 2 },
            { "kind": "field", "fieldType": "PAGE", "fallback": "1", "pmStart": 3 },
            { "kind": "image", "src": "", "width": 16.0, "height": 16.0, "wrapType": "square",
              "displayMode": "float", "pmStart": 4 }
        ]),
        &[(0, 1, 20.0), (1, 1, 154.0), (2, 1, 10.0)],
        serde_json::json!([
            { "pmStart": 1, "fallbackWidth": 20.0, "perPage": [0.0] },
            { "pmStart": 3, "fallbackWidth": 10.0, "perPage": [20.0] }
        ]),
    );
    let left = left_of_page_ten(&dl);
    assert!((left - 154.0).abs() < 0.01, "{left}");
}

/// "10 of " before a total of one digit stands where the whole line ends at the right stop, also
/// while the total is not known and paints nothing.
#[test]
fn a_page_number_before_an_unknown_total_stands_where_the_known_one_leaves_it() {
    let left_of_page = |total: f64| {
        left_of_page_ten(&header_of_page_ten(
            serde_json::json!([
                { "kind": "text", "text": "T", "pmStart": 1 },
                { "kind": "tab", "pmStart": 2 },
                { "kind": "field", "fieldType": "PAGE", "fallback": "1", "pmStart": 3 },
                { "kind": "text", "text": " of ", "pmStart": 4 },
                { "kind": "field", "fieldType": "NUMPAGES", "fallback": "2", "pmStart": 8 }
            ]),
            &[
                (0, 1, 10.0),
                (1, 1, 150.0),
                (2, 1, 10.0),
                (3, 4, 20.0),
                (4, 1, 10.0),
            ],
            serde_json::json!([
                { "pmStart": 3, "fallbackWidth": 10.0, "perPage": [20.0] },
                { "pmStart": 8, "fallbackWidth": 10.0, "perPage": [total] }
            ]),
        ))
    };
    for total in [0.0, 10.0] {
        let left = left_of_page(total);
        assert!((left - 150.0).abs() < 0.01, "total {total} wide: {left}");
    }
}

/// PAGE paints the section label; NUMPAGES paints the document total.
#[test]
fn page_fields_paint_section_labels() {
    let body = serde_json::json!({
        "block": { "kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 10,
            "runs": [
                { "kind": "field", "fieldType": "PAGE", "fallback": "1", "pmStart": 6 },
                { "kind": "field", "fieldType": "NUMPAGES", "fallback": "1", "pmStart": 7 }
            ] },
        "measure": { "kind": "paragraph", "totalHeight": 20.0, "lines": [
            { "headRun": 0, "headChar": 0, "tailRun": 1, "tailChar": 1,
              "width": 20.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] }
    });
    let pages: Vec<serde_json::Value> = [(1, Some("5")), (2, Some("6")), (3, None), (4, Some("9"))]
        .iter()
        .map(|(number, label)| {
            let mut page = serde_json::json!({
                "size": { "w": 200.0, "h": 300.0 },
                "margins": { "left": 0.0, "right": 0.0, "footer": 20.0 },
                "number": number,
                "fragments": [{
                    "kind": "paragraph", "blockId": 1, "x": 0.0, "y": 50.0,
                    "width": 200.0, "height": 20.0,
                    "fromLine": 0, "toLine": 1, "pmStart": 0, "pmEnd": 10
                }]
            });
            if let Some(label) = label {
                page["pageLabel"] = serde_json::json!(label);
            }
            page
        })
        .collect();

    let footer_variant = serde_json::json!({
        "rId": "rId9", "kind": "footer", "type": "default", "height": 20.0,
        "measured": [body.clone()],
        "fieldWidths": [
            { "pmStart": 6, "fallbackWidth": 10.0, "perPage": [11.0, 12.0, 13.0, 15.0] },
            { "pmStart": 7, "fallbackWidth": 10.0, "perPage": [14.0, 14.0, 14.0, 14.0] }
        ]
    });

    let input = serde_json::json!({
        "measured": [body], "options": {},
        "layout": { "pages": pages },
        "headersFooters": { "variants": [footer_variant] }
    })
    .to_string();

    let dl = build_dl(&input);
    let expected = ["5", "6", "3", "9"];
    let page_widths = [11.0, 12.0, 13.0, 15.0];

    for (page_idx, want) in expected.iter().enumerate() {
        assert_eq!(
            dl.pages[page_idx].page_label.as_deref(),
            if page_idx == 2 { None } else { Some(*want) },
        );
        let mut body_prims = text_prims(&dl.pages[page_idx].primitives);
        body_prims.sort_by(|a, b| a.1.partial_cmp(&b.1).unwrap());
        assert_eq!(
            body_prims.len(),
            2,
            "page {page_idx} body paints PAGE and NUMPAGES: {body_prims:?}"
        );
        assert_eq!(
            body_prims[0].0, *want,
            "page {page_idx} body PAGE paints label {want}: {body_prims:?}"
        );
        assert_eq!(
            body_prims[1].0, "4",
            "page {page_idx} body NUMPAGES paints total 4: {body_prims:?}"
        );
        let footer = dl.pages[page_idx].footer.as_ref().expect("footer region");
        let mut footer_texts = text_prims(&footer.primitives);
        footer_texts.sort_by(|a, b| a.1.partial_cmp(&b.1).unwrap());
        assert_eq!(
            footer_texts.len(),
            2,
            "page {page_idx} footer paints PAGE and NUMPAGES: {footer_texts:?}"
        );
        assert_eq!(
            footer_texts[0].0, *want,
            "page {page_idx} footer PAGE paints {want}: {footer_texts:?}"
        );
        assert!(
            (footer_texts[0].2 - page_widths[page_idx]).abs() < 0.01,
            "page {page_idx} reserved width {} (want {})",
            footer_texts[0].2,
            page_widths[page_idx]
        );
        assert_eq!(
            footer_texts[1].0, "4",
            "page {page_idx} footer NUMPAGES paints total 4: {footer_texts:?}"
        );
        assert!(
            (footer_texts[1].2 - 14.0).abs() < 0.01,
            "page {page_idx} footer NUMPAGES width {} (want 14)",
            footer_texts[1].2
        );
    }
}

#[test]
fn partial_numpages_uses_saved_text_only_when_enabled() {
    for fallback in [
        serde_json::json!("9"),
        serde_json::json!(""),
        serde_json::Value::Null,
    ] {
        let measured = serde_json::json!({
            "block": {"kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 3,
                "runs": [{"kind": "field", "fieldType": "NUMPAGES",
                          "fallback": fallback, "pmStart": 1, "pmEnd": 2}]},
            "measure": {"kind": "paragraph", "totalHeight": 20, "lines": [{
                "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                "width": 10, "ascent": 12, "descent": 4, "lineHeight": 20
            }]}
        });
        for (partial, cached_page_totals) in [(true, false), (true, true), (false, true)] {
            let expected = if !partial {
                "1"
            } else if cached_page_totals {
                fallback.as_str().unwrap_or("")
            } else {
                ""
            };
            let input = serde_json::json!({
                "measured": [measured], "options": {},
                "layout": {"partial": partial, "cachedPageTotals": cached_page_totals,
                    "pages": [{
                        "size": {"w": 200, "h": 300},
                        "margins": {"left": 0, "right": 0, "footer": 20},
                        "fragments": [{
                            "kind": "paragraph", "blockId": 1, "x": 0, "y": 50,
                            "width": 200, "height": 20, "fromLine": 0, "toLine": 1,
                            "pmStart": 0, "pmEnd": 3
                        }]
                    }]},
                "headersFooters": {"variants": [{
                    "rId": "rId9", "kind": "footer", "type": "default", "height": 20,
                    "measured": [measured],
                    "fieldWidths": [{"pmStart": 1, "fallbackWidth": 10,
                                     "perPage": [if expected.is_empty() { 0 } else { 10 }]}]
                }]}
            });
            let dl = build_dl(&input.to_string());
            let text = |primitives: &[Primitive]| {
                text_prims(primitives)
                    .into_iter()
                    .map(|primitive| primitive.0)
                    .collect::<String>()
            };
            assert_eq!(text(&dl.pages[0].primitives), expected);
            let footer = dl.pages[0].footer.as_ref().expect("footer region");
            assert_eq!(text(&footer.primitives), expected);
        }
    }
}

/// A `w:fmt="lowerRoman"` section paints roman labels across its pages.
#[test]
fn page_fields_paint_roman_section_labels() {
    let body = serde_json::json!({
        "block": { "kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 10,
            "runs": [
                { "kind": "field", "fieldType": "PAGE", "fallback": "1", "pmStart": 6 }
            ] },
        "measure": { "kind": "paragraph", "totalHeight": 20.0, "lines": [
            { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
              "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] }
    });
    let pages: Vec<serde_json::Value> = [(1, "i", 0), (2, "ii", 0), (3, "iii", 1), (4, "iv", 1)]
        .iter()
        .map(|(number, label, section)| {
            serde_json::json!({
                "size": { "w": 200.0, "h": 300.0 },
                "margins": { "left": 0.0, "right": 0.0, "footer": 20.0 },
                "number": number,
                "pageLabel": label,
                "sectionIndex": section,
                "fragments": [{
                    "kind": "paragraph", "blockId": 1, "x": 0.0, "y": 50.0,
                    "width": 200.0, "height": 20.0,
                    "fromLine": 0, "toLine": 1, "pmStart": 0, "pmEnd": 10
                }]
            })
        })
        .collect();

    let footer_variant = serde_json::json!({
        "rId": "rId9", "kind": "footer", "type": "default", "height": 20.0,
        "measured": [body.clone()],
        "fieldWidths": [
            { "pmStart": 6, "fallbackWidth": 10.0, "perPage": [11.0, 12.0, 13.0, 14.0] }
        ]
    });

    let input = serde_json::json!({
        "measured": [body], "options": {},
        "layout": { "pages": pages },
        "headersFooters": { "variants": [footer_variant] }
    })
    .to_string();

    let dl = build_dl(&input);
    for (page_idx, want) in ["i", "ii", "iii", "iv"].iter().enumerate() {
        assert_eq!(dl.pages[page_idx].page_label.as_deref(), Some(*want));
        let body_prims = text_prims(&dl.pages[page_idx].primitives);
        assert_eq!(
            body_prims.len(),
            1,
            "page {page_idx} body paints one PAGE field: {body_prims:?}"
        );
        assert_eq!(
            body_prims[0].0, *want,
            "page {page_idx} body paints {want}: {body_prims:?}"
        );
        let footer = dl.pages[page_idx].footer.as_ref().expect("footer region");
        let footer_texts = text_prims(&footer.primitives);
        assert_eq!(
            footer_texts.len(),
            1,
            "page {page_idx} footer paints one PAGE field: {footer_texts:?}"
        );
        assert_eq!(
            footer_texts[0].0, *want,
            "page {page_idx} footer paints {want}: {footer_texts:?}"
        );
    }
}

/// a paragraph's stable `paraId` is stamped on every primitive it emits (the
/// a11y mirror reads it to expose `data-para-id`); a paragraph without one emits
/// no `paraId` field, keeping the wire form byte-identical to before.
#[test]
fn paragraph_para_id_stamps_on_primitives() {
    let input = |para_id: serde_json::Value| {
        serde_json::json!({
            "measured": [{
                "block": { "kind": "paragraph", "id": 1, "paraId": para_id,
                    "pmStart": 1, "pmEnd": 8,
                    "runs": [{ "kind": "text", "text": "hello", "pmStart": 1, "pmEnd": 6 }] },
                "measure": { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                    { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                      "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }
            }],
            "options": {},
            "layout": { "pages": [{ "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 8 }
            ] }] }
        })
        .to_string()
    };

    let dl: DisplayList =
        serde_json::from_str(&build_display_list_json(&input(serde_json::json!("4F2A"))).unwrap())
            .unwrap();
    let text = dl.pages[0]
        .primitives
        .iter()
        .find_map(|p| match p {
            Primitive::Text(t) if t.text == "hello" => Some(&t.attrs),
            _ => None,
        })
        .expect("text primitive");
    assert_eq!(text.para_id.as_deref(), Some("4F2A"));

    // no paraId in the source ⇒ the field is absent from the wire form
    let json = build_display_list_json(&input(serde_json::Value::Null)).unwrap();
    assert!(!json.contains("paraId"), "absent paraId must not serialize");
}

// ---------------------------------------------------------------------------
// text boxes + floating image runs (SILENT-CONTENT-LOSS gaps)
// ---------------------------------------------------------------------------

fn rect_prims(prims: &[Primitive]) -> Vec<&docx_layout::display_list::RectPrimitive> {
    prims
        .iter()
        .filter_map(|p| match p {
            Primitive::Rect(r) => Some(r),
            _ => None,
        })
        .collect()
}

fn image_prims(prims: &[Primitive]) -> Vec<&docx_layout::display_list::ImagePrimitive> {
    prims
        .iter()
        .filter_map(|p| match p {
            Primitive::Image(i) => Some(i),
            _ => None,
        })
        .collect()
}

fn shape_prims(prims: &[Primitive]) -> Vec<&docx_layout::display_list::ShapePrimitive> {
    prims
        .iter()
        .filter_map(|p| match p {
            Primitive::Shape(s) => Some(s),
            _ => None,
        })
        .collect()
}

fn border_line_count(prims: &[Primitive]) -> usize {
    prims
        .iter()
        .filter(|p| {
            matches!(p, Primitive::Line(l) if l.role == Some(docx_layout::display_list::LineRole::Border))
        })
        .count()
}

/// A DrawingML `shape` block emits one page-placed Shape primitive carrying the
/// scaled path, fill, stroke, transform, and doc range. This is the final
/// display-list arm for basic autoshapes, so the canvas path no longer
/// deserializes them as unsupported/no-op content. Pins determinism too.
#[test]
fn shape_fragment_emits_scaled_path_fill_stroke_and_transform() {
    let input = serde_json::json!({
        "measured": [{
            "block": {
                "kind": "shape",
                "id": 8,
                "shapeType": "rect",
                "geometryPath": [
                    { "type": "move", "x": 0.0, "y": 0.0 },
                    { "type": "line", "x": 1.0, "y": 0.0 },
                    { "type": "line", "x": 1.0, "y": 1.0 },
                    { "type": "line", "x": 0.0, "y": 1.0 },
                    { "type": "close" }
                ],
                "fill": { "type": "solid", "color": "#00B0F0" },
                "stroke": { "color": "#FF0000", "width": 2.0, "dash": "dash" },
                "transform": { "rotation": 15.0, "flipH": true },
                "width": 200.0,
                "height": 80.0,
                "docStart": 10,
                "docEnd": 11
            },
            "measure": { "kind": "shape", "width": 200.0, "height": 80.0 }
        }],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
            { "kind": "shape", "blockId": 8, "x": 100.0, "y": 50.0, "width": 200.0,
              "height": 80.0, "docStart": 10, "docEnd": 11 }
        ] }] }
    })
    .to_string();

    let a = build_display_list_json(&input).expect("builds");
    let b = build_display_list_json(&input).expect("builds");
    assert_eq!(a, b, "shape build is not deterministic");

    let dl: DisplayList = serde_json::from_str(&a).unwrap();
    let shapes = shape_prims(&dl.pages[0].primitives);
    assert_eq!(shapes.len(), 1);
    let shape = shapes[0];
    assert_eq!(shape.x.as_f64(), Some(100.0));
    assert_eq!(shape.y.as_f64(), Some(50.0));
    assert_eq!(shape.w.as_f64(), Some(200.0));
    assert_eq!(shape.h.as_f64(), Some(80.0));
    assert_eq!(shape.fill.as_deref(), Some("#00B0F0"));
    assert_eq!(shape.attrs.doc_start, Some(10));
    assert_eq!(shape.attrs.doc_end, Some(11));
    assert!(shape.decorative);

    let stroke = shape.stroke.as_ref().expect("stroke");
    assert_eq!(stroke.color, "#FF0000");
    assert_eq!(stroke.width.as_f64(), Some(2.0));
    assert_eq!(stroke.dash.as_deref(), Some("dash"));
    let transform = shape.transform.as_ref().expect("transform");
    assert_eq!(
        transform.rotation.as_ref().and_then(|n| n.as_f64()),
        Some(15.0)
    );
    assert!(transform.flip_h);
    assert!(!transform.flip_v);

    assert_eq!(shape.geometry_path.len(), 5);
    let point = |cmd: &ShapePathCommand| match cmd {
        ShapePathCommand::Move { x, y } | ShapePathCommand::Line { x, y } => {
            (x.as_f64().unwrap(), y.as_f64().unwrap())
        }
        other => panic!("expected point command, got {other:?}"),
    };
    assert_eq!(point(&shape.geometry_path[0]), (100.0, 50.0));
    assert_eq!(point(&shape.geometry_path[1]), (300.0, 50.0));
    assert_eq!(point(&shape.geometry_path[2]), (300.0, 130.0));
    assert_eq!(point(&shape.geometry_path[3]), (100.0, 130.0));
    assert!(matches!(shape.geometry_path[4], ShapePathCommand::Close));
}

/// A `textBox` block emits its container chrome (fill rect + four border edges)
/// and its inner paragraphs as real text at the content origin — the box's
/// content no longer silently vanishes on the canvas path. The content origin is
/// `frag.(x|y) + outlineWidth + margin` (box-sizing: border-box), and inner
/// paragraphs stack by their measured totalHeight. Also pins determinism.
#[test]
fn text_box_fragment_emits_container_and_inner_text() {
    let input = serde_json::json!({
        "measured": [{
            "block": {
                "kind": "textBox", "id": 5,
                "fillColor": "#eeeeff", "outlineWidth": 2.0, "outlineColor": "#334455",
                "outlineStyle": "solid",
                "margins": { "top": 4.0, "bottom": 4.0, "left": 7.0, "right": 7.0 },
                "content": [
                    { "kind": "paragraph", "id": 6, "pmStart": 2, "pmEnd": 8,
                      "runs": [{ "kind": "text", "text": "Alpha", "pmStart": 2, "pmEnd": 7 }] },
                    { "kind": "paragraph", "id": 7, "pmStart": 9, "pmEnd": 15,
                      "runs": [{ "kind": "text", "text": "Bravo", "pmStart": 9, "pmEnd": 14 }] }
                ]
            },
            "measure": {
                "kind": "textBox", "width": 200.0, "height": 60.0,
                "innerMeasures": [
                    { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                        { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                          "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] },
                    { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                        { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                          "width": 42.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }
                ]
            }
        }],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
            { "kind": "textBox", "blockId": 5, "x": 100.0, "y": 50.0, "width": 200.0,
              "height": 60.0, "pmStart": 1, "pmEnd": 16 }
        ] }] }
    })
    .to_string();

    // determinism
    let a = build_display_list_json(&input).expect("builds");
    let b = build_display_list_json(&input).expect("builds");
    assert_eq!(a, b, "text-box build is not deterministic");

    let dl: DisplayList = serde_json::from_str(&a).unwrap();
    let prims = &dl.pages[0].primitives;

    // container fill rect at the box's page rect, carrying the box's doc range
    let fills = rect_prims(prims);
    let fill = fills
        .iter()
        .find(|r| r.fill == "#eeeeff")
        .expect("container fill rect missing");
    assert_eq!(fill.x.as_f64(), Some(100.0));
    assert_eq!(fill.y.as_f64(), Some(50.0));
    assert_eq!(fill.w.as_f64(), Some(200.0));
    assert_eq!(fill.h.as_f64(), Some(60.0));
    assert_eq!(fill.attrs.doc_start, Some(1));
    assert_eq!(fill.attrs.doc_end, Some(16));

    // four border edges
    assert_eq!(
        border_line_count(prims),
        4,
        "text box draws four border edges"
    );

    // inner paragraphs at content origin: x = 100 + border 2 + padLeft 7 = 109;
    // first para top = 50 + 2 + 4 = 56 → baseline 56 + ascent 12 = 68; second
    // para stacks by totalHeight 24 → baseline 92.
    let t = text_prims(prims);
    let alpha = t.iter().find(|x| x.0 == "Alpha").expect("Alpha inner text");
    let bravo = t.iter().find(|x| x.0 == "Bravo").expect("Bravo inner text");
    assert!(
        (alpha.1 - 109.0).abs() < 0.01,
        "Alpha x {} (want 109)",
        alpha.1
    );
    assert!(
        (alpha.3 - 68.0).abs() < 0.01,
        "Alpha baseline {} (want 68)",
        alpha.3
    );
    assert!(
        (bravo.1 - 109.0).abs() < 0.01,
        "Bravo x {} (want 109)",
        bravo.1
    );
    assert!(
        (bravo.3 - 92.0).abs() < 0.01,
        "Bravo baseline {} (want 92)",
        bravo.3
    );

    // inner text carries selectable doc positions (a11y + hit-test contract)
    let alpha_attr = prims
        .iter()
        .find_map(|p| match p {
            Primitive::Text(t) if t.text == "Alpha" => Some(&t.attrs),
            _ => None,
        })
        .unwrap();
    assert_eq!(alpha_attr.doc_start, Some(2));
}

/// A floating (square-wrap) image RUN inside a paragraph is emitted as an Image
/// primitive at its resolved page rect — it no longer leaves a hole where the
/// wrap zone was reserved. The paragraph's inline text still paints. A `behind`
/// float paints before the body text; a front float after it. Pins determinism.
#[test]
fn floating_image_run_emits_at_resolved_float_position() {
    let make = |wrap: &str| {
        serde_json::json!({
            "measured": [{
                "block": {
                    "kind": "paragraph", "id": 3, "pmStart": 1, "pmEnd": 40,
                    "runs": [
                        { "kind": "image", "src": "rId5", "width": 120.0, "height": 80.0,
                          "wrapType": wrap, "cssFloat": "left", "alt": "pic",
                          "pmStart": 1, "pmEnd": 2,
                          "position": {
                            "horizontal": { "relativeTo": "column", "posOffset": 0 },
                            "vertical": { "relativeTo": "paragraph", "posOffset": 0 } } },
                        { "kind": "text", "text": "wrapped text", "pmStart": 2, "pmEnd": 14 }
                    ]
                },
                "measure": { "kind": "paragraph", "totalHeight": 72.0, "lines": [
                    { "headRun": 1, "headChar": 0, "tailRun": 1, "tailChar": 12,
                      "width": 76.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0, "leftOffset": 132.0 },
                    { "headRun": 1, "headChar": 0, "tailRun": 1, "tailChar": 12,
                      "width": 76.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0, "leftOffset": 132.0 },
                    { "headRun": 1, "headChar": 0, "tailRun": 1, "tailChar": 12,
                      "width": 76.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
                ] }
            }],
            "options": {},
            "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 },
                "margins": { "top": 96.0, "right": 96.0, "bottom": 96.0, "left": 96.0 },
                "fragments": [
                { "kind": "paragraph", "blockId": 3, "x": 96.0, "y": 96.0, "width": 208.0,
                  "height": 72.0, "fromLine": 0, "toLine": 3, "pmStart": 1, "pmEnd": 40 }
            ] }] }
        })
        .to_string()
    };

    // front float (square wrap)
    let input = make("square");
    let a = build_display_list_json(&input).expect("builds");
    let b = build_display_list_json(&input).expect("builds");
    assert_eq!(a, b, "floating-image build is not deterministic");
    let dl: DisplayList = serde_json::from_str(&a).unwrap();
    let prims = &dl.pages[0].primitives;

    // exactly one image, at the resolved page rect: content-relative (0,0) +
    // page margins (96,96) → (96,96); size = the run's extent 120×80.
    let imgs = image_prims(prims);
    assert_eq!(imgs.len(), 1, "the floating image run must paint");
    let img = imgs[0];
    assert_eq!(img.rel_id, "rId5");
    assert_eq!(img.x.as_f64(), Some(96.0));
    assert_eq!(img.y.as_f64(), Some(96.0));
    assert_eq!(img.w.as_f64(), Some(120.0));
    assert_eq!(img.h.as_f64(), Some(80.0));
    assert_eq!(img.alt_text.as_deref(), Some("pic"));
    assert_eq!(img.attrs.doc_start, Some(1));

    // the wrapped inline text still paints (three lines)
    let text_lines = text_prims(prims).len();
    assert_eq!(text_lines, 3, "wrapped inline text must still paint");

    // a square-wrap float is a FRONT float → it paints after the body text
    let img_idx = prims
        .iter()
        .position(|p| matches!(p, Primitive::Image(_)))
        .unwrap();
    let first_text_idx = prims
        .iter()
        .position(|p| matches!(p, Primitive::Text(t) if !t.text.is_empty()))
        .unwrap();
    assert!(
        img_idx > first_text_idx,
        "front float paints after body text"
    );

    let dl_behind: DisplayList =
        serde_json::from_str(&build_display_list_json(&make("behind")).unwrap()).unwrap();
    let bp = &dl_behind.pages[0].primitives;
    assert_eq!(image_prims(bp).len(), 1, "behind float still paints");
    let b_img_idx = bp
        .iter()
        .position(|p| matches!(p, Primitive::Image(_)))
        .unwrap();
    let b_text_idx = bp
        .iter()
        .position(|p| matches!(p, Primitive::Text(t) if !t.text.is_empty()))
        .unwrap();
    assert!(
        b_img_idx < b_text_idx,
        "behind float paints before body text"
    );
}

/// Table/cell border lines carry explicit ownership metadata: the owning grid
/// cell (with its border-ownership flags) and the enclosing table-fragment
/// identity ride on every table-border line, replacing the consumer-side
/// geometric fallback association.
#[test]
fn table_border_lines_carry_cell_and_table_ownership() {
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 7, "rows": [
                { "cells": [
                    { "borders": {
                        "top": { "color": "#111111", "width": 1.0, "style": "solid" },
                        "right": { "color": "#222222", "width": 1.0, "style": "solid" },
                        "bottom": { "color": "#333333", "width": 1.0, "style": "solid" },
                        "left": { "color": "#444444", "width": 1.0, "style": "solid" }
                      },
                      "blocks": [{ "kind": "paragraph", "id": 700, "pmStart": 2, "pmEnd": 6,
                                   "runs": [{ "kind": "text", "text": "cell", "pmStart": 2 }] }] }
                ] }
            ] },
            "measure": { "kind": "table", "columnWidths": [100.0], "totalHeight": 24.0,
                "rows": [
                    { "height": 24.0, "cells": [
                        { "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 4,
                                        "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }
                    ] }
                ] }
        }],
        "options": {},
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": {}, "fragments": [
                { "kind": "table", "blockId": 7, "x": 50.0, "y": 50.0, "width": 100.0,
                  "height": 24.0, "rowStart": 0, "rowEnd": 1 } ] }
        ] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();

    let borders: Vec<&docx_layout::display_list::LinePrimitive> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Line(line)
                if line.role == Some(docx_layout::display_list::LineRole::TableBorder) =>
            {
                Some(line)
            }
            _ => None,
        })
        .collect();
    assert_eq!(borders.len(), 4, "four bordered edges expected: {json}");
    for line in &borders {
        if line.color == "#111111" {
            assert_eq!(line.y1.as_f64(), Some(50.5));
            assert_eq!(line.y2.as_f64(), Some(50.5));
        } else if line.color == "#333333" {
            assert_eq!(line.y1.as_f64(), Some(73.5));
            assert_eq!(line.y2.as_f64(), Some(73.5));
        }
        let cell = line.attrs.cell.as_ref().expect("border line carries cell");
        assert_eq!(
            (cell.row, cell.col, cell.row_span, cell.col_span),
            (0, 0, 1, 1)
        );
        assert_eq!(cell.cell_id.as_deref(), Some("7-r0-c0"));
        // every authored edge is owned by this single cell
        assert_eq!(cell.owns_top_border, Some(true));
        assert_eq!(cell.owns_left_border, Some(true));
        let table = line
            .attrs
            .table
            .as_ref()
            .expect("border line carries table");
        assert_eq!(table.table_id, "7");
    }

    // ownership serializes to the wire (camelCase, additive)
    assert!(json.contains(r#""borderOwner":"cell""#), "{json}");
    assert!(json.contains(r#""cellId":"7-r0-c0""#), "{json}");
}

/// Shape picture fills thread the full resolved payload — safe embedded
/// source, source crop, fill mode, tile parameters, and alpha — into the
/// primitive's `fillPaint`, and refuse to pass through a non-embedded source.
#[test]
fn shape_picture_fill_payload_threads_to_fill_paint() {
    let build = |src: &str| -> serde_json::Value {
        let input = serde_json::json!({
            "measured": [{
                "block": {
                    "kind": "shape",
                    "id": 8,
                    "shapeType": "rect",
                    "geometryPath": [
                        { "type": "move", "x": 0.0, "y": 0.0 },
                        { "type": "line", "x": 1.0, "y": 0.0 },
                        { "type": "close" }
                    ],
                    "fill": {
                        "type": "picture",
                        "pictureRelId": "rId5",
                        "pictureSrc": src,
                        "pictureSrcRect": { "left": 0.1, "top": 0.2 },
                        "pictureFillMode": "tile",
                        "pictureTile": { "scaleX": 0.5, "scaleY": 0.5, "alignment": "ctr", "flip": "xy" },
                        "pictureStretchRect": { "left": 0.05 },
                        "pictureOpacity": 0.75
                    },
                    "width": 100.0,
                    "height": 50.0
                },
                "measure": { "kind": "shape", "width": 100.0, "height": 50.0 }
            }],
            "options": {},
            "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
                { "kind": "shape", "blockId": 8, "x": 10.0, "y": 10.0, "width": 100.0, "height": 50.0 }
            ] }] }
        });
        let json = build_display_list_json(&input.to_string()).expect("builds");
        let dl: serde_json::Value = serde_json::from_str(&json).unwrap();
        dl["pages"][0]["primitives"][0]["fillPaint"].clone()
    };

    let paint = build("data:image/png;base64,AAA");
    assert_eq!(paint["kind"], "picture");
    assert_eq!(paint["pictureRelId"], "rId5");
    assert_eq!(paint["pictureSrc"], "data:image/png;base64,AAA");
    assert_eq!(paint["pictureSrcRect"]["left"], 0.1);
    assert_eq!(paint["pictureFillMode"], "tile");
    assert_eq!(paint["pictureTile"]["alignment"], "ctr");
    assert_eq!(paint["pictureTile"]["flip"], "xy");
    assert_eq!(paint["pictureStretchRect"]["left"], 0.05);
    assert_eq!(paint["pictureOpacity"], 0.75);

    // a non-embedded scheme is dropped at the emission gate (defense in depth
    // behind the parser-side embedded-only resolution)
    let external = build("https://example.com/tracker.png");
    assert!(
        external.get("pictureSrc").is_none(),
        "external pictureSrc must not pass through: {external}"
    );
}

/// Modern w14 text effects ride the run formatting losslessly onto the
/// text primitive so the canvas backend can replay glow/textFill/outline.
#[test]
fn modern_text_effects_thread_to_text_primitives() {
    let effects = serde_json::json!({
        "glow": { "color": "#00ff00", "radius": 4 },
        "shadow": { "blurRadius": 3, "direction": 135, "distance": 1.25, "color": null },
        "reflection": { "blurRadius": 1.5, "startOpacity": 0.5, "endOpacity": 0, "direction": 90, "distance": 2 },
        "textOutline": { "width": 1, "color": "#123456", "dash": "solid", "noFill": false },
        "textFill": { "kind": "gradient", "angle": 45, "color": "#ff00aa", "stops": [
            {"position": 0, "color": "#abcdef"}, {"position": 1, "color": "#123456"}
        ] }
    });
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 2, "pmEnd": 8,
                "runs": [{ "kind": "text", "text": "hello", "pmStart": 2,
                           "modernEffects": effects }] },
            "measure": { "kind": "paragraph", "totalHeight": 24.0,
                "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                            "width": 50.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }
        }],
        "options": {},
        "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 }, "margins": {}, "fragments": [
            { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 300.0,
              "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 2, "pmEnd": 8 }
        ] }] }
    });
    let json = build_display_list_json(&input.to_string()).expect("builds");
    let dl: DisplayList = serde_json::from_str(&json).unwrap();
    let text = dl.pages[0]
        .primitives
        .iter()
        .find_map(|p| match p {
            Primitive::Text(t) if t.text == "hello" => Some(t),
            _ => None,
        })
        .expect("text primitive");
    let actual = serde_json::to_string(&text.attrs.modern_effects).unwrap();
    assert_eq!(actual, effects.to_string());
    assert!(json.contains(&format!(r#""modernEffects":{effects}"#)));
}

/// Word hangs an `auto` line's first baseline off the box top: raising the
/// multiple grows the box downward and leaves the baseline put. Measured on
/// Word 16.113, Arial 72pt, 1-inch top margin — 139.552pt under w:line 240,
/// 276, 288, 360 and 480 alike (spread 0.045pt), against the model's
/// 72 + (1854 + 67) / 2048 x 72 = 139.535pt, inside the 0.25pt device grid.
#[test]
fn auto_spacing_keeps_the_first_baseline_at_the_top_of_a_taller_box() {
    const WORD_BASELINE_PT: f64 = 139.552;
    const ASCENT: f64 = 1921.0 / 2048.0 * 72.0;
    const DESCENT: f64 = 434.0 / 2048.0 * 72.0;
    const SINGLE: f64 = ASCENT + DESCENT;

    for multiple in [1.0_f64, 1.15, 1.2, 1.5, 2.0] {
        let height = SINGLE * multiple;
        let input = serde_json::json!({
            "measured": [{
                "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 7,
                    "runs": [{ "kind": "text", "text": "Hxdpq", "pmStart": 1, "pmEnd": 6 }] },
                "measure": { "kind": "paragraph", "totalHeight": height, "lines": [
                    { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                      "width": 200.0, "ascent": ASCENT, "descent": DESCENT,
                      "lineHeight": height }
                ] }
            }],
            "options": {},
            "layout": { "pages": [{ "size": { "w": 612.0, "h": 792.0 }, "margins": {},
                "fragments": [
                    { "kind": "paragraph", "blockId": 1, "x": 72.0, "y": 72.0,
                      "width": 468.0, "height": height, "fromLine": 0, "toLine": 1,
                      "pmStart": 1, "pmEnd": 7 }
                ] }] }
        })
        .to_string();

        let dl = build_dl(&input);
        let baseline = text_prims(&dl.pages[0].primitives)
            .first()
            .expect("one text primitive")
            .3;
        assert!(
            (baseline - (72.0 + ASCENT)).abs() < 0.01,
            "multiple {multiple}: baseline {baseline} (want {})",
            72.0 + ASCENT
        );
        assert!(
            (baseline - WORD_BASELINE_PT).abs() <= 0.25,
            "multiple {multiple}: baseline {baseline} is off Word's {WORD_BASELINE_PT} \
             by more than its 0.25pt device grid"
        );
    }
}

#[test]
fn unbuilt_page_spans_read_positions_as_a_fresh_build_does() {
    use docx_layout::types::{Input, LayoutBlock};
    let raw = std::fs::read_to_string(fixture_path("table-splits-with-repeated-header", "input"))
        .unwrap();
    let input: Input = serde_json::from_str(&raw).unwrap();
    let layout = docx_layout::compute_layout_input(&mut input.clone()).unwrap();
    let unbuilt = |_: usize| false;
    for value in [f64::NAN, f64::INFINITY, 12.5, 1e30, 18.0] {
        let mut changed = input.clone();
        let LayoutBlock::Table(table) = &mut changed.measured[0].block else {
            panic!("the fixture opens with a table");
        };
        let LayoutBlock::Paragraph(paragraph) = &mut table.rows[4].cells[0].blocks[0] else {
            panic!("the row opens with a paragraph");
        };
        paragraph.pm_start = Some(value);
        paragraph.pm_end = Some(20.0);
        let fresh = docx_layout::build_resident_display_list_partial_observed(
            &changed,
            &layout,
            "{}",
            &unbuilt,
            &mut || {},
        );
        let (mut resident, mut list) = docx_layout::build_resident_display_list_partial_observed(
            &input,
            &layout,
            "{}",
            &unbuilt,
            &mut || {},
        )
        .unwrap();
        let updated = docx_layout::update_resident_display_list_incremental_partial_observed(
            &changed,
            &layout,
            &mut resident,
            &mut list,
            0,
            layout.pages.len(),
            &[],
            &std::collections::HashMap::new(),
            &unbuilt,
            &mut || {},
        );
        match fresh {
            Ok((_, fresh)) => {
                assert!(updated.unwrap(), "{value}");
                assert_eq!(list.pages, fresh.pages, "{value}");
            }
            Err(_) => assert!(updated.is_err(), "{value}"),
        }
    }
}

/// Word draws a boxed paragraph's left edge where its hanging first line
/// begins, so the outdented label sits inside the box.
#[test]
fn paragraph_borders_enclose_a_hanging_first_line() {
    let edge = serde_json::json!({ "style": "single", "width": 1.0, "space": 0.0 });
    for (left, hanging, left_edge) in [
        (60.0, 60.0, 50.0),
        (60.0, 20.0, 90.0),
        (60.0, 0.0, 110.0),
        (-48.0, 24.0, -22.0),
    ] {
        let mut input = serde_json::json!({
            "measured": [{
                "block": { "kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 6,
                    "attrs": { "indent": { "left": left, "right": 0.0, "hanging": hanging },
                        "borders": { "top": edge, "bottom": edge, "left": edge, "right": edge } },
                    "runs": [{ "kind": "text", "text": "Remark", "pmStart": 1 }] },
                "measure": { "kind": "paragraph", "totalHeight": 20.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 6,
                        "width": 40.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 20.0 }] }
            }],
            "options": { "pageSize": { "w": 400.0, "h": 200.0 },
                "margins": { "top": 20.0, "right": 20.0, "bottom": 20.0, "left": 50.0 } }
        });
        input["layout"] = serde_json::from_str(
            &docx_layout::layout_to_canonical_json(&input.to_string()).unwrap(),
        )
        .unwrap();
        let dl = build_dl(&input.to_string());
        let verticals: Vec<f64> = dl.pages[0]
            .primitives
            .iter()
            .filter_map(|p| match p {
                Primitive::Line(line)
                    if line.role == Some(docx_layout::display_list::LineRole::Border)
                        && line.x1 == line.x2 =>
                {
                    line.x1.as_f64()
                }
                _ => None,
            })
            .collect();
        assert_eq!(
            verticals,
            vec![left_edge, 380.0],
            "left {left}, hanging {hanging}"
        );
    }
}

fn per_cell_split_input(right_lines: usize) -> serde_json::Value {
    per_cell_split_cells(&[
        (if right_lines < 6 { 4 } else { 6 }, 0.0),
        (right_lines, 4.4),
    ])
}

/// A filler paragraph, then a one-row table whose cells hold one paragraph of
/// `(lines, space before)` each.
fn per_cell_split_cells(spec: &[(usize, f64)]) -> serde_json::Value {
    use serde_json::json;
    let paragraph = |id: usize, count: usize, before: f64| {
        json!({
            "kind": "paragraph", "id": id, "pmStart": id, "pmEnd": id + count * 10,
            "attrs": {"spacing": {"before": before}},
            "runs": (0..count).map(|line| json!({"kind": "text", "text": format!("{id}-{line}"),
                "pmStart": id + line * 10})).collect::<Vec<_>>()
        })
    };
    let extent = |count: usize| {
        json!({
            "kind": "paragraph", "totalHeight": count * 20,
            "lines": (0..count).map(|line| json!({"headRun": line, "headChar": 0,
                "tailRun": line, "tailChar": 5, "width": 40, "ascent": 16, "descent": 4,
                "lineHeight": 20})).collect::<Vec<_>>()
        })
    };
    let width = if spec.len() > 2 { 70.0 } else { 100.0 };
    let heights: Vec<f64> = spec
        .iter()
        .map(|(lines, before)| *lines as f64 * 20.0 + before)
        .collect();
    let row_height = heights.iter().copied().fold(0.0, f64::max);
    let cells: Vec<_> = spec
        .iter()
        .enumerate()
        .map(|(index, (lines, before))| {
            json!({"id": index, "background": "#eeeeee",
                "blocks": [paragraph(100 * (index + 1), *lines, *before)]})
        })
        .collect();
    let measures: Vec<_> = spec
        .iter()
        .zip(&heights)
        .map(|((lines, _), height)| {
            json!({"width": width, "height": height, "blocks": [extent(*lines)]})
        })
        .collect();
    json!({
        "measured": [
            {"block": paragraph(1, 2, 0.0), "measure": extent(2)},
            {"block": {"kind": "table", "id": 7, "columnWidths": vec![width; spec.len()],
                "rows": [{"id": 0, "cells": cells}]},
             "measure": {"kind": "table", "columnWidths": vec![width; spec.len()],
                "totalWidth": width * spec.len() as f64, "totalHeight": row_height,
                "rows": [{"height": row_height, "cells": measures}]}}
        ],
        "options": {"pageSize": {"w": 240, "h": 120},
            "margins": {"top": 10, "right": 10, "bottom": 10, "left": 10}}
    })
}

#[test]
fn per_cell_slices_paint_only_their_lines_and_hit_the_continued_paragraph() {
    use std::collections::BTreeSet;
    for right_lines in [2, 4, 6] {
        let mut input = per_cell_split_input(right_lines);
        input["layout"] =
            serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap())
                .unwrap();
        let dl = build_dl(&input.to_string());
        assert_eq!(dl.pages.len(), 2);
        let mut seen = [BTreeSet::new(), BTreeSet::new()];
        for (page_index, page) in dl.pages.iter().enumerate() {
            let fragment = input["layout"]["pages"][page_index]["fragments"]
                .as_array()
                .unwrap()
                .iter()
                .find(|fragment| fragment["kind"] == "table")
                .unwrap();
            assert!(fragment.get("cellClips").is_some());
            let band_top = fragment["y"].as_f64().unwrap();
            let band_bottom = band_top + fragment["height"].as_f64().unwrap();
            for primitive in &page.primitives {
                let Primitive::Text(text) = primitive else {
                    continue;
                };
                let Some(cell) = text.attrs.cell.as_ref() else {
                    continue;
                };
                let cell_index = cell.col as usize;
                let line = text.attrs.line_index.unwrap() as usize;
                assert!(
                    seen[cell_index].insert(line),
                    "cell {cell_index}, duplicate line {line}"
                );
                let clip = text
                    .attrs
                    .clip_group
                    .as_ref()
                    .unwrap()
                    .clip
                    .as_ref()
                    .unwrap();
                let box_top = clip.y.as_ref().unwrap().as_f64().unwrap();
                let box_bottom = box_top + clip.h.as_ref().unwrap().as_f64().unwrap();
                let baseline = text.baseline_y.as_f64().unwrap();
                let top = baseline - 16.0;
                let bottom = baseline + 4.0;
                assert!(top >= box_top - 0.01 && bottom <= box_bottom + 0.01);
                assert!(top >= band_top - 0.01 && bottom <= band_bottom + 0.01);
                assert_eq!(box_top, band_top);
                assert!((box_bottom - band_bottom).abs() < 0.01);
                if page_index == 1 && cell_index == 1 {
                    let hit =
                        hit_test(&dl, 1, text.x.as_f64().unwrap() + 10.0, baseline - 4.0).unwrap();
                    let start = text.attrs.doc_start.unwrap();
                    let end = text.attrs.doc_end.unwrap();
                    assert!((start..=end).contains(&hit));
                    assert!((200..200 + right_lines as i64 * 10).contains(&hit));
                }
            }
        }
        assert_eq!(seen[0], (0..if right_lines < 6 { 4 } else { 6 }).collect());
        assert_eq!(seen[1], (0..right_lines).collect());
        if right_lines == 2 {
            assert!(
                !dl.pages[1]
                    .primitives
                    .iter()
                    .filter_map(doc_attrs)
                    .any(
                        |attrs| attrs.cell.as_ref().is_some_and(|cell| cell.col == 1)
                            && attrs.doc_start.is_some()
                    )
            );
        }
    }
}

#[test]
fn per_cell_windows_paint_an_atomic_nested_table_only_on_the_continuation() {
    let mut input = nested_table_cell_window::input();
    input["layout"] =
        serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap()).unwrap();
    let dl = build_dl(&input.to_string());
    assert_eq!(dl.pages.len(), 2);
    let nested: Vec<_> = dl
        .pages
        .iter()
        .enumerate()
        .flat_map(|(page_index, page)| {
            page.primitives
                .iter()
                .filter_map(doc_attrs)
                .filter(|attrs| {
                    attrs.block_key.as_deref() == Some("nested")
                        || attrs.block_id.as_ref().and_then(|id| id.as_u64()) == Some(50)
                })
                .map(move |attrs| (page_index, attrs.line_index))
        })
        .collect();
    assert_eq!(nested, [(1, Some(0)), (1, Some(1)), (1, Some(2))]);
}

#[test]
fn per_cell_window_keeps_and_clips_a_paragraph_border_at_its_bottom() {
    use serde_json::json;
    let mut input = per_cell_split_input(2);
    input["measured"][1]["block"]["rows"][0]["cells"][1]["blocks"][0]["attrs"]["borders"] =
        json!({"bottom": {"style": "single", "width": 2, "space": 0, "color": "#123456"}});
    input["layout"] =
        serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap()).unwrap();
    let fragment = input["layout"]["pages"][0]["fragments"]
        .as_array()
        .unwrap()
        .iter()
        .find(|fragment| fragment["kind"] == "table")
        .unwrap();
    let window = fragment["cellClips"]
        .as_array()
        .unwrap()
        .iter()
        .find(|clip| clip["cell"] == 1)
        .unwrap();
    let top = fragment["y"].as_f64().unwrap();
    let height = window["bottom"].as_f64().unwrap() - window["top"].as_f64().unwrap();
    assert!((height - 44.4).abs() < 0.01);
    let dl = build_dl(&input.to_string());
    assert_eq!(dl.pages.len(), 2);
    let borders: Vec<_> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Line(line)
                if line.border_owner == Some(docx_layout::display_list::BorderOwner::Paragraph)
                    && line.color == "#123456" =>
            {
                Some(line)
            }
            _ => None,
        })
        .collect();
    assert_eq!(borders.len(), 1);
    let border = borders[0];
    assert_eq!(border.y1, border.y2);
    assert!((border.y1.as_f64().unwrap() - (top + height)).abs() < 0.01);
    assert_eq!(border.stroke_width.as_f64(), Some(2.0));
    let clip = border
        .attrs
        .clip_group
        .as_ref()
        .unwrap()
        .clip
        .as_ref()
        .unwrap();
    assert_eq!(clip.y.as_ref().unwrap().as_f64(), Some(top));
    assert!((clip.h.as_ref().unwrap().as_f64().unwrap() - height).abs() < 0.01);
}

#[test]
fn per_cell_window_keeps_a_completed_paragraph_border_inside_the_physical_cell_clip() {
    use serde_json::json;
    let mut input = per_cell_split_cells(&[(6, 0.0), (6, 4.4), (2, 0.0)]);
    input["measured"][1]["block"]["rows"][0]["cells"][2]["blocks"][0]["attrs"]["borders"] =
        json!({"bottom": {"style": "single", "width": 2, "space": 0, "color": "#123456"}});
    input["layout"] =
        serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap()).unwrap();
    let fragment = input["layout"]["pages"][0]["fragments"]
        .as_array()
        .unwrap()
        .iter()
        .find(|fragment| fragment["kind"] == "table")
        .unwrap();
    let window = fragment["cellClips"]
        .as_array()
        .unwrap()
        .iter()
        .find(|clip| clip["cell"] == 2)
        .unwrap();
    assert_eq!(window["top"].as_f64(), Some(0.0));
    assert_eq!(
        window["bottom"],
        input["measured"][1]["measure"]["rows"][0]["cells"][2]["height"]
    );
    let top = fragment["y"].as_f64().unwrap();
    let window_bottom = top + window["bottom"].as_f64().unwrap();
    let physical_bottom = top + fragment["height"].as_f64().unwrap();
    assert!(physical_bottom > window_bottom + 1.0);
    let dl = build_dl(&input.to_string());
    assert_eq!(dl.pages.len(), 2);
    let borders: Vec<_> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Line(line)
                if line.border_owner == Some(docx_layout::display_list::BorderOwner::Paragraph)
                    && line.color == "#123456" =>
            {
                Some(line)
            }
            _ => None,
        })
        .collect();
    assert_eq!(borders.len(), 1);
    let border = borders[0];
    assert_eq!(border.y1, border.y2);
    assert!((border.y1.as_f64().unwrap() - window_bottom).abs() < 0.01);
    assert_eq!(border.stroke_width.as_f64(), Some(2.0));
    let clip = border
        .attrs
        .clip_group
        .as_ref()
        .unwrap()
        .clip
        .as_ref()
        .unwrap();
    let clip_top = clip.y.as_ref().unwrap().as_f64().unwrap();
    let clip_bottom = clip_top + clip.h.as_ref().unwrap().as_f64().unwrap();
    assert_eq!(clip_top, top);
    assert!((clip_bottom - physical_bottom).abs() < 0.01);
    assert!(border.y1.as_f64().unwrap() + 1.0 <= clip_bottom);
}

#[test]
fn per_cell_window_keeps_a_spaced_bottom_border_below_completed_content() {
    use serde_json::json;
    let mut input = per_cell_split_cells(&[(4, 0.0), (6, 4.4), (2, 0.0)]);
    input["measured"][1]["block"]["rows"][0]["cells"][2]["blocks"][0]["attrs"]["borders"] =
        json!({"bottom": {"style": "single", "width": 2, "space": 2, "color": "#123456"}});
    input["layout"] =
        serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap()).unwrap();
    let fragment = input["layout"]["pages"][0]["fragments"]
        .as_array()
        .unwrap()
        .iter()
        .find(|fragment| fragment["kind"] == "table")
        .unwrap();
    let window = fragment["cellClips"]
        .as_array()
        .unwrap()
        .iter()
        .find(|clip| clip["cell"] == 2)
        .unwrap();
    assert_eq!(window["top"].as_f64(), Some(0.0));
    assert_eq!(window["bottom"].as_f64(), Some(40.0));
    assert!((fragment["height"].as_f64().unwrap() - 44.4).abs() < 0.01);
    let top = fragment["y"].as_f64().unwrap();
    let window_bottom = top + window["bottom"].as_f64().unwrap();
    let physical_bottom = top + fragment["height"].as_f64().unwrap();
    let dl = build_dl(&input.to_string());
    assert_eq!(dl.pages.len(), 2);
    let borders: Vec<_> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Line(line)
                if line.border_owner == Some(docx_layout::display_list::BorderOwner::Paragraph)
                    && line.color == "#123456" =>
            {
                Some(line)
            }
            _ => None,
        })
        .collect();
    assert_eq!(borders.len(), 1);
    let border = borders[0];
    assert_eq!(border.y1, border.y2);
    let centre = border.y1.as_f64().unwrap();
    assert!((centre - (window_bottom + 2.0)).abs() < 0.01);
    assert_eq!(border.stroke_width.as_f64(), Some(2.0));
    assert!(centre - 1.0 > window_bottom);
    assert!(centre + 1.0 < physical_bottom);
    let clip = border
        .attrs
        .clip_group
        .as_ref()
        .unwrap()
        .clip
        .as_ref()
        .unwrap();
    let clip_top = clip.y.as_ref().unwrap().as_f64().unwrap();
    let clip_bottom = clip_top + clip.h.as_ref().unwrap().as_f64().unwrap();
    assert_eq!(clip_top, top);
    assert!((clip_bottom - physical_bottom).abs() < 0.01);
}

#[test]
fn per_cell_windows_keep_border_strokes_overlapping_their_edges() {
    use serde_json::json;
    for (style, space) in [
        ("single", 0.5),
        ("double", 1.2),
        ("triple", 2.2),
        ("thinThick", 1.1),
        ("thickThin", 1.1),
        ("wave", 1.75),
        ("doubleWave", 3.4),
    ] {
        for edge in ["top", "bottom"] {
            let mut input = per_cell_split_input(2);
            let mut borders = json!({});
            borders[edge] = json!({"style": style, "width": 2,
                "space": if edge == "top" { 4.4 + space } else { space }, "color": "#123456"});
            input["measured"][1]["block"]["rows"][0]["cells"][1]["blocks"][0]["attrs"]["borders"] =
                borders;
            input["layout"] =
                serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap())
                    .unwrap();
            let fragment = input["layout"]["pages"][0]["fragments"]
                .as_array()
                .unwrap()
                .iter()
                .find(|fragment| fragment["kind"] == "table")
                .unwrap();
            let window = fragment["cellClips"]
                .as_array()
                .unwrap()
                .iter()
                .find(|clip| clip["cell"] == 1)
                .unwrap();
            let top = fragment["y"].as_f64().unwrap();
            let bottom = top + window["bottom"].as_f64().unwrap() - window["top"].as_f64().unwrap();
            let dl = build_dl(&input.to_string());
            let borders: Vec<_> = dl.pages[0]
                .primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    Primitive::Line(line)
                        if line.border_owner
                            == Some(docx_layout::display_list::BorderOwner::Paragraph)
                            && line.color == "#123456" =>
                    {
                        Some(line)
                    }
                    _ => None,
                })
                .collect();
            assert_eq!(borders.len(), 1, "{style} {edge}");
            let border = borders[0];
            let centre = if edge == "top" {
                top - space
            } else {
                bottom + space
            };
            assert!(
                (border.y1.as_f64().unwrap() - centre).abs() < 0.01,
                "{style} {edge}"
            );
            assert_eq!(border.y1, border.y2);
            let clip = border
                .attrs
                .clip_group
                .as_ref()
                .unwrap()
                .clip
                .as_ref()
                .unwrap();
            assert_eq!(clip.y.as_ref().unwrap().as_f64(), Some(top));
            assert!(
                (clip.h.as_ref().unwrap().as_f64().unwrap() - (bottom - top)).abs() < 0.01,
                "{style} {edge}"
            );
        }
    }
}

#[test]
fn per_cell_windows_survive_the_resident_display_conversion() {
    let input = per_cell_split_input(6);
    let mut pagination: docx_layout::types::Input = serde_json::from_value(input.clone()).unwrap();
    let layout = docx_layout::compute_layout_input(&mut pagination).unwrap();
    let mut wire = serde_json::to_value(&pagination).unwrap();
    wire["layout"] = serde_json::to_value(&layout).unwrap();
    let json = build_dl(&wire.to_string());
    let fonts = ooxml_text::FontStore::new();
    let resident = docx_layout::display_list::build_display_list_value_from_resident_with_fonts(
        &pagination,
        &layout,
        "{}",
        &fonts,
    )
    .unwrap();
    assert_eq!(
        serde_json::to_string(&resident).unwrap(),
        serde_json::to_string(&json).unwrap()
    );
    assert!(
        wire["layout"]["pages"]
            .as_array()
            .unwrap()
            .iter()
            .all(|page| {
                page["fragments"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .filter(|fragment| fragment["kind"] == "table")
                    .all(|fragment| fragment.get("cellClips").is_some())
            })
    );
}

#[test]
fn a_row_after_per_cell_continuations_uses_the_shared_remaining_band() {
    use serde_json::json;
    let mut input = per_cell_split_input(6);
    input["measured"][1]["block"]["rows"]
        .as_array_mut()
        .unwrap()
        .push(json!({
            "id": 1, "cells": [
                {"id": 2, "blocks": [{"kind": "paragraph", "id": 300, "pmStart": 300, "pmEnd": 306,
                    "runs": [{"kind": "text", "text": "after", "pmStart": 301}]}]},
                {"id": 3, "blocks": []}
            ]
        }));
    input["measured"][1]["measure"]["rows"]
        .as_array_mut()
        .unwrap()
        .push(json!({
            "height": 20, "cells": [
                {"width": 100, "height": 20, "blocks": [{"kind": "paragraph", "totalHeight": 20,
                    "lines": [{"headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 5,
                        "width": 40, "ascent": 16, "descent": 4, "lineHeight": 20}]}]},
                {"width": 100, "height": 0, "blocks": []}
            ]
        }));
    input["measured"][1]["measure"]["totalHeight"] = json!(144.4);
    input["layout"] =
        serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap()).unwrap();
    let dl = build_dl(&input.to_string());
    assert_eq!(dl.pages.len(), 2);
    let after = dl.pages[1]
        .primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::Text(text) if text.text == "after" => Some(text),
            _ => None,
        })
        .unwrap();
    assert_eq!(after.baseline_y.as_f64(), Some(106.0));
    let clip = after
        .attrs
        .clip_group
        .as_ref()
        .unwrap()
        .clip
        .as_ref()
        .unwrap();
    assert_eq!(clip.y.as_ref().unwrap().as_f64(), Some(90.0));
    assert_eq!(clip.h.as_ref().unwrap().as_f64(), Some(20.0));
    let first_row = dl.pages[1]
        .primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::Text(text) if text.attrs.cell.as_ref().is_some_and(|cell| cell.row == 0) => {
                Some(text)
            }
            _ => None,
        })
        .unwrap();
    let clip = first_row
        .attrs
        .clip_group
        .as_ref()
        .unwrap()
        .clip
        .as_ref()
        .unwrap();
    assert_eq!(clip.y.as_ref().unwrap().as_f64(), Some(10.0));
    assert_eq!(clip.h.as_ref().unwrap().as_f64(), Some(80.0));
}

#[test]
fn section_page_borders_paint_on_their_pages() {
    use serde_json::json;
    let mut input = json!({
        "measured": [{
            "block": {"kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 5,
                "runs": [{"kind": "text", "text": "text", "pmStart": 1}]},
            "measure": {"kind": "paragraph", "totalHeight": 20, "lines": [{"headRun": 0,
                "headChar": 0, "tailRun": 0, "tailChar": 4, "width": 40, "ascent": 16,
                "descent": 4, "lineHeight": 20}]}
        }],
        "options": {"pageSize": {"w": 240, "h": 120},
            "margins": {"top": 10, "right": 10, "bottom": 10, "left": 10}}
    });
    input["layout"] =
        serde_json::from_str(&docx_layout::layout_to_json(&input.to_string()).unwrap()).unwrap();
    let side = json!({"style": "single", "size": 4, "space": 24});
    input["layout"]["pages"][0]["pageBorders"] = json!({"offsetFrom": "page",
        "top": side, "right": side, "bottom": side, "left": side});
    let dl = build_dl(&input.to_string());
    let border = serde_json::to_value(&dl.pages[0].page_borders).unwrap();
    assert_eq!(border.as_array().map(Vec::len), Some(1));
    let edges = ["x", "y", "w", "h"].map(|key| border[0][key].as_f64());
    assert_eq!(edges, [Some(32.0), Some(32.0), Some(176.0), Some(56.0)]);

    input["layout"]["pages"][0]["pageBorders"]["display"] = json!("notFirstPage");
    input["layout"]["pages"][0]["number"] = json!(5);
    input["layout"]["pages"][0]["sectionPageIndex"] = json!(0);
    assert!(
        build_dl(&input.to_string()).pages[0]
            .page_borders
            .is_empty()
    );
}

#[test]
fn tracked_change_runs_paint_word_marks() {
    use docx_layout::display_list::DisplayBorderStyle;

    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 23, "runs": [
                { "kind": "text", "text": "inserted", "pmStart": 1, "pmEnd": 9,
                  "underline": { "style": "dotted", "color": "#00FF00" },
                  "isInsertion": true, "changeAuthor": "A", "changeDate": "2026", "changeRevisionId": 5,
                  "revisionPaint": { "insertionColor": "#0078D4" } },
                { "kind": "text", "text": "deleted", "pmStart": 9, "pmEnd": 16,
                  "isDeletion": true, "changeAuthor": "B", "changeDate": "2026", "changeRevisionId": 6,
                  "revisionPaint": { "deletionColor": "#5C2E91" } },
                { "kind": "text", "text": "moved", "pmStart": 16, "pmEnd": 21,
                  "isInsertion": true, "changeAuthor": "B", "changeDate": "2026", "changeRevisionId": 7,
                  "revisionPaint": { "insertionColor": "#2C6234", "insertionMove": true } }
            ] },
            "measure": { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": 2, "tailChar": 5,
                  "width": 160.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
            ] }
        }],
        "options": { "trackedChangeAppearance": "word" },
        "layout": { "pages": [
            { "size": { "w": 400.0, "h": 200.0 }, "margins": { "left": 96.0 }, "fragments": [
                { "kind": "paragraph", "blockId": 1, "x": 96.0, "y": 50.0, "width": 200.0,
                  "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 23 }
            ] }
        ] }
    });

    let a = build_display_list_json(&input.to_string()).expect("builds");
    let b = build_display_list_json(&input.to_string()).expect("builds");
    assert_eq!(a, b, "tracked-change build is not deterministic");

    let dl: DisplayList = serde_json::from_str(&a).unwrap();
    let primitives = &dl.pages[0].primitives;
    let decos: Vec<&DecorationPrimitive> = primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Decoration(d) => Some(d),
            _ => None,
        })
        .collect();
    assert!(
        decos.iter().all(|d| d.deco != DecoKind::Highlight),
        "Word paints no revision wash"
    );
    let text_color = |text: &str| {
        primitives.iter().find_map(|p| match p {
            Primitive::Text(t) if t.text == text => Some(t.color.clone()),
            _ => None,
        })
    };
    assert_eq!(text_color("inserted").as_deref(), Some("#0078D4"));
    assert_eq!(text_color("deleted").as_deref(), Some("#5C2E91"));
    assert_eq!(text_color("moved").as_deref(), Some("#2C6234"));

    let rules: Vec<(DecoKind, &str, bool, bool, Option<DisplayBorderStyle>)> = decos
        .iter()
        .map(|d| (d.deco, d.color.as_str(), d.dashed, d.dotted, d.attrs.style))
        .collect();
    assert_eq!(
        rules,
        vec![
            (DecoKind::Underline, "#0078D4", false, false, None),
            (DecoKind::Strike, "#5C2E91", false, false, None),
            (
                DecoKind::Underline,
                "#2C6234",
                false,
                false,
                Some(DisplayBorderStyle::Double)
            ),
        ],
        "an insertion replaces the run's underline with one solid rule; a move doubles it"
    );

    let bars: Vec<(f64, f64, f64, f64, &str)> = primitives
        .iter()
        .filter_map(|p| match p {
            Primitive::Rect(r) => Some((
                r.x.as_f64().unwrap(),
                r.y.as_f64().unwrap(),
                r.w.as_f64().unwrap(),
                r.h.as_f64().unwrap(),
                r.fill.as_str(),
            )),
            _ => None,
        })
        .collect();
    assert_eq!(bars, vec![(48.0, 50.0, 0.96, 24.0, "#000000")]);
}

#[test]
fn word_change_bars_stay_in_the_page_margin_for_vertical_cells() {
    for direction in ["tbRl", "btLr"] {
        let input = serde_json::json!({
            "measured": [{
                "block": { "kind": "table", "id": 2, "rows": [{ "cells": [{
                    "textDirection": direction,
                    "blocks": [{ "kind": "paragraph", "id": 3, "pmStart": 1, "pmEnd": 2,
                        "runs": [{ "kind": "text", "text": "A", "pmStart": 1, "pmEnd": 2,
                            "isInsertion": true, "revisionPaint": { "insertionColor": "#D13438" } }]
                    }]
                }] }] },
                "measure": { "kind": "table", "columnWidths": [80.0], "totalHeight": 64.0,
                    "rows": [{ "height": 64.0, "cells": [{ "blocks": [{
                        "kind": "paragraph", "totalHeight": 24.0, "lines": [{
                            "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                            "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0
                        }]
                    }] }] }]
                }
            }],
            "options": { "trackedChangeAppearance": "word" },
            "layout": { "pages": [{
                "size": { "w": 400.0, "h": 300.0 }, "margins": { "left": 96.0 },
                "fragments": [{ "kind": "table", "blockId": 2, "x": 96.0, "y": 90.0,
                    "width": 80.0, "height": 64.0, "rowStart": 0, "rowEnd": 1 }]
            }] }
        });
        let dl = build_dl(&input.to_string());
        let bars: Vec<_> = dl.pages[0]
            .primitives
            .iter()
            .filter_map(|primitive| match primitive {
                Primitive::Rect(bar) if bar.fill == "#000000" => Some(bar),
                _ => None,
            })
            .collect();
        assert_eq!(bars.len(), 1, "{direction}");
        let bar = bars[0];
        assert_eq!(bar.x.as_f64(), Some(48.0), "{direction}");
        assert_eq!(bar.y.as_f64(), Some(90.0), "{direction}");
        assert_eq!(bar.w.as_f64(), Some(0.96), "{direction}");
        assert_eq!(bar.h.as_f64(), Some(64.0), "{direction}");
        assert!(bar.attrs.clip_group.is_none(), "{direction}");
    }
}

#[test]
fn word_change_bars_escape_unequal_column_table_clipping() {
    let input = serde_json::json!({
        "measured": [{
            "block": { "kind": "table", "id": 2, "rows": [{ "cells": [{
                "blocks": [{ "kind": "paragraph", "id": 3, "pmStart": 1, "pmEnd": 2,
                    "runs": [{ "kind": "text", "text": "A", "pmStart": 1, "pmEnd": 2,
                        "isInsertion": true, "revisionPaint": { "insertionColor": "#D13438" } }]
                }]
            }] }] },
            "measure": { "kind": "table", "columnWidths": [100.0], "totalHeight": 24.0,
                "rows": [{ "height": 24.0, "cells": [{ "blocks": [{
                    "kind": "paragraph", "totalHeight": 24.0, "lines": [{
                        "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                        "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0
                    }]
                }] }] }]
            }
        }],
        "options": { "trackedChangeAppearance": "word" },
        "layout": { "pages": [{
            "size": { "w": 400.0, "h": 300.0 }, "margins": { "left": 96.0 },
            "columns": { "count": 2, "equalWidth": false, "columns": [
                { "width": 80.0 }, { "width": 120.0 }
            ] },
            "fragments": [{ "kind": "table", "blockId": 2, "x": 96.0, "y": 90.0,
                "width": 80.0, "height": 24.0, "rowStart": 0, "rowEnd": 1 }]
        }] }
    });
    let dl = build_dl(&input.to_string());
    let primitives = &dl.pages[0].primitives;
    let bar = primitives
        .iter()
        .find_map(|primitive| match primitive {
            Primitive::Rect(bar) if bar.x.as_f64() == Some(48.0) && bar.fill == "#000000" => {
                Some(bar)
            }
            _ => None,
        })
        .expect("margin change bar");
    assert!(bar.attrs.clip_group.is_none());
    assert!(primitives.iter().any(|primitive| {
        matches!(primitive, Primitive::Text(text)
            if text.attrs.clip_group.as_ref().and_then(|group| group.id.as_deref()) == Some("clip-2-column"))
    }));
}

#[test]
fn word_structural_revisions_emit_pinned_margin_bars() {
    let para = serde_json::json!({
        "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 2,
            "attrs": { "pPrIns": { "revisionId": 10, "author": "Ada", "date": "2026-01-01T00:00:00Z", "changeBarOnly": true } },
            "runs": [{ "kind": "text", "text": "A", "pmStart": 1, "pmEnd": 2 }] },
        "measure": { "kind": "paragraph", "totalHeight": 24.0,
            "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                        "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }
    });
    let structural_table = serde_json::json!({
        "block": { "kind": "table", "id": 2, "rows": [
            { "trackedIns": { "revisionId": 20, "author": "Ada", "date": "2026-01-02T00:00:00Z" },
              "cells": [{ "blocks": [{ "kind": "paragraph", "id": 20, "pmStart": 10, "pmEnd": 11,
                  "runs": [{ "kind": "text", "text": "R", "pmStart": 10, "pmEnd": 11 }] }] }] },
            { "cells": [{ "trackedMarker": { "kind": "del",
                    "info": { "revisionId": 21, "author": "Ada", "date": "2026-01-03T00:00:00Z" } },
                "blocks": [{ "kind": "paragraph", "id": 21, "pmStart": 12, "pmEnd": 13,
                  "runs": [{ "kind": "text", "text": "C", "pmStart": 12, "pmEnd": 13 }] }] }] }
        ] },
        "measure": { "kind": "table", "columnWidths": [80.0], "totalHeight": 48.0,
            "rows": [
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] },
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] }
            ] }
    });
    let whole_table = serde_json::json!({
        "block": { "kind": "table", "id": 3, "rows": [
            { "trackedDel": { "revisionId": 30, "author": "Ada", "date": "2026-01-04T00:00:00Z" },
              "cells": [{ "blocks": [{ "kind": "paragraph", "id": 30, "pmStart": 20, "pmEnd": 21,
                  "runs": [{ "kind": "text", "text": "T", "pmStart": 20, "pmEnd": 21 }] }] }] },
            { "trackedDel": { "revisionId": 31, "author": "Ada", "date": "2026-01-04T00:00:00Z" },
              "cells": [{ "blocks": [{ "kind": "paragraph", "id": 31, "pmStart": 22, "pmEnd": 23,
                  "runs": [{ "kind": "text", "text": "U", "pmStart": 22, "pmEnd": 23 }] }] }] }
        ] },
        "measure": { "kind": "table", "columnWidths": [80.0], "totalHeight": 48.0,
            "rows": [
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] },
                { "height": 24.0, "cells": [{ "blocks": [{ "kind": "paragraph", "totalHeight": 24.0,
                    "lines": [{ "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                                "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }] }] }] }
            ] }
    });
    let input = serde_json::json!({
        "measured": [para, structural_table, whole_table],
        "options": { "trackedChangeAppearance": "word" },
        "layout": { "pages": [{ "size": { "w": 400.0, "h": 300.0 }, "margins": { "left": 96.0 }, "fragments": [
            { "kind": "paragraph", "blockId": 1, "x": 50.0, "y": 50.0, "width": 100.0,
              "height": 24.0, "fromLine": 0, "toLine": 1, "pmStart": 1, "pmEnd": 2 },
            { "kind": "table", "blockId": 2, "x": 50.0, "y": 90.0, "width": 80.0,
              "height": 48.0, "rowStart": 0, "rowEnd": 2 },
            { "kind": "table", "blockId": 3, "x": 50.0, "y": 150.0, "width": 80.0,
              "height": 48.0, "rowStart": 0, "rowEnd": 2 }
        ] }] }
    });

    let a = build_display_list_json(&input.to_string()).expect("builds");
    let b = build_display_list_json(&input.to_string()).expect("builds");
    assert_eq!(
        a, b,
        "structural revision display list is not deterministic"
    );

    let dl: DisplayList = serde_json::from_str(&a).unwrap();
    let pins: Vec<StructuralPin> = dl.pages[0]
        .primitives
        .iter()
        .filter_map(structural_pin)
        .collect();
    assert_eq!(
        pins,
        vec![
            StructuralPin {
                visual: "rect",
                scope: "pmark",
                kind: "ins",
                revision_id: "10".to_string(),
                row_index: None,
                col_index: None,
                text: None,
                fill: Some("#000000".to_string()),
                x: 48.0,
                y: 50.0,
                w: 0.96,
                h: 24.0,
            },
            StructuralPin {
                visual: "rect",
                scope: "row",
                kind: "ins",
                revision_id: "20".to_string(),
                row_index: Some(0),
                col_index: None,
                text: None,
                fill: Some("#000000".to_string()),
                x: 48.0,
                y: 90.0,
                w: 0.96,
                h: 24.0,
            },
            StructuralPin {
                visual: "rect",
                scope: "cell",
                kind: "del",
                revision_id: "21".to_string(),
                row_index: Some(1),
                col_index: Some(0),
                text: None,
                fill: Some("#000000".to_string()),
                x: 48.0,
                y: 114.0,
                w: 0.96,
                h: 24.0,
            },
            StructuralPin {
                visual: "rect",
                scope: "table",
                kind: "del",
                revision_id: "30".to_string(),
                row_index: None,
                col_index: None,
                text: None,
                fill: Some("#000000".to_string()),
                x: 48.0,
                y: 150.0,
                w: 0.96,
                h: 48.0,
            },
        ]
    );
}

#[test]
fn paragraph_attrs_accept_a_tracked_property_change_array() {
    let attrs: docx_layout::types::ParagraphAttrs =
        serde_json::from_value(serde_json::json!({ "pPrChange": [{ "info": { "id": 1 } }] }))
            .expect("a pPrChange array parses as on main");
    assert_eq!(attrs.p_pr_change, None);
}

#[test]
fn display_list_distinguishes_paragraph_revisions_from_word_change_bars() {
    use serde_json::json;

    let mut input = json!({
        "measured": [{
            "block": { "kind": "paragraph", "id": 1, "pmStart": 1, "pmEnd": 2,
                "attrs": {},
                "runs": [{ "kind": "text", "text": "A", "pmStart": 1, "pmEnd": 2 }] },
            "measure": { "kind": "paragraph", "totalHeight": 24.0, "lines": [
                { "headRun": 0, "headChar": 0, "tailRun": 0, "tailChar": 1,
                  "width": 10.0, "ascent": 12.0, "descent": 4.0, "lineHeight": 24.0 }
            ] }
        }],
        "options": {},
        "layout": { "pages": [{
            "size": { "w": 400.0, "h": 200.0 }, "margins": { "left": 96.0 },
            "fragments": [{ "kind": "paragraph", "blockId": 1, "x": 96.0, "y": 50.0,
                "width": 200.0, "height": 24.0, "fromLine": 0, "toLine": 1,
                "pmStart": 1, "pmEnd": 2 }]
        }] }
    });

    let baseline = build_dl(&input.to_string());
    input["measured"][0]["block"]["attrs"]["pPrChange"] = json!([{ "info": { "id": 1 } }]);
    let with_change = build_dl(&input.to_string());
    assert_eq!(
        with_change.pages[0].primitives,
        baseline.pages[0].primitives
    );

    input["options"]["trackedChangeAppearance"] = json!("word");
    input["measured"][0]["block"]["attrs"]["wordParagraphChangeBar"] = json!(true);
    let word = build_dl(&input.to_string());
    let mut bars = word.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::Rect(bar) => Some(bar),
            _ => None,
        });
    let bar = bars.next().expect("one paragraph change bar");
    assert!(bars.next().is_none());
    assert_eq!(bar.x.as_f64(), Some(48.0));
    assert_eq!(bar.y.as_f64(), Some(50.0));
    assert_eq!(bar.w.as_f64(), Some(0.96));
    assert_eq!(bar.h.as_f64(), Some(24.0));
    assert_eq!(bar.fill, "#000000");
}
