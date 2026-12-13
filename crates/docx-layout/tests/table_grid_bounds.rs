//! Tables whose cells claim more columns than `w:tblGrid` declares: they keep
//! their geometry, and the claim alone does not make them expensive.

use std::time::{Duration, Instant};

use docx_layout::measure_blocks::{MeasurementConfig, measure_blocks};
use docx_layout::types::{Input, LayoutBlock};
use serde_json::{Value, json};

fn cell(id: &str, col_span: usize, row_span: usize, border: Option<&str>) -> Value {
    let mut cell = json!({
        "id": id, "blocks": [], "colSpan": col_span, "rowSpan": row_span,
        "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
    });
    if let Some(side) = border {
        cell["borders"] = json!({ side: {"style": "single", "width": 1, "color": "#ff0000"} });
    }
    cell
}

fn render(grid: &[f64], rows: Vec<Vec<Value>>) -> (Value, Value) {
    render_directed(grid, rows, false)
}

fn render_directed(grid: &[f64], rows: Vec<Vec<Value>>, bidi: bool) -> (Value, Value) {
    let rows: Vec<Value> = rows
        .into_iter()
        .enumerate()
        .map(|(row, cells)| {
            json!({"id": format!("row-{row}"), "height": 24, "heightRule": "exact", "cells": cells})
        })
        .collect();
    let table = json!({
        "kind": "table", "id": "table", "bidi": bidi, "layoutMode": "fixed", "columnWidths": grid,
        "preferredWidth": {"value": 4500, "type": "dxa"}, "rows": rows,
    });
    let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([table])).unwrap();
    let measures = measure_blocks(&mut blocks, 300.0, &MeasurementConfig::default()).unwrap();
    let measure = serde_json::to_value(&measures[0]).unwrap();
    let mut pagination: Input = serde_json::from_value(json!({
        "measured": [{"block": blocks[0], "measure": measure}],
        "options": {
            "pageSize": {"w": 400, "h": 500},
            "margins": {"top": 50, "right": 50, "bottom": 50, "left": 50}
        }
    }))
    .unwrap();
    let layout = docx_layout::compute_layout_input(&mut pagination).unwrap();
    let display = serde_json::to_value(
        docx_layout::build_display_list_value_from_resident(&pagination, &layout, "{}").unwrap(),
    )
    .unwrap();
    (measure, display)
}

#[test]
fn a_merge_wider_than_the_grid_still_pushes_the_next_rows_cell_past_it() {
    let (measure, _) = render(
        &[100.0],
        vec![
            vec![cell("merged", 2, 2, None)],
            vec![cell("beside", 1, 1, None)],
        ],
    );
    assert_eq!(measure["columnWidths"], json!([100.0, 100.0, 100.0]));
}

#[test]
fn a_cell_past_the_grid_still_shares_its_border() {
    let (_, display) = render(
        &[100.0, 100.0, 100.0],
        vec![vec![
            cell("wide", 16_384, 1, None),
            cell("past", 1, 1, Some("left")),
        ]],
    );
    let borders: Vec<&Value> = display["pages"][0]["primitives"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|primitive| {
            primitive["role"] == "table-border" && primitive["cell"]["col"] == json!(0)
        })
        .collect();
    assert_eq!(borders.len(), 1, "{borders:?}");
    assert_eq!(borders[0]["x1"], borders[0]["x2"]);
}

#[test]
fn a_wide_cells_bottom_edge_follows_the_cells_below_it() {
    for (bidi, expected) in [
        (false, [(50.0, 125.0), (200.0, 350.0)]),
        (true, [(50.0, 200.0), (275.0, 350.0)]),
    ] {
        let (_, display) = render_directed(
            &[75.0; 4],
            vec![
                vec![cell("wide", 4, 1, None)],
                vec![
                    cell("bordered", 1, 1, Some("top")),
                    cell("plain", 1, 1, None),
                    cell("pair", 2, 1, Some("top")),
                ],
            ],
            bidi,
        );
        let mut edges: Vec<(f64, f64)> = display["pages"][0]["primitives"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|edge| {
                edge["role"] == "table-border"
                    && edge["cell"]["row"] == json!(0)
                    && edge["y1"] == edge["y2"]
            })
            .map(|edge| {
                let (x1, x2) = (edge["x1"].as_f64().unwrap(), edge["x2"].as_f64().unwrap());
                (x1.min(x2), x1.max(x2))
            })
            .collect();
        edges.sort_by(|left, right| left.0.total_cmp(&right.0));
        assert_eq!(edges.len(), expected.len(), "{edges:?}");
        for (edge, wanted) in edges.iter().zip(expected) {
            assert!((edge.0 - wanted.0).abs() <= 1.0, "{edges:?}");
            assert!((edge.1 - wanted.1).abs() <= 1.0, "{edges:?}");
        }
    }
}

#[test]
fn spans_past_the_grid_cost_no_more_than_their_cells() {
    let wide_rows = (0..200)
        .map(|row| vec![cell(&format!("cell-{row}"), 16_384, 1, None)])
        .collect();
    let mut tall_merge = vec![vec![
        cell("merged", 16_384, 2_000, None),
        cell("first", 1, 1, None),
    ]];
    tall_merge.extend((1..2_000).map(|row| vec![cell(&format!("cell-{row}"), 1, 1, None)]));
    let wide_row = (0..800)
        .map(|index| cell(&format!("cell-{index}"), 16_384, 1, None))
        .collect();
    for (name, rows) in [
        ("wide rows", wide_rows),
        ("wide cells in one row", vec![wide_row]),
        ("tall merge", tall_merge),
    ] {
        let started = Instant::now();
        render(&[100.0, 100.0, 100.0], rows);
        let elapsed = started.elapsed();
        assert!(elapsed < Duration::from_secs(20), "{name} took {elapsed:?}");
    }
}
