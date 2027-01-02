use docx_layout::measure_blocks::{MeasurementConfig, measure_blocks};
use docx_layout::table_grid::space_cells;
use docx_layout::types::{Input, LayoutBlock, TableBlock};
use serde_json::{Value, json};

fn border(color: &str) -> Value {
    let side = json!({"style": "solid", "width": 1, "color": color});
    json!({"top": side, "right": side, "bottom": side, "left": side})
}

/// Two rows of two cells in columns of 100, under an outline.
fn table() -> TableBlock {
    let row = |row: usize| {
        let cells: Vec<Value> = (0..2)
            .map(|column| {
                json!({
                    "id": format!("c{row}{column}"), "blocks": [], "background": "#eeeeee",
                    "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                    "borders": border("#ff0000"),
                })
            })
            .collect();
        json!({"id": format!("r{row}"), "height": 40, "heightRule": "exact", "cells": cells})
    };
    serde_json::from_value(json!({
        "kind": "table", "id": "table", "layoutMode": "fixed", "columnWidths": [100, 100],
        "borders": border("#0000ff"), "rows": [row(0), row(1)],
    }))
    .unwrap()
}

fn painted(table: TableBlock) -> Vec<Value> {
    let mut blocks = vec![LayoutBlock::Table(table)];
    let measures = measure_blocks(&mut blocks, 220.0, &MeasurementConfig::default()).unwrap();
    let mut pagination: Input = serde_json::from_value(json!({
        "measured": [{"block": blocks[0], "measure": measures[0]}],
        "options": {
            "pageSize": {"w": 320, "h": 300},
            "margins": {"top": 50, "right": 50, "bottom": 50, "left": 50}
        }
    }))
    .unwrap();
    let layout = docx_layout::compute_layout_input(&mut pagination).unwrap();
    let display = serde_json::to_value(
        docx_layout::build_display_list_value_from_resident(&pagination, &layout, "{}").unwrap(),
    )
    .unwrap();
    display["pages"][0]["primitives"]
        .as_array()
        .unwrap()
        .clone()
}

fn numbers(primitive: &Value, keys: [&str; 4]) -> [f64; 4] {
    keys.map(|key| primitive[key].as_f64().unwrap())
}

fn boxes(primitives: &[Value]) -> Vec<[f64; 4]> {
    primitives
        .iter()
        .filter(|primitive| primitive["fill"] == "#eeeeee")
        .map(|rect| numbers(rect, ["x", "y", "w", "h"]))
        .collect()
}

fn lines(primitives: &[Value], color: &str) -> Vec<[f64; 4]> {
    primitives
        .iter()
        .filter(|primitive| primitive["color"] == color)
        .map(|line| numbers(line, ["x1", "y1", "x2", "y2"]))
        .collect()
}

#[test]
fn spaced_cells_are_drawn_apart_inside_the_outline_of_the_table() {
    let mut table = table();
    space_cells(&mut table, &[5.0, 5.0]);
    let primitives = painted(table);
    // The last row holds the closing border of the table too.
    assert_eq!(
        boxes(&primitives),
        [
            [60.0, 60.0, 85.0, 25.0],
            [155.0, 60.0, 85.0, 25.0],
            [60.0, 95.0, 85.0, 26.0],
            [155.0, 95.0, 85.0, 26.0],
        ]
    );
    let own = lines(&primitives, "#ff0000");
    assert_eq!(own.len(), 16);
    assert_eq!(
        own[..4],
        [
            [60.0, 60.0, 145.0, 60.0],
            [145.0, 60.0, 145.0, 85.0],
            [60.0, 85.0, 145.0, 85.0],
            [60.0, 60.0, 60.0, 85.0],
        ]
    );
    let outline = lines(&primitives, "#0000ff");
    assert_eq!(outline.len(), 4);
    assert_eq!(outline[0], [50.0, 50.5, 250.0, 50.5]);
    assert_eq!(outline[3], [250.0, 50.0, 250.0, 131.0]);
}

#[test]
fn a_right_to_left_or_merged_cell_keeps_the_space_of_the_edges_it_reaches() {
    let mut table = table();
    table.bidi = Some(true);
    table.rows[0].cells[0].row_span = Some(2.0);
    table.rows[1].cells.remove(0);
    space_cells(&mut table, &[5.0, 3.0]);
    let sides = |row: usize, cell: usize| {
        let space = table.rows[row].cells[cell].spacing.as_ref().unwrap();
        [space.top, space.right, space.bottom, space.left]
    };
    assert_eq!(sides(0, 0), [10.0, 10.0, 6.0, 5.0]);
    assert_eq!(sides(0, 1), [10.0, 5.0, 5.0, 10.0]);
    assert_eq!(sides(1, 0), [3.0, 3.0, 6.0, 6.0]);
}
