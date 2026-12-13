//! A table that declares a small grid but hostile spans must not cost more than
//! the grid it declares.
//!
//! `w:gridSpan` is attacker-controlled and unrelated to `w:tblGrid`. The layout
//! used to honour a span up to 16,384 anywhere a column index mattered: summing
//! a row's x positions over the span, and recording occupancy for every column
//! the span covers in *every future row*. A 1.3 KB document with 800 cells
//! claiming `gridSpan=16384` took 19.5 s; a 2,000-row vertical merge with the
//! same span allocated 32M occupancy entries (524 MB) and took 18.1 s.
//!
//! These cases stay at the resolution the fix lives at — the grid resolver —
//! rather than driving the whole document pipeline, so they are fast enough for
//! CI and precise enough to name the regression.

use std::time::{Duration, Instant};

use docx_layout::table_grid::resolve_cell_grid;
use docx_layout::types::TableBlock;
use serde_json::{Value, json};

/// A table whose grid declares `columns` columns, with `rows` rows each holding
/// one cell that claims `span` columns (and optionally spans `row_span` rows).
fn hostile_table(columns: usize, rows: usize, span: f64, row_span: Option<f64>) -> TableBlock {
    let grid: Vec<f64> = vec![100.0; columns];
    let mut table_rows = Vec::with_capacity(rows);
    for index in 0..rows {
        // Every cell spans the same huge width; a vertical merge additionally
        // covers all the rows below it.
        let cell = json!({
            "id": index * 2 + 2,
            "blocks": [],
            "colSpan": span,
            "rowSpan": row_span.unwrap_or(1.0),
        });
        table_rows.push(json!({ "id": index * 2 + 1, "cells": [cell] }));
    }
    let value = json!({
        "id": 1,
        "rows": table_rows,
        "gridWidths": grid,
        "columnWidths": grid,
    });
    serde_json::from_value::<TableBlock>(value).expect("hostile table deserialises")
}

fn grid_within(table: &TableBlock, budget: Duration) {
    let started = Instant::now();
    let cells = resolve_cell_grid(table);
    let elapsed = started.elapsed();

    assert_eq!(
        cells.len(),
        table.rows.len(),
        "every row's single cell should resolve to exactly one grid cell"
    );
    assert!(
        elapsed < budget,
        "resolving {} rows of gridSpan {} took {elapsed:?}; occupancy is being \
         recorded for columns the grid does not declare",
        table.rows.len(),
        16_384
    );
}

#[test]
fn a_wide_grid_span_costs_no_more_than_the_declared_grid() {
    grid_within(
        &hostile_table(3, 800, 16_384.0, None),
        Duration::from_millis(500),
    );
}

#[test]
fn a_wide_span_carrying_a_tall_merge_costs_no_more_than_the_declared_grid() {
    grid_within(
        &hostile_table(3, 2_000, 16_384.0, Some(2_000.0)),
        Duration::from_millis(500),
    );
}

#[test]
fn a_table_without_a_declared_grid_still_resolves() {
    // No grid at all: the resolver falls back to MAX_TABLE_COLUMNS, which must
    // stay bounded too.
    let mut table = hostile_table(3, 200, 16_384.0, None);
    table.grid_widths = None;
    table.column_widths = None;
    let started = Instant::now();
    let cells = resolve_cell_grid(&table);
    assert_eq!(cells.len(), 200);
    assert!(
        started.elapsed() < Duration::from_millis(500),
        "a grid-less table resolved slowly: {:?}",
        started.elapsed()
    );
}
