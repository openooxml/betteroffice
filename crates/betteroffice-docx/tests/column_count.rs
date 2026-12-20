mod common;

use betteroffice_docx::{Document, LayoutInput, LayoutResult};
use docx_layout::types::{ColumnLayout, MAX_COLUMNS};
use serde_json::{Value, json};

fn columns(count: f64) -> ColumnLayout {
    ColumnLayout {
        count,
        gap: 36.0,
        equal_width: Some(false),
        separator: None,
        columns: None,
    }
}

fn separated(count: f64) -> ColumnLayout {
    ColumnLayout {
        equal_width: None,
        separator: Some(true),
        ..columns(count)
    }
}

fn input(columns: Option<ColumnLayout>) -> LayoutInput {
    let mut value: Value = serde_json::from_str(include_str!(
        "../../docx-layout/tests/fixtures/single-page-multi-paragraph.input.json"
    ))
    .unwrap();
    for block in value["measured"].as_array_mut().unwrap() {
        if let Some(runs) = block["block"]["runs"].as_array_mut() {
            for run in runs {
                run["fontFamily"] = json!("Calibri");
            }
        }
    }
    let mut input: LayoutInput = serde_json::from_value(value).unwrap();
    input.options.columns = columns;
    input
}

fn assert_bounded_count(columns: &ColumnLayout) {
    let count = columns.count;
    assert!(count.is_finite(), "{count}");
    assert!((1.0..=MAX_COLUMNS as f64).contains(&count), "{count}");
}

fn checked_layout(columns: ColumnLayout) -> LayoutResult {
    let document = Document::open(&common::sample_docx()).unwrap();
    let result = document.layout(input(Some(columns))).unwrap();
    assert!(!result.layout.pages.is_empty());
    assert_bounded_count(result.layout.columns.as_ref().unwrap());
    for page in &result.layout.pages {
        if let Some(columns) = &page.columns {
            assert_bounded_count(columns);
        }
    }
    assert_eq!(result.display_list.pages.len(), result.layout.pages.len());
    for page in &result.display_list.pages {
        assert!(page.column_bounds.len() <= MAX_COLUMNS);
    }
    result
}

fn pages(columns: ColumnLayout) -> usize {
    checked_layout(columns).layout.pages.len()
}

#[test]
fn column_count_is_clamped_to_the_laid_out_range() {
    for (count, expected) in [
        (2.0, 2),
        (0.0, 1),
        (-3.0, 1),
        (f64::NAN, 1),
        (45.0, MAX_COLUMNS),
        (1e9, MAX_COLUMNS),
        (f64::INFINITY, MAX_COLUMNS),
    ] {
        assert_eq!(columns(count).column_count(), expected, "{count}");
    }
}

#[test]
fn layout_returns_for_a_huge_unequal_column_count() {
    assert_eq!(pages(columns(1e9)), pages(columns(45.0)));
}

#[test]
fn layout_keeps_two_unequal_columns() {
    let result = checked_layout(columns(2.0));
    assert_eq!(result.layout.pages.len(), 1);
    assert_eq!(result.layout.columns.unwrap().count, 2.0);
}

#[test]
fn layout_returns_for_a_zero_column_count() {
    checked_layout(columns(0.0));
}

#[test]
fn layout_returns_for_a_negative_column_count() {
    checked_layout(columns(-3.0));
}

#[test]
fn layout_returns_for_a_nan_column_count() {
    checked_layout(columns(f64::NAN));
}

#[test]
fn layout_returns_for_an_infinite_column_count() {
    assert_eq!(pages(columns(f64::INFINITY)), pages(columns(45.0)));
}

#[test]
fn layout_returns_for_a_huge_separated_column_count() {
    assert_eq!(pages(separated(1e9)), pages(separated(45.0)));
}

#[test]
fn clamping_leaves_valid_column_counts_unchanged() {
    for count in 1..=MAX_COLUMNS {
        for layout in [columns(count as f64), separated(count as f64)] {
            let mut input = input(Some(layout));
            let before = serde_json::to_string(&input).unwrap();
            input.clamp_column_counts();
            assert_eq!(serde_json::to_string(&input).unwrap(), before, "{count}");
        }
    }
}
