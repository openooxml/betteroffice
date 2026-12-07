#![cfg(feature = "raster")]

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell as Counter;

use betteroffice_xlsx::{
    Anchor, Cell, CellRange, CellRef, CellValue, Error, FreezePane, Margin, RenderAround,
    RenderOptions, RenderedArea, Sheet, SheetId, Workbook, WorkbookModel,
};
use xlsx_render::geometry::{geometry_prefix_counters, reset_geometry_counters};

const SHOWCASE: &[u8] = include_bytes!("../../../apps/demo/public/showcase.xlsx");

thread_local! {
    static ALLOCATED_BYTES: Counter<usize> = const { Counter::new(0) };
}

struct CountAllocatedBytes;

unsafe impl GlobalAlloc for CountAllocatedBytes {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        let _ = ALLOCATED_BYTES.try_with(|bytes| bytes.set(bytes.get() + layout.size()));
        unsafe { System.alloc(layout) }
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        unsafe { System.dealloc(ptr, layout) };
    }
}

#[global_allocator]
static ALLOCATOR: CountAllocatedBytes = CountAllocatedBytes;

fn at(row: u32, col: u32) -> CellRef {
    CellRef {
        row,
        col,
        abs_row: false,
        abs_col: false,
    }
}

fn request(range: CellRange, margin: Margin) -> RenderAround {
    RenderAround {
        anchor: Anchor {
            sheet: SheetId(0),
            range,
        },
        margin,
        scale: 1.5,
        max_width: None,
        max_height: None,
    }
}

fn workbook_with_sheet(sheet: Sheet) -> Workbook {
    Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    })
    .unwrap()
}

fn assert_contains_anchor(area: &RenderedArea, range: CellRange) {
    assert!(area.range.contains(range.start) && area.range.contains(range.end));
    let anchor = area.anchor_bounds[0];
    assert!(area.bounds.x <= anchor.x && area.bounds.y <= anchor.y);
    assert!(area.bounds.x + area.bounds.width >= anchor.x + anchor.width);
    assert!(area.bounds.y + area.bounds.height >= anchor.y + anchor.height);
}

#[test]
fn a_range_with_margin_is_the_render_of_the_widened_range() {
    let workbook = Workbook::open_for_read(SHOWCASE).unwrap();
    let range = CellRange {
        start: at(4, 2),
        end: at(6, 3),
    };
    let area = workbook
        .render_around(&request(range, Margin { rows: 2, cols: 1 }))
        .unwrap();
    let widened = CellRange {
        start: at(2, 1),
        end: at(8, 4),
    };
    assert_eq!(area.range, widened);
    assert_eq!(area.page, Some(0));
    let expected = workbook
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                range: Some(widened),
                scale: 1.5,
                max_width: None,
                max_height: None,
                ..Default::default()
            },
        )
        .unwrap();
    assert_eq!(area.png, expected.bytes);
    assert_eq!((area.width, area.height), (expected.width, expected.height));
    let anchor = area.anchor_bounds[0];
    assert!(anchor.x >= area.bounds.x && anchor.y >= area.bounds.y);
    assert!(anchor.x + anchor.width <= area.bounds.x + area.bounds.width + 0.01);
    assert!(anchor.y + anchor.height <= area.bounds.y + area.bounds.height + 0.01);
}

#[test]
fn the_margin_stops_at_the_sheet_edge() {
    let workbook = Workbook::open_for_read(SHOWCASE).unwrap();
    let range = CellRange {
        start: at(0, 0),
        end: at(1, 1),
    };
    let area = workbook
        .render_around(&request(range, Margin { rows: 3, cols: 3 }))
        .unwrap();
    assert_eq!(area.range.start, at(0, 0));
    assert_eq!(area.range.end, at(4, 4));
    assert_eq!(area.bounds.x, 0.0);
    assert_eq!(area.bounds.y, 0.0);
    let backwards = CellRange {
        start: at(3, 3),
        end: at(1, 1),
    };
    assert!(
        workbook
            .render_around(&request(backwards, Margin::default()))
            .is_err()
    );
}

#[test]
fn a_capped_render_reports_what_it_drew() {
    let mut sheet = Sheet::new("Data");
    sheet.col_widths.extend([(0, 5.0), (1, 5.0)]);
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange {
        start: at(0, 0),
        end: at(2, 1),
    };
    let mut request = request(range, Margin { rows: 3, cols: 8 });
    request.max_width = Some(150);
    let area = workbook.render_around(&request).unwrap();
    assert!(area.width <= 150);
    assert!(f64::from(area.bounds.width) * f64::from(request.scale) <= 150.0 + 1.0);
    assert!(area.range.end.col < 1 + 8);
    assert_contains_anchor(&area, range);
    let expected = workbook
        .render_sheet(
            SheetId(0),
            &RenderOptions {
                range: Some(CellRange {
                    start: at(0, 0),
                    end: at(5, 9),
                }),
                scale: request.scale,
                max_width: Some(150),
                max_height: None,
                ..Default::default()
            },
        )
        .unwrap();
    assert_eq!(area.png, expected.bytes);
}

#[test]
fn a_width_cap_scales_down_a_cell_wider_than_the_crop() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("D4").unwrap();
    let mut request = request(range, Margin { rows: 0, cols: 3 });
    request.scale = 1.0;
    request.max_width = Some(20);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!(area.width, 20);
    assert_contains_anchor(&area, range);
}

#[test]
fn a_width_cap_keeps_partial_leading_margin_at_the_last_column() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("XFD1").unwrap();
    let mut request = request(range, Margin { rows: 0, cols: 1 });
    request.scale = 1.0;
    request.max_width = Some(80);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!(area.width, 80);
    assert_eq!(area.bounds.width, 80.0);
    assert_eq!(area.anchor_bounds[0].x - area.bounds.x, 16.0);
    assert_eq!(area.range, CellRange::parse_a1("XFC1:XFD1").unwrap());
    assert_contains_anchor(&area, range);
    let expected = workbook
        .render_png(
            betteroffice_xlsx::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: area.bounds,
            },
            &RenderOptions::default(),
        )
        .unwrap();
    assert_eq!(area.png, expected.bytes);
}

#[test]
fn width_and_height_caps_trim_margin_around_a_range() {
    let mut sheet = Sheet::new("Data");
    sheet.col_widths.extend([(9, 4.0), (10, 4.0)]);
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("J10:K11").unwrap();
    let mut request = request(range, Margin { rows: 5, cols: 5 });
    request.scale = 1.0;
    request.max_width = Some(100);
    request.max_height = Some(60);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!((area.width, area.height), (100, 60));
    assert_eq!((area.bounds.width, area.bounds.height), (100.0, 60.0));
    assert_contains_anchor(&area, range);
}

#[test]
fn a_height_cap_scales_down_an_anchor_taller_than_the_crop() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("C8:C9").unwrap();
    let mut request = request(range, Margin { rows: 4, cols: 0 });
    request.scale = 1.0;
    request.max_height = Some(15);
    let area = workbook.render_around(&request).unwrap();
    assert_eq!(area.height, 15);
    assert_contains_anchor(&area, range);
}

#[test]
fn frozen_panes_paint_the_requested_cells_in_sheet_coordinates() {
    let mut sheet = Sheet::new("Data");
    sheet.format.default_row_height_pt = Some(15.0);
    sheet.format.custom_height = true;
    for (at, value) in [(at(0, 0), 11.0), (at(1, 1), 22.0)] {
        sheet.set_cell(
            at,
            Cell {
                value: CellValue::Number { value },
                ..Default::default()
            },
        );
    }
    let expected_workbook = workbook_with_sheet(sheet.clone());
    sheet.freeze_pane = Some(FreezePane::new(1, 1, at(1, 1)));
    let workbook = workbook_with_sheet(sheet);
    for a1 in ["B2", "A2:B2", "A1:B2"] {
        let range = CellRange::parse_a1(a1).unwrap();
        let request = request(range, Margin::default());
        let options = RenderOptions {
            range: Some(range),
            scale: request.scale,
            ..Default::default()
        };
        let pinned = workbook.render_sheet(SheetId(0), &options).unwrap();
        let area = workbook.render_around(&request).unwrap();
        let expected = expected_workbook
            .render_sheet(SheetId(0), &options)
            .unwrap();
        assert_eq!(area.png, expected.bytes, "{a1}");
        assert_eq!(workbook.render_sheet(SheetId(0), &options).unwrap(), pinned);
        assert_contains_anchor(&area, range);
    }
}

#[test]
fn a_frozen_pane_crop_does_not_copy_offscreen_cell_values() {
    let mut sheet = Sheet::new("Data");
    sheet.format.default_row_height_pt = Some(15.0);
    sheet.format.custom_height = true;
    sheet.format.zero_height = true;
    sheet.row_heights.insert(2, 15.0);
    sheet.set_cell(
        at(1, 10),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Default::default()
        },
    );
    for row in 100..356 {
        sheet.set_cell(
            at(row, 1),
            Cell {
                value: CellValue::Text {
                    value: "x".repeat(16_384),
                },
                ..Default::default()
            },
        );
    }
    let range = CellRange::parse_a1("B2").unwrap();
    let request = request(range, Margin::default());
    let expected = workbook_with_sheet(sheet.clone())
        .render_around(&request)
        .unwrap();
    sheet.freeze_pane = Some(FreezePane::new(1, 1, at(1, 1)));
    let workbook = workbook_with_sheet(sheet);
    workbook.render_around(&request).unwrap();

    ALLOCATED_BYTES.set(0);
    let area = workbook.render_around(&request).unwrap();
    let allocated = ALLOCATED_BYTES.get();
    assert_eq!(area.png, expected.png);
    assert!(allocated < 1_048_576, "{allocated} bytes allocated");
}

#[test]
fn large_hidden_row_spans_do_not_require_per_row_crop_offsets() {
    let mut sheet = Sheet::new("Data");
    sheet.format.zero_height = true;
    for row in 1_000_000..1_000_005 {
        sheet.row_heights.insert(row, 15.0);
    }
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("A1:A1000005").unwrap();
    reset_geometry_counters();
    let area = workbook
        .render_around(&request(range, Margin::default()))
        .unwrap();
    assert_eq!(area.height, 150);
    assert_contains_anchor(&area, range);
    let (_, queries) = geometry_prefix_counters();
    assert!(queries < 1_000, "{queries} offset queries");
}

#[test]
fn hidden_rows_and_columns_remain_part_of_the_anchor_range() {
    let mut sheet = Sheet::new("Data");
    sheet.row_heights.insert(1, 0.0);
    sheet.col_widths.insert(1, 0.0);
    let workbook = workbook_with_sheet(sheet);
    let range = CellRange::parse_a1("A1:B2").unwrap();
    let area = workbook
        .render_around(&request(range, Margin::default()))
        .unwrap();
    assert_eq!(area.range, range);
    assert_contains_anchor(&area, range);
}

#[test]
fn invalid_scales_caps_and_sheet_ids_return_errors() {
    let workbook = workbook_with_sheet(Sheet::new("Data"));
    let range = CellRange::parse_a1("A1").unwrap();
    let mut request = request(range, Margin::default());
    for scale in [0.0, -1.0, f32::NAN, f32::INFINITY, f32::NEG_INFINITY] {
        request.scale = scale;
        assert!(matches!(
            workbook.render_around(&request),
            Err(Error::InvalidScale(_))
        ));
    }
    request.scale = 1.0;
    request.max_width = Some(0);
    assert!(workbook.render_around(&request).is_err());
    request.max_width = None;
    request.max_height = Some(0);
    assert!(workbook.render_around(&request).is_err());
    request.max_height = None;
    request.anchor.sheet = SheetId(1);
    assert!(matches!(
        workbook.render_around(&request),
        Err(Error::SheetOutOfRange(SheetId(1)))
    ));
}
