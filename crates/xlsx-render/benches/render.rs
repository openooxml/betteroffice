//! Cost of one `build_display_list` call: laying out and painting the visible
//! grid of a worksheet for a scrolled viewport, the frame path the editor
//! walks on every scroll and edit.

use std::hint::black_box;

use criterion::{Criterion, criterion_group, criterion_main};
use xlsx_model::{Cell, CellRef, CellValue, Sheet, SheetId, Workbook};
use xlsx_render::{Viewport, build_display_list};

const ROWS: u32 = 400;
const COLS: u32 = 26;

fn workbook() -> Workbook {
    let mut wb = Workbook::default();
    wb.sheets.push(Sheet::new("Sheet1"));
    let sheet = wb.sheet_mut(SheetId(0)).expect("sheet 0 exists");
    for row in 0..ROWS {
        for col in 0..COLS {
            let value = if col % 4 == 3 {
                CellValue::Text {
                    value: format!("row {row} col {col}"),
                }
            } else {
                CellValue::Number {
                    value: f64::from(row * COLS + col) * 1.25,
                }
            };
            sheet.set_cell(
                CellRef::new(row, col),
                Cell {
                    value,
                    ..Cell::default()
                },
            );
        }
    }
    wb
}

fn render(c: &mut Criterion) {
    let wb = workbook();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 1280.0,
        height: 720.0,
    };
    c.bench_function("xlsx-render/build_display_list 400x26", |b| {
        b.iter(|| {
            build_display_list(black_box(&wb), SheetId(0), black_box(&viewport)).expect("renders")
        });
    });
}

criterion_group!(benches, render);
criterion_main!(benches);
