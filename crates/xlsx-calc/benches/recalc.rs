//! Incremental recalculation cost of a running total: editing A1 re-evaluates
//! I and J on every row below it, the worst case a keystroke can produce in a
//! chain of formulas.

use std::hint::black_box;

use criterion::{Criterion, criterion_group, criterion_main};
use xlsx_calc::graph::DepGraph;
use xlsx_calc::recalc_after;
use xlsx_model::{Cell, CellRef, CellValue, Sheet, SheetId, Workbook};

const ROWS: u32 = 10_000;

fn running_total(rows: u32) -> Workbook {
    let mut wb = Workbook::default();
    wb.sheets.push(Sheet::new("Sheet1"));
    let sheet = wb.sheet_mut(SheetId(0)).expect("sheet 0 exists");
    let mut running = 0.0;
    for row in 0..rows {
        let n = row + 1;
        for col in 0..8 {
            sheet.set_cell(
                CellRef::new(row, col),
                Cell {
                    value: CellValue::Number { value: 1.0 },
                    ..Cell::default()
                },
            );
        }
        running += 8.0;
        let sum = format!("SUM(A{n}:H{n})");
        let total = if n == 1 {
            "I1".to_string()
        } else {
            format!("J{}+I{n}", n - 1)
        };
        for (col, formula, value) in [(8, sum, 8.0), (9, total, running)] {
            sheet.set_cell(
                CellRef::new(row, col),
                Cell {
                    value: CellValue::Number { value },
                    formula: Some(formula),
                    style: None,
                },
            );
        }
    }
    wb
}

fn recalc(c: &mut Criterion) {
    let mut wb = running_total(ROWS);
    let mut graph = DepGraph::build(&wb);
    let seed = CellRef::new(0, 0);
    let mut next = 1.0_f64;
    c.bench_function("xlsx-calc/recalc_after 10k-row running total", |b| {
        b.iter(|| {
            next += 1.0;
            wb.sheet_mut(SheetId(0)).expect("sheet 0 exists").set_cell(
                seed,
                Cell {
                    value: CellValue::Number { value: next },
                    ..Cell::default()
                },
            );
            let result = recalc_after(
                black_box(&mut wb),
                black_box(&mut graph),
                &[(SheetId(0), seed)],
                None,
            );
            black_box(result.changed.len())
        });
    });
}

criterion_group!(benches, recalc);
criterion_main!(benches);
