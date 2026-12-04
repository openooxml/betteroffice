#![cfg(feature = "raster")]

use betteroffice_xlsx::{
    Anchor, CalculationOptions, Cell, CellRange, CellRef, CellValue, ChangeRef, CompareView,
    EditRequest, Error, Margin, ProposalEditInput, ProposalRequest, RenderAround, Sheet, SheetId,
    Workbook, WorkbookModel,
};
use ooxml_raster::{GUTTER, OUTLINE, OUTLINE_WIDTH};
use serde_json::json;

const SCALE: f32 = 2.0;

fn at(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn workbook() -> Workbook {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    for row in 0..8u32 {
        for col in 0..6u32 {
            let value = if col == 0 {
                CellValue::Text {
                    value: format!("row {row}"),
                }
            } else {
                CellValue::Number {
                    value: f64::from(row * 10 + col),
                }
            };
            sheet.set_cell(
                CellRef::new(row, col),
                Cell {
                    value,
                    formula: None,
                    style: None,
                },
            );
        }
    }
    model.sheets.push(sheet);
    Workbook::from_model(model).unwrap()
}

fn around(anchor: &str, margin: u32) -> RenderAround {
    RenderAround {
        anchor: Anchor {
            sheet: SheetId(0),
            range: CellRange::parse_a1(anchor).unwrap(),
        },
        margin: Margin {
            rows: margin,
            cols: margin,
        },
        scale: SCALE,
        max_width: None,
        max_height: None,
    }
}

fn batch(workbook: &Workbook, a1: &str, input: &str) -> EditRequest {
    serde_json::from_value(json!({
        "expectVersion": workbook.version(),
        "steps": [{
            "op": "setCellInputs",
            "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": a1 } },
            "inputs": [[input]],
        }],
    }))
    .unwrap()
}

fn decode(bytes: &[u8]) -> (u32, u32, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width, info.height, pixels)
}

fn columns(image: &(u32, u32, Vec<u8>), from: u32, to: u32) -> Vec<u8> {
    let (width, height, pixels) = image;
    let mut out = Vec::new();
    for row in 0..*height as usize {
        let start = (row * *width as usize + from as usize) * 4;
        out.extend_from_slice(&pixels[start..start + (to - from) as usize * 4]);
    }
    out
}

fn rows(image: &(u32, u32, Vec<u8>), from: u32, to: u32) -> Vec<u8> {
    let row = image.0 as usize * 4;
    image.2[from as usize * row..to as usize * row].to_vec()
}

#[test]
fn a_batch_side_by_side_is_the_current_render_and_the_applied_one() {
    let mut workbook = workbook();
    let request = around("C3", 2);
    let edits = batch(&workbook, "C3", "987654");
    let version = workbook.version();
    let saved = workbook.save().unwrap();
    let before = decode(&workbook.render_around(&request).unwrap().png);

    let area = workbook
        .render_change(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::SideBySide,
        )
        .unwrap();
    let joined = decode(&area.png);
    assert_eq!((area.width, area.height), (joined.0, joined.1));
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.save().unwrap(), saved);
    assert!(!workbook.history_state().can_undo);

    assert!(workbook.apply_edits(&edits).unwrap().is_ok());
    let after = decode(&workbook.render_around(&request).unwrap().png);
    assert_ne!(before, after);
    assert_eq!(joined.0, before.0 + GUTTER + after.0);
    assert_eq!(columns(&joined, 0, before.0), columns(&before, 0, before.0));
    assert_eq!(
        columns(&joined, before.0 + GUTTER, joined.0),
        columns(&after, 0, after.0)
    );

    let stacked = workbook
        .render_change(
            ChangeRef::Since(workbook.version()),
            &request,
            CompareView::Stacked,
        )
        .unwrap();
    let stacked = decode(&stacked.png);
    assert_eq!(rows(&stacked, 0, after.1), rows(&after, 0, after.1));
    assert_eq!(
        rows(&stacked, after.1 + GUTTER, stacked.1),
        rows(&after, 0, after.1)
    );
}

#[test]
fn a_proposal_is_rendered_as_accepting_it_would_and_stays_pending() {
    let mut workbook = workbook();
    let request = around("C3", 2);
    let id = workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: at("C3"),
                    input: "=B3*1000".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap()
        .id;
    let version = workbook.version();
    let before = decode(&workbook.render_around(&request).unwrap().png);
    let joined = decode(
        &workbook
            .render_change(
                ChangeRef::Proposal(id.clone()),
                &request,
                CompareView::SideBySide,
            )
            .unwrap()
            .png,
    );
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.proposals().len(), 1);

    workbook
        .accept_proposal(&id, false, CalculationOptions::default())
        .unwrap();
    let after = decode(&workbook.render_around(&request).unwrap().png);
    assert_ne!(before, after);
    assert_eq!(columns(&joined, 0, before.0), columns(&before, 0, before.0));
    assert_eq!(
        columns(&joined, before.0 + GUTTER, joined.0),
        columns(&after, 0, after.0)
    );
}

#[test]
fn a_highlight_outlines_only_the_changed_cell() {
    let mut workbook = workbook();
    let request = around("C3", 3);
    let edits = batch(&workbook, "C3", "987654");
    let area = workbook.render_around(&request).unwrap();
    let cell = area.anchor_bounds[0];
    let (left, top) = (
        f64::from(cell.x - area.bounds.x) * f64::from(SCALE),
        f64::from(cell.y - area.bounds.y) * f64::from(SCALE),
    );
    let (right, bottom) = (
        left + f64::from(cell.width) * f64::from(SCALE),
        top + f64::from(cell.height) * f64::from(SCALE),
    );

    let highlighted = decode(
        &workbook
            .render_change(
                ChangeRef::Batch(edits.clone()),
                &request,
                CompareView::Highlight,
            )
            .unwrap()
            .png,
    );
    assert!(workbook.apply_edits(&edits).unwrap().is_ok());
    let plain = decode(&workbook.render_around(&request).unwrap().png);
    assert_eq!((highlighted.0, highlighted.1), (plain.0, plain.1));

    let width = highlighted.0 as usize;
    let grow = f64::from(OUTLINE_WIDTH) + 1.0;
    let mut outlined = 0;
    for (index, (marked, original)) in highlighted
        .2
        .as_chunks::<4>()
        .0
        .iter()
        .zip(plain.2.as_chunks::<4>().0.iter())
        .enumerate()
    {
        if marked == original {
            continue;
        }
        outlined += 1;
        assert_eq!(*marked, OUTLINE);
        let (x, y) = ((index % width) as f64, (index / width) as f64);
        assert!(
            x >= left - grow && x <= right + grow && y >= top - grow && y <= bottom + grow,
            "an outline pixel at ({x}, {y}) lies away from the changed cell"
        );
    }
    assert!(outlined > 0);
}

#[test]
fn nothing_is_outlined_when_nothing_changed() {
    let workbook = workbook();
    let request = around("B2:C3", 1);
    let plain = decode(&workbook.render_around(&request).unwrap().png);
    let same = workbook
        .render_change(
            ChangeRef::Since(workbook.version()),
            &request,
            CompareView::Highlight,
        )
        .unwrap();
    assert_eq!(decode(&same.png), plain);
}

#[test]
fn what_cannot_be_rendered_is_a_typed_error() {
    let workbook = workbook();
    let request = around("C3", 1);
    let mut stale = batch(&workbook, "C3", "1");
    stale.expect_version = "not-a-version".into();
    assert!(matches!(
        workbook.render_change(ChangeRef::Batch(stale), &request, CompareView::Highlight),
        Err(Error::ChangeRefused(_))
    ));
    assert!(matches!(
        workbook.render_change(
            ChangeRef::Since("older".into()),
            &request,
            CompareView::Highlight
        ),
        Err(Error::UnsupportedChange(_))
    ));
    assert!(matches!(
        workbook.render_change(
            ChangeRef::Proposal("missing".into()),
            &request,
            CompareView::Highlight
        ),
        Err(Error::ProposalNotFound(_))
    ));
}
