#![cfg(feature = "raster")]

use betteroffice_xlsx::{
    Anchor, CalculationOptions, Cell, CellRange, CellRef, CellValue, ChangeRef, CompareOptions,
    CompareView, Compared, EditRequest, Error, Margin, PixelRect, ProposalEditInput,
    ProposalRequest, RenderAround, Sheet, SheetId, Workbook, WorkbookModel,
};
use ooxml_raster::{CAPTION, FRAME, GUTTER, OUTLINE, OUTLINE_WIDTH};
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

const FILL: [u8; 4] = [224, 224, 224, 255];

fn region(image: &(u32, u32, Vec<u8>), at: PixelRect) -> Vec<[u8; 4]> {
    let mut out = Vec::new();
    for y in at.y..at.y + at.height {
        let start = (y * image.0 + at.x) as usize * 4;
        out.extend_from_slice(
            image.2[start..start + at.width as usize * 4]
                .as_chunks::<4>()
                .0,
        );
    }
    out
}

fn pixels(image: &(u32, u32, Vec<u8>)) -> Vec<[u8; 4]> {
    image.2.as_chunks::<4>().0.to_vec()
}

fn check_options(
    composed: &[u8],
    compared: Compared,
    before: &(u32, u32, Vec<u8>),
    after: &(u32, u32, Vec<u8>),
    options: &CompareOptions,
) {
    let image = decode(composed);
    let first = compared.before.unwrap_or(compared.after);
    assert_eq!(first.x > 0, options.borders);
    let edge = first.x;
    assert_eq!(first.y > edge, options.labels);
    let band = first.y - edge;

    let before_at = compared.before.unwrap();
    assert_eq!((before_at.width, before_at.height), (before.0, before.1));
    assert_eq!(region(&image, before_at), pixels(before));

    assert_eq!(
        (compared.after.width, compared.after.height),
        (after.0, after.1)
    );
    let mut outlined = 0;
    for (shown, plain) in region(&image, compared.after).iter().zip(pixels(after)) {
        if *shown != plain {
            assert_eq!(*shown, OUTLINE);
            outlined += 1;
        }
    }
    assert_eq!(outlined > 0, options.changes);

    for half in [before_at, compared.after] {
        let (left, top) = (half.x - edge, half.y - edge - band);
        let (width, height) = (half.width + 2 * edge, half.height + 2 * edge);
        let mut captions = 0;
        for y in top..top + band {
            for x in left..left + width {
                let at = (y * image.0 + x) as usize * 4;
                let pixel: [u8; 4] = image.2[at..at + 4].try_into().unwrap();
                if pixel == CAPTION {
                    captions += 1;
                } else {
                    assert_eq!(pixel, FILL, "band pixel at ({x}, {y})");
                }
            }
        }
        assert_eq!(captions > 0, options.labels);
        if options.borders {
            for y in top + band..top + band + height {
                for x in left..left + width {
                    let inside = x >= half.x
                        && x < half.x + half.width
                        && y >= half.y
                        && y < half.y + half.height;
                    if !inside {
                        let at = (y * image.0 + x) as usize * 4;
                        assert_eq!(image.2[at..at + 4], FRAME, "frame pixel at ({x}, {y})");
                    }
                }
            }
        }
    }
}

fn every_option() -> Vec<CompareOptions> {
    (0..8u8)
        .map(|bits| CompareOptions {
            labels: bits & 1 != 0,
            borders: bits & 2 != 0,
            changes: bits & 4 != 0,
        })
        .collect()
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
        .render_change_with(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::SideBySide,
            &CompareOptions::PLAIN,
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
        .render_change_with(
            ChangeRef::Since(workbook.version()),
            &request,
            CompareView::Stacked,
            &CompareOptions::PLAIN,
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
            .render_change_with(
                ChangeRef::Proposal(id.clone()),
                &request,
                CompareView::SideBySide,
                &CompareOptions::PLAIN,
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
            .render_change_with(
                ChangeRef::Batch(edits.clone()),
                &request,
                CompareView::Highlight,
                &CompareOptions::PLAIN,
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
        .render_change_with(
            ChangeRef::Since(workbook.version()),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN,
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
        workbook.render_change_with(
            ChangeRef::Batch(stale),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::ChangeRefused(_))
    ));
    assert!(matches!(
        workbook.render_change_with(
            ChangeRef::Since("older".into()),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::UnsupportedChange(_))
    ));
    assert!(matches!(
        workbook.render_change_with(
            ChangeRef::Proposal("missing".into()),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN
        ),
        Err(Error::ProposalNotFound(_))
    ));
}

#[test]
fn every_option_toggles_on_its_own_in_both_views() {
    let mut workbook = workbook();
    let request = around("C3", 2);
    let edits = batch(&workbook, "C3", "987654");
    let before = decode(&workbook.render_around(&request).unwrap().png);
    let mut composed = Vec::new();
    for view in [CompareView::SideBySide, CompareView::Stacked] {
        for options in every_option() {
            let area = workbook
                .render_change_with(ChangeRef::Batch(edits.clone()), &request, view, &options)
                .unwrap();
            assert_eq!((area.width, area.height), {
                let image = decode(&area.png);
                (image.0, image.1)
            });
            composed.push((area.png, area.compared.unwrap(), options));
        }
    }
    assert!(workbook.apply_edits(&edits).unwrap().is_ok());
    let after = decode(&workbook.render_around(&request).unwrap().png);
    assert_ne!(before, after);
    for (png, compared, options) in composed {
        check_options(&png, compared, &before, &after, &options);
    }
}

#[test]
fn the_default_views_caption_frame_and_outline_each_half() {
    let mut workbook = workbook();
    let request = around("C3", 2);
    let edits = batch(&workbook, "C3", "987654");
    let before = decode(&workbook.render_around(&request).unwrap().png);
    let area = workbook
        .render_change(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::SideBySide,
        )
        .unwrap();
    let explicit = workbook
        .render_change_with(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::SideBySide,
            &CompareOptions::default(),
        )
        .unwrap();
    assert_eq!(area.png, explicit.png);
    let highlight = workbook
        .render_change(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::Highlight,
        )
        .unwrap();
    let marked = highlight.compared.unwrap();
    assert_eq!(marked.before, None);
    assert!(workbook.apply_edits(&edits).unwrap().is_ok());
    let after = decode(&workbook.render_around(&request).unwrap().png);
    check_options(
        &area.png,
        area.compared.unwrap(),
        &before,
        &after,
        &CompareOptions::default(),
    );

    let image = decode(&highlight.png);
    assert_eq!((highlight.width, highlight.height), (image.0, image.1));
    assert!(marked.after.y > marked.after.x && marked.after.x > 0);
    let outlined = region(&image, marked.after)
        .iter()
        .zip(pixels(&after))
        .filter(|(shown, plain)| *shown != plain)
        .inspect(|(shown, _)| assert_eq!(**shown, OUTLINE))
        .count();
    assert!(outlined > 0);
    let band = &image.2[..marked.after.y as usize * image.0 as usize * 4];
    assert!(band.as_chunks::<4>().0.contains(&CAPTION));
}

#[test]
fn a_seeded_proposal_renders_with_the_seed_it_was_proposed_under() {
    let mut workbook = workbook();
    workbook.set_rand_seed(Some(7));
    let request = around("C3", 2);
    let id = workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: at("C3"),
                    input: "=RAND()".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap()
        .id;
    let joined = decode(
        &workbook
            .render_change_with(
                ChangeRef::Proposal(id.clone()),
                &request,
                CompareView::SideBySide,
                &CompareOptions::PLAIN,
            )
            .unwrap()
            .png,
    );
    let before = decode(&workbook.render_around(&request).unwrap().png);
    workbook
        .accept_proposal(&id, false, CalculationOptions::default())
        .unwrap();
    let after = decode(&workbook.render_around(&request).unwrap().png);
    assert_eq!(
        columns(&joined, before.0 + GUTTER, joined.0),
        columns(&after, 0, after.0)
    );
}

#[test]
fn a_highlight_across_hidden_rows_outlines_the_changed_cell() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    let last = 20_000;
    sheet.row_heights.extend((3..last).map(|row| (row, 0.0)));
    for row in [0, 1, 2, last] {
        for col in 0..6u32 {
            sheet.set_cell(
                CellRef::new(row, col),
                Cell {
                    value: CellValue::Number {
                        value: f64::from(col),
                    },
                    formula: None,
                    style: None,
                },
            );
        }
    }
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let request = RenderAround {
        anchor: Anchor {
            sheet: SheetId(0),
            range: CellRange::new(CellRef::new(0, 0), CellRef::new(last, 5)),
        },
        ..around("A1", 0)
    };
    let edits = batch(&workbook, "C3", "987654");
    let area = workbook
        .render_change_with(
            ChangeRef::Batch(edits.clone()),
            &request,
            CompareView::Highlight,
            &CompareOptions::PLAIN,
        )
        .unwrap();
    assert_eq!(area.range.end.row, last);
    let highlighted = decode(&area.png);
    workbook.apply_edits(&edits).unwrap().unwrap();
    let plain = decode(&workbook.render_around(&request).unwrap().png);
    let outlined = highlighted
        .2
        .as_chunks::<4>()
        .0
        .iter()
        .zip(plain.2.as_chunks::<4>().0)
        .filter(|(marked, original)| marked != original)
        .inspect(|(marked, _)| assert_eq!(**marked, OUTLINE))
        .count();
    assert!(outlined > 0);
}
