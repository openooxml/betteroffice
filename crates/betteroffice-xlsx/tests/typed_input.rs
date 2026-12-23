use std::sync::{Arc, Mutex};

use betteroffice_xlsx::{
    CalculationOptions, Cell, CellInput, CellRange, CellRef, CellValue, DateSystem, EditRequest,
    FormatConventions, ProposalEditInput, ProposalRequest, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::json;
use xlsx_model::{ColStyle, FormatCode, NumberFormat, Xf};

fn at() -> CellRef {
    CellRef::new(0, 0)
}

fn numeric_model(format: FormatCode<'_>, value: f64, date_system: DateSystem) -> WorkbookModel {
    let mut model = WorkbookModel {
        date_system,
        ..Default::default()
    };
    let id = match format {
        FormatCode::Builtin(id) => id,
        FormatCode::Custom(code) => {
            model.styles.num_fmts.push((164, code.into()));
            164
        }
    };
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(id),
        ..Default::default()
    });
    let mut sheet = Sheet::new("Sheet1");
    sheet.set_cell(
        at(),
        Cell {
            value: CellValue::Number { value },
            style: Some(0),
            ..Default::default()
        },
    );
    model.sheets.push(sheet);
    model
}

fn fixture(format: u16, date_system: DateSystem) -> Vec<u8> {
    let model = numeric_model(FormatCode::Builtin(format), 45292.0, date_system);
    let parts = xlsx_parse::serialize_workbook(&model).unwrap();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn assert_cell(workbook: &Workbook, value: f64, format: u16) {
    let sheet = &workbook.model().sheets[0];
    assert_eq!(sheet.cell(at()).unwrap().value, CellValue::Number { value });
    assert_eq!(
        workbook
            .model()
            .styles
            .cell_format(sheet.effective_style(at()))
            .number_format,
        NumberFormat::Builtin { id: format }
    );
}

fn assert_saved(workbook: &Workbook, value: f64, format: u16) {
    let bytes = workbook.save().unwrap();
    let reopened = Workbook::open(&bytes).unwrap();
    assert_cell(&reopened, value, format);
    let parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let xml = std::str::from_utf8(
        &parts
            .iter()
            .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
            .unwrap()
            .1,
    )
    .unwrap();
    let start = xml.find("<c ").unwrap();
    let cell = &xml[start..start + xml[start..].find("</c>").unwrap() + 4];
    assert!(cell.contains(&format!("<v>{value}</v>")), "{cell}");
    assert!(cell.contains("t=\"n\"") || !cell.contains(" t="), "{cell}");
    let style = reopened.model().sheets[0]
        .cell(at())
        .unwrap()
        .style
        .unwrap();
    assert!(cell.contains(&format!("s=\"{style}\"")), "{cell}");
    assert_eq!(
        reopened.model().styles.cell_xfs[style as usize].num_fmt_id,
        Some(format)
    );
}

#[test]
fn editable_dates_round_trip_without_changing_the_cell_or_neutral_reads() {
    use DateSystem::{V1900, V1904};
    use FormatCode::{Builtin, Custom};

    let sheet = SheetId(0);
    let range = CellRange::new(at(), at());
    for (format, value, system, expected) in [
        (Builtin(14), 46387.0, V1900, "12/31/2026"),
        (Builtin(14), 9862.0, V1900, "12/31/1926"),
        (
            Custom("m/d/yyyy h:mm"),
            46387.604166666664,
            V1900,
            "12/31/2026 2:30:00 PM",
        ),
        (Builtin(20), 0.6041666666666666, V1900, "2:30:00 PM"),
        (Custom("[h]:mm"), 1.0625, V1900, "1/1/1900 1:30:00 AM"),
        (Custom("yyyy-mm-dd"), 46387.0, V1900, "12/31/2026"),
        (Custom("dd/mm/yyyy"), 46054.0, V1900, "1/2/2026"),
        (Custom("dd.mm.yyyy"), 46387.0, V1900, "31/12/2026"),
        (Custom("dddd, d mmmm yyyy"), 46054.0, V1900, "1/2/2026"),
        (
            Custom("[$-F800]dddd, mmmm dd, yyyy"),
            46054.0,
            V1900,
            "2/1/2026",
        ),
        (Custom("h:mm dd/mm/yyyy"), 46054.0, V1900, "2/1/2026"),
        (Builtin(14), 46387.123456789, V1900, "46387.123456789"),
        (Builtin(14), 60.0, V1900, "2/29/1900"),
        (Builtin(14), -5.0, V1900, "-5"),
        (Builtin(14), 3000000.0, V1900, "3000000"),
        (Builtin(0), 46387.0, V1900, "46387"),
        (Builtin(14), 44925.0, V1904, "12/31/2026"),
        (Builtin(14), 0.5, V1904, "12:00:00 PM"),
    ] {
        let model = numeric_model(format.clone(), value, system);
        let mut workbook = Workbook::from_model(model).unwrap();
        let before = workbook.model().sheets[0].cell(at()).unwrap().clone();
        assert_eq!(workbook.cell(sheet, at()).unwrap().input, value.to_string());
        let neutral = workbook.range_cells(sheet, range).unwrap();
        assert_eq!(neutral[0][0].input, value.to_string());
        let json = workbook
            .range_cells_json_with_separators(sheet, range, Some(&FormatConventions::default()))
            .unwrap();
        let cells: serde_json::Value = serde_json::from_str(&json).unwrap();
        let input = cells[0][0]["input"].as_str().unwrap();
        assert_eq!(input, expected);
        workbook
            .edit_cell(sheet, at(), input, CalculationOptions::default())
            .unwrap();
        assert_eq!(workbook.model().sheets[0].cell(at()), Some(&before));
        assert_eq!(workbook.model().styles.format_code_for(0), format);
    }
}

#[test]
fn date_entry_in_date_cell_saves_numeric_and_preserves_format() {
    let mut workbook = Workbook::open(&fixture(14, DateSystem::V1900)).unwrap();
    let options = CalculationOptions::default();
    let before = workbook.model().sheets[0].cell(at()).unwrap().clone();
    workbook
        .edit_cell(SheetId(0), at(), "1/15/2024", options)
        .unwrap();
    assert_cell(&workbook, 45306.0, 14);
    assert_eq!(
        workbook.model().sheets[0].cell(at()).unwrap().style,
        before.style
    );
    assert_saved(&workbook, 45306.0, 14);
    workbook.undo(options).unwrap();
    assert_eq!(workbook.model().sheets[0].cell(at()), Some(&before));
    workbook.redo(options).unwrap();
    assert_saved(&workbook, 45306.0, 14);
}

#[test]
fn general_entry_applies_date_and_percent_formats_in_one_history_step() {
    for (input, value, format) in [("1/15/2024", 45306.0, 14), ("15%", 0.15, 9)] {
        let mut workbook = Workbook::open(&fixture(0, DateSystem::V1900)).unwrap();
        let options = CalculationOptions::default();
        let before = workbook.model().sheets[0].cell(at()).unwrap().clone();
        workbook
            .edit_cell(SheetId(0), at(), input, options)
            .unwrap();
        assert_cell(&workbook, value, format);
        assert_saved(&workbook, value, format);
        workbook.undo(options).unwrap();
        assert_cell(&workbook, 45292.0, 0);
        assert_eq!(workbook.model().sheets[0].cell(at()), Some(&before));
        workbook.redo(options).unwrap();
        assert_saved(&workbook, value, format);
    }
}

#[test]
fn batch_entry_uses_clock_and_workbook_epoch_and_undoes_format() {
    let mut workbook = Workbook::open(&fixture(0, DateSystem::V1904)).unwrap();
    let options = CalculationOptions {
        now_serial: Some(45306.0),
    };
    workbook
        .edit_cells(
            SheetId(0),
            &[CellInput {
                cell: at(),
                input: "1/15 12:00".into(),
            }],
            options,
        )
        .unwrap();
    assert_saved(&workbook, 43844.5, 22);
    workbook.undo(options).unwrap();
    assert_cell(&workbook, 45292.0, 0);
    workbook.redo(options).unwrap();
    assert_saved(&workbook, 43844.5, 22);
}

#[test]
fn entry_respects_inherited_date_order_and_existing_formats() {
    let mut model = Workbook::open(&fixture(0, DateSystem::V1900))
        .unwrap()
        .model()
        .clone();
    model.styles.num_fmts.push((164, "dd.mm.yyyy".into()));
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(164),
        ..Default::default()
    });
    model.sheets[0].set_cell(at(), Cell::default());
    model.sheets[0].col_styles.push(ColStyle {
        first: 0,
        last: 0,
        xf: 1,
    });
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook
        .edit_cell(SheetId(0), at(), "15/1/2024", CalculationOptions::default())
        .unwrap();
    assert_eq!(
        workbook.model().sheets[0].cell(at()).unwrap().value,
        CellValue::Number { value: 45306.0 }
    );
    assert_eq!(
        workbook.model().styles.cell_format(Some(1)).number_format,
        NumberFormat::Custom {
            pattern: "dd.mm.yyyy".into()
        }
    );
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened
            .model()
            .styles
            .cell_format(reopened.model().sheets[0].effective_style(at()))
            .number_format,
        NumberFormat::Custom {
            pattern: "dd.mm.yyyy".into()
        }
    );
}

#[test]
fn collaborative_entry_and_history_replicate_value_and_format() {
    for (input, value, format) in [("1/15/2024", 45306.0, 14), ("15%", 0.15, 9)] {
        let bytes = fixture(0, DateSystem::V1900);
        let mut local = Workbook::open_collaborative(&bytes, 11).unwrap();
        let mut peer = Workbook::open_collaborative(&bytes, 12).unwrap();
        let updates = Arc::new(Mutex::new(Vec::new()));
        let captured = Arc::clone(&updates);
        let _subscription = local
            .observe_update_v1(move |event| captured.lock().unwrap().push(event.update))
            .unwrap();
        let options = CalculationOptions::default();
        local.edit_cell(SheetId(0), at(), input, options).unwrap();
        assert_eq!(updates.lock().unwrap().len(), 1);
        for update in updates.lock().unwrap().drain(..) {
            peer.apply_update_v1(&update, options).unwrap();
        }
        assert_cell(&peer, value, format);
        assert_saved(&peer, value, format);
        local.undo(options).unwrap();
        for update in updates.lock().unwrap().drain(..) {
            peer.apply_update_v1(&update, options).unwrap();
        }
        assert_cell(&local, 45292.0, 0);
        assert_cell(&peer, 45292.0, 0);
        local.redo(options).unwrap();
        for update in updates.lock().unwrap().drain(..) {
            peer.apply_update_v1(&update, options).unwrap();
        }
        assert_saved(&peer, value, format);
    }
}

#[test]
fn structured_batch_and_proposal_apply_inferred_formats() {
    for collaborative in [false, true] {
        let bytes = fixture(0, DateSystem::V1900);
        let mut workbook = if collaborative {
            Workbook::open_collaborative(&bytes, 15).unwrap()
        } else {
            Workbook::open(&bytes).unwrap()
        };
        let request: EditRequest = serde_json::from_value(json!({
            "expectVersion": workbook.version(),
            "steps": [{
                "op": "setCellInputs",
                "target": {"sheetId": workbook.sheet_info().unwrap().sheet_ids[0], "range": {"kind": "a1", "a1": "A1"}},
                "inputs": [["15%"]]
            }]
        })).unwrap();
        workbook.apply_edits(&request).unwrap().unwrap();
        assert_saved(&workbook, 0.15, 9);
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_cell(&workbook, 45292.0, 0);
        let proposal = workbook
            .propose(
                ProposalRequest {
                    agent_id: "test".into(),
                    note: None,
                    edits: vec![ProposalEditInput {
                        sheet: SheetId(0),
                        cell: at(),
                        input: "1/15/2024".into(),
                        number_format: None,
                    }],
                },
                CalculationOptions::default(),
            )
            .unwrap();
        workbook
            .accept_proposal(&proposal.id, false, CalculationOptions::default())
            .unwrap();
        assert_saved(&workbook, 45306.0, 14);
        workbook.undo(CalculationOptions::default()).unwrap();
        assert_cell(&workbook, 45292.0, 0);
    }
}

#[test]
fn text_read_back_from_a_cell_stays_text_when_written_unchanged() {
    let mut model = Workbook::open(&fixture(0, DateSystem::V1900))
        .unwrap()
        .model()
        .clone();
    model.styles.num_fmts.push((164, "dd.mm.yyyy".into()));
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(164),
        ..Default::default()
    });
    let text = |value: &str| Cell {
        value: CellValue::Text {
            value: value.into(),
        },
        ..Default::default()
    };
    model.sheets[0].set_cell(CellRef::new(0, 0), text("1/15"));
    model.sheets[0].set_cell(
        CellRef::new(0, 1),
        Cell {
            style: Some(1),
            ..text("15.01.2024")
        },
    );
    let mut workbook = Workbook::from_model(model).unwrap();
    let options = CalculationOptions {
        now_serial: Some(45_000.25),
    };
    for (cell, value) in [
        (CellRef::new(0, 0), "1/15"),
        (CellRef::new(0, 1), "15.01.2024"),
    ] {
        let input = workbook.cell(SheetId(0), cell).unwrap().input;
        workbook
            .edit_cell(SheetId(0), cell, &input, options)
            .unwrap();
        assert_eq!(
            workbook.model().sheets[0].cell(cell).unwrap().value,
            CellValue::Text {
                value: value.into()
            }
        );
    }
}

#[test]
fn text_format_cells_copy_as_text_into_general_cells() {
    let mut model = Workbook::open(&fixture(0, DateSystem::V1900))
        .unwrap()
        .model()
        .clone();
    model.styles.cell_xfs.push(Xf {
        num_fmt_id: Some(49),
        ..Default::default()
    });
    model.sheets[0].set_cell(
        at(),
        Cell {
            value: CellValue::Text {
                value: "00123".into(),
            },
            style: Some(1),
            ..Default::default()
        },
    );
    let mut workbook = Workbook::from_model(model).unwrap();
    let input = workbook.cell(SheetId(0), at()).unwrap().input;
    for cell in [at(), CellRef::new(0, 1)] {
        workbook
            .edit_cell(SheetId(0), cell, &input, CalculationOptions::default())
            .unwrap();
        assert_eq!(
            workbook.model().sheets[0].cell(cell).unwrap().value,
            CellValue::Text {
                value: "00123".into()
            }
        );
    }
}
