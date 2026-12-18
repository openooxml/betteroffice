#[cfg(any(
    feature = "unstable-track-moves",
    feature = "unstable-track-visibility"
))]
use betteroffice_xlsx::MAX_COLS;
#[cfg(feature = "raster")]
use betteroffice_xlsx::RenderOptions;
use betteroffice_xlsx::{
    AnchorCell, AnchorEditAs, AnchorExtent, CalculationOptions, Cell, CellInput, CellRange,
    CellRef, CellState, CellValue, ChartAnchor, ChartRef, ChartRefKind, ChartResize, ColStyle,
    DEFAULT_TEXT_SEARCH_LIMIT, DefinedName, DrawCmd, EditProfile, Error, ErrorValue, FreezePane,
    GridGeometry, Hyperlink, MAX_COLLABORATION_BYTES, MAX_COLLABORATION_CLIENT_ID,
    MAX_COLLABORATION_STATE_VECTOR_ENTRIES, MAX_ROWS, NumberFormatKind, NumberFormatMutation, Op,
    ProposalEditInput, ProposalRequest, Sheet, SheetChart, SheetId, StylePatch, Stylesheet,
    UpdateOrigin, Viewport, Workbook, WorkbookModel, resolve_chart_anchor,
};
use proptest::prelude::{ProptestConfig, Strategy, prop_assert_eq, prop_oneof, proptest};
use proptest::sample::select;
use std::collections::BTreeMap;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, Mutex};
use yrs::Update as YrsUpdate;
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;

fn cell(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn cascade_source() -> Vec<u8> {
    use xlsx_model::{Border, BorderEdge, BorderStyle, CellFormat, Color, Fill};
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.cell_xfs.push(xlsx_model::Xf::default());
    let edge = BorderEdge {
        style: BorderStyle::Thin,
        color: Some(Color::Rgb("#123456".into())),
    };
    let mut row = CellFormat {
        fill: Fill::Solid(Color::Rgb("#ff0000".into())),
        border: Border {
            top: Some(edge.clone()),
            bottom: Some(edge.clone()),
            left: Some(edge.clone()),
            right: Some(edge),
        },
        ..Default::default()
    };
    row.font.italic = true;
    row.number_format = xlsx_model::NumberFormat::Builtin { id: 49 };
    let row_style = model.styles.intern_cell_format(&row).unwrap().unwrap();
    let col_style = model
        .styles
        .intern_cell_format(&CellFormat {
            fill: Fill::Solid(Color::Rgb("#00ff00".into())),
            ..Default::default()
        })
        .unwrap()
        .unwrap();
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(&mut parts, "xl/worksheets/sheet1.xml", format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="2" max="2" style="{col_style}"/></cols><sheetData><row r="3"><c r="B3" t="inlineStr"><is><t>plain column</t></is></c></row><row r="5" s="{row_style}" customFormat="1" outlineLevel="2"><c r="C5" t="inlineStr"><is><t>plain</t></is></c><c r="D5"/></row><row r="6" s="{row_style}" customFormat="0"/></sheetData></worksheet>"#
    ).into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn cascade_fill(workbook: &Workbook, address: &str) -> Option<String> {
    let at = cell(address);
    let geometry = GridGeometry::new(&workbook.model().sheets[0], &workbook.model().styles);
    let x = geometry.col_x(at.col) + 2.0;
    let y = geometry.row_y(at.row) + 2.0;
    workbook
        .display_list_for(SheetId(0), &chart_viewport())
        .unwrap()
        .commands
        .into_iter()
        .rev()
        .find_map(|command| match command {
            DrawCmd::FillRect {
                x: left,
                y: top,
                w,
                h,
                color,
                ..
            } if x >= left && x < left + w && y >= top && y < top + h => Some(color.to_string()),
            _ => None,
        })
}

#[test]
fn cascade_missing_cells_render_row_fill_and_borders_before_column() {
    let workbook = Workbook::open(&cascade_source()).unwrap();
    assert_eq!(cascade_fill(&workbook, "A5").as_deref(), Some("#ff0000"));
    assert_eq!(cascade_fill(&workbook, "B5").as_deref(), Some("#ff0000"));
    assert_eq!(cascade_fill(&workbook, "B6").as_deref(), Some("#00ff00"));
    for at in ["C5", "D5", "A6"] {
        assert_ne!(cascade_fill(&workbook, at).as_deref(), Some("#ff0000"));
    }
    assert_ne!(cascade_fill(&workbook, "B3").as_deref(), Some("#00ff00"));
    let geometry = GridGeometry::new(&workbook.model().sheets[0], &workbook.model().styles);
    let x = geometry.col_x(1);
    let y = geometry.row_y(4);
    let commands = workbook
        .display_list_for(SheetId(0), &chart_viewport())
        .unwrap()
        .commands;
    assert!(
        commands
            .iter()
            .any(|c| matches!(c, DrawCmd::Line { x1, y1, x2, y2, color, .. }
        if *x1 == x && *x2 == x && *y1 == y && *y2 > y && &**color == "#123456"))
    );
    assert_eq!(
        commands
            .iter()
            .filter(|c| matches!(c, DrawCmd::Line { x1, x2, y1, color, .. }
        if *x1 == x && *x2 == x && *y1 == y && &**color == "#123456"))
            .count(),
        1
    );
    assert_eq!(workbook.model().sheets[0].iter_cells().count(), 3);
    let viewport = Viewport {
        y: geometry.row_y(5),
        ..chart_viewport()
    };
    assert!(workbook.display_list_for(SheetId(0), &viewport).unwrap().commands.iter().any(|command|
        matches!(command, DrawCmd::Line { y1, y2, color, .. } if y1.abs() < 0.01 && y2.abs() < 0.01 && &**color == "#123456")));
}

#[test]
fn cascade_value_formula_and_clear_keep_inherited_style_after_save() {
    let mut workbook = Workbook::open(&cascade_source()).unwrap();
    let options = CalculationOptions::default();
    for (at, input) in [
        ("A5", "0012"),
        ("B5", "row text"),
        ("B2", "=1+2"),
        ("C5", ""),
    ] {
        workbook
            .edit_cells(
                SheetId(0),
                &[CellInput {
                    cell: cell(at),
                    input: input.into(),
                }],
                options,
            )
            .unwrap();
    }
    assert!(
        matches!(&workbook.model().sheets[0].cell(cell("A5")).unwrap().value, CellValue::Text { value } if value == "0012")
    );
    assert_eq!(
        workbook.model().sheets[0]
            .cell(cell("B2"))
            .unwrap()
            .formula
            .as_deref(),
        Some("1+2")
    );
    assert_eq!(cascade_fill(&workbook, "B2").as_deref(), Some("#00ff00"));
    assert!(workbook.display_list_for(SheetId(0), &chart_viewport()).unwrap().commands.iter().any(|command|
        matches!(command, DrawCmd::Text { text, italic, .. } if &**text == "0012" && *italic)));
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    for at in ["A5", "B5"] {
        assert_eq!(cascade_fill(&reopened, at).as_deref(), Some("#ff0000"));
    }
    assert_ne!(cascade_fill(&reopened, "C5").as_deref(), Some("#ff0000"));
    workbook
        .edit_cells(
            SheetId(0),
            &[CellInput {
                cell: cell("A5"),
                input: String::new(),
            }],
            options,
        )
        .unwrap();
    assert_eq!(cascade_fill(&workbook, "A5").as_deref(), Some("#ff0000"));
    assert!(workbook.model().sheets[0].cell(cell("A5")).is_some());
}

#[test]
fn cascade_bold_missing_column_cell_keeps_fill() {
    let mut workbook = Workbook::open(&cascade_source()).unwrap();
    workbook
        .patch_range_style(
            SheetId(0),
            CellRange::new(cell("B2"), cell("B2")),
            StylePatch {
                bold: Some(true),
                ..Default::default()
            },
            CalculationOptions::default(),
        )
        .unwrap();
    let style = workbook.model().sheets[0].cell(cell("B2")).unwrap().style;
    assert!(workbook.model().styles.cell_format(style).font.bold);
    assert_eq!(cascade_fill(&workbook, "B2").as_deref(), Some("#00ff00"));
}

#[test]
fn cascade_missing_merged_anchor_keeps_its_fill_in_partial_prints() {
    let source = Workbook::open(&cascade_source()).unwrap();
    let mut model = source.model().clone();
    model.sheets[0]
        .merges
        .push(CellRange::parse_a1("A5:B6").unwrap());
    let workbook = Workbook::from_model(model).unwrap();
    let metrics = betteroffice_xlsx::PrintMetrics {
        dpi: 72.0,
        max_digit_width: 6.0,
        default_row_height_pt: 14.0,
        default_column_width: None,
        font_size_pt: 11.0,
        font_family: "Calibri".into(),
        font_ascent: 10.0,
        font_descent: 3.0,
    };
    let list = workbook
        .print_display_list(
            SheetId(0),
            CellRange::parse_a1("A6:B6").unwrap(),
            &metrics,
            false,
        )
        .unwrap();
    assert!(list.commands.iter().any(
        |command| matches!(command, DrawCmd::FillRect { color, w, h, .. }
        if &**color == "#ff0000" && *w > 100.0 && *h > 10.0)
    ));
    assert_eq!(workbook.model().sheets[0].iter_cells().count(), 3);
}

#[test]
fn cascade_existing_cells_without_s_and_unstyled_missing_cells_use_xf_zero() {
    let source = Workbook::open(&cascade_source()).unwrap();
    let mut model = source.model().clone();
    let font = model.styles.fonts.len() as u32;
    model.styles.fonts.push(xlsx_model::Font {
        bold: true,
        ..Default::default()
    });
    model.styles.cell_xfs[0] = model.styles.cell_xfs[2].clone();
    model.styles.cell_xfs[0].font = Some(font);
    model.styles.cell_xfs[0].num_fmt_id = Some(49);
    let mut workbook = Workbook::from_model(model).unwrap();
    for at in ["C5", "A2"] {
        assert_eq!(cascade_fill(&workbook, at).as_deref(), Some("#00ff00"));
    }
    assert!(workbook.display_list_for(SheetId(0), &chart_viewport()).unwrap().commands.iter().any(|command|
        matches!(command, DrawCmd::Text { text, bold, .. } if &**text == "plain" && *bold)));
    workbook
        .edit_cell(
            SheetId(0),
            cell("A2"),
            "0012",
            CalculationOptions::default(),
        )
        .unwrap();
    assert!(
        matches!(&workbook.model().sheets[0].cell(cell("A2")).unwrap().value, CellValue::Text { value } if value == "0012")
    );
}

#[test]
fn cascade_structural_edits_shift_and_inherit_styles_with_undo() {
    let mut workbook = Workbook::open(&cascade_source()).unwrap();
    let options = CalculationOptions::default();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 5,
                count: 2,
            }],
            options,
        )
        .unwrap();
    assert_eq!(cascade_fill(&workbook, "A6").as_deref(), Some("#ff0000"));
    assert_eq!(cascade_fill(&workbook, "A7").as_deref(), Some("#ff0000"));
    workbook.undo(options).unwrap();
    assert_ne!(cascade_fill(&workbook, "A6").as_deref(), Some("#ff0000"));
    workbook.redo(options).unwrap();
    assert_eq!(cascade_fill(&workbook, "A7").as_deref(), Some("#ff0000"));
    workbook.undo(options).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 2,
            }],
            options,
        )
        .unwrap();
    assert_eq!(cascade_fill(&workbook, "A7").as_deref(), Some("#ff0000"));
    workbook.undo(options).unwrap();
    workbook
        .apply_ops(
            vec![Op::DeleteRows {
                sheet: SheetId(0),
                at: 4,
                count: 1,
            }],
            options,
        )
        .unwrap();
    assert_ne!(cascade_fill(&workbook, "A5").as_deref(), Some("#ff0000"));
    workbook.undo(options).unwrap();
    assert_eq!(cascade_fill(&workbook, "A5").as_deref(), Some("#ff0000"));
    workbook
        .apply_ops(
            vec![Op::InsertCols {
                sheet: SheetId(0),
                at: 2,
                count: 2,
            }],
            options,
        )
        .unwrap();
    assert_eq!(cascade_fill(&workbook, "C2").as_deref(), Some("#00ff00"));
    assert_eq!(cascade_fill(&workbook, "D2").as_deref(), Some("#00ff00"));
    workbook.undo(options).unwrap();
    assert_ne!(cascade_fill(&workbook, "C2").as_deref(), Some("#00ff00"));
}

#[test]
fn cascade_saves_preserve_row_attributes_and_regenerate_defaults() {
    let source = cascade_source();
    let mut workbook = Workbook::open(&source).unwrap();
    assert_eq!(workbook.save().unwrap(), source);
    workbook
        .edit_cells(
            SheetId(0),
            &[CellInput {
                cell: cell("A1"),
                input: "7".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    assert!(
        test_part_text(&saved, "xl/worksheets/sheet1.xml")
            .contains(r#"s="1" customFormat="1" outlineLevel="2""#)
    );
    let regenerated = Workbook::from_model(workbook.model().clone()).unwrap();
    let reopened = Workbook::open(&regenerated.save().unwrap()).unwrap();
    assert_eq!(cascade_fill(&reopened, "A5").as_deref(), Some("#ff0000"));
    assert_eq!(cascade_fill(&reopened, "B6").as_deref(), Some("#00ff00"));
}

#[test]
fn cascade_bounded_snapshot_and_collaborative_replay_keep_defaults() {
    use betteroffice_xlsx::{SnapshotBudget, WorkbookSnapshotBuilder, WorkbookSnapshotEncoder};
    let source = cascade_source();
    let mut workbook = Workbook::open(&source).unwrap();
    let budget = SnapshotBudget::new(8, 65536).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&workbook, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(&workbook).unwrap() {
        builder.push(&chunk).unwrap();
    }
    while !builder.advance(budget).unwrap().is_ready() {}
    let (restored, _) = builder.finish().unwrap().into_parts();
    assert_eq!(cascade_fill(&restored, "A5").as_deref(), Some("#ff0000"));
    assert_eq!(
        restored.model().sheets[0].row_styles,
        workbook.model().sheets[0].row_styles
    );
    let mut peer = Workbook::open_collaborative(&source, 811).unwrap();
    workbook
        .edit_cells(
            SheetId(0),
            &[CellInput {
                cell: cell("A5"),
                input: "text".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    peer.apply_update_v1(
        &workbook.encode_state_as_update_v1(),
        CalculationOptions::default(),
    )
    .unwrap();
    assert_eq!(cascade_fill(&peer, "A5").as_deref(), Some("#ff0000"));
    workbook
        .apply_ops(
            vec![
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 5,
                    count: 1,
                },
                Op::InsertCols {
                    sheet: SheetId(0),
                    at: 2,
                    count: 1,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    let before = peer.model().clone();
    assert!(matches!(
        peer.apply_update_v1(
            &workbook.encode_state_as_update_v1(),
            CalculationOptions::default(),
        ),
        Err(Error::CollaborativeStructureChanged)
    ));
    assert_eq!(*peer.model(), before);
    assert_eq!(cascade_fill(&peer, "A5").as_deref(), Some("#ff0000"));
    let shifted = Workbook::from_model(workbook.model().clone()).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&shifted, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(&shifted).unwrap() {
        builder.push(&chunk).unwrap();
    }
    while !builder.advance(budget).unwrap().is_ready() {}
    let (restored, _) = builder.finish().unwrap().into_parts();
    assert_eq!(
        restored.model().sheets[0].row_styles,
        workbook.model().sheets[0].row_styles
    );
    assert_eq!(
        restored.model().sheets[0].col_styles,
        workbook.model().sheets[0].col_styles
    );
    assert_eq!(cascade_fill(&restored, "A6").as_deref(), Some("#ff0000"));
    assert_eq!(cascade_fill(&restored, "C2").as_deref(), Some("#00ff00"));
}

#[test]
fn cascade_inserted_columns_save_their_inherited_style_in_column_order() {
    use xlsx_model::{CellFormat, Color, Fill};
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.cell_xfs.push(xlsx_model::Xf::default());
    let style = model
        .styles
        .intern_cell_format(&CellFormat {
            fill: Fill::Solid(Color::Rgb("#00ff00".into())),
            ..Default::default()
        })
        .unwrap()
        .unwrap();
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(&mut parts, "xl/worksheets/sheet1.xml", format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="2" max="2" style="{style}"/><col min="6" max="6" width="20" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    ).into_bytes());
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertCols {
                sheet: SheetId(0),
                at: 2,
                count: 2,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let xml = test_part_text(
        &ooxml_opc::unzip_parts(&saved).unwrap(),
        "xl/worksheets/sheet1.xml",
    );
    let ranges = xml
        .match_indices("<col ")
        .map(|(start, _)| {
            let element = &xml[start..start + xml[start..].find('>').unwrap()];
            let number = |name: &str| -> u32 {
                let at = element.find(&format!(r#" {name}=""#)).unwrap() + name.len() + 3;
                element[at..].split('"').next().unwrap().parse().unwrap()
            };
            (number("min"), number("max"))
        })
        .collect::<Vec<_>>();
    assert_eq!(ranges, [(2, 2), (3, 4), (8, 8)], "{xml}");
    let reopened = Workbook::open(&saved).unwrap();
    for at in ["B2", "C2", "D2"] {
        assert_eq!(
            cascade_fill(&reopened, at).as_deref(),
            Some("#00ff00"),
            "{at}"
        );
    }
    assert_ne!(cascade_fill(&reopened, "E2").as_deref(), Some("#00ff00"));
}

#[test]
fn cascade_missing_cells_resolve_each_column_default_once_per_frame() {
    let mut sheet = Sheet::new("Data");
    sheet.col_styles = (0..xlsx_parse::MAX_COL_STYLES as u32)
        .map(|index| ColStyle {
            first: 100 + index % 2,
            last: 100 + index % 2,
            xf: 1 + index % 2,
        })
        .collect();
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs = vec![xlsx_model::Xf::default(); 3];
    model.sheets.push(sheet);
    xlsx_model::workbook::reset_col_style_scans();
    let list = xlsx_render::build_display_list(&model, SheetId(0), &chart_viewport()).unwrap();
    let columns = list.grid.col_offsets.len().saturating_sub(1) as u64;
    let scans = xlsx_model::workbook::col_style_scans();
    assert!(columns > 1);
    assert!(
        scans <= columns + 2,
        "{scans} column-default scans for {columns} visible columns"
    );
}

#[test]
fn cascade_open_resolves_column_defaults_without_a_scan_per_empty_cell() {
    let runs = 4_096_u32;
    let rows = 2_000_u32;
    let cols = (0..runs)
        .map(|index| {
            format!(
                r#"<col min="{column}" max="{column}" style="{style}"/>"#,
                column = index + 2,
                style = 1 + index % 2
            )
        })
        .collect::<String>();
    let sheet_data = (1..=rows)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"/><c r="B{row}"/></row>"#))
        .collect::<String>();
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.cell_xfs = vec![xlsx_model::Xf::default(); 3];
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(&mut parts, "xl/worksheets/sheet1.xml", format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>{cols}</cols><sheetData>{sheet_data}</sheetData></worksheet>"#
    ).into_bytes());
    xlsx_model::workbook::reset_col_style_scans();
    let parsed = xlsx_parse::parse_workbook(&parts).unwrap();
    let scans = xlsx_model::workbook::col_style_scans();
    assert!(
        scans <= 2,
        "{scans} column run scans for {rows} empty cells in two columns under {runs} runs"
    );
    let sheet = &parsed.sheets[0];
    for row in 0..rows {
        assert!(sheet.cell(CellRef::new(row, 0)).is_none());
        assert_eq!(
            sheet.cell(CellRef::new(row, 1)).map(|cell| cell.style),
            Some(Some(0))
        );
    }
}

fn styled_xf_zero_source(
    fonts: Vec<xlsx_model::Font>,
    cell_xfs: Vec<xlsx_model::Xf>,
    sheet_data: &str,
) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.fonts = fonts;
    model.styles.cell_xfs = cell_xfs;
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(&mut parts, "xl/worksheets/sheet1.xml", format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{sheet_data}</sheetData></worksheet>"#
    ).into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Italic xf 0 on `A1 s="0"`, and a bold default on row 2.
fn italic_xf_zero_source() -> Vec<u8> {
    styled_xf_zero_source(
        vec![
            xlsx_model::Font {
                italic: true,
                ..Default::default()
            },
            xlsx_model::Font {
                bold: true,
                ..Default::default()
            },
        ],
        vec![
            xlsx_model::Xf {
                font: Some(0),
                ..Default::default()
            },
            xlsx_model::Xf {
                font: Some(1),
                ..Default::default()
            },
        ],
        r#"<row r="1"><c r="A1" s="0"><v>1</v></c></row><row r="2" s="1" customFormat="1"/>"#,
    )
}

fn resolved_format(workbook: &Workbook, address: &str) -> xlsx_model::CellFormat {
    let model = workbook.model();
    let style = model.sheets[0].effective_style(cell(address));
    model.styles.cell_format(Some(style.unwrap_or(0)))
}

fn clear_style(workbook: &mut Workbook, range: &str, property: betteroffice_xlsx::StyleProperty) {
    workbook
        .patch_range_style(
            SheetId(0),
            CellRange::parse_a1(range).unwrap(),
            StylePatch {
                clear: vec![property],
                ..StylePatch::default()
            },
            CalculationOptions::default(),
        )
        .unwrap();
}

#[test]
fn cascade_collaborative_clear_over_an_italic_xf_zero_stays_plain_on_peers_and_after_save() {
    let bytes = italic_xf_zero_source();
    let mut left = Workbook::open_collaborative(&bytes, 831).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 832).unwrap();
    let mut cleared = resolved_format(&left, "A1");
    assert!(cleared.font.italic);
    cleared.font.italic = false;
    assert_eq!(cleared, xlsx_model::CellFormat::default());
    let baseline = right.encode_state_vector_v1();
    clear_style(&mut left, "A1", betteroffice_xlsx::StyleProperty::Italic);
    right
        .apply_update_v1(
            &left.encode_diff_v1(&baseline).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    for peer in [&left, &right] {
        assert_eq!(
            resolved_format(peer, "A1"),
            xlsx_model::CellFormat::default()
        );
        assert!(resolved_format(peer, "B1").font.italic);
        let reopened = Workbook::open(&peer.save().unwrap()).unwrap();
        assert_eq!(
            resolved_format(&reopened, "A1"),
            xlsx_model::CellFormat::default()
        );
        assert!(resolved_format(&reopened, "B1").font.italic);
    }
    assert_eq!(left.model(), right.model());
}

#[test]
fn cascade_plain_clears_reuse_one_plain_xf_across_save_and_reopen_cycles() {
    let addresses = ["A1", "B1", "C1", "D1", "E1"];
    let mut bytes = styled_xf_zero_source(
        vec![xlsx_model::Font {
            italic: true,
            ..Default::default()
        }],
        vec![xlsx_model::Xf {
            font: Some(0),
            ..Default::default()
        }],
        r#"<row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" s="0"><v>2</v></c><c r="C1" s="0"><v>3</v></c><c r="D1" s="0"><v>4</v></c><c r="E1" s="0"><v>5</v></c></row>"#,
    );
    let initial = Workbook::open(&bytes)
        .unwrap()
        .model()
        .styles
        .cell_xfs
        .len();
    for address in addresses {
        let mut workbook = Workbook::open(&bytes).unwrap();
        clear_style(
            &mut workbook,
            address,
            betteroffice_xlsx::StyleProperty::Italic,
        );
        assert_eq!(
            resolved_format(&workbook, address),
            xlsx_model::CellFormat::default()
        );
        bytes = workbook.save().unwrap();
    }
    let reopened = Workbook::open(&bytes).unwrap();
    for address in addresses {
        assert_eq!(
            resolved_format(&reopened, address),
            xlsx_model::CellFormat::default(),
            "{address}"
        );
    }
    assert!(resolved_format(&reopened, "F1").font.italic);
    let added = reopened.model().styles.cell_xfs.len() - initial;
    assert!(
        added <= 1,
        "{added} plain xfs added over {} save and reopen cycles",
        addresses.len()
    );
}

const DEFAULT_FILLS_AND_BORDERS: &str = concat!(
    r#"<fills count="1"><fill><patternFill patternType="none"/></fill></fills>"#,
    r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
);

const UNLOCKED_XF: &str = r#"<xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1" applyProtection="1"><protection locked="0"/></xf>"#;

/// A workbook whose styles part carries `styles` verbatim.
fn styles_part_source(styles: &str, sheet_data: &str) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.cell_xfs.push(xlsx_model::Xf::default());
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(&mut parts, "xl/styles.xml", format!(
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{styles}</styleSheet>"#
    ).into_bytes());
    set_test_part(&mut parts, "xl/worksheets/sheet1.xml", format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{sheet_data}</sheetData></worksheet>"#
    ).into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Italic (and locked) xf 0 on A1 and C1; on B1 an xf 1 the model reads as plain although
/// its markup `xf` carries more.
fn plain_reading_xf_source(cell_style_xfs: &str, xf: &str) -> Vec<u8> {
    styles_part_source(
        &format!(
            r#"<fonts count="2"><font><i/></font><font/></fonts>{DEFAULT_FILLS_AND_BORDERS}{cell_style_xfs}<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyFont="1"/>{xf}</cellXfs>"#
        ),
        r#"<row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" s="1"><v>2</v></c><c r="C1" s="0"><v>3</v></c></row>"#,
    )
}

fn index_attribute(tag: &str, name: &str) -> usize {
    tag.split(&format!(r#" {name}=""#))
        .nth(1)
        .map_or(0, |rest| rest[..rest.find('"').unwrap()].parse().unwrap())
}

/// The markup of each `entry` in a styles part's `list`.
fn style_entries(styles: &str, list: &str, entry: &str) -> Vec<String> {
    let open = styles.find(&format!("<{list}")).unwrap();
    let body = open + styles[open..].find('>').unwrap() + 1;
    styles[body..styles.find(&format!("</{list}>")).unwrap()]
        .split(&format!("<{entry}"))
        .skip(1)
        .map(str::to_owned)
        .collect()
}

/// The saved markup of the cellXfs entry a cell names.
fn saved_cell_xf(bytes: &[u8], address: &str) -> String {
    let parts = package_map(bytes);
    let sheet = String::from_utf8(parts["xl/worksheets/sheet1.xml"].clone()).unwrap();
    let start = sheet.find(&format!(r#"<c r="{address}""#)).unwrap();
    let tag = &sheet[start..start + sheet[start..].find('>').unwrap()];
    let styles = String::from_utf8(parts["xl/styles.xml"].clone()).unwrap();
    style_entries(&styles, "cellXfs", "xf").swap_remove(index_attribute(tag, "s"))
}

fn saved_cell_style(bytes: &[u8], address: &str) -> usize {
    let parts = package_map(bytes);
    let sheet = String::from_utf8(parts["xl/worksheets/sheet1.xml"].clone()).unwrap();
    let start = sheet.find(&format!(r#"<c r="{address}""#)).unwrap();
    let tag = &sheet[start..start + sheet[start..].find('>').unwrap()];
    index_attribute(tag, "s")
}

fn nonzero_plain_clear_source(proven_plain: bool) -> Vec<u8> {
    let plain = if proven_plain {
        r#"<xf numFmtId="0" fontId="1" fillId="0" borderId="0"/>"#
    } else {
        ""
    };
    let count = if proven_plain { 5 } else { 4 };
    let second = if proven_plain {
        r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>"#
    } else {
        UNLOCKED_XF
    };
    styles_part_source(
        &format!(
            r#"<fonts count="3"><font><i/></font><font/><font><b/></font></fonts>{DEFAULT_FILLS_AND_BORDERS}<cellXfs count="{count}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyFont="1"/>{second}<xf numFmtId="9" fontId="1" fillId="0" borderId="0"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0"/>{plain}</cellXfs>"#
        ),
        r#"<row r="1"><c r="A1" s="2"><v>1</v></c><c r="B1" s="1"><v>2</v></c><c r="C1" s="0"><v>3</v></c><c r="D1" s="3"><v>4</v></c></row>"#,
    )
}

#[test]
fn cascade_collaborative_automatic_without_a_proven_plain_xf_saves_xf_zero() {
    let bytes = nonzero_plain_clear_source(false);
    let mut left = Workbook::open_collaborative(&bytes, 871).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 872).unwrap();
    let baseline = right.encode_state_vector_v1();
    left.set_range_number_format(
        SheetId(0),
        CellRange::parse_a1("A1").unwrap(),
        NumberFormatMutation::Automatic,
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .apply_update_v1(
            &left.encode_diff_v1(&baseline).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    for peer in [&left, &right] {
        let saved = peer.save().unwrap();
        assert_eq!(saved_cell_style(&saved, "A1"), 0);
        assert_eq!(saved_cell_xf(&saved, "A1"), saved_cell_xf(&bytes, "C1"));
        assert_eq!(
            resolved_format(&Workbook::open(&saved).unwrap(), "A1").number_format,
            xlsx_model::NumberFormat::Builtin { id: 0 }
        );
    }
    assert_eq!(left.model(), right.model());
}

#[test]
fn cascade_plain_projection_keeps_main_saved_xfs_for_untouched_cells() {
    let bytes = styles_part_source(
        &format!(
            r#"<fonts count="2"><font/><font/></fonts>{DEFAULT_FILLS_AND_BORDERS}<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>{UNLOCKED_XF}</cellXfs>"#
        ),
        r#"<row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" s="1"><v>2</v></c></row>"#,
    );
    let mut left = Workbook::open_collaborative(&bytes, 878).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 879).unwrap();
    let baseline = right.encode_state_vector_v1();
    left.edit_cell(SheetId(0), cell("A1"), "5", CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(
            &left.encode_diff_v1(&baseline).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    for (peer, index, source) in [(&left, 1, "B1"), (&right, 1, "B1")] {
        let saved = peer.save().unwrap();
        assert_eq!(saved_cell_style(&saved, "B1"), index);
        assert_eq!(saved_cell_xf(&saved, "B1"), saved_cell_xf(&bytes, source));
    }
    assert_eq!(left.model(), right.model());
}

#[test]
fn cascade_batched_copies_of_a_fresh_plain_style_save_locked_locally_and_on_a_peer() {
    let bytes = nonzero_plain_clear_source(false);
    let mut workbook = Workbook::open(&bytes).unwrap();
    workbook
        .set_range_number_format(
            SheetId(0),
            CellRange::parse_a1("A1").unwrap(),
            NumberFormatMutation::Automatic,
            CalculationOptions::default(),
        )
        .unwrap();
    let sheet = &workbook.model().sheets[0];
    let ops = ["C1", "A1"].map(|address| Op::SetCell {
        sheet: SheetId(0),
        at: cell("B1"),
        cell: CellState::from(sheet.cell(cell(address)).unwrap()),
    });
    workbook
        .apply_ops(ops.to_vec(), CalculationOptions::default())
        .unwrap();
    let mut peer = Workbook::open_collaborative(&bytes, 873).unwrap();
    peer.apply_update_v1(
        &workbook
            .encode_diff_v1(&peer.encode_state_vector_v1())
            .unwrap(),
        CalculationOptions::default(),
    )
    .unwrap();
    for workbook in [&workbook, &peer] {
        let saved = workbook.save().unwrap();
        let markup = saved_cell_xf(&saved, "B1");
        assert!(!markup.contains(r#"locked="0""#), "B1 saved on {markup}");
        let checkpoint = workbook.recovery_checkpoint(1, None).unwrap();
        let (restored, _, _, _) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
        assert_eq!(restored.save().unwrap(), saved);
    }
    assert_eq!(saved_cell_style(&peer.save().unwrap(), "B1"), 0);
}

#[test]
fn cascade_nonzero_plain_clears_reuse_a_proven_plain_xf_locally_and_collaboratively() {
    let bytes = nonzero_plain_clear_source(true);
    for collaborative in [false, true] {
        let mut workbook = if collaborative {
            Workbook::open_collaborative(&bytes, 874).unwrap()
        } else {
            Workbook::open(&bytes).unwrap()
        };
        workbook
            .set_range_number_format(
                SheetId(0),
                CellRange::parse_a1("A1").unwrap(),
                NumberFormatMutation::Automatic,
                CalculationOptions::default(),
            )
            .unwrap();
        clear_style(&mut workbook, "D1", betteroffice_xlsx::StyleProperty::Bold);
        let mut peer = Workbook::open_collaborative(&bytes, 875).unwrap();
        peer.apply_update_v1(
            &workbook
                .encode_diff_v1(&peer.encode_state_vector_v1())
                .unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
        for saved in [workbook.save().unwrap(), peer.save().unwrap()] {
            for address in ["A1", "D1"] {
                assert_eq!(saved_cell_style(&saved, address), 4, "{address}");
                assert_eq!(
                    resolved_format(&Workbook::open(&saved).unwrap(), address),
                    xlsx_model::CellFormat::default()
                );
            }
        }
    }
}

#[test]
fn cascade_nonzero_plain_clears_without_a_proven_source_xf_use_zero_in_shared_state() {
    let bytes = nonzero_plain_clear_source(false);
    for collaborative in [false, true] {
        let mut workbook = if collaborative {
            Workbook::open_collaborative(&bytes, 876).unwrap()
        } else {
            Workbook::open(&bytes).unwrap()
        };
        clear_style(&mut workbook, "D1", betteroffice_xlsx::StyleProperty::Bold);
        let mut peer = Workbook::open_collaborative(&bytes, 877).unwrap();
        peer.apply_update_v1(
            &workbook
                .encode_diff_v1(&peer.encode_state_vector_v1())
                .unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
        assert_eq!(saved_cell_style(&peer.save().unwrap(), "D1"), 0);
        let saved = workbook.save().unwrap();
        if collaborative {
            assert_eq!(saved_cell_style(&saved, "D1"), 0);
        } else {
            assert_eq!(saved_cell_style(&saved, "D1"), 4);
            assert_eq!(
                resolved_format(&Workbook::open(&saved).unwrap(), "D1"),
                xlsx_model::CellFormat::default()
            );
        }
    }
}

/// Clears italic on A1, saves, reopens and clears it on C1: no cleared cell may pick up
/// `marker` from xf 1's markup, B1 keeps it, and the second clear reuses the first's xf.
fn assert_plain_clears_leave_source_markup_behind(cell_style_xfs: &str, xf: &str, marker: &str) {
    let mut workbook = Workbook::open(&plain_reading_xf_source(cell_style_xfs, xf)).unwrap();
    clear_style(
        &mut workbook,
        "A1",
        betteroffice_xlsx::StyleProperty::Italic,
    );
    let saved = workbook.save().unwrap();
    let mut reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        resolved_format(&reopened, "A1"),
        xlsx_model::CellFormat::default()
    );
    let xfs = reopened.model().styles.cell_xfs.len();
    clear_style(
        &mut reopened,
        "C1",
        betteroffice_xlsx::StyleProperty::Italic,
    );
    assert_eq!(reopened.model().styles.cell_xfs.len(), xfs);
    let resaved = reopened.save().unwrap();
    for (bytes, cleared) in [(&saved, &["A1"][..]), (&resaved, &["A1", "C1"][..])] {
        for address in cleared {
            let markup = saved_cell_xf(bytes, address);
            assert!(!markup.contains(marker), "{address} saved on {markup}");
        }
        assert!(saved_cell_xf(bytes, "B1").contains(marker));
    }
}

#[test]
fn cascade_plain_clears_leave_source_protection_behind() {
    assert_plain_clears_leave_source_markup_behind("", UNLOCKED_XF, r#"locked="0""#);
}

#[test]
fn cascade_plain_clears_leave_source_text_rotation_behind() {
    assert_plain_clears_leave_source_markup_behind(
        "",
        r#"<xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1" applyAlignment="1"><alignment textRotation="90"/></xf>"#,
        "textRotation",
    );
}

#[test]
fn cascade_plain_clears_leave_a_source_parent_style_behind() {
    assert_plain_clears_leave_source_markup_behind(
        r#"<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs>"#,
        r#"<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="1" applyFont="1"/>"#,
        r#"xfId="1""#,
    );
}

#[test]
fn cascade_plain_clear_names_no_source_font_whose_markup_the_model_drops() {
    let bytes = styles_part_source(
        &format!(
            r#"<fonts count="2"><font><i/></font><font><vertAlign val="superscript"/></font></fonts>{DEFAULT_FILLS_AND_BORDERS}<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyFont="1"/></cellXfs>"#
        ),
        r#"<row r="1"><c r="A1" s="0"><v>1</v></c></row>"#,
    );
    let mut workbook = Workbook::open(&bytes).unwrap();
    clear_style(
        &mut workbook,
        "A1",
        betteroffice_xlsx::StyleProperty::Italic,
    );
    let saved = workbook.save().unwrap();
    let xf = saved_cell_xf(&saved, "A1");
    let styles = String::from_utf8(package_map(&saved)["xl/styles.xml"].clone()).unwrap();
    let font = &style_entries(&styles, "fonts", "font")[index_attribute(&xf, "fontId")];
    assert!(
        !font.contains("vertAlign"),
        "A1 saved on {xf} naming {font}"
    );
    assert_eq!(
        resolved_format(&Workbook::open(&saved).unwrap(), "A1"),
        xlsx_model::CellFormat::default()
    );
}

/// Peers that cleared italic on A1 beside B1's plain-reading but unlocked xf 1.
fn collaborative_plain_clear_beside_an_unlocked_xf() -> (Vec<u8>, Workbook, Workbook) {
    let bytes = plain_reading_xf_source("", UNLOCKED_XF);
    let mut left = Workbook::open_collaborative(&bytes, 861).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 862).unwrap();
    let baseline = right.encode_state_vector_v1();
    clear_style(&mut left, "A1", betteroffice_xlsx::StyleProperty::Italic);
    right
        .apply_update_v1(
            &left.encode_diff_v1(&baseline).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(left.model(), right.model());
    (bytes, left, right)
}

#[test]
fn cascade_collaborative_plain_clear_leaves_source_protection_behind_on_every_peer() {
    let (bytes, left, right) = collaborative_plain_clear_beside_an_unlocked_xf();
    let source = saved_cell_xf(&bytes, "A1");
    for peer in [&left, &right] {
        let saved = peer.save().unwrap();
        assert_eq!(saved_cell_style(&saved, "A1"), 0);
        assert_eq!(saved_cell_xf(&saved, "A1"), source);
        assert!(saved_cell_xf(&saved, "B1").contains(r#"locked="0""#));
    }
}

#[test]
#[ignore = "pre-existing on main: a collaborative plain clear without a proven-plain xf keeps the old format"]
fn cascade_collaborative_plain_clear_without_a_proven_plain_xf_clears_italic_and_keeps_the_lock() {
    let (_, left, right) = collaborative_plain_clear_beside_an_unlocked_xf();
    for peer in [&left, &right] {
        assert_eq!(
            resolved_format(peer, "A1"),
            xlsx_model::CellFormat::default()
        );
        let saved = peer.save().unwrap();
        let markup = saved_cell_xf(&saved, "A1");
        assert!(!markup.contains(r#"locked="0""#), "A1 saved on {markup}");
        assert!(saved_cell_xf(&saved, "B1").contains(r#"locked="0""#));
    }
}

/// A standalone workbook that cleared italic on A1 beside B1's unlocked xf 1, then ran `edit`.
fn standalone_after_plain_clear(edit: impl FnOnce(&mut Workbook)) -> Workbook {
    let mut workbook = Workbook::open(&plain_reading_xf_source("", UNLOCKED_XF)).unwrap();
    clear_style(
        &mut workbook,
        "A1",
        betteroffice_xlsx::StyleProperty::Italic,
    );
    edit(&mut workbook);
    workbook
}

/// The shared state, applied to a collaborative peer of the same source, keeps A1 and C1 on
/// their source xf 0 and B1 on xf 1, as on main: it never puts the plain format on an xf not
/// known to save plain. A recovery round trip saves what the workbook saved, with no cleared
/// cell unlocked.
fn assert_plain_edits_share_and_recover_faithfully(workbook: &Workbook) {
    let source = plain_reading_xf_source("", UNLOCKED_XF);
    let mut peer = Workbook::open_collaborative(&source, 863).unwrap();
    let update = workbook
        .encode_diff_v1(&peer.encode_state_vector_v1())
        .unwrap();
    peer.apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    let shared = peer.save().unwrap();
    for address in ["A1", "C1"] {
        assert_eq!(saved_cell_style(&shared, address), 0, "{address}");
        assert_eq!(
            saved_cell_xf(&shared, address),
            saved_cell_xf(&source, address),
            "{address}"
        );
    }
    assert!(saved_cell_xf(&shared, "B1").contains(r#"locked="0""#));
    let saved = workbook.save().unwrap();
    let checkpoint = workbook.recovery_checkpoint(1, None).unwrap();
    let (restored, _, _, _) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    assert_eq!(restored.save().unwrap(), saved);
    for address in ["A1", "C1"] {
        let markup = saved_cell_xf(&saved, address);
        assert!(
            !markup.contains(r#"locked="0""#),
            "{address} saved on {markup}"
        );
    }
}

#[test]
fn cascade_standalone_plain_clear_shares_and_recovers_faithfully() {
    assert_plain_edits_share_and_recover_faithfully(&standalone_after_plain_clear(|_| {}));
}

#[test]
fn cascade_standalone_value_edit_after_a_plain_clear_shares_and_recovers_faithfully() {
    assert_plain_edits_share_and_recover_faithfully(&standalone_after_plain_clear(|workbook| {
        workbook
            .edit_cell(SheetId(0), cell("A1"), "5", CalculationOptions::default())
            .unwrap();
    }));
}

#[test]
fn cascade_standalone_undo_and_redo_of_a_plain_clear_share_and_recover_faithfully() {
    assert_plain_edits_share_and_recover_faithfully(&standalone_after_plain_clear(|workbook| {
        workbook.undo(CalculationOptions::default()).unwrap();
        workbook.redo(CalculationOptions::default()).unwrap();
    }));
}

#[test]
fn cascade_standalone_paste_of_a_cleared_cell_shares_and_recovers_faithfully() {
    assert_plain_edits_share_and_recover_faithfully(&standalone_after_plain_clear(|workbook| {
        let style = workbook.model().sheets[0].cell(cell("A1")).unwrap().style;
        workbook
            .apply_ops(
                vec![Op::SetCell {
                    sheet: SheetId(0),
                    at: cell("C1"),
                    cell: CellState {
                        value: CellValue::Number { value: 3.0 },
                        style,
                        ..CellState::default()
                    },
                }],
                CalculationOptions::default(),
            )
            .unwrap();
    }));
}

#[test]
fn cascade_standalone_copied_plain_format_shares_and_recovers_faithfully() {
    assert_plain_edits_share_and_recover_faithfully(&standalone_after_plain_clear(|workbook| {
        workbook
            .apply_ops(
                vec![Op::ApplyRangeFormat {
                    sheet: SheetId(0),
                    range: CellRange::parse_a1("C1").unwrap(),
                    format: betteroffice_xlsx::CapturedFormat {
                        rows: 1,
                        columns: 1,
                        formats: vec![xlsx_model::CellFormat::default()],
                        kept: Vec::new(),
                        source_styles: Vec::new(),
                        source_formats: Vec::new(),
                    },
                }],
                CalculationOptions::default(),
            )
            .unwrap();
    }));
}

#[test]
fn cascade_collaborative_plain_result_under_a_row_default_over_an_italic_xf_zero_stays_plain() {
    let bytes = italic_xf_zero_source();
    let mut left = Workbook::open_collaborative(&bytes, 833).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 834).unwrap();
    assert!(left.model().sheets[0].cell(cell("A2")).is_none());
    let mut cleared = resolved_format(&left, "A2");
    assert!(cleared.font.bold && !cleared.font.italic);
    cleared.font.bold = false;
    assert_eq!(cleared, xlsx_model::CellFormat::default());
    let baseline = right.encode_state_vector_v1();
    clear_style(&mut left, "A2", betteroffice_xlsx::StyleProperty::Bold);
    right
        .apply_update_v1(
            &left.encode_diff_v1(&baseline).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    for peer in [&left, &right] {
        assert_eq!(
            resolved_format(peer, "A2"),
            xlsx_model::CellFormat::default()
        );
        assert!(resolved_format(peer, "B2").font.bold);
        let reopened = Workbook::open(&peer.save().unwrap()).unwrap();
        assert_eq!(
            resolved_format(&reopened, "A2"),
            xlsx_model::CellFormat::default()
        );
    }
    assert_eq!(left.model(), right.model());
}

#[test]
fn cascade_collaborative_clear_over_a_plain_xf_zero_adds_no_xf() {
    let bytes = styled_xf_zero_source(
        vec![
            xlsx_model::Font::default(),
            xlsx_model::Font {
                italic: true,
                ..Default::default()
            },
        ],
        vec![
            xlsx_model::Xf::default(),
            xlsx_model::Xf {
                font: Some(1),
                ..Default::default()
            },
        ],
        r#"<row r="1"><c r="A1" s="1"><v>1</v></c></row>"#,
    );
    let mut local = Workbook::open(&bytes).unwrap();
    let mut left = Workbook::open_collaborative(&bytes, 835).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 836).unwrap();
    let xfs = local.model().styles.cell_xfs.len();
    let baseline = right.encode_state_vector_v1();
    for workbook in [&mut local, &mut left] {
        clear_style(workbook, "A1:B2", betteroffice_xlsx::StyleProperty::Italic);
    }
    right
        .apply_update_v1(
            &left.encode_diff_v1(&baseline).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    let stored = local.model().sheets[0].cell(cell("A1")).unwrap().style;
    assert!(matches!(stored, None | Some(0)));
    for peer in [&local, &left, &right] {
        assert_eq!(
            resolved_format(peer, "A1"),
            xlsx_model::CellFormat::default()
        );
        assert_eq!(
            peer.model().sheets[0].cell(cell("A1")).unwrap().style,
            stored
        );
        assert_eq!(peer.model().sheets[0].iter_cells().count(), 1);
        assert_eq!(peer.model().styles.cell_xfs.len(), xfs);
    }
}

#[test]
fn cascade_collaborative_xf_zero_set_after_a_plain_clear_restores_italic() {
    let bytes = italic_xf_zero_source();
    let mut left = Workbook::open_collaborative(&bytes, 837).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 838).unwrap();
    let baseline = right.encode_state_vector_v1();
    clear_style(&mut left, "A1", betteroffice_xlsx::StyleProperty::Italic);
    left.apply_ops(
        vec![Op::SetCell {
            sheet: SheetId(0),
            at: cell("A1"),
            cell: CellState {
                value: CellValue::Number { value: 2.0 },
                style: Some(0),
                ..CellState::default()
            },
        }],
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .apply_update_v1(
            &left.encode_diff_v1(&baseline).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    for peer in [&left, &right] {
        assert!(resolved_format(peer, "A1").font.italic);
    }
}

#[test]
fn text_search_uses_formatted_values_and_stable_cell_order() {
    let mut first = Sheet::new("Data");
    first.set_cell(
        cell("B1"),
        Cell {
            value: CellValue::Text {
                value: "Alpha alpha".into(),
            },
            ..Cell::default()
        },
    );
    first.set_cell(
        cell("A2"),
        Cell {
            value: CellValue::Number { value: 0.25 },
            ..Cell::default()
        },
    );
    let mut second = Sheet::new("Later");
    second.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Text {
                value: "ALPHA".into(),
            },
            ..Cell::default()
        },
    );
    let model = WorkbookModel {
        sheets: vec![first, second],
        ..Default::default()
    };
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook
        .set_range_number_format(
            SheetId(0),
            CellRange::new(cell("A2"), cell("A2")),
            NumberFormatMutation::Percent,
            CalculationOptions::default(),
        )
        .unwrap();

    let matches = workbook.search_text("alpha", false, None);
    assert_eq!(matches.len(), 2);
    assert_eq!(matches[0].address.cell, cell("B1"));
    assert_eq!(matches[1].address.sheet, SheetId(1));
    assert_eq!(workbook.search_text("Alpha", true, None).len(), 1);
    assert_eq!(workbook.search_text("alpha", false, Some(1)), &matches[..1]);
    assert_eq!(workbook.search_text("25", false, None)[0].text, "25.00%");
    assert!(workbook.search_text("", false, None).is_empty());
}

#[test]
fn text_search_has_a_bounded_default_that_callers_can_override() {
    let mut sheet = Sheet::new("Data");
    for row in 0..=DEFAULT_TEXT_SEARCH_LIMIT as u32 {
        sheet.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Text {
                    value: "match".into(),
                },
                ..Cell::default()
            },
        );
    }
    let workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    })
    .unwrap();

    assert_eq!(
        workbook.search_text("match", false, None).len(),
        DEFAULT_TEXT_SEARCH_LIMIT
    );
    assert_eq!(
        workbook
            .search_text("match", false, Some(DEFAULT_TEXT_SEARCH_LIMIT + 1))
            .len(),
        DEFAULT_TEXT_SEARCH_LIMIT + 1
    );
}

#[test]
fn indexed_palette_colors_reach_rendering_selection_sync_and_save() {
    let mut model = WorkbookModel::default();
    model.styles.indexed_colors = vec!["#123456".into(), "#5e88b1".into(), "#99cc00".into()];
    let format = xlsx_model::CellFormat {
        font: xlsx_model::Font {
            color: Some(xlsx_model::Color::Indexed(2)),
            ..Default::default()
        },
        fill: xlsx_model::Fill::Solid(xlsx_model::Color::Indexed(1)),
        border: xlsx_model::Border {
            bottom: Some(xlsx_model::BorderEdge {
                style: xlsx_model::BorderStyle::Thin,
                color: Some(xlsx_model::Color::Indexed(0)),
            }),
            ..Default::default()
        },
        ..Default::default()
    };
    let style = model.styles.intern_cell_format(&format).unwrap();
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            style,
            ..Cell::default()
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model_collaborative(model.clone(), 11).unwrap();
    let mut peer = Workbook::from_model_collaborative(model, 12).unwrap();
    let before = peer.encode_state_vector_v1();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "2", CalculationOptions::default())
        .unwrap();
    peer.apply_update_v1(
        &workbook.encode_diff_v1(&before).unwrap(),
        CalculationOptions::default(),
    )
    .unwrap();
    assert_eq!(workbook.model(), peer.model());
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    for workbook in [&workbook, &peer, &saved] {
        let selection = workbook
            .selection_formatting(SheetId(0), CellRange::new(cell("A1"), cell("A1")))
            .unwrap();
        assert_eq!(selection.fill_color.as_deref(), Some("#5e88b1"));
        assert_eq!(selection.text_color.as_deref(), Some("#99cc00"));
        assert_eq!(selection.border_color.as_deref(), Some("#123456"));
        let list = workbook
            .display_list(&Viewport {
                x: 0.0,
                y: 0.0,
                width: 200.0,
                height: 100.0,
            })
            .unwrap();
        assert!(
            list.commands
                .iter()
                .any(|cmd| matches!(cmd, DrawCmd::FillRect { color, .. } if &**color == "#5e88b1"))
        );
        assert!(list.commands.iter().any(|cmd| matches!(cmd, DrawCmd::Text { text, color, .. } if &**text == "2" && &**color == "#99cc00")));
        assert!(
            list.commands
                .iter()
                .any(|cmd| matches!(cmd, DrawCmd::Line { color, .. } if &**color == "#123456"))
        );
        assert_eq!(workbook.model().styles.cell_format(style), format);
    }
}

#[test]
fn saving_rejects_invalid_palette_colors_from_model_json() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut json = serde_json::to_value(&model.styles).unwrap();
    json["indexed_colors"] = serde_json::json!(["#123456", "#GGGGGG"]);
    model.styles = serde_json::from_value(json).unwrap();
    let workbook = Workbook::from_model(model).unwrap();
    assert!(
        workbook
            .save()
            .unwrap_err()
            .to_string()
            .contains("indexed palette color at index 1")
    );
}

#[test]
fn dxf_plain_open_save_and_current_state_skip_legacy_style_reading() {
    let source = dxf_count_source(1);
    let before = xlsx_parse::legacy_style_reads();
    let plain = Workbook::open(&source).unwrap();
    let saved = plain.save().unwrap();
    Workbook::open_for_read(&saved).unwrap();
    let mut replica = Workbook::open_collaborative(&source, 902).unwrap();
    assert_eq!(xlsx_parse::legacy_style_reads(), before);
    let peer = Workbook::open_collaborative(&source, 903).unwrap();
    replica
        .apply_update_v1(
            &peer.encode_state_as_update_v1(),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(xlsx_parse::legacy_style_reads(), before);
}

fn dxf_count_source(count: usize) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.cell_xfs.push(xlsx_model::Xf::default());
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let dxfs = r#"<dxf><numFmt numFmtId="14" formatCode="0%"/></dxf>"#.repeat(count);
    let styles = format!("<styleSheet><dxfs>{dxfs}</dxfs></styleSheet>");
    set_test_part(&mut parts, "xl/styles.xml", styles.into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn dxf_entries_over_legacy_style_cap_still_open() {
    let source = dxf_count_source(xlsx_parse::MAX_STYLE_ENTRIES + 1);
    Workbook::open(&source).unwrap();
    Workbook::open_collaborative(&source, 902).unwrap();
}

#[test]
fn dxf_projection_is_bounded_without_truncating_source_entries() {
    let count = xlsx_parse::MAX_STYLE_ENTRIES + 17;
    let source = dxf_count_source(count);
    let mut workbook = Workbook::open(&source).unwrap();
    assert_eq!(
        workbook.model().styles.dxfs.len(),
        xlsx_parse::MAX_STYLE_ENTRIES
    );
    let saved = workbook.save().unwrap();
    let original = ooxml_opc::unzip_parts(&source).unwrap();
    let restored = ooxml_opc::unzip_parts(&saved).unwrap();
    let styles = |parts: &[(String, Vec<u8>)]| {
        parts
            .iter()
            .find(|(name, _)| name == "xl/styles.xml")
            .unwrap()
            .1
            .clone()
    };
    assert_eq!(styles(&restored), styles(&original));
    assert_eq!(
        std::str::from_utf8(&styles(&restored))
            .unwrap()
            .matches("<dxf>")
            .count(),
        count
    );
    workbook
        .apply_ops(
            vec![Op::AddConditionalFormat {
                sheet: SheetId(0),
                range: CellRange::parse_a1("A1:A5").unwrap(),
                kind: "expression".into(),
                operator: None,
                formulas: vec!["A1>0".into()],
                format: xlsx_model::DifferentialFormat {
                    bold: Some(true),
                    ..Default::default()
                },
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    let sheet = &saved
        .iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap()
        .1;
    assert!(
        std::str::from_utf8(sheet)
            .unwrap()
            .contains(&format!("dxfId=\"{count}\""))
    );
    assert!(
        std::str::from_utf8(&styles(&saved))
            .unwrap()
            .contains(&format!("count=\"{}\"", count + 1))
    );
    let collaborative = Workbook::open_collaborative(&source, 904).unwrap();
    assert_eq!(
        collaborative.model().styles.dxfs.len(),
        xlsx_parse::MAX_STYLE_ENTRIES
    );
}

#[test]
fn dxf_legacy_style_cap_preserves_fingerprint_mismatch() {
    let source = dxf_count_source(xlsx_parse::MAX_STYLE_ENTRIES + 1);
    let mut replica = Workbook::open_collaborative(&source, 902).unwrap();
    let mut other = WorkbookModel::default();
    other.sheets.push(Sheet::new("Different"));
    let peer = Workbook::from_model_collaborative(other, 903).unwrap();
    let before = replica.model().clone();
    let reads = xlsx_parse::legacy_style_reads();
    let error = replica
        .apply_update_v1(
            &peer.encode_state_as_update_v1(),
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(error.to_string().contains("base fingerprint"), "{error}");
    assert_eq!(xlsx_parse::legacy_style_reads(), reads + 1);
    assert_eq!(replica.model(), &before);
}

#[test]
fn persisted_dxf_base_fingerprints_keep_pre_filter_pool_readings() {
    for flags in [
        "",
        r#"applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1""#,
    ] {
        let mut model = WorkbookModel::default();
        model.sheets.push(Sheet::new("Data"));
        model.styles.cell_xfs.push(xlsx_model::Xf::default());
        let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let prefix = r#"<numFmts><numFmt numFmtId="164" formatCode="0.000"/></numFmts>"#;
        let fonts = "<font/><font><b/></font>";
        let fills = r#"<fill/><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>"#;
        let borders = r#"<border/><border><left style="thin"/></border>"#;
        let xf = format!(r#"<xf numFmtId="164" fontId="0" fillId="0" borderId="0" {flags}/>"#);
        let extension_xf = format!(r#"<xf numFmtId="164" fontId="0" {flags}/>"#);
        let legacy_projection = format!(
            r#"<styleSheet><numFmts><numFmt numFmtId="164" formatCode="0.000"/><numFmt numFmtId="166" formatCode="0%"/><numFmt numFmtId="165" formatCode="@"/></numFmts><fonts>{fonts}</fonts><fills>{fills}</fills><borders>{borders}</borders><cellXfs>{xf}{extension_xf}</cellXfs></styleSheet>"#
        );
        set_test_part(&mut parts, "xl/styles.xml", legacy_projection.into_bytes());
        let pre_fix = xlsx_parse::parse_workbook(&parts).unwrap();
        let legacy = Workbook::from_model_collaborative(pre_fix, 901).unwrap();
        let state = legacy.encode_state_as_update_v1();
        let source_xml = format!(
            r#"<styleSheet>{prefix}<fonts><font/></fonts><dxfs><dxf><font><b/></font></dxf></dxfs><fills><fill/></fills><extLst><ext><fills><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills></ext></extLst><borders><border/></borders><dxfs><dxf><border><left style="thin"/></border></dxf></dxfs><cellXfs>{xf}</cellXfs><dxfs><dxf><numFmt numFmtId="166" formatCode="0%"/></dxf></dxfs><extLst><ext><numFmt numFmtId="165" formatCode="@"/><cellXfs>{extension_xf}</cellXfs></ext></extLst></styleSheet>"#
        );
        set_test_part(&mut parts, "xl/styles.xml", source_xml.into_bytes());
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut restored = Workbook::open_collaborative(&source, 902).unwrap();
        restored
            .apply_update_v1(&state, CalculationOptions::default())
            .unwrap();
        assert_eq!(restored.model().styles.num_fmts, [(164, "0.000".into())]);
        assert_eq!(restored.model().styles.fonts.len(), 1);
        assert_eq!(restored.model().styles.fills.len(), 1);
        assert_eq!(restored.model().styles.borders.len(), 1);
        set_test_part(&mut parts, "xl/worksheets/sheet1.xml", br#"<worksheet><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>"#.to_vec());
        let different = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut different = Workbook::open_collaborative(&different, 903).unwrap();
        let before = different.model().clone();
        let error = different
            .apply_update_v1(&state, CalculationOptions::default())
            .unwrap_err();
        assert!(error.to_string().contains("base fingerprint"), "{error}");
        assert_eq!(different.model(), &before);
    }
}

#[test]
fn restored_legacy_snapshots_publish_the_current_palette_identity() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let legacy = Workbook::from_model_collaborative(model.clone(), 11).unwrap();
    model.styles.indexed_colors = vec!["#123456".into(); 64];
    let mut restored = Workbook::from_model_collaborative(model.clone(), 12).unwrap();
    restored
        .apply_update_v1(
            &legacy.encode_state_as_update_v1(),
            CalculationOptions::default(),
        )
        .unwrap();
    restored
        .edit_cell(SheetId(0), cell("A1"), "42", CalculationOptions::default())
        .unwrap();
    let snapshot = restored.encode_state_as_update_v1();
    let mut same_palette = Workbook::from_model_collaborative(model.clone(), 13).unwrap();
    same_palette
        .apply_update_v1(&snapshot, CalculationOptions::default())
        .unwrap();
    assert_eq!(
        same_palette.cell(SheetId(0), cell("A1")).unwrap().input,
        "42"
    );
    model.styles.indexed_colors.fill("#abcdef".into());
    let mut different_palette = Workbook::from_model_collaborative(model.clone(), 14).unwrap();
    assert!(matches!(
        different_palette.apply_update_v1(&snapshot, CalculationOptions::default()),
        Err(Error::CollaborativeState(_))
    ));
    assert_eq!(different_palette.model(), &model);
}

fn sample_parts() -> Vec<(String, Vec<u8>)> {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 10.0 },
            style: Some(0),
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("A2"),
        Cell {
            value: CellValue::Number { value: 5.0 },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        Cell {
            value: CellValue::Number { value: 999.0 },
            formula: Some("SUM(A1:A2)".into()),
            ..Cell::default()
        },
    );
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs.push(Default::default());
    model.sheets.push(sheet);
    model.sheets.push(Sheet::new("Empty"));
    xlsx_parse::serialize_workbook(&model).unwrap()
}

fn sample_xlsx() -> Vec<u8> {
    ooxml_opc::rezip_parts(&sample_parts()).unwrap()
}

fn preservation_fixture_parts() -> Vec<(String, Vec<u8>)> {
    let mut model = WorkbookModel::default();
    model.shared_strings.push("original".to_owned());
    model.styles.cell_xfs.push(Default::default());
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Text {
                value: "original".to_owned(),
            },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B2"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    model.sheets.push(sheet);
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();

    set_test_part(
        &mut parts,
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Data" sheetId="7" r:id="rId1"/></sheets><definedNames><definedName name="NamedCell">Data!$A$1</definedName></definedNames><calcPr calcId="191029"/></workbook>"#.to_vec(),
    );
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><tabColor rgb="FF4472C4"/></sheetPr><dimension ref="A1:B2"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="B2"><v>1</v></c></row></sheetData><autoFilter ref="A1:B2"/><conditionalFormatting sqref="B2"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="B2"><formula1>0</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B2" r:id="rIdHyperlink"/></hyperlinks><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup orientation="landscape"/><drawing r:id="rIdDrawing"/><legacyDrawing r:id="rIdVml"/><tableParts count="1"><tablePart r:id="rIdTable"/></tableParts></worksheet>"#.to_vec(),
    );
    set_test_part(
        &mut parts,
        "xl/sharedStrings.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><r><rPr><b/></rPr><t>orig</t></r><r><rPr><i/></rPr><t>inal</t></r><phoneticPr fontId="1"/></si><extLst><ext uri="{A68B0E0A-4E93-46C8-A4A4-57E4A6A3B123}"/></extLst></sst>"#.to_vec(),
    );
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/><Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/><Relationship Id="rIdVml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rIdHyperlink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid" TargetMode="External"/></Relationships>"#.to_vec(),
    ));
    parts.extend([
        (
            "xl/drawings/drawing1.xml".to_owned(),
            br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:row>2</xdr:row></xdr:to><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#.to_vec(),
        ),
        (
            "xl/tables/table1.xml".to_owned(),
            br#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Value"/></tableColumns></table>"#.to_vec(),
        ),
        (
            "xl/comments1.xml".to_owned(),
            br#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>BetterOffice</author></authors><commentList><comment ref="B2" authorId="0"><text><t>keep me</t></text></comment></commentList></comments>"#.to_vec(),
        ),
        (
            "xl/drawings/vmlDrawing1.vml".to_owned(),
            br#"<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="_x0000_s1025"/></xml>"#.to_vec(),
        ),
        (
            "xl/calcChain.xml".to_owned(),
            br#"<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B2" i="1"/></calcChain>"#.to_vec(),
        ),
        (
            "xl/externalLinks/externalLink1.xml".to_owned(),
            br#"<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook/></externalLink>"#.to_vec(),
        ),
        (
            "docProps/core.xml".to_owned(),
            br#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:revision>9</cp:revision></cp:coreProperties>"#.to_vec(),
        ),
        (
            "customXml/item1.xml".to_owned(),
            br#"<custom fidelity="byte-identical">payload</custom>"#.to_vec(),
        ),
    ]);

    let workbook_rels = test_part_text(&parts, "xl/_rels/workbook.xml.rels")
        .replace(
            "</Relationships>",
            r#"<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/><Relationship Id="rId12" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>"#,
        );
    set_test_part(
        &mut parts,
        "xl/_rels/workbook.xml.rels",
        workbook_rels.into_bytes(),
    );
    let root_rels = test_part_text(&parts, "_rels/.rels").replace(
        "</Relationships>",
        r#"<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>"#,
    );
    set_test_part(&mut parts, "_rels/.rels", root_rels.into_bytes());
    let content_types = test_part_text(&parts, "[Content_Types].xml")
        .replacen(
            "<Override",
            r#"<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override"#,
            1,
        )
        .replace(
            "</Types>",
            r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#,
        );
    set_test_part(
        &mut parts,
        "[Content_Types].xml",
        content_types.into_bytes(),
    );
    let styles = test_part_text(&parts, "xl/styles.xml").replace(
        "</styleSheet>",
        r#"<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></dxf></dxfs><tableStyles count="0" defaultTableStyle="TableStyleMedium2"/></styleSheet>"#,
    );
    set_test_part(&mut parts, "xl/styles.xml", styles.into_bytes());
    parts
}

fn preservation_fixture() -> Vec<u8> {
    ooxml_opc::rezip_parts(&preservation_fixture_parts()).unwrap()
}

fn non_worksheet_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.sheets.push(Sheet::new("Chart"));
    model.sheets.push(Sheet::new("Dialog"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    rename_test_part(
        &mut parts,
        "xl/worksheets/sheet2.xml",
        "xl/chartsheets/sheet1.xml",
    );
    rename_test_part(
        &mut parts,
        "xl/worksheets/sheet3.xml",
        "xl/dialogsheets/sheet1.xml",
    );
    set_test_part(
        &mut parts,
        "xl/chartsheets/sheet1.xml",
        br#"<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>"#.to_vec(),
    );
    set_test_part(
        &mut parts,
        "xl/dialogsheets/sheet1.xml",
        br#"<dialogsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews></dialogsheet>"#.to_vec(),
    );
    set_test_part(
        &mut parts,
        "xl/_rels/workbook.xml.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet" Target="dialogsheets/sheet1.xml"/></Relationships>"#.to_vec(),
    );
    set_test_part(
        &mut parts,
        "[Content_Types].xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/><Override PartName="/xl/dialogsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml"/></Types>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn strict_prefixed_fixture() -> Vec<u8> {
    let strict_main = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    let strict_rel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.ms-excel.worksheet+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{strict_rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
            )
            .into_bytes(),
        ),
        (
            "xl/workbook.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><s:workbook xmlns:s="{strict_main}" xmlns:rel="{strict_rel}"><s:sheets><s:sheet name="Data" sheetId="1" rel:id="rId1"/></s:sheets><s:definedNames><s:definedName name="StrictName">Data!$A$1</s:definedName></s:definedNames></s:workbook>"#
            )
            .into_bytes(),
        ),
        (
            "xl/_rels/workbook.xml.rels".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{strict_rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
            )
            .into_bytes(),
        ),
        (
            "xl/worksheets/sheet1.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><s:worksheet xmlns:s="{strict_main}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:fixture-extension" mc:Ignorable="x"><x:sheetData marker="keep"/><mc:AlternateContent><mc:Choice Requires="s"><s:sheetPr/></mc:Choice><mc:Fallback><s:sheetPr/></mc:Fallback></mc:AlternateContent><s:sheetData><s:row r="1"><s:c r="A1"><s:v>1</s:v></s:c></s:row></s:sheetData></s:worksheet>"#
            )
            .into_bytes(),
        ),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn defined_names_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.sheets.push(Sheet::new("Middle"));
    model.sheets.push(Sheet::new("Tail"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Middle" sheetId="2" r:id="rId2"/><sheet name="Tail" sheetId="3" r:id="rId3"/></sheets><definedNames><definedName name="GlobalData">Data!$A$1</definedName><definedName name="AmbiguousData">Data</definedName><definedName name="GlobalMiddle">Middle!$A$1</definedName><definedName name="LocalData" localSheetId="0">Data!$A$1</definedName><definedName name="LocalMiddle" localSheetId="1">Middle!$A$1</definedName><definedName name="LocalTail" localSheetId="2">Tail!$A$1</definedName><definedName name="Unrelated">42</definedName></definedNames></workbook>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Two `<si>` entries reading `Total`, one plain and one bold, with a cell on
/// each. Text alone cannot tell them apart, so only the recorded index keeps
/// each cell on its own run formatting.
fn ambiguous_shared_string_fixture() -> Vec<u8> {
    let mut model = WorkbookModel {
        shared_strings: vec!["Total".to_owned(), "Total".to_owned()],
        ..WorkbookModel::default()
    };
    let mut sheet = Sheet::new("Data");
    for address in ["B2", "D2"] {
        sheet.set_cell(
            cell(address),
            Cell {
                value: CellValue::Text {
                    value: "Total".to_owned(),
                },
                ..Cell::default()
            },
        );
    }
    model.sheets.push(sheet);
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/sharedStrings.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>Total</t></si><si><r><rPr><b/></rPr><t>Total</t></r></si></sst>"#.to_vec(),
    );
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="B2" t="s"><v>0</v></c><c r="D2" t="s"><v>1</v></c></row></sheetData></worksheet>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn saved_sheet_text(workbook: &Workbook) -> String {
    String::from_utf8(package_map(&workbook.save().unwrap())["xl/worksheets/sheet1.xml"].clone())
        .unwrap()
}

/// A first sheet carrying every row, column and cell attribute and child the
/// model does not represent, beside a plain second sheet.
fn markup_round_trip_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.sheets.push(Sheet::new("Other"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="12" customWidth="1" style="1" outlineLevel="1"/><col min="3" max="3" width="9" hidden="1"/></cols><sheetData><row r="1" spans="1:3" s="1" customFormat="1" ht="20" customHeight="1" x14ac:dyDescent="0.25" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"><c r="A1" cm="1" vm="2"><v>1</v></c><c r="B1" t="inlineStr" ph="1"><is><r><rPr><b/></rPr><t>Rich</t></r></is></c><c r="C1"><v>3</v><extLst><ext uri="{cell}"><x:marker xmlns:x="urn:fixture-extension"/></ext></extLst></c></row><row r="2" hidden="1" outlineLevel="1"><c r="A2"><v>4</v></c><extLst><ext uri="{row}"/></extLst></row></sheetData></worksheet>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn edited_sheet_keeps_unmodeled_row_column_and_cell_markup() {
    let original = markup_round_trip_fixture();
    let before = package_map(&original);
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .edit_cell(SheetId(0), cell("C1"), "30", CalculationOptions::default())
        .unwrap();
    let saved = workbook.save().unwrap();
    let after = package_map(&saved);
    let sheet = String::from_utf8(after["xl/worksheets/sheet1.xml"].clone()).unwrap();
    assert!(
        sheet.contains(
            r#"<col min="1" max="1" width="12" customWidth="1" style="1" outlineLevel="1"/>"#
        ),
        "{sheet}"
    );
    assert!(
        sheet.contains(r#"<col min="3" max="3" width="9" hidden="1"/>"#),
        "{sheet}"
    );
    assert!(
        sheet.contains(r#"<row r="1" spans="1:3" s="1" customFormat="1""#),
        "{sheet}"
    );
    assert!(sheet.contains(r#"x14ac:dyDescent="0.25""#), "{sheet}");
    assert!(
        sheet.contains(r#"<c r="A1" cm="1" vm="2"><v>1</v></c>"#),
        "{sheet}"
    );
    assert!(
        sheet.contains(
            r#"<c r="B1" t="inlineStr" ph="1"><is><r><rPr><b/></rPr><t>Rich</t></r></is></c>"#
        ),
        "{sheet}"
    );
    assert!(sheet.contains(r#"<c r="C1"><v>30</v></c>"#), "{sheet}");
    assert!(
        sheet.contains(
            r#"<row r="2" hidden="1" outlineLevel="1"><c r="A2"><v>4</v></c><extLst><ext uri="{row}"/></extLst></row>"#
        ),
        "{sheet}"
    );
    assert_eq!(
        after["xl/worksheets/sheet2.xml"],
        before["xl/worksheets/sheet2.xml"]
    );

    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        reopened
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("C1"))
            .unwrap()
            .value,
        CellValue::Number { value: 30.0 }
    );
}

#[test]
fn overlapping_column_declarations_keep_source_order_on_unrelated_edit() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="2" max="3" width="20" customWidth="1"/><col min="1" max="2" width="10" customWidth="1" hidden="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#.to_vec(),
    );
    let original = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&original).unwrap();
    let before = workbook
        .model()
        .sheet(SheetId(0))
        .unwrap()
        .col_widths
        .clone();
    assert_eq!(before.get(&0), Some(&0.0));
    assert_eq!(before.get(&1), Some(&0.0));
    assert_eq!(before.get(&2), Some(&20.0));
    workbook
        .edit_cell(SheetId(0), cell("D1"), "7", CalculationOptions::default())
        .unwrap();
    let saved = workbook.save().unwrap();
    let sheet = String::from_utf8(package_map(&saved)["xl/worksheets/sheet1.xml"].clone()).unwrap();
    assert!(
        sheet.find(r#"min="2""#).unwrap() < sheet.find(r#"min="1""#).unwrap(),
        "{sheet}"
    );
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        reopened.model().sheet(SheetId(0)).unwrap().col_widths,
        before
    );
}

#[test]
fn prefixed_sheet_binds_generated_cells_to_the_sheet_namespace() {
    let original = strict_prefixed_fixture();
    let strict_main = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("A1"),
            "=1+2",
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("B2"),
            "hello",
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .apply_ops(
            vec![Op::SetColWidth {
                sheet: SheetId(0),
                col: 2,
                width: Some(20.0),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let sheet = String::from_utf8(package_map(&saved)["xl/worksheets/sheet1.xml"].clone()).unwrap();
    assert!(
        sheet.contains(&format!(r#"<s:sheetData xmlns="{strict_main}">"#)),
        "{sheet}"
    );
    assert!(
        sheet.contains(r#"<c r="A1"><f>1+2</f><v>3</v></c>"#),
        "{sheet}"
    );
    assert!(
        sheet.contains(
            r#"<row r="2"><c r="B2" t="inlineStr"><is><t xml:space="preserve">hello</t></is></c></row>"#
        ),
        "{sheet}"
    );
    assert!(
        sheet.contains(&format!(r#"<cols xmlns="{strict_main}"><col min="3""#)),
        "{sheet}"
    );
    let reopened = Workbook::open(&saved).unwrap();
    let sheet_model = reopened.model().sheet(SheetId(0)).unwrap().clone();
    assert_eq!(
        sheet_model.cell(cell("A1")).unwrap().formula.as_deref(),
        Some("1+2")
    );
    assert_eq!(
        sheet_model.cell(cell("B2")).unwrap().value,
        CellValue::Text {
            value: "hello".to_owned()
        }
    );
    assert_eq!(sheet_model.col_widths.get(&2), Some(&20.0));
}

#[test]
fn row_insert_carries_preserved_markup_to_shifted_rows() {
    let original = markup_round_trip_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let sheet = saved_sheet_text(&workbook);
    assert!(!sheet.contains(r#"<row r="1""#), "{sheet}");
    assert!(
        sheet.contains(r#"<row r="2" spans="1:3" s="1" customFormat="1""#),
        "{sheet}"
    );
    assert!(
        sheet.contains(r#"<c r="A2" cm="1" vm="2"><v>1</v></c>"#),
        "{sheet}"
    );
    assert!(
        sheet.contains(
            r#"<c r="C2"><v>3</v><extLst><ext uri="{cell}"><x:marker xmlns:x="urn:fixture-extension"/></ext></extLst></c>"#
        ),
        "{sheet}"
    );
    assert!(
        sheet.contains(
            r#"<row r="3" hidden="1" outlineLevel="1"><c r="A3"><v>4</v></c><extLst><ext uri="{row}"/></extLst></row>"#
        ),
        "{sheet}"
    );
    assert!(
        sheet.contains(
            r#"<col min="1" max="1" width="12" customWidth="1" style="1" outlineLevel="1"/>"#
        ),
        "{sheet}"
    );
    Workbook::open(&workbook.save().unwrap()).unwrap();
}

fn set_test_part(parts: &mut [(String, Vec<u8>)], path: &str, bytes: Vec<u8>) {
    parts.iter_mut().find(|(name, _)| name == path).unwrap().1 = bytes;
}

fn rename_test_part(parts: &mut [(String, Vec<u8>)], from: &str, to: &str) {
    parts.iter_mut().find(|(name, _)| name == from).unwrap().0 = to.to_owned();
}

fn test_part_text(parts: &[(String, Vec<u8>)], path: &str) -> String {
    String::from_utf8(
        parts
            .iter()
            .find(|(name, _)| name == path)
            .unwrap()
            .1
            .clone(),
    )
    .unwrap()
}

fn package_map(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn overlapping_merge_parts() -> Vec<(String, Vec<u8>)> {
    let workbook =
        r#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let rels = r#"<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let worksheet = r#"<worksheet><sheetData/><mergeCells count="5"><mergeCell ref="A1:B2"/><mergeCell ref="B2:C3"/><mergeCell ref="C3:D4"/><mergeCell ref="D4:E5"/><mergeCell ref="F1:G1"/></mergeCells></worksheet>"#;
    vec![
        ("xl/workbook.xml".to_string(), workbook.as_bytes().to_vec()),
        (
            "xl/_rels/workbook.xml.rels".to_string(),
            rels.as_bytes().to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".to_string(),
            worksheet.as_bytes().to_vec(),
        ),
    ]
}

fn table_package() -> Vec<u8> {
    let workbook =
        r#"<workbook><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let rels = r#"<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let worksheet = r#"<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Amount</t></is></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row><row r="5"><c r="C5"><f>SUM(Sales[Amount])</f></c></row></sheetData></worksheet>"#;
    let sheet_rels = r#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="/xl/tables/table1.xml"/></Relationships>"#;
    let table = r#"<table id="1" displayName="Sales" ref="A1:A3"><tableColumns count="1"><tableColumn id="1" name="Amount"/></tableColumns></table>"#;
    ooxml_opc::rezip_parts(&[
        ("xl/workbook.xml".to_string(), workbook.as_bytes().to_vec()),
        (
            "xl/_rels/workbook.xml.rels".to_string(),
            rels.as_bytes().to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".to_string(),
            worksheet.as_bytes().to_vec(),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".to_string(),
            sheet_rels.as_bytes().to_vec(),
        ),
        (
            "xl/tables/table1.xml".to_string(),
            table.as_bytes().to_vec(),
        ),
    ])
    .unwrap()
}

/// The live model is the shared-state projection, so a table only reaches the
/// evaluator if the projection carries it.
#[test]
fn structured_references_survive_the_shared_state_projection() {
    let bytes = table_package();
    for workbook in [
        Workbook::open_recalculated(&bytes, CalculationOptions::default()).unwrap(),
        Workbook::open_collaborative_recalculated(&bytes, 7, CalculationOptions::default())
            .unwrap(),
    ] {
        assert_eq!(
            workbook.model().tables.len(),
            1,
            "the projection dropped the table"
        );
        assert_eq!(
            workbook
                .model()
                .sheet(SheetId(0))
                .unwrap()
                .cell(cell("C5"))
                .unwrap()
                .value,
            CellValue::Number { value: 5.0 }
        );
    }
}

/// A structural edit moves the table's rectangle, which no save rewrites yet,
/// so the edit is refused rather than stranding the reference.
#[test]
fn a_row_insert_is_refused_while_a_formula_reads_a_table() {
    let mut workbook = Workbook::open(&table_package()).unwrap();
    let error = workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(error, Error::Operation(_)), "{error:?}");
    assert_eq!(
        workbook.model().sheets[0].cell(cell("A2")).unwrap().value,
        CellValue::Number { value: 2.0 }
    );
}

#[test]
fn open_and_recalculation_are_explicit() {
    let cached = Workbook::open(&sample_xlsx()).unwrap();
    assert_eq!(
        cached
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("B1"))
            .unwrap()
            .value,
        CellValue::Number { value: 999.0 }
    );

    let calculated =
        Workbook::open_recalculated(&sample_xlsx(), CalculationOptions::default()).unwrap();
    assert_eq!(
        calculated
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("B1"))
            .unwrap()
            .value,
        CellValue::Number { value: 15.0 }
    );

    let mut read_only = Workbook::open_for_read(&sample_xlsx()).unwrap();
    let result = read_only
        .edit_cell(SheetId(0), cell("A1"), "20", CalculationOptions::default())
        .unwrap();
    assert_eq!(result.changed[0].cell, cell("B1"));
}

#[test]
fn defined_names_survive_the_facade_and_drive_incremental_recalculation() {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 4.0 },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        Cell {
            value: CellValue::Number { value: 99.0 },
            formula: Some("A1*Rate".into()),
            style: None,
        },
    );
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    model.defined_names.push(DefinedName {
        name: "Rate".into(),
        formula: "2".into(),
        local_sheet: None,
        hidden: false,
    });

    let mut workbook = Workbook::from_model(model).unwrap();
    workbook.recalculate_all(CalculationOptions::default());
    assert_eq!(
        workbook
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("B1"))
            .unwrap()
            .value,
        CellValue::Number { value: 8.0 }
    );
    let result = workbook
        .edit_cell(SheetId(0), cell("A1"), "5", CalculationOptions::default())
        .unwrap();
    assert_eq!(result.changed[0].cell, cell("B1"));
    assert_eq!(
        workbook
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("B1"))
            .unwrap()
            .value,
        CellValue::Number { value: 10.0 }
    );

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.model().defined_names,
        workbook.model().defined_names
    );
}

#[test]
fn structural_edits_rewrite_defined_names_through_save_and_undo() {
    let original = defined_names_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    let before = workbook.model().defined_names.clone();

    workbook
        .apply_ops(
            vec![
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 2,
                },
                Op::InsertCols {
                    sheet: SheetId(0),
                    at: 0,
                    count: 1,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();

    let global = workbook
        .model()
        .defined_names
        .iter()
        .find(|defined| defined.name == "GlobalData")
        .unwrap();
    let local = workbook
        .model()
        .defined_names
        .iter()
        .find(|defined| defined.name == "LocalData")
        .unwrap();
    assert_eq!(global.formula, "Data!$B$3");
    assert_eq!(local.formula, "Data!$B$3");

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.model().defined_names,
        workbook.model().defined_names
    );

    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().defined_names, before);
}

/// A workbook whose names use the dynamic-range idiom: a whole-column
/// reference inside a call, and the range operator applied to `INDEX`. Neither
/// is anything the formula parser reads, and every row and column edit on the
/// sheet they name used to be refused because of it.
fn dynamic_range_names_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Rows">Data!$A$1:INDEX(Data!$A:$A,COUNTA(Data!$A:$A))</definedName><definedName name="Header">SUM(Data!$1:$1)</definedName><definedName name="Stranded">Data!#REF!</definedName></definedNames></workbook>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn structural_edits_rewrite_dynamic_range_names_through_save_and_undo() {
    let mut workbook = Workbook::open(&dynamic_range_names_fixture()).unwrap();
    let before = workbook.model().defined_names.clone();

    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 9998,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(workbook.model().defined_names, before);

    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();

    let formula = |name: &str| {
        workbook
            .model()
            .defined_names
            .iter()
            .find(|defined| defined.name == name)
            .unwrap()
            .formula
            .clone()
    };
    assert_eq!(
        formula("Rows"),
        "Data!$A$2:INDEX(Data!$A:$A,COUNTA(Data!$A:$A))"
    );
    assert_eq!(formula("Header"), "SUM(Data!$2:$2)");
    assert_eq!(formula("Stranded"), "Data!#REF!");

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.model().defined_names,
        workbook.model().defined_names
    );

    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().defined_names, before);
}

/// A workbook whose names use the reference operators the formula lexer has no
/// token for: the spill `#`, the implicit intersection `@`, and the range
/// operator carrying the whitespace and the second qualifier Excel allows.
fn reference_operator_names_fixture(defined_names: &str) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.sheets.push(Sheet::new("Sheet2"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let workbook_xml = test_part_text(&parts, "xl/workbook.xml").replace(
        "</workbook>",
        &format!("<definedNames>{defined_names}</definedNames></workbook>"),
    );
    set_test_part(&mut parts, "xl/workbook.xml", workbook_xml.into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn saved_workbook_xml(workbook: &mut Workbook) -> String {
    let saved = workbook.save().unwrap();
    String::from_utf8(package_map(&saved)["xl/workbook.xml"].clone()).unwrap()
}

#[test]
fn structural_edits_move_reference_operator_names_into_the_saved_workbook() {
    let mut workbook = Workbook::open(&reference_operator_names_fixture(
        r#"<definedName name="Spilled">SUM(Data!A1#)</definedName><definedName name="Picked">SUM(@Data!A1)</definedName><definedName name="Spaced">Data!A1: Data!B2</definedName>"#,
    ))
    .unwrap();

    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();

    let saved = saved_workbook_xml(&mut workbook);
    assert!(saved.contains(">SUM(Data!A2#)<"), "{saved}");
    assert!(saved.contains(">SUM(@Data!A2)<"), "{saved}");
    assert!(saved.contains(">Data!A2: Data!B3<"), "{saved}");
    assert_eq!(
        Workbook::open(&workbook.save().unwrap())
            .unwrap()
            .model()
            .defined_names,
        workbook.model().defined_names
    );
}

/// A range that loses its first row keeps its span; the endpoints used to be
/// clipped apart, stranding the near one on `#REF!` while the far one still
/// named a live cell.
#[test]
fn a_deletion_inside_a_spaced_range_name_clips_it_as_one_span() {
    let mut workbook = Workbook::open(&reference_operator_names_fixture(
        r#"<definedName name="Spaced">Data!A1: Data!B2</definedName>"#,
    ))
    .unwrap();

    workbook
        .apply_ops(
            vec![Op::DeleteRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();

    let saved = saved_workbook_xml(&mut workbook);
    assert!(saved.contains(">Data!A1: Data!B1<"), "{saved}");
}

/// `A1:Sheet2!B2` is the range operator applied to a cell, not a sheet span,
/// and the unqualified half of a workbook name binds to whichever sheet is
/// active — so the edit is refused rather than applied over a name that never
/// moved.
#[test]
fn structural_edits_refuse_a_range_endpoint_in_front_of_a_sheet_qualifier() {
    let mut workbook = Workbook::open(&reference_operator_names_fixture(
        r#"<definedName name="Mixed">A1:Sheet2!B2</definedName>"#,
    ))
    .unwrap();
    let before = workbook.model().clone();

    let error = workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();

    assert!(error.to_string().contains("cannot be safely rewritten"));
    assert_eq!(workbook.model(), &before);
}

#[test]
fn structural_edits_refuse_ambiguous_workbook_name_bindings() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.sheets.push(Sheet::new("Other"));
    model.defined_names.push(DefinedName {
        name: "Input".into(),
        formula: "$A$1".into(),
        local_sheet: None,
        hidden: false,
    });
    let mut workbook = Workbook::from_model(model).unwrap();
    let before = workbook.model().clone();

    let error = workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();

    assert!(error.to_string().contains("cannot be safely rewritten"));
    assert_eq!(workbook.model(), &before);
}

#[test]
fn frozen_panes_survive_the_facade_and_drive_the_initial_view() {
    let mut sheet = Sheet::new("Data");
    sheet.freeze_pane = Some(FreezePane::new(1, 1, cell("D5")));
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Text {
                value: "pinned".into(),
            },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("D5"),
        Cell {
            value: CellValue::Text {
                value: "body".into(),
            },
            ..Cell::default()
        },
    );
    let geometry = GridGeometry::new(&sheet, &Stylesheet::default());
    let expected_x = geometry.col_x(3) - geometry.col_x(1);
    let expected_y = geometry.row_y(4) - geometry.row_y(1);
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);

    let workbook = Workbook::from_model(model).unwrap();
    let info = workbook.sheet_info().unwrap();
    assert_eq!((info.frozen_rows, info.frozen_cols), (1, 1));
    assert_eq!(
        (info.initial_scroll_x, info.initial_scroll_y),
        (expected_x, expected_y)
    );
    let display = workbook
        .display_list(&Viewport {
            x: info.initial_scroll_x,
            y: info.initial_scroll_y,
            width: 300.0,
            height: 120.0,
        })
        .unwrap();
    assert_eq!(display.grid.col_indices.as_deref().unwrap()[..2], [0, 3]);
    assert_eq!(display.grid.row_indices.as_deref().unwrap()[..2], [0, 4]);

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.sheet(SheetId(0)).unwrap().freeze_pane,
        workbook.sheet(SheetId(0)).unwrap().freeze_pane
    );
}

#[test]
fn saved_sheet_view_drives_the_initial_scroll_without_panes() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let frozen = r#"<pane xSplit="1" ySplit="1" topLeftCell="D5" state="frozen"/>"#;
    let split = r#"<pane xSplit="1000" ySplit="1000" topLeftCell="D5" state="split"/>"#;
    for (attribute, pane, address, origin) in [
        (r#" topLeftCell="C40""#, "", "C40", "A1"),
        (r#" topLeftCell="C40""#, frozen, "D5", "B2"),
        (r#" topLeftCell="C40""#, split, "A1", "A1"),
        (r#" topLeftCell="A1""#, "", "A1", "A1"),
        (r#" topLeftCell="C0""#, "", "A1", "A1"),
        ("", "", "A1", "A1"),
    ] {
        set_test_part(&mut parts, "xl/worksheets/sheet1.xml", format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"{attribute}>{pane}</sheetView><sheetView workbookViewId="1" topLeftCell="E50"/></sheetViews><cols><col min="1" max="1" width="19" customWidth="1"/><col min="2" max="2" width="9" hidden="1"/></cols><sheetData><row r="1" ht="27" customHeight="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"/></sheetData></worksheet>"#
        ).into_bytes());
        let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let info = workbook.sheet_info().unwrap();
        let top_left = workbook.cell_rect(SheetId(0), cell(address)).unwrap();
        let origin = workbook.cell_rect(SheetId(0), cell(origin)).unwrap();
        assert_eq!(
            (info.initial_scroll_x, info.initial_scroll_y),
            (top_left.x - origin.x, top_left.y - origin.y),
            "{attribute} {pane}"
        );
    }
}

fn workbook_with_worksheet_body(body: &str) -> Workbook {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x="urn:test">{body}</worksheet>"#
        )
        .into_bytes(),
    );
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

#[test]
fn saved_scroll_ignores_sheet_views_outside_the_worksheet_views() {
    for body in [
        r#"<sheetData/><extLst><ext uri="urn:test"><x:sheetView topLeftCell="A40"/></ext></extLst>"#,
        r#"<sheetData/><extLst><ext uri="urn:test"><x:sheetViews><x:sheetView topLeftCell="A40"/></x:sheetViews></ext></extLst>"#,
        r#"<sheetViews><x:wrapper><x:sheetView topLeftCell="A40"/></x:wrapper></sheetViews><sheetData/>"#,
    ] {
        let workbook = workbook_with_worksheet_body(body);
        let info = workbook.sheet_info().unwrap();
        assert_eq!((info.initial_scroll_x, info.initial_scroll_y), (0.0, 0.0));
    }
}

#[test]
fn saved_scroll_ignores_a_prefixed_top_left_cell() {
    let workbook = workbook_with_worksheet_body(
        r#"<sheetViews><sheetView xmlns:x="urn:x" x:topLeftCell="C40"/></sheetViews><sheetData/>"#,
    );
    let info = workbook.sheet_info().unwrap();
    assert_eq!((info.initial_scroll_x, info.initial_scroll_y), (0.0, 0.0));
}

#[test]
fn saved_scroll_skips_hidden_tracks_and_falls_back_after_the_last_visible_track() {
    for (saved, visible) in [("C2", "C3"), ("C40", "C1"), ("B3", "C3"), ("D3", "A3")] {
        let body = format!(
            concat!(
                r#"<sheetViews><sheetView workbookViewId="0" topLeftCell="{}"/></sheetViews>"#,
                r#"<sheetFormatPr defaultRowHeight="15" zeroHeight="1" defaultColWidth="0"/>"#,
                r#"<cols><col min="1" max="1" width="10"/><col min="3" max="3" width="10"/></cols>"#,
                r#"<sheetData><row r="1" ht="15" customHeight="1"/><row r="3" ht="30" customHeight="1"/></sheetData>"#,
            ),
            saved
        );
        let workbook = workbook_with_worksheet_body(&body);
        let info = workbook.sheet_info().unwrap();
        let target = workbook.cell_rect(SheetId(0), cell(visible)).unwrap();
        assert_eq!(
            (info.initial_scroll_x, info.initial_scroll_y),
            (target.x, target.y),
            "{saved}"
        );
    }
}

#[test]
fn saved_scroll_expands_sheet_content_through_the_saved_cell() {
    let workbook = workbook_with_worksheet_body(concat!(
        r#"<sheetViews><sheetView workbookViewId="0" topLeftCell="D40"/></sheetViews>"#,
        r#"<cols><col min="4" max="4" width="19" customWidth="1"/></cols>"#,
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="40" ht="27" customHeight="1"/></sheetData>"#,
    ));
    let target = workbook.cell_rect(SheetId(0), cell("D40")).unwrap();
    let info = workbook.sheet_info().unwrap();
    assert!(info.content_width >= target.x + target.w);
    assert!(info.content_height >= target.y + target.h);
}

#[test]
fn sheet_view_reads_reuse_geometry_without_changing_the_workbook() {
    let mut frozen = Sheet::new("Frozen");
    frozen.freeze_pane = Some(FreezePane::new(2, 1, cell("D5")));
    frozen.col_widths.insert(0, 12.5);
    frozen.row_heights.insert(0, 33.0);
    frozen.set_cell(
        cell("D5"),
        Cell {
            value: CellValue::Text {
                value: "body".into(),
            },
            ..Cell::default()
        },
    );
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("First"));
    model.sheets.push(frozen);
    let geometry = GridGeometry::new(&model.sheets[1], &model.styles);
    let mut reference = Workbook::from_model(model.clone()).unwrap();
    let mut workbook = Workbook::from_model(model).unwrap();
    let saved = workbook.save().unwrap();
    let version = workbook.version();
    let active_info = workbook.sheet_info().unwrap();
    reference.set_active_sheet(SheetId(1)).unwrap();
    let info = workbook.sheet_info_for(SheetId(1)).unwrap();
    assert_eq!(info, reference.sheet_info().unwrap());
    assert_eq!((info.frozen_rows, info.frozen_cols), (2, 1));
    for at in [cell("A1"), cell("D5"), cell("XFD1048576")] {
        let rect = workbook.cell_rect(SheetId(1), at).unwrap();
        assert_eq!(rect.x, geometry.col_x(at.col));
        assert_eq!(rect.y, geometry.row_y(at.row));
        assert_eq!(rect.w, geometry.col_x(at.col + 1) - rect.x);
        assert_eq!(rect.h, geometry.row_y(at.row + 1) - rect.y);
    }
    assert!(workbook.sheet_info_for(SheetId(2)).is_err());
    assert!(
        workbook
            .cell_rect(SheetId(1), CellRef::new(MAX_ROWS, 0))
            .is_err()
    );
    assert_eq!(workbook.active_sheet(), SheetId(0));
    assert_eq!(workbook.sheet_info().unwrap(), active_info);
    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.save().unwrap(), saved);
    let before = workbook.cell_rect(SheetId(1), cell("D5")).unwrap();
    workbook
        .apply_ops(
            vec![Op::SetRowHeight {
                sheet: SheetId(1),
                row: 4,
                height: Some(60.0),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_ne!(workbook.version(), version);
    assert!(workbook.cell_rect(SheetId(1), cell("D5")).unwrap().h > before.h);
    assert!(workbook.sheet_info_for(SheetId(1)).unwrap().content_height > info.content_height);
    assert_eq!(workbook.active_sheet(), SheetId(0));
}

#[test]
fn hyperlinks_survive_the_facade_and_reach_the_display_list() {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("B2"),
        Cell {
            value: CellValue::Text {
                value: "Website".into(),
            },
            ..Cell::default()
        },
    );
    sheet.hyperlinks.push(Hyperlink {
        range: CellRange::parse_a1("B2:C2").unwrap(),
        external_target: Some("https://example.com".into()),
        location: None,
        tooltip: Some("Open site".into()),
        display: None,
    });
    sheet.hyperlinks.push(Hyperlink {
        range: CellRange::parse_a1("D4").unwrap(),
        external_target: None,
        location: Some("Data!A1".into()),
        tooltip: None,
        display: Some("Jump".into()),
    });
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);

    let workbook = Workbook::from_model(model).unwrap();
    let display = workbook
        .display_list(&Viewport {
            x: 0.0,
            y: 0.0,
            width: 400.0,
            height: 120.0,
        })
        .unwrap();
    assert_eq!(display.hyperlinks.len(), 2);
    assert_eq!(
        display.hyperlinks[0].external_target.as_deref(),
        Some("https://example.com")
    );
    assert!(display.commands.iter().any(|command| matches!(
        command,
        DrawCmd::Text {
            text,
            color,
            underline: true,
            ..
        } if &**text == "Website" && &**color == "#0563c1"
    )));
    let (x, y) = workbook
        .cell_scroll_position(SheetId(0), cell("D4"))
        .unwrap();
    assert!(x > 0.0 && y > 0.0);

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.sheet(SheetId(0)).unwrap().hyperlinks,
        workbook.sheet(SheetId(0)).unwrap().hyperlinks
    );
}

#[test]
fn combined_hyperlink_location_remaps_and_round_trips() {
    let mut source = Sheet::new("Source");
    source.hyperlinks.push(Hyperlink {
        range: CellRange::parse_a1("B2").unwrap(),
        external_target: Some("https://example.com/report".into()),
        location: Some("Target!A3".into()),
        tooltip: None,
        display: Some("Open report".into()),
    });
    let mut model = WorkbookModel::default();
    model.sheets.push(source);
    model.sheets.push(Sheet::new("Target"));
    let mut workbook = Workbook::from_model(model).unwrap();

    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(1),
                at: 1,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    let hyperlink = &reopened.sheet(SheetId(0)).unwrap().hyperlinks[0];
    assert_eq!(
        hyperlink.external_target.as_deref(),
        Some("https://example.com/report")
    );
    assert_eq!(hyperlink.location.as_deref(), Some("Target!A4"));
}

#[test]
fn renaming_a_sheet_rewrites_hash_prefixed_hyperlink_locations() {
    let mut source = Sheet::new("Source");
    let link = |range: &str, location: &str| Hyperlink {
        range: CellRange::parse_a1(range).unwrap(),
        external_target: None,
        location: Some(location.into()),
        tooltip: None,
        display: None,
    };
    source.hyperlinks.extend([
        link("A1", "#Target!A1"),
        link("A2", "Target!A2"),
        link("A3", "#'Target'!A3"),
        link("A4", "#MyRange"),
    ]);
    source.hyperlinks.push(Hyperlink {
        range: CellRange::parse_a1("A5").unwrap(),
        external_target: Some("https://example.com/report".into()),
        location: Some("#Target!A5".into()),
        tooltip: None,
        display: Some("Open report".into()),
    });
    let mut model = WorkbookModel::default();
    model.sheets.push(source);
    model.sheets.push(Sheet::new("Target"));
    let mut workbook = Workbook::from_model(model).unwrap();

    workbook
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(1),
                name: "My Sheet".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    let hyperlinks = &reopened.sheet(SheetId(0)).unwrap().hyperlinks;
    let locations: Vec<Option<&str>> = hyperlinks
        .iter()
        .map(|hyperlink| hyperlink.location.as_deref())
        .collect();
    assert_eq!(
        locations,
        vec![
            Some("#'My Sheet'!A1"),
            Some("'My Sheet'!A2"),
            Some("#'My Sheet'!A3"),
            Some("#MyRange"),
            Some("#'My Sheet'!A5"),
        ]
    );
    assert_eq!(
        hyperlinks[4].external_target.as_deref(),
        Some("https://example.com/report")
    );
}

/// Two sheets whose drawings both name one chart part, which the package
/// format permits. The chart's references are unqualified, so each sheet
/// resolves them against itself.
fn shared_chart_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("First"));
    model.sheets.push(Sheet::new("Second"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();

    for index in 1..=2 {
        let path = format!("xl/worksheets/sheet{index}.xml");
        let worksheet = test_part_text(&parts, &path).replace(
            "</worksheet>",
            r#"<drawing r:id="rIdDrawing"/></worksheet>"#,
        );
        set_test_part(&mut parts, &path, worksheet.into_bytes());
        parts.push((
            format!("xl/worksheets/_rels/sheet{index}.xml.rels"),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{index}.xml"/></Relationships>"#
            )
            .into_bytes(),
        ));
        parts.push((
            format!("xl/drawings/drawing{index}.xml"),
            br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#.to_vec(),
        ));
        parts.push((
            format!("xl/drawings/_rels/drawing{index}.xml.rels"),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#.to_vec(),
        ));
    }
    parts.push((
        "xl/charts/chart1.xml".to_owned(),
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>$A$1:$A$2</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_vec(),
    ));
    let content_types = test_part_text(&parts, "[Content_Types].xml").replace(
        "</Types>",
        r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#,
    );
    set_test_part(
        &mut parts,
        "[Content_Types].xml",
        content_types.into_bytes(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn shared_chart_formula(workbook: &Workbook, sheet: SheetId) -> String {
    workbook.model().sheet(sheet).unwrap().charts[0].refs[0]
        .formula
        .clone()
}

/// Inserting a row on one of two sheets that share a chart part would move only
/// that sheet's references, so the part could no longer carry both. The edit
/// is refused before it applies rather than accepted and left for the save to
/// refuse; edits that leave the shared references alone still go through.
#[test]
fn refuses_a_structural_edit_splitting_a_shared_chart_part_before_it_applies() {
    let mut workbook = Workbook::open(&shared_chart_fixture()).unwrap();
    assert_eq!(shared_chart_formula(&workbook, SheetId(0)), "$A$1:$A$2");
    assert_eq!(shared_chart_formula(&workbook, SheetId(1)), "$A$1:$A$2");
    let untouched = workbook.save().unwrap();
    let version = workbook.version();

    for op in [
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::InsertRows {
            sheet: SheetId(1),
            at: 0,
            count: 2,
        },
        Op::InsertCols {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
    ] {
        let error = workbook
            .apply_ops(vec![op.clone()], CalculationOptions::default())
            .unwrap_err();
        assert_eq!(
            error.to_string(),
            "xl/charts/chart1.xml references cells this edit would move, and it cannot be rewritten",
            "{op:?}"
        );
        assert_eq!(workbook.version(), version, "{op:?}");
        assert!(!workbook.can_undo(), "{op:?}");
        assert_eq!(shared_chart_formula(&workbook, SheetId(0)), "$A$1:$A$2");
        assert_eq!(shared_chart_formula(&workbook, SheetId(1)), "$A$1:$A$2");
        assert_eq!(workbook.save().unwrap(), untouched, "{op:?}");
    }

    workbook
        .edit_cell(SheetId(0), cell("A1"), "5", CalculationOptions::default())
        .unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 30,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .apply_ops(
            vec![
                Op::AddSheet {
                    index: 2,
                    name: "Plain".into(),
                },
                Op::InsertRows {
                    sheet: SheetId(2),
                    at: 0,
                    count: 1,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let before = package_map(&untouched);
    let after = package_map(&saved);
    assert_eq!(
        after.get("xl/charts/chart1.xml"),
        before.get("xl/charts/chart1.xml")
    );
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(shared_chart_formula(&reopened, SheetId(0)), "$A$1:$A$2");
    assert_eq!(shared_chart_formula(&reopened, SheetId(1)), "$A$1:$A$2");
    assert_eq!(
        reopened.model().sheets[0].cell(cell("A1")).unwrap().value,
        CellValue::Number { value: 5.0 }
    );
}

fn shared_chart_xml(saved: &[u8]) -> String {
    String::from_utf8(package_map(saved)["xl/charts/chart1.xml"].clone()).unwrap()
}

fn insert_above_both_shared_ranges() -> Vec<Op> {
    (0..2)
        .map(|sheet| Op::InsertRows {
            sheet: SheetId(sheet),
            at: 0,
            count: 1,
        })
        .collect()
}

/// Two sheets moving a shared part's unqualified references the same way
/// write the same references, but each rebuilds the cache from its own cells.
/// A value edit on one of them then makes the rebuilt caches differ. The part
/// takes the first sheet's, so the save cannot fail on what the cells read.
#[test]
fn a_value_edit_under_a_shared_chart_part_moved_on_both_sheets_saves() {
    let mut workbook = Workbook::open(&shared_chart_fixture()).unwrap();
    workbook
        .apply_ops(
            insert_above_both_shared_ranges(),
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .edit_cell(SheetId(0), cell("A2"), "5", CalculationOptions::default())
        .unwrap();

    let saved = workbook.save().unwrap();
    let chart = shared_chart_xml(&saved);
    assert!(
        chart.contains("<c:f>$A$2:$A$3</c:f>") && chart.contains("<c:v>5</c:v>"),
        "{chart}"
    );
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(shared_chart_formula(&reopened, SheetId(0)), "$A$2:$A$3");
    assert_eq!(shared_chart_formula(&reopened, SheetId(1)), "$A$2:$A$3");
}

/// The batch moves both references the same way and changes an input whose
/// formula lands under the shared range only once the batch recalculates. What
/// decides the edit reads no cell value, so the recalculated value cannot turn
/// an accepted batch into a failing save.
#[test]
fn a_recalculated_value_under_a_moved_shared_chart_part_saves() {
    let mut workbook = Workbook::open(&shared_chart_fixture()).unwrap();
    for (sheet, address, input) in [
        (0, "B1", "1"),
        (0, "A1", "=B1"),
        (0, "A2", "2"),
        (1, "A1", "1"),
        (1, "A2", "2"),
    ] {
        workbook
            .edit_cell(
                SheetId(sheet),
                cell(address),
                input,
                CalculationOptions::default(),
            )
            .unwrap();
    }
    workbook.save().unwrap();
    let mut ops = insert_above_both_shared_ranges();
    ops.push(Op::SetCell {
        sheet: SheetId(0),
        at: cell("B2"),
        cell: CellState {
            value: CellValue::Number { value: 9.0 },
            ..CellState::default()
        },
    });
    workbook
        .apply_ops(ops, CalculationOptions::default())
        .unwrap();
    assert_eq!(
        workbook.model().sheets[0].cell(cell("A2")).unwrap().value,
        CellValue::Number { value: 9.0 }
    );

    let saved = workbook.save().unwrap();
    let chart = shared_chart_xml(&saved);
    assert!(
        chart.contains("<c:f>$A$2:$A$3</c:f>") && chart.contains("<c:v>9</c:v>"),
        "{chart}"
    );
    Workbook::open(&saved).unwrap();
}

/// Seeded value edits on both sheets of a shared chart part, before and after
/// the part's references move on both: every save succeeds and reopens.
#[test]
fn value_edits_on_a_shared_chart_part_never_fail_the_save() {
    let mut state: u64 = 0x5eed_c4a7;
    let mut next = |bound: u64| {
        state = state
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        (state >> 33) % bound
    };
    let mut workbook = Workbook::open(&shared_chart_fixture()).unwrap();
    for step in 0..120 {
        if step == 40 {
            workbook
                .apply_ops(
                    insert_above_both_shared_ranges(),
                    CalculationOptions::default(),
                )
                .unwrap();
        }
        let sheet = SheetId(next(2) as u32);
        let at = CellRef::new(next(5) as u32, next(2) as u32);
        let input = match next(5) {
            0 => String::new(),
            1 => "text".to_owned(),
            2 => "=1/0".to_owned(),
            3 => format!("={}*2", next(100)),
            _ => format!("{}", next(1000)),
        };
        workbook
            .edit_cell(sheet, at, &input, CalculationOptions::default())
            .unwrap();
        if step % 8 == 7 {
            let saved = workbook
                .save()
                .unwrap_or_else(|error| panic!("step {step}: {error}"));
            Workbook::open(&saved).unwrap();
        }
    }
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(shared_chart_formula(&reopened, SheetId(0)), "$A$2:$A$3");
    assert_eq!(shared_chart_formula(&reopened, SheetId(1)), "$A$2:$A$3");
}

/// [`shared_chart_fixture`] with a string category cache, the kind whose
/// points carry cell text, beside its numeric values.
fn shared_string_chart_fixture() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&shared_chart_fixture()).unwrap();
    set_test_part(
        &mut parts,
        "xl/charts/chart1.xml",
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:cat><c:strRef><c:f>$A$1:$A$2</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>a</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>$B$1:$B$2</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// A control character in a cell under a shared part's reshaped string cache
/// cannot fail the save: only the first sheet's cache is rebuilt and written,
/// and a cache point carries a character xml cannot as `_xHHHH_`.
#[test]
fn a_control_character_under_a_reshaped_shared_chart_part_saves() {
    for (sheet, written) in [(1, false), (0, true)] {
        let mut workbook = Workbook::open(&shared_string_chart_fixture()).unwrap();
        workbook
            .apply_ops(
                (0..2)
                    .map(|sheet| Op::InsertRows {
                        sheet: SheetId(sheet),
                        at: 1,
                        count: 1,
                    })
                    .collect(),
                CalculationOptions::default(),
            )
            .unwrap();
        workbook
            .edit_cell(
                SheetId(sheet),
                cell("A1"),
                "=CHAR(1)",
                CalculationOptions::default(),
            )
            .unwrap();

        let saved = workbook
            .save()
            .unwrap_or_else(|error| panic!("CHAR(1) on sheet {sheet}: {error}"));
        let chart = shared_chart_xml(&saved);
        assert!(chart.contains("<c:f>$A$1:$A$3</c:f>"), "{chart}");
        assert_eq!(
            chart.contains("<c:v>_x0001_</c:v>"),
            written,
            "CHAR(1) on sheet {sheet}: {chart}"
        );
        assert!(!chart.contains('\u{1}'), "{chart}");
        let reopened = Workbook::open(&saved).unwrap();
        assert_eq!(
            reopened.model().sheets[1].charts[0].refs[0].formula,
            "$A$1:$A$3"
        );
    }
}

#[test]
fn edits_recalculate_render_and_round_trip() {
    let mut workbook =
        Workbook::open_recalculated(&sample_xlsx(), CalculationOptions::default()).unwrap();
    let result = workbook
        .edit_cell(SheetId(0), cell("A1"), "20", CalculationOptions::default())
        .unwrap();
    assert_eq!(result.changed.len(), 1);
    assert_eq!(result.changed[0].cell, cell("B1"));
    assert_eq!(
        workbook
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("A1"))
            .unwrap()
            .style,
        Some(0)
    );

    let display = workbook
        .display_list(&Viewport {
            x: 0.0,
            y: 0.0,
            width: 240.0,
            height: 120.0,
        })
        .unwrap();
    assert!(
        display
            .commands
            .iter()
            .any(|command| { matches!(command, DrawCmd::Text { text, .. } if &**text == "25") })
    );

    #[cfg(feature = "raster")]
    {
        let png = workbook
            .render_png(
                betteroffice_xlsx::PngTarget::Range {
                    sheet: SheetId(0),
                    range: betteroffice_xlsx::CellRange::parse_a1("A1:B2").unwrap(),
                },
                &RenderOptions::default(),
            )
            .unwrap();
        assert_eq!(
            &png.bytes[..8],
            &[0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a]
        );
    }

    let saved = workbook.save().unwrap();
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.cell(SheetId(0), cell("A1")).unwrap().input, "20");
    assert_eq!(
        reopened.cell(SheetId(0), cell("B1")).unwrap().input,
        "=SUM(A1:A2)"
    );
    assert_eq!(
        reopened
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("B1"))
            .unwrap()
            .value,
        CellValue::Number { value: 25.0 }
    );
}

#[test]
fn yrs_state_tracks_structural_edits_and_history() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    workbook
        .apply_ops(
            vec![
                Op::AddSheet {
                    index: 1,
                    name: "Inserted".into(),
                },
                Op::SetCell {
                    sheet: SheetId(1),
                    at: cell("C3"),
                    cell: CellState {
                        value: CellValue::Text {
                            value: "shared".into(),
                        },
                        ..CellState::default()
                    },
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.sheet_count(), 3);
    assert_eq!(reopened.sheet_id("Inserted"), Some(SheetId(1)));
    assert_eq!(
        reopened.cell(SheetId(1), cell("C3")).unwrap().input,
        "shared"
    );

    workbook.undo(CalculationOptions::default()).unwrap();
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.sheet_count(), 2);
    assert_eq!(reopened.sheet_id("Inserted"), None);

    workbook.redo(CalculationOptions::default()).unwrap();
    let model = workbook.into_model();
    assert_eq!(model.sheets.len(), 3);
    assert_eq!(model.sheets[1].name, "Inserted");
    assert_eq!(
        model.sheets[1].cell(cell("C3")).unwrap().value,
        CellValue::Text {
            value: "shared".into()
        }
    );
}

#[test]
fn standalone_removed_sheet_state_encodes_and_undo_restores_the_model() {
    let mut workbook =
        Workbook::open_recalculated(&sample_xlsx(), CalculationOptions::default()).unwrap();
    let original = workbook.model().clone();
    workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 0 }],
            CalculationOptions::default(),
        )
        .unwrap();

    assert_eq!(workbook.sheet_count(), 1);
    assert!(!workbook.encode_state_as_update_v1().is_empty());
    assert_eq!(
        Workbook::open(&workbook.save().unwrap())
            .unwrap()
            .sheet_count(),
        1
    );

    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model(), &original);
    assert!(!workbook.encode_state_vector_v1().is_empty());
    assert!(!workbook.encode_state_as_update_v1().is_empty());
}

#[test]
fn workbook_remains_send_and_sync() {
    fn assert_send_sync<T: Send + Sync>() {}
    assert_send_sync::<Workbook>();
}

#[test]
fn undo_redo_and_proposals_share_the_typed_session() {
    let mut workbook =
        Workbook::open_recalculated(&sample_xlsx(), CalculationOptions::default()).unwrap();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "20", CalculationOptions::default())
        .unwrap();
    assert!(workbook.can_undo());
    assert!(
        workbook
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.cell(SheetId(0), cell("A1")).unwrap().input, "10");
    assert!(
        workbook
            .redo(CalculationOptions::default())
            .unwrap()
            .applied
    );

    let proposal = workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: Some("update total".into()),
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A1"),
                    input: "30".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(proposal.id, "p1");
    assert_eq!(workbook.proposals().len(), 1);
    let accepted = workbook
        .accept_proposal("p1", false, CalculationOptions::default())
        .unwrap();
    assert_eq!(accepted.proposal_id, "p1");
    assert_eq!(workbook.cell(SheetId(0), cell("A1")).unwrap().input, "30");
    assert!(workbook.proposals().is_empty());
}

#[test]
fn pending_proposals_ghost_into_display_lists() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A1"),
                    input: "30".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();

    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 240.0,
        height: 120.0,
    };
    let texts = |workbook: &Workbook| -> Vec<(String, String, bool)> {
        workbook
            .display_list(&viewport)
            .unwrap()
            .commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Text {
                    text,
                    color,
                    strike,
                    ..
                } => Some((text.to_string(), color.to_string(), *strike)),
                _ => None,
            })
            .collect()
    };

    let ghosted = texts(&workbook);
    assert!(
        ghosted
            .iter()
            .any(|(text, color, strike)| &**text == "10" && &**color == "#c62828" && *strike)
    );
    assert!(
        ghosted
            .iter()
            .any(|(text, color, strike)| &**text == "30" && &**color == "#2e7d32" && !*strike)
    );
    assert!(
        !ghosted
            .iter()
            .any(|(text, color, _)| &**text == "10" && &**color == "#000000")
    );

    workbook
        .accept_proposal("p1", false, CalculationOptions::default())
        .unwrap();
    let committed = texts(&workbook);
    assert!(
        committed
            .iter()
            .any(|(text, color, strike)| &**text == "30" && &**color == "#000000" && !*strike)
    );
    assert!(!committed.iter().any(|(_, color, _)| &**color == "#c62828"));
}

#[test]
fn proposal_previews_use_target_number_formats() {
    let mut workbook =
        Workbook::open_recalculated(&sample_xlsx(), CalculationOptions::default()).unwrap();

    let proposal = workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![
                    ProposalEditInput {
                        sheet: SheetId(0),
                        cell: cell("A1"),
                        input: "0.484".into(),
                        number_format: Some(NumberFormatMutation::Percent),
                    },
                    ProposalEditInput {
                        sheet: SheetId(0),
                        cell: cell("A2"),
                        input: "46204".into(),
                        number_format: Some(NumberFormatMutation::Date),
                    },
                ],
            },
            CalculationOptions::default(),
        )
        .unwrap();

    assert_eq!(proposal.edits[0].old_text, "10");
    assert_eq!(proposal.edits[0].new_text, "48.40%");
    assert_eq!(proposal.edits[1].old_text, "5");
    assert_eq!(proposal.edits[1].new_text, "7/1/26");

    workbook
        .accept_proposal(&proposal.id, false, CalculationOptions::default())
        .unwrap();
    assert_eq!(
        workbook
            .selection_formatting(SheetId(0), CellRange::new(cell("A1"), cell("A1")))
            .unwrap()
            .number_format,
        Some(NumberFormatKind::Percent)
    );
    assert_eq!(
        workbook
            .selection_formatting(SheetId(0), CellRange::new(cell("A2"), cell("A2")))
            .unwrap()
            .number_format,
        Some(NumberFormatKind::Date)
    );
}

#[test]
fn formula_proposals_keep_the_old_computed_display_value() {
    let mut workbook =
        Workbook::open_recalculated(&sample_xlsx(), CalculationOptions::default()).unwrap();
    let proposal = workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("B1"),
                    input: "=A2".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();

    assert_eq!(proposal.edits[0].old_text, "15");
    assert_eq!(proposal.edits[0].new_text, "5");

    let display = workbook
        .display_list(&Viewport {
            x: 0.0,
            y: 0.0,
            width: 240.0,
            height: 120.0,
        })
        .unwrap();
    let values: Vec<_> = display
        .commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::Text {
                text,
                color,
                strike,
                ..
            } if &**color == "#c62828" || &**color == "#2e7d32" => {
                Some((&**text, &**color, *strike))
            }
            _ => None,
        })
        .collect();
    assert_eq!(
        values,
        vec![("15", "#c62828", true), ("5", "#2e7d32", false)]
    );
}

#[test]
fn proposal_ghosts_include_recalculated_formula_dependents() {
    let mut workbook =
        Workbook::open_recalculated(&sample_xlsx(), CalculationOptions::default()).unwrap();
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A1"),
                    input: "20".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();

    let display = workbook
        .display_list(&Viewport {
            x: 0.0,
            y: 0.0,
            width: 240.0,
            height: 120.0,
        })
        .unwrap();
    let values: Vec<_> = display
        .commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::Text {
                text,
                color,
                strike,
                ..
            } if &**color == "#c62828" || &**color == "#2e7d32" => {
                Some((&**text, &**color, *strike))
            }
            _ => None,
        })
        .collect();

    assert!(values.contains(&("10", "#c62828", true)));
    assert!(values.contains(&("20", "#2e7d32", false)));
    assert!(values.contains(&("15", "#c62828", true)));
    assert!(values.contains(&("25", "#2e7d32", false)));
}

#[test]
fn rejects_empty_workbook_ops_atomically() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    let result = workbook.apply_ops(
        vec![Op::RemoveSheet { index: 1 }, Op::RemoveSheet { index: 0 }],
        CalculationOptions::default(),
    );
    assert!(matches!(result, Err(Error::NoSheets)));
    assert_eq!(workbook.sheet_count(), 2);
}

#[test]
fn rejects_overlapping_merged_ranges() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.merges = vec![
        CellRange::parse_a1("A1:B2").unwrap(),
        CellRange::parse_a1("B2:C3").unwrap(),
    ];
    model.sheets.push(sheet);

    assert!(matches!(
        Workbook::from_model(model),
        Err(Error::InvalidOperation(message))
            if message == "workbook contains overlapping merged ranges"
    ));
}

#[test]
fn parsed_overlapping_merges_open_and_save_normalized() {
    let model = xlsx_parse::parse_workbook(&overlapping_merge_parts()).unwrap();
    let merges: Vec<_> = model.sheets[0]
        .merges
        .iter()
        .map(|range| range.to_a1())
        .collect();
    assert_eq!(merges, ["A1:B2", "C3:D4", "F1:G1"]);

    let workbook = Workbook::from_model(model).unwrap();
    let saved = workbook.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let sheet_xml = parts
        .iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .map(|(_, bytes)| std::str::from_utf8(bytes).unwrap())
        .unwrap();
    assert!(sheet_xml.contains(
        r#"<mergeCells count="3"><mergeCell ref="A1:B2"/><mergeCell ref="C3:D4"/><mergeCell ref="F1:G1"/></mergeCells>"#
    ));

    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        reopened.model().sheets[0].merges,
        workbook.model().sheets[0].merges
    );
}

#[test]
fn validates_raw_ops_and_noop_history() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    let result = workbook.edit_cells(
        SheetId(0),
        &Vec::<CellInput>::new(),
        CalculationOptions::default(),
    );
    assert!(!result.unwrap().applied);
    assert!(!workbook.can_undo());

    let invalid = workbook.apply_ops(
        vec![Op::SetColWidth {
            sheet: SheetId(0),
            col: 1_000_000_000,
            width: Some(12.0),
        }],
        CalculationOptions::default(),
    );
    assert!(matches!(invalid, Err(Error::InvalidOperation(_))));
    assert!(!workbook.can_undo());

    let duplicate_name = workbook.apply_ops(
        vec![Op::RenameSheet {
            sheet: SheetId(0),
            name: "Empty".into(),
        }],
        CalculationOptions::default(),
    );
    assert!(matches!(duplicate_name, Err(Error::InvalidOperation(_))));

    let shifted_dimension = workbook.apply_ops(
        vec![
            Op::SetRowHeight {
                sheet: SheetId(0),
                row: betteroffice_xlsx::MAX_ROWS - 1,
                height: Some(20.0),
            },
            Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: betteroffice_xlsx::MAX_ROWS,
            },
        ],
        CalculationOptions::default(),
    );
    assert!(matches!(shifted_dimension, Err(Error::InvalidOperation(_))));
    assert!(!workbook.can_undo());
}

#[test]
fn semantic_noop_preserves_redo_history() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "20", CalculationOptions::default())
        .unwrap();
    workbook.undo(CalculationOptions::default()).unwrap();
    assert!(workbook.can_redo());

    let formula_result = workbook
        .edit_cells(
            SheetId(0),
            &[
                CellInput {
                    cell: cell("B1"),
                    input: "=1".into(),
                },
                CellInput {
                    cell: cell("B1"),
                    input: "=SUM(A1:A2)".into(),
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    assert!(!formula_result.applied);
    assert!(workbook.can_redo());

    let result = workbook
        .edit_cell(SheetId(0), cell("A1"), "10", CalculationOptions::default())
        .unwrap();
    assert!(!result.applied);
    assert!(workbook.can_redo());
}

fn workbook_with_first_row(inputs: &[&str]) -> Workbook {
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    })
    .unwrap();
    let edits = inputs
        .iter()
        .enumerate()
        .map(|(col, input)| CellInput {
            cell: CellRef::new(0, col as u32),
            input: (*input).into(),
        })
        .collect::<Vec<_>>();
    workbook
        .edit_cells(SheetId(0), &edits, CalculationOptions::default())
        .unwrap();
    workbook
}

#[test]
fn inserting_a_row_preserves_the_grouped_subtraction_zero_comparison() {
    for (input, shifted, zero) in [("=(A1-B1)", "(A2-B2)", false), ("=A1-B1", "A2-B2", true)] {
        let mut workbook = workbook_with_first_row(&["0.3", "=0.1+0.2", input, "=C1=0"]);
        let expected = CellValue::Bool { value: zero };
        assert_eq!(
            workbook.model().sheets[0].cell(cell("D1")).unwrap().value,
            expected
        );
        workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 1,
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        workbook.recalculate_all(CalculationOptions::default());
        let sheet = &workbook.model().sheets[0];
        assert_eq!(
            sheet.cell(cell("C2")).unwrap().formula.as_deref(),
            Some(shifted)
        );
        assert_eq!(sheet.cell(cell("D2")).unwrap().value, expected);
    }
}

fn grouped_formula() -> impl Strategy<Value = String> {
    let operands = select(vec![
        ("A1", "B1"),
        ("B1", "A1"),
        ("A1+E1", "B1"),
        ("B1-E1", "A1"),
    ]);
    let additive = (operands, 0..6).prop_map(|((x, y), shape)| match shape {
        0 => format!("({x})-({y})"),
        1 => format!("(({x})-({y}))"),
        2 => format!("{x}-({y})"),
        3 => format!("({x})+(-{y})"),
        4 => format!("(({x})+(-{y}))"),
        _ => format!("-({x})-(-{y})"),
    });
    let leaf = prop_oneof![
        select(vec!["A1", "B1", "C1", "D1", "E1", "A1-B1"]).prop_map(str::to_owned),
        select(vec!["A1", "B1", "A1-B1", "B1-A1"]).prop_map(|arg| format!("-({arg})")),
    ];
    let nested = leaf
        .prop_recursive(4, 24, 2, |inner| {
            prop_oneof![
                inner.clone().prop_map(|arg| format!("({arg})")),
                (inner.clone(), select(vec!["=", "<", "&"]), inner)
                    .prop_map(|(lhs, op, rhs)| format!("({lhs}){op}({rhs})")),
            ]
        })
        .prop_map(|body| format!("(({body}))"));
    prop_oneof![2 => additive, 1 => nested]
}

proptest! {
    #![proptest_config(ProptestConfig::with_cases(64))]

    #[test]
    fn structural_edits_preserve_groups_and_values(source in grouped_formula()) {
        let input = format!("={source}");
        let mut workbook =
            workbook_with_first_row(&["0.3", "=0.1+0.2", "red", "blue", "1e-17", &input]);
        let before = workbook.model().sheets[0]
            .cell(cell("F1"))
            .unwrap()
            .value
            .clone();
        let check = |workbook: &mut Workbook, address: &str, [a, b, c, d, e]: [&str; 5]| {
            workbook.recalculate_all(CalculationOptions::default());
            let after = workbook.model().sheets[0].cell(cell(address)).unwrap();
            let shifted = source
                .replace("E1", e)
                .replace("D1", d)
                .replace("C1", c)
                .replace("B1", b)
                .replace("A1", a);
            prop_assert_eq!(after.formula.as_deref(), Some(shifted.as_str()), "at {}", address);
            prop_assert_eq!(&after.value, &before, "at {}", address);
            Ok(())
        };
        let sheet = SheetId(0);
        for (op, address, refs) in [
            (Op::InsertRows { sheet, at: 0, count: 1 }, "F2", ["A2", "B2", "C2", "D2", "E2"]),
            (Op::InsertCols { sheet, at: 0, count: 1 }, "G2", ["B2", "C2", "D2", "E2", "F2"]),
            (Op::DeleteRows { sheet, at: 0, count: 1 }, "G1", ["B1", "C1", "D1", "E1", "F1"]),
            (Op::DeleteCols { sheet, at: 0, count: 1 }, "F1", ["A1", "B1", "C1", "D1", "E1"]),
        ] {
            workbook.apply_ops(vec![op], CalculationOptions::default()).unwrap();
            check(&mut workbook, address, refs)?;
        }
        workbook
            .move_range(
                sheet,
                CellRange::new(cell("A1"), cell("F1")),
                cell("C3"),
                CalculationOptions::default(),
            )
            .unwrap();
        check(&mut workbook, "H3", ["C3", "D3", "E3", "F3", "G3"])?;
    }
}

#[test]
fn range_move_rewrites_formulas_and_converges_as_one_undoable_edit() {
    let mut data = Sheet::new("Data");
    data.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 10.0 },
            ..Cell::default()
        },
    );
    data.set_cell(
        cell("B1"),
        Cell {
            formula: Some("A1*2".into()),
            ..Cell::default()
        },
    );
    data.set_cell(
        cell("C1"),
        Cell {
            formula: Some("SUM(A1:B1)".into()),
            ..Cell::default()
        },
    );
    data.set_cell(
        cell("D3"),
        Cell {
            value: CellValue::Number { value: 99.0 },
            ..Cell::default()
        },
    );
    let mut other = Sheet::new("Other");
    other.set_cell(
        cell("A1"),
        Cell {
            formula: Some("Data!$A$1".into()),
            ..Cell::default()
        },
    );
    let original = Workbook::from_model(WorkbookModel {
        sheets: vec![data, other],
        ..Default::default()
    })
    .unwrap()
    .save()
    .unwrap();
    let mut left = Workbook::open_collaborative(&original, 801).unwrap();
    let mut right = Workbook::open_collaborative(&original, 802).unwrap();
    assert!(
        left.move_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("B1")),
            cell("D3"),
            CalculationOptions::default(),
        )
        .unwrap()
        .applied
    );
    assert_eq!(left.history_state().undo_depth, 1);
    assert_eq!(left.cell(SheetId(0), cell("A1")).unwrap().input, "");
    assert_eq!(left.cell(SheetId(0), cell("B1")).unwrap().input, "");
    assert_eq!(left.cell(SheetId(0), cell("D3")).unwrap().input, "10");
    assert_eq!(left.cell(SheetId(0), cell("E3")).unwrap().input, "=D3*2");
    assert_eq!(
        left.cell(SheetId(0), cell("C1")).unwrap().input,
        "=SUM(D3:E3)"
    );
    assert_eq!(
        left.cell(SheetId(1), cell("A1")).unwrap().input,
        "=Data!$D$3"
    );
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_eq!(right.model(), left.model());
    let reopened = Workbook::open(&right.save().unwrap()).unwrap();
    assert_eq!(
        reopened.cell(SheetId(0), cell("E3")).unwrap().input,
        "=D3*2"
    );
    assert_eq!(
        reopened.cell(SheetId(1), cell("A1")).unwrap().input,
        "=Data!$D$3"
    );
    assert!(left.undo(CalculationOptions::default()).unwrap().applied);
    assert_eq!(left.cell(SheetId(0), cell("A1")).unwrap().input, "10");
    assert_eq!(left.cell(SheetId(0), cell("D3")).unwrap().input, "99");
    assert_eq!(
        left.cell(SheetId(0), cell("C1")).unwrap().input,
        "=SUM(A1:B1)"
    );
    let undo = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&undo, CalculationOptions::default())
        .unwrap();
    assert_eq!(right.model(), left.model());
}

#[test]
fn range_move_rejects_partial_formula_span_without_mutation() {
    let mut data = Sheet::new("Data");
    data.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 10.0 },
            ..Cell::default()
        },
    );
    data.set_cell(
        cell("C1"),
        Cell {
            formula: Some("SUM(A1:B1)".into()),
            ..Cell::default()
        },
    );
    let bytes = Workbook::from_model(WorkbookModel {
        sheets: vec![data],
        ..Default::default()
    })
    .unwrap()
    .save()
    .unwrap();
    let mut workbook = Workbook::open_collaborative(&bytes, 803).unwrap();
    let before = workbook.encode_state_as_update_v1();
    let result = workbook.move_range(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        cell("D3"),
        CalculationOptions::default(),
    );
    assert!(matches!(result, Err(Error::InvalidOperation(_))));
    assert_eq!(workbook.encode_state_as_update_v1(), before);
    assert!(!workbook.can_undo());
}

#[test]
fn range_move_refuses_preserved_validation_even_outside_source() {
    let mut parts = sample_parts();
    let worksheet = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap();
    let xml = String::from_utf8(worksheet.1.clone()).unwrap();
    worksheet.1 = xml
        .replace(
            "</worksheet>",
            r#"<dataValidations count="1"><dataValidation type="whole" sqref="D9"><formula1>1</formula1></dataValidation></dataValidations></worksheet>"#,
        )
        .into_bytes();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open_collaborative(&bytes, 804).unwrap();
    let before = workbook.encode_state_as_update_v1();
    let result = workbook.move_range(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        cell("D3"),
        CalculationOptions::default(),
    );
    assert!(
        matches!(result, Err(Error::InvalidOperation(reason)) if reason.contains("worksheet features"))
    );
    assert_eq!(workbook.encode_state_as_update_v1(), before);
}

fn assert_move_range_refused(bytes: &[u8], source: CellRange, destination: CellRef) {
    let mut workbook = Workbook::open_collaborative(bytes, 805).unwrap();
    let before = workbook.encode_state_as_update_v1();
    let saved = workbook.save().unwrap();
    assert_eq!(saved, bytes);
    let model = workbook.model().clone();
    let result = workbook.move_range(
        SheetId(0),
        source,
        destination,
        CalculationOptions::default(),
    );
    assert!(
        matches!(result, Err(Error::InvalidOperation(ref reason)) if reason.contains("cannot safely preserve")),
        "{result:?}"
    );
    assert!(!workbook.can_undo());
    assert_eq!(workbook.history_state().undo_depth, 0);
    assert_eq!(workbook.model(), &model);
    assert_eq!(workbook.encode_state_as_update_v1(), before);
    assert_eq!(workbook.save().unwrap(), saved);
}

#[test]
fn move_range_refuses_inline_rich_text_without_mutation() {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>rich</t></r><r><t> text</t></r></is></c></row></sheetData></worksheet>"#.to_vec(),
    );
    assert_move_range_refused(
        &ooxml_opc::rezip_parts(&parts).unwrap(),
        CellRange::new(cell("A1"), cell("A1")),
        cell("B1"),
    );
}

#[test]
fn move_range_refuses_related_table_formulas_without_mutation() {
    for tag in ["calculatedColumnFormula", "totalsRowFormula"] {
        for (owner, formula) in [
            (1, "A1"),
            (1, "$B$1"),
            (1, "Data!A1"),
            (1, "SUM(A1:B1)"),
            (2, "Data!A1"),
            (2, "Data!$B$1"),
        ] {
            let mut parts = sample_parts();
            set_test_part(
                &mut parts,
                "xl/worksheets/sheet1.xml",
                br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rIdTable"/></tableParts></worksheet>"#.to_vec(),
            );
            if owner == 2 {
                set_test_part(
                    &mut parts,
                    "xl/worksheets/sheet1.xml",
                    br#"<worksheet><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>"#.to_vec(),
                );
                set_test_part(
                    &mut parts,
                    "xl/worksheets/sheet2.xml",
                    br#"<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><tableParts count="1"><tablePart r:id="rIdTable"/></tableParts></worksheet>"#.to_vec(),
                );
            }
            parts.push((
                format!("xl/worksheets/_rels/sheet{owner}.xml.rels"),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#.to_vec(),
            ));
            parts.push((
                "xl/tables/table1.xml".into(),
                format!(r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="D10:D12"><tableColumns count="1"><tableColumn id="1" name="Amount"><{tag}>{formula}</{tag}></tableColumn></tableColumns></table>"#).into_bytes(),
            ));
            assert_move_range_refused(
                &ooxml_opc::rezip_parts(&parts).unwrap(),
                CellRange::new(cell("A1"), cell("A1")),
                cell("B1"),
            );
        }
    }
}

#[test]
fn move_range_refuses_dynamic_ranges_without_mutation() {
    for formula in [
        "SUM(A1:INDEX(A10:A20,1))",
        "SUM(A1:CHOOSE(1,A10,A20))",
        "SUM(A1:CUSTOM(A10))",
        "SUM(A1:OFFSET(A10,0,0))",
        "SUM(A1:INDIRECT(\"A10\"))",
        "SUM(INDEX(A1:A20,1):INDEX(A1:A20,10))",
        "SUM(OFFSET(A10,-5,0))",
        "SUM(INDIRECT(\"A5\"))",
    ] {
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            cell("A5"),
            Cell {
                value: CellValue::Number { value: 10.0 },
                ..Cell::default()
            },
        );
        sheet.set_cell(
            cell("D1"),
            Cell {
                formula: Some(formula.into()),
                ..Cell::default()
            },
        );
        let bytes = Workbook::from_model(WorkbookModel {
            sheets: vec![sheet],
            ..Default::default()
        })
        .unwrap()
        .save()
        .unwrap();
        assert_move_range_refused(&bytes, CellRange::new(cell("A5"), cell("A5")), cell("C5"));
    }
}

#[test]
fn move_range_materializes_missing_cell_styles_in_one_transaction() {
    use xlsx_model::{CellFormat, Color, Fill};
    for row_style in [false, true] {
        let mut model = WorkbookModel::default();
        model.styles.cell_xfs.push(Default::default());
        let style = model
            .styles
            .intern_cell_format(&CellFormat {
                fill: Fill::Solid(Color::Rgb("#00ff00".into())),
                ..Default::default()
            })
            .unwrap()
            .unwrap();
        let mut sheet = Sheet::new("Data");
        if row_style {
            sheet.row_styles.insert(0, style);
        } else {
            sheet.col_styles.push(ColStyle {
                first: 0,
                last: 0,
                xf: style,
            });
        }
        sheet.col_styles.push(ColStyle {
            first: 4,
            last: 4,
            xf: style,
        });
        sheet.set_cell(
            cell("B1"),
            Cell {
                value: CellValue::Number { value: 42.0 },
                ..Cell::default()
            },
        );
        model.sheets.push(sheet);
        let bytes = Workbook::from_model(model).unwrap().save().unwrap();
        let mut left = Workbook::open_collaborative(&bytes, 806).unwrap();
        let mut right = Workbook::open_collaborative(&bytes, 807).unwrap();
        assert!(left.model().sheets[0].cell(cell("A1")).is_none());
        assert_eq!(cascade_fill(&left, "A1").as_deref(), Some("#00ff00"));
        left.move_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("B1")),
            cell("D2"),
            CalculationOptions::default(),
        )
        .unwrap();
        assert_eq!(left.history_state().undo_depth, 1);
        let update = left
            .encode_diff_v1(&right.encode_state_vector_v1())
            .unwrap();
        right
            .apply_update_v1(&update, CalculationOptions::default())
            .unwrap();
        assert_eq!(right.model(), left.model());
        let reopened = Workbook::open(&left.save().unwrap()).unwrap();
        for workbook in [&left, &right, &reopened] {
            assert_eq!(cascade_fill(workbook, "D2").as_deref(), Some("#00ff00"));
            for address in ["A1", "B1", "E2"] {
                assert_ne!(cascade_fill(workbook, address).as_deref(), Some("#00ff00"));
            }
            assert_eq!(workbook.cell(SheetId(0), cell("E2")).unwrap().input, "42");
        }
        left.undo(CalculationOptions::default()).unwrap();
        assert!(!left.can_undo());
        assert!(left.model().sheets[0].cell(cell("A1")).is_none());
        assert_eq!(cascade_fill(&left, "A1").as_deref(), Some("#00ff00"));
        assert_eq!(left.cell(SheetId(0), cell("B1")).unwrap().input, "42");
        assert!(left.model().sheets[0].cell(cell("D2")).is_none());
        assert!(left.model().sheets[0].cell(cell("E2")).is_none());
        left.redo(CalculationOptions::default()).unwrap();
        assert_eq!(cascade_fill(&left, "D2").as_deref(), Some("#00ff00"));
        assert_ne!(cascade_fill(&left, "A1").as_deref(), Some("#00ff00"));
    }
}

#[test]
fn fill_range_tiles_values_styles_and_translated_formulas_one_undo() {
    use xlsx_model::{CellFormat, Color, Fill};
    let mut model = WorkbookModel::default();
    let style = model
        .styles
        .intern_cell_format(&CellFormat {
            fill: Fill::Solid(Color::Rgb("#00ff00".into())),
            ..Default::default()
        })
        .unwrap()
        .unwrap();
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 10.0 },
            style: Some(style),
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        Cell {
            value: CellValue::Number { value: 20.0 },
            formula: Some("A1+$A$1".into()),
            style: Some(style),
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model_collaborative(model.clone(), 809).unwrap();
    let before = workbook.model().clone();
    let result = workbook
        .fill_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("B1")),
            CellRange::new(cell("A1"), cell("B4")),
            CalculationOptions::default(),
        )
        .unwrap();
    assert!(result.applied);
    assert_eq!(workbook.history_state().undo_depth, 1);
    for (address, expected) in [
        ("A2", "10"),
        ("B2", "=A2+$A$1"),
        ("A3", "10"),
        ("B3", "=A3+$A$1"),
        ("A4", "10"),
        ("B4", "=A4+$A$1"),
    ] {
        assert_eq!(
            workbook.cell(SheetId(0), cell(address)).unwrap().input,
            expected,
            "{address}"
        );
    }
    for address in ["A2", "B2", "A3", "B3", "A4", "B4"] {
        assert_eq!(
            workbook.model().sheets[0]
                .cell(cell(address))
                .unwrap()
                .style,
            Some(style),
            "{address} style"
        );
    }
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.cell(SheetId(0), cell("B4")).unwrap().input,
        "=A4+$A$1"
    );
    assert!(
        workbook
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.model(), &before);
    assert!(!workbook.can_undo());
}

#[test]
fn fill_range_extends_right_and_keeps_absolute_references() {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 5.0 },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        Cell {
            formula: Some("A1+$A$1+B$1+$B2".into()),
            ..Cell::default()
        },
    );
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    })
    .unwrap();
    workbook
        .fill_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("B1")),
            CellRange::new(cell("A1"), cell("D1")),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(
        workbook.cell(SheetId(0), cell("C1")).unwrap().input,
        "5",
        "a two-column source tiles B1's formula into D1, not C1"
    );
    assert_eq!(
        workbook.cell(SheetId(0), cell("D1")).unwrap().input,
        "=C1+$A$1+D$1+$B2"
    );
}

#[test]
fn fill_range_tiles_the_whole_source_block_including_the_corner() {
    let mut sheet = Sheet::new("Data");
    for (address, value) in [("A1", 1.0), ("B1", 2.0), ("A2", 3.0), ("B2", 4.0)] {
        sheet.set_cell(
            cell(address),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    })
    .unwrap();
    workbook
        .fill_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("B2")),
            CellRange::new(cell("A1"), cell("C4")),
            CalculationOptions::default(),
        )
        .unwrap();
    for (address, expected) in [
        ("C1", "1"),
        ("A3", "1"),
        ("B3", "2"),
        ("C3", "1"),
        ("A4", "3"),
        ("B4", "4"),
        ("C4", "3"),
        ("C2", "3"),
    ] {
        assert_eq!(
            workbook.cell(SheetId(0), cell(address)).unwrap().input,
            expected,
            "{address}"
        );
    }
}

#[test]
fn fill_range_pins_plain_style_over_inherited_column_formatting() {
    use xlsx_model::{CellFormat, Color, Fill};
    let mut model = WorkbookModel::default();
    let styled = model
        .styles
        .intern_cell_format(&CellFormat {
            fill: Fill::Solid(Color::Rgb("#ff0000".into())),
            ..Default::default()
        })
        .unwrap()
        .unwrap();
    let mut sheet = Sheet::new("Data");
    sheet.col_styles.push(ColStyle {
        first: 1,
        last: 1,
        xf: styled,
    });
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook
        .fill_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("A1")),
            CellRange::new(cell("A1"), cell("B1")),
            CalculationOptions::default(),
        )
        .unwrap();
    let filled = workbook.model().sheets[0].cell(cell("B1")).unwrap();
    assert_eq!(filled.value, CellValue::Empty);
    assert_eq!(
        filled.style,
        Some(0),
        "a blank source cell pins the plain style instead of leaving column formatting"
    );
    assert_ne!(filled.style, Some(styled));
}

fn assert_fill_refused(model: WorkbookModel, source: &str, destination: &str, expected: &str) {
    let mut workbook = Workbook::from_model_collaborative(model, 810).unwrap();
    let before = workbook.encode_state_as_update_v1();
    let model_before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::parse_a1(source).unwrap(),
        CellRange::parse_a1(destination).unwrap(),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("cannot safely preserve") && reason.contains(expected)),
        "{result:?}"
    );
    assert!(!workbook.can_undo());
    assert_eq!(workbook.history_state().undo_depth, 0);
    assert_eq!(workbook.model(), &model_before);
    assert_eq!(workbook.encode_state_as_update_v1(), before);
}

#[test]
fn fill_range_materializes_a_plain_style_when_no_cell_xf_reads_plain() {
    use xlsx_model::{Border, Fill, Font, Xf};
    let mut model = WorkbookModel::default();
    model.styles.fonts.push(Font {
        bold: true,
        ..Default::default()
    });
    model.styles.fills.push(Fill::None);
    model.styles.borders.push(Border::default());
    model.styles.cell_xfs.push(Xf {
        font: Some(0),
        fill: Some(0),
        border: Some(0),
        ..Default::default()
    });
    let mut sheet = Sheet::new("Data");
    sheet.col_styles.push(ColStyle {
        first: 6,
        last: 6,
        xf: 0,
    });
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let result = workbook
        .fill_range(
            SheetId(0),
            CellRange::new(cell("F1"), cell("F1")),
            CellRange::new(cell("F1"), cell("G1")),
            CalculationOptions::default(),
        )
        .unwrap();
    assert!(result.applied);
    let filled = workbook.model().sheets[0]
        .cell(cell("G1"))
        .expect("a blank source cell writes its copied appearance");
    let style = filled.style.expect("the plain style is pinned explicitly");
    assert_ne!(style, 0, "style 0 is not the plain format");
    let plain = workbook.model().styles.resolved_format(None);
    assert_eq!(workbook.model().styles.resolved_format(Some(style)), plain);
    assert!(
        !workbook
            .model()
            .styles
            .resolved_format(Some(style))
            .font
            .bold
    );
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    let reopened_style = reopened.model().sheets[0]
        .cell(cell("G1"))
        .and_then(|cell| cell.style)
        .expect("G1 saves its explicit plain style");
    assert_eq!(
        reopened
            .model()
            .styles
            .resolved_format(Some(reopened_style)),
        reopened.model().styles.resolved_format(None)
    );
}

#[test]
fn fill_range_refuses_merge_fully_inside_the_destination() {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        Cell {
            value: CellValue::Number { value: 2.0 },
            ..Cell::default()
        },
    );
    sheet.merges.push(CellRange::new(cell("A2"), cell("B2")));
    assert_fill_refused(
        WorkbookModel {
            sheets: vec![sheet],
            ..Default::default()
        },
        "A1:B1",
        "A1:B3",
        "merged cells",
    );
}

#[test]
fn fill_range_refuses_an_array_formula_in_the_filled_range() {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        Cell {
            formula: Some("SEQUENCE(2)".into()),
            ..Cell::default()
        },
    );
    sheet.set_array_formula(cell("B1"), CellRange::new(cell("B1"), cell("B2")));
    assert_fill_refused(
        WorkbookModel {
            sheets: vec![sheet],
            ..Default::default()
        },
        "A1",
        "A1:B2",
        "array formulas",
    );
}

#[test]
fn fill_range_refuses_a_table_in_the_filled_range() {
    use xlsx_model::Table;
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    let mut model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    model.tables.push(Table {
        name: "Sales".into(),
        sheet: SheetId(0),
        range: CellRange::new(cell("A1"), cell("B2")),
        header_rows: 1,
        totals_rows: 0,
        columns: vec!["A".into(), "B".into()],
        style: Vec::new(),
    });
    assert_fill_refused(model, "A1", "A1:A3", "Excel tables");
}

#[test]
fn fill_range_refuses_a_chart_anchored_in_the_filled_range() {
    let bytes = charted_fixture();
    let mut workbook = Workbook::open_collaborative(&bytes, 810).unwrap();
    let before = workbook.encode_state_as_update_v1();
    let model_before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::new(cell("C1"), cell("C1")),
        CellRange::new(cell("C1"), cell("C6")),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("cannot safely preserve") && reason.contains("charts anchored")),
        "{result:?}"
    );
    assert!(!workbook.can_undo());
    assert_eq!(workbook.history_state().undo_depth, 0);
    assert_eq!(workbook.model(), &model_before);
    assert_eq!(workbook.encode_state_as_update_v1(), before);
    assert_eq!(workbook.save().unwrap(), bytes);
}

#[test]
fn fill_range_pins_plain_style_over_an_unstyled_target_it_clears() {
    use xlsx_model::{CellFormat, Color, Fill};
    let mut model = WorkbookModel::default();
    let styled = model
        .styles
        .intern_cell_format(&CellFormat {
            fill: Fill::Solid(Color::Rgb("#ff0000".into())),
            ..Default::default()
        })
        .unwrap()
        .unwrap();
    let mut sheet = Sheet::new("Data");
    sheet.col_styles.push(ColStyle {
        first: 1,
        last: 1,
        xf: styled,
    });
    sheet.set_cell(
        cell("B1"),
        Cell {
            value: CellValue::Text {
                value: "text".into(),
            },
            ..Cell::default()
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    workbook
        .fill_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("A1")),
            CellRange::new(cell("A1"), cell("B1")),
            CalculationOptions::default(),
        )
        .unwrap();
    let filled = workbook.model().sheets[0].cell(cell("B1"));
    assert_eq!(
        filled.and_then(|filled| filled.style),
        Some(0),
        "a cleared unstyled target keeps the plain look instead of taking the column's"
    );
}

#[test]
fn fill_range_refuses_a_hyperlink_on_a_source_cell() {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    sheet.hyperlinks.push(Hyperlink {
        range: CellRange::new(cell("A1"), cell("A1")),
        external_target: Some("https://example.com".into()),
        location: None,
        tooltip: None,
        display: None,
    });
    assert_fill_refused(
        WorkbookModel {
            sheets: vec![sheet],
            ..Default::default()
        },
        "A1",
        "A1:A2",
        "hyperlinks",
    );
}

#[test]
fn fill_range_refuses_a_hyperlink_on_a_target_cell() {
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    sheet.hyperlinks.push(Hyperlink {
        range: CellRange::new(cell("A2"), cell("A2")),
        external_target: Some("https://example.com".into()),
        location: None,
        tooltip: None,
        display: None,
    });
    assert_fill_refused(
        WorkbookModel {
            sheets: vec![sheet],
            ..Default::default()
        },
        "A1",
        "A1:A2",
        "hyperlinks",
    );
}

#[test]
fn fill_range_refuses_a_comment_on_a_target_cell() {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>"#.to_vec(),
    );
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".into(),
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/></Relationships>"#.into(),
    ));
    parts.push((
        "xl/comments/comment1.xml".into(),
        r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Author</author></authors><commentList><comment ref="A2" authorId="0"><text><t>Note</t></text></comment></commentList></comments>"#.into(),
    ));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&bytes).unwrap();
    let before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        CellRange::new(cell("A1"), cell("A2")),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("cannot safely preserve") && reason.contains("comments")),
        "{result:?}"
    );
    assert_eq!(workbook.model(), &before);
}

fn fill_validation_bytes(sqref: &str) -> Vec<u8> {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData><dataValidations count="1"><dataValidation type="whole" sqref="{sqref}"><formula1>1</formula1></dataValidation></dataValidations></worksheet>"#
        )
        .into_bytes(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn fill_range_refuses_a_validation_covering_only_the_source() {
    let mut workbook = Workbook::open(&fill_validation_bytes("A1")).unwrap();
    let before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        CellRange::new(cell("A1"), cell("A3")),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("cannot safely preserve") && reason.contains("data validations")),
        "{result:?}"
    );
    assert_eq!(workbook.model(), &before);
}

#[test]
fn fill_range_refuses_any_sheet_with_validations() {
    let mut workbook = Workbook::open(&fill_validation_bytes("A1:A3")).unwrap();
    assert_preserved_fill_refused(&mut workbook, "A1", "A1:A3", "data validations");
}

#[test]
fn fill_range_refuses_two_validations_that_split_the_filled_cells() {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData><dataValidations count="2"><dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation><dataValidation type="decimal" sqref="A2:A3"><formula1>2</formula1></dataValidation></dataValidations></worksheet>"#.to_vec(),
    );
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        CellRange::new(cell("A1"), cell("A3")),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("data validations")),
        "{result:?}"
    );
    assert_eq!(workbook.model(), &before);
}

#[test]
fn fill_range_refuses_a_validation_once_rows_moved_since_opening() {
    let mut workbook = Workbook::open(&fill_validation_bytes("A1:A3")).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::new(cell("A2"), cell("A2")),
        CellRange::new(cell("A2"), cell("A3")),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("data validations")),
        "{result:?}"
    );
    assert_eq!(workbook.model(), &before);
}

fn fill_extension_rule_bytes(sqref: &str) -> Vec<u8> {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        format!(r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData><extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{{00000000-0000-0000-0000-000000000001}}"><x14:dataBar><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>{sqref}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>"#).into_bytes(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn fill_range_refuses_any_sheet_with_extension_rules() {
    for sqref in ["A1", "Z1:Z9"] {
        let mut workbook = Workbook::open(&fill_extension_rule_bytes(sqref)).unwrap();
        assert_preserved_fill_refused(&mut workbook, "A1", "A1:A2", "conditional formats");
    }
}

#[test]
fn fill_range_refuses_any_extension_rule_once_rows_moved_since_opening() {
    let mut workbook = Workbook::open(&fill_extension_rule_bytes("Z1:Z9")).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::new(cell("A2"), cell("A2")),
        CellRange::new(cell("A2"), cell("A3")),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("cannot safely preserve")),
        "{result:?}"
    );
    assert_eq!(workbook.model(), &before);
}

fn fill_comment_bytes(anchor: &str) -> Vec<u8> {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>"#.to_vec(),
    );
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".into(),
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/></Relationships>"#.into(),
    ));
    parts.push((
        "xl/comments/comment1.xml".into(),
        format!(r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Author</author></authors><commentList><comment ref="{anchor}" authorId="0"><text><t>Note</t></text></comment></commentList></comments>"#).into_bytes(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn fill_range_refuses_any_sheet_with_comments() {
    for anchor in ["A2", "Z99"] {
        let mut workbook = Workbook::open(&fill_comment_bytes(anchor)).unwrap();
        assert_preserved_fill_refused(&mut workbook, "A1", "A1:A2", "comments");
    }
}

#[test]
fn fill_range_refuses_conditional_formats_in_alternate_content() {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" mc:Ignorable="x14"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData><mc:AlternateContent><mc:Choice Requires="x14"><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1&gt;0</formula></cfRule></conditionalFormatting></mc:Choice></mc:AlternateContent></worksheet>"#.to_vec(),
    );
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    assert_preserved_fill_refused(&mut workbook, "A1", "A1:A2", "conditional formats");
}

#[test]
fn fill_range_refuses_source_conditional_formats_once_rows_moved_since_opening() {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>A1&gt;0</formula></cfRule></conditionalFormatting></worksheet>"#.to_vec(),
    );
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_preserved_fill_refused(&mut workbook, "A2", "A2:A3", "conditional formats");
}

fn assert_preserved_fill_refused(
    workbook: &mut Workbook,
    source: &str,
    destination: &str,
    expected: &str,
) {
    let before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::parse_a1(source).unwrap(),
        CellRange::parse_a1(destination).unwrap(),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("cannot safely preserve") && reason.contains(expected)),
        "{result:?}"
    );
    assert_eq!(workbook.model(), &before);
}

#[test]
fn fill_range_refuses_a_comment_whose_row_was_deleted() {
    let mut workbook = Workbook::open(&fill_comment_bytes("A2")).unwrap();
    workbook
        .apply_ops(
            vec![Op::DeleteRows {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let before = workbook.model().clone();
    let result = workbook.fill_range(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        CellRange::new(cell("A1"), cell("A2")),
        CalculationOptions::default(),
    );
    assert!(
        matches!(&result, Err(Error::InvalidOperation(reason)) if reason.contains("comments")),
        "{result:?}"
    );
    assert_eq!(workbook.model(), &before);
}

#[test]
fn fill_range_refuses_a_conditional_format_covering_only_the_target() {
    use xlsx_model::{ConditionalFormatRule, ConditionalFormatting};
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    sheet.conditional_formats.push(ConditionalFormatting {
        sqref: "B1".into(),
        rules: vec![ConditionalFormatRule {
            id: "cf:0".into(),
            rule_type: "expression".into(),
            operator: None,
            formulas: vec!["B1>0".into()],
            priority: 1,
            dxf_id: None,
            format: Default::default(),
            raw_xml: None,
        }],
    });
    assert_fill_refused(
        WorkbookModel {
            sheets: vec![sheet],
            ..Default::default()
        },
        "A1",
        "A1:B1",
        "conditional formats",
    );
}

#[test]
fn move_range_refuses_related_comment_anchors_without_mutation() {
    for anchor in ["A1", "B1"] {
        for relationship_type in ["comments", "threadedComment"] {
            let mut parts = sample_parts();
            set_test_part(
                &mut parts,
                "xl/worksheets/sheet1.xml",
                br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData></worksheet>"#.to_vec(),
            );
            parts.push((
                "xl/worksheets/_rels/sheet1.xml.rels".into(),
                format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{relationship_type}" Target="../comments/comment1.xml"/></Relationships>"#).into_bytes(),
            ));
            let xml = if relationship_type == "comments" {
                format!(
                    r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Author</author></authors><commentList><comment ref="{anchor}" authorId="0"><text><t>Note</t></text></comment></commentList></comments>"#
                )
            } else {
                format!(
                    r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="{anchor}" personId="person" id="comment"><text>Note</text></threadedComment></ThreadedComments>"#
                )
            };
            parts.push(("xl/comments/comment1.xml".into(), xml.into_bytes()));
            assert_move_range_refused(
                &ooxml_opc::rezip_parts(&parts).unwrap(),
                CellRange::new(cell("A1"), cell("A1")),
                cell("B1"),
            );
        }
    }
}

#[test]
fn move_range_allows_disjoint_rich_text_table_formulas_and_comments() {
    let mut parts = sample_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>10</v></c><c r="C1" t="inlineStr"><is><r><rPr><b/></rPr><t>rich</t></r></is></c></row></sheetData><tableParts count="1"><tablePart r:id="rIdTable"/></tableParts></worksheet>"#.to_vec(),
    );
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".into(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/><Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>"#.to_vec(),
    ));
    parts.push((
        "xl/tables/table1.xml".into(),
        br#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" displayName="Sales" ref="D10:D12"><tableColumns count="1"><tableColumn id="1" name="Amount"><calculatedColumnFormula>SUM(A20:B20)</calculatedColumnFormula><totalsRowFormula>Empty!A1</totalsRowFormula></tableColumn></tableColumns></table>"#.to_vec(),
    ));
    parts.push((
        "xl/comments1.xml".into(),
        br#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Author</author></authors><commentList><comment ref="F20" authorId="0"><text><t>Note</t></text></comment></commentList></comments>"#.to_vec(),
    ));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open_collaborative(&bytes, 808).unwrap();
    workbook
        .move_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("A1")),
            cell("B1"),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(workbook.history_state().undo_depth, 1);
    let saved = package_map(&workbook.save().unwrap());
    let original = package_map(&bytes);
    for path in ["xl/tables/table1.xml", "xl/comments1.xml"] {
        assert_eq!(saved[path], original[path]);
    }
    let sheet = String::from_utf8(saved["xl/worksheets/sheet1.xml"].clone()).unwrap();
    assert!(sheet.contains("<rPr><b/></rPr>"));
    assert_eq!(workbook.cell(SheetId(0), cell("B1")).unwrap().input, "10");
}

#[test]
fn range_move_handles_overlapping_source_and_destination() {
    let mut data = Sheet::new("Data");
    for (address, value) in [("A1", 1.0), ("A2", 2.0), ("A3", 3.0)] {
        data.set_cell(
            cell(address),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![data],
        ..Default::default()
    })
    .unwrap();
    workbook
        .move_range(
            SheetId(0),
            CellRange::new(cell("A1"), cell("A2")),
            cell("A2"),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(workbook.cell(SheetId(0), cell("A1")).unwrap().input, "");
    assert_eq!(workbook.cell(SheetId(0), cell("A2")).unwrap().input, "1");
    assert_eq!(workbook.cell(SheetId(0), cell("A3")).unwrap().input, "2");
}

#[test]
fn rejects_insertions_that_discard_boundary_content() {
    let mut sheet = Sheet::new("Data");
    let last_row = CellRef::new(betteroffice_xlsx::MAX_ROWS - 1, 0);
    let last_col = CellRef::new(0, betteroffice_xlsx::MAX_COLS - 1);
    sheet.set_cell(
        last_row,
        Cell {
            value: CellValue::Text {
                value: "row edge".into(),
            },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        last_col,
        Cell {
            value: CellValue::Text {
                value: "column edge".into(),
            },
            ..Cell::default()
        },
    );
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();

    let row_error = workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(row_error, Error::InvalidOperation(_)));
    assert_eq!(
        workbook.cell(SheetId(0), last_row).unwrap().input,
        "row edge"
    );

    let column_error = workbook
        .apply_ops(
            vec![Op::InsertCols {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(column_error, Error::InvalidOperation(_)));
    assert_eq!(
        workbook.cell(SheetId(0), last_col).unwrap().input,
        "column edge"
    );
    assert!(!workbook.can_undo());
}

#[test]
fn rejects_reversed_ranges_and_oversized_dimensions() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    let reversed = CellRange {
        start: cell("B2"),
        end: cell("A1"),
    };
    assert!(matches!(
        workbook.range_cells(SheetId(0), reversed),
        Err(Error::InvalidOperation(_))
    ));
    assert!(matches!(
        workbook.apply_ops(
            vec![Op::MergeCells {
                sheet: SheetId(0),
                range: reversed,
            }],
            CalculationOptions::default(),
        ),
        Err(Error::InvalidOperation(_))
    ));
    assert!(matches!(
        workbook.apply_ops(
            vec![Op::SetColWidth {
                sheet: SheetId(0),
                col: 0,
                width: Some(256.0),
            }],
            CalculationOptions::default(),
        ),
        Err(Error::InvalidOperation(_))
    ));
    assert!(matches!(
        workbook.apply_ops(
            vec![Op::SetRowHeight {
                sheet: SheetId(0),
                row: 0,
                height: Some(410.0),
            }],
            CalculationOptions::default(),
        ),
        Err(Error::InvalidOperation(_))
    ));
    assert!(matches!(
        workbook.edit_cell(
            SheetId(0),
            cell("A1"),
            &"x".repeat(xlsx_calc::eval::MAX_CELL_TEXT_CHARS + 1),
            CalculationOptions::default(),
        ),
        Err(Error::InvalidOperation(_))
    ));
}

#[test]
fn proposal_staleness_uses_cell_state_not_display_text() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("B1"),
                    input: "1".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("B1"),
            "=999",
            CalculationOptions::default(),
        )
        .unwrap();
    assert!(matches!(
        workbook.accept_proposal("p1", false, CalculationOptions::default()),
        Err(Error::StaleProposal(_))
    ));
}

#[test]
fn proposal_acceptance_applies_duplicate_targets_sequentially() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![
                    ProposalEditInput {
                        sheet: SheetId(0),
                        cell: cell("A1"),
                        input: "20".into(),
                        number_format: None,
                    },
                    ProposalEditInput {
                        sheet: SheetId(0),
                        cell: cell("A1"),
                        input: "30".into(),
                        number_format: None,
                    },
                ],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .accept_proposal("p1", false, CalculationOptions::default())
        .unwrap();
    assert_eq!(workbook.cell(SheetId(0), cell("A1")).unwrap().input, "30");
}

#[test]
fn rename_keeps_pending_proposals() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A1"),
                    input: "=Data!A2".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(0),
                name: "Renamed".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let proposals = workbook.proposals();
    assert_eq!(proposals.len(), 1);
    let edit = &proposals[0].edits[0];
    assert_eq!(
        (edit.sheet, edit.a1.as_str(), edit.input.as_str()),
        (0, "A1", "=Renamed!A2")
    );
    assert_ne!(edit.stale, Some(true));
}

#[test]
fn reports_recalculation_limits_without_overwriting_cached_values() {
    let mut model = WorkbookModel::default();
    let mut data = Sheet::new("Data");
    // a cell in the far corner gives Data the extent the limit is there for
    data.set_cell(
        cell("XFD1048576"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    model.sheets.push(data);
    let mut formulas = Sheet::new("Formulas");
    formulas.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 123.0 },
            formula: Some("SUM(Data!A1:XFD1048576)".into()),
            ..Cell::default()
        },
    );
    model.sheets.push(formulas);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let workbook = Workbook::open_recalculated(&bytes, CalculationOptions::default()).unwrap();
    assert_eq!(
        workbook.model().sheets[1].cell(cell("A1")).unwrap().value,
        CellValue::Number { value: 123.0 }
    );
    assert_eq!(workbook.last_calculation().limited_cells.len(), 1);
}

/// an array formula the recalculation budget refuses keeps its rectangle and
/// its cached cells through a save and a reopen; only its uncached anchor
/// shows the refusal.
#[test]
fn a_refused_array_formula_saves_its_rectangle() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    for row in 1..=11 {
        sheet.set_cell(
            cell(&format!("A{row}")),
            Cell {
                value: CellValue::Number { value: 1e6 },
                formula: Some("ROWS(_xlfn.SEQUENCE(1000000))".into()),
                ..Cell::default()
            },
        );
    }
    sheet.set_cell(
        cell("C20"),
        Cell {
            formula: Some("1".into()),
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("D25"),
        Cell {
            value: CellValue::Number { value: 7.0 },
            ..Cell::default()
        },
    );
    let rectangle = CellRange::parse_a1("C20:D29").unwrap();
    sheet.set_array_formula(cell("C20"), rectangle);
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut workbook = Workbook::open_recalculated(&bytes, CalculationOptions::default()).unwrap();
    assert!(
        workbook
            .last_calculation()
            .limited_cells
            .iter()
            .any(|address| address.cell == cell("C20"))
    );
    assert_eq!(
        workbook.model().sheets[0].cell(cell("C20")).unwrap().value,
        CellValue::Error {
            value: ErrorValue::Num
        }
    );
    let saved = workbook.save().unwrap();
    assert_eq!(saved, bytes);
    let reopened = Workbook::open(&saved).unwrap();
    let sheet = &reopened.model().sheets[0];
    assert_eq!(sheet.array_formula(cell("C20")), Some(rectangle));
    assert_eq!(sheet.cell(cell("C20")).unwrap().value, CellValue::Empty);
    assert_eq!(
        sheet.cell(cell("D25")).unwrap().value,
        CellValue::Number { value: 7.0 }
    );

    workbook
        .edit_cell(SheetId(0), cell("A12"), "4", CalculationOptions::default())
        .unwrap();
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    let sheet = &reopened.model().sheets[0];
    assert_eq!(sheet.array_formula(cell("C20")), Some(rectangle));
    assert_eq!(
        sheet.cell(cell("C20")).unwrap().value,
        CellValue::Error {
            value: ErrorValue::Num
        }
    );
    assert_eq!(
        sheet.cell(cell("D25")).unwrap().value,
        CellValue::Number { value: 7.0 }
    );
}

#[test]
fn structural_ops_rebase_coordinate_proposals() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A1"),
                    input: "30".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let proposals = workbook.proposals();
    assert_eq!(proposals.len(), 1);
    let edit = &proposals[0].edits[0];
    assert_eq!((edit.row, edit.col, edit.a1.as_str()), (1, 0, "A2"));
    assert_ne!(edit.stale, Some(true));
}

#[test]
fn display_lists_do_not_inherit_raster_dimension_caps() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    assert!(
        workbook
            .display_list(&Viewport {
                x: 0.0,
                y: 0.0,
                width: 20_000.0,
                height: 120.0,
            })
            .is_ok()
    );
}

#[test]
fn display_lists_degrade_excessive_cell_spans() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    let frame = workbook
        .display_list(&Viewport {
            x: 0.0,
            y: 0.0,
            width: 100.0,
            height: 6_000_000.0,
        })
        .unwrap();
    assert!(frame.truncated);
    assert!(frame.grid.row_offsets.len() <= 125_001);
}

#[cfg(feature = "raster")]
#[test]
fn range_png_rejects_stored_row_heights_over_the_dimension_limit() {
    use std::fmt::Write as _;

    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.fonts.push(xlsx_model::Font {
        name: Some("Calibri".into()),
        size_pt: Some(11.0),
        ..Default::default()
    });
    model.styles.cell_xfs.push(xlsx_model::Xf {
        font: Some(0),
        ..Default::default()
    });
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let mut xml = String::from(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <sheetFormatPr defaultRowHeight="20"/><sheetData>"#,
    );
    for row in 1..=800 {
        write!(
            xml,
            r#"<row r="{row}" ht="20"><c r="A{row}"><v>1</v></c></row>"#
        )
        .unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    set_test_part(&mut parts, "xl/worksheets/sheet1.xml", xml.into_bytes());
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let workbook = Workbook::open(&bytes).unwrap();

    let error = workbook
        .render_png(
            betteroffice_xlsx::PngTarget::Range {
                sheet: SheetId(0),
                range: CellRange::parse_a1("A1:A800").unwrap(),
            },
            &RenderOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(
        error,
        Error::RenderTooLarge { height, max, .. } if height > max && max == 16_384
    ));
}

#[cfg(feature = "raster")]
#[test]
fn raster_rejects_excessive_total_pixel_area() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    let error = workbook
        .render_png(
            betteroffice_xlsx::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: Viewport {
                    x: 0.0,
                    y: 0.0,
                    width: 5_000.0,
                    height: 5_000.0,
                },
            },
            &betteroffice_xlsx::RenderOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(error, Error::RenderAreaTooLarge { .. }));
}

fn calibri_sheet_workbook(sheet_xml: &str) -> Workbook {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    model.styles.fonts.push(xlsx_model::Font {
        name: Some("Calibri".into()),
        size_pt: Some(11.0),
        ..Default::default()
    });
    model.styles.cell_xfs.push(xlsx_model::Xf {
        font: Some(0),
        ..Default::default()
    });
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        sheet_xml.as_bytes().to_vec(),
    );
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

#[cfg(feature = "raster")]
#[test]
fn range_png_rejects_default_columns_over_the_dimension_limit() {
    let workbook = calibri_sheet_workbook(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
            <row r="1"><c r="A1"><v>1</v></c><c r="HX1"><v>1</v></c></row>
        </sheetData></worksheet>"#,
    );
    let render = |range: &str| {
        workbook.render_png(
            betteroffice_xlsx::PngTarget::Range {
                sheet: SheetId(0),
                range: CellRange::parse_a1(range).unwrap(),
            },
            &RenderOptions::default(),
        )
    };

    assert!(render("A1:HW1").is_ok());
    let error = render("A1:HX1").unwrap_err();
    assert!(matches!(
        error,
        Error::RenderTooLarge { width, max, .. } if width > max && max == 16_384
    ));
}

#[test]
fn cell_rects_and_scroll_extents_count_stored_widths_in_whole_point_digits() {
    let workbook = calibri_sheet_workbook(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <cols>
                <col min="1" max="1" width="11" customWidth="1"/>
                <col min="2" max="2" width="44" customWidth="1"/>
            </cols>
            <sheetData><row r="1"><c r="C1"><v>1</v></c></row></sheetData>
        </worksheet>"#,
    );
    let default_column = 53.0 * 4.0 / 3.0;

    let rect = workbook.cell_rect(SheetId(0), cell("C1")).unwrap();
    assert_eq!(rect.x, 88.0 + 352.0);
    assert!((rect.w - default_column).abs() < 0.01, "{rect:?}");
    assert_eq!(
        workbook
            .cell_scroll_position(SheetId(0), cell("C1"))
            .unwrap(),
        (440.0, 0.0)
    );
    let info = workbook.sheet_info().unwrap();
    assert!(
        (info.content_width - (440.0 + 2.0 * default_column)).abs() < 0.01,
        "{}",
        info.content_width
    );
}

#[test]
fn collaboration_vectors_diffs_and_deterministic_baseline_handshake() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 101).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 202).unwrap();

    assert_eq!(left.client_id(), 101);
    assert_eq!(right.client_id(), 202);
    assert_ne!(left.client_id(), right.client_id());
    assert_eq!(
        left.encode_state_vector_v1(),
        right.encode_state_vector_v1()
    );
    assert_eq!(
        left.encode_state_as_update_v1(),
        right.encode_state_as_update_v1()
    );
    let unchanged = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    assert!(
        YrsUpdate::decode_v1(&unchanged)
            .unwrap()
            .state_vector()
            .is_empty()
    );
    assert!(
        !right
            .apply_update_v1(&unchanged, CalculationOptions::default())
            .unwrap()
            .applied
    );

    left.edit_cell(SheetId(0), cell("A1"), "21", CalculationOptions::default())
        .unwrap();
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    assert!(
        right
            .apply_update_v1(&update, CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(left.model(), right.model());
    assert!(
        !left
            .apply_update_v1(
                &right
                    .encode_diff_v1(&left.encode_state_vector_v1())
                    .unwrap(),
                CalculationOptions::default(),
            )
            .unwrap()
            .applied
    );
}

#[test]
fn duplicate_runtime_client_ids_are_an_invalid_host_configuration() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 211).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 211).unwrap();
    let baseline = left.encode_state_vector_v1();

    left.edit_cell(
        SheetId(0),
        cell("C1"),
        "left",
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .edit_cell(
            SheetId(0),
            cell("C2"),
            "right",
            CalculationOptions::default(),
        )
        .unwrap();
    let from_left = left.encode_diff_v1(&baseline).unwrap();
    let from_right = right.encode_diff_v1(&baseline).unwrap();
    left.apply_update_v1(&from_right, CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(&from_left, CalculationOptions::default())
        .unwrap();

    assert_eq!(
        left.encode_state_vector_v1(),
        right.encode_state_vector_v1()
    );
    assert_ne!(
        left.encode_state_as_update_v1(),
        right.encode_state_as_update_v1()
    );
    assert_ne!(left.model(), right.model());
}

#[test]
fn collaborative_undo_redo_include_local_proposal_acceptance() {
    let bytes = sample_xlsx();
    let mut workbook = Workbook::open_collaborative(&bytes, 221).unwrap();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "20", CalculationOptions::default())
        .unwrap();
    assert!(workbook.can_undo());
    assert!(!workbook.can_redo());
    assert_eq!(workbook.history_state().undo_depth, 1);

    assert!(
        workbook
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.cell(SheetId(0), cell("A1")).unwrap().input, "10");
    assert!(!workbook.can_undo());
    assert!(workbook.can_redo());
    assert!(
        workbook
            .redo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.cell(SheetId(0), cell("A1")).unwrap().input, "20");

    let mut agent_only = Workbook::open_collaborative(&bytes, 222).unwrap();
    agent_only
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A2"),
                    input: "30".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    agent_only
        .accept_proposal("p1", false, CalculationOptions::default())
        .unwrap();
    assert!(agent_only.can_undo());
    assert!(
        agent_only
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(agent_only.cell(SheetId(0), cell("A2")).unwrap().input, "5");
}

#[test]
fn collaborative_undo_converges_after_a_concurrent_remote_edit() {
    let bytes = sample_xlsx();
    for (left_id, right_id) in [(231, 230), (230, 231)] {
        let mut left = Workbook::open_collaborative(&bytes, left_id).unwrap();
        let mut right = Workbook::open_collaborative(&bytes, right_id).unwrap();
        let baseline = left.encode_state_vector_v1();

        left.edit_cell(
            SheetId(0),
            cell("C1"),
            "left",
            CalculationOptions::default(),
        )
        .unwrap();
        right
            .edit_cell(
                SheetId(0),
                cell("C1"),
                "right",
                CalculationOptions::default(),
            )
            .unwrap();
        let from_left = left.encode_diff_v1(&baseline).unwrap();
        let from_right = right.encode_diff_v1(&baseline).unwrap();
        left.apply_update_v1(&from_right, CalculationOptions::default())
            .unwrap();
        right
            .apply_update_v1(&from_left, CalculationOptions::default())
            .unwrap();

        let right_before_undo = right.encode_state_vector_v1();
        left.undo(CalculationOptions::default()).unwrap();
        let undo = left.encode_diff_v1(&right_before_undo).unwrap();
        right
            .apply_update_v1(&undo, CalculationOptions::default())
            .unwrap();
        assert_eq!(left.model(), right.model());
        assert_eq!(
            left.encode_state_vector_v1(),
            right.encode_state_vector_v1()
        );
        assert!(right.can_undo());
    }
}

#[test]
fn concurrent_disjoint_and_same_cell_edits_converge() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 301).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 302).unwrap();
    let baseline = left.encode_state_vector_v1();

    left.edit_cell(SheetId(0), cell("A1"), "20", CalculationOptions::default())
        .unwrap();
    right
        .edit_cell(SheetId(0), cell("A2"), "7", CalculationOptions::default())
        .unwrap();
    let from_left = left.encode_diff_v1(&baseline).unwrap();
    let from_right = right.encode_diff_v1(&baseline).unwrap();
    left.apply_update_v1(&from_right, CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(&from_left, CalculationOptions::default())
        .unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(left.cell(SheetId(0), cell("A1")).unwrap().input, "20");
    assert_eq!(left.cell(SheetId(0), cell("A2")).unwrap().input, "7");

    let left_before = left.encode_state_vector_v1();
    let right_before = right.encode_state_vector_v1();
    left.edit_cell(
        SheetId(0),
        cell("C1"),
        "left",
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .edit_cell(
            SheetId(0),
            cell("C1"),
            "right",
            CalculationOptions::default(),
        )
        .unwrap();
    let from_left = left.encode_diff_v1(&right_before).unwrap();
    let from_right = right.encode_diff_v1(&left_before).unwrap();
    left.apply_update_v1(&from_right, CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(&from_left, CalculationOptions::default())
        .unwrap();
    assert_eq!(left.model(), right.model());
    assert!(matches!(
        left.cell(SheetId(0), cell("C1")).unwrap().input.as_str(),
        "left" | "right"
    ));
}

#[test]
fn concurrent_style_and_content_changes_compose() {
    let bytes = sample_xlsx();
    let mut content = Workbook::open_collaborative(&bytes, 401).unwrap();
    let mut style = Workbook::open_collaborative(&bytes, 402).unwrap();
    let baseline = content.encode_state_vector_v1();

    content
        .edit_cell(SheetId(0), cell("A1"), "25", CalculationOptions::default())
        .unwrap();
    style
        .patch_range_style(
            SheetId(0),
            CellRange::new(cell("A1"), cell("A1")),
            StylePatch {
                bold: Some(true),
                ..StylePatch::default()
            },
            CalculationOptions::default(),
        )
        .unwrap();
    let content_update = content.encode_diff_v1(&baseline).unwrap();
    let style_update = style.encode_diff_v1(&baseline).unwrap();
    content
        .apply_update_v1(&style_update, CalculationOptions::default())
        .unwrap();
    style
        .apply_update_v1(&content_update, CalculationOptions::default())
        .unwrap();

    assert_eq!(content.model(), style.model());
    let composed = content
        .model()
        .sheet(SheetId(0))
        .unwrap()
        .cell(cell("A1"))
        .unwrap();
    assert_eq!(composed.value, CellValue::Number { value: 25.0 });
    assert_eq!(
        content
            .selection_formatting(SheetId(0), CellRange::new(cell("A1"), cell("A1")))
            .unwrap()
            .bold,
        Some(true)
    );
}

#[test]
fn collaborative_formatting_round_trips_and_matches_aggregation() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 403).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 404).unwrap();
    let range = CellRange::new(cell("A1"), cell("B2"));

    left.patch_range_style(
        SheetId(0),
        range,
        StylePatch {
            bold: Some(true),
            fill_color: Some("#ffcc00".into()),
            text_color: Some("#123456".into()),
            ..StylePatch::default()
        },
        CalculationOptions::default(),
    )
    .unwrap();
    left.set_range_number_format(
        SheetId(0),
        range,
        NumberFormatMutation::Custom {
            pattern: "0.0000".into(),
        },
        CalculationOptions::default(),
    )
    .unwrap();
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();

    assert_eq!(left.model(), right.model());
    assert_eq!(
        left.selection_formatting(SheetId(0), range).unwrap(),
        right.selection_formatting(SheetId(0), range).unwrap()
    );
    let formatting = right.selection_formatting(SheetId(0), range).unwrap();
    assert_eq!(formatting.bold, Some(true));
    assert_eq!(formatting.fill_color.as_deref(), Some("#ffcc00"));
    assert_eq!(formatting.text_color.as_deref(), Some("#123456"));
    assert_eq!(formatting.number_format, Some(NumberFormatKind::Custom));
    assert_eq!(formatting.number_format_pattern.as_deref(), Some("0.0000"));
}

#[test]
fn concurrent_formatting_restyles_converge_with_all_formats_available() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 405).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 406).unwrap();
    let baseline = left.encode_state_vector_v1();
    let range = CellRange::new(cell("A1"), cell("B2"));

    left.patch_range_style(
        SheetId(0),
        range,
        StylePatch {
            bold: Some(true),
            text_color: Some("#aa0000".into()),
            ..StylePatch::default()
        },
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .patch_range_style(
            SheetId(0),
            range,
            StylePatch {
                italic: Some(true),
                fill_color: Some("#00aa00".into()),
                ..StylePatch::default()
            },
            CalculationOptions::default(),
        )
        .unwrap();
    let left_update = left.encode_diff_v1(&baseline).unwrap();
    let right_update = right.encode_diff_v1(&baseline).unwrap();
    left.apply_update_v1(&right_update, CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(&left_update, CalculationOptions::default())
        .unwrap();

    assert_eq!(left.model(), right.model());
    assert_eq!(
        left.encode_state_as_update_v1(),
        right.encode_state_as_update_v1()
    );
    assert_eq!(left.model().styles.cell_xfs.len(), 3);
    assert_eq!(
        left.selection_formatting(SheetId(0), range).unwrap(),
        right.selection_formatting(SheetId(0), range).unwrap()
    );
}

#[test]
fn concurrent_identical_formats_are_content_deduplicated() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 407).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 408).unwrap();
    let baseline = left.encode_state_vector_v1();
    let patch = StylePatch {
        bold: Some(true),
        font_family: Some("Inter".into()),
        ..StylePatch::default()
    };

    left.patch_range_style(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        patch.clone(),
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .patch_range_style(
            SheetId(0),
            CellRange::new(cell("A2"), cell("A2")),
            patch,
            CalculationOptions::default(),
        )
        .unwrap();
    let left_update = left.encode_diff_v1(&baseline).unwrap();
    let right_update = right.encode_diff_v1(&baseline).unwrap();
    left.apply_update_v1(&right_update, CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(&left_update, CalculationOptions::default())
        .unwrap();

    assert_eq!(left.model(), right.model());
    let sheet = &left.model().sheets[0];
    assert_eq!(
        sheet.cell(cell("A1")).unwrap().style,
        sheet.cell(cell("A2")).unwrap().style
    );
    assert_eq!(left.model().styles.cell_xfs.len(), 2);
}

#[test]
fn collaborative_formatting_undo_is_local_origin_only() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 409).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 410).unwrap();

    left.patch_range_style(
        SheetId(0),
        CellRange::new(cell("A1"), cell("A1")),
        StylePatch {
            bold: Some(true),
            ..StylePatch::default()
        },
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .patch_range_style(
            SheetId(0),
            CellRange::new(cell("A2"), cell("A2")),
            StylePatch {
                fill_color: Some("#abcdef".into()),
                ..StylePatch::default()
            },
            CalculationOptions::default(),
        )
        .unwrap();
    let left_update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let right_update = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&right_update, CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(&left_update, CalculationOptions::default())
        .unwrap();
    let format = right
        .capture_format(SheetId(0), CellRange::new(cell("A1"), cell("A1")))
        .unwrap();
    right
        .apply_format(
            SheetId(0),
            CellRange::new(cell("A3"), cell("A3")),
            format,
            CalculationOptions::default(),
        )
        .unwrap();
    let reused_format = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&reused_format, CalculationOptions::default())
        .unwrap();
    let right_before_undo = right.encode_state_vector_v1();

    assert!(left.undo(CalculationOptions::default()).unwrap().applied);
    let undo = left.encode_diff_v1(&right_before_undo).unwrap();
    right
        .apply_update_v1(&undo, CalculationOptions::default())
        .unwrap();

    assert_eq!(left.model(), right.model());
    let a1 = left
        .selection_formatting(SheetId(0), CellRange::new(cell("A1"), cell("A1")))
        .unwrap();
    let a2 = left
        .selection_formatting(SheetId(0), CellRange::new(cell("A2"), cell("A2")))
        .unwrap();
    let a3 = left
        .selection_formatting(SheetId(0), CellRange::new(cell("A3"), cell("A3")))
        .unwrap();
    assert_eq!(a1.bold, Some(false));
    assert_eq!(a2.fill_color.as_deref(), Some("#abcdef"));
    assert_eq!(a3.bold, Some(true));
}

#[test]
fn style_edits_do_not_publish_recalculated_formula_caches_as_content() {
    let bytes = sample_xlsx();
    for (formula_client, style_client) in [(411, 412), (422, 421)] {
        let mut formula = Workbook::open_collaborative_recalculated(
            &bytes,
            formula_client,
            CalculationOptions::default(),
        )
        .unwrap();
        let mut style = Workbook::open_collaborative_recalculated(
            &bytes,
            style_client,
            CalculationOptions::default(),
        )
        .unwrap();
        let baseline = formula.encode_state_vector_v1();

        formula
            .edit_cell(
                SheetId(0),
                cell("B1"),
                "=SUM(A1:A2)+1",
                CalculationOptions::default(),
            )
            .unwrap();
        style
            .apply_ops(
                vec![Op::SetCell {
                    sheet: SheetId(0),
                    at: cell("B1"),
                    cell: CellState {
                        value: CellValue::Number { value: 15.0 },
                        formula: Some("SUM(A1:A2)".into()),
                        style: Some(0),
                    },
                }],
                CalculationOptions::default(),
            )
            .unwrap();

        let formula_update = formula.encode_diff_v1(&baseline).unwrap();
        let style_update = style.encode_diff_v1(&baseline).unwrap();
        formula
            .apply_update_v1(&style_update, CalculationOptions::default())
            .unwrap();
        style
            .apply_update_v1(&formula_update, CalculationOptions::default())
            .unwrap();

        assert_eq!(formula.model(), style.model());
        let composed = formula.model().sheets[0].cell(cell("B1")).unwrap();
        assert_eq!(composed.formula.as_deref(), Some("SUM(A1:A2)+1"));
        assert_eq!(composed.style, Some(0));
    }
}

#[test]
fn remote_formulas_recalculate_locally_and_save_current_caches() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 501).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 502).unwrap();

    left.edit_cell(
        SheetId(0),
        cell("B1"),
        "=A1*2",
        CalculationOptions::default(),
    )
    .unwrap();
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_eq!(right.cell(SheetId(0), cell("B1")).unwrap().input, "=A1*2");
    assert_eq!(
        right.model().sheets[0].cell(cell("B1")).unwrap().value,
        CellValue::Number { value: 20.0 }
    );

    let shared_before_recalc = right.encode_state_as_update_v1();
    right.recalculate_all(CalculationOptions::default());
    assert_eq!(right.encode_state_as_update_v1(), shared_before_recalc);
    let reopened = Workbook::open(&right.save().unwrap()).unwrap();
    assert_eq!(
        reopened.model().sheets[0].cell(cell("B1")).unwrap().value,
        CellValue::Number { value: 20.0 }
    );
}

#[test]
fn remote_changed_cells_compare_against_the_current_projection() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative_recalculated(&bytes, 511, options).unwrap();
    let mut right = Workbook::open_collaborative_recalculated(&bytes, 512, options).unwrap();

    left.edit_cell(SheetId(0), cell("A1"), "20", options)
        .unwrap();
    let first = right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(
        first.changed,
        [
            betteroffice_xlsx::CellAddress {
                sheet: SheetId(0),
                cell: cell("A1"),
            },
            betteroffice_xlsx::CellAddress {
                sheet: SheetId(0),
                cell: cell("B1"),
            },
        ]
    );

    left.edit_cell(SheetId(1), cell("A1"), "unrelated", options)
        .unwrap();
    let second = right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(
        second.changed,
        [betteroffice_xlsx::CellAddress {
            sheet: SheetId(1),
            cell: cell("A1"),
        }]
    );
}

#[test]
fn duplicate_and_reversed_update_delivery_are_safe() {
    let bytes = sample_xlsx();
    let mut source = Workbook::open_collaborative(&bytes, 601).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 602).unwrap();
    let events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&events);
    let _subscription = source
        .observe_update_v1(move |event| observed.lock().unwrap().push(event))
        .unwrap();

    source
        .edit_cell(SheetId(0), cell("A1"), "31", CalculationOptions::default())
        .unwrap();
    source
        .edit_cell(SheetId(0), cell("A2"), "9", CalculationOptions::default())
        .unwrap();
    let updates = events
        .lock()
        .unwrap()
        .iter()
        .map(|event| event.update.clone())
        .collect::<Vec<_>>();
    assert_eq!(updates.len(), 2);

    let remote_events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&remote_events);
    let _remote_subscription = target
        .observe_update_v1(move |event| observed.lock().unwrap().push(event))
        .unwrap();
    let state_vector = target.encode_state_vector_v1();
    assert!(
        target
            .apply_update_v1(&updates[1], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("A1")).unwrap().input, "");
    assert_eq!(target.cell(SheetId(0), cell("A2")).unwrap().input, "");
    assert_eq!(target.encode_state_vector_v1(), state_vector);
    assert_eq!(remote_events.lock().unwrap().len(), 1);
    assert!(
        target
            .apply_update_v1(&updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.model(), source.model());
    assert_eq!(remote_events.lock().unwrap().len(), 3);
    assert_eq!(
        remote_events.lock().unwrap()[0].origin,
        UpdateOrigin::Remote
    );
    assert!(
        !target
            .apply_update_v1(&updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert!(
        !target
            .apply_update_v1(&updates[1], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(remote_events.lock().unwrap().len(), 3);
}

#[test]
fn malformed_and_structural_remote_updates_roll_back_every_facade_state() {
    let bytes = sample_xlsx();
    let mut workbook = Workbook::open_collaborative(&bytes, 701).unwrap();
    workbook.set_active_sheet(SheetId(1)).unwrap();
    workbook
        .edit_cell(SheetId(0), cell("A2"), "8", CalculationOptions::default())
        .unwrap();
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A1"),
                    input: "99".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();

    let assert_unchanged =
        |workbook: &Workbook,
         model: &WorkbookModel,
         state: &[u8],
         calculation: &betteroffice_xlsx::CalculationResult| {
            assert_eq!(workbook.model(), model);
            assert_eq!(workbook.encode_state_as_update_v1(), state);
            assert_eq!(workbook.active_sheet(), SheetId(1));
            assert!(workbook.can_undo());
            assert!(!workbook.can_redo());
            assert_eq!(workbook.proposals().len(), 1);
            assert_eq!(workbook.last_calculation(), calculation);
        };
    let model = workbook.model().clone();
    let state = workbook.encode_state_as_update_v1();
    let calculation = workbook.last_calculation().clone();
    assert!(matches!(
        workbook.apply_update_v1(&[0xff], CalculationOptions::default()),
        Err(Error::InvalidUpdate(_))
    ));
    assert_unchanged(&workbook, &model, &state, &calculation);

    let mut structural = Workbook::open(&bytes).unwrap();
    structural
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(0),
                name: "Renamed".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let update = structural
        .encode_diff_v1(&workbook.encode_state_vector_v1())
        .unwrap();
    assert!(matches!(
        workbook.apply_update_v1(&update, CalculationOptions::default()),
        Err(Error::CollaborativeStructureChanged)
    ));
    assert_unchanged(&workbook, &model, &state, &calculation);

    let mut shifted = Workbook::open(&bytes).unwrap();
    shifted
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let update = shifted
        .encode_diff_v1(&workbook.encode_state_vector_v1())
        .unwrap();
    assert!(matches!(
        workbook.apply_update_v1(&update, CalculationOptions::default()),
        Err(Error::CollaborativeStructureChanged)
    ));
    assert_unchanged(&workbook, &model, &state, &calculation);
}

#[test]
fn rejected_update_preserves_unrelated_valid_causal_backlog() {
    let bytes = sample_xlsx();
    let mut source = Workbook::open_collaborative(&bytes, 741).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 742).unwrap();
    let updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&updates);
    let _subscription = source
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();

    source
        .edit_cell(SheetId(0), cell("C3"), "one", CalculationOptions::default())
        .unwrap();
    source
        .edit_cell(SheetId(0), cell("C3"), "two", CalculationOptions::default())
        .unwrap();
    let updates = updates.lock().unwrap().clone();
    assert_eq!(updates.len(), 2);
    assert!(
        !target
            .apply_update_v1(&updates[1], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert!(
        !target
            .apply_update_v1(&updates[1], CalculationOptions::default())
            .unwrap()
            .applied
    );

    let mut structural = Workbook::open(&bytes).unwrap();
    structural
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let invalid = structural
        .encode_diff_v1(&target.encode_state_vector_v1())
        .unwrap();
    assert!(matches!(
        target.apply_update_v1(&invalid, CalculationOptions::default()),
        Err(Error::CollaborativeStructureChanged)
    ));

    assert!(
        target
            .apply_update_v1(&updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("C3")).unwrap().input, "two");
}

#[test]
fn independent_pending_chains_resolve_without_blocking_each_other() {
    let bytes = sample_xlsx();
    let mut first = Workbook::open_collaborative(&bytes, 743).unwrap();
    let mut second = Workbook::open_collaborative(&bytes, 744).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 745).unwrap();
    let first_updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&first_updates);
    let _first_subscription = first
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    let second_updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&second_updates);
    let _second_subscription = second
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();

    first
        .edit_cell(SheetId(0), cell("C4"), "one", CalculationOptions::default())
        .unwrap();
    first
        .edit_cell(SheetId(0), cell("C4"), "two", CalculationOptions::default())
        .unwrap();
    second
        .edit_cell(
            SheetId(0),
            cell("C5"),
            "three",
            CalculationOptions::default(),
        )
        .unwrap();
    second
        .edit_cell(
            SheetId(0),
            cell("C5"),
            "four",
            CalculationOptions::default(),
        )
        .unwrap();
    let first_updates = first_updates.lock().unwrap().clone();
    let second_updates = second_updates.lock().unwrap().clone();

    assert!(
        !target
            .apply_update_v1(&first_updates[1], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert!(
        !target
            .apply_update_v1(&second_updates[1], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert!(
        target
            .apply_update_v1(&second_updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("C5")).unwrap().input, "four");
    assert_eq!(target.cell(SheetId(0), cell("C4")).unwrap().input, "");

    assert!(
        target
            .apply_update_v1(&first_updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("C4")).unwrap().input, "two");
}

#[test]
fn applicable_clients_in_a_partially_pending_update_are_not_blocked() {
    let bytes = sample_xlsx();
    let mut delayed = Workbook::open_collaborative(&bytes, 746).unwrap();
    let mut ready = Workbook::open_collaborative(&bytes, 747).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 748).unwrap();
    let delayed_updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&delayed_updates);
    let _delayed_subscription = delayed
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    let ready_updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&ready_updates);
    let _ready_subscription = ready
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();

    delayed
        .edit_cell(SheetId(0), cell("D1"), "one", CalculationOptions::default())
        .unwrap();
    delayed
        .edit_cell(SheetId(0), cell("D1"), "two", CalculationOptions::default())
        .unwrap();
    ready
        .edit_cell(
            SheetId(0),
            cell("D2"),
            "ready",
            CalculationOptions::default(),
        )
        .unwrap();
    let delayed_updates = delayed_updates.lock().unwrap().clone();
    let ready_updates = ready_updates.lock().unwrap().clone();
    let merged = YrsUpdate::merge_updates([
        YrsUpdate::decode_v1(&delayed_updates[1]).unwrap(),
        YrsUpdate::decode_v1(&ready_updates[0]).unwrap(),
    ])
    .encode_v1();

    assert!(
        target
            .apply_update_v1(&merged, CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("D2")).unwrap().input, "ready");
    assert_eq!(target.cell(SheetId(0), cell("D1")).unwrap().input, "");

    assert!(
        target
            .apply_update_v1(&delayed_updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("D1")).unwrap().input, "two");
}

#[test]
fn newly_applicable_clients_in_a_buffered_merged_update_are_committed() {
    let bytes = sample_xlsx();
    let mut delayed = Workbook::open_collaborative(&bytes, 749).unwrap();
    let mut ready = Workbook::open_collaborative(&bytes, 750).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 753).unwrap();
    let delayed_updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&delayed_updates);
    let _delayed_subscription = delayed
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    let ready_updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&ready_updates);
    let _ready_subscription = ready
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();

    delayed
        .edit_cell(SheetId(0), cell("D3"), "one", CalculationOptions::default())
        .unwrap();
    delayed
        .edit_cell(SheetId(0), cell("D3"), "two", CalculationOptions::default())
        .unwrap();
    ready
        .edit_cell(
            SheetId(0),
            cell("D4"),
            "three",
            CalculationOptions::default(),
        )
        .unwrap();
    ready
        .edit_cell(
            SheetId(0),
            cell("D4"),
            "four",
            CalculationOptions::default(),
        )
        .unwrap();
    let delayed_updates = delayed_updates.lock().unwrap().clone();
    let ready_updates = ready_updates.lock().unwrap().clone();
    let merged = YrsUpdate::merge_updates([
        YrsUpdate::decode_v1(&delayed_updates[1]).unwrap(),
        YrsUpdate::decode_v1(&ready_updates[1]).unwrap(),
    ])
    .encode_v1();

    assert!(
        !target
            .apply_update_v1(&merged, CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert!(
        target
            .apply_update_v1(&ready_updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("D4")).unwrap().input, "four");
    assert_eq!(target.cell(SheetId(0), cell("D3")).unwrap().input, "");
    let mut mirror = Workbook::open_collaborative(&bytes, 759).unwrap();
    mirror
        .apply_update_v1(
            &target.encode_state_as_update_v1(),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(mirror.model(), target.model());

    assert!(
        target
            .apply_update_v1(&delayed_updates[0], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.cell(SheetId(0), cell("D3")).unwrap().input, "two");
}

#[test]
fn wholly_pending_updates_do_not_reemit_existing_tombstones() {
    let bytes = sample_xlsx();
    let mut remote = Workbook::open_collaborative(&bytes, 754).unwrap();
    let mut local = Workbook::open_collaborative(&bytes, 755).unwrap();
    local
        .edit_cell(
            SheetId(0),
            cell("A1"),
            "local",
            CalculationOptions::default(),
        )
        .unwrap();
    local
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A2"),
                    input: "proposal".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();
    let remote_updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&remote_updates);
    let _remote_subscription = remote
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    remote
        .edit_cell(SheetId(0), cell("E1"), "one", CalculationOptions::default())
        .unwrap();
    remote
        .edit_cell(SheetId(0), cell("E1"), "two", CalculationOptions::default())
        .unwrap();
    let pending = remote_updates.lock().unwrap()[1].clone();
    let local_events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&local_events);
    let _local_subscription = local
        .observe_update_v1(move |event| observed.lock().unwrap().push(event))
        .unwrap();
    let state = local.encode_state_as_update_v1();

    let result = local
        .apply_update_v1(&pending, CalculationOptions::default())
        .unwrap();
    assert!(!result.applied);
    assert_eq!(local.encode_state_as_update_v1(), state);
    assert_eq!(local.proposals().len(), 1);
    assert!(local_events.lock().unwrap().is_empty());
}

#[test]
fn unresolved_invalid_updates_never_enter_live_yrs_state() {
    let bytes = sample_xlsx();
    let mut source = Workbook::open(&bytes).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 751).unwrap();
    let events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&events);
    let _subscription = source
        .observe_update_v1(move |event| observed.lock().unwrap().push(event))
        .unwrap();

    source
        .apply_ops(
            vec![Op::AddSheet {
                index: 1,
                name: "Added".into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    source
        .edit_cell(SheetId(1), cell("A1"), "17", CalculationOptions::default())
        .unwrap();
    let updates = events
        .lock()
        .unwrap()
        .iter()
        .map(|event| event.update.clone())
        .collect::<Vec<_>>();
    assert_eq!(updates.len(), 2);

    let state = target.encode_state_as_update_v1();
    assert!(
        !target
            .apply_update_v1(&updates[1], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(target.encode_state_as_update_v1(), state);
    assert!(matches!(
        target.apply_update_v1(&updates[0], CalculationOptions::default()),
        Err(Error::CollaborativeStructureChanged)
    ));
    assert_eq!(target.encode_state_as_update_v1(), state);
    assert_eq!(target.sheet_id("Data"), Some(SheetId(0)));

    let mut valid = Workbook::open_collaborative(&bytes, 752).unwrap();
    valid
        .edit_cell(SheetId(0), cell("A2"), "18", CalculationOptions::default())
        .unwrap();
    let update = valid
        .encode_diff_v1(&target.encode_state_vector_v1())
        .unwrap();
    assert!(
        target
            .apply_update_v1(&update, CalculationOptions::default())
            .unwrap()
            .applied
    );
}

#[test]
fn effective_remote_updates_preserve_proposals_and_guard_stale_targets() {
    let bytes = sample_xlsx();
    let mut remote = Workbook::open_collaborative(&bytes, 801).unwrap();
    let mut local = Workbook::open_collaborative(&bytes, 802).unwrap();
    local.set_active_sheet(SheetId(1)).unwrap();
    local
        .edit_cell(SheetId(0), cell("A2"), "11", CalculationOptions::default())
        .unwrap();
    assert!(local.can_undo());
    assert!(!local.can_redo());
    local
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell("A1"),
                    input: "40".into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap();

    remote
        .edit_cell(SheetId(0), cell("A1"), "44", CalculationOptions::default())
        .unwrap();
    let update = remote
        .encode_diff_v1(&local.encode_state_vector_v1())
        .unwrap();
    local
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert!(local.can_undo());
    assert!(!local.can_redo());
    assert_eq!(local.proposals().len(), 1);
    assert!(matches!(
        local.accept_proposal("p1", false, CalculationOptions::default()),
        Err(Error::StaleProposal(_))
    ));
    assert_eq!(local.active_sheet(), SheetId(1));
    assert!(local.undo(CalculationOptions::default()).unwrap().applied);
    assert_eq!(local.cell(SheetId(0), cell("A1")).unwrap().input, "44");
    assert_eq!(local.cell(SheetId(0), cell("A2")).unwrap().input, "5");
}

#[test]
fn update_observers_receive_one_owned_event_with_classified_origin() {
    let bytes = sample_xlsx();
    let mut left = Workbook::open_collaborative(&bytes, 901).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 902).unwrap();
    let local_events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&local_events);
    let local_subscription = left
        .observe_update_v1(move |event| observed.lock().unwrap().push(event))
        .unwrap();

    left.edit_cells(
        SheetId(0),
        &[
            CellInput {
                cell: cell("A1"),
                input: "12".into(),
            },
            CellInput {
                cell: cell("A2"),
                input: "6".into(),
            },
        ],
        CalculationOptions::default(),
    )
    .unwrap();
    left.recalculate_all(CalculationOptions::default());
    let local_update = {
        let events = local_events.lock().unwrap();
        assert_eq!(events.len(), 1);
        assert_eq!(events[0].origin, UpdateOrigin::Local);
        events[0].update.clone()
    };

    let remote_events = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&remote_events);
    let _remote_subscription = right
        .observe_update_v1(move |event| observed.lock().unwrap().push(event))
        .unwrap();
    right
        .apply_update_v1(&local_update, CalculationOptions::default())
        .unwrap();
    let events = remote_events.lock().unwrap();
    assert_eq!(events.len(), 1);
    assert_eq!(events[0].origin, UpdateOrigin::Remote);
    assert_eq!(events[0].update, local_update);
    drop(events);

    drop(local_subscription);
    left.edit_cell(SheetId(0), cell("A1"), "13", CalculationOptions::default())
        .unwrap();
    assert_eq!(local_events.lock().unwrap().len(), 1);
}

#[test]
fn panicking_native_observers_do_not_split_authority_and_projection() {
    let bytes = sample_xlsx();
    let mut left =
        Workbook::open_collaborative_recalculated(&bytes, 911, CalculationOptions::default())
            .unwrap();
    let mut right =
        Workbook::open_collaborative_recalculated(&bytes, 912, CalculationOptions::default())
            .unwrap();
    let local_calls = Arc::new(AtomicUsize::new(0));
    let remote_calls = Arc::new(AtomicUsize::new(0));

    let _local_panic = left
        .observe_update_v1(|_| panic!("local observer panic"))
        .unwrap();
    let observed = Arc::clone(&local_calls);
    let _local_after = left
        .observe_update_v1(move |_| {
            observed.fetch_add(1, Ordering::SeqCst);
        })
        .unwrap();
    let _remote_panic = right
        .observe_update_v1(|_| panic!("remote observer panic"))
        .unwrap();
    let observed = Arc::clone(&remote_calls);
    let _remote_after = right
        .observe_update_v1(move |_| {
            observed.fetch_add(1, Ordering::SeqCst);
        })
        .unwrap();

    for (address, input) in [("C4", "first"), ("C5", "second")] {
        left.edit_cell(
            SheetId(0),
            cell(address),
            input,
            CalculationOptions::default(),
        )
        .unwrap();
        let update = left
            .encode_diff_v1(&right.encode_state_vector_v1())
            .unwrap();
        right
            .apply_update_v1(&update, CalculationOptions::default())
            .unwrap();
        assert_eq!(left.model(), right.model());
        assert_eq!(
            left.encode_state_as_update_v1(),
            right.encode_state_as_update_v1()
        );
    }

    assert_eq!(local_calls.load(Ordering::SeqCst), 2);
    assert_eq!(remote_calls.load(Ordering::SeqCst), 2);
    assert_eq!(
        Workbook::open(&right.save().unwrap()).unwrap().model(),
        right.model()
    );
}

#[test]
fn collaborative_mode_rejects_all_structural_ops_before_mutation() {
    let bytes = sample_xlsx();
    let mut workbook = Workbook::open_collaborative(&bytes, 1001).unwrap();
    let structural_ops = vec![
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::DeleteRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::InsertCols {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::DeleteCols {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::RemoveSheet { index: 1 },
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "Renamed".into(),
        },
        Op::RestoreSheet {
            sheet: SheetId(0),
            name: "Restored".into(),
            formulas: Vec::new(),
        },
    ];
    let model = workbook.model().clone();
    let state = workbook.encode_state_as_update_v1();
    assert!(matches!(
        workbook.apply_ops(
            vec![Op::AddSheet {
                index: 1,
                name: "Added".into(),
            }],
            CalculationOptions::default(),
        ),
        Err(Error::CollaborativeSheetPosition)
    ));
    assert_eq!(workbook.model(), &model);
    assert_eq!(workbook.encode_state_as_update_v1(), state);
    for op in structural_ops {
        assert!(matches!(
            workbook.apply_ops(vec![op], CalculationOptions::default()),
            Err(Error::CollaborativeStructureOperation)
        ));
        assert_eq!(workbook.model(), &model);
        assert_eq!(workbook.encode_state_as_update_v1(), state);
        assert!(!workbook.can_undo());
    }

    assert!(
        workbook
            .apply_ops(
                vec![
                    Op::SetColWidth {
                        sheet: SheetId(0),
                        col: 0,
                        width: Some(22.0),
                    },
                    Op::SetRowHeight {
                        sheet: SheetId(0),
                        row: 0,
                        height: Some(24.0),
                    },
                ],
                CalculationOptions::default(),
            )
            .unwrap()
            .applied
    );
}

#[test]
fn collaborative_freeze_panes_converge_undo_and_reopen_without_unfreezing_axes() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1002).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1003).unwrap();
    let pane = Some(FreezePane::new(1, 0, cell("A2")));
    assert!(
        left.apply_ops(
            vec![Op::SetFreezePane {
                sheet: SheetId(0),
                pane
            }],
            options
        )
        .unwrap()
        .applied
    );
    assert_eq!(left.model().sheets[0].freeze_pane, pane);
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(right.model().sheets[0].freeze_pane, pane);
    assert_eq!(
        Workbook::open(&right.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .freeze_pane,
        pane
    );

    assert!(left.undo(options).unwrap().applied);
    assert_eq!(left.model().sheets[0].freeze_pane, None);
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(right.model().sheets[0].freeze_pane, None);
    assert!(left.redo(options).unwrap().applied);
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(right.model().sheets[0].freeze_pane, pane);

    let state = right.encode_state_as_update_v1();
    let mut shifted = Workbook::open(&bytes).unwrap();
    shifted
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            options,
        )
        .unwrap();
    assert!(matches!(
        right.apply_update_v1(
            &shifted
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options
        ),
        Err(Error::CollaborativeStructureChanged)
    ));
    assert_eq!(right.encode_state_as_update_v1(), state);
}

#[test]
fn collaborative_merges_converge_undo_and_reopen() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1101).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1102).unwrap();
    let range = CellRange::parse_a1("A1:B2").unwrap();
    assert!(
        left.apply_ops(
            vec![Op::MergeCells {
                sheet: SheetId(0),
                range
            }],
            options
        )
        .unwrap()
        .applied
    );
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(left.model().sheets[0].merges, vec![range]);
    assert_eq!(left.model(), right.model());
    assert_eq!(
        Workbook::open(&right.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .merges,
        vec![range]
    );

    assert!(left.undo(options).unwrap().applied);
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert!(left.model().sheets[0].merges.is_empty());
    assert_eq!(left.model(), right.model());
    assert!(left.redo(options).unwrap().applied);
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(right.model().sheets[0].merges, vec![range]);
}

fn internal_link(range: &str, target: &str) -> Hyperlink {
    Hyperlink {
        range: CellRange::parse_a1(range).unwrap(),
        external_target: None,
        location: Some(target.into()),
        tooltip: Some("Open destination".into()),
        display: Some("Go".into()),
    }
}

#[test]
fn collaborative_hyperlinks_converge_undo_and_reopen() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1201).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1202).unwrap();
    let first = internal_link("A1", "Empty!A1");
    let second = internal_link("D4", "Data!B1");
    let baseline = left.encode_state_vector_v1();
    assert!(
        left.set_hyperlink(SheetId(0), first.clone(), options)
            .unwrap()
            .applied
    );
    assert!(
        right
            .set_hyperlink(SheetId(0), second.clone(), options)
            .unwrap()
            .applied
    );
    let left_update = left.encode_diff_v1(&baseline).unwrap();
    let right_update = right.encode_diff_v1(&baseline).unwrap();
    left.apply_update_v1(&right_update, options).unwrap();
    right.apply_update_v1(&left_update, options).unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(
        left.model().sheets[0].hyperlinks,
        vec![first.clone(), second.clone()]
    );

    assert!(left.undo(options).unwrap().applied);
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    assert_eq!(left.model().sheets[0].hyperlinks, vec![second.clone()]);
    assert_eq!(left.model(), right.model());
    assert_eq!(
        Workbook::open(&right.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .hyperlinks,
        vec![second.clone()]
    );

    assert!(
        right
            .remove_hyperlink(SheetId(0), second.range, options)
            .unwrap()
            .applied
    );
    left.apply_update_v1(
        &right
            .encode_diff_v1(&left.encode_state_vector_v1())
            .unwrap(),
        options,
    )
    .unwrap();
    assert!(left.model().sheets[0].hyperlinks.is_empty());
    assert_eq!(left.model(), right.model());
}

#[test]
fn anchored_hyperlink_ops_match_in_both_modes() {
    for collaborative in [false, true] {
        let mut model = WorkbookModel::default();
        model.sheets.push(Sheet::new("Data"));
        let mut editor = if collaborative {
            Workbook::from_model_collaborative(model, 1250)
        } else {
            Workbook::from_model(model)
        }
        .unwrap();
        let options = CalculationOptions::default();
        editor
            .set_hyperlink(SheetId(0), internal_link("$A$1:$B$2", "Data!D1"), options)
            .unwrap();
        assert_eq!(
            editor.model().sheets[0].hyperlinks[0].range.to_a1(),
            "A1:B2"
        );
        editor
            .remove_hyperlink(SheetId(0), CellRange::parse_a1("$A1:B$2").unwrap(), options)
            .unwrap();
        assert!(editor.model().sheets[0].hyperlinks.is_empty());
    }
}

#[test]
fn anchored_imported_hyperlink_ranges_are_normalized_before_collaboration() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.hyperlinks.push(internal_link("$A$1", "Data!D1"));
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut left = Workbook::open_collaborative(&bytes, 1254).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1255).unwrap();
    assert_eq!(left.model().sheets[0].hyperlinks[0].range.to_a1(), "A1");
    let before = right.encode_state_vector_v1();
    let replacement = internal_link("A1", "Data!D2");
    left.set_hyperlink(
        SheetId(0),
        replacement.clone(),
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .apply_update_v1(
            &left.encode_diff_v1(&before).unwrap(),
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(right.model().sheets[0].hyperlinks, vec![replacement]);
    assert_eq!(left.model(), right.model());
}

#[test]
fn imported_empty_hyperlink_fields_allow_edits_undo_and_redo_in_both_modes() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><hyperlinks><hyperlink ref="A1" location="Data!D1" tooltip="" display=""/></hyperlinks></worksheet>"#.to_vec(),
    );
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    for collaborative in [false, true] {
        let mut editor = if collaborative {
            Workbook::open_collaborative(&bytes, 1256)
        } else {
            Workbook::open(&bytes)
        }
        .unwrap();
        let original = editor.model().sheets[0].hyperlinks.clone();
        assert_eq!(original[0].tooltip.as_deref(), Some(""));
        assert_eq!(original[0].display.as_deref(), Some(""));
        let options = CalculationOptions::default();
        let added = internal_link("B2", "Data!D2");
        editor
            .set_hyperlink(SheetId(0), added.clone(), options)
            .unwrap();
        let expected = vec![original[0].clone(), added];
        assert_eq!(editor.model().sheets[0].hyperlinks, expected);
        editor.undo(options).unwrap();
        assert_eq!(editor.model().sheets[0].hyperlinks, original);
        editor.redo(options).unwrap();
        assert_eq!(editor.model().sheets[0].hyperlinks, expected);
    }
}

#[test]
fn bulk_anchored_hyperlink_baselines_refuse_single_link_edits_atomically_in_both_modes() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut source = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    let original = internal_link("$A$1", "Data!D1");
    source
        .apply_ops(
            vec![Op::SetHyperlinks {
                sheet: SheetId(0),
                hyperlinks: vec![original.clone()],
            }],
            options,
        )
        .unwrap();
    assert_eq!(source.model().sheets[0].hyperlinks, vec![original]);
    for collaborative in [false, true] {
        let model = source.model().clone();
        let mut editor = if collaborative {
            Workbook::from_model_collaborative(model, 1257)
        } else {
            Workbook::from_model(model)
        }
        .unwrap();
        for address in ["A1", "B2"] {
            for remove in [false, true] {
                let before = editor.model().clone();
                let state = editor.encode_state_as_update_v1();
                let vector = editor.encode_state_vector_v1();
                let result = if remove {
                    editor.remove_hyperlink(
                        SheetId(0),
                        CellRange::parse_a1(address).unwrap(),
                        options,
                    )
                } else {
                    editor.set_hyperlink(SheetId(0), internal_link(address, "Data!D2"), options)
                };
                assert!(
                    result
                        .unwrap_err()
                        .to_string()
                        .contains("anchored imported hyperlinks")
                );
                assert_eq!(editor.model(), &before);
                assert_eq!(editor.encode_state_as_update_v1(), state);
                assert_eq!(editor.encode_state_vector_v1(), vector);
            }
        }
    }
    source.undo(options).unwrap();
    assert!(source.model().sheets[0].hyperlinks.is_empty());
    source.redo(options).unwrap();
    assert_eq!(source.model().sheets[0].hyperlinks[0].range.to_a1(), "$A$1");
}

#[test]
fn empty_optional_hyperlink_fields_are_refused_locally() {
    for collaborative in [false, true] {
        for field in 0..4 {
            let mut model = WorkbookModel::default();
            model.sheets.push(Sheet::new("Data"));
            let mut editor = if collaborative {
                Workbook::from_model_collaborative(model, 1251)
            } else {
                Workbook::from_model(model)
            }
            .unwrap();
            let mut link = internal_link("A1", "Data!D1");
            link.external_target = Some("https://example.com".into());
            match field {
                0 => link.external_target = Some(String::new()),
                1 => link.location = Some(String::new()),
                2 => link.tooltip = Some(String::new()),
                _ => link.display = Some(String::new()),
            }
            let before = editor.encode_state_as_update_v1();
            assert!(
                editor
                    .set_hyperlink(SheetId(0), link, CalculationOptions::default())
                    .is_err()
            );
            assert!(editor.model().sheets[0].hyperlinks.is_empty());
            assert_eq!(editor.encode_state_as_update_v1(), before);
        }
    }
}

#[test]
fn hyperlink_replace_and_undo_preserve_imported_order_and_sheet_bytes() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.hyperlinks = vec![
        internal_link("D4:E5", "Data!D1"),
        internal_link("A1:B2", "Data!D2"),
    ];
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    for collaborative in [false, true] {
        for remove in [false, true] {
            let mut editor = if collaborative {
                Workbook::open_collaborative(&bytes, 1252)
            } else {
                Workbook::open(&bytes)
            }
            .unwrap();
            let before = editor.model().sheets[0].hyperlinks.clone();
            let options = CalculationOptions::default();
            if remove {
                editor
                    .remove_hyperlink(SheetId(0), before[0].range, options)
                    .unwrap();
            } else {
                let replacement = internal_link("D4:E5", "Data!D3");
                editor
                    .set_hyperlink(SheetId(0), replacement.clone(), options)
                    .unwrap();
                assert_eq!(
                    editor.model().sheets[0].hyperlinks,
                    vec![replacement, before[1].clone()]
                );
            }
            editor.undo(options).unwrap();
            assert_eq!(editor.model().sheets[0].hyperlinks, before);
            let saved = editor.save().unwrap();
            let original_parts = ooxml_opc::unzip_parts(&bytes)
                .unwrap()
                .into_iter()
                .collect::<BTreeMap<_, _>>();
            let saved_parts = ooxml_opc::unzip_parts(&saved)
                .unwrap()
                .into_iter()
                .collect::<BTreeMap<_, _>>();
            assert_eq!(
                saved_parts.get("xl/worksheets/sheet1.xml"),
                original_parts.get("xl/worksheets/sheet1.xml")
            );
        }
    }
}

#[test]
fn duplicate_imported_hyperlinks_refuse_set_and_remove_atomically() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.hyperlinks = vec![
        internal_link("A1", "Data!D1"),
        internal_link("A1", "Data!D2"),
    ];
    model.sheets.push(sheet);
    let mut editor = Workbook::from_model_collaborative(model, 1253).unwrap();
    for remove in [false, true] {
        let before = editor.model().clone();
        let state = editor.encode_state_as_update_v1();
        let options = CalculationOptions::default();
        let result = if remove {
            editor.remove_hyperlink(SheetId(0), CellRange::parse_a1("A1").unwrap(), options)
        } else {
            editor.set_hyperlink(SheetId(0), internal_link("A1", "Data!D2"), options)
        };
        assert!(
            result
                .unwrap_err()
                .to_string()
                .contains("overlapping imported hyperlinks")
        );
        assert_eq!(editor.model(), &before);
        assert_eq!(editor.encode_state_as_update_v1(), state);
    }
}

#[test]
fn overlapping_concurrent_hyperlinks_project_identically() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1203).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1204).unwrap();
    let first = internal_link("A1:B2", "Empty!A1");
    let second = internal_link("B2:C3", "Data!B1");
    let baseline = left.encode_state_vector_v1();
    left.set_hyperlink(SheetId(0), first.clone(), options)
        .unwrap();
    right.set_hyperlink(SheetId(0), second, options).unwrap();
    let left_update = left.encode_diff_v1(&baseline).unwrap();
    let right_update = right.encode_diff_v1(&baseline).unwrap();
    right.apply_update_v1(&left_update, options).unwrap();
    left.apply_update_v1(&right_update, options).unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(left.model().sheets[0].hyperlinks, vec![first]);
}

#[test]
fn imported_external_hyperlink_can_be_replaced_removed_and_restored() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    let original = Hyperlink {
        range: CellRange::parse_a1("A1").unwrap(),
        external_target: Some("https://example.com/original".into()),
        location: None,
        tooltip: None,
        display: Some("Original".into()),
    };
    sheet.hyperlinks.push(original.clone());
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let options = CalculationOptions::default();
    let mut editor = Workbook::open_collaborative(&bytes, 1205).unwrap();
    let replacement = Hyperlink {
        external_target: Some("https://example.com/revised".into()),
        display: Some("Revised".into()),
        ..original.clone()
    };
    assert!(
        editor
            .set_hyperlink(SheetId(0), replacement.clone(), options)
            .unwrap()
            .applied
    );
    assert_eq!(
        Workbook::open(&editor.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .hyperlinks,
        vec![replacement.clone()]
    );
    assert!(
        editor
            .remove_hyperlink(SheetId(0), original.range, options)
            .unwrap()
            .applied
    );
    assert!(
        Workbook::open(&editor.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .hyperlinks
            .is_empty()
    );
    assert!(editor.undo(options).unwrap().applied);
    assert_eq!(editor.model().sheets[0].hyperlinks, vec![replacement]);
}

#[test]
fn overlapping_imported_hyperlinks_block_authoring_without_loss() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.hyperlinks.push(internal_link("A1:B2", "Data!D1"));
    sheet.hyperlinks.push(internal_link("B2:C3", "Data!D2"));
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut editor = Workbook::open_collaborative(&bytes, 1206).unwrap();
    let before = editor.model().clone();

    let error = editor
        .set_hyperlink(
            SheetId(0),
            internal_link("E1", "Data!D3"),
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        error
            .to_string()
            .contains("overlapping imported hyperlinks")
    );
    assert_eq!(editor.model(), &before);
    assert_eq!(
        Workbook::open(&editor.save().unwrap()).unwrap().model(),
        &before
    );
}

#[test]
fn concurrent_disjoint_merges_on_one_sheet_converge_without_loss() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1103).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1104).unwrap();
    let first = CellRange::parse_a1("A1:B2").unwrap();
    let second = CellRange::parse_a1("D4:E5").unwrap();
    left.apply_ops(
        vec![Op::MergeCells {
            sheet: SheetId(0),
            range: first,
        }],
        options,
    )
    .unwrap();
    right
        .apply_ops(
            vec![Op::MergeCells {
                sheet: SheetId(0),
                range: second,
            }],
            options,
        )
        .unwrap();
    let left_update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let right_update = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&right_update, options).unwrap();
    right.apply_update_v1(&left_update, options).unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(left.model().sheets[0].merges, vec![first, second]);
}

#[test]
fn concurrent_overlapping_merges_choose_the_same_range_and_survive_reopen() {
    let snapshot = |workbook: &Workbook| {
        let update = YrsUpdate::decode_v1(&workbook.encode_state_as_update_v1()).unwrap();
        yrs::Snapshot::new(update.state_vector(), update.delete_set().clone())
    };
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1105).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1106).unwrap();
    let first = CellRange::parse_a1("A1:B2").unwrap();
    let second = CellRange::parse_a1("B2:C3").unwrap();
    left.apply_ops(
        vec![Op::MergeCells {
            sheet: SheetId(0),
            range: first,
        }],
        options,
    )
    .unwrap();
    right
        .apply_ops(
            vec![Op::MergeCells {
                sheet: SheetId(0),
                range: second,
            }],
            options,
        )
        .unwrap();
    let left_update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let right_update = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    right.apply_update_v1(&left_update, options).unwrap();
    left.apply_update_v1(&right_update, options).unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(left.model().sheets[0].merges, vec![first]);
    assert_eq!(
        Workbook::open(&left.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .merges,
        vec![first]
    );

    let vector = right.encode_state_vector_v1();
    right.undo(options).unwrap();
    assert_eq!(right.encode_state_vector_v1(), vector);
    let undo_update = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    assert!(left.apply_update_v1(&undo_update, options).unwrap().applied);
    assert_eq!(left.model(), right.model());
    assert_eq!(left.model().sheets[0].merges, vec![first]);
    assert_eq!(snapshot(&left), snapshot(&right));
    assert!(!left.apply_update_v1(&undo_update, options).unwrap().applied);

    assert!(left.undo(options).unwrap().applied);
    right
        .apply_update_v1(
            &left
                .encode_diff_v1(&right.encode_state_vector_v1())
                .unwrap(),
            options,
        )
        .unwrap();
    left.apply_update_v1(
        &right
            .encode_diff_v1(&left.encode_state_vector_v1())
            .unwrap(),
        options,
    )
    .unwrap();
    assert_eq!(
        left.model().sheets[0].merges,
        right.model().sheets[0].merges
    );
    assert_eq!(snapshot(&left), snapshot(&right));
    assert!(left.model().sheets[0].merges.is_empty());
}

#[test]
fn concurrent_merge_and_baseline_unmerge_converge() {
    let baseline = CellRange::parse_a1("A1:B2").unwrap();
    let replacement = CellRange::parse_a1("A1:C3").unwrap();
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Merges");
    sheet.merges.push(baseline);
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1111).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1112).unwrap();
    left.apply_ops(
        vec![Op::MergeCells {
            sheet: SheetId(0),
            range: replacement,
        }],
        options,
    )
    .unwrap();
    right
        .apply_ops(
            vec![Op::UnmergeCells {
                sheet: SheetId(0),
                range: baseline,
            }],
            options,
        )
        .unwrap();
    let left_update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let right_update = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&right_update, options).unwrap();
    right.apply_update_v1(&left_update, options).unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(left.model().sheets[0].merges, vec![replacement]);
    assert_eq!(
        Workbook::open(&left.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .merges,
        vec![replacement]
    );
}

#[test]
fn collaborative_baseline_unmerge_undo_redo_and_snapshot_preserve_imported_order() {
    let first = CellRange::parse_a1("D4:E5").unwrap();
    let second = CellRange::parse_a1("A1:B2").unwrap();
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Merges");
    sheet.merges = vec![first, second];
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1113).unwrap();
    left.apply_ops(
        vec![Op::UnmergeCells {
            sheet: SheetId(0),
            range: first,
        }],
        options,
    )
    .unwrap();
    assert_eq!(left.model().sheets[0].merges, vec![second]);
    assert!(left.undo(options).unwrap().applied);
    assert_eq!(left.model().sheets[0].merges, vec![first, second]);
    assert!(!left.undo(options).unwrap().applied);
    assert!(left.redo(options).unwrap().applied);
    assert_eq!(left.model().sheets[0].merges, vec![second]);
    let mut recovered = Workbook::open_collaborative(&bytes, 1114).unwrap();
    recovered
        .apply_update_v1(&left.encode_state_as_update_v1(), options)
        .unwrap();
    assert_eq!(left.model(), recovered.model());
    assert_eq!(
        Workbook::open(&recovered.save().unwrap())
            .unwrap()
            .model()
            .sheets[0]
            .merges,
        vec![second]
    );
}

#[test]
fn concurrent_collaborative_freeze_panes_converge() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut left = Workbook::open_collaborative(&bytes, 1004).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 1005).unwrap();
    left.apply_ops(
        vec![Op::SetFreezePane {
            sheet: SheetId(0),
            pane: Some(FreezePane::new(1, 0, cell("A2"))),
        }],
        options,
    )
    .unwrap();
    right
        .apply_ops(
            vec![Op::SetFreezePane {
                sheet: SheetId(0),
                pane: Some(FreezePane::new(2, 0, cell("A3"))),
            }],
            options,
        )
        .unwrap();
    let left_update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let right_update = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&right_update, options).unwrap();
    right.apply_update_v1(&left_update, options).unwrap();
    assert_eq!(left.model(), right.model());
    assert_eq!(
        left.encode_state_as_update_v1(),
        right.encode_state_as_update_v1()
    );
    assert_eq!(
        Workbook::open(&left.save().unwrap()).unwrap().model(),
        left.model()
    );
}

struct FreezePaneRace {
    bytes: Vec<u8>,
    source: Option<FreezePane>,
    winner: Workbook,
    loser: Workbook,
    winner_pane: Option<FreezePane>,
    winner_cell: CellRef,
    loser_cell: CellRef,
}

impl FreezePaneRace {
    /// Two peers freeze one sheet at once, each after an edit of its own when
    /// `earlier` is set, and meet again.
    fn new(source: Option<FreezePane>, ids: (u64, u64), earlier: bool) -> Self {
        let options = CalculationOptions::default();
        let mut model = WorkbookModel::default();
        let mut sheet = Sheet::new("Data");
        sheet.freeze_pane = source;
        model.sheets.push(sheet);
        let bytes =
            ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
        let mut left = Workbook::open_collaborative(&bytes, ids.0).unwrap();
        let mut right = Workbook::open_collaborative(&bytes, ids.1).unwrap();
        assert_eq!(left.model().sheets[0].freeze_pane, source);
        let (left_cell, right_cell) = (cell("C1"), cell("D1"));
        if earlier {
            left.edit_cell(SheetId(0), left_cell, "1", options).unwrap();
            right
                .edit_cell(SheetId(0), right_cell, "2", options)
                .unwrap();
            exchange_updates(&mut left, &mut right);
        }
        let left_pane = Some(FreezePane::new(1, 0, cell("A2")));
        let right_pane = Some(FreezePane::new(2, 0, cell("A3")));
        for (workbook, pane) in [(&mut left, left_pane), (&mut right, right_pane)] {
            workbook
                .apply_ops(
                    vec![Op::SetFreezePane {
                        sheet: SheetId(0),
                        pane,
                    }],
                    options,
                )
                .unwrap();
        }
        exchange_updates(&mut left, &mut right);
        let merged = left.model().sheets[0].freeze_pane;
        let race = if merged == left_pane {
            Self {
                bytes,
                source,
                winner: left,
                loser: right,
                winner_pane: left_pane,
                winner_cell: left_cell,
                loser_cell: right_cell,
            }
        } else {
            Self {
                bytes,
                source,
                winner: right,
                loser: left,
                winner_pane: right_pane,
                winner_cell: right_cell,
                loser_cell: left_cell,
            }
        };
        assert_eq!(merged, race.winner_pane);
        race.assert_converged(race.winner_pane);
        race
    }

    fn sync(&mut self) {
        exchange_updates(&mut self.winner, &mut self.loser);
    }

    fn assert_converged(&self, pane: Option<FreezePane>) {
        let (winner, loser) = (&self.winner, &self.loser);
        assert_eq!(winner.model().sheets[0].freeze_pane, pane);
        assert_eq!(winner.model(), loser.model());
        assert_eq!(
            winner.encode_state_vector_v1(),
            loser.encode_state_vector_v1()
        );
        let saved = winner.save().unwrap();
        assert_eq!(saved, loser.save().unwrap());
        let reopened = Workbook::open(&saved).unwrap();
        assert_eq!(reopened.model().sheets[0].freeze_pane, pane);
        assert_eq!(
            reopened.model(),
            Workbook::open(&loser.save().unwrap()).unwrap().model()
        );
    }
}

fn exchange_updates(left: &mut Workbook, right: &mut Workbook) {
    let options = CalculationOptions::default();
    let to_right = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let to_left = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&to_left, options).unwrap();
    right.apply_update_v1(&to_right, options).unwrap();
}

fn freeze_pane_races(earlier: bool) -> impl Iterator<Item = FreezePaneRace> {
    [None, Some(FreezePane::new(3, 1, cell("B4")))]
        .into_iter()
        .flat_map(move |source| {
            [(1040, 1041), (1041, 1040)]
                .into_iter()
                .map(move |ids| FreezePaneRace::new(source, ids, earlier))
        })
}

#[test]
fn undoing_the_winning_freeze_pane_shows_the_source_pane_on_every_peer() {
    let options = CalculationOptions::default();
    for mut race in freeze_pane_races(true) {
        assert!(race.winner.undo(options).unwrap().applied);
        assert_eq!(race.winner.model().sheets[0].freeze_pane, race.source);
        race.sync();
        race.assert_converged(race.source);

        let mut joiner = Workbook::open_collaborative(&race.bytes, 1042).unwrap();
        joiner
            .apply_update_v1(&race.winner.encode_state_as_update_v1(), options)
            .unwrap();
        assert_eq!(joiner.model(), race.winner.model());

        assert!(race.winner.redo(options).unwrap().applied);
        race.sync();
        race.assert_converged(race.winner_pane);
    }
}

#[test]
fn history_below_an_undone_winning_freeze_pane_stays_restorable() {
    let options = CalculationOptions::default();
    for mut race in freeze_pane_races(true) {
        let at = race.winner_cell;
        assert!(race.winner.undo(options).unwrap().applied);
        race.sync();
        assert!(race.winner.model().sheets[0].cell(at).is_some());

        assert!(race.winner.undo(options).unwrap().applied);
        assert!(race.winner.model().sheets[0].cell(at).is_none());
        race.sync();
        race.assert_converged(race.source);

        assert!(race.winner.redo(options).unwrap().applied);
        assert!(race.winner.model().sheets[0].cell(at).is_some());
        assert!(race.winner.redo(options).unwrap().applied);
        race.sync();
        race.assert_converged(race.winner_pane);
    }
}

#[test]
fn the_losing_freeze_pane_stays_gone_whichever_peer_undoes_first() {
    let options = CalculationOptions::default();
    for mut race in freeze_pane_races(false) {
        let state = race.loser.encode_state_as_update_v1();
        assert!(!race.loser.undo(options).unwrap().applied);
        assert_eq!(race.loser.encode_state_as_update_v1(), state);
        race.assert_converged(race.winner_pane);

        assert!(race.winner.undo(options).unwrap().applied);
        race.sync();
        race.assert_converged(race.source);
    }
    for mut race in freeze_pane_races(false) {
        assert!(race.winner.undo(options).unwrap().applied);
        race.sync();
        assert!(!race.loser.undo(options).unwrap().applied);
        race.sync();
        race.assert_converged(race.source);
    }
}

#[test]
fn the_losing_peer_undoes_past_its_lost_freeze_pane_into_its_earlier_step() {
    let options = CalculationOptions::default();
    for mut race in freeze_pane_races(true) {
        assert!(race.winner.undo(options).unwrap().applied);
        race.sync();

        assert!(race.loser.undo(options).unwrap().applied);
        assert!(race.loser.model().sheets[0].cell(race.loser_cell).is_none());
        assert!(
            race.loser.model().sheets[0]
                .cell(race.winner_cell)
                .is_some()
        );
        race.sync();
        race.assert_converged(race.source);
    }
}

#[test]
fn a_freeze_pane_set_after_the_winning_undo_is_kept_and_undoes_to_the_source() {
    let options = CalculationOptions::default();
    let pane = Some(FreezePane::new(0, 2, cell("C1")));
    for mut race in freeze_pane_races(false) {
        assert!(race.winner.undo(options).unwrap().applied);
        race.sync();

        race.loser
            .apply_ops(
                vec![Op::SetFreezePane {
                    sheet: SheetId(0),
                    pane,
                }],
                options,
            )
            .unwrap();
        race.sync();
        race.assert_converged(pane);

        assert!(race.loser.undo(options).unwrap().applied);
        race.sync();
        race.assert_converged(race.source);
    }
}

#[test]
fn a_peer_rejoining_after_the_winning_freeze_pane_undo_keeps_collaborating() {
    let options = CalculationOptions::default();
    for mut race in freeze_pane_races(true) {
        assert!(race.winner.undo(options).unwrap().applied);
        race.sync();
        let state = race.winner.encode_state_as_update_v1();

        let mut rejoined = Workbook::open_collaborative(&race.bytes, 1045).unwrap();
        rejoined.apply_update_v1(&state, options).unwrap();
        assert_eq!(rejoined.model(), race.winner.model());
        assert_eq!(rejoined.model().sheets[0].freeze_pane, race.source);

        let mut offline = Workbook::open_collaborative(&race.bytes, 1046).unwrap();
        offline
            .edit_cell(SheetId(0), cell("E1"), "3", options)
            .unwrap();
        offline.apply_update_v1(&state, options).unwrap();
        assert_eq!(offline.model().sheets[0].freeze_pane, race.source);
        assert!(offline.model().sheets[0].cell(cell("E1")).is_some());

        rejoined
            .edit_cell(SheetId(0), cell("F1"), "4", options)
            .unwrap();
        exchange_updates(&mut rejoined, &mut race.winner);
        assert!(race.winner.model().sheets[0].cell(cell("F1")).is_some());

        assert!(race.winner.redo(options).unwrap().applied);
        exchange_updates(&mut rejoined, &mut race.winner);
        assert_eq!(rejoined.model().sheets[0].freeze_pane, race.winner_pane);
        assert_eq!(rejoined.model(), race.winner.model());
    }
}

#[test]
fn a_reversed_freeze_pane_delivery_reads_the_source_pane_until_the_replacement_lands() {
    let options = CalculationOptions::default();
    let source_pane = Some(FreezePane::new(3, 1, cell("B4")));
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.freeze_pane = source_pane;
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut source = Workbook::open_collaborative(&bytes, 1043).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 1044).unwrap();
    let set_pane = |workbook: &mut Workbook, rows: u32| {
        let pane = Some(FreezePane::new(rows, 0, CellRef::new(rows, 0)));
        let vector = workbook.encode_state_vector_v1();
        workbook
            .apply_ops(
                vec![Op::SetFreezePane {
                    sheet: SheetId(0),
                    pane,
                }],
                options,
            )
            .unwrap();
        (pane, workbook.encode_diff_v1(&vector).unwrap())
    };
    let (current, first) = set_pane(&mut source, 1);
    target.apply_update_v1(&first, options).unwrap();
    assert_eq!(target.model().sheets[0].freeze_pane, current);

    let (_, second) = set_pane(&mut source, 2);
    let (last, third) = set_pane(&mut source, 5);
    assert!(target.apply_update_v1(&third, options).unwrap().applied);
    assert_eq!(target.model().sheets[0].freeze_pane, source_pane);

    assert!(target.apply_update_v1(&second, options).unwrap().applied);
    assert_eq!(target.model().sheets[0].freeze_pane, last);
    assert_eq!(target.model(), source.model());
    assert_eq!(
        target.encode_state_vector_v1(),
        source.encode_state_vector_v1()
    );
}

#[test]
fn interleaved_held_updates_carrying_a_freeze_pane_undo_all_apply_and_converge() {
    let options = CalculationOptions::default();
    let edit = |workbook: &mut Workbook, at: &str, input: &str| {
        let vector = workbook.encode_state_vector_v1();
        workbook
            .edit_cell(SheetId(0), cell(at), input, options)
            .unwrap();
        workbook.encode_diff_v1(&vector).unwrap()
    };
    let merge = |updates: [&[u8]; 3]| {
        YrsUpdate::merge_updates(updates.map(|update| YrsUpdate::decode_v1(update).unwrap()))
            .encode_v1()
    };
    for mut race in freeze_pane_races(false) {
        let vector = race.loser.encode_state_vector_v1();
        assert!(race.winner.undo(options).unwrap().applied);
        let undo = race.winner.encode_diff_v1(&vector).unwrap();

        let mut first = Workbook::open_collaborative(&race.bytes, 1047).unwrap();
        let mut second = Workbook::open_collaborative(&race.bytes, 1048).unwrap();
        let (a1, a2) = (edit(&mut first, "E1", "1"), edit(&mut first, "E2", "2"));
        let (b1, b2) = (edit(&mut second, "F1", "3"), edit(&mut second, "F2", "4"));

        race.loser
            .apply_update_v1(&merge([&undo, &a1, &b2]), options)
            .unwrap();
        race.loser
            .apply_update_v1(&merge([&undo, &b1, &a2]), options)
            .unwrap();
        for at in ["E1", "E2", "F1", "F2"] {
            assert!(race.loser.model().sheets[0].cell(cell(at)).is_some());
        }

        for update in [&a1, &a2, &b1, &b2] {
            race.winner.apply_update_v1(update, options).unwrap();
        }
        race.assert_converged(race.source);
    }
}

#[test]
fn concurrent_freeze_and_cell_edit_do_not_overwrite_each_other() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut pane_author = Workbook::open_collaborative(&bytes, 1006).unwrap();
    let mut cell_author = Workbook::open_collaborative(&bytes, 1007).unwrap();
    let pane = Some(FreezePane::new(1, 1, cell("B2")));
    pane_author
        .apply_ops(
            vec![Op::SetFreezePane {
                sheet: SheetId(0),
                pane,
            }],
            options,
        )
        .unwrap();
    cell_author
        .edit_cell(SheetId(0), cell("A1"), "41", options)
        .unwrap();
    let pane_update = pane_author
        .encode_diff_v1(&cell_author.encode_state_vector_v1())
        .unwrap();
    let cell_update = cell_author
        .encode_diff_v1(&pane_author.encode_state_vector_v1())
        .unwrap();
    pane_author.apply_update_v1(&cell_update, options).unwrap();
    cell_author.apply_update_v1(&pane_update, options).unwrap();
    for workbook in [&pane_author, &cell_author] {
        assert_eq!(workbook.model().sheets[0].freeze_pane, pane);
        assert_eq!(workbook.cell(SheetId(0), cell("A1")).unwrap().input, "41");
    }
    assert_eq!(pane_author.model(), cell_author.model());
}

#[test]
fn freeze_pane_updates_recover_from_reversed_delivery_and_full_snapshot() {
    let bytes = sample_xlsx();
    let options = CalculationOptions::default();
    let mut source = Workbook::open_collaborative(&bytes, 1008).unwrap();
    let mut target = Workbook::open_collaborative(&bytes, 1009).unwrap();
    let updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&updates);
    let _subscription = source
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    for rows in [1, 2] {
        source
            .apply_ops(
                vec![Op::SetFreezePane {
                    sheet: SheetId(0),
                    pane: Some(FreezePane::new(rows, 0, CellRef::new(rows, 0))),
                }],
                options,
            )
            .unwrap();
    }
    let updates = updates.lock().unwrap().clone();
    assert_eq!(updates.len(), 2);
    assert!(
        target
            .apply_update_v1(&updates[1], options)
            .unwrap()
            .applied
    );
    assert_eq!(target.model().sheets[0].freeze_pane, None);
    assert!(
        target
            .apply_update_v1(&updates[0], options)
            .unwrap()
            .applied
    );
    assert_eq!(
        target.model().sheets[0].freeze_pane,
        source.model().sheets[0].freeze_pane
    );

    let mut recovered = Workbook::open_collaborative(&bytes, 1010).unwrap();
    recovered
        .apply_update_v1(&source.encode_state_as_update_v1(), options)
        .unwrap();
    assert_eq!(recovered.model(), source.model());
    assert_eq!(
        Workbook::open(&recovered.save().unwrap()).unwrap().model(),
        source.model()
    );
}

#[test]
fn collaboration_decoding_validates_malformed_and_oversized_payloads() {
    let bytes = sample_xlsx();
    let mut workbook = Workbook::open_collaborative(&bytes, 1101).unwrap();
    assert!(matches!(
        workbook.encode_diff_v1(&[0xff]),
        Err(Error::InvalidStateVector(_))
    ));
    assert!(matches!(
        workbook.encode_diff_v1(&[0, 0]),
        Err(Error::InvalidStateVector(_))
    ));
    assert_eq!(MAX_COLLABORATION_STATE_VECTOR_ENTRIES, 65_536);
    assert!(matches!(
        workbook.encode_diff_v1(&[0x81, 0x80, 0x04]),
        Err(Error::InvalidStateVector(_))
    ));
    let oversized = vec![0_u8; MAX_COLLABORATION_BYTES + 1];
    assert!(matches!(
        workbook.encode_diff_v1(&oversized),
        Err(Error::CollaborationDataTooLarge { .. })
    ));
    assert!(matches!(
        workbook.apply_update_v1(&oversized, CalculationOptions::default()),
        Err(Error::CollaborationDataTooLarge { .. })
    ));
    assert!(matches!(
        Workbook::open_collaborative(&bytes, MAX_COLLABORATION_CLIENT_ID + 1),
        Err(Error::InvalidClientId { .. })
    ));
    let max_client = Workbook::open_collaborative(&bytes, MAX_COLLABORATION_CLIENT_ID).unwrap();
    assert_eq!(max_client.client_id(), MAX_COLLABORATION_CLIENT_ID);
}

#[test]
fn save_preserves_unmodeled_package_parts_and_sheet_fragments() {
    let original = preservation_fixture();
    let before_order = ooxml_opc::unzip_parts(&original)
        .unwrap()
        .into_iter()
        .map(|(path, _)| path)
        .collect::<Vec<_>>();
    let before = package_map(&original);
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("B2"),
            "edited",
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let after_order = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .map(|(path, _)| path)
        .collect::<Vec<_>>();
    let after = package_map(&saved);

    assert_eq!(
        after_order,
        before_order
            .into_iter()
            .filter(|path| path != "xl/calcChain.xml")
            .collect::<Vec<_>>()
    );
    for path in before.keys() {
        if path != "xl/calcChain.xml" {
            assert!(after.contains_key(path), "missing {path}");
        }
    }
    let owned = [
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
        "xl/sharedStrings.xml",
        "xl/styles.xml",
        "xl/theme/theme1.xml",
        "xl/worksheets/sheet1.xml",
    ];
    for (path, bytes) in &before {
        if path != "xl/calcChain.xml" && !owned.contains(&path.as_str()) {
            assert_eq!(&after[path], bytes, "changed {path}");
        }
    }

    let workbook_xml = String::from_utf8(after["xl/workbook.xml"].clone()).unwrap();
    assert!(workbook_xml.contains(r#"<definedName name="NamedCell">Data!$A$1</definedName>"#));
    assert!(!after.contains_key("xl/calcChain.xml"));
    assert!(workbook_xml.contains(r#"<calcPr calcId="191029"/>"#));
    assert_eq!(
        after["xl/sharedStrings.xml"],
        before["xl/sharedStrings.xml"]
    );
    let worksheet = String::from_utf8(after["xl/worksheets/sheet1.xml"].clone()).unwrap();
    let fragments = [
        "<sheetViews>",
        "<autoFilter",
        "<conditionalFormatting",
        "<dataValidations",
        "<hyperlinks>",
        "<pageSetup",
        "<drawing",
        "<legacyDrawing",
        "<tableParts",
    ];
    let positions = fragments
        .iter()
        .map(|fragment| worksheet.find(fragment).unwrap())
        .collect::<Vec<_>>();
    assert!(positions.windows(2).all(|pair| pair[0] < pair[1]));
    assert!(worksheet.contains(r#"state="frozen""#));

    let content_types = String::from_utf8(after["[Content_Types].xml"].clone()).unwrap();
    for part in [
        "/xl/drawings/drawing1.xml",
        "/xl/tables/table1.xml",
        "/xl/comments1.xml",
        "/xl/externalLinks/externalLink1.xml",
        "/docProps/core.xml",
    ] {
        assert!(
            content_types.contains(part),
            "missing content type for {part}"
        );
    }
    assert!(!content_types.contains("/xl/calcChain.xml"));
    let workbook_rels = String::from_utf8(after["xl/_rels/workbook.xml.rels"].clone()).unwrap();
    assert!(!workbook_rels.contains(r#"Id="rId9""#));
    assert!(workbook_rels.contains(r#"Id="rId12""#));
    let styles = String::from_utf8(after["xl/styles.xml"].clone()).unwrap();
    assert!(styles.contains("<dxfs"));
    assert!(styles.contains("<tableStyles"));

    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        reopened
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("A1"))
            .unwrap()
            .value,
        CellValue::Text {
            value: "original".to_owned()
        }
    );
    assert_eq!(
        reopened
            .model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("B2"))
            .unwrap()
            .value,
        CellValue::Text {
            value: "edited".to_owned()
        }
    );
}

#[test]
fn preserved_package_save_reaches_a_part_fixed_point() {
    let original = preservation_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("B2"),
            "fixed",
            CalculationOptions::default(),
        )
        .unwrap();
    let first = workbook.save().unwrap();
    let second = Workbook::open(&first).unwrap().save().unwrap();
    assert_eq!(
        ooxml_opc::unzip_parts(&first).unwrap(),
        ooxml_opc::unzip_parts(&second).unwrap()
    );
}

#[test]
fn collaborative_materialization_retains_source_package() {
    let original = preservation_fixture();
    let before = package_map(&original);
    let mut left = Workbook::open_collaborative(&original, 1201).unwrap();
    let mut right = Workbook::open_collaborative(&original, 1202).unwrap();
    left.edit_cell(
        SheetId(0),
        cell("B2"),
        "remote",
        CalculationOptions::default(),
    )
    .unwrap();
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    let after = package_map(&right.save().unwrap());

    for path in [
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/drawings/drawing1.xml",
        "xl/tables/table1.xml",
        "xl/comments1.xml",
        "xl/drawings/vmlDrawing1.vml",
        "xl/externalLinks/externalLink1.xml",
        "docProps/core.xml",
        "customXml/item1.xml",
    ] {
        assert_eq!(after[path], before[path], "changed {path}");
    }
    assert!(!after.contains_key("xl/calcChain.xml"));
}

const CHART_DRAWING: &[u8] = br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;

const CHART_PART: &[u8] = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:pt idx="0"><c:v>Series</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f><c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:dLbls><c:f>Data!$C$2:$C$4</c:f></c:dLbls></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;

/// The preservation fixture already anchors a drawing on `Data`; give that
/// drawing a chart so the whole sheet -> drawing -> chart chain is real.
fn charted_fixture() -> Vec<u8> {
    let mut parts = preservation_fixture_parts();
    set_test_part(
        &mut parts,
        "xl/drawings/drawing1.xml",
        CHART_DRAWING.to_vec(),
    );
    parts.extend([
        (
            "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/charts/chart1.xml".to_owned(), CHART_PART.to_vec()),
    ]);
    let content_types = test_part_text(&parts, "[Content_Types].xml").replace(
        "</Types>",
        r#"<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#,
    );
    set_test_part(
        &mut parts,
        "[Content_Types].xml",
        content_types.into_bytes(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The charted fixture with a second sheet pointing at the *same* drawing, so
/// one anchor element is held by two sheets at once.
fn shared_drawing_fixture() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let workbook = test_part_text(&parts, "xl/workbook.xml").replace(
        "</sheets>",
        r#"<sheet name="Mirror" sheetId="9" r:id="rIdMirror"/></sheets>"#,
    );
    set_test_part(&mut parts, "xl/workbook.xml", workbook.into_bytes());
    let rels = test_part_text(&parts, "xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        r#"<Relationship Id="rIdMirror" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
    );
    set_test_part(&mut parts, "xl/_rels/workbook.xml.rels", rels.into_bytes());
    parts.push((
        "xl/worksheets/sheet2.xml".to_owned(),
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rIdDrawing"/></worksheet>"#.to_vec(),
    ));
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#.to_vec(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The charted fixture with a second sheet the chart plots, so removing that
/// sheet strands a reference a chart on another sheet owns.
fn cross_sheet_charted_fixture() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let workbook = test_part_text(&parts, "xl/workbook.xml").replace(
        "</sheets>",
        r#"<sheet name="Source" sheetId="8" r:id="rIdSource"/></sheets>"#,
    );
    set_test_part(&mut parts, "xl/workbook.xml", workbook.into_bytes());
    let rels = test_part_text(&parts, "xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        r#"<Relationship Id="rIdSource" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
    );
    set_test_part(&mut parts, "xl/_rels/workbook.xml.rels", rels.into_bytes());
    parts.push((
        "xl/worksheets/sheet2.xml".to_owned(),
        br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData></worksheet>"#.to_vec(),
    ));
    let chart = String::from_utf8(CHART_PART.to_vec())
        .unwrap()
        .replace("Data!$B$2:$B$4", "Source!$A$1:$A$2");
    set_test_part(&mut parts, "xl/charts/chart1.xml", chart.into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The charted fixture with a second anchor in the same drawing pointing at
/// the same chart part, so one part backs two frames on one sheet.
fn twin_anchor_charted_fixture() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let drawing = test_part_text(&parts, "xl/drawings/drawing1.xml").replace(
        "</xdr:wsDr>",
        r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChartTwin"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
    let rels = test_part_text(&parts, "xl/drawings/_rels/drawing1.xml.rels").replace(
        "</Relationships>",
        r#"<Relationship Id="rIdChartTwin" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#,
    );
    set_test_part(
        &mut parts,
        "xl/drawings/_rels/drawing1.xml.rels",
        rels.into_bytes(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Two anchors stacked at the very same spot on two different chart parts,
/// optionally behind a plain shape that shifts both ordinals. Geometry cannot
/// tell these frames apart, so only the chart part does.
fn stacked_charted_fixture(shifted: bool) -> Vec<u8> {
    let anchor = |rel: &str| {
        format!(
            r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="{rel}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"#
        )
    };
    let shape = if shifted {
        r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp/><xdr:clientData/></xdr:twoCellAnchor>"#
    } else {
        ""
    };
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let header = test_part_text(&parts, "xl/drawings/drawing1.xml")
        .split_once("<xdr:twoCellAnchor")
        .expect("the charted drawing opens with an anchor")
        .0
        .to_owned();
    set_test_part(
        &mut parts,
        "xl/drawings/drawing1.xml",
        format!(
            "{header}{shape}{}{}</xdr:wsDr>",
            anchor("rIdChart"),
            anchor("rIdChartTwo")
        )
        .into_bytes(),
    );
    let rels = test_part_text(&parts, "xl/drawings/_rels/drawing1.xml.rels").replace(
        "</Relationships>",
        r#"<Relationship Id="rIdChartTwo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"/></Relationships>"#,
    );
    set_test_part(
        &mut parts,
        "xl/drawings/_rels/drawing1.xml.rels",
        rels.into_bytes(),
    );
    parts.push(("xl/charts/chart2.xml".to_owned(), CHART_PART.to_vec()));
    let content_types = test_part_text(&parts, "[Content_Types].xml").replace(
        "</Types>",
        r#"<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#,
    );
    set_test_part(
        &mut parts,
        "[Content_Types].xml",
        content_types.into_bytes(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The twin-anchor fixture with a plain shape anchored ahead of both charts,
/// as another editor would leave it. Every chart ordinal shifts by one.
fn shifted_twin_anchor_charted_fixture() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&twin_anchor_charted_fixture()).unwrap();
    let drawing = test_part_text(&parts, "xl/drawings/drawing1.xml").replacen(
        "<xdr:twoCellAnchor",
        r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp/><xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor"#,
        1,
    );
    set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn chart_formulas(workbook: &Workbook) -> Vec<String> {
    workbook.model().sheets[0].charts[0]
        .refs
        .iter()
        .map(|reference| reference.formula.clone())
        .collect()
}

/// A row insert above the plotted range moves every chart reference with the
/// cells, moves the anchor per its `editAs` mode, and writes both back into
/// their parts without disturbing the cached values around them.
#[test]
fn chart_references_and_anchor_follow_a_row_insert() {
    let original = charted_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    assert_eq!(
        chart_formulas(&workbook),
        [
            "Data!$B$1",
            "Data!$A$2:$A$4",
            "Data!$B$2:$B$4",
            "Data!$C$2:$C$4"
        ]
    );

    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 1,
                count: 2,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(
        chart_formulas(&workbook),
        [
            "Data!$B$1",
            "Data!$A$4:$A$6",
            "Data!$B$4:$B$6",
            "Data!$C$4:$C$6"
        ]
    );

    let saved = workbook.save().unwrap();
    let parts = package_map(&saved);
    let patched = String::from_utf8(parts["xl/charts/chart1.xml"].clone()).unwrap();
    let source = String::from_utf8(CHART_PART.to_vec()).unwrap();
    assert_eq!(
        patched,
        source
            .replace("Data!$A$2:$A$4", "Data!$A$4:$A$6")
            .replace("Data!$B$2:$B$4", "Data!$B$4:$B$6")
            .replace("Data!$C$2:$C$4", "Data!$C$4:$C$6")
            .replace(
                r#"<c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat>"#,
                r#"<c:strCache><c:ptCount val="3"/></c:strCache></c:strRef></c:cat>"#,
            )
            .replace(
                r#"<c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache>"#,
                r#"<c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache>"#,
            ),
        "the moved references carry their caches, and nothing else changes"
    );

    let drawing = String::from_utf8(parts["xl/drawings/drawing1.xml"].clone()).unwrap();
    let expected_drawing = String::from_utf8(CHART_DRAWING.to_vec())
        .unwrap()
        .replace("<xdr:row>4</xdr:row>", "<xdr:row>6</xdr:row>")
        .replace("<xdr:row>19</xdr:row>", "<xdr:row>21</xdr:row>");
    assert_eq!(drawing, expected_drawing, "oneCell moves without resizing");

    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        chart_formulas(&reopened),
        [
            "Data!$B$1",
            "Data!$A$4:$A$6",
            "Data!$B$4:$B$6",
            "Data!$C$4:$C$6"
        ]
    );
    assert_eq!(reopened.model().sheets[0].charts[0].anchor_index, 0);
}

/// `editAs` decides what a grid edit does to a chart: `twoCell` moves and
/// resizes, `oneCell` moves without resizing, `absolute` does neither. An
/// insert inside the anchored span is what tells the first two apart.
#[test]
fn chart_anchors_honour_their_edit_as_mode() {
    // (editAs, insert row, expected from row, expected to row)
    for (mode, at, from_row, to_row) in [
        ("twoCell", 1, 6, 21),
        ("oneCell", 1, 6, 21),
        ("absolute", 1, 4, 19),
        ("twoCell", 10, 4, 21),
        ("oneCell", 10, 4, 19),
        ("absolute", 10, 4, 19),
    ] {
        let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
        let drawing = String::from_utf8(CHART_DRAWING.to_vec())
            .unwrap()
            .replace(r#"editAs="oneCell""#, &format!(r#"editAs="{mode}""#));
        set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
        let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(0),
                    at,
                    count: 2,
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        let saved = package_map(&workbook.save().unwrap());
        let patched = String::from_utf8(saved["xl/drawings/drawing1.xml"].clone()).unwrap();
        assert!(
            patched.contains(&format!(
                "<xdr:row>{from_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
            )),
            "{mode} at row {at} put its top corner on the wrong row: {patched}"
        );
        assert!(
            patched.contains(&format!(
                "<xdr:row>{to_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
            )),
            "{mode} at row {at} put its bottom corner on the wrong row: {patched}"
        );
    }
}

/// A cache beside a reference this crate cannot resolve keeps its pre-edit
/// values through a structural edit, because the reference itself never
/// changes. The edit is refused rather than saved as a chart whose cache and
/// reference disagree.
#[test]
fn refuses_a_structural_edit_beside_a_cache_that_cannot_be_rebuilt() {
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let chart = String::from_utf8(CHART_PART.to_vec())
        .unwrap()
        .replace("Data!$B$2:$B$4", "SalesRange");
    set_test_part(&mut parts, "xl/charts/chart1.xml", chart.into_bytes());
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let before = workbook.model().clone();

    let error = workbook
        .apply_ops(
            vec![Op::DeleteRows {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        matches!(&error, Error::InvalidOperation(message)
            if message.contains("xl/charts/chart1.xml")),
        "{error:?}"
    );
    assert_eq!(workbook.model(), &before);
}

/// Renaming the plotted sheet rewrites the qualifier in every chart reference,
/// and undo puts the old name back.
#[test]
fn sheet_rename_rewrites_chart_references() {
    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    workbook
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(0),
                name: "Sales Data".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(
        chart_formulas(&workbook),
        [
            "'Sales Data'!$B$1",
            "'Sales Data'!$A$2:$A$4",
            "'Sales Data'!$B$2:$B$4",
            "'Sales Data'!$C$2:$C$4"
        ]
    );
    let saved = package_map(&workbook.save().unwrap());
    let patched = String::from_utf8(saved["xl/charts/chart1.xml"].clone()).unwrap();
    assert!(
        patched.contains("<c:f>'Sales Data'!$B$1</c:f>"),
        "renamed qualifier missing: {patched}"
    );
    assert!(!patched.contains("Data!$B$1"), "old qualifier left behind");

    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(
        chart_formulas(&workbook),
        [
            "Data!$B$1",
            "Data!$A$2:$A$4",
            "Data!$B$2:$B$4",
            "Data!$C$2:$C$4"
        ]
    );
}

/// Deleting every plotted row collapses the reference the way a cell formula
/// would, rather than leaving it on addresses that no longer exist.
#[test]
fn deleted_rows_collapse_chart_references_to_ref_errors() {
    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    workbook
        .apply_ops(
            vec![Op::DeleteRows {
                sheet: SheetId(0),
                at: 1,
                count: 3,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(
        chart_formulas(&workbook),
        ["Data!$B$1", "#REF!", "#REF!", "#REF!"]
    );
    Workbook::open(&workbook.save().unwrap()).unwrap();
}

#[test]
fn refuses_structural_ops_that_would_strand_pivot_references() {
    let mut parts = ooxml_opc::unzip_parts(&preservation_fixture()).unwrap();
    parts.push((
        "xl/pivotcache/pivotCacheDefinition1.xml".to_owned(),
        br#"<pivotCacheDefinition><cacheSource><worksheetSource sheet="Data" ref="A1:B2"/></cacheSource></pivotCacheDefinition>"#.to_vec(),
    ));
    let original = ooxml_opc::rezip_parts(&parts).unwrap();

    for op in [
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::RemoveSheet { index: 0 },
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "Renamed".to_owned(),
        },
    ] {
        let mut workbook = Workbook::open(&original).unwrap();
        let error = workbook
            .apply_ops(vec![op.clone()], CalculationOptions::default())
            .unwrap_err();
        assert!(
            matches!(&error, Error::InvalidOperation(message)
                if message.contains("pivotCacheDefinition1.xml")),
            "{op:?} was allowed: {error:?}"
        );
    }

    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("D1"),
            "edited",
            CalculationOptions::default(),
        )
        .unwrap();
    Workbook::open(&workbook.save().unwrap()).unwrap();
}

#[test]
fn header_edit_on_a_table_with_a_mismatched_header_is_refused_unchanged() {
    let mut workbook = Workbook::open(&preservation_fixture()).unwrap();
    let before = package_map(&workbook.save().unwrap());
    let model_before = workbook.model().clone();
    let version = workbook.version();

    let error = workbook
        .edit_cell(
            SheetId(0),
            cell("A1"),
            "edited",
            CalculationOptions::default(),
        )
        .unwrap_err();
    let Error::Operation(xlsx_ops::OpError::TableHeaderUnsupported(reason)) = error else {
        panic!("expected a table header refusal, got {error:?}");
    };
    assert_eq!(
        reason,
        "unsupported edit: table Table1 column 2 (B1) needs non-empty, unique text matching its caption"
    );
    assert_eq!(workbook.model(), &model_before);
    assert_eq!(workbook.version(), version);

    let after = package_map(&workbook.save().unwrap());
    for path in ["xl/worksheets/sheet1.xml", "xl/tables/table1.xml"] {
        assert_eq!(after[path], before[path], "{path}");
    }
}

/// `Data` feeds a pivot cache over `A1:B4`, `Report` hosts the pivot table at
/// `D1:F10`, and `Notes` is named by neither.
fn pivoted_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    for name in ["Data", "Report", "Notes"] {
        model.sheets.push(Sheet::new(name));
    }
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    parts.push((
        "xl/pivotCache/pivotCacheDefinition1.xml".to_owned(),
        br#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A1:B4" sheet="Data"/></cacheSource></pivotCacheDefinition>"#.to_vec(),
    ));
    parts.push((
        "xl/pivotTables/pivotTable1.xml".to_owned(),
        br#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" cacheId="1"><location ref="D1:F10" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>"#.to_vec(),
    ));
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#.to_vec(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// A veto that reasons per part has to find a cache the conventional directory
/// scan misses, so one written outside it is typed by its `Override` and still
/// refuses the edits that would strand it.
#[test]
fn refuses_ops_that_would_strand_a_mis_pathed_pivot_cache() {
    let mut model = WorkbookModel::default();
    for name in ["Data", "Notes"] {
        model.sheets.push(Sheet::new(name));
    }
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    parts.push((
        "xl/pivotCacheDefinition1.xml".to_owned(),
        br#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A1:B4" sheet="Data"/></cacheSource></pivotCacheDefinition>"#.to_vec(),
    ));
    let content_types = test_part_text(&parts, "[Content_Types].xml").replace(
        "</Types>",
        r#"<Override PartName="/xl/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#,
    );
    set_test_part(
        &mut parts,
        "[Content_Types].xml",
        content_types.into_bytes(),
    );
    let original = ooxml_opc::rezip_parts(&parts).unwrap();

    for op in [
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "Renamed".to_owned(),
        },
        Op::RemoveSheet { index: 0 },
    ] {
        let mut workbook = Workbook::open(&original).unwrap();
        let error = workbook
            .apply_ops(vec![op.clone()], CalculationOptions::default())
            .unwrap_err();
        assert!(
            matches!(&error, Error::InvalidOperation(message)
                if message.contains("pivotCacheDefinition1.xml")),
            "{op:?} was allowed: {error:?}"
        );
    }

    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(1),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .expect("an unrelated sheet is still free");
    Workbook::open(&workbook.save().unwrap()).unwrap();
}

/// Sheet ids in a batch mean what the ops before them left behind. A batch
/// that drops a sheet ahead of the pivot source and then edits by the id the
/// source has slid into must be read against the shifted list, not the one the
/// workbook opened with.
#[test]
fn resolves_batched_ops_against_the_sheets_the_batch_leaves() {
    let mut model = WorkbookModel::default();
    for name in ["Notes", "Data", "Other"] {
        model.sheets.push(Sheet::new(name));
    }
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    parts.push((
        "xl/pivotCache/pivotCacheDefinition1.xml".to_owned(),
        br#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A1:B4" sheet="Data"/></cacheSource></pivotCacheDefinition>"#.to_vec(),
    ));
    let original = ooxml_opc::rezip_parts(&parts).unwrap();

    let mut workbook = Workbook::open(&original).unwrap();
    let error = workbook
        .apply_ops(
            vec![
                Op::RemoveSheet { index: 0 },
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 1,
                },
                Op::AddSheet {
                    index: 0,
                    name: "Scratch".to_owned(),
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        matches!(&error, Error::InvalidOperation(message)
            if message.contains("pivotCacheDefinition1.xml")),
        "the batch was allowed: {error:?}"
    );
}

/// The veto is per reference, not per workbook: an edit a pivot's source range
/// and its own location both survive must go through.
#[test]
fn allows_structural_ops_no_pivot_reference_names() {
    for op in [
        Op::InsertRows {
            sheet: SheetId(2),
            at: 0,
            count: 1,
        },
        Op::DeleteRows {
            sheet: SheetId(2),
            at: 0,
            count: 1,
        },
        Op::InsertCols {
            sheet: SheetId(2),
            at: 0,
            count: 1,
        },
        Op::DeleteCols {
            sheet: SheetId(2),
            at: 0,
            count: 1,
        },
        Op::RenameSheet {
            sheet: SheetId(2),
            name: "Scratch".to_owned(),
        },
        Op::RemoveSheet { index: 2 },
        Op::InsertRows {
            sheet: SheetId(0),
            at: 4,
            count: 3,
        },
        Op::InsertCols {
            sheet: SheetId(0),
            at: 2,
            count: 1,
        },
        Op::InsertRows {
            sheet: SheetId(1),
            at: 10,
            count: 1,
        },
        Op::InsertCols {
            sheet: SheetId(1),
            at: 6,
            count: 1,
        },
    ] {
        let mut workbook = Workbook::open(&pivoted_fixture()).unwrap();
        workbook
            .apply_ops(vec![op.clone()], CalculationOptions::default())
            .unwrap_or_else(|error| panic!("{op:?} was refused: {error:?}"));
        Workbook::open(&workbook.save().unwrap())
            .unwrap_or_else(|error| panic!("{op:?} would not save: {error:?}"));
    }
}

/// What the cache source and the pivot table's own location name still moves
/// out from under a part nothing can rewrite.
#[test]
fn still_refuses_structural_ops_a_pivot_reference_names() {
    for op in [
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::DeleteRows {
            sheet: SheetId(0),
            at: 3,
            count: 1,
        },
        Op::InsertCols {
            sheet: SheetId(0),
            at: 1,
            count: 1,
        },
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "Renamed".to_owned(),
        },
        Op::RemoveSheet { index: 0 },
        Op::InsertRows {
            sheet: SheetId(1),
            at: 9,
            count: 1,
        },
        Op::InsertCols {
            sheet: SheetId(1),
            at: 5,
            count: 1,
        },
        Op::RemoveSheet { index: 1 },
    ] {
        let mut workbook = Workbook::open(&pivoted_fixture()).unwrap();
        let error = workbook
            .apply_ops(vec![op.clone()], CalculationOptions::default())
            .unwrap_err();
        assert!(
            matches!(&error, Error::InvalidOperation(message) if message.contains("pivot")),
            "{op:?} was allowed: {error:?}"
        );
    }
}

#[test]
fn refuses_structural_ops_that_would_strand_unclaimed_chart_parts() {
    let mut parts = ooxml_opc::unzip_parts(&preservation_fixture()).unwrap();
    parts.push((
        "xl/charts/chart1.xml".to_owned(),
        br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>"#.to_vec(),
    ));
    let original = ooxml_opc::rezip_parts(&parts).unwrap();

    for op in [
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::RemoveSheet { index: 0 },
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "Renamed".to_owned(),
        },
    ] {
        let mut workbook = Workbook::open(&original).unwrap();
        let error = workbook
            .apply_ops(vec![op.clone()], CalculationOptions::default())
            .unwrap_err();
        assert!(
            matches!(&error, Error::InvalidOperation(message) if message.contains("chart1.xml")),
            "{op:?} was allowed: {error:?}"
        );
    }

    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("D1"),
            "edited",
            CalculationOptions::default(),
        )
        .unwrap();
    Workbook::open(&workbook.save().unwrap()).unwrap();
}

#[test]
fn non_worksheet_sheets_stay_typed_and_byte_identical() {
    let original = non_worksheet_fixture();
    let before = package_map(&original);
    let mut workbook = Workbook::open(&original).unwrap();
    assert_eq!(workbook.sheet_count(), 3);
    assert!(workbook.model().sheets[1].used_range().is_none());
    assert!(matches!(
        workbook.edit_cell(
            SheetId(1),
            cell("A1"),
            "blocked",
            CalculationOptions::default()
        ),
        Err(Error::InvalidOperation(_))
    ));
    workbook
        .edit_cell(
            SheetId(0),
            cell("A1"),
            "edited",
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let after = package_map(&saved);
    assert_eq!(
        after["xl/chartsheets/sheet1.xml"],
        before["xl/chartsheets/sheet1.xml"]
    );
    assert_eq!(
        after["xl/dialogsheets/sheet1.xml"],
        before["xl/dialogsheets/sheet1.xml"]
    );
    let relationships = String::from_utf8(after["xl/_rels/workbook.xml.rels"].clone()).unwrap();
    assert!(relationships.contains("/chartsheet\""));
    assert!(relationships.contains("/dialogsheet\""));
    assert_eq!(relationships.matches("/worksheet\"").count(), 1);
    let content_types = String::from_utf8(after["[Content_Types].xml"].clone()).unwrap();
    assert!(content_types.contains("spreadsheetml.chartsheet+xml"));
    assert!(content_types.contains("spreadsheetml.dialogsheet+xml"));
    assert!(
        !String::from_utf8(after["xl/chartsheets/sheet1.xml"].clone())
            .unwrap()
            .contains("sheetData")
    );
    Workbook::open(&saved).unwrap();
}

#[test]
fn strict_prefixed_templates_keep_namespaces_relationships_and_mc_order() {
    let original = strict_prefixed_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .edit_cell(SheetId(0), cell("A1"), "2", CalculationOptions::default())
        .unwrap();
    workbook
        .apply_ops(
            vec![Op::AddSheet {
                index: 1,
                name: "Added".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let parts = package_map(&saved);
    let workbook_xml = String::from_utf8(parts["xl/workbook.xml"].clone()).unwrap();
    let strict_main = r#"xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main""#;
    let strict_rel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    assert!(workbook_xml.contains(&format!(r#"<sheets xmlns:r="{strict_rel}" {strict_main}"#)));
    assert!(workbook_xml.contains(r#"<sheet name="Data" sheetId="1" rel:id="rId1"/>"#));
    assert!(workbook_xml.contains(r#"r:id="rId2""#));
    assert!(!workbook_xml.contains("calcPr"));
    assert!(workbook_xml.contains("<s:definedName name=\"StrictName\">Data!$A$1</s:definedName>"));
    let worksheet = String::from_utf8(parts["xl/worksheets/sheet1.xml"].clone()).unwrap();
    assert!(worksheet.contains(r#"<x:sheetData marker="keep"/>"#));
    assert!(
        worksheet.find("<mc:AlternateContent").unwrap() < worksheet.find("sheetData>").unwrap()
    );
    assert!(worksheet.contains("row r=\"1\""));
    assert!(worksheet.contains("c r=\"A1\""));
    assert!(worksheet.contains("<v>2</v>"));
    assert!(worksheet.contains("<s:sheetData"));
    let relationships = String::from_utf8(parts["xl/_rels/workbook.xml.rels"].clone()).unwrap();
    assert_eq!(
        relationships
            .matches("http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet")
            .count(),
        2
    );
    assert!(!relationships.contains("schemas.openxmlformats.org/officeDocument"));
    let added = String::from_utf8(parts["xl/worksheets/sheet2.xml"].clone()).unwrap();
    assert!(added.contains("xmlns=\"http://purl.oclc.org/ooxml/spreadsheetml/main\""));
    let content_types = String::from_utf8(parts["[Content_Types].xml"].clone()).unwrap();
    assert!(content_types.contains(r#"PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.ms-excel.worksheet+xml""#));
    assert_eq!(Workbook::open(&saved).unwrap().sheet_count(), 2);
}

#[test]
fn no_edit_round_trip_keeps_calculation_chain_and_source_parts() {
    let original = preservation_fixture();
    let before = ooxml_opc::unzip_parts(&original).unwrap();
    let saved = Workbook::open(&original).unwrap().save().unwrap();
    assert_eq!(saved, original);
    let after = ooxml_opc::unzip_parts(&saved).unwrap();
    assert_eq!(after, before);
    assert!(package_map(&saved).contains_key("xl/calcChain.xml"));
}

fn stored_zip_with_duplicate_members(parts: &[(String, Vec<u8>)]) -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut directory = Vec::new();
    for (name, contents) in parts {
        let offset = u32::try_from(bytes.len()).unwrap();
        let size = u32::try_from(contents.len()).unwrap();
        let name_len = u16::try_from(name.len()).unwrap();
        let mut crc = u32::MAX;
        for &byte in contents {
            crc ^= u32::from(byte);
            for _ in 0..8 {
                crc = if crc & 1 != 0 {
                    (crc >> 1) ^ 0xedb88320
                } else {
                    crc >> 1
                };
            }
        }
        let crc = !crc;

        let mut local = [0_u8; 30];
        local[..4].copy_from_slice(&0x04034b50_u32.to_le_bytes());
        local[4..6].copy_from_slice(&20_u16.to_le_bytes());
        local[12..14].copy_from_slice(&0x0021_u16.to_le_bytes());
        local[14..18].copy_from_slice(&crc.to_le_bytes());
        local[18..22].copy_from_slice(&size.to_le_bytes());
        local[22..26].copy_from_slice(&size.to_le_bytes());
        local[26..28].copy_from_slice(&name_len.to_le_bytes());
        bytes.extend_from_slice(&local);
        bytes.extend_from_slice(name.as_bytes());
        bytes.extend_from_slice(contents);

        let mut central = [0_u8; 46];
        central[..4].copy_from_slice(&0x02014b50_u32.to_le_bytes());
        central[4..6].copy_from_slice(&20_u16.to_le_bytes());
        central[6..8].copy_from_slice(&20_u16.to_le_bytes());
        central[14..16].copy_from_slice(&0x0021_u16.to_le_bytes());
        central[16..20].copy_from_slice(&crc.to_le_bytes());
        central[20..24].copy_from_slice(&size.to_le_bytes());
        central[24..28].copy_from_slice(&size.to_le_bytes());
        central[28..30].copy_from_slice(&name_len.to_le_bytes());
        central[42..46].copy_from_slice(&offset.to_le_bytes());
        directory.extend_from_slice(&central);
        directory.extend_from_slice(name.as_bytes());
    }
    let mut end = [0_u8; 22];
    let count = u16::try_from(parts.len()).unwrap();
    end[..4].copy_from_slice(&0x06054b50_u32.to_le_bytes());
    end[8..10].copy_from_slice(&count.to_le_bytes());
    end[10..12].copy_from_slice(&count.to_le_bytes());
    end[12..16].copy_from_slice(&u32::try_from(directory.len()).unwrap().to_le_bytes());
    end[16..20].copy_from_slice(&u32::try_from(bytes.len()).unwrap().to_le_bytes());
    bytes.extend_from_slice(&directory);
    bytes.extend_from_slice(&end);
    bytes
}

#[test]
fn no_edit_save_drops_conflicting_duplicate_members() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    model.sheets.push(sheet);
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    model.sheets[0].cell_mut(cell("A1")).unwrap().value = CellValue::Number { value: 2.0 };
    let last_sheet = xlsx_parse::serialize_workbook(&model)
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap();
    parts.push(last_sheet.clone());
    let source = stored_zip_with_duplicate_members(&parts);
    let unique: Vec<&str> = parts[..parts.len() - 1]
        .iter()
        .map(|(name, _)| name.as_str())
        .collect();
    assert!(!ooxml_opc::SourceContainer::new(source.clone()).holds_exactly(unique.clone()));
    assert_eq!(
        ooxml_opc::unzip_parts(&source).unwrap().len(),
        parts.len() - 1
    );
    let workbook = Workbook::open_recalculated(&source, CalculationOptions::default()).unwrap();
    assert_eq!(
        workbook.model().sheets[0].cell(cell("A1")).unwrap().value,
        CellValue::Number { value: 2.0 }
    );
    let saved = workbook.save().unwrap();
    assert_ne!(saved, source);
    let saved_parts = ooxml_opc::unzip_parts(&saved).unwrap();
    assert_eq!(saved_parts.len(), parts.len() - 1);
    assert!(ooxml_opc::SourceContainer::new(saved).holds_exactly(unique));
    let sheets: Vec<_> = saved_parts
        .iter()
        .filter(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .collect();
    assert_eq!(sheets.len(), 1);
    assert_eq!(sheets[0], &last_sheet);
}

fn recalculation_fixture(formula: &str, cache: &str) -> Vec<u8> {
    let mut parts = preservation_fixture_parts();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s" s="0"><v>0</v></c></row><row r="2"><c r="B2" s="0"><f>{formula}</f>{cache}</c></row></sheetData></worksheet>"#,
        )
        .into_bytes(),
    );
    let mut bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let comment = b"source archive";
    let end = bytes.len();
    bytes[end - 2..].copy_from_slice(&(comment.len() as u16).to_le_bytes());
    bytes.extend_from_slice(comment);
    bytes
}

#[test]
fn recalculated_values_leave_source_caches_and_container_unchanged() {
    let options = CalculationOptions {
        now_serial: Some(45000.25),
    };
    for (formula, cache, value) in [
        ("1+2", "<v>999</v>", 3.0),
        ("1+2", "", 3.0),
        ("NOW()", "<v>1</v>", 45000.25),
        ("TODAY()", "<v>1</v>", 45000.0),
    ] {
        let source = recalculation_fixture(formula, cache);
        for mut workbook in [
            Workbook::open_recalculated(&source, options).unwrap(),
            Workbook::open_collaborative_recalculated(&source, 701, options).unwrap(),
        ] {
            assert_eq!(
                workbook.model().sheets[0].cell(cell("B2")).unwrap().value,
                CellValue::Number { value },
            );
            assert_eq!(workbook.save().unwrap(), source, "{formula} {cache}");
            workbook.recalculate_all(options);
            let saved = workbook.save().unwrap();
            assert_ne!(saved, source, "{formula} {cache}");
            assert_eq!(
                Workbook::open(&saved).unwrap().model().sheets[0]
                    .cell(cell("B2"))
                    .unwrap()
                    .value,
                CellValue::Number { value },
            );
        }
    }
}

#[test]
fn edits_history_and_remote_updates_after_recalculation_are_saved() {
    let source = recalculation_fixture("1+2", "<v>999</v>");
    let options = CalculationOptions::default();
    let saved_value = |workbook: &Workbook, value| {
        let saved = workbook.save().unwrap();
        assert_ne!(saved, source);
        assert!(!package_map(&saved).contains_key("xl/calcChain.xml"));
        assert_eq!(
            Workbook::open(&saved).unwrap().model().sheets[0]
                .cell(cell("B2"))
                .unwrap()
                .value,
            CellValue::Number { value },
        );
    };
    for mut workbook in [
        Workbook::open_recalculated(&source, options).unwrap(),
        Workbook::open_collaborative_recalculated(&source, 702, options).unwrap(),
    ] {
        workbook
            .edit_cell(SheetId(0), cell("B2"), "7", options)
            .unwrap();
        saved_value(&workbook, 7.0);
        workbook.undo(options).unwrap();
        saved_value(&workbook, 3.0);
        workbook.redo(options).unwrap();
        saved_value(&workbook, 7.0);
    }
    let mut peer = Workbook::open_collaborative_recalculated(&source, 703, options).unwrap();
    let mut writer = Workbook::open_collaborative_recalculated(&source, 704, options).unwrap();
    let before = peer.encode_state_vector_v1();
    writer
        .edit_cell(SheetId(0), cell("B2"), "7", options)
        .unwrap();
    peer.apply_update_v1(&writer.encode_diff_v1(&before).unwrap(), options)
        .unwrap();
    saved_value(&peer, 7.0);
}

#[test]
fn defined_names_follow_renames_and_drop_ambiguous_references() {
    let original = defined_names_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(0),
                name: "Renamed Sheet".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = package_map(&workbook.save().unwrap());
    let workbook_xml = String::from_utf8(saved["xl/workbook.xml"].clone()).unwrap();
    assert!(workbook_xml.contains("&apos;Renamed Sheet&apos;!$A$1"));
    assert!(!workbook_xml.contains(r#"name="AmbiguousData""#));
    assert!(workbook_xml.contains(r#"name="Unrelated">42</definedName>"#));
}

#[test]
fn renaming_a_function_named_sheet_keeps_its_defined_names() {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("SUM"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="SUM" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Qualified">SUM(SUM!$A$1:$A$10)</definedName><definedName name="Unqualified">SUM($A$1:$A$10)</definedName></definedNames></workbook>"#.to_vec(),
    );
    let original = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .apply_ops(
            vec![Op::RenameSheet {
                sheet: SheetId(0),
                name: "Renamed".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let workbook_xml = String::from_utf8(package_map(&saved)["xl/workbook.xml"].clone()).unwrap();
    assert!(workbook_xml.contains(r#"name="Qualified">SUM(Renamed!$A$1:$A$10)</definedName>"#));
    assert!(workbook_xml.contains(r#"name="Unqualified">SUM($A$1:$A$10)</definedName>"#));
    Workbook::open(&saved).unwrap();
}

#[test]
fn scoped_defined_names_remap_indices_and_drop_deleted_scopes() {
    let original = defined_names_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 1 }],
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .apply_ops(
            vec![Op::AddSheet {
                index: 0,
                name: "Fresh".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let parts = package_map(&saved);
    let workbook_xml = String::from_utf8(parts["xl/workbook.xml"].clone()).unwrap();
    assert!(!workbook_xml.contains(r#"name="LocalMiddle""#));
    assert!(workbook_xml.contains(r#"name="LocalData" localSheetId="1""#));
    assert!(workbook_xml.contains(r#"name="LocalTail" localSheetId="2""#));
    Workbook::open(&saved).unwrap();
}

#[test]
fn undo_restores_defined_names_dropped_by_a_sheet_removal() {
    let original = defined_names_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    let before = workbook.model().defined_names.clone();
    workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 1 }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert!(
        !workbook
            .model()
            .defined_names
            .iter()
            .any(|defined| defined.name == "LocalMiddle")
    );
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().defined_names, before);
}

/// Conditional formats the file wrote stay at their original geometry after an
/// axis edit, and the file must still open even though those ranges have
/// drifted; drawings, data validations and comments follow the edit.
#[test]
fn row_insertion_preserves_unmodeled_ranges_and_moves_anchors_without_corruption() {
    let original = preservation_fixture();
    let before = package_map(&original);
    let mut workbook = Workbook::open(&original).unwrap();
    workbook
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let after = package_map(&saved);
    let worksheet = String::from_utf8(after["xl/worksheets/sheet1.xml"].clone()).unwrap();
    assert!(worksheet.contains(r#"<autoFilter ref="A2:B3""#));
    assert!(worksheet.contains(r#"<dataValidation type="whole" sqref="B3""#));
    assert!(worksheet.contains(r#"<conditionalFormatting sqref="B2""#));
    assert!(
        String::from_utf8(after["xl/comments1.xml"].clone())
            .unwrap()
            .contains(r#"<comment ref="B3""#)
    );
    let moved = String::from_utf8(before["xl/drawings/drawing1.xml"].clone())
        .unwrap()
        .replace(
            "<xdr:row>0</xdr:row></xdr:from>",
            "<xdr:row>1</xdr:row></xdr:from>",
        )
        .replace(
            "<xdr:row>2</xdr:row></xdr:to>",
            "<xdr:row>3</xdr:row></xdr:to>",
        );
    assert_eq!(after["xl/drawings/drawing1.xml"], moved.into_bytes());
    Workbook::open(&saved).unwrap();
}

#[test]
fn remove_then_add_is_fresh_while_undo_restores_exact_sheet_identity() {
    let original = preservation_fixture();
    let mut replaced = Workbook::open(&original).unwrap();
    replaced
        .apply_ops(
            vec![Op::AddSheet {
                index: 1,
                name: "Keep".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    replaced
        .apply_ops(
            vec![Op::RemoveSheet { index: 0 }],
            CalculationOptions::default(),
        )
        .unwrap();
    replaced
        .apply_ops(
            vec![Op::AddSheet {
                index: 0,
                name: "Data".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let replaced_parts = package_map(&replaced.save().unwrap());
    assert!(!replaced_parts.contains_key("xl/worksheets/sheet1.xml"));
    for (path, bytes) in &replaced_parts {
        if path.starts_with("xl/worksheets/") && path.ends_with(".xml") {
            assert!(
                !String::from_utf8(bytes.clone())
                    .unwrap()
                    .contains("<autoFilter")
            );
        }
    }

    let mut restored = Workbook::open(&original).unwrap();
    restored
        .apply_ops(
            vec![Op::AddSheet {
                index: 1,
                name: "Keep".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    restored
        .apply_ops(
            vec![Op::RemoveSheet { index: 0 }],
            CalculationOptions::default(),
        )
        .unwrap();
    restored.undo(CalculationOptions::default()).unwrap();
    let restored_parts = package_map(&restored.save().unwrap());
    assert!(
        String::from_utf8(restored_parts["xl/worksheets/sheet1.xml"].clone())
            .unwrap()
            .contains("<autoFilter")
    );
}

/// Provenance is recorded against the address a cell was read from, so a row
/// or column edit that moves the cell has to move it too.
#[test]
fn shared_string_provenance_follows_cells_through_row_and_column_edits() {
    let mut workbook = Workbook::open(&ambiguous_shared_string_fixture()).unwrap();
    workbook
        .apply_ops(
            vec![
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 2,
                },
                Op::InsertCols {
                    sheet: SheetId(0),
                    at: 0,
                    count: 1,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();

    let inserted = saved_sheet_text(&workbook);
    assert!(
        inserted.contains(r#"<c r="C4" t="s"><v>0</v></c>"#),
        "{inserted}"
    );
    assert!(
        inserted.contains(r#"<c r="E4" t="s"><v>1</v></c>"#),
        "the bold entry collapsed onto the plain one: {inserted}"
    );

    workbook
        .apply_ops(
            vec![
                Op::DeleteRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 2,
                },
                Op::DeleteCols {
                    sheet: SheetId(0),
                    at: 0,
                    count: 1,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();

    let deleted = saved_sheet_text(&workbook);
    assert!(
        deleted.contains(r#"<c r="B2" t="s"><v>0</v></c>"#),
        "{deleted}"
    );
    assert!(
        deleted.contains(r#"<c r="D2" t="s"><v>1</v></c>"#),
        "the bold entry collapsed onto the plain one: {deleted}"
    );
}

/// Deleting the column a cell sits in drops its provenance with the cell; the
/// surviving cell keeps its own.
#[test]
fn deleting_a_column_leaves_the_surviving_cell_on_its_own_entry() {
    let mut workbook = Workbook::open(&ambiguous_shared_string_fixture()).unwrap();
    workbook
        .apply_ops(
            vec![Op::DeleteCols {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();

    let saved = saved_sheet_text(&workbook);
    assert!(
        saved.contains(r#"<c r="C2" t="s"><v>1</v></c>"#),
        "the bold entry was lost when the plain one was deleted: {saved}"
    );
    assert!(!saved.contains(r#"<v>0</v>"#), "{saved}");
}

#[test]
fn undo_and_redo_restore_shared_string_provenance() {
    let mut workbook = Workbook::open(&ambiguous_shared_string_fixture()).unwrap();
    workbook
        .apply_ops(
            vec![Op::DeleteRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let deleted = saved_sheet_text(&workbook);
    assert!(
        deleted.contains(r#"<c r="D1" t="s"><v>1</v></c>"#),
        "{deleted}"
    );

    workbook.undo(CalculationOptions::default()).unwrap();
    let undone = saved_sheet_text(&workbook);
    assert!(
        undone.contains(r#"<c r="B2" t="s"><v>0</v></c>"#),
        "{undone}"
    );
    assert!(
        undone.contains(r#"<c r="D2" t="s"><v>1</v></c>"#),
        "{undone}"
    );

    workbook.redo(CalculationOptions::default()).unwrap();
    let redone = saved_sheet_text(&workbook);
    assert!(
        redone.contains(r#"<c r="D1" t="s"><v>1</v></c>"#),
        "{redone}"
    );
}

fn charted_model(chart: SheetChart) -> WorkbookModel {
    let mut sheet = Sheet::new("Data");
    sheet.charts.push(chart);
    let mut model = WorkbookModel::default();
    model.sheets.push(sheet);
    model
}

fn sample_chart() -> SheetChart {
    SheetChart {
        raw_xml: None,
        part: "xl/charts/chart1.xml".to_owned(),
        drawing: "xl/drawings/drawing1.xml".to_owned(),
        anchor_index: 0,
        anchor: ChartAnchor::TwoCell {
            from: AnchorCell::default(),
            to: AnchorCell {
                col: 4,
                row: 8,
                ..AnchorCell::default()
            },
            edit_as: AnchorEditAs::TwoCell,
        },
        refs: vec![ChartRef {
            kind: ChartRefKind::Values,
            formula: "Data!$A$1:$A$2".to_owned(),
        }],
    }
}

/// Chart state a peer controls reaches the writer, so an off-grid anchor, a
/// smuggled part path and two charts claiming one anchor are all refused before
/// anything is written. A reference holding a character xml cannot carry is
/// opened content here, kept as authored. tests/chart_control_references.rs
/// covers the edits and snapshots that would rewrite one, and workbook/charts.rs
/// the check that peer states and hydrated snapshots pass.
#[test]
fn refuses_chart_state_the_writer_could_not_express() {
    let off_grid = {
        let mut chart = sample_chart();
        chart.anchor = ChartAnchor::TwoCell {
            from: AnchorCell::default(),
            to: AnchorCell {
                col: 4,
                row: MAX_ROWS,
                ..AnchorCell::default()
            },
            edit_as: AnchorEditAs::TwoCell,
        };
        (chart, "off the sheet grid")
    };
    let traversal = {
        let mut chart = sample_chart();
        chart.part = "../../etc/passwd".to_owned();
        (chart, "not a package part path")
    };
    let absolute = {
        let mut chart = sample_chart();
        chart.drawing = "/xl/drawings/drawing1.xml".to_owned();
        (chart, "not a package part path")
    };
    for (chart, reason) in [off_grid, traversal, absolute] {
        let Err(error) = Workbook::from_model(charted_model(chart)) else {
            panic!("{reason} must be refused");
        };
        assert!(
            matches!(&error, Error::InvalidOperation(message) if message.contains(reason)),
            "{reason}: {error:?}"
        );
    }

    // a frame is addressed by its drawing anchor, so two charts on one anchor
    // are refused even when they name different parts.
    for twin in [sample_chart(), {
        let mut other = sample_chart();
        other.part = "xl/charts/chart2.xml".to_owned();
        other
    }] {
        let mut model = charted_model(sample_chart());
        model.sheets[0].charts.push(twin);
        let Err(error) = Workbook::from_model(model) else {
            panic!("two charts on one anchor must be refused");
        };
        assert!(
            matches!(&error, Error::InvalidOperation(message)
                if message.contains("same drawing anchor")),
            "{error:?}"
        );
    }
}

/// Chart parts come out of the package a workbook was opened with, and this
/// crate creates none. A chart-bearing model with no source would save as a
/// workbook that lost every chart, so every door into one is closed.
#[test]
fn refuses_chart_state_with_no_source_package_to_preserve_it() {
    for build in [
        Workbook::from_model as fn(WorkbookModel) -> Result<Workbook, Error>,
        |model| Workbook::from_model_collaborative(model, 7),
    ] {
        let Err(error) = build(charted_model(sample_chart())) else {
            panic!("a chart with no source package must be refused");
        };
        assert!(
            matches!(&error, Error::InvalidOperation(message)
                if message.contains("only be preserved from a source package")),
            "{error:?}"
        );
    }

    let error = xlsx_parse::serialize_workbook(&charted_model(sample_chart())).unwrap_err();
    assert!(format!("{error}").contains("written back into the package it was read from"));

    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("D1"),
            "edited",
            CalculationOptions::default(),
        )
        .unwrap();
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts.len(), 1);
}

/// An insertion that would push a marker a chart must move past the last row
/// is refused. Clamping it would shrink an object whose `editAs` forbids
/// resizing, or collapse it outright.
#[test]
fn refuses_an_insertion_that_would_push_a_chart_anchor_off_the_grid() {
    for (mode, edit_as) in [
        ("twoCell", AnchorEditAs::TwoCell),
        ("oneCell", AnchorEditAs::OneCell),
    ] {
        let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
        let drawing = String::from_utf8(CHART_DRAWING.to_vec())
            .unwrap()
            .replace(r#"editAs="oneCell""#, &format!(r#"editAs="{mode}""#))
            .replace(
                "<xdr:row>4</xdr:row>",
                &format!("<xdr:row>{}</xdr:row>", MAX_ROWS - 6),
            )
            .replace(
                "<xdr:row>19</xdr:row>",
                &format!("<xdr:row>{}</xdr:row>", MAX_ROWS - 2),
            );
        set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
        let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let anchored = ChartAnchor::TwoCell {
            from: AnchorCell {
                col: 2,
                col_off: 12_700,
                row: MAX_ROWS - 6,
                row_off: 0,
            },
            to: AnchorCell {
                col: 8,
                col_off: 0,
                row: MAX_ROWS - 2,
                row_off: 0,
            },
            edit_as,
        };
        assert_eq!(workbook.model().sheets[0].charts[0].anchor, anchored);

        let error = workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 4,
                }],
                CalculationOptions::default(),
            )
            .unwrap_err();
        assert!(
            matches!(&error, Error::InvalidOperation(message)
                if message.contains("push a chart anchor past the sheet boundary")),
            "{mode}: {error:?}"
        );
        assert_eq!(
            workbook.model().sheets[0].charts[0].anchor,
            anchored,
            "a refused insertion must leave the anchor alone"
        );

        workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 1,
                }],
                CalculationOptions::default(),
            )
            .expect("an insertion every marker survives is accepted");
    }
}

/// Removing a charted sheet strands the references that named it, so the
/// remaining sheets' chart state must reach the shared document. Undo must put
/// it back, and neither direction may leave the model ahead of the authority.
#[test]
fn removing_a_charted_sheet_synchronises_and_undoes_cleanly() {
    let mut workbook = Workbook::open(&cross_sheet_charted_fixture()).unwrap();
    let plotted =
        |workbook: &Workbook| workbook.model().sheets[0].charts[0].refs[2].formula.clone();
    assert_eq!(plotted(&workbook), "Source!$A$1:$A$2");

    workbook
        .apply_ops(
            vec![Op::RemoveSheet { index: 1 }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(plotted(&workbook), "#REF!");
    assert_eq!(workbook.model().sheets.len(), 1);

    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(plotted(&workbook), "Source!$A$1:$A$2");
    assert_eq!(workbook.model().sheets.len(), 2);

    workbook.redo(CalculationOptions::default()).unwrap();
    assert_eq!(plotted(&workbook), "#REF!");
    assert_eq!(workbook.model().sheets.len(), 1);

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.model().sheets[0].charts[0].refs[2].formula,
        "#REF!"
    );
}

/// The point the chart paints under resolves to the chart, a point beside it
/// to nothing, and a scrolled-away viewport publishes no region at all.
#[test]
fn a_point_over_a_chart_resolves_to_it_and_a_point_beside_it_does_not() {
    let workbook = Workbook::open(&charted_fixture()).unwrap();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 800.0,
        height: 600.0,
    };
    let anchored = workbook.chart_at_point(&viewport, 300.0, 150.0).unwrap();
    assert_eq!(
        anchored.map(|chart| chart.id),
        Some("xl/drawings/drawing1.xml#0".to_owned())
    );
    assert_eq!(workbook.chart_at_point(&viewport, 4.0, 4.0).unwrap(), None);
    assert_eq!(
        workbook
            .chart_at_point(
                &Viewport {
                    x: 4_000.0,
                    y: 4_000.0,
                    width: 800.0,
                    height: 600.0,
                },
                300.0,
                150.0,
            )
            .unwrap(),
        None
    );
}

/// Moving a chart is one undo step that survives a save and reopen: the new
/// anchor reaches the drawing part, and undo puts the old one back.
#[test]
fn a_moved_chart_survives_a_save_and_undoes_in_one_step() {
    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    let before = workbook.model().sheets[0].charts[0].anchor;
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 800.0,
        height: 600.0,
    };
    let region = workbook
        .chart_at_point(&viewport, 300.0, 150.0)
        .unwrap()
        .expect("the fixture anchors a chart under this point");

    assert!(
        workbook
            .move_chart(
                SheetId(0),
                &region.id,
                70.0,
                45.0,
                CalculationOptions::default()
            )
            .unwrap()
            .applied
    );
    let moved = workbook.model().sheets[0].charts[0].anchor;
    assert_ne!(moved, before);

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, moved);

    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().sheets[0].charts[0].anchor, before);
    workbook.redo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().sheets[0].charts[0].anchor, moved);
}

/// Resizing a two-cell chart is one undo step that survives a save and reopen:
/// both corners reach the drawing part, the anchor resolves back to the dragged
/// rect, and the way the anchor follows a grid edit is untouched.
#[test]
fn a_resized_chart_survives_a_save_and_undoes_in_one_step() {
    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    let before = workbook.model().sheets[0].charts[0].anchor;
    let geometry = GridGeometry::new(&workbook.model().sheets[0], &workbook.model().styles);
    let before_rect = resolve_chart_anchor(before, &geometry, 0, 0).unwrap().rect;

    assert!(
        workbook
            .resize_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                ChartResize {
                    left: 0.0,
                    top: 0.0,
                    right: 96.0,
                    bottom: 48.0,
                },
                CalculationOptions::default(),
            )
            .unwrap()
            .applied
    );
    let resized = workbook.model().sheets[0].charts[0].anchor;
    assert_ne!(resized, before);
    assert_eq!(
        resized.edit_as(),
        AnchorEditAs::OneCell,
        "a resize must not change how the anchor follows a grid edit"
    );
    let after_rect = resolve_chart_anchor(resized, &geometry, 0, 0).unwrap().rect;
    assert_eq!(after_rect.x, before_rect.x, "the left edge did not move");
    assert_eq!(after_rect.y, before_rect.y, "the top edge did not move");
    assert!(
        (after_rect.w - (before_rect.w + 96.0)).abs() < 0.5,
        "{after_rect:?} after {before_rect:?}"
    );
    assert!(
        (after_rect.h - (before_rect.h + 48.0)).abs() < 0.5,
        "{after_rect:?} after {before_rect:?}"
    );

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, resized);

    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().sheets[0].charts[0].anchor, before);
    let undone = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(undone.model().sheets[0].charts[0].anchor, before);
    workbook.redo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model().sheets[0].charts[0].anchor, resized);
}

/// An east or south resize leaves the `from` marker exactly as read, even when
/// it sits on a hidden column or carries an offset past its row's height.
#[test]
fn a_resize_keeps_the_marker_of_an_edge_that_did_not_move() {
    let hidden_from_column = {
        let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
        let sheet = test_part_text(&parts, "xl/worksheets/sheet1.xml").replace(
            "<sheetData>",
            r#"<cols><col min="3" max="3" width="9" customWidth="1" hidden="1"/></cols><sheetData>"#,
        );
        set_test_part(&mut parts, "xl/worksheets/sheet1.xml", sheet.into_bytes());
        ooxml_opc::rezip_parts(&parts).unwrap()
    };
    let oversized_row_offset = {
        let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
        let drawing = String::from_utf8(CHART_DRAWING.to_vec()).unwrap().replace(
            "<xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff>",
            "<xdr:row>4</xdr:row><xdr:rowOff>762000</xdr:rowOff>",
        );
        set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
        ooxml_opc::rezip_parts(&parts).unwrap()
    };
    let from_of = |anchor: ChartAnchor| match anchor {
        ChartAnchor::TwoCell { from, .. } => from,
        other => panic!("expected a two-cell anchor, got {other:?}"),
    };

    for (bytes, edges, expected_from) in [
        (
            hidden_from_column,
            ChartResize {
                right: 40.0,
                ..ChartResize::default()
            },
            AnchorCell {
                col: 2,
                col_off: 12700,
                row: 4,
                row_off: 0,
            },
        ),
        (
            oversized_row_offset,
            ChartResize {
                bottom: 30.0,
                ..ChartResize::default()
            },
            AnchorCell {
                col: 2,
                col_off: 12700,
                row: 4,
                row_off: 762000,
            },
        ),
    ] {
        let mut workbook = Workbook::open(&bytes).unwrap();
        let before = workbook.model().sheets[0].charts[0].anchor;
        assert_eq!(from_of(before), expected_from);

        assert!(
            workbook
                .resize_chart(
                    SheetId(0),
                    "xl/drawings/drawing1.xml#0",
                    edges,
                    CalculationOptions::default(),
                )
                .unwrap()
                .applied
        );
        let resized = workbook.model().sheets[0].charts[0].anchor;
        assert_ne!(resized, before, "{edges:?} must move an edge");
        assert_eq!(
            from_of(resized),
            expected_from,
            "{edges:?} must not renormalize the untouched corner"
        );

        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(reopened.model().sheets[0].charts[0].anchor, resized);
        assert_eq!(
            from_of(reopened.model().sheets[0].charts[0].anchor),
            expected_from
        );
    }
}

/// A resize is clamped to a pixel and to the grid rather than collapsing into
/// an inverted anchor no save could write.
#[test]
fn a_resize_keeps_a_pixel_of_chart_on_the_sheet() {
    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    let before = workbook.model().sheets[0].charts[0].anchor;
    let geometry = GridGeometry::new(&workbook.model().sheets[0], &workbook.model().styles);
    let before_rect = resolve_chart_anchor(before, &geometry, 0, 0).unwrap().rect;

    let frame = "xl/drawings/drawing1.xml#0";
    workbook
        .resize_chart(
            SheetId(0),
            frame,
            ChartResize {
                left: -10_000.0,
                top: -10_000.0,
                right: -(before_rect.w as f32) - 500.0,
                bottom: -(before_rect.h as f32) - 500.0,
            },
            CalculationOptions::default(),
        )
        .unwrap();
    let resized = workbook.model().sheets[0].charts[0].anchor;
    let rect = resolve_chart_anchor(resized, &geometry, 0, 0).unwrap().rect;
    assert_eq!(rect.x, 0.0, "the left edge stops at the sheet");
    assert_eq!(rect.y, 0.0, "the top edge stops at the sheet");
    assert!(rect.w >= 1.0, "{rect:?}");
    assert!(rect.h >= 1.0, "{rect:?}");
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, resized);

    assert!(
        !workbook
            .resize_chart(
                SheetId(0),
                frame,
                ChartResize::default(),
                CalculationOptions::default(),
            )
            .unwrap()
            .applied,
        "a resize with no edge movement changes nothing"
    );
}

/// A one-cell anchor keeps its size in `xdr:ext`, which a save never rewrites,
/// and an absolute anchor carries its position in attributes; resizing either
/// is refused before anything changes.
#[test]
fn resizing_refuses_a_one_cell_and_an_absolute_anchor() {
    let one_cell = {
        let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
        let drawing = String::from_utf8(CHART_DRAWING.to_vec())
            .unwrap()
            .replace(
                r#"<xdr:twoCellAnchor editAs="oneCell">"#,
                "<xdr:oneCellAnchor>",
            )
            .replace(
                "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>",
                "",
            )
            .replace("</xdr:twoCellAnchor>", "</xdr:oneCellAnchor>")
            .replace(
                "<xdr:graphicFrame>",
                r#"<xdr:ext cx="1905000" cy="1143000"/><xdr:graphicFrame>"#,
            );
        set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
        ooxml_opc::rezip_parts(&parts).unwrap()
    };
    let absolute = {
        let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
        let drawing = String::from_utf8(CHART_DRAWING.to_vec())
            .unwrap()
            .replace(
                r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#,
                r#"<xdr:absoluteAnchor><xdr:pos x="95250" y="190500"/><xdr:ext cx="1905000" cy="1143000"/>"#,
            )
            .replace("</xdr:twoCellAnchor>", "</xdr:absoluteAnchor>");
        set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
        ooxml_opc::rezip_parts(&parts).unwrap()
    };

    for (bytes, kind, reason) in [
        (one_cell, "OneCell", "one-cell extent"),
        (absolute, "Absolute", "pinned"),
    ] {
        let mut workbook = Workbook::open(&bytes).unwrap();
        assert_eq!(
            match workbook.model().sheets[0].charts[0].anchor {
                ChartAnchor::OneCell { .. } => "OneCell",
                ChartAnchor::Absolute { .. } => "Absolute",
                ChartAnchor::TwoCell { .. } => "TwoCell",
            },
            kind
        );
        let before = workbook.model().sheets[0].charts[0].anchor;
        let saved = workbook.save().unwrap();
        let error = workbook
            .resize_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                ChartResize {
                    left: 0.0,
                    top: 0.0,
                    right: 50.0,
                    bottom: 50.0,
                },
                CalculationOptions::default(),
            )
            .unwrap_err();
        assert!(
            matches!(&error, Error::InvalidOperation(message) if message.contains(reason)),
            "{error:?}"
        );
        assert_eq!(workbook.model().sheets[0].charts[0].anchor, before);
        assert_eq!(
            workbook.save().unwrap(),
            saved,
            "a refused resize must leave the package alone"
        );
    }
}

/// One drawing anchor held by two sheets is one element in one part, so a
/// resize repins every sheet holding it and undo takes them back together.
#[test]
fn a_resize_repins_every_sheet_sharing_the_drawing() {
    let mut workbook = Workbook::open(&shared_drawing_fixture()).unwrap();
    assert_eq!(
        workbook.model().sheets[1].charts[0].drawing,
        workbook.model().sheets[0].charts[0].drawing,
        "the fixture must share one drawing"
    );
    let before = workbook.model().sheets[0].charts[0].anchor;

    assert!(
        workbook
            .resize_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                ChartResize {
                    left: 0.0,
                    top: 0.0,
                    right: 48.0,
                    bottom: 24.0,
                },
                CalculationOptions::default(),
            )
            .unwrap()
            .applied
    );
    let resized = workbook.model().sheets[0].charts[0].anchor;
    assert_ne!(resized, before);
    assert_eq!(
        workbook.model().sheets[1].charts[0].anchor,
        resized,
        "the sheet sharing the anchor must follow it"
    );

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, resized);
    assert_eq!(reopened.model().sheets[1].charts[0].anchor, resized);

    assert!(
        workbook
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.model().sheets[0].charts[0].anchor, before);
    assert_eq!(workbook.model().sheets[1].charts[0].anchor, before);
}

/// One chart part can back two anchors on a sheet, so a part cannot name a
/// frame. Each frame hit-tests to its own id, moves alone, and reaches the
/// anchor it was read from on save.
#[test]
fn twin_anchors_on_one_chart_part_move_independently() {
    let mut workbook = Workbook::open(&twin_anchor_charted_fixture()).unwrap();
    let charts = &workbook.model().sheets[0].charts;
    assert_eq!(charts.len(), 2);
    assert_eq!(charts[0].part, charts[1].part);
    let before = [charts[0].anchor, charts[1].anchor];
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 800.0,
        height: 600.0,
    };

    let left = workbook
        .chart_at_point(&viewport, 300.0, 150.0)
        .unwrap()
        .expect("the fixture anchors a frame under this point");
    let right = workbook
        .chart_at_point(&viewport, 700.0, 100.0)
        .unwrap()
        .expect("the fixture anchors a second frame under this point");
    assert_ne!(
        left.id, right.id,
        "two frames backed by one part must not share an id"
    );

    assert!(
        workbook
            .move_chart(
                SheetId(0),
                &right.id,
                70.0,
                45.0,
                CalculationOptions::default()
            )
            .unwrap()
            .applied
    );
    let moved = [
        workbook.model().sheets[0].charts[0].anchor,
        workbook.model().sheets[0].charts[1].anchor,
    ];
    assert_eq!(
        moved[0], before[0],
        "the frame that was not dragged must stay where it was"
    );
    assert_ne!(moved[1], before[1], "the dragged frame must have moved");

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(
        reopened.model().sheets[0]
            .charts
            .iter()
            .map(|chart| chart.anchor)
            .collect::<Vec<_>>(),
        moved
    );
}

/// An anchor ordinal names a position in a drawing, not an object, so an op
/// stored against one outlives the structure it was recorded against. A move
/// replayed onto a drawing that has since gained an anchor must be refused,
/// never quietly landed on whichever frame now sits at that ordinal.
#[test]
fn a_stored_chart_move_refuses_a_drawing_whose_anchors_shifted() {
    let stored = {
        let workbook = Workbook::open(&twin_anchor_charted_fixture()).unwrap();
        let charts = &workbook.model().sheets[0].charts;
        let right = &charts[1];
        assert_eq!(right.frame_id(), "xl/drawings/drawing1.xml#1");
        Op::SetChartAnchor {
            sheet: SheetId(0),
            frame: right.frame_id(),
            part: right.part.clone(),
            from: right.anchor,
            to: nudged_anchor(right.anchor),
        }
    };

    let mut shifted = Workbook::open(&shifted_twin_anchor_charted_fixture()).unwrap();
    let before = shifted.model().sheets[0]
        .charts
        .iter()
        .map(|chart| (chart.frame_id(), chart.anchor))
        .collect::<Vec<_>>();
    assert_eq!(
        before.iter().map(|(id, _)| id.as_str()).collect::<Vec<_>>(),
        ["xl/drawings/drawing1.xml#1", "xl/drawings/drawing1.xml#2"],
        "the inserted shape must shift both chart ordinals"
    );

    let error = shifted
        .apply_ops(vec![stored.clone()], CalculationOptions::default())
        .unwrap_err();
    // typed, not prose: a host replaying a stored log must be able to drop
    // this op and carry on without reading the message.
    assert!(
        matches!(&error, Error::ChartFrameShifted { frame }
            if frame == "xl/drawings/drawing1.xml#1"),
        "{error:?}"
    );
    assert_eq!(
        shifted.model().sheets[0]
            .charts
            .iter()
            .map(|chart| (chart.frame_id(), chart.anchor))
            .collect::<Vec<_>>(),
        before,
        "a refused replay must leave every anchor alone"
    );

    // the same op against the drawing it was recorded on still lands.
    let mut unshifted = Workbook::open(&twin_anchor_charted_fixture()).unwrap();
    let untouched = unshifted.model().sheets[0].charts[0].anchor;
    assert!(
        unshifted
            .apply_ops(vec![stored], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(unshifted.model().sheets[0].charts[0].anchor, untouched);
    assert_ne!(
        unshifted.model().sheets[0].charts[1].anchor,
        before[1].1,
        "the frame the op named must have moved"
    );
}

/// Two frames stacked at one spot are identical to the geometry guard, so the
/// anchor alone cannot tell a shifted ordinal from the frame it was recorded
/// against. The chart part carried beside it can, and must.
#[test]
fn a_stored_chart_move_refuses_a_shifted_ordinal_at_an_identical_anchor() {
    let stored = {
        let workbook = Workbook::open(&stacked_charted_fixture(false)).unwrap();
        let charts = &workbook.model().sheets[0].charts;
        assert_eq!(charts[0].anchor, charts[1].anchor, "the frames must stack");
        assert_ne!(charts[0].part, charts[1].part);
        let second = &charts[1];
        assert_eq!(second.frame_id(), "xl/drawings/drawing1.xml#1");
        Op::SetChartAnchor {
            sheet: SheetId(0),
            frame: second.frame_id(),
            part: second.part.clone(),
            from: second.anchor,
            to: nudged_anchor(second.anchor),
        }
    };

    let mut shifted = Workbook::open(&stacked_charted_fixture(true)).unwrap();
    let before = shifted.model().sheets[0]
        .charts
        .iter()
        .map(|chart| (chart.frame_id(), chart.part.clone(), chart.anchor))
        .collect::<Vec<_>>();
    assert_eq!(
        before
            .iter()
            .map(|(id, part, _)| (id.as_str(), part.as_str()))
            .collect::<Vec<_>>(),
        [
            ("xl/drawings/drawing1.xml#1", "xl/charts/chart1.xml"),
            ("xl/drawings/drawing1.xml#2", "xl/charts/chart2.xml"),
        ],
        "the inserted shape must slide chart1 onto the ordinal chart2 held"
    );

    let error = shifted
        .apply_ops(vec![stored], CalculationOptions::default())
        .unwrap_err();
    assert!(
        matches!(&error, Error::ChartFrameShifted { frame }
            if frame == "xl/drawings/drawing1.xml#1"),
        "{error:?}"
    );
    assert_eq!(
        shifted.model().sheets[0]
            .charts
            .iter()
            .map(|chart| (chart.frame_id(), chart.part.clone(), chart.anchor))
            .collect::<Vec<_>>(),
        before,
        "a refused replay must leave every anchor alone"
    );
}

/// The same anchor one row down.
fn nudged_anchor(anchor: ChartAnchor) -> ChartAnchor {
    match anchor {
        ChartAnchor::TwoCell { from, to, edit_as } => ChartAnchor::TwoCell {
            from: AnchorCell {
                row: from.row + 1,
                ..from
            },
            to: AnchorCell {
                row: to.row + 1,
                ..to
            },
            edit_as,
        },
        other => other,
    }
}

/// A drawing that omitted `colOff`/`rowOff` reads as zero, so a sub-cell move
/// has no span to write into. The save must not report success while dropping
/// the offsets — the reopened anchor has to match what the move produced.
#[test]
fn a_sub_cell_move_survives_a_drawing_that_wrote_no_offsets() {
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let drawing = String::from_utf8(CHART_DRAWING.to_vec())
        .unwrap()
        .replace("<xdr:colOff>12700</xdr:colOff>", "")
        .replace("<xdr:colOff>0</xdr:colOff>", "")
        .replace("<xdr:rowOff>0</xdr:rowOff>", "");
    set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();

    workbook
        .move_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#0",
            17.0,
            9.0,
            CalculationOptions::default(),
        )
        .unwrap();
    let moved = workbook.model().sheets[0].charts[0].anchor;
    let AnchorCell {
        col_off, row_off, ..
    } = moved.from_cell().expect("a grid-anchored chart");
    assert!(col_off > 0 && row_off > 0, "{moved:?}");

    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, moved);
}

/// A chart pinned to the sheet cannot be moved, because a save cannot rewrite
/// the attributes that carry its position; an unknown frame names nothing.
#[test]
fn moving_refuses_an_absolute_anchor_and_an_unknown_frame() {
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let drawing = String::from_utf8(CHART_DRAWING.to_vec())
        .unwrap()
        .replace(
            r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#,
            r#"<xdr:absoluteAnchor><xdr:pos x="95250" y="190500"/><xdr:ext cx="1905000" cy="1143000"/>"#,
        )
        .replace("</xdr:twoCellAnchor>", "</xdr:absoluteAnchor>");
    set_test_part(&mut parts, "xl/drawings/drawing1.xml", drawing.into_bytes());
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let error = workbook
        .move_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#0",
            10.0,
            10.0,
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        matches!(&error, Error::InvalidOperation(message) if message.contains("pinned")),
        "{error:?}"
    );

    let error = workbook
        .move_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#7",
            10.0,
            10.0,
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(
        matches!(&error, Error::InvalidOperation(message)
            if message.contains("xl/drawings/drawing1.xml#7")),
        "{error:?}"
    );
}

fn first_row_chart_anchor() -> ChartAnchor {
    ChartAnchor::TwoCell {
        from: AnchorCell {
            row_off: 95_250,
            ..Default::default()
        },
        to: AnchorCell {
            col: 4,
            row: 1,
            ..Default::default()
        },
        edit_as: AnchorEditAs::OneCell,
    }
}

fn chart_repin_op(workbook: &Workbook, to: ChartAnchor) -> Op {
    let sheet = SheetId(0);
    let chart = &workbook.sheet(sheet).unwrap().charts[0];
    Op::SetChartAnchor {
        sheet,
        frame: chart.frame_id(),
        part: chart.part.clone(),
        from: chart.anchor,
        to,
    }
}

fn assert_inverted_chart_repin_refused(
    workbook: &mut Workbook,
    ops: Vec<Op>,
    committed_anchor: ChartAnchor,
) {
    let sheet = workbook.sheet(SheetId(0)).unwrap();
    assert_eq!(sheet.row_heights.get(&0), Some(&5.0));
    assert!(!sheet.row_hidden(0));
    assert_eq!(sheet.charts[0].anchor, committed_anchor);
    let version = workbook.version();
    let error = workbook
        .apply_ops(ops, CalculationOptions::default())
        .unwrap_err();
    assert!(
        matches!(&error, Error::InvalidOperation(message) if message == "anchor corners are inverted or coincident"),
        "{error:?}"
    );
    let sheet = workbook.sheet(SheetId(0)).unwrap();
    assert_eq!(sheet.row_heights.get(&0), Some(&5.0));
    assert_eq!(sheet.charts[0].anchor, committed_anchor);
    assert_eq!(workbook.version(), version);
}

#[test]
fn chart_repin_before_row_shrink_applies_in_both_modes() {
    let bytes = charted_fixture();
    let anchor = first_row_chart_anchor();
    for mut workbook in [
        Workbook::open(&bytes).unwrap(),
        Workbook::open_collaborative(&bytes, 830).unwrap(),
    ] {
        let sheet_id = SheetId(0);
        let sheet = workbook.sheet(sheet_id).unwrap();
        assert_eq!(sheet.format.default_row_height_pt, Some(15.0));
        assert_eq!(sheet.row_heights.get(&0), None);
        assert_ne!(sheet.charts[0].anchor, anchor);
        let version = workbook.version();
        let (nonce, counter) = version.as_str().rsplit_once('-').unwrap();
        let next_counter = counter.parse::<u64>().unwrap() + 1;
        let repin = chart_repin_op(&workbook, anchor);
        let result = workbook
            .apply_ops(
                vec![
                    repin,
                    Op::SetRowHeight {
                        sheet: sheet_id,
                        row: 0,
                        height: Some(5.0),
                    },
                ],
                CalculationOptions::default(),
            )
            .unwrap();
        assert!(result.applied);
        assert_eq!(
            workbook.version().as_str(),
            format!("{nonce}-{next_counter}")
        );
        let sheet = workbook.sheet(sheet_id).unwrap();
        assert_eq!(sheet.row_heights.get(&0), Some(&5.0));
        assert_eq!(sheet.charts[0].anchor, anchor);
        let geometry = GridGeometry::new(sheet, &workbook.model().styles);
        assert_eq!(
            resolve_chart_anchor(anchor, &geometry, 0, 0).unwrap_err(),
            xlsx_render::AnchorError::InvertedCorners
        );
    }
}

#[test]
fn inverted_chart_repin_before_row_growth_is_refused_in_both_modes() {
    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    let worksheet = "xl/worksheets/sheet1.xml";
    let xml = test_part_text(&parts, worksheet)
        .replace(r#"<row r="1">"#, r#"<row r="1" ht="5" customHeight="1">"#);
    set_test_part(&mut parts, worksheet, xml.into_bytes());
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let standalone = Workbook::open(&bytes).unwrap();
    let committed_anchor = standalone.sheet(SheetId(0)).unwrap().charts[0].anchor;
    for mut workbook in [
        standalone,
        Workbook::open_collaborative(&bytes, 830).unwrap(),
    ] {
        let repin = chart_repin_op(&workbook, first_row_chart_anchor());
        assert_inverted_chart_repin_refused(
            &mut workbook,
            vec![
                repin,
                Op::SetRowHeight {
                    sheet: SheetId(0),
                    row: 0,
                    height: Some(15.0),
                },
            ],
            committed_anchor,
        );
    }
}

#[test]
fn redundant_inverted_chart_repin_is_refused_in_both_modes() {
    let bytes = charted_fixture();
    let anchor = first_row_chart_anchor();
    let options = CalculationOptions::default();
    for mut workbook in [
        Workbook::open(&bytes).unwrap(),
        Workbook::open_collaborative(&bytes, 830).unwrap(),
    ] {
        let repin = chart_repin_op(&workbook, anchor);
        assert!(workbook.apply_ops(vec![repin], options).unwrap().applied);
        assert!(
            workbook
                .apply_ops(
                    vec![Op::SetRowHeight {
                        sheet: SheetId(0),
                        row: 0,
                        height: Some(5.0),
                    }],
                    options,
                )
                .unwrap()
                .applied
        );
        let redundant = chart_repin_op(&workbook, anchor);
        assert_inverted_chart_repin_refused(&mut workbook, vec![redundant], anchor);
    }
}

/// `SetChartAnchor` accepts exactly what a save can write back, and each
/// refusal says which part of the anchor the writer could not carry.
#[test]
fn set_chart_anchor_refuses_what_a_save_cannot_write() {
    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    let repin = |workbook: &mut Workbook, to| {
        let recorded = &workbook.model().sheets[0].charts[0];
        let (part, from) = (recorded.part.clone(), recorded.anchor);
        workbook.apply_ops(
            vec![Op::SetChartAnchor {
                sheet: SheetId(0),
                frame: "xl/drawings/drawing1.xml#0".to_owned(),
                part,
                from,
                to,
            }],
            CalculationOptions::default(),
        )
    };
    for (anchor, reason) in [
        (
            ChartAnchor::TwoCell {
                from: AnchorCell::default(),
                to: AnchorCell {
                    col: 4,
                    row: 8,
                    ..AnchorCell::default()
                },
                edit_as: AnchorEditAs::TwoCell,
            },
            "follows a grid edit",
        ),
        (
            ChartAnchor::OneCell {
                from: AnchorCell::default(),
                extent: AnchorExtent {
                    cx: 100_000,
                    cy: 100_000,
                },
            },
            "anchor kind",
        ),
    ] {
        let error = repin(&mut workbook, anchor).unwrap_err();
        assert!(
            matches!(&error, Error::InvalidOperation(message) if message.contains(reason)),
            "{error:?}"
        );
    }

    // both corners of a two-cell anchor are written whole, so a resize is
    // expressible and must round-trip rather than be half-saved.
    let ChartAnchor::TwoCell { from, to, edit_as } = workbook.model().sheets[0].charts[0].anchor
    else {
        panic!("two-cell anchor");
    };
    let resized = ChartAnchor::TwoCell {
        from,
        to: AnchorCell {
            col: to.col + 3,
            row: to.row + 5,
            ..to
        },
        edit_as,
    };
    assert!(repin(&mut workbook, resized).unwrap().applied);
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, resized);
}

/// A resize reaches a live peer as the anchor its author wrote: both sides end
/// on one anchor whose untouched `from` marker still sits on the hidden column.
#[test]
fn collaborative_sessions_resize_a_chart_and_converge() {
    let bytes = {
        let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
        let sheet = test_part_text(&parts, "xl/worksheets/sheet1.xml").replace(
            "<sheetData>",
            r#"<cols><col min="3" max="3" width="9" customWidth="1" hidden="1"/></cols><sheetData>"#,
        );
        set_test_part(&mut parts, "xl/worksheets/sheet1.xml", sheet.into_bytes());
        ooxml_opc::rezip_parts(&parts).unwrap()
    };
    let mut left = Workbook::open_collaborative(&bytes, 305).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 306).unwrap();
    let before = left.model().sheets[0].charts[0].anchor;
    let ChartAnchor::TwoCell { from, .. } = before else {
        panic!("two-cell anchor");
    };

    assert!(
        left.resize_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#0",
            ChartResize {
                right: 40.0,
                bottom: 20.0,
                ..ChartResize::default()
            },
            CalculationOptions::default(),
        )
        .unwrap()
        .applied
    );
    let resized = left.model().sheets[0].charts[0].anchor;
    assert_ne!(resized, before);

    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    assert!(
        right
            .apply_update_v1(&update, CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(right.model().sheets[0].charts[0].anchor, resized);
    assert_eq!(right.model(), left.model());
    assert!(
        matches!(resized, ChartAnchor::TwoCell { from: kept, .. } if kept == from),
        "{resized:?} must keep the from marker {from:?}"
    );

    let reopened = Workbook::open(&right.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, resized);
}

/// A chart anchor is replicated content, not workbook structure: the freeze
/// pins which drawing anchors which part, and where that anchor sits travels
/// through the document like any other edit.
#[test]
fn collaborative_sessions_move_a_chart_and_converge() {
    let bytes = charted_fixture();
    let mut left = Workbook::open_collaborative(&bytes, 303).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 304).unwrap();
    let before = left.model().sheets[0].charts[0].anchor;

    assert!(
        left.move_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#0",
            12.0,
            8.0,
            CalculationOptions::default(),
        )
        .unwrap()
        .applied
    );
    let moved = left.model().sheets[0].charts[0].anchor;
    assert_ne!(moved, before);

    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    assert!(
        right
            .apply_update_v1(&update, CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(right.model().sheets[0].charts[0].anchor, moved);
    assert_eq!(right.model(), left.model());

    // the move survives a save, and a later peer edit still merges.
    let reopened = Workbook::open(&left.save().unwrap()).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, moved);
    right
        .edit_cell(
            SheetId(0),
            cell("D1"),
            "after",
            CalculationOptions::default(),
        )
        .unwrap();
    let update = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_eq!(left.model().sheets[0].charts[0].anchor, moved);
    assert_eq!(left.cell(SheetId(0), cell("D1")).unwrap().input, "after");

    // the mover can take the drag back, and the peer follows it home.
    assert!(left.can_undo());
    assert!(left.undo(CalculationOptions::default()).unwrap().applied);
    assert_eq!(left.model().sheets[0].charts[0].anchor, before);
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_eq!(right.model().sheets[0].charts[0].anchor, before);
}

/// Letting an anchor travel does not unfreeze the rest of a chart: an op that
/// remaps what a chart reads is still structural, refused locally and refused
/// again when a standalone peer offers it. This rides on the structure
/// generation every structural op bumps; the identity fields themselves are
/// pinned by `a_peer_cannot_disguise_a_chart_remap_as_a_move`, which leaves
/// that counter alone.
#[test]
fn collaborative_sessions_still_refuse_a_chart_remap() {
    let bytes = charted_fixture();
    let mut workbook = Workbook::open_collaborative(&bytes, 305).unwrap();
    let before = workbook.model().clone();
    let insert_rows = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };

    let error = workbook
        .apply_ops(vec![insert_rows.clone()], CalculationOptions::default())
        .unwrap_err();
    assert!(
        matches!(&error, Error::CollaborativeStructureOperation),
        "{error:?}"
    );
    assert_eq!(workbook.model(), &before);

    let mut standalone = Workbook::open(&bytes).unwrap();
    standalone
        .apply_ops(vec![insert_rows], CalculationOptions::default())
        .unwrap();
    assert_ne!(
        standalone.model().sheets[0].charts[0].refs,
        before.sheets[0].charts[0].refs
    );
    let update = standalone
        .encode_diff_v1(&workbook.encode_state_vector_v1())
        .unwrap();
    assert!(
        matches!(
            workbook.apply_update_v1(&update, CalculationOptions::default()),
            Err(Error::CollaborativeStructureChanged)
        ),
        "a chart remap must not slip past the freeze"
    );
    assert_eq!(workbook.model(), &before);
}

/// Two replicas dragging the same chart at once must land on one anchor, and
/// on the same one whichever order the updates arrive in.
#[test]
fn concurrent_chart_moves_converge_in_either_delivery_order() {
    let bytes = charted_fixture();
    let settle = |first_wins: bool| {
        let mut left = Workbook::open_collaborative(&bytes, 401).unwrap();
        let mut right = Workbook::open_collaborative(&bytes, 402).unwrap();
        left.move_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#0",
            16.0,
            0.0,
            CalculationOptions::default(),
        )
        .unwrap();
        right
            .move_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                0.0,
                24.0,
                CalculationOptions::default(),
            )
            .unwrap();
        let to_right = left
            .encode_diff_v1(&right.encode_state_vector_v1())
            .unwrap();
        let to_left = right
            .encode_diff_v1(&left.encode_state_vector_v1())
            .unwrap();
        if first_wins {
            right
                .apply_update_v1(&to_right, CalculationOptions::default())
                .unwrap();
            left.apply_update_v1(&to_left, CalculationOptions::default())
                .unwrap();
        } else {
            left.apply_update_v1(&to_left, CalculationOptions::default())
                .unwrap();
            right
                .apply_update_v1(&to_right, CalculationOptions::default())
                .unwrap();
        }
        let anchor = left.model().sheets[0].charts[0].anchor;
        assert_eq!(
            right.model().sheets[0].charts[0].anchor,
            anchor,
            "concurrent moves must converge"
        );
        anchor
    };
    assert_eq!(
        settle(true),
        settle(false),
        "the winning anchor must not depend on delivery order"
    );
}

/// One drawing anchor held by two sheets is one element in one part, so a drag
/// repins every sheet holding it. Repinning only the dragged sheet would leave
/// the two disagreeing and the save would refuse the drawing outright.
#[test]
fn a_drag_repins_every_sheet_sharing_the_drawing() {
    let bytes = shared_drawing_fixture();
    let mut workbook = Workbook::open_collaborative(&bytes, 403).unwrap();
    assert_eq!(
        workbook.model().sheets[1].charts[0].drawing,
        workbook.model().sheets[0].charts[0].drawing,
        "the fixture must share one drawing"
    );
    let before = workbook.model().sheets[0].charts[0].anchor;

    assert!(
        workbook
            .move_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                18.0,
                9.0,
                CalculationOptions::default(),
            )
            .unwrap()
            .applied
    );
    let moved = workbook.model().sheets[0].charts[0].anchor;
    assert_ne!(moved, before);
    assert_eq!(
        workbook.model().sheets[1].charts[0].anchor,
        moved,
        "the sheet sharing the anchor must follow it"
    );

    let saved = workbook
        .save()
        .expect("a shared drawing both sheets agree on must save");
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.model().sheets[0].charts[0].anchor, moved);
    assert_eq!(reopened.model().sheets[1].charts[0].anchor, moved);

    // one undo takes both sheets back together.
    assert!(
        workbook
            .undo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.model().sheets[0].charts[0].anchor, before);
    assert_eq!(workbook.model().sheets[1].charts[0].anchor, before);
}

/// [`shared_drawing_fixture`] with only the Mirror sheet protected.
fn protected_mirror_fixture() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&shared_drawing_fixture()).unwrap();
    let mirror = test_part_text(&parts, "xl/worksheets/sheet2.xml").replace(
        "<sheetData/>",
        r#"<sheetData/><sheetProtection sheet="1"/>"#,
    );
    set_test_part(&mut parts, "xl/worksheets/sheet2.xml", mirror.into_bytes());
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn shared_frame_edit(
    workbook: &mut Workbook,
    resize: bool,
    protection: betteroffice_xlsx::ProtectedSheets,
) -> betteroffice_xlsx::Result<betteroffice_xlsx::MutationResult> {
    if resize {
        workbook.resize_chart_with_protection(
            SheetId(0),
            MOVED_FRAME,
            ChartResize {
                left: 0.0,
                top: 0.0,
                right: 48.0,
                bottom: 24.0,
            },
            CalculationOptions::default(),
            protection,
        )
    } else {
        workbook.move_chart_with_protection(
            SheetId(0),
            MOVED_FRAME,
            18.0,
            9.0,
            CalculationOptions::default(),
            protection,
        )
    }
}

/// A frame shared with a protected sheet cannot be moved or resized through
/// an unprotected sheet holding it, since that would repin the protected one.
#[test]
fn a_shared_frame_is_not_moved_or_resized_when_another_owner_is_protected() {
    use betteroffice_xlsx::ProtectedSheets;
    for resize in [false, true] {
        let mut workbook = Workbook::open(&protected_mirror_fixture()).unwrap();
        let version = workbook.version();
        let before = workbook.model().sheets[0].charts[0].anchor;
        assert_eq!(workbook.model().sheets[1].charts[0].anchor, before);

        let message = match shared_frame_edit(&mut workbook, resize, ProtectedSheets::Refuse) {
            Err(Error::LockedTarget(message)) => message,
            other => panic!("expected a protection refusal, got {other:?}"),
        };
        assert_eq!(message, r#"sheet "Mirror" is protected"#);
        assert_eq!(workbook.version(), version);
        assert!(!workbook.can_undo());
        assert_eq!(workbook.model().sheets[0].charts[0].anchor, before);
        assert_eq!(workbook.model().sheets[1].charts[0].anchor, before);

        assert!(
            shared_frame_edit(&mut workbook, resize, ProtectedSheets::Allow)
                .unwrap()
                .applied
        );
        let edited = workbook.model().sheets[0].charts[0].anchor;
        assert_ne!(edited, before);
        assert_eq!(workbook.model().sheets[1].charts[0].anchor, edited);
        let parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
        assert!(test_part_text(&parts, "xl/worksheets/sheet2.xml").contains("<sheetProtection"));
    }
}

const MOVED_FRAME: &str = "xl/drawings/drawing1.xml#0";

#[derive(Clone, Copy, Debug)]
enum ChartDelivery {
    InOrder,
    Reversed,
    Merged,
}

const CHART_DELIVERIES: [ChartDelivery; 3] = [
    ChartDelivery::InOrder,
    ChartDelivery::Reversed,
    ChartDelivery::Merged,
];

fn deliver_updates(to: &mut Workbook, updates: &[Vec<u8>], delivery: ChartDelivery) {
    let options = CalculationOptions::default();
    match delivery {
        ChartDelivery::InOrder => {
            for update in updates {
                to.apply_update_v1(update, options).unwrap();
            }
        }
        ChartDelivery::Reversed => {
            for update in updates.iter().rev() {
                to.apply_update_v1(update, options).unwrap();
            }
        }
        ChartDelivery::Merged => {
            let merged = yrs::merge_updates_v1(updates).unwrap();
            to.apply_update_v1(&merged, options).unwrap();
        }
    }
}

/// The update `edit` publishes.
fn published(workbook: &mut Workbook, edit: impl FnOnce(&mut Workbook)) -> Vec<u8> {
    let before = workbook.encode_state_vector_v1();
    edit(workbook);
    workbook.encode_diff_v1(&before).unwrap()
}

fn sync_chart_peers(left: &mut Workbook, right: &mut Workbook) {
    let options = CalculationOptions::default();
    let to_right = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let to_left = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&to_left, options).unwrap();
    right.apply_update_v1(&to_right, options).unwrap();
}

fn merge_range(workbook: &mut Workbook, range: &str) {
    let result = workbook.apply_ops(
        vec![Op::MergeCells {
            sheet: SheetId(0),
            range: CellRange::parse_a1(range).unwrap(),
        }],
        CalculationOptions::default(),
    );
    assert!(result.unwrap().applied);
}

fn link_range(workbook: &mut Workbook, range: &str) {
    let link = internal_link(range, "Data!A1");
    let result = workbook.set_hyperlink(SheetId(0), link, CalculationOptions::default());
    assert!(result.unwrap().applied);
}

fn move_frame(workbook: &mut Workbook, frame: &str, dx: f32, dy: f32) {
    let result = workbook.move_chart(SheetId(0), frame, dx, dy, CalculationOptions::default());
    assert!(result.unwrap().applied);
}

fn undo_step(workbook: &mut Workbook) {
    let result = workbook.undo(CalculationOptions::default());
    assert!(result.unwrap().applied);
}

fn redo_step(workbook: &mut Workbook) {
    let result = workbook.redo(CalculationOptions::default());
    assert!(result.unwrap().applied);
}

fn anchor_of(workbook: &Workbook) -> ChartAnchor {
    workbook.model().sheets[0].charts[0].anchor
}

fn merged_ranges(workbook: &Workbook) -> Vec<String> {
    let mut ranges = workbook.model().sheets[0]
        .merges
        .iter()
        .map(CellRange::to_a1)
        .collect::<Vec<_>>();
    ranges.sort();
    ranges
}

fn linked_ranges(workbook: &Workbook) -> Vec<String> {
    let mut ranges = workbook.model().sheets[0]
        .hyperlinks
        .iter()
        .map(|link| link.range.to_a1())
        .collect::<Vec<_>>();
    ranges.sort();
    ranges
}

/// Every key the first sheet holds in the shared document, read from the
/// document itself rather than from the model projected out of it.
fn stored_sheet(workbook: &Workbook) -> std::collections::HashMap<String, yrs::Any> {
    use yrs::types::ToJson;
    use yrs::{Any, Doc, Map, MapRef, ReadTxn, Transact, Update};

    let doc = Doc::new();
    let state = Update::decode_v1(&workbook.encode_state_as_update_v1()).unwrap();
    doc.transact_mut().apply_update(state).unwrap();
    let txn = doc.transact_mut();
    let sheets = txn.get_map("xlsx:sheets").unwrap();
    let sheet = sheets
        .get(&txn, "sheet:0")
        .and_then(|value| value.cast::<MapRef>().ok())
        .unwrap();
    match sheet.to_json(&txn) {
        Any::Map(keys) => keys.as_ref().clone(),
        other => panic!("sheet is not a map: {other:?}"),
    }
}

/// A receiver forgets shared-string provenance and an author that has received
/// nothing keeps it, so the two write a source string differently after any
/// edit. Once `left` has received and `right` receives in turn, a comparison of
/// their saves sees the workbook alone.
fn share_an_edit_from(right: &mut Workbook, left: &mut Workbook) {
    let result = right.edit_cell(
        SheetId(0),
        cell("A9"),
        "peer",
        CalculationOptions::default(),
    );
    assert!(result.unwrap().applied);
    sync_chart_peers(left, right);
}

fn assert_chart_peers_match(left: &Workbook, right: &Workbook, context: &str) {
    assert_eq!(left.model(), right.model(), "{context}");
    assert_eq!(
        left.encode_state_vector_v1(),
        right.encode_state_vector_v1(),
        "{context}"
    );
    let saved = left.save().unwrap();
    assert_eq!(saved, right.save().unwrap(), "{context}");
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        reopened.model().sheets[0].charts[0].anchor,
        anchor_of(left),
        "{context}"
    );
    assert_eq!(
        reopened.model(),
        Workbook::open(&right.save().unwrap()).unwrap().model(),
        "{context}"
    );
}

/// A merge or a link lives in an edit key beside a pinned baseline, so moving a
/// chart has to leave both alone: folding the edit into the baseline is a
/// structure change the freeze refuses, under a message about a remote update.
#[test]
fn collaborative_chart_move_applies_after_layout_edits() {
    let bytes = charted_fixture();
    for (merge, link) in [(true, false), (false, true), (true, true)] {
        for (author, mover) in [(0, 0), (0, 1), (1, 0), (1, 1)] {
            for delivery in CHART_DELIVERIES {
                let context = format!("merge={merge} link={link} {author}->{mover} {delivery:?}");
                let mut peers = [
                    Workbook::open_collaborative(&bytes, 611).unwrap(),
                    Workbook::open_collaborative(&bytes, 612).unwrap(),
                ];
                let before = anchor_of(&peers[0]);
                let seeded = stored_sheet(&peers[0]);
                let mut links = linked_ranges(&peers[0]);
                if link {
                    links.push("H22".to_owned());
                }
                let layout = published(&mut peers[author], |workbook| {
                    if merge {
                        merge_range(workbook, "E22:F23");
                    }
                    if link {
                        link_range(workbook, "H22");
                    }
                });
                let receiver = 1 - mover;
                let mut unseen = Vec::new();
                if author == mover {
                    unseen.push(layout);
                } else {
                    deliver_updates(&mut peers[mover], &[layout], ChartDelivery::InOrder);
                }

                let unmoved = stored_sheet(&peers[mover]);
                unseen.push(published(&mut peers[mover], |workbook| {
                    move_frame(workbook, MOVED_FRAME, 12.0, 8.0);
                }));
                let moved = anchor_of(&peers[mover]);
                assert_ne!(moved, before, "{context}");
                let mut written = stored_sheet(&peers[mover]);
                assert_ne!(written.remove("charts"), unmoved.get("charts").cloned());
                let mut expected = unmoved.clone();
                expected.remove("charts");
                assert_eq!(written, expected, "only the chart state moves: {context}");

                let concurrent = published(&mut peers[receiver], |workbook| {
                    merge_range(workbook, "J22:K23");
                });
                if matches!(delivery, ChartDelivery::Reversed) {
                    deliver_updates(&mut peers[mover], &[concurrent], delivery);
                    deliver_updates(&mut peers[receiver], &unseen, delivery);
                } else {
                    deliver_updates(&mut peers[receiver], &unseen, delivery);
                    deliver_updates(&mut peers[mover], &[concurrent], delivery);
                }

                let mut merges = vec!["J22:K23".to_owned()];
                if merge {
                    merges.insert(0, "E22:F23".to_owned());
                }
                for peer in &peers {
                    assert_eq!(anchor_of(peer), moved, "{context}");
                    assert_eq!(merged_ranges(peer), merges, "{context}");
                    assert_eq!(linked_ranges(peer), links, "{context}");
                    let stored = stored_sheet(peer);
                    assert_eq!(stored["merges"], seeded["merges"], "{context}");
                    assert_eq!(stored["hyperlinks"], seeded["hyperlinks"], "{context}");
                    assert!(stored.contains_key("merge:J22:K23"), "{context}");
                    assert_eq!(stored.contains_key("merge:E22:F23"), merge, "{context}");
                    assert_eq!(stored.contains_key("hyperlink:H22"), link, "{context}");
                }
                assert_chart_peers_match(&peers[0], &peers[1], &context);

                let undone = published(&mut peers[mover], undo_step);
                deliver_updates(&mut peers[receiver], &[undone], delivery);
                for peer in &peers {
                    assert_eq!(anchor_of(peer), before, "{context}");
                    assert_eq!(merged_ranges(peer), merges, "{context}");
                    assert_eq!(linked_ranges(peer), links, "{context}");
                }
                assert_chart_peers_match(&peers[0], &peers[1], &context);

                let redone = published(&mut peers[mover], redo_step);
                deliver_updates(&mut peers[receiver], &[redone], delivery);
                for peer in &peers {
                    assert_eq!(anchor_of(peer), moved, "{context}");
                    assert_eq!(merged_ranges(peer), merges, "{context}");
                }
                assert_chart_peers_match(&peers[0], &peers[1], &context);
            }
        }
    }
}

/// The move is one step on the stack, so undo walks through it into the layout
/// edits under it, and redo back up, with the peer following every step.
#[test]
fn collaborative_chart_move_undo_walks_through_the_layout_edits() {
    let bytes = charted_fixture();
    let mut left = Workbook::open_collaborative(&bytes, 621).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 622).unwrap();
    share_an_edit_from(&mut right, &mut left);
    let before = anchor_of(&left);
    merge_range(&mut left, "E22:F23");
    link_range(&mut left, "H22");
    move_frame(&mut left, MOVED_FRAME, 12.0, 8.0);
    let moved = anchor_of(&left);
    sync_chart_peers(&mut left, &mut right);
    assert_chart_peers_match(&left, &right, "moved");

    let merged = vec!["E22:F23".to_owned()];
    let linked = vec!["B2".to_owned(), "H22".to_owned()];
    let source_links = vec!["B2".to_owned()];
    let steps = [
        (before, merged.clone(), linked.clone()),
        (before, merged.clone(), source_links.clone()),
        (before, vec![], source_links.clone()),
    ];
    for (anchor, merges, links) in &steps {
        undo_step(&mut left);
        sync_chart_peers(&mut left, &mut right);
        assert_eq!(anchor_of(&right), *anchor);
        assert_eq!(merged_ranges(&right), *merges);
        assert_eq!(linked_ranges(&right), *links);
        assert_chart_peers_match(&left, &right, "undo");
    }
    assert!(!left.can_undo());

    let steps = [
        (before, merged.clone(), source_links.clone()),
        (before, merged.clone(), linked.clone()),
        (moved, merged.clone(), linked.clone()),
    ];
    for (anchor, merges, links) in &steps {
        redo_step(&mut left);
        sync_chart_peers(&mut left, &mut right);
        assert_eq!(anchor_of(&right), *anchor);
        assert_eq!(merged_ranges(&right), *merges);
        assert_eq!(linked_ranges(&right), *links);
        assert_chart_peers_match(&left, &right, "redo");
    }
}

/// A peer's move and its undo do not reach into another peer's layout edits,
/// which stay that peer's to take back.
#[test]
fn collaborative_chart_move_leaves_a_remote_merge_undoable() {
    let bytes = charted_fixture();
    let mut left = Workbook::open_collaborative(&bytes, 631).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 632).unwrap();
    merge_range(&mut left, "E22:F23");
    link_range(&mut left, "H22");
    sync_chart_peers(&mut left, &mut right);
    move_frame(&mut right, MOVED_FRAME, 12.0, 8.0);
    let moved = anchor_of(&right);
    sync_chart_peers(&mut left, &mut right);

    undo_step(&mut left);
    undo_step(&mut left);
    sync_chart_peers(&mut left, &mut right);
    assert_eq!(anchor_of(&left), moved);
    assert!(merged_ranges(&right).is_empty());
    assert_eq!(linked_ranges(&right), ["B2"]);
    assert_chart_peers_match(&left, &right, "layout undone");

    undo_step(&mut right);
    redo_step(&mut left);
    sync_chart_peers(&mut left, &mut right);
    assert_ne!(anchor_of(&left), moved);
    assert_eq!(merged_ranges(&left), ["E22:F23"]);
    assert_chart_peers_match(&left, &right, "move undone");
}

struct ChartRace {
    source: ChartAnchor,
    winner: Workbook,
    loser: Workbook,
    won: ChartAnchor,
    lost: ChartAnchor,
}

impl ChartRace {
    /// Two peers drag one chart at once, after a merge on one and a link on the
    /// other, and meet again.
    fn new(bytes: &[u8], ids: (u64, u64), delivery: ChartDelivery) -> Self {
        let mut left = Workbook::open_collaborative(bytes, ids.0).unwrap();
        let mut right = Workbook::open_collaborative(bytes, ids.1).unwrap();
        let source = anchor_of(&left);
        merge_range(&mut left, "E22:F23");
        link_range(&mut right, "H22");
        sync_chart_peers(&mut left, &mut right);

        let to_right = published(&mut left, |workbook| {
            move_frame(workbook, MOVED_FRAME, 16.0, 0.0);
        });
        let to_left = published(&mut right, |workbook| {
            move_frame(workbook, MOVED_FRAME, 0.0, 24.0);
        });
        let (left_anchor, right_anchor) = (anchor_of(&left), anchor_of(&right));
        assert_ne!(left_anchor, right_anchor);
        match delivery {
            ChartDelivery::InOrder => {
                deliver_updates(&mut right, &[to_right], delivery);
                deliver_updates(&mut left, &[to_left], delivery);
            }
            ChartDelivery::Reversed => {
                deliver_updates(&mut left, &[to_left], delivery);
                deliver_updates(&mut right, &[to_right], delivery);
            }
            ChartDelivery::Merged => {
                let both = [to_right, to_left];
                deliver_updates(&mut left, &both, delivery);
                deliver_updates(&mut right, &both, delivery);
            }
        }
        let merged = anchor_of(&left);
        let race = if merged == left_anchor {
            Self {
                source,
                winner: left,
                loser: right,
                won: left_anchor,
                lost: right_anchor,
            }
        } else {
            Self {
                source,
                winner: right,
                loser: left,
                won: right_anchor,
                lost: left_anchor,
            }
        };
        assert_eq!(merged, race.won);
        race.assert_converged(race.won);
        race
    }

    fn sync(&mut self) {
        sync_chart_peers(&mut self.winner, &mut self.loser);
    }

    fn assert_converged(&self, anchor: ChartAnchor) {
        assert_eq!(anchor_of(&self.winner), anchor);
        assert_chart_peers_match(&self.winner, &self.loser, "chart race");
    }

    fn assert_layout_kept(&self) {
        for peer in [&self.winner, &self.loser] {
            assert_eq!(merged_ranges(peer), ["E22:F23"]);
            assert_eq!(linked_ranges(peer), ["B2", "H22"]);
        }
    }
}

fn chart_races() -> impl Iterator<Item = ChartRace> {
    let bytes = charted_fixture();
    [(641, 642), (642, 641)].into_iter().flat_map(move |ids| {
        let bytes = bytes.clone();
        CHART_DELIVERIES
            .into_iter()
            .map(move |delivery| ChartRace::new(&bytes, ids, delivery))
    })
}

/// Undoing the assignment that won a race deletes the `charts` key, since yrs
/// will not restore the older value past the losing write. The key is optional,
/// so every peer reads the source anchor instead of refusing the workbook.
#[test]
fn collaborative_chart_move_winner_undo_shows_the_source_anchor() {
    for mut race in chart_races() {
        assert!(stored_sheet(&race.winner).contains_key("charts"));
        undo_step(&mut race.winner);
        assert!(!stored_sheet(&race.winner).contains_key("charts"));
        assert_ne!(anchor_of(&race.winner), race.lost);
        race.sync();
        race.assert_converged(race.source);
        race.assert_layout_kept();

        redo_step(&mut race.winner);
        race.sync();
        race.assert_converged(race.won);
        race.assert_layout_kept();
    }
}

/// A move after the key emptied starts from what the key reads as, the source
/// state, on either peer, and stays undoable.
#[test]
fn collaborative_chart_move_after_the_winner_undo_starts_from_the_source() {
    for winner_moves in [false, true] {
        for mut race in chart_races() {
            undo_step(&mut race.winner);
            race.sync();

            let mover = if winner_moves {
                &mut race.winner
            } else {
                &mut race.loser
            };
            move_frame(mover, MOVED_FRAME, 12.0, 8.0);
            let moved = anchor_of(mover);
            assert_ne!(moved, race.source);
            assert!(stored_sheet(mover).contains_key("charts"));
            race.sync();
            race.assert_converged(moved);

            let mover = if winner_moves {
                &mut race.winner
            } else {
                &mut race.loser
            };
            undo_step(mover);
            race.sync();
            race.assert_converged(race.source);
            race.assert_layout_kept();
        }
    }
}

/// The loser's write is gone, so its move has nothing left to take back and its
/// undo moves on to that peer's previous step. The winner's anchor stands.
#[test]
fn collaborative_chart_move_loser_undo_leaves_the_winner_standing() {
    for mut race in chart_races() {
        let layout = (merged_ranges(&race.loser), linked_ranges(&race.loser));
        undo_step(&mut race.loser);
        race.sync();
        race.assert_converged(race.won);
        assert_ne!(
            (merged_ranges(&race.loser), linked_ranges(&race.loser)),
            layout
        );
    }
}

/// The fallback is the source file's anchor, not one agreed earlier in the
/// session: a key emptied by the winner's undo has no older value to read.
#[test]
fn collaborative_chart_move_winner_undo_skips_an_agreed_anchor() {
    let bytes = charted_fixture();
    for ids in [(651, 652), (652, 651)] {
        let mut left = Workbook::open_collaborative(&bytes, ids.0).unwrap();
        let mut right = Workbook::open_collaborative(&bytes, ids.1).unwrap();
        let source = anchor_of(&left);
        move_frame(&mut left, MOVED_FRAME, 12.0, 8.0);
        sync_chart_peers(&mut left, &mut right);
        move_frame(&mut left, MOVED_FRAME, 16.0, 0.0);
        let left_anchor = anchor_of(&left);
        move_frame(&mut right, MOVED_FRAME, 0.0, 24.0);
        sync_chart_peers(&mut left, &mut right);
        let (winner, loser) = if anchor_of(&left) == left_anchor {
            (&mut left, &mut right)
        } else {
            (&mut right, &mut left)
        };
        undo_step(winner);
        sync_chart_peers(winner, loser);
        assert_eq!(anchor_of(winner), source);
        assert_chart_peers_match(winner, loser, "agreed anchor");
    }
}

/// A drag repins each sheet holding the frame, and after a merge that is still
/// one step of chart state on both sheets.
#[test]
fn collaborative_chart_move_repins_a_shared_drawing_after_a_merge() {
    let bytes = shared_drawing_fixture();
    let mut left = Workbook::open_collaborative(&bytes, 661).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 662).unwrap();
    share_an_edit_from(&mut right, &mut left);
    let before = anchor_of(&left);
    merge_range(&mut left, "E22:F23");
    move_frame(&mut left, MOVED_FRAME, 18.0, 9.0);
    let moved = anchor_of(&left);
    sync_chart_peers(&mut left, &mut right);
    assert_eq!(right.model().sheets[1].charts[0].anchor, moved);
    assert_chart_peers_match(&left, &right, "shared drawing");

    undo_step(&mut left);
    sync_chart_peers(&mut left, &mut right);
    assert_eq!(right.model().sheets[0].charts[0].anchor, before);
    assert_eq!(right.model().sheets[1].charts[0].anchor, before);
    assert_eq!(merged_ranges(&right), ["E22:F23"]);
    assert_chart_peers_match(&left, &right, "shared drawing undone");
}

/// Moving one frame keeps a sheet's other frames as stored, including a peer's
/// earlier move of them, after a merge and with the peers taking turns.
#[test]
fn collaborative_chart_move_keeps_the_other_frames_on_the_sheet() {
    let second = "xl/drawings/drawing1.xml#1";
    let bytes = two_anchor_fixture();
    let mut left = Workbook::open_collaborative(&bytes, 671).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 672).unwrap();
    merge_range(&mut left, "E22:F23");
    move_frame(&mut left, MOVED_FRAME, 12.0, 8.0);
    sync_chart_peers(&mut left, &mut right);
    move_frame(&mut right, second, 16.0, 0.0);
    sync_chart_peers(&mut left, &mut right);
    let charts = left.model().sheets[0].charts.clone();
    assert_chart_peers_match(&left, &right, "turns");

    undo_step(&mut right);
    sync_chart_peers(&mut left, &mut right);
    assert_eq!(left.model().sheets[0].charts[0].anchor, charts[0].anchor);
    assert_ne!(left.model().sheets[0].charts[1].anchor, charts[1].anchor);
    assert_chart_peers_match(&left, &right, "second frame undone");
}

/// A sheet's chart state is one key, so two frames moved at once still settle
/// on one peer's write, the same one everywhere.
#[test]
fn collaborative_chart_move_of_two_frames_at_once_converges() {
    let bytes = two_anchor_fixture();
    for delivery in CHART_DELIVERIES {
        let mut left = Workbook::open_collaborative(&bytes, 681).unwrap();
        let mut right = Workbook::open_collaborative(&bytes, 682).unwrap();
        let to_right = published(&mut left, |workbook| {
            move_frame(workbook, MOVED_FRAME, 12.0, 8.0);
        });
        let to_left = published(&mut right, |workbook| {
            move_frame(workbook, "xl/drawings/drawing1.xml#1", 16.0, 0.0);
        });
        let both = [to_right, to_left];
        deliver_updates(&mut left, &both, delivery);
        deliver_updates(&mut right, &both, delivery);
        assert_chart_peers_match(&left, &right, "two frames");
    }
}

/// The chart references `charted_fixture` parses, so a handcrafted peer update
/// can leave the chart's identity alone and change only its anchor.
const CHARTED_FIXTURE_REFS: &str = r#"[{"kind":"seriesName","formula":"Data!$B$1"},{"kind":"categories","formula":"Data!$A$2:$A$4"},{"kind":"values","formula":"Data!$B$2:$B$4"},{"kind":"dataLabels","formula":"Data!$C$2:$C$4"}]"#;

/// A whole document, as a persisted snapshot would be, forked from `target`
/// and carrying a handcrafted chart state on one sheet.
fn peer_snapshot_with_charts(
    target: &Workbook,
    client_id: u64,
    sheet_key: &str,
    charts: &str,
) -> Vec<u8> {
    use yrs::updates::decoder::Decode;
    use yrs::{Doc, Map, MapRef, ReadTxn, StateVector, Transact, Update};

    let peer = Doc::with_client_id(client_id);
    let update = Update::decode_v1(&target.encode_state_as_update_v1()).unwrap();
    peer.transact_mut().apply_update(update).unwrap();
    {
        let mut txn = peer.transact_mut();
        let sheets = txn.get_map("xlsx:sheets").unwrap();
        let sheet = sheets
            .get(&txn, sheet_key)
            .and_then(|value| value.cast::<MapRef>().ok())
            .unwrap();
        sheet.try_update(&mut txn, "charts", charts);
    }
    peer.transact()
        .encode_state_as_update_v1(&StateVector::default())
}

/// A drawing whose anchor runs backwards — `to` before `from`. Real files
/// carry such things and open fine, but nothing can resolve them, so they are
/// grandfathered rather than accepted as a new repin.
fn unresolvable_anchor_fixture() -> Vec<u8> {
    const INVERTED_DRAWING: &[u8] = br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;

    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    set_test_part(
        &mut parts,
        "xl/drawings/drawing1.xml",
        INVERTED_DRAWING.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// A drawing whose two anchors both point at one chart part, so a sheet holds
/// that part twice and naming it alone cannot say which anchor is meant.
fn two_anchor_fixture() -> Vec<u8> {
    const TWO_ANCHOR_DRAWING: &[u8] = br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>16</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;

    let mut parts = ooxml_opc::unzip_parts(&charted_fixture()).unwrap();
    set_test_part(
        &mut parts,
        "xl/drawings/drawing1.xml",
        TWO_ANCHOR_DRAWING.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// A peer's update assigning one sheet's chart state, built by forking the
/// target's own document. Mirrors the shared-document key names.
fn peer_sheet_charts_update(
    target: &Workbook,
    client_id: u64,
    sheet_key: &str,
    charts: &str,
) -> Vec<u8> {
    use yrs::updates::decoder::Decode;
    use yrs::{Doc, Map, MapRef, ReadTxn, Transact, Update};

    let peer = Doc::with_client_id(client_id);
    let update = Update::decode_v1(&target.encode_state_as_update_v1()).unwrap();
    peer.transact_mut().apply_update(update).unwrap();
    let before = peer.transact().state_vector();
    {
        let mut txn = peer.transact_mut();
        let sheets = txn.get_map("xlsx:sheets").unwrap();
        let sheet = sheets
            .get(&txn, sheet_key)
            .and_then(|value| value.cast::<MapRef>().ok())
            .unwrap();
        sheet.try_update(&mut txn, "charts", charts);
    }
    peer.transact().encode_diff_v1(&before)
}

/// Two people dragging the same chart is ordinary use, not an attack. Once the
/// two moves merge, the assignment that lost is a tombstone, and undoing the
/// one that won must not take the whole sheet's chart state with it: the loser
/// keeps a readable workbook, the winner gets its drag back, and neither is
/// left holding history it can no longer apply.
#[test]
fn honest_concurrent_drags_survive_undo_on_both_replicas() {
    let bytes = charted_fixture();
    let mut left = Workbook::open_collaborative(&bytes, 800).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 801).unwrap();
    let before = left.model().sheets[0].charts[0].anchor;

    left.move_chart(
        SheetId(0),
        "xl/drawings/drawing1.xml#0",
        16.0,
        0.0,
        CalculationOptions::default(),
    )
    .unwrap();
    right
        .move_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#0",
            0.0,
            24.0,
            CalculationOptions::default(),
        )
        .unwrap();
    let to_right = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let to_left = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&to_right, CalculationOptions::default())
        .unwrap();
    left.apply_update_v1(&to_left, CalculationOptions::default())
        .unwrap();
    let converged = left.model().sheets[0].charts[0].anchor;
    assert_eq!(right.model().sheets[0].charts[0].anchor, converged);

    // whichever replica owns the surviving assignment can take it back, and
    // neither replica may fail the step or lose the workbook doing it.
    for (label, workbook) in [("left", &mut left), ("right", &mut right)] {
        let undone = workbook
            .undo(CalculationOptions::default())
            .unwrap_or_else(|error| {
                panic!("{label} could not undo after a concurrent drag: {error}")
            });
        assert!(
            workbook.save().is_ok(),
            "{label} must still hold a saveable workbook"
        );
        assert!(
            !workbook.model().sheets[0].charts.is_empty(),
            "{label} must not lose its chart"
        );
        let _ = undone;
    }
    assert_eq!(
        right.model().sheets[0].charts[0].anchor,
        before,
        "the replica whose drag survived the merge must get it back"
    );
}

/// An anchor can be wrong on its own terms — a negative offset, one that is
/// not a position at all, corners in the wrong order — and none of that
/// depends on the grid it sits over. That is what a peer may not introduce.
/// The open path must keep taking whatever real files carry, so this is
/// refused where the update arrives rather than where the file is read.
#[test]
fn remote_updates_carrying_an_intrinsically_broken_anchor_are_refused() {
    let bytes = charted_fixture();
    for (label, reason, anchor) in [
        (
            "negative offset",
            "offset is out of range",
            r#"{"kind":"twoCell","from":{"col":2,"colOff":-1,"row":4,"rowOff":0},"to":{"col":8,"colOff":0,"row":19,"rowOff":0},"edit_as":"oneCell"}"#,
        ),
        (
            "overflowing offset",
            "offset is out of range",
            r#"{"kind":"twoCell","from":{"col":2,"colOff":9223372036854775807,"row":4,"rowOff":0},"to":{"col":8,"colOff":0,"row":19,"rowOff":0},"edit_as":"oneCell"}"#,
        ),
        (
            "inverted corners",
            "inverted or coincident",
            r#"{"kind":"twoCell","from":{"col":20,"colOff":0,"row":4,"rowOff":0},"to":{"col":8,"colOff":0,"row":19,"rowOff":0},"edit_as":"oneCell"}"#,
        ),
    ] {
        let mut target = Workbook::open_collaborative(&bytes, 820).unwrap();
        let before = target.model().clone();
        let charts = format!(
            r#"[{{"part":"xl/charts/chart1.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":0,"anchor":{anchor},"refs":{CHARTED_FIXTURE_REFS}}}]"#
        );
        let update = peer_sheet_charts_update(&target, 821, "sheet:0", &charts);
        let error = target
            .apply_update_v1(&update, CalculationOptions::default())
            .expect_err(&format!("{label} must be refused"));
        assert!(
            matches!(&error, Error::CollaborativeState(message) if message.contains(reason)),
            "{label}: {error:?}"
        );
        assert_eq!(target.model(), &before, "{label} must leave nothing behind");
    }
}

/// Column widths and chart anchors are replicated independently, and both of
/// these edits are ordinary. Collapsing the columns a chart spans leaves it
/// with no room to draw, but that is a fact about one replica's grid, not
/// about the anchor — so it cannot decide whether a peer's move is allowed.
/// Judging it that way makes each replica reject what the other accepted.
#[test]
fn collapsing_columns_under_a_chart_does_not_block_a_peer_moving_it() {
    let bytes = charted_fixture();
    let collapse: Vec<Op> = (2..8)
        .map(|col| Op::SetColWidth {
            sheet: SheetId(0),
            col,
            width: Some(0.0),
        })
        .collect();

    for forward_first in [true, false] {
        let mut widener = Workbook::open_collaborative(&bytes, 870).unwrap();
        let mut mover = Workbook::open_collaborative(&bytes, 871).unwrap();

        widener
            .apply_ops(collapse.clone(), CalculationOptions::default())
            .expect("collapsing a column is an ordinary edit");
        mover
            .move_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                24.0,
                0.0,
                CalculationOptions::default(),
            )
            .expect("moving a chart is an ordinary edit");

        let to_mover = widener
            .encode_diff_v1(&mover.encode_state_vector_v1())
            .unwrap();
        let to_widener = mover
            .encode_diff_v1(&widener.encode_state_vector_v1())
            .unwrap();
        if forward_first {
            mover
                .apply_update_v1(&to_mover, CalculationOptions::default())
                .expect("a collapsed column must not be refused by the replica that moved");
            widener
                .apply_update_v1(&to_widener, CalculationOptions::default())
                .expect("a moved chart must not be refused by the replica that collapsed");
        } else {
            widener
                .apply_update_v1(&to_widener, CalculationOptions::default())
                .expect("a moved chart must not be refused by the replica that collapsed");
            mover
                .apply_update_v1(&to_mover, CalculationOptions::default())
                .expect("a collapsed column must not be refused by the replica that moved");
        }

        assert_eq!(
            widener.model(),
            mover.model(),
            "both edits are supported, so the replicas must converge"
        );
        assert_eq!(widener.model().sheets[0].col_widths.get(&2), Some(&0.0));
        assert!(widener.save().is_ok(), "the union must be saveable");
        assert!(mover.save().is_ok());
    }
}

/// A local batch that repins only one of two sheets sharing an anchor is
/// refused: it is this replica's own edit and it can simply be told no. The
/// same disagreement arriving as an update cannot be refused — a peer may hold
/// the other half legally — so it is projected onto one anchor instead, the
/// same way on every replica.
#[test]
fn sheets_sharing_a_drawing_anchor_may_not_disagree() {
    let bytes = shared_drawing_fixture();
    let before = Workbook::open(&bytes).unwrap().model().sheets[0].charts[0].anchor;
    let moved = {
        let mut source = Workbook::open(&bytes).unwrap();
        source
            .move_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                18.0,
                9.0,
                CalculationOptions::default(),
            )
            .unwrap();
        source.model().sheets[0].charts[0].anchor
    };

    // a raw op batch that repins only one of the two sheets
    let mut workbook = Workbook::open(&bytes).unwrap();
    let error = workbook
        .apply_ops(
            vec![Op::SetChartAnchor {
                sheet: SheetId(0),
                frame: "xl/drawings/drawing1.xml#0".to_owned(),
                part: "xl/charts/chart1.xml".to_owned(),
                from: before,
                to: moved,
            }],
            CalculationOptions::default(),
        )
        .expect_err("a half-repinned shared drawing must be refused");
    assert!(
        matches!(&error, Error::InvalidOperation(message) if message.contains("disagree")),
        "{error:?}"
    );

    // the same disagreement arriving as an update is taken and projected
    let mut target = Workbook::open_collaborative(&bytes, 830).unwrap();
    let charts = format!(
        r#"[{{"part":"xl/charts/chart1.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":0,"anchor":{},"refs":{}}}]"#,
        serde_json::to_string(&moved).unwrap(),
        CHARTED_FIXTURE_REFS
    );
    let update = peer_sheet_charts_update(&target, 831, "sheet:0", &charts);
    target
        .apply_update_v1(&update, CalculationOptions::default())
        .expect("a half-repin from a peer must integrate rather than be refused");
    assert_eq!(
        target.model().sheets[0].charts[0].anchor,
        target.model().sheets[1].charts[0].anchor,
        "the projection must leave one anchor for the frame"
    );
    assert_eq!(
        target.model().sheets[1].charts[0].anchor,
        moved,
        "the first sheet in order donates the anchor, and it is the one written"
    );
    assert!(
        target.save().is_ok(),
        "the projected workbook must still be saveable"
    );
}

/// Three concurrent updates, the same three, delivered in two orders. A gate
/// that can reject one of them rejects a different one on each replica —
/// whichever arrives when the sheets happen to disagree — and the two never
/// meet again. Integration therefore has to take all three whatever the order,
/// and settle the disagreement on the way out.
#[test]
fn one_frame_converges_under_every_delivery_order_of_the_same_updates() {
    let bytes = shared_drawing_fixture();
    let baseline = Workbook::open_collaborative(&bytes, 880).unwrap();
    let baseline_vector = baseline.encode_state_vector_v1();

    // an engine move writes both sheets holding the frame; the handcrafted one
    // writes a single sheet. Yrs settles a tie by client id, so these ids fix
    // the priority at handcrafted > later move > earlier move.
    let engine_move = |client_id: u64, dx: f32| {
        let mut replica = Workbook::open_collaborative(&bytes, client_id).unwrap();
        replica
            .move_chart(
                SheetId(0),
                "xl/drawings/drawing1.xml#0",
                dx,
                0.0,
                CalculationOptions::default(),
            )
            .unwrap();
        (
            replica.encode_diff_v1(&baseline_vector).unwrap(),
            replica.model().sheets[0].charts[0].anchor,
        )
    };
    let (update_b, anchor_b) = engine_move(881, 12.0);
    let (update_c, _) = engine_move(890, 30.0);
    let half = format!(
        r#"[{{"part":"xl/charts/chart1.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":0,"anchor":{},"refs":{}}}]"#,
        serde_json::to_string(&anchor_b).unwrap(),
        CHARTED_FIXTURE_REFS
    );
    let update_h = peer_sheet_charts_update(&baseline, 899, "sheet:1", &half);

    let settle = |order: [&Vec<u8>; 3], client_id: u64| {
        let mut replica = Workbook::open_collaborative(&bytes, client_id).unwrap();
        for update in order {
            replica
                .apply_update_v1(update, CalculationOptions::default())
                .unwrap_or_else(|error| {
                    panic!("integration must not depend on delivery order: {error}")
                });
        }
        assert_eq!(
            replica.model().sheets[0].charts[0].anchor,
            replica.model().sheets[1].charts[0].anchor,
            "one frame must end up with one anchor"
        );
        assert!(replica.save().is_ok(), "the settled workbook must save");
        replica.model().clone()
    };

    let first = settle([&update_b, &update_h, &update_c], 870);
    let second = settle([&update_h, &update_b, &update_c], 871);
    assert_eq!(
        first, second,
        "the same updates in a different order must land on the same workbook"
    );
}

/// A replica may not accept an edit its peers will refuse. Publishing one is
/// worse than losing it: the offending value stays the winner in every later
/// diff, so the peer drops that update and every update after it, and the two
/// part ways for the rest of the session. The local gate therefore has to hold
/// the anchor to exactly what an arriving one is held to — the two once
/// compared corners differently, one in pixels and one on the grid, and an
/// offset large enough to cross a column told them apart.
#[test]
fn a_locally_accepted_repin_is_one_a_peer_can_take() {
    let bytes = charted_fixture();
    let mut local = Workbook::open_collaborative(&bytes, 940).unwrap();
    let mut peer = Workbook::open_collaborative(&bytes, 941).unwrap();
    let from = local.model().sheets[0].charts[0].anchor;
    let ChartAnchor::TwoCell { edit_as, .. } = from else {
        panic!("two-cell anchor");
    };

    // corners that run backwards on the grid but forwards in pixels, because
    // the offset more than covers the column it steps back over
    let crossed = ChartAnchor::TwoCell {
        from: AnchorCell {
            col: 2,
            col_off: 12_700,
            row: 4,
            row_off: 0,
        },
        to: AnchorCell {
            col: 1,
            col_off: 6_000_000,
            row: 16,
            row_off: 0,
        },
        edit_as,
    };
    let batch = vec![
        Op::SetCell {
            sheet: SheetId(0),
            at: cell("D1"),
            cell: CellState {
                value: CellValue::Text {
                    value: "important".to_owned(),
                },
                ..CellState::default()
            },
        },
        Op::SetChartAnchor {
            sheet: SheetId(0),
            frame: "xl/drawings/drawing1.xml#0".to_owned(),
            part: "xl/charts/chart1.xml".to_owned(),
            from,
            to: crossed,
        },
    ];

    let refused = local
        .apply_ops(batch, CalculationOptions::default())
        .expect_err("an anchor no peer would take must not be accepted locally");
    assert!(
        matches!(&refused, Error::InvalidOperation(message) if message.contains("inverted or coincident")),
        "{refused:?}"
    );

    // nothing was kept, and the session carries on in step
    local
        .edit_cell(
            SheetId(0),
            cell("A2"),
            "later",
            CalculationOptions::default(),
        )
        .unwrap();
    let update = local
        .encode_diff_v1(&peer.encode_state_vector_v1())
        .unwrap();
    peer.apply_update_v1(&update, CalculationOptions::default())
        .expect("a peer must still be able to take what this replica publishes");
    assert_eq!(
        peer.model(),
        local.model(),
        "the replicas must stay in step"
    );
    assert_eq!(peer.cell(SheetId(0), cell("A2")).unwrap().input, "later");
}

/// A snapshot is foreign bytes like any update, so it answers to the same
/// checks. A pristine replica adopts a whole document instead of merging it,
/// and if that door skipped the anchor check the two replicas would take
/// opposite decisions on identical bytes and drift apart for good.
#[test]
fn an_adopted_snapshot_answers_to_the_same_anchor_check_as_an_update() {
    let bytes = charted_fixture();
    let hostile = {
        let donor = Workbook::open_collaborative(&bytes, 840).unwrap();
        let charts = format!(
            r#"[{{"part":"xl/charts/chart1.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":0,"anchor":{{"kind":"twoCell","from":{{"col":20,"colOff":0,"row":4,"rowOff":0}},"to":{{"col":8,"colOff":0,"row":19,"rowOff":0}},"edit_as":"oneCell"}},"refs":{}}}]"#,
            CHARTED_FIXTURE_REFS
        );
        peer_snapshot_with_charts(&donor, 841, "sheet:0", &charts)
    };

    let mut pristine = Workbook::open_collaborative(&bytes, 842).unwrap();
    let pristine_result = pristine.apply_update_v1(&hostile, CalculationOptions::default());

    let mut touched = Workbook::open_collaborative(&bytes, 842).unwrap();
    touched
        .edit_cell(
            SheetId(0),
            cell("D1"),
            "typed",
            CalculationOptions::default(),
        )
        .unwrap();
    let touched_result = touched.apply_update_v1(&hostile, CalculationOptions::default());

    assert!(
        pristine_result.is_err(),
        "a pristine replica must not adopt a snapshot it would reject as an update"
    );
    assert_eq!(
        pristine_result.is_err(),
        touched_result.is_err(),
        "the same bytes must get the same answer whether or not the replica is pristine"
    );
}

/// An undo assembles a model out of parts that each arrived on their own. It
/// can land a pair no single edit produced: one sheet repinned, the sheet
/// sharing its drawing anchor left behind. Projecting that back onto one
/// anchor keeps the step working and the workbook saveable, and keeps the
/// replica publishing something its peers can take.
#[test]
fn collaborative_undo_settles_a_split_shared_drawing() {
    let bytes = shared_drawing_fixture();
    let mut local = Workbook::open_collaborative(&bytes, 850).unwrap();
    let before = local.model().sheets[0].charts[0].anchor;

    local
        .move_chart(
            SheetId(0),
            "xl/drawings/drawing1.xml#0",
            18.0,
            9.0,
            CalculationOptions::default(),
        )
        .unwrap();
    let moved = local.model().sheets[0].charts[0].anchor;
    assert_eq!(local.model().sheets[1].charts[0].anchor, moved);

    // a peer causally overwrites only the second sheet with the same anchor it
    // already holds, tombstoning the local insertion there but not on the first
    // same model, different bytes, so the write lands and tombstones the
    // local insertion on this sheet only
    let charts = format!(
        r#"[ {{"part":"xl/charts/chart1.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":0,"anchor":{},"refs":{}}} ]"#,
        serde_json::to_string(&moved).unwrap(),
        CHARTED_FIXTURE_REFS
    );
    let update = peer_sheet_charts_update(&local, 851, "sheet:1", &charts);
    assert!(
        local
            .apply_update_v1(&update, CalculationOptions::default())
            .unwrap()
            .applied
            || local.model().sheets[1].charts[0].anchor == moved,
        "the peer write must land, or the split never forms"
    );
    assert_eq!(local.model().sheets[0].charts[0].anchor, moved);
    assert_eq!(local.model().sheets[1].charts[0].anchor, moved);

    // the split the undo would leave is projected back onto one anchor
    let history_before = local.history_state();
    assert!(
        local
            .undo(CalculationOptions::default())
            .expect("an undo must not be refused over a split a projection can settle")
            .applied
    );
    assert_eq!(
        local.model().sheets[0].charts[0].anchor,
        local.model().sheets[1].charts[0].anchor,
        "an undo must not leave two sheets disagreeing on one drawing anchor"
    );
    assert!(local.save().is_ok(), "an installed model must be saveable");
    assert_ne!(local.history_state(), history_before, "the undo must count");

    // and what the replica publishes is what a peer ends up holding
    let mut peer = Workbook::open_collaborative(&bytes, 852).unwrap();
    let catch_up = local
        .encode_diff_v1(&peer.encode_state_vector_v1())
        .unwrap();
    peer.apply_update_v1(&catch_up, CalculationOptions::default())
        .expect("a peer must be able to take what this replica publishes");
    assert_eq!(peer.model(), local.model(), "the replicas must agree");
    assert_ne!(moved, before);
}

/// Whether an anchor is exempt from the resolvability check must be a question
/// every replica answers the same way. Judging it against the replica's own
/// current projection makes the answer depend on local editing history: a
/// grandfathered source anchor reads as "unchanged" on a replica that still
/// holds it and as "newly introduced" on one that has moved on, so an undo
/// restoring it is accepted by one peer and refused by the other, and they
/// never converge again.
#[test]
fn an_undo_restoring_a_grandfathered_anchor_is_not_judged_by_local_history() {
    let bytes = unresolvable_anchor_fixture();
    let mut local = Workbook::open_collaborative(&bytes, 860).unwrap();
    let mut peer = Workbook::open_collaborative(&bytes, 861).unwrap();
    let opened = local.model().sheets[0].charts[0].anchor;

    // a repin away from it is ordinary and accepted
    let ChartAnchor::TwoCell { from, to, edit_as } = opened else {
        panic!("two-cell anchor");
    };
    let ordinary = ChartAnchor::TwoCell {
        from: to,
        to: from,
        edit_as,
    };
    local
        .apply_ops(
            vec![Op::SetChartAnchor {
                sheet: SheetId(0),
                frame: "xl/drawings/drawing1.xml#0".to_owned(),
                part: "xl/charts/chart1.xml".to_owned(),
                from: opened,
                to: ordinary,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    let moved = local.model().sheets[0].charts[0].anchor;
    assert_ne!(moved, opened);
    let update = local
        .encode_diff_v1(&peer.encode_state_vector_v1())
        .unwrap();
    peer.apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_eq!(peer.model().sheets[0].charts[0].anchor, moved);

    // undo puts the grandfathered anchor back and tells the peer
    assert!(local.undo(CalculationOptions::default()).unwrap().applied);
    assert_eq!(local.model().sheets[0].charts[0].anchor, opened);
    let undo_update = local
        .encode_diff_v1(&peer.encode_state_vector_v1())
        .unwrap();
    peer.apply_update_v1(&undo_update, CalculationOptions::default())
        .expect("a peer must accept an undo restoring the anchor it opened with");
    assert_eq!(
        peer.model().sheets[0].charts[0].anchor,
        local.model().sheets[0].charts[0].anchor,
        "the replicas must not part ways over a grandfathered anchor"
    );
}

/// One chart part may back two anchors in a drawing, so naming the part alone
/// cannot say which to repin. The op carries a frame and the anchor it saw
/// there, so the sibling sharing that part is left where it is, and a repin
/// whose recorded anchor has moved on is refused rather than applied blind.
#[test]
fn a_repin_moves_only_the_frame_it_names_when_a_part_backs_two() {
    let bytes = two_anchor_fixture();
    let mut workbook = Workbook::open(&bytes).unwrap();
    let charts = &workbook.model().sheets[0].charts;
    assert_eq!(charts.len(), 2);
    assert_eq!(
        charts[0].part, charts[1].part,
        "the fixture must share a part"
    );
    let (first, second) = (charts[0].anchor, charts[1].anchor);
    let ChartAnchor::TwoCell { from, to, edit_as } = first else {
        panic!("two-cell anchor");
    };
    let moved = ChartAnchor::TwoCell {
        from: AnchorCell {
            col: from.col + 1,
            ..from
        },
        to: AnchorCell {
            col: to.col + 1,
            ..to
        },
        edit_as,
    };
    let repin = |anchor_index: usize, from: ChartAnchor, to: ChartAnchor| Op::SetChartAnchor {
        sheet: SheetId(0),
        frame: format!("xl/drawings/drawing1.xml#{anchor_index}"),
        part: "xl/charts/chart1.xml".to_owned(),
        from,
        to,
    };

    assert!(
        workbook
            .apply_ops(vec![repin(0, first, moved)], CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.model().sheets[0].charts[0].anchor, moved);
    assert_eq!(
        workbook.model().sheets[0].charts[1].anchor,
        second,
        "the frame sharing the part must stay where it was"
    );

    let error = workbook
        .apply_ops(vec![repin(0, first, moved)], CalculationOptions::default())
        .expect_err("a repin whose recorded anchor has moved on must be refused");
    assert!(
        matches!(&error, Error::ChartFrameShifted { frame } if frame.ends_with("#0")),
        "{error:?}"
    );
}

/// `SetCharts` is the inverse a remap emits; it is not something a caller may
/// submit, because it replaces state the engine derives.
#[test]
fn set_charts_is_rejected_as_an_internal_operation() {
    let mut workbook = Workbook::open(&charted_fixture()).unwrap();
    let Err(error) = workbook.apply_ops(
        vec![Op::SetCharts {
            sheet: SheetId(0),
            charts: Vec::new(),
        }],
        CalculationOptions::default(),
    ) else {
        panic!("SetCharts must be refused");
    };
    assert!(
        matches!(&error, Error::InvalidOperation(message) if message.contains("internal")),
        "{error:?}"
    );
}

/// Every op that rewrites `defined_names` is structural, and structural ops are
/// refused while collaborative. Peers therefore cannot disagree about a name.
#[test]
fn collaborative_sessions_refuse_every_op_that_rewrites_defined_names() {
    let bytes = defined_names_fixture();
    let rewriting_ops = vec![
        Op::InsertRows {
            sheet: SheetId(0),
            at: 0,
            count: 2,
        },
        Op::DeleteRows {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::InsertCols {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::DeleteCols {
            sheet: SheetId(0),
            at: 0,
            count: 1,
        },
        Op::RenameSheet {
            sheet: SheetId(0),
            name: "Renamed".to_owned(),
        },
        Op::SetDefinedNames {
            defined_names: Vec::new(),
        },
    ];

    for op in rewriting_ops {
        let mut left = Workbook::open_collaborative(&bytes, 101).unwrap();
        let error = left
            .apply_ops(vec![op.clone()], CalculationOptions::default())
            .unwrap_err();
        assert!(
            matches!(error, Error::CollaborativeStructureOperation),
            "{op:?} must be refused while collaborative, or peers diverge on defined names"
        );
    }

    let mut left = Workbook::open_collaborative(&bytes, 101).unwrap();
    let mut right = Workbook::open_collaborative(&bytes, 202).unwrap();
    left.edit_cell(SheetId(0), cell("A1"), "21", CalculationOptions::default())
        .unwrap();
    let update = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    right
        .apply_update_v1(&update, CalculationOptions::default())
        .unwrap();
    assert_eq!(left.model().defined_names, right.model().defined_names);
}

#[test]
fn the_demo_showcase_workbook_renders_its_chart() {
    let bytes = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../apps/demo/public/showcase.xlsx"),
    )
    .unwrap();
    let workbook = Workbook::open(&bytes).unwrap();
    let list = workbook
        .display_list(&Viewport {
            x: 0.0,
            y: 0.0,
            width: 1400.0,
            height: 700.0,
        })
        .unwrap();
    let json = serde_json::to_string(&list).unwrap();
    let list: serde_json::Value = serde_json::from_str(&json).unwrap();
    let commands = list["commands"].as_array().expect("display list commands");
    let beyond_data = commands
        .iter()
        .filter(|command| command["x"].as_f64().unwrap_or(0.0) > 520.0)
        .count();
    assert!(
        beyond_data >= 8,
        "the dashboard chart should paint beyond the A1:F11 data region, saw {beyond_data} commands"
    );
    assert!(
        json.contains("4472C4"),
        "the revenue series colour should appear in the frame"
    );
}

/// A package whose only chart came from another producer: this crate models
/// its anchor and references but owns none of its markup.
fn imported_chart_xlsx(categories: &str, values: &str) -> Vec<u8> {
    let chart = format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f>{categories}</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>{values}</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt><c:pt idx="2"><c:v>9</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#
    );
    let worksheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="B1" t="inlineStr"><is><t>Revenue</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Q1</t></is></c><c r="B2"><v>12</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>Q2</t></is></c><c r="B3"><v>7</v></c></row><row r="4"><c r="A4" t="inlineStr"><is><t>Q3</t></is></c><c r="B4"><v>9</v></c></row></sheetData><drawing r:id="rIdDrawing"/></worksheet>"#;
    let parts = vec![
        (
            "xl/workbook.xml".to_owned(),
            br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec(),
        ),
        (
            "xl/_rels/workbook.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/worksheets/sheet1.xml".to_owned(), worksheet.as_bytes().to_vec()),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#.to_vec(),
        ),
        (
            "xl/drawings/drawing1.xml".to_owned(),
            br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Imported"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#.to_vec(),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/charts/chart1.xml".to_owned(), chart.into_bytes()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn chart_viewport() -> Viewport {
    Viewport {
        x: 0.0,
        y: 0.0,
        width: 900.0,
        height: 600.0,
    }
}

/// Everything the display list draws for a sheet except its cell text, so a
/// comparison sees the chart rather than the edited cell's own label.
fn plotted(workbook: &Workbook) -> Vec<DrawCmd> {
    workbook
        .display_list_for(SheetId(0), &chart_viewport())
        .unwrap()
        .commands
        .into_iter()
        .filter(|command| !matches!(command, DrawCmd::Text { .. }))
        .collect()
}

fn chart_part(saved: &[u8]) -> Vec<u8> {
    ooxml_opc::unzip_parts(saved)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "xl/charts/chart1.xml")
        .map(|(_, bytes)| bytes)
        .expect("the chart part survives a save")
}

/// A viewport holding the chart and nothing else. The whole-sheet viewport
/// also contains the edited cell, whose own repaint would make a pixel
/// comparison pass with the projection switched off entirely.
fn chart_only_viewport(workbook: &Workbook) -> Viewport {
    let sheet = workbook.model().sheet(SheetId(0)).unwrap();
    let geometry = GridGeometry::new(sheet, &workbook.model().styles);
    Viewport {
        x: geometry.col_x(3),
        y: 0.0,
        width: 520.0,
        height: 320.0,
    }
}

fn bump_b2(workbook: &mut Workbook) {
    workbook
        .edit_cells(
            SheetId(0),
            &[CellInput {
                cell: cell("B2"),
                input: "100".to_owned(),
            }],
            CalculationOptions::default(),
        )
        .unwrap();
}

#[test]
#[cfg(feature = "raster")]
fn an_imported_chart_follows_a_cell_edit_without_a_save() {
    let source = imported_chart_xlsx("Data!$A$2:$A$4", "Data!$B$2:$B$4");
    let mut workbook = Workbook::open(&source).unwrap();
    assert_eq!(workbook.model().sheets[0].charts.len(), 1);

    let plot = chart_only_viewport(&workbook);
    let before = plotted(&workbook);
    let before_png = workbook
        .render_png(
            betteroffice_xlsx::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: plot,
            },
            &betteroffice_xlsx::RenderOptions::default(),
        )
        .unwrap();
    bump_b2(&mut workbook);
    let after_png = workbook
        .render_png(
            betteroffice_xlsx::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: plot,
            },
            &betteroffice_xlsx::RenderOptions::default(),
        )
        .unwrap();

    assert_ne!(before, plotted(&workbook));
    assert_ne!(before_png.bytes, after_png.bytes);

    let saved = workbook.save().unwrap();
    let chart =
        xlsx_parse::chart_space(&chart_part(&saved), &workbook.model().styles.theme).unwrap();
    assert_eq!(chart.plot_groups[0].series[0].values, [100.0, 7.0, 9.0]);
}

/// A reference this crate cannot resolve safely keeps the values the file was
/// authored with. A wrong number is worse than a stale one.
#[test]
fn an_imported_chart_keeps_a_cache_it_cannot_resolve_safely() {
    for (categories, values, reason) in [
        ("Data!$A$2:$A$4", "(Data!$B$2:$B$3,Data!$B$4)", "a union"),
        ("Data!$A$2:$A$4", "Revenues", "a defined name"),
        ("Data!$A$2:$A$4", "[1]Data!$B$2:$B$4", "an external book"),
        ("Data!$A$2:$A$4", "Data!$A$2:$B$4", "a two-dimensional area"),
        (
            "Data!$A$2:$A$4",
            "Data!$D$2:$D$4",
            "cells the grid reads as empty",
        ),
    ] {
        let mut workbook = Workbook::open(&imported_chart_xlsx(categories, values)).unwrap();
        let before = plotted(&workbook);
        bump_b2(&mut workbook);
        assert_eq!(before, plotted(&workbook), "{reason} must keep its cache");
    }
}

#[test]
fn column_style_restoration_is_internal() {
    let mut workbook = Workbook::open(include_bytes!("fixtures/column-style-undo.xlsx")).unwrap();
    let before = workbook.model().clone();
    let error = workbook
        .apply_ops(
            vec![Op::RestoreColStyles {
                sheet: SheetId(0),
                styles: Vec::new(),
            }],
            CalculationOptions::default(),
        )
        .unwrap_err();
    assert!(matches!(error, Error::InvalidOperation(message) if message.contains("internal")));
    assert_eq!(workbook.model(), &before);
}

#[test]
fn deleting_a_styled_column_then_undoing_restores_its_rendering() {
    let source = include_bytes!("fixtures/column-style-undo.xlsx");
    let mut workbook = Workbook::open(source).unwrap();
    let columns = workbook.model().sheets[0].col_styles.clone();
    assert!(!columns.is_empty());
    let before = plotted(&workbook);
    let options = CalculationOptions::default();
    workbook
        .apply_ops(
            vec![Op::DeleteCols {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            }],
            options,
        )
        .unwrap();
    assert!(workbook.model().sheets[0].col_styles.is_empty());
    assert_ne!(plotted(&workbook), before);
    for _ in 0..2 {
        workbook.undo(options).unwrap();
        assert_eq!(workbook.model().sheets[0].col_styles, columns);
        assert_eq!(plotted(&workbook), before);
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        assert_eq!(reopened.model().sheets[0].col_styles, columns);
        workbook.redo(options).unwrap();
        assert!(workbook.model().sheets[0].col_styles.is_empty());
    }
}

#[test]
fn inserting_a_column_carries_the_column_style_with_it() {
    let mut sheet = Sheet::new("Tinted");
    sheet.col_styles = vec![ColStyle {
        first: 2,
        last: 4,
        xf: 0,
    }];
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    let mut workbook = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    })
    .unwrap();
    assert_eq!(workbook.model().sheets[0].col_style(2), Some(0));

    workbook
        .apply_ops(
            vec![Op::InsertCols {
                sheet: SheetId(0),
                at: 0,
                count: 2,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(
        workbook.model().sheets[0].col_styles,
        vec![ColStyle {
            first: 4,
            last: 6,
            xf: 0
        }],
        "the run moves with the columns it formats"
    );
    assert_eq!(workbook.model().sheets[0].col_style(2), None);
    assert_eq!(workbook.model().sheets[0].col_style(4), Some(0));

    workbook
        .apply_ops(
            vec![Op::DeleteCols {
                sheet: SheetId(0),
                at: 0,
                count: 2,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(workbook.model().sheets[0].col_style(2), Some(0));
}

/// a worksheet whose only formula is a dynamic array anchored at C1.
fn spill_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Sheet1"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>3</v></c><c r="C1"><f t="array" ref="C1:C3">_xlfn._xlws.SORT(A1:A3)</f></c></row><row r="2"><c r="A2"><v>1</v></c><c r="C2"/></row><row r="3"><c r="A3"><v>2</v></c><c r="C3"/></row></sheetData></worksheet>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// spilled values are computed, never authored: opening and saving without a
/// recalculation still reproduces the source bytes.
#[test]
fn an_unrecalculated_array_formula_round_trips_byte_identically() {
    let original = spill_fixture();
    let before = ooxml_opc::unzip_parts(&original).unwrap();
    let saved = Workbook::open(&original).unwrap().save().unwrap();
    assert_eq!(ooxml_opc::unzip_parts(&saved).unwrap(), before);
}

#[test]
fn an_edit_saves_recalculated_array_values() {
    let source = spill_fixture();
    let mut workbook = Workbook::open_recalculated(&source, CalculationOptions::default()).unwrap();
    let sheet = workbook.model().sheet(SheetId(0)).unwrap();
    let value = |address: &str| {
        sheet
            .cell(CellRef::parse_a1(address).unwrap())
            .map(|cell| cell.value.clone())
    };
    assert_eq!(value("C1"), Some(CellValue::Number { value: 1.0 }));
    assert_eq!(value("C2"), Some(CellValue::Number { value: 2.0 }));
    assert_eq!(value("C3"), Some(CellValue::Number { value: 3.0 }));

    assert_eq!(workbook.save().unwrap(), source);
    workbook
        .edit_cell(SheetId(0), cell("A4"), "4", CalculationOptions::default())
        .unwrap();
    let saved = workbook.save().unwrap();
    let reopened = Workbook::open(&saved).unwrap();
    let projected = reopened.model().sheet(SheetId(0)).unwrap();
    for (address, expected) in [("C1", 1.0), ("C2", 2.0), ("C3", 3.0)] {
        assert_eq!(
            projected
                .cell(CellRef::parse_a1(address).unwrap())
                .map(|cell| cell.value.clone()),
            Some(CellValue::Number { value: expected }),
            "{address} survives the save projection"
        );
    }
    assert_eq!(
        projected.array_formula(CellRef::parse_a1("C1").unwrap()),
        Some(xlsx_model::CellRange::parse_a1("C1:C3").unwrap())
    );
}

#[test]
fn profiled_mutations_time_each_stage_once() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    sheet.set_cell(
        cell("B1"),
        Cell {
            value: CellValue::Number { value: 2.0 },
            formula: Some("A1*2".into()),
            ..Cell::default()
        },
    );
    model.sheets.push(sheet);
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut workbook = Workbook::open_recalculated(&bytes, CalculationOptions::default()).unwrap();
    let mut ticks = 0.0;
    let mut clock = || {
        ticks += 1.0;
        ticks
    };
    let each_stage_once = EditProfile {
        validate_ms: 1.0,
        apply_ms: 1.0,
        recalc_ms: 1.0,
        result_ms: 1.0,
    };

    let (result, profile) = workbook
        .edit_cell_profiled(
            SheetId(0),
            cell("A1"),
            "5",
            CalculationOptions::default(),
            &mut clock,
        )
        .unwrap();
    assert!(result.applied);
    assert_eq!(
        result.changed,
        vec![betteroffice_xlsx::CellAddress {
            sheet: SheetId(0),
            cell: cell("B1"),
        }]
    );
    assert_eq!(profile, each_stage_once);

    let (result, profile) = workbook
        .edit_cell_profiled(
            SheetId(0),
            cell("A1"),
            "5",
            CalculationOptions::default(),
            &mut clock,
        )
        .unwrap();
    assert!(!result.applied);
    assert_eq!(
        profile,
        EditProfile {
            validate_ms: 1.0,
            ..EditProfile::default()
        }
    );

    let (result, profile) = workbook
        .apply_ops_profiled(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            CalculationOptions::default(),
            &mut clock,
        )
        .unwrap();
    assert!(result.applied);
    assert_eq!(profile, each_stage_once);
    assert_eq!(
        workbook.model().sheets[0]
            .cell(cell("B2"))
            .unwrap()
            .formula
            .as_deref(),
        Some("A2*2")
    );
}

/// Excel stores a row dragged to its 409.5pt ceiling as `ht="409.6"`.
fn excel_max_row_height_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1" ht="409.6" customHeight="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData></worksheet>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn excel_max_row_height_survives_save() {
    let original = excel_max_row_height_fixture();
    let mut workbook = Workbook::open(&original).unwrap();
    assert_eq!(
        package_map(&workbook.save().unwrap())["xl/worksheets/sheet1.xml"],
        package_map(&original)["xl/worksheets/sheet1.xml"]
    );

    workbook
        .edit_cell(SheetId(0), cell("A2"), "3", CalculationOptions::default())
        .unwrap();
    let sheet = saved_sheet_text(&workbook);
    assert!(
        sheet.contains(r#"<row r="1" ht="409.6" customHeight="1">"#),
        "{sheet}"
    );
    assert!(sheet.contains("<v>3</v>"), "{sheet}");
}

/// Excel opens a column authored wider than its 255-character limit at 255.
fn oversized_column_width_fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    set_test_part(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="2" max="2" width="300" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData></worksheet>"#.to_vec(),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn oversized_column_width_opens_at_excel_limit_and_survives_save() {
    let original = oversized_column_width_fixture();
    assert!(Workbook::open_for_read(&original).is_ok());
    let mut workbook = Workbook::open(&original).unwrap();
    assert_eq!(
        workbook.sheet(SheetId(0)).unwrap().col_widths.get(&1),
        Some(&255.0)
    );
    assert!(
        (workbook.cell_rect(SheetId(0), cell("B1")).unwrap().w
            - xlsx_render::geometry::col_chars_to_px(255.0))
        .abs()
            < 0.01
    );
    assert_eq!(
        package_map(&workbook.save().unwrap())["xl/worksheets/sheet1.xml"],
        package_map(&original)["xl/worksheets/sheet1.xml"]
    );

    workbook
        .edit_cell(SheetId(0), cell("A1"), "3", CalculationOptions::default())
        .unwrap();
    let sheet = saved_sheet_text(&workbook);
    assert!(
        sheet.contains(r#"<col min="2" max="2" width="300" customWidth="1"/>"#),
        "{sheet}"
    );
    assert!(sheet.contains("<v>3</v>"), "{sheet}");
}

#[test]
fn zero_size_ops_preserve_authored_dimensions_in_saved_xml() {
    let mut sheet = Sheet::new("Sized");
    sheet.col_widths.insert(0, 20.0);
    sheet.row_heights.insert(0, 30.0);
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let source = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut workbook = Workbook::open(&source).unwrap();
    workbook
        .apply_ops(
            vec![
                Op::SetColWidth {
                    sheet: SheetId(0),
                    col: 0,
                    width: Some(0.0),
                },
                Op::SetRowHeight {
                    sheet: SheetId(0),
                    row: 0,
                    height: Some(0.0),
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    workbook
        .edit_cell(
            SheetId(0),
            cell("B2"),
            "edited",
            CalculationOptions::default(),
        )
        .unwrap();
    let saved = workbook.save().unwrap();
    let parts = package_map(&saved);
    let xml = std::str::from_utf8(&parts["xl/worksheets/sheet1.xml"]).unwrap();
    assert!(xml.contains(r#"width="20""#), "{xml}");
    assert!(xml.contains(r#"ht="30""#), "{xml}");
    assert_eq!(xml.matches(r#"hidden="1""#).count(), 2, "{xml}");
    let mut reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.model().sheets[0].col_widths.get(&0), Some(&0.0));
    assert_eq!(reopened.model().sheets[0].row_heights.get(&0), Some(&0.0));

    assert_eq!(
        reopened.model().sheets[0].hidden_col_widths.get(&0),
        Some(&20.0)
    );
    assert_eq!(
        reopened.model().sheets[0].hidden_row_heights.get(&0),
        Some(&30.0)
    );
    reopened
        .apply_ops(
            vec![
                Op::SetColVisibility {
                    sheet: SheetId(0),
                    col: 0,
                    hidden: false,
                },
                Op::SetRowVisibility {
                    sheet: SheetId(0),
                    row: 0,
                    hidden: false,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(reopened.model().sheets[0].col_widths.get(&0), Some(&20.0));
    assert_eq!(reopened.model().sheets[0].row_heights.get(&0), Some(&30.0));
    reopened.undo(CalculationOptions::default()).unwrap();
    assert_eq!(
        reopened.model().sheets[0].hidden_col_widths.get(&0),
        Some(&20.0)
    );
    assert_eq!(
        reopened.model().sheets[0].hidden_row_heights.get(&0),
        Some(&30.0)
    );
    reopened.redo(CalculationOptions::default()).unwrap();
    assert_eq!(reopened.model().sheets[0].col_widths.get(&0), Some(&20.0));
    assert_eq!(reopened.model().sheets[0].row_heights.get(&0), Some(&30.0));
}

#[test]
fn hidden_custom_sizes_survive_bounded_workbook_snapshots() {
    use betteroffice_xlsx::{SnapshotBudget, WorkbookSnapshotBuilder, WorkbookSnapshotEncoder};
    let mut sheet = Sheet::new("Sized");
    sheet.col_widths.insert(0, 0.0);
    sheet.hidden_col_widths.insert(0, 20.0);
    sheet.row_heights.insert(0, 0.0);
    sheet.hidden_row_heights.insert(0, 30.0);
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let source = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let workbook = Workbook::open(&source).unwrap();
    let budget = SnapshotBudget::new(8, 65536).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&workbook, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(&workbook).unwrap() {
        builder.push(&chunk).unwrap();
    }
    while !builder.advance(budget).unwrap().is_ready() {}
    let (mut restored, _) = builder.finish().unwrap().into_parts();
    assert_eq!(restored.model(), workbook.model());
    restored
        .apply_ops(
            vec![
                Op::SetColVisibility {
                    sheet: SheetId(0),
                    col: 0,
                    hidden: false,
                },
                Op::SetRowVisibility {
                    sheet: SheetId(0),
                    row: 0,
                    hidden: false,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(restored.model().sheets[0].col_widths.get(&0), Some(&20.0));
    assert_eq!(restored.model().sheets[0].row_heights.get(&0), Some(&30.0));
}

#[cfg(feature = "unstable-track-visibility")]
#[test]
fn a_visibility_range_hides_its_span_and_refuses_a_span_past_the_sheet() {
    let mut sheet = Sheet::new("Sized");
    sheet.col_widths.insert(5, 21.0);
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let source = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut workbook = Workbook::open(&source).unwrap();
    let before = workbook.model().clone();
    workbook
        .apply_ops(
            vec![Op::SetColsVisibility {
                sheet: SheetId(0),
                col: 4,
                count: 4,
                hidden: true,
            }],
            CalculationOptions::default(),
        )
        .unwrap();
    assert_eq!(
        workbook.model().sheets[0].hidden_col_widths.get(&5),
        Some(&21.0)
    );
    assert!(workbook.model().sheets[0].col_hidden(4));
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_eq!(workbook.model(), &before);

    let mut sheet = Sheet::new("Sized");
    sheet.col_widths.insert(MAX_COLS - 1, 12.0);
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let source = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut workbook = Workbook::open(&source).unwrap();
    for op in [
        Op::SetColsVisibility {
            sheet: SheetId(0),
            col: MAX_COLS - 2,
            count: 8,
            hidden: true,
        },
        Op::SetRowsVisibility {
            sheet: SheetId(0),
            row: MAX_ROWS - 2,
            count: 8,
            hidden: true,
        },
        Op::SetColsVisibility {
            sheet: SheetId(0),
            col: 3,
            count: 0,
            hidden: true,
        },
    ] {
        assert!(
            matches!(
                workbook.apply_ops(vec![op.clone()], CalculationOptions::default()),
                Err(Error::InvalidOperation(_))
            ),
            "{op:?} crosses the sheet limit or names no track"
        );
    }
    assert_eq!(
        workbook.model().sheets[0].col_widths.get(&(MAX_COLS - 1)),
        Some(&12.0),
        "a refused range leaves the widths alone"
    );
    assert!(!workbook.can_undo());
}

#[cfg(feature = "unstable-track-visibility")]
#[test]
fn a_visibility_range_syncs_its_whole_span_to_a_peer() {
    let mut sheet = Sheet::new("Sized");
    for col in 2..6 {
        sheet.col_widths.insert(col, 10.0 + f64::from(col));
    }
    for row in 2..6 {
        sheet.row_heights.insert(row, 20.0 + f64::from(row));
    }
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut source = Workbook::open_collaborative(&bytes, 751).unwrap();
    let mut peer = Workbook::open_collaborative(&bytes, 752).unwrap();
    let updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&updates);
    let _subscription = source
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    source
        .apply_ops(
            vec![
                Op::SetColsVisibility {
                    sheet: SheetId(0),
                    col: 2,
                    count: 4,
                    hidden: true,
                },
                Op::SetRowsVisibility {
                    sheet: SheetId(0),
                    row: 2,
                    count: 4,
                    hidden: true,
                },
            ],
            CalculationOptions::default(),
        )
        .unwrap();
    for update in updates.lock().unwrap().drain(..) {
        peer.apply_update_v1(&update, CalculationOptions::default())
            .unwrap();
    }
    assert_eq!(
        peer.model().sheets[0].col_widths,
        source.model().sheets[0].col_widths
    );
    assert_eq!(
        peer.model().sheets[0].row_heights,
        source.model().sheets[0].row_heights
    );
    for col in 2..6 {
        assert!(
            peer.model().sheets[0].col_hidden(col),
            "column {col} must hide for the peer"
        );
    }
    for row in 2..6 {
        assert!(
            peer.model().sheets[0].row_hidden(row),
            "row {row} must hide for the peer"
        );
    }
}

fn hidden_custom_sizes_source() -> Vec<u8> {
    let mut sheet = Sheet::new("Sized");
    sheet.col_widths.insert(0, 0.0);
    sheet.hidden_col_widths.insert(0, 24.0);
    sheet.row_heights.insert(0, 0.0);
    sheet.hidden_row_heights.insert(0, 30.0);
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
}

fn shared_json(workbook: &Workbook) -> yrs::Any {
    use yrs::Transact;
    use yrs::types::ToJson;
    let doc = yrs::Doc::new();
    doc.transact_mut()
        .apply_update(YrsUpdate::decode_v1(&workbook.encode_state_as_update_v1()).unwrap())
        .unwrap();
    doc.get_or_insert_map("xlsx");
    doc.get_or_insert_map("xlsx:sheets");
    doc.get_or_insert_map("xlsx:cell-formats");
    doc.get_or_insert_array("xlsx:sheet-order");
    let txn = doc.transact();
    doc.to_json(&txn)
}

fn assert_no_shared_hidden_sizes(workbook: &Workbook) {
    let json = shared_json(workbook).to_string();
    assert!(!json.contains("hiddenColWidths"), "{json}");
    assert!(!json.contains("hiddenRowHeights"), "{json}");
}

#[test]
fn collaborative_hidden_sizes_keep_main_schema_six_identity() {
    let source = hidden_custom_sizes_source();
    let mut stripped = Workbook::open(&source).unwrap().model().clone();
    for sheet in &mut stripped.sheets {
        sheet.hidden_col_widths.clear();
        sheet.hidden_row_heights.clear();
    }
    let expected = Workbook::from_model_collaborative(stripped, 886).unwrap();
    let actual = Workbook::open_collaborative(&source, 886).unwrap();
    assert_eq!(
        actual.encode_state_vector_v1(),
        expected.encode_state_vector_v1()
    );
    assert_eq!(
        actual.encode_state_as_update_v1(),
        expected.encode_state_as_update_v1()
    );
    assert_no_shared_hidden_sizes(&actual);
}

#[test]
fn collaborative_hidden_sizes_never_write_shared_keys() {
    let source = hidden_custom_sizes_source();
    let mut stripped = Workbook::open(&source).unwrap().model().clone();
    stripped.sheets[0].hidden_col_widths.clear();
    stripped.sheets[0].hidden_row_heights.clear();
    let mut expected = Workbook::from_model_collaborative(stripped, 887).unwrap();
    let mut workbook = Workbook::open_collaborative(&source, 887).unwrap();
    assert_no_shared_hidden_sizes(&workbook);
    for (index, ops) in [
        vec![
            Op::SetColWidth {
                sheet: SheetId(0),
                col: 0,
                width: Some(25.0),
            },
            Op::SetRowHeight {
                sheet: SheetId(0),
                row: 0,
                height: Some(35.0),
            },
        ],
        vec![
            Op::SetColVisibility {
                sheet: SheetId(0),
                col: 0,
                hidden: true,
            },
            Op::SetRowVisibility {
                sheet: SheetId(0),
                row: 0,
                hidden: true,
            },
        ],
        vec![
            Op::SetColVisibility {
                sheet: SheetId(0),
                col: 0,
                hidden: false,
            },
            Op::SetRowVisibility {
                sheet: SheetId(0),
                row: 0,
                hidden: false,
            },
        ],
    ]
    .into_iter()
    .enumerate()
    {
        let expected_ops = if index == 2 {
            vec![
                Op::SetColWidth {
                    sheet: SheetId(0),
                    col: 0,
                    width: Some(25.0),
                },
                Op::SetRowHeight {
                    sheet: SheetId(0),
                    row: 0,
                    height: Some(35.0),
                },
            ]
        } else {
            ops.clone()
        };
        expected
            .apply_ops(expected_ops, CalculationOptions::default())
            .unwrap();
        workbook
            .apply_ops(ops, CalculationOptions::default())
            .unwrap();
        assert_no_shared_hidden_sizes(&workbook);
        assert_eq!(
            workbook.encode_state_vector_v1(),
            expected.encode_state_vector_v1()
        );
        assert_eq!(
            workbook.encode_state_as_update_v1(),
            expected.encode_state_as_update_v1()
        );
    }
    expected.undo(CalculationOptions::default()).unwrap();
    workbook.undo(CalculationOptions::default()).unwrap();
    assert_no_shared_hidden_sizes(&workbook);
    assert_eq!(
        workbook.encode_state_vector_v1(),
        expected.encode_state_vector_v1()
    );
    // yrs redoes restored items in HashSet order, so post-undo clocks are not byte-stable
    assert_eq!(shared_json(&workbook), shared_json(&expected));
}

#[test]
fn collaborative_hidden_sizes_concurrent_first_hides_use_main_maps() {
    let mut sheet = Sheet::new("Sized");
    for index in 0..2 {
        sheet.col_widths.insert(index, 24.0 + f64::from(index));
        sheet.row_heights.insert(index, 30.0 + f64::from(index));
    }
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    let source = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    let mut left = Workbook::open_collaborative(&source, 888).unwrap();
    let mut right = Workbook::open_collaborative(&source, 889).unwrap();
    for (workbook, index) in [(&mut left, 0), (&mut right, 1)] {
        workbook
            .apply_ops(
                vec![
                    Op::SetColVisibility {
                        sheet: SheetId(0),
                        col: index,
                        hidden: true,
                    },
                    Op::SetRowVisibility {
                        sheet: SheetId(0),
                        row: index,
                        hidden: true,
                    },
                ],
                CalculationOptions::default(),
            )
            .unwrap();
    }
    let to_left = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    let to_right = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    left.apply_update_v1(&to_left, CalculationOptions::default())
        .unwrap();
    right
        .apply_update_v1(&to_right, CalculationOptions::default())
        .unwrap();
    assert_eq!(left.model(), right.model());
    for workbook in [&left, &right] {
        assert_no_shared_hidden_sizes(workbook);
        for index in 0..2 {
            assert_eq!(
                workbook.model().sheets[0].col_widths.get(&index),
                Some(&0.0)
            );
            assert_eq!(
                workbook.model().sheets[0].row_heights.get(&index),
                Some(&0.0)
            );
        }
    }
}

fn set_name(name: &str, formula: &str, scope: Option<SheetId>, hidden: Option<bool>) -> Op {
    Op::SetDefinedName {
        name: name.into(),
        refers_to: formula.into(),
        scope,
        hidden,
    }
}

#[test]
fn defined_name_edits_insert_missing_container_and_preserve_other_parts() {
    let source = reference_operator_names_fixture("");
    let mut parts = package_map(&source).into_iter().collect::<Vec<_>>();
    let xml = test_part_text(&parts, "xl/workbook.xml")
        .replace("<definedNames></definedNames>", "")
        .replace("</workbook>", "<calcPr calcId=\"1\"/></workbook>");
    set_test_part(&mut parts, "xl/workbook.xml", xml.into_bytes());
    let source = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut book = Workbook::open(&source).unwrap();
    assert_eq!(package_map(&book.save().unwrap()), package_map(&source));
    book.apply_ops(
        vec![set_name("Rate", "2", None, None)],
        CalculationOptions::default(),
    )
    .unwrap();
    let saved = package_map(&book.save().unwrap());
    let xml = String::from_utf8(saved["xl/workbook.xml"].clone()).unwrap();
    assert!(xml.find("</sheets>").unwrap() < xml.find("<definedNames>").unwrap());
    assert!(xml.find("</definedNames>").unwrap() < xml.find("<calcPr").unwrap());
    for (path, bytes) in package_map(&source) {
        if path != "xl/workbook.xml" {
            assert_eq!(saved[&path], bytes, "{path}");
        }
    }
    assert_eq!(
        Workbook::open(&book.save().unwrap())
            .unwrap()
            .model()
            .defined_names[0]
            .formula,
        "2"
    );
}

#[test]
fn defined_name_edits_match_scope_preserve_markup_and_delete_all() {
    let untouched = r#"<definedName name="Rate" localSheetId="1" comment="keep &amp; exact" hidden="0">3</definedName>"#;
    let source = reference_operator_names_fixture(&format!(
        r#"<definedName name="Rate" comment="metadata" customMenu="menu">1</definedName><definedName name="Rate" localSheetId="0">2</definedName>{untouched}"#
    ));
    let mut book = Workbook::open(&source).unwrap();
    book.apply_ops(
        vec![
            set_name("Before", "4", None, None),
            set_name("rate", "5", None, Some(true)),
            Op::DeleteDefinedName {
                name: "RATE".into(),
                scope: Some(SheetId(0)),
            },
            set_name("After", "6", None, None),
        ],
        CalculationOptions::default(),
    )
    .unwrap();
    let xml = saved_workbook_xml(&mut book);
    assert!(xml.contains(untouched), "{xml}");
    assert!(xml.contains("comment=\"metadata\""));
    assert!(xml.contains("customMenu=\"menu\""));
    assert_eq!(book.model().defined_names.len(), 4);
    assert!(book.model().defined_names[0].hidden);
    book.apply_ops(
        vec![set_name("Rate", "5", None, None)],
        CalculationOptions::default(),
    )
    .unwrap();
    assert!(book.model().defined_names[0].hidden);
    book.apply_ops(
        vec![set_name("Rate", "5", None, Some(false))],
        CalculationOptions::default(),
    )
    .unwrap();
    assert!(!book.model().defined_names[0].hidden);
    let deletes = book
        .model()
        .defined_names
        .iter()
        .map(|name| Op::DeleteDefinedName {
            name: name.name.clone(),
            scope: name.local_sheet,
        })
        .collect();
    book.apply_ops(deletes, CalculationOptions::default())
        .unwrap();
    assert!(!saved_workbook_xml(&mut book).contains("<definedNames"));
    book.undo(CalculationOptions::default()).unwrap();
    assert_eq!(book.model().defined_names.len(), 4);
    book.redo(CalculationOptions::default()).unwrap();
    assert!(book.model().defined_names.is_empty());
}

#[test]
fn defined_name_validation_and_failed_batches_leave_state_unchanged() {
    let mut book = Workbook::open(&reference_operator_names_fixture(
        r#"<definedName name="Imported">SUM(@Data!A1)</definedName>"#,
    ))
    .unwrap();
    for name in [
        "",
        "1name",
        "a b",
        "A1",
        "XFD1048576",
        "R1C1",
        "r",
        "C",
        "a-b",
        "_xlnm.Unknown",
        "_xlnm.Print_Area",
    ] {
        let before = book.save().unwrap();
        assert!(
            book.apply_ops(
                vec![
                    set_name("Valid", "1", None, None),
                    set_name(name, "2", None, None)
                ],
                CalculationOptions::default()
            )
            .is_err(),
            "{name}"
        );
        assert_eq!(book.save().unwrap(), before);
    }
    for formula in ["", "=1", "1+", "\u{0001}"] {
        assert!(
            book.apply_ops(
                vec![set_name("Valid", formula, None, None)],
                CalculationOptions::default()
            )
            .is_err()
        );
    }
    assert!(
        book.apply_ops(
            vec![set_name("Valid", "1", Some(SheetId(9)), None)],
            CalculationOptions::default()
        )
        .is_err()
    );
    assert!(
        book.apply_ops(
            vec![set_name(&"a".repeat(256), "1", None, None)],
            CalculationOptions::default()
        )
        .is_err()
    );
    book.apply_ops(
        vec![
            set_name("Imported", "SUM(@Data!A1)", None, Some(true)),
            set_name("_xlnm.Print_Area", "Data!$A$1:$B$2", Some(SheetId(0)), None),
        ],
        CalculationOptions::default(),
    )
    .unwrap();
}

#[test]
fn defined_name_edits_recalculate_dependents_and_undo_redo() {
    let mut book = Workbook::open(&reference_operator_names_fixture(
        r#"<definedName name="Rate">2</definedName>"#,
    ))
    .unwrap();
    book.apply_ops(
        vec![Op::SetCell {
            sheet: SheetId(0),
            at: cell("A1"),
            cell: CellState {
                formula: Some("Rate*3".into()),
                ..Default::default()
            },
        }],
        CalculationOptions::default(),
    )
    .unwrap();
    book.apply_ops(
        vec![set_name("Rate", "4", None, None)],
        CalculationOptions::default(),
    )
    .unwrap();
    assert_eq!(
        book.model().sheets[0].cell(cell("A1")).unwrap().value,
        CellValue::Number { value: 12.0 }
    );
    book.undo(CalculationOptions::default()).unwrap();
    assert_eq!(
        book.model().sheets[0].cell(cell("A1")).unwrap().value,
        CellValue::Number { value: 6.0 }
    );
    book.redo(CalculationOptions::default()).unwrap();
    assert_eq!(
        book.model().sheets[0].cell(cell("A1")).unwrap().value,
        CellValue::Number { value: 12.0 }
    );
}

#[test]
fn defined_name_edits_refuse_an_ambiguous_source() {
    let source = reference_operator_names_fixture(
        r#"<definedName name="Rate">1</definedName><definedName name="RATE">2</definedName>"#,
    );
    let mut book = Workbook::open(&source).unwrap();
    let before = book.save().unwrap();
    assert!(
        book.apply_ops(
            vec![set_name("Other", "3", None, None)],
            CalculationOptions::default()
        )
        .is_err()
    );
    assert_eq!(book.save().unwrap(), before);
    for (op, reason) in [
        (
            set_name("Other", "3", None, None),
            "ambiguous defined name source layout",
        ),
        (
            Op::DeleteDefinedName {
                name: "Rate".into(),
                scope: None,
            },
            "ambiguous defined name in this scope",
        ),
    ] {
        let mut book = Workbook::open_collaborative(&source, 101).unwrap();
        let state = book.encode_state_as_update_v1();
        let failure = book
            .apply_ops(vec![op], CalculationOptions::default())
            .unwrap_err()
            .to_string();
        assert!(failure.contains(reason), "{failure}");
        assert_eq!(book.encode_state_as_update_v1(), state);
    }
}

#[test]
fn restored_workbooks_recalculate_currency_text_on_the_first_evidence_edit() {
    use betteroffice_xlsx::{SnapshotBudget, WorkbookSnapshotBuilder, WorkbookSnapshotEncoder};
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Sheet1");
    for (address, formula) in [("A1", "\"$12\"+0"), ("B1", "A1+1")] {
        sheet.set_cell(
            cell(address),
            Cell {
                formula: Some(formula.into()),
                ..Cell::default()
            },
        );
    }
    model.sheets.push(sheet);
    let mut built = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    built.recalculate_all(options);
    let mut workbook = Workbook::open(&built.save().unwrap()).unwrap();
    assert_eq!(
        workbook.model().sheets[0].cell(cell("A1")).unwrap().value,
        CellValue::Error {
            value: ErrorValue::Value
        }
    );
    let budget = SnapshotBudget::new(8, 65536).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&workbook, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(&workbook).unwrap() {
        builder.push(&chunk).unwrap();
    }
    while !builder.advance(budget).unwrap().is_ready() {}
    let (mut restored, _) = builder.finish().unwrap().into_parts();
    // "$5" infers a currency format on D1, the first currency evidence
    for book in [&mut workbook, &mut restored] {
        book.edit_cell(SheetId(0), cell("D1"), "$5", options)
            .unwrap();
        assert_eq!(
            book.model().sheets[0].cell(cell("A1")).unwrap().value,
            CellValue::Number { value: 12.0 }
        );
        assert_eq!(
            book.model().sheets[0].cell(cell("B1")).unwrap().value,
            CellValue::Number { value: 13.0 }
        );
    }
}

#[test]
fn unrelated_currency_format_edits_refresh_formula_results() {
    let mut model = WorkbookModel::default();
    model.styles.cell_xfs = vec![
        xlsx_model::Xf::default(),
        xlsx_model::Xf {
            num_fmt_id: Some(7),
            ..Default::default()
        },
    ];
    let mut sheet = Sheet::new("Sheet1");
    for (address, formula) in [
        ("A1", "\"$12\"+0"),
        ("B1", "A1+1"),
        ("A2", "\"£12\"+0"),
        ("B2", "A2+1"),
    ] {
        sheet.set_cell(
            cell(address),
            Cell {
                formula: Some(formula.into()),
                ..Cell::default()
            },
        );
    }
    sheet.set_cell(
        cell("D1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Default::default()
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    workbook.recalculate_all(options);
    for (style, expected) in [
        (Some(1), CellValue::Number { value: 12.0 }),
        (
            None,
            CellValue::Error {
                value: ErrorValue::Value,
            },
        ),
    ] {
        workbook
            .apply_ops(
                vec![Op::SetCell {
                    sheet: SheetId(0),
                    at: cell("D1"),
                    cell: CellState {
                        value: CellValue::Number { value: 1.0 },
                        style,
                        ..Default::default()
                    },
                }],
                options,
            )
            .unwrap();
        assert_eq!(
            workbook.model().sheets[0].cell(cell("A1")).unwrap().value,
            expected
        );
        let mut fresh = workbook.model().clone();
        xlsx_calc::rebuild_and_recalc_all(&mut fresh, None);
        for address in ["A1", "B1"] {
            assert_eq!(
                workbook.model().sheets[0]
                    .cell(cell(address))
                    .unwrap()
                    .value,
                fresh.sheets[0].cell(cell(address)).unwrap().value
            );
        }
    }
    workbook
        .set_range_number_format(
            SheetId(0),
            CellRange::new(cell("D1"), cell("D1")),
            NumberFormatMutation::Custom {
                pattern: "£0.00".into(),
            },
            options,
        )
        .unwrap();
    assert_eq!(
        workbook.model().sheets[0].cell(cell("A2")).unwrap().value,
        CellValue::Number { value: 12.0 }
    );
    assert_eq!(
        workbook.model().sheets[0].cell(cell("B2")).unwrap().value,
        CellValue::Number { value: 13.0 }
    );
}

#[cfg(feature = "raster")]
#[test]
fn png_used_range_matches_render_sheet() {
    let mut workbook = Workbook::open(&sample_xlsx()).unwrap();
    let target = betteroffice_xlsx::PngTarget::UsedRange { sheet: SheetId(0) };
    for address in ["B1", "D5"] {
        workbook
            .edit_cell(
                SheetId(0),
                cell(address),
                "42",
                CalculationOptions::default(),
            )
            .unwrap();
        for (scale, max_width) in [(1.0, None), (1.5, Some(80))] {
            let options = RenderOptions {
                scale,
                max_width,
                ..Default::default()
            };
            let expected = workbook.render_sheet(SheetId(0), &options).unwrap();
            let actual = workbook.render_png(target.clone(), &options).unwrap();
            assert_eq!(actual, expected);
            if let Some(cap) = max_width {
                assert!(actual.width <= cap);
            }
            let with_range = RenderOptions {
                range: Some(CellRange::new(cell("A1"), cell("A1"))),
                ..options.clone()
            };
            assert_eq!(
                workbook.render_png(target.clone(), &with_range).unwrap(),
                expected
            );
        }
    }
}

#[cfg(feature = "raster")]
#[test]
fn png_used_range_matches_render_sheet_for_an_empty_sheet() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    for (scale, max_width) in [(1.0, None), (1.5, Some(80))] {
        let options = RenderOptions {
            scale,
            max_width,
            ..Default::default()
        };
        let expected = workbook.render_sheet(SheetId(1), &options);
        let actual = workbook.render_png(
            betteroffice_xlsx::PngTarget::UsedRange { sheet: SheetId(1) },
            &options,
        );
        assert_eq!(
            actual.map_err(|error| format!("{error:?}")),
            expected.map_err(|error| format!("{error:?}"))
        );
    }
}

#[cfg(feature = "raster")]
#[test]
fn png_dimension_caps_hold_at_fractional_scales() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    for (scale, cap) in [(1.2, 52), (3.0, 10), (1.7, 33)] {
        let options = RenderOptions {
            scale,
            max_width: Some(cap),
            max_height: Some(cap),
            ..Default::default()
        };
        for target in [
            betteroffice_xlsx::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: Viewport {
                    x: 0.0,
                    y: 0.0,
                    width: 200.0,
                    height: 100.0,
                },
            },
            betteroffice_xlsx::PngTarget::Range {
                sheet: SheetId(0),
                range: CellRange::parse_a1("A1:D12").unwrap(),
            },
        ] {
            let rendered = workbook.render_png(target, &options).unwrap();
            assert!(
                rendered.width <= cap && rendered.height <= cap,
                "{scale} {cap}: {}x{}",
                rendered.width,
                rendered.height
            );
            let decoded = image_size(&rendered.bytes);
            assert!(
                decoded.0 <= cap && decoded.1 <= cap,
                "{scale} {cap}: decoded {decoded:?}"
            );
        }
    }
}

#[cfg(feature = "raster")]
#[test]
fn png_caps_do_not_hide_an_invalid_viewport() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    let options = RenderOptions {
        max_width: Some(40),
        max_height: Some(40),
        ..Default::default()
    };
    for viewport in [
        Viewport {
            x: 0.0,
            y: 0.0,
            width: f32::NAN,
            height: 64.0,
        },
        Viewport {
            x: 0.0,
            y: 0.0,
            width: f32::INFINITY,
            height: 64.0,
        },
        Viewport {
            x: 3e38,
            y: 0.0,
            width: 3e38,
            height: 64.0,
        },
    ] {
        let error = workbook
            .render_png(
                betteroffice_xlsx::PngTarget::Viewport {
                    sheet: SheetId(0),
                    viewport,
                },
                &options,
            )
            .unwrap_err();
        assert!(
            matches!(error, betteroffice_xlsx::Error::InvalidViewport),
            "{error:?}"
        );
    }
}

#[cfg(feature = "raster")]
#[test]
fn png_dimension_caps_apply_to_both_target_forms() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    let options = RenderOptions {
        max_width: Some(40),
        max_height: Some(30),
        ..Default::default()
    };
    for target in [
        betteroffice_xlsx::PngTarget::Viewport {
            sheet: SheetId(0),
            viewport: Viewport {
                x: 0.0,
                y: 0.0,
                width: 128.0,
                height: 64.0,
            },
        },
        betteroffice_xlsx::PngTarget::Range {
            sheet: SheetId(0),
            range: CellRange::parse_a1("A1:D12").unwrap(),
        },
    ] {
        let rendered = workbook.render_png(target, &options).unwrap();
        assert_eq!((rendered.width, rendered.height), (40, 30));
    }
}

#[cfg(feature = "raster")]
#[test]
fn png_targets_validate_sheets_and_scale_all_forms() {
    let workbook = Workbook::open(&sample_xlsx()).unwrap();
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 128.0,
        height: 64.0,
    };
    let range = CellRange::parse_a1("A1:B2").unwrap();
    for target in [
        betteroffice_xlsx::PngTarget::Viewport {
            sheet: SheetId(0),
            viewport,
        },
        betteroffice_xlsx::PngTarget::Range {
            sheet: SheetId(0),
            range,
        },
        betteroffice_xlsx::PngTarget::UsedRange { sheet: SheetId(0) },
    ] {
        let first = workbook
            .render_png(target.clone(), &RenderOptions::default())
            .unwrap();
        let second = workbook
            .render_png(
                target,
                &RenderOptions {
                    scale: 2.0,
                    ..Default::default()
                },
            )
            .unwrap();
        assert!(second.width.abs_diff(first.width * 2) <= 1);
        assert!(second.height.abs_diff(first.height * 2) <= 1);
        assert_eq!(
            u32::from_be_bytes(second.bytes[16..20].try_into().unwrap()),
            second.width
        );
        assert_eq!(
            u32::from_be_bytes(second.bytes[20..24].try_into().unwrap()),
            second.height
        );
    }
    for target in [
        betteroffice_xlsx::PngTarget::Viewport {
            sheet: SheetId(u32::MAX),
            viewport,
        },
        betteroffice_xlsx::PngTarget::Range {
            sheet: SheetId(u32::MAX),
            range,
        },
        betteroffice_xlsx::PngTarget::UsedRange {
            sheet: SheetId(u32::MAX),
        },
    ] {
        assert!(matches!(
            workbook.render_png(target, &RenderOptions::default()),
            Err(Error::SheetOutOfRange(_))
        ));
    }
}

/// A row that holds an array formula and nothing else is a permitted move, but
/// the recalculation that follows evaluates `SEQUENCE(ROW())` at its new row
/// and grows the relocated rectangle past the moved run. Undo has to put that
/// array back where it was rather than mirror the grown rectangle: the mirror
/// no longer fits the run it would tear.
#[cfg(feature = "unstable-track-moves")]
#[test]
fn a_row_move_that_recalculation_grows_undoes_and_redoes() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Sheet1");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            formula: Some("SEQUENCE(ROW())".into()),
            ..Cell::default()
        },
    );
    sheet.set_array_formula(cell("A1"), CellRange::new(cell("A1"), cell("A1")));
    for (at, value) in [("A2", 2.0), ("A3", 3.0), ("A6", 6.0)] {
        sheet.set_cell(
            cell(at),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    let base = workbook.model().clone();

    workbook
        .apply_ops(
            vec![Op::MoveRows {
                sheet: SheetId(0),
                row: 0,
                count: 1,
                before: 3,
            }],
            options,
        )
        .unwrap();
    let moved = &workbook.model().sheets[0];
    assert_eq!(
        moved.array_formula(cell("A3")),
        Some(CellRange::parse_a1("A3:A5").unwrap()),
        "recalculation grows the relocated array"
    );
    assert_eq!(
        moved.cell(cell("A4")).map(|cell| cell.value.clone()),
        Some(CellValue::Number { value: 2.0 })
    );

    workbook
        .undo(options)
        .expect("undo must not be refused by the rectangle recalculation grew");
    assert_eq!(
        workbook.model(),
        &base,
        "undo restores the pre-move workbook, including the retired spill cells"
    );

    workbook.redo(options).unwrap();
    let redone = &workbook.model().sheets[0];
    assert_eq!(
        redone.array_formula(cell("A3")),
        Some(CellRange::parse_a1("A3:A5").unwrap())
    );
    assert_eq!(
        redone.cell(cell("A4")).map(|cell| cell.value.clone()),
        Some(CellValue::Number { value: 2.0 })
    );
}

/// The mirror image: the moved run passes *over* the array, so the array sits
/// in the tracks the move shifts rather than in the run itself. Recalculation
/// grows the relocated rectangle after the move was recorded, and the inverse
/// mirror's run does not carry the grown anchor. The inverse has to clip the
/// rectangle back to the extent the move left before the mirror, or undo is
/// refused as if a user had tried to tear the array.
#[cfg(feature = "unstable-track-moves")]
#[test]
fn a_row_move_stepping_over_a_grown_array_undoes_and_redoes() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Sheet1");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            formula: Some("SEQUENCE(2*ROW()-1)".into()),
            ..Cell::default()
        },
    );
    sheet.set_array_formula(cell("A1"), CellRange::new(cell("A1"), cell("A1")));
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    let base = workbook.model().clone();

    workbook
        .apply_ops(
            vec![Op::MoveRows {
                sheet: SheetId(0),
                row: 2,
                count: 1,
                before: 0,
            }],
            options,
        )
        .unwrap();
    let moved = &workbook.model().sheets[0];
    assert_eq!(
        moved.array_formula(cell("A2")),
        Some(CellRange::parse_a1("A2:A4").unwrap()),
        "recalculation grows the array now in the stepped-over row"
    );
    assert_eq!(
        moved.cell(cell("A4")).map(|cell| cell.value.clone()),
        Some(CellValue::Number { value: 3.0 })
    );

    workbook
        .undo(options)
        .expect("undo must clip the grown rectangle before its mirror");
    assert_eq!(
        workbook.model(),
        &base,
        "undo restores the pre-move workbook and leaves no array at the old anchor"
    );

    workbook.redo(options).unwrap();
    let redone = &workbook.model().sheets[0];
    assert_eq!(
        redone.array_formula(cell("A2")),
        Some(CellRange::parse_a1("A2:A4").unwrap())
    );
    assert_eq!(
        redone.cell(cell("A4")).map(|cell| cell.value.clone()),
        Some(CellValue::Number { value: 3.0 })
    );
}

/// A move may be submitted with `before` naming the gap after the last track
/// (dropping past XFD, or the mirror of a move to the front). The apply layer
/// reads that as the terminal insertion gap, so validation must too.
#[cfg(feature = "unstable-track-moves")]
#[test]
fn a_move_to_the_terminal_gap_applies_and_undoes() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Sheet1");
    for (at, value) in [("A1", 1.0), ("B3", 2.0)] {
        sheet.set_cell(
            cell(at),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    let base = workbook.model().clone();

    workbook
        .apply_ops(
            vec![Op::MoveRows {
                sheet: SheetId(0),
                row: 0,
                count: 1,
                before: MAX_ROWS,
            }],
            options,
        )
        .expect("the gap after the last row is a legal move destination");
    assert_eq!(
        workbook.model().sheets[0]
            .cell(CellRef::new(MAX_ROWS - 1, 0))
            .map(|cell| cell.value.clone()),
        Some(CellValue::Number { value: 1.0 }),
        "the row lands last"
    );
    workbook.undo(options).unwrap();
    assert_eq!(workbook.model(), &base, "the terminal move undoes");

    workbook
        .apply_ops(
            vec![Op::MoveCols {
                sheet: SheetId(0),
                col: 1,
                count: 1,
                before: MAX_COLS,
            }],
            options,
        )
        .expect("the gap after the last column is a legal move destination");
    assert_eq!(
        workbook.model().sheets[0]
            .cell(CellRef::new(2, MAX_COLS - 1))
            .map(|cell| cell.value.clone()),
        Some(CellValue::Number { value: 2.0 }),
        "the column lands last"
    );
    workbook.undo(options).unwrap();
    assert_eq!(workbook.model(), &base, "the terminal column move undoes");
}

#[cfg(not(feature = "unstable-track-moves"))]
#[test]
fn a_batch_holding_a_track_move_is_refused_whole() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Sheet1");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    let base = workbook.model().clone();
    let probe = Op::SetCell {
        sheet: SheetId(0),
        at: cell("C1"),
        cell: CellState {
            value: CellValue::Number { value: 7.0 },
            ..CellState::default()
        },
    };
    for track_move in [
        Op::MoveCols {
            sheet: SheetId(0),
            col: 0,
            count: 1,
            before: 2,
        },
        Op::MoveRows {
            sheet: SheetId(0),
            row: 0,
            count: 1,
            before: 2,
        },
    ] {
        let ops = vec![probe.clone(), track_move];
        for error in [
            workbook.apply_ops(ops.clone(), options).unwrap_err(),
            workbook
                .apply_ops_profiled(ops, options, &mut || 0.0)
                .unwrap_err(),
        ] {
            assert!(matches!(error, Error::Operation(_)));
            assert_eq!(
                error.to_string(),
                "cannot move sheet 0 tracks: moving rows or columns is not supported yet"
            );
        }
        assert_eq!(workbook.model(), &base);
        assert!(!workbook.undo(options).unwrap().applied);
    }
}

#[cfg(not(feature = "unstable-track-visibility"))]
#[test]
fn a_batch_holding_a_visibility_range_is_refused_whole() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Sheet1");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    let options = CalculationOptions::default();
    let base = workbook.model().clone();
    let probe = Op::SetCell {
        sheet: SheetId(0),
        at: cell("C1"),
        cell: CellState {
            value: CellValue::Number { value: 7.0 },
            ..CellState::default()
        },
    };
    for range in [
        Op::SetColsVisibility {
            sheet: SheetId(0),
            col: 0,
            count: 2,
            hidden: true,
        },
        Op::SetRowsVisibility {
            sheet: SheetId(0),
            row: 0,
            count: 2,
            hidden: true,
        },
    ] {
        let ops = vec![probe.clone(), range];
        for error in [
            workbook.apply_ops(ops.clone(), options).unwrap_err(),
            workbook
                .apply_ops_profiled(ops, options, &mut || 0.0)
                .unwrap_err(),
        ] {
            assert!(matches!(error, Error::Operation(_)));
            assert_eq!(
                error.to_string(),
                "cannot hide or unhide sheet 0 tracks: hiding or unhiding rows or columns is not supported yet"
            );
        }
        assert_eq!(workbook.model(), &base);
        assert!(!workbook.undo(options).unwrap().applied);
    }
}

fn synthetic_print_parts(
    normal_family: &str,
    normal_size_pt: f64,
    sheet_xml: &str,
) -> Vec<(String, Vec<u8>)> {
    let styles = format!(
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="{normal_size_pt}"/><name val="{normal_family}"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
    );
    vec![
        (
            "xl/workbook.xml".to_owned(),
            br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec(),
        ),
        (
            "xl/_rels/workbook.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/styles.xml".to_owned(), styles.into_bytes()),
        ("xl/worksheets/sheet1.xml".to_owned(), sheet_xml.as_bytes().to_vec()),
    ]
}

fn calibri_print_metrics() -> betteroffice_xlsx::PrintMetrics {
    betteroffice_xlsx::PrintMetrics {
        dpi: 72.0,
        max_digit_width: 6.0,
        default_row_height_pt: 12.75,
        default_column_width: None,
        font_size_pt: 11.0,
        font_family: "Calibri".into(),
        font_ascent: 10.0,
        font_descent: 3.0,
    }
}

fn assert_synthetic_print_heights(parts: &[(String, Vec<u8>)], expected: &[(&str, f64)]) {
    let metrics = betteroffice_xlsx::PrintMetrics {
        default_row_height_pt: 12.0,
        ..calibri_print_metrics()
    };
    assert_synthetic_print_heights_with_metrics(parts, &metrics, expected);
}

fn assert_synthetic_print_heights_with_metrics(
    parts: &[(String, Vec<u8>)],
    metrics: &betteroffice_xlsx::PrintMetrics,
    expected: &[(&str, f64)],
) {
    let workbook = Workbook::open(&ooxml_opc::rezip_parts(parts).unwrap()).unwrap();
    for &(address, points) in expected {
        let list = workbook
            .print_display_list(
                SheetId(0),
                CellRange::parse_a1(address).unwrap(),
                metrics,
                false,
            )
            .unwrap();
        let expected = xlsx_render::geometry::row_pt_to_px(points);
        assert!(
            (list.height - expected).abs() < 0.01,
            "{address}: expected {expected}px ({points}pt), got {}px",
            list.height
        );
    }
}

fn sheet_with_print_heights(sheet_pr: &str, page_setup: &str) -> String {
    format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{sheet_pr}<sheetFormatPr defaultRowHeight="12"/><sheetData><row r="1" ht="99.95" customHeight="1"/></sheetData>{page_setup}</worksheet>"#
    )
}

#[test]
fn print_keeps_row_heights_without_a_normal_style() {
    for (family, size, declared) in [("Calibri", 11.0, 12.0), ("Arial", 10.0, 15.0)] {
        let xml = sheet_with_print_heights("", "").replace(
            r#"defaultRowHeight="12""#,
            &format!(r#"defaultRowHeight="{declared}""#),
        );
        let mut parts = synthetic_print_parts(family, f64::from(size), &xml);
        let (_, styles) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/styles.xml")
            .unwrap();
        *styles = String::from_utf8(std::mem::take(styles))
            .unwrap()
            .replace(r#"<cellStyle name="Normal" xfId="0" builtinId="0"/>"#, "")
            .into_bytes();
        let metrics = betteroffice_xlsx::PrintMetrics {
            default_row_height_pt: declared,
            font_size_pt: size,
            font_family: family.into(),
            ..calibri_print_metrics()
        };
        assert_synthetic_print_heights_with_metrics(
            &parts,
            &metrics,
            &[("A1", 99.0), ("A2", f64::from(declared))],
        );
    }
}

#[test]
fn print_keeps_row_heights_without_a_styles_part() {
    let mut parts = synthetic_print_parts("Calibri", 11.0, &sheet_with_print_heights("", ""));
    parts.retain(|(path, _)| path != "xl/styles.xml");
    let (_, rels) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/_rels/workbook.xml.rels")
        .unwrap();
    *rels = String::from_utf8(std::mem::take(rels))
        .unwrap()
        .replace(
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
            "",
        )
        .into_bytes();
    assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 12.0)]);
}

#[test]
fn print_keeps_row_heights_with_arial_normal_and_calibri_metrics() {
    let parts = synthetic_print_parts("Arial", 10.0, &sheet_with_print_heights("", ""));
    assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 12.0)]);
}

#[test]
fn print_uses_spreadsheet_namespaces_for_custom_height() {
    let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x="urn:other"><sheetFormatPr defaultRowHeight="12"/><sheetData><row r="1" ht="99.95" x:customHeight="1"/><x:row r="2" ht="99.95" customHeight="1"/></sheetData></worksheet>"#;
    let parts = synthetic_print_parts("Calibri", 11.0, xml);
    assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 99.0)]);

    let xml = r#"<s:worksheet xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main"><s:sheetFormatPr defaultRowHeight="12"/><s:sheetData><s:row r="1" ht="99.95" s:customHeight="1"/></s:sheetData><s:pageSetup scale="100"/></s:worksheet>"#;
    let parts = synthetic_print_parts("Calibri", 11.0, xml);
    assert_synthetic_print_heights(&parts, &[("A1", 93.0), ("A2", 11.0)]);
}

#[test]
fn print_keeps_row_heights_with_duplicate_print_settings() {
    for xml in [
        sheet_with_print_heights("", r#"<pageSetup scale="100"/><pageSetup scale="85"/>"#),
        sheet_with_print_heights(
            r#"<sheetPr><pageSetUpPr fitToPage="0"/></sheetPr><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>"#,
            "",
        ),
        sheet_with_print_heights(
            r#"<sheetPr><pageSetUpPr fitToPage="0"/><pageSetUpPr fitToPage="1"/></sheetPr>"#,
            "",
        ),
    ] {
        let parts = synthetic_print_parts("Calibri", 11.0, &xml);
        assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 12.0)]);
    }
}

#[test]
fn print_keeps_row_heights_with_alternate_print_settings() {
    let xml = sheet_with_print_heights(
        "",
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><mc:Choice Requires="x"><x:pageSetup scale="85"/></mc:Choice><mc:Fallback><x:pageSetup scale="85"/></mc:Fallback></mc:AlternateContent>"#,
    );
    let strict = xml.replacen(
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "http://purl.oclc.org/ooxml/spreadsheetml/main",
        1,
    );
    for xml in [xml, strict] {
        let parts = synthetic_print_parts("Calibri", 11.0, &xml);
        assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 12.0)]);
    }
}

#[test]
fn print_keeps_row_heights_with_external_or_unresolved_relationships() {
    let xml = sheet_with_print_heights("", "");
    let mut parts = synthetic_print_parts("Calibri", 11.0, &xml);
    parts.push(("xl/worksheets/linked.xml".into(), xml.into_bytes()));
    parts.push((
        "xl/theme/print.xml".into(),
        br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#.to_vec(),
    ));
    let (_, styles) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/styles.xml")
        .unwrap();
    *styles = String::from_utf8(std::mem::take(styles))
        .unwrap()
        .replace("</font>", r#"<scheme val="minor"/></font>"#)
        .into_bytes();
    let rels_template = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/linked.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/print.xml"/></Relationships>"#;
    for (from, to) in [
        (
            r#" Target="worksheets/linked.xml""#,
            r#" Target="worksheets/linked.xml" TargetMode="External""#,
        ),
        (
            r#" Target="styles.xml""#,
            r#" Target="styles.xml" TargetMode="External""#,
        ),
        (
            r#" Target="theme/print.xml""#,
            r#" Target="theme/print.xml" TargetMode="External""#,
        ),
        (r#" Target="styles.xml""#, ""),
    ] {
        let (_, rels) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/_rels/workbook.xml.rels")
            .unwrap();
        *rels = rels_template.replace(from, to).into_bytes();
        assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 12.0)]);
    }
}

#[test]
fn print_keeps_row_heights_when_any_target_mode_is_external() {
    let mut parts = synthetic_print_parts("Calibri", 11.0, &sheet_with_print_heights("", ""));
    let (_, rels) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/_rels/workbook.xml.rels")
        .unwrap();
    *rels = String::from_utf8(std::mem::take(rels))
        .unwrap()
        .replace(
            r#"<Relationships xmlns="#,
            r#"<Relationships xmlns:x="urn:other" xmlns="#,
        )
        .replace(
            r#" Target="styles.xml""#,
            r#" Target="styles.xml" x:TargetMode="Internal" TargetMode="External""#,
        )
        .into_bytes();
    assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 12.0)]);
}

#[test]
fn print_keeps_a_default_row_that_would_shrink_below_a_point() {
    let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="0.5"/><sheetData><row r="2" ht="15"><c r="A2"><v>1</v></c></row></sheetData></worksheet>"#;
    let metrics = calibri_print_metrics();
    let height = |family: &str| {
        let parts = synthetic_print_parts(family, 11.0, xml);
        Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap())
            .unwrap()
            .print_display_list(
                SheetId(0),
                CellRange::parse_a1("A1:A2").unwrap(),
                &metrics,
                false,
            )
            .unwrap()
            .height
    };
    assert_eq!(height("Calibri"), height("Arial"));
}

#[test]
fn print_keeps_default_rows_when_only_the_caller_supplies_a_low_height() {
    for sheet_format in [r#"<sheetFormatPr defaultRowHeight="15"/>"#, ""] {
        let xml = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{sheet_format}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
        );
        let parts = synthetic_print_parts("Calibri", 11.0, &xml);
        assert_synthetic_print_heights(&parts, &[("A1", 12.0), ("A2", 12.0)]);
    }
}

#[test]
fn print_preserves_custom_rows_when_shrinking_would_collapse_the_viewport() {
    let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1" ht="0.5" customHeight="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
    let parts = synthetic_print_parts("Calibri", 11.0, xml);
    let metrics = betteroffice_xlsx::PrintMetrics {
        dpi: 144.0,
        ..calibri_print_metrics()
    };
    assert_synthetic_print_heights_with_metrics(&parts, &metrics, &[("A1", 0.5)]);

    let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1048576" ht="2" customHeight="1"/></sheetData></worksheet>"#;
    let parts = synthetic_print_parts("Calibri", 11.0, xml);
    let metrics = betteroffice_xlsx::PrintMetrics {
        default_row_height_pt: 36.0,
        ..calibri_print_metrics()
    };
    assert_synthetic_print_heights_with_metrics(&parts, &metrics, &[("A1048576", 3.0)]);
}

#[test]
fn print_display_list_shrinks_custom_rows_only_at_default_scale_with_calibri_normal() {
    let print = |case: &str, parts: &[(String, Vec<u8>)], expected| {
        let workbook = Workbook::open(&ooxml_opc::rezip_parts(parts).unwrap()).unwrap();
        let list = workbook
            .print_display_list(
                SheetId(0),
                CellRange::parse_a1("A1").unwrap(),
                &calibri_print_metrics(),
                false,
            )
            .unwrap();
        let expected_height = xlsx_render::geometry::row_pt_to_px(expected);
        assert!(
            (list.height - expected_height).abs() < 0.01,
            "{case}: expected {expected_height}px, got {}px",
            list.height
        );
    };
    let sheet = |sheet_pr: &str, page_setup: &str| {
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{sheet_pr}<sheetFormatPr defaultRowHeight="12.75"/><sheetData><row r="1" ht="99.95" customHeight="1"/></sheetData>{page_setup}</worksheet>"#
        )
    };
    for (scale, expected) in [
        (None, 93.0),
        (Some(" 85 "), 99.0),
        (Some(" 100 "), 93.0),
        (Some("bad"), 99.0),
    ] {
        let setup = scale.map(|scale| format!(r#"<pageSetup scale="{scale}"/>"#));
        let xml = sheet("", setup.as_deref().unwrap_or(""));
        let parts = synthetic_print_parts("Calibri", 11.0, &xml);
        print(scale.unwrap_or("absent scale"), &parts, expected);
    }
    for (fit, expected) in [("0", 93.0), ("1", 99.0), ("true", 99.0)] {
        let xml = format!(r#"<sheetPr><pageSetUpPr fitToPage="{fit}"/></sheetPr>"#);
        let parts = synthetic_print_parts("Calibri", 11.0, &sheet(&xml, ""));
        print(fit, &parts, expected);
    }
    let xml = sheet("", "");
    for (name, size) in [("Arial", 11.0), ("Calibri", 12.0), ("calibri", 11.0)] {
        print(name, &synthetic_print_parts(name, size, &xml), 99.0);
    }
    for (from, to) in [
        (r#"<cellStyle name="Normal" xfId="0" builtinId="0"/>"#, ""),
        (r#" builtinId="0""#, ""),
        (r#"fontId="1""#, r#"fontId="2""#),
        (r#"xfId="0" builtinId="0""#, r#"xfId="1" builtinId="0""#),
    ] {
        let mut parts = synthetic_print_parts("Calibri", 11.0, &xml);
        let (_, styles) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/styles.xml")
            .unwrap();
        *styles = String::from_utf8(std::mem::take(styles))
            .unwrap()
            .replace(from, to)
            .into_bytes();
        print(from, &parts, 99.0);
    }
    for (theme_face, expected) in [("Arial", 99.0), ("Calibri", 93.0)] {
        let mut parts = synthetic_print_parts("Calibri", 11.0, &xml);
        let (_, styles) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/styles.xml")
            .unwrap();
        *styles = String::from_utf8(std::mem::take(styles))
            .unwrap()
            .replace("</font>", r#"<scheme val="minor"/></font>"#)
            .into_bytes();
        parts.push((
            "xl/theme/theme1.xml".into(),
            format!(
                r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="{theme_face}"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#
            )
            .into_bytes(),
        ));
        print(theme_face, &parts, expected);
    }
}

#[test]
fn print_follows_reordered_source_sheets() {
    let sheet = |scale| {
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1" ht="99.95" customHeight="1"/></sheetData><pageSetup scale="{scale}"/></worksheet>"#
        )
    };
    let mut parts = synthetic_print_parts("Calibri", 11.0, &sheet(85));
    for (path, bytes) in &mut parts {
        let (before, second) = match path.as_str() {
            "xl/workbook.xml" => (
                "</sheets>",
                r#"<sheet name="Unscaled" sheetId="2" r:id="rId3"/>"#,
            ),
            "xl/_rels/workbook.xml.rels" => (
                "</Relationships>",
                r#"<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>"#,
            ),
            _ => continue,
        };
        *bytes = String::from_utf8(std::mem::take(bytes))
            .unwrap()
            .replace(before, &format!("{second}{before}"))
            .into_bytes();
    }
    parts.push(("xl/worksheets/sheet2.xml".into(), sheet(100).into_bytes()));
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    assert!(
        workbook
            .apply_ops(
                vec![Op::MoveSheet { from: 0, to: 1 }],
                CalculationOptions::default(),
            )
            .unwrap()
            .applied
    );
    assert_eq!(workbook.sheet_id("Unscaled"), Some(SheetId(0)));
    assert_eq!(workbook.sheet_id("Data"), Some(SheetId(1)));
    for (index, points) in [(0, 93.0), (1, 99.0)] {
        let list = workbook
            .print_display_list(
                SheetId(index),
                CellRange::parse_a1("A1").unwrap(),
                &calibri_print_metrics(),
                false,
            )
            .unwrap();
        assert_eq!(list.height, xlsx_render::geometry::row_pt_to_px(points));
    }
}

#[test]
fn print_display_list_refits_high_unpinned_arial_10_defaults() {
    for (family, size, declared, format_attrs, sheet_pr, page_setup, expected) in [
        ("Arial", 10.0, 15.0, "", "", "", 13.0),
        ("Arial", 10.0, 15.0, r#" customHeight="1""#, "", "", 15.0),
        (
            "Arial",
            10.0,
            15.0,
            "",
            "",
            r#"<pageSetup scale="75"/>"#,
            13.0,
        ),
        (
            "Arial",
            10.0,
            15.0,
            "",
            r#"<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>"#,
            "",
            13.0,
        ),
        ("Arial", 10.0, 11.25, "", "", "", 11.0),
        ("Arial", 10.0, 12.0, "", "", "", 13.0),
        ("Arial", 10.0, 13.5, "", "", "", 13.0),
        ("Arial", 11.0, 16.5, "", "", "", 16.0),
        ("Verdana", 10.0, 15.0, "", "", "", 15.0),
        ("Calibri", 11.0, 16.5, "", "", "", 16.0),
    ] {
        let xml = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{sheet_pr}<sheetFormatPr defaultRowHeight="{declared}"{format_attrs}/><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2" ht="20.75" customHeight="1"/></sheetData>{page_setup}</worksheet>"#
        );
        let mut parts = synthetic_print_parts(family, f64::from(size), &xml);
        let (_, styles) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/styles.xml")
            .unwrap();
        *styles = String::from_utf8(std::mem::take(styles))
            .unwrap()
            .replace(r#"fontId="0""#, r#"fontId="1""#)
            .into_bytes();
        let metrics = betteroffice_xlsx::PrintMetrics {
            default_row_height_pt: declared,
            font_size_pt: size,
            font_family: family.into(),
            ..calibri_print_metrics()
        };
        let stored = if family == "Calibri" { 19.0 } else { 20.0 };
        assert_synthetic_print_heights_with_metrics(
            &parts,
            &metrics,
            &[("A1", expected), ("A2", stored), ("A3", expected)],
        );
    }
}

fn synthetic_arial_print_parts(
    sheet_xml: &str,
    larger_family: &str,
    larger_size_pt: f64,
) -> Vec<(String, Vec<u8>)> {
    let mut parts = synthetic_print_parts("Arial", 10.0, sheet_xml);
    let (_, styles) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/styles.xml")
        .unwrap();
    *styles = String::from_utf8(std::mem::take(styles))
        .unwrap()
        .replace(
            r#"<font><sz val="11"/><name val="Calibri"/></font>"#,
            &format!(r#"<font><sz val="{larger_size_pt}"/><name val="{larger_family}"/></font>"#),
        )
        .replace(
            concat!(
                r#"<cellXfs count="1">"#,
                r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
                "</cellXfs>",
            ),
            concat!(
                r#"<cellXfs count="2">"#,
                r#"<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>"#,
                r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
                "</cellXfs>",
            ),
        )
        .into_bytes();
    parts
}

#[test]
fn print_display_list_refits_high_arial_defaults_with_fit_to_page_or_scale() {
    let metrics = betteroffice_xlsx::PrintMetrics {
        dpi: 96.0,
        default_row_height_pt: 16.0,
        font_size_pt: 10.0,
        font_family: "Arial".into(),
        ..calibri_print_metrics()
    };
    for (sheet_pr, scale) in [
        (r#"<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>"#, 50),
        ("", 68),
    ] {
        for (style, expected) in [(0, 12.75), (1, 15.75)] {
            let xml = format!(
                r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                    {sheet_pr}<sheetFormatPr defaultRowHeight="16"/><sheetData>
                        <row r="1"><c r="A1" t="inlineStr"><is><t>Normal</t></is></c></row>
                        <row r="2"><c r="A2" s="{style}" t="inlineStr"><is><t>Text</t></is></c></row>
                    </sheetData><pageSetup scale="{scale}"/>
                </worksheet>"#,
            );
            let parts = synthetic_arial_print_parts(&xml, "Arial", 12.0);
            assert_synthetic_print_heights_with_metrics(
                &parts,
                &metrics,
                &[("A1", expected), ("A2", expected), ("A3", expected)],
            );
        }
    }
}

#[test]
fn print_display_list_keeps_high_arial_defaults_with_ambiguous_print_settings() {
    let metrics = betteroffice_xlsx::PrintMetrics {
        default_row_height_pt: 16.0,
        font_size_pt: 10.0,
        font_family: "Arial".into(),
        ..calibri_print_metrics()
    };
    for sheet_pr in [
        r#"<sheetPr><pageSetUpPr fitToPage="0"/><pageSetUpPr fitToPage="1"/></sheetPr>"#,
        r#"<sheetPr xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><mc:AlternateContent><mc:Choice Requires="x"><x:pageSetUpPr fitToPage="1"/></mc:Choice><mc:Fallback><pageSetUpPr fitToPage="0"/></mc:Fallback></mc:AlternateContent></sheetPr>"#,
    ] {
        let xml = sheet_with_print_heights(sheet_pr, r#"<pageSetup scale="68"/>"#)
            .replace(r#"defaultRowHeight="12""#, r#"defaultRowHeight="16""#);
        let parts = synthetic_print_parts("Arial", 10.0, &xml);
        assert_synthetic_print_heights_with_metrics(&parts, &metrics, &[("A2", 16.0)]);
    }
}

#[test]
fn print_display_list_keeps_low_calibri_defaults_with_fit_to_page() {
    let xml = sheet_with_print_heights(r#"<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>"#, "");
    let parts = synthetic_print_parts("Calibri", 11.0, &xml);
    assert_synthetic_print_heights(&parts, &[("A1", 99.0), ("A2", 12.0)]);
}

#[test]
fn print_display_list_default_row_heights_with_larger_fonts() {
    let metrics = betteroffice_xlsx::PrintMetrics {
        default_row_height_pt: 15.0,
        font_size_pt: 10.0,
        font_family: "Arial".into(),
        ..calibri_print_metrics()
    };
    for (row_attrs, first_pt, default_pt) in [(r#" ht="20""#, 20.0, 13.0), ("", 15.0, 15.0)] {
        let xml = format!(
            concat!(
                r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
                r#"<sheetFormatPr defaultRowHeight="15"/><sheetData>"#,
                r#"<row r="1"{}><c r="A1" s="1"><v>1</v></c></row>"#,
                r#"<row r="2"/>"#,
                r#"<row r="3"><c r="A3" s="0"><v>1</v></c></row>"#,
                "</sheetData></worksheet>",
            ),
            row_attrs,
        );
        let parts = synthetic_arial_print_parts(&xml, "Calibri", 11.0);
        assert_synthetic_print_heights_with_metrics(
            &parts,
            &metrics,
            &[("A2", default_pt), ("A3", default_pt), ("A1", first_pt)],
        );
    }
}

#[test]
fn print_display_list_does_not_scale_stored_ht_up_when_calibri_default_is_below_natural() {
    let rows: String = (1..=55)
        .map(|r| {
            let ht = if r <= 50 { 13 } else { 15 };
            let cell = format!(r#"<c r="A{r}"><v>{r}</v></c>"#);
            format!(r#"<row r="{r}" ht="{ht}" customHeight="1">{cell}</row>"#)
        })
        .collect();
    let sheet_xml = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="12.75"/><cols><col min="1" max="4" width="10" customWidth="1"/></cols><sheetData>{rows}</sheetData></worksheet>"#
    );
    let parts = synthetic_print_parts("Calibri", 11.0, &sheet_xml);
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let workbook = Workbook::open(&bytes).unwrap();
    let list = workbook
        .print_display_list(
            SheetId(0),
            CellRange::parse_a1("A1:D55").unwrap(),
            &calibri_print_metrics(),
            false,
        )
        .unwrap();
    let expected_height = xlsx_render::geometry::row_pt_to_px(50.0 * 12.0 + 5.0 * 14.0);
    let actual_height = list.height;
    assert!(
        (actual_height - expected_height).abs() < 0.01,
        "expected {expected_height}px (670pt), got {actual_height}px"
    );
    let actual_width = list.width;
    assert!(
        (actual_width - 320.0).abs() < 0.01,
        "expected 320px, got {actual_width}px"
    );
}

#[cfg(feature = "raster")]
fn image_size(png: &[u8]) -> (u32, u32) {
    let header = &png[16..24];
    (
        u32::from_be_bytes(header[0..4].try_into().unwrap()),
        u32::from_be_bytes(header[4..8].try_into().unwrap()),
    )
}
