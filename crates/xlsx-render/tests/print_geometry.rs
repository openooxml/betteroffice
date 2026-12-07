use xlsx_model::styles::{Font, Xf};
use xlsx_model::workbook::{Cell, Sheet};
use xlsx_model::{CellRef, CellValue, SheetId, Stylesheet, Workbook};
use xlsx_render::{GridGeometry, PrintMetrics, RenderError, Viewport};

const PX_PER_PT: f32 = 96.0 / 72.0;

fn metrics(family: &str, size_pt: f32, default_row_height_pt: f32) -> PrintMetrics {
    PrintMetrics {
        dpi: 72.0,
        max_digit_width: 6.0,
        default_row_height_pt,
        default_column_width: None,
        font_size_pt: size_pt,
        font_family: family.into(),
        font_ascent: size_pt * 0.9,
        font_descent: size_pt * 0.2,
    }
}

fn styles(family: &str, sizes: &[f64]) -> Stylesheet {
    let mut styles = Stylesheet::default();
    styles.fonts = sizes
        .iter()
        .map(|&size| Font {
            name: Some(family.into()),
            size_pt: Some(size),
            ..Font::default()
        })
        .collect();
    styles.cell_xfs = (0..sizes.len())
        .map(|font| Xf {
            font: Some(font as u32),
            ..Xf::default()
        })
        .collect();
    styles
}

fn sheet(default_row_height_pt: f64) -> Sheet {
    let mut sheet = Sheet::new("S");
    sheet.format.default_row_height_pt = Some(default_row_height_pt);
    sheet
}

fn number(sheet: &mut Sheet, row: u32, style: Option<u32>) {
    sheet.set_cell(
        CellRef::new(row, 0),
        Cell {
            value: CellValue::Number { value: 1.0 },
            style,
            ..Default::default()
        },
    );
}

fn row_pt(grid: &GridGeometry, row: u32) -> f32 {
    (grid.row_y(row + 1) - grid.row_y(row)) / PX_PER_PT
}

fn assert_pt(actual: f32, expected: f32) {
    assert!(
        (actual - expected).abs() < 0.01,
        "{actual}pt, expected {expected}pt"
    );
}

#[test]
fn print_rows_without_a_height_take_the_normal_fonts_height_on_the_device_grid() {
    let styles = styles("Arial", &[10.0]);
    let mut sheet = sheet(12.75);
    number(&mut sheet, 0, None);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Arial", 10.0, 12.75));
    assert_pt(row_pt(&grid, 0), 13.0);
    assert_pt(row_pt(&grid, 1), 13.0);

    let styles = self::styles("Calibri", &[11.0]);
    let mut sheet = self::sheet(15.0);
    number(&mut sheet, 0, None);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Calibri", 11.0, 15.0));
    assert_pt(row_pt(&grid, 0), 14.0);
    assert_pt(row_pt(&grid, 1), 14.0);
}

#[test]
fn print_keeps_an_authored_default_row_height_far_from_the_font() {
    let styles = styles("Arial", &[10.0]);
    let mut sheet = sheet(11.25);
    number(&mut sheet, 0, None);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Arial", 10.0, 11.25));
    assert_pt(row_pt(&grid, 0), 11.0);
    assert_pt(row_pt(&grid, 1), 11.0);
}

#[test]
fn print_keeps_metrics_defaults_when_the_arial_10_rule_does_not_apply() {
    let styles = styles("Arial", &[10.0]);
    for (declared, size, default_pt, expected) in [
        (None, 10.0, 15.0, 15.0),
        (Some(15.0), 10.0, 0.0, 0.0),
        (Some(15.0), 10.0, 10.0, 10.0),
        (Some(15.0), 11.0, 16.5, 16.0),
        (Some(12.75), 10.0, 15.0, 15.0),
        (Some(11.25), 10.0, 20.0, 20.0),
    ] {
        let mut sheet = Sheet::new("S");
        sheet.format.default_row_height_pt = declared;
        let grid = GridGeometry::for_print_with_custom_rows(
            &sheet,
            &styles,
            &metrics("Arial", size, default_pt),
            Some(("Arial", |_| false)),
        );
        assert_pt(row_pt(&grid, 0), expected);
    }
}

#[test]
fn print_default_row_heights_with_larger_fonts() {
    for (family, size, stored, default_pt) in [
        ("Calibri", 11.0, true, 13.0),
        ("Calibri", 11.0, false, 15.0),
        ("Arial", 12.0, false, 15.0),
    ] {
        let mut styles = styles("Arial", &[10.0, size]);
        styles.fonts[1].name = Some(family.into());
        let mut sheet = sheet(15.0);
        number(&mut sheet, 0, Some(1));
        number(&mut sheet, 2, Some(0));
        if stored {
            sheet.row_heights.insert(0, 20.0);
        }

        let grid = GridGeometry::for_print_with_custom_rows(
            &sheet,
            &styles,
            &metrics("Arial", 10.0, 15.0),
            Some(("Arial", |_| false)),
        );
        assert_pt(row_pt(&grid, 1), default_pt);
        assert_pt(row_pt(&grid, 2), default_pt);
        assert_pt(row_pt(&grid, 0), if stored { 20.0 } else { default_pt });
    }
}

#[test]
fn print_keeps_default_row_heights_with_a_larger_implicit_cell_font() {
    let mut styles = styles("Arial", &[10.0, 11.0]);
    styles.fonts[1].name = Some("Calibri".into());
    styles.cell_xfs.swap(0, 1);
    let workbook = Workbook {
        sheets: vec![sheet(15.0)],
        styles,
        ..Workbook::default()
    };
    let parsed = print_workbook_from_source(
        &workbook,
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <sheetFormatPr defaultRowHeight="15"/><sheetData>
                <row r="1"><c r="A1"><v>1</v></c></row>
                <row r="2"/>
            </sheetData>
        </worksheet>"#,
    );
    let (family, custom_rows) = parsed.package.source_print_custom_rows(0).unwrap();
    let grid = GridGeometry::for_print_with_custom_rows(
        &parsed.workbook.sheets[0],
        &parsed.workbook.styles,
        &metrics("Arial", 10.0, 15.0),
        Some((family, |row| custom_rows.contains(&row))),
    );
    assert_pt(row_pt(&grid, 0), 15.0);
    assert_pt(row_pt(&grid, 1), 15.0);
}

#[test]
fn print_refits_high_arial_defaults_with_fit_to_page_or_scale() {
    let workbook = Workbook {
        sheets: vec![sheet(16.0)],
        styles: styles("Arial", &[10.0, 12.0]),
        ..Workbook::default()
    };
    let metrics = PrintMetrics {
        dpi: 96.0,
        ..metrics("Arial", 10.0, 16.0)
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
                        <row r="4" hidden="1"><c r="A4" s="1"><v>1</v></c></row>
                        <row r="5" ht="20"><c r="A5" s="1"><v>1</v></c></row>
                    </sheetData><pageSetup scale="{scale}"/>
                </worksheet>"#,
            );
            let parsed = print_workbook_from_source(&workbook, &xml);
            let rules = parsed.package.source_print_custom_rows(0);
            let grid = GridGeometry::for_print_with_custom_rows(
                &parsed.workbook.sheets[0],
                &parsed.workbook.styles,
                &metrics,
                rules.map(|(family, rows)| (family, move |row| rows.contains(&row))),
            );
            for row in 0..3 {
                assert_pt(row_pt(&grid, row), expected);
            }
            assert_pt(row_pt(&grid, 3), 0.0);
            assert_pt(row_pt(&grid, 4), 19.5);
        }
    }
}

#[test]
fn print_shrinks_a_calibri_default_row_well_below_the_font() {
    for (declared, printed) in [(11.25, 10.0), (12.0, 11.0), (12.5, 12.0), (12.75, 12.0)] {
        let styles = styles("Calibri", &[11.0]);
        let mut sheet = sheet(declared);
        number(&mut sheet, 0, None);
        let grid = GridGeometry::for_print_with_custom_rows(
            &sheet,
            &styles,
            &metrics("Calibri", 11.0, declared as f32),
            Some(("Calibri", |_| false)),
        );
        assert_pt(row_pt(&grid, 0), printed);
        assert_pt(row_pt(&grid, 1), printed);
    }

    let styles = styles("Calibri", &[11.0]);
    let mut sheet = sheet(2.75);
    number(&mut sheet, 0, None);
    let grid = GridGeometry::for_print_with_custom_rows(
        &sheet,
        &styles,
        &metrics("Calibri", 11.0, 2.75),
        Some(("Calibri", |_| false)),
    );
    assert_pt(row_pt(&grid, 1), 2.0);

    let mut sheet = self::sheet(11.25);
    number(&mut sheet, 0, None);
    let coarse = PrintMetrics {
        dpi: 36.0,
        ..metrics("Calibri", 11.0, 11.25)
    };
    let grid = GridGeometry::for_print_with_custom_rows(
        &sheet,
        &styles,
        &coarse,
        Some(("Calibri", |_| false)),
    );
    assert_pt(row_pt(&grid, 1), 10.0);

    let mut sheet = self::sheet(11.25);
    sheet.format.custom_height = true;
    let grid = GridGeometry::for_print_with_custom_rows(
        &sheet,
        &styles,
        &metrics("Calibri", 11.0, 11.25),
        Some(("Calibri", |_| false)),
    );
    assert_pt(row_pt(&grid, 0), 11.0);
}

#[test]
fn public_print_renderers_keep_row_heights_without_source_row_rules() {
    for (family, size, declared) in [("Calibri", 11.0, 12.0), ("Arial", 10.0, 15.0)] {
        let mut sheet = sheet(f64::from(declared));
        sheet.row_heights.insert(0, 99.95);
        let workbook = Workbook {
            sheets: vec![sheet],
            styles: styles(family, &[f64::from(size)]),
            ..Workbook::default()
        };
        let metrics = metrics(family, size, declared);
        let grid = GridGeometry::for_print(&workbook.sheets[0], &workbook.styles, &metrics);
        assert_pt(row_pt(&grid, 0), 99.0);
        assert_pt(row_pt(&grid, 1), declared);
        let list = xlsx_render::build_print_display_list_with_charts(
            &workbook,
            SheetId(0),
            &Viewport {
                x: 0.0,
                y: 0.0,
                width: 100.0,
                height: 200.0,
            },
            &metrics,
            false,
            &[],
            |_| -> Result<ooxml_drawingml::chart::ChartSpace, RenderError> { unreachable!() },
        )
        .unwrap();
        assert_pt(list.grid.row_sizes[0] / PX_PER_PT, 99.0);
        assert_pt(list.grid.row_sizes[1] / PX_PER_PT, declared);
    }
}

#[test]
fn print_rows_grow_to_a_larger_font() {
    let styles = styles("Arial", &[10.0, 16.0]);
    let mut sheet = sheet(12.75);
    number(&mut sheet, 0, Some(1));
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Arial", 10.0, 12.75));
    assert_pt(row_pt(&grid, 0), 20.0);
}

#[test]
fn print_row_heights_land_on_whole_device_pixels() {
    let styles = styles("Arial", &[10.0]);
    let mut sheet = sheet(12.75);
    sheet.row_heights.insert(0, 13.5);
    sheet.row_heights.insert(1, 20.25);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Arial", 10.0, 12.75));
    assert_pt(row_pt(&grid, 0), 13.0);
    assert_pt(row_pt(&grid, 1), 20.0);
}

#[test]
fn print_rescales_stored_heights_unless_the_default_is_pinned() {
    let styles = styles("Calibri", &[11.0]);
    let metrics = metrics("Calibri", 11.0, 15.0);
    let mut sheet = sheet(15.0);
    sheet.row_heights.insert(0, 15.0);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics);
    assert_pt(row_pt(&grid, 0), 14.0);
    sheet.format.custom_height = true;
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics);
    assert_pt(row_pt(&grid, 0), 15.0);
}

#[test]
fn print_preserves_calibri_stored_and_custom_row_scaling() {
    let workbook = Workbook {
        sheets: vec![sheet(15.0)],
        styles: styles("Calibri", &[11.0]),
        ..Workbook::default()
    };
    let parsed = print_workbook_from_source(
        &workbook,
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <sheetFormatPr defaultRowHeight="15"/><sheetData>
                <row r="1" ht="15"/>
                <row r="2" ht="24"/>
                <row r="3" ht="37.5"/>
                <row r="4" ht="31" customHeight="1"/>
            </sheetData>
        </worksheet>"#,
    );
    let (family, custom_rows) = parsed.package.source_print_custom_rows(0).unwrap();
    let grid = GridGeometry::for_print_with_custom_rows(
        &parsed.workbook.sheets[0],
        &parsed.workbook.styles,
        &metrics("Calibri", 11.0, 15.0),
        Some((family, |row| custom_rows.contains(&row))),
    );
    for (row, expected) in [(0, 14.0), (1, 22.0), (2, 35.0), (3, 29.0)] {
        assert_pt(row_pt(&grid, row), expected);
    }
}

#[test]
fn print_keeps_the_rows_a_saved_view_puts_before_its_frozen_band() {
    let workbook = Workbook {
        sheets: vec![sheet(15.0)],
        styles: styles("Calibri", &[11.0]),
        ..Workbook::default()
    };
    let parsed = print_workbook_from_source(
        &workbook,
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <sheetViews><sheetView topLeftCell="A4" workbookViewId="0"><pane ySplit="1" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
            <sheetFormatPr defaultRowHeight="15"/><sheetData>
                <row r="1" ht="15"/>
                <row r="2" ht="24"/>
                <row r="3" ht="37.5"/>
            </sheetData>
        </worksheet>"#,
    );
    let metrics = metrics("Calibri", 11.0, 15.0);
    let grid = GridGeometry::for_print(
        &parsed.workbook.sheets[0],
        &parsed.workbook.styles,
        &metrics,
    );
    let list = xlsx_render::build_print_display_list_with_charts(
        &parsed.workbook,
        SheetId(0),
        &Viewport {
            x: 0.0,
            y: 0.0,
            width: 100.0,
            height: 200.0,
        },
        &metrics,
        false,
        &[],
        |_| -> Result<ooxml_drawingml::chart::ChartSpace, RenderError> { unreachable!() },
    )
    .unwrap();
    assert_eq!((list.grid.start_row, list.grid.frozen_rows), (0, None));
    for (row, expected) in [(0, 14.0), (1, 22.0), (2, 35.0)] {
        assert_pt(row_pt(&grid, row), expected);
        assert_pt(list.grid.row_sizes[row as usize] / PX_PER_PT, expected);
    }
}

#[test]
fn print_keeps_stored_heights_under_a_non_finite_declared_default() {
    let styles = styles("Calibri", &[11.0]);
    let mut sheet = sheet(f64::INFINITY);
    sheet.row_heights.insert(0, 15.0);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Calibri", 11.0, 15.0));
    assert_pt(row_pt(&grid, 0), 15.0);
}

#[test]
fn print_keeps_a_rescaled_height_that_lands_on_a_whole_point() {
    // 90 x 14/20 evaluates just under 63.
    let styles = styles("Calibri", &[11.0]);
    let mut sheet = sheet(20.0);
    sheet.row_heights.insert(0, 90.0);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Calibri", 11.0, 20.0));
    assert_pt(row_pt(&grid, 0), 63.0);
}

fn print_workbook_from_source(workbook: &Workbook, sheet_xml: &str) -> xlsx_parse::ParsedWorkbook {
    let mut parts = xlsx_parse::serialize_workbook(workbook).unwrap();
    let (_, styles_xml) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/styles.xml")
        .unwrap();
    *styles_xml = String::from_utf8(std::mem::take(styles_xml))
        .unwrap()
        .replace(
            "<cellXfs",
            r#"<cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs><cellXfs"#,
        )
        .replace(
            "</styleSheet>",
            concat!(
                r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/>"#,
                "</cellStyles></styleSheet>",
            ),
        )
        .into_bytes();
    let (_, sheet_part) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap();
    *sheet_part = sheet_xml.as_bytes().to_vec();
    xlsx_parse::parse_workbook_with_owned_package(parts).unwrap()
}

fn calibri_print_grid(sheet_pr: &str, page_setup: &str, metrics: &PrintMetrics) -> GridGeometry {
    let declared = f64::from(metrics.default_row_height_pt);
    let workbook = Workbook {
        sheets: vec![sheet(declared)],
        styles: styles("Calibri", &[11.0]),
        ..Workbook::default()
    };
    let sheet_xml = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            {sheet_pr}<sheetFormatPr defaultRowHeight="{declared}"/><sheetData>
                <row r="1" ht="99.95" customHeight="1"/>
                <row r="2" ht="11.25" customHeight="1"/>
                <row r="3" ht="15.75" customHeight="1"/>
                <row r="4" ht="20.25"/>
                <row r="5" ht="99.95" customHeight="1" hidden="1"/>
            </sheetData>{page_setup}
        </worksheet>"#
    );
    let parsed = print_workbook_from_source(&workbook, &sheet_xml);
    let rows = parsed.package.source_print_custom_rows(0);
    GridGeometry::for_print_with_custom_rows(
        &parsed.workbook.sheets[0],
        &parsed.workbook.styles,
        metrics,
        rows.map(|(family, rows)| (family, move |row| rows.contains(&row))),
    )
}

#[test]
fn print_shrinks_only_custom_calibri_rows_at_default_scale() {
    let metrics = metrics("Calibri", 11.0, 12.75);
    for page_setup in ["", r#"<pageSetup scale="100"/>"#] {
        let grid = calibri_print_grid("", page_setup, &metrics);
        assert_pt(row_pt(&grid, 0), 93.0);
        assert_pt(row_pt(&grid, 1), 10.0);
        assert_pt(row_pt(&grid, 2), 14.0);
        assert_pt(row_pt(&grid, 3), 20.0);
        assert_pt(row_pt(&grid, 4), 0.0);
    }
}

#[test]
fn print_keeps_custom_calibri_rows_with_scale_or_fit_to_page() {
    let metrics = metrics("Calibri", 11.0, 12.0);
    for (sheet_pr, page_setup, custom_pt, default_pt) in [
        ("", "", 93.0, 11.0),
        ("", r#"<pageSetup scale="85"/>"#, 99.0, 12.0),
        (
            r#"<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>"#,
            "",
            99.0,
            12.0,
        ),
    ] {
        let grid = calibri_print_grid(sheet_pr, page_setup, &metrics);
        assert_pt(row_pt(&grid, 0), custom_pt);
        assert_pt(row_pt(&grid, 5), default_pt);
    }
}

#[test]
fn print_default_columns_are_base_width_digits_plus_padding() {
    let styles = styles("Arial", &[10.0]);
    let mut sheet = sheet(12.75);
    sheet.col_widths.insert(3, 20.7109375);
    let grid = GridGeometry::for_print(&sheet, &styles, &metrics("Arial", 10.0, 12.75));
    assert_pt((grid.col_x(1) - grid.col_x(0)) / PX_PER_PT, 53.0);
    assert_pt((grid.col_x(4) - grid.col_x(3)) / PX_PER_PT, 124.0);
}

#[test]
fn screen_geometry_keeps_its_own_defaults() {
    for family in ["Arial", "Calibri"] {
        let styles = styles(family, &[10.0]);
        let mut sheet = sheet(12.75);
        number(&mut sheet, 0, None);
        let grid = GridGeometry::new(&sheet, &styles);
        assert!((grid.col_x(1) - grid.col_x(0) - 64.0).abs() < 0.02);
        // 10pt text keeps the sheet's 12.75pt rows on screen.
        assert_pt(row_pt(&grid, 0), 12.75);
        assert_pt(row_pt(&grid, 1), 12.75);
    }
}
