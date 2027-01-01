use std::fmt::Write as _;

use xlsx_model::{CellRange, CellRef, DefinedName, Font, Sheet, SheetId, Workbook};
use xlsx_parse::{ParsedWorkbook, parse_workbook_with_package, serialize_workbook};
use xlsx_render::geometry::print_metrics_for_sheet;
use xlsx_render::{
    GridGeometry, PrintMetrics, PrintPage, paginate, select_print_worksheet, track_sizes_pt,
    with_print_layout_input, worksheet_print_ranges,
};

const LETTER_MARGINS: &str =
    "<pageMargins left='.5' right='.5' top='.5' bottom='.5' header='0' footer='0'/>";

fn fixture(
    widths: &[u32],
    heights: &[u32],
    area: Option<&str>,
    titles: Option<&str>,
    sheet_properties: &str,
    print_settings: &str,
) -> Vec<(String, Vec<u8>)> {
    let mut workbook = Workbook::default();
    workbook.sheets.push(Sheet::new("Sheet1"));
    workbook.styles.fonts.push(Font {
        name: Some("Arial".into()),
        size_pt: Some(11.0),
        ..Default::default()
    });
    workbook.defined_names.extend(
        [("_xlnm.Print_Area", area), ("_xlnm.Print_Titles", titles)]
            .into_iter()
            .filter_map(|(name, formula)| {
                Some(DefinedName {
                    name: name.into(),
                    formula: formula?.into(),
                    local_sheet: Some(SheetId(0)),
                    hidden: false,
                })
            }),
    );
    let mut parts = serialize_workbook(&workbook).unwrap();
    let mut worksheet = format!(
        "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>\
         {sheet_properties}<sheetFormatPr defaultRowHeight='15' customHeight='1'/><cols>"
    );
    for (col, width) in (1..).zip(widths) {
        write!(
            worksheet,
            "<col min='{col}' max='{col}' width='{width}' customWidth='1'/>"
        )
        .unwrap();
    }
    worksheet.push_str("</cols><sheetData>");
    for (row, height) in heights.iter().enumerate() {
        write!(
            worksheet,
            "<row r='{}' ht='{height}' customHeight='1'>",
            row + 1
        )
        .unwrap();
        for col in 0..widths.len() {
            let address = CellRef::new(row as u32, col as u32).to_a1();
            write!(worksheet, "<c r='{address}'><v>1</v></c>").unwrap();
        }
        worksheet.push_str("</row>");
    }
    write!(worksheet, "</sheetData>{print_settings}</worksheet>").unwrap();
    parts
        .iter_mut()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap()
        .1 = worksheet.into_bytes();
    parts
}

fn sparse_fixture(area: &str, data: &str, rows: u32, cols: usize) -> Vec<(String, Vec<u8>)> {
    let mut parts = fixture(&vec![10; cols], &[], Some(area), None, "", LETTER_MARGINS);
    let data = CellRange::parse_a1(data).unwrap();
    let mut sheet_data = String::new();
    for row in 0..rows {
        write!(sheet_data, "<row r='{}' ht='30' customHeight='1'>", row + 1).unwrap();
        if (data.start.row..=data.end.row).contains(&row) {
            for col in data.start.col..=data.end.col {
                let address = CellRef::new(row, col).to_a1();
                write!(sheet_data, "<c r='{address}'><v>1</v></c>").unwrap();
            }
        }
        sheet_data.push_str("</row>");
    }
    let sheet = &mut parts
        .iter_mut()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap()
        .1;
    *sheet = std::str::from_utf8(sheet)
        .unwrap()
        .replace("</sheetData>", &format!("{sheet_data}</sheetData>"))
        .into_bytes();
    parts
}

fn geometry(parsed: &ParsedWorkbook) -> GridGeometry {
    let workbook = &parsed.workbook;
    let source_rows = parsed.package.source_print_custom_rows(0);
    GridGeometry::for_print_with_custom_rows(
        &workbook.sheets[0],
        &workbook.styles,
        &PrintMetrics {
            dpi: 72.0,
            max_digit_width: 6.0,
            default_row_height_pt: 15.0,
            default_column_width: None,
            font_size_pt: 11.0,
            font_family: "Arial".into(),
            font_ascent: 9.0,
            font_descent: 3.0,
        },
        source_rows
            .as_ref()
            .map(|(family, rows)| (*family, |row| rows.contains(&row))),
    )
}

fn pages(parts: Vec<(String, Vec<u8>)>, rows: u32, cols: u32) -> Vec<PrintPage> {
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let geometry = geometry(&parsed);
    let setup = parsed.package.source_sheet_page_setup(0).unwrap();
    let ranges =
        worksheet_print_ranges(&parsed.package, 0, &parsed.workbook.sheets[0], &geometry).unwrap();
    let rows = track_sizes_pt((0..=rows).map(|row| geometry.row_y(row)));
    let cols = track_sizes_pt((0..=cols).map(|col| geometry.col_x(col)));
    with_print_layout_input(&setup, &ranges, &rows, &cols, 20, |input| {
        paginate(&input).unwrap()
    })
}

type TitleBand = Option<(u32, u32)>;

fn assert_pages(pages: &[PrintPage], body: &[&str], title_rows: TitleBand, title_cols: TitleBand) {
    assert_eq!(pages.len(), body.len());
    for (page, address) in pages.iter().zip(body) {
        let range = CellRange::parse_a1(address).unwrap();
        assert_eq!(page.rows, (range.start.row, range.end.row), "{address}");
        assert_eq!(page.cols, (range.start.col, range.end.col), "{address}");
        assert_eq!(page.repeated_rows, title_rows, "{address}");
        assert_eq!(page.repeated_cols, title_cols, "{address}");
    }
}

#[test]
fn manual_row_and_column_breaks_split_at_the_authored_tracks() {
    // Break IDs 2 and 1 start new bands at row 3 and column B.
    let settings = format!(
        "{LETTER_MARGINS}\
         <rowBreaks><brk id='1'/><brk id='2' man='1'/></rowBreaks>\
         <colBreaks><brk id='1' man='1'/><brk id='2'/></colBreaks>"
    );
    let actual = pages(fixture(&[10; 4], &[30; 4], None, None, "", &settings), 4, 4);
    assert_pages(&actual, &["A1:A2", "A3:A4", "B1:D2", "B3:D4"], None, None);
}

/// Excel 16.118 prints the same rows of these pictures: to the seventh, and to the ninth where the
/// corner of one turned by 30 degrees ends.
#[test]
fn a_turned_picture_is_printed_as_far_as_its_corner() {
    const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const DRAWINGML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
    let last_row = |rotation: u32| {
        let settings = format!("{LETTER_MARGINS}<drawing xmlns:r='{OFFICE}' r:id='d'/>");
        let mut parts = fixture(&[10], &[15], None, None, "", &settings);
        let marker = |col, row| {
            format!(
                "<xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff>"
            )
        };
        let drawing = format!(
            "<xdr:wsDr xmlns:xdr='{DRAWINGML}/spreadsheetDrawing' xmlns:a='{DRAWINGML}/main'><xdr:twoCellAnchor><xdr:from>{}</xdr:from><xdr:to>{}</xdr:to><xdr:pic><xdr:spPr><a:xfrm rot='{rotation}'/></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>",
            marker(2, 4),
            marker(4, 7)
        );
        let relationship = format!(
            "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='d' Type='{OFFICE}/drawing' Target='../drawings/drawing1.xml'/></Relationships>"
        );
        let added = [
            ("xl/drawings/drawing1.xml", drawing),
            ("xl/worksheets/_rels/sheet1.xml.rels", relationship),
        ];
        parts.extend(added.map(|(path, xml)| (path.to_owned(), xml.into_bytes())));
        let parsed = parse_workbook_with_package(&parts).unwrap();
        let sheet = &parsed.workbook.sheets[0];
        let ranges = worksheet_print_ranges(&parsed.package, 0, sheet, &geometry(&parsed)).unwrap();
        ranges.print_area[0].end.row + 1
    };
    let degrees = [0, 30, 90].map(|degrees| last_row(degrees * 60_000));
    assert_eq!(degrees, [7, 9, 7]);
}

#[test]
fn defined_print_area_limits_the_body() {
    // The defined name selects B2:C3, whose 120 by 60 points fit on one Letter page.
    let parts = fixture(
        &[10; 4],
        &[30; 4],
        Some("Sheet1!$B$2:$C$3"),
        None,
        "",
        LETTER_MARGINS,
    );
    assert_pages(&pages(parts, 4, 4), &["B2:C3"], None, None);
}

#[test]
fn finite_print_area_keeps_blank_edges() {
    // The defined name selects A1:E5, including the blank tracks around B2:C3.
    let parts = sparse_fixture("Sheet1!$A$1:$E$5", "B2:C3", 5, 5);
    assert_pages(&pages(parts, 5, 5), &["A1:E5"], None, None);
}

#[test]
fn finite_print_area_outside_the_data_gets_one_page() {
    // The defined name selects D1:E5, whose 120 by 150 points fit on one Letter page.
    let parts = sparse_fixture("Sheet1!$D$1:$E$5", "A1", 5, 5);
    assert_pages(&pages(parts, 5, 5), &["D1:E5"], None, None);
}

#[test]
fn whole_column_print_area_keeps_its_authored_columns_and_starts_at_row_one() {
    // The defined name selects B:C, and the last populated row is 6.
    let parts = sparse_fixture("Sheet1!$B:$C", "C5:D6", 6, 4);
    assert_pages(&pages(parts, 6, 4), &["B1:C6"], None, None);
}

#[test]
fn fit_to_one_page_wide_leaves_height_unconstrained() {
    // At 90%, 600 points fit into 540 and two 396-point rows fit into 720.
    let settings = format!("{LETTER_MARGINS}<pageSetup fitToWidth='1' fitToHeight='0'/>");
    let properties = "<sheetPr><pageSetUpPr fitToPage='1'/></sheetPr>";
    let parts = fixture(&[50; 2], &[396; 3], None, None, properties, &settings);
    let actual = pages(parts, 3, 2);
    assert_pages(&actual, &["A1:B2", "A3:B3"], None, None);
    assert!(actual.iter().all(|page| page.scale == 0.9));
}

#[test]
fn page_order_traverses_the_same_four_ranges_in_two_orders() {
    // Each 300-point column and 396-point row fits alone in 540 by 720 points.
    for (order, expected) in [
        ("downThenOver", ["A1", "A2", "B1", "B2"]),
        ("overThenDown", ["A1", "B1", "A2", "B2"]),
    ] {
        let settings = format!("{LETTER_MARGINS}<pageSetup pageOrder='{order}'/>");
        let parts = fixture(&[50; 2], &[396; 2], None, None, "", &settings);
        assert_pages(&pages(parts, 2, 2), &expected, None, None);
    }
}

#[test]
fn title_rows_and_columns_repeat_on_every_page_of_the_body() {
    // A title row plus two body rows use 720 points, and the three columns use 540 points.
    let parts = fixture(
        &[30; 3],
        &[240; 5],
        Some("Sheet1!$B$2:$C$5"),
        Some("Sheet1!$1:$1,Sheet1!$A:$A"),
        "",
        LETTER_MARGINS,
    );
    assert_pages(
        &pages(parts, 5, 3),
        &["B2:C3", "B4:C5"],
        Some((0, 0)),
        Some((0, 0)),
    );
}

#[test]
fn exact_printable_area_fits_and_one_more_row_spills() {
    // Both papers have margins leaving 540 by 720 points, exactly three 180-point columns and three 240-point rows.
    let a4_right = 210.0 / 25.4 - 7.5 - 0.5;
    let a4_bottom = 297.0 / 25.4 - 10.0 - 0.5;
    for settings in [
        format!("{LETTER_MARGINS}<pageSetup paperSize='1'/>"),
        format!(
            "<pageMargins left='.5' right='{a4_right}' top='.5' bottom='{a4_bottom}' header='0' footer='0'/>\
             <pageSetup paperSize='9'/>"
        ),
    ] {
        let exact = fixture(&[30; 3], &[240; 3], None, None, "", &settings);
        assert_pages(&pages(exact, 3, 3), &["A1:C3"], None, None);
        let spill = fixture(&[30; 3], &[240; 4], None, None, "", &settings);
        assert_pages(&pages(spill, 4, 3), &["A1:C3", "A4:C4"], None, None);
    }
}

#[test]
fn print_headings_reserve_space_on_both_axes() {
    // Headings leave 507 by 702 points, so two 270-point columns or two 360-point rows cannot share a page.
    let settings = format!("<printOptions headings='1'/>{LETTER_MARGINS}");
    let parts = fixture(&[45; 2], &[360; 2], None, None, "", &settings);
    assert_pages(&pages(parts, 2, 2), &["A1", "A2", "B1", "B2"], None, None);
}

#[test]
fn whole_track_print_areas_use_the_sheet_extent_on_the_whole_axis() {
    // The A1:D6 data bound sets the last row for B:C and Z, and the last column for rows 4:5.
    let parts = fixture(
        &[10; 4],
        &[30; 6],
        Some("Sheet1!$B:$C,Sheet1!$4:$5,Sheet1!$Z:$Z"),
        None,
        "",
        LETTER_MARGINS,
    );
    let actual = pages(parts, 6, 26);
    let (in_data, outside_data) = actual.split_at(2);
    assert_pages(in_data, &["B1:C6", "A4:D5"], None, None);
    assert_pages(outside_data, &["Z1:Z6"], None, None);
}

#[test]
fn default_print_extent_includes_shapes_and_pictures_beyond_data() {
    let parts = drawing_fixture(
        true,
        &[
            (2, 1, 6, 3, "<xdr:sp/>"),
            (
                1,
                3,
                5,
                6,
                "<xdr:pic><xdr:blipFill><a:blip r:embed='rIdImage'/></xdr:blipFill></xdr:pic>",
            ),
        ],
    );
    assert_pages(&pages(parts, 6, 6), &["A1:F6"], None, None);
}

#[test]
fn default_print_extent_excludes_hidden_drawings() {
    let parts = drawing_fixture(
        true,
        &[
            (
                2,
                1,
                6,
                3,
                "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id='1' name='Shape' hidden='1'/></xdr:nvSpPr></xdr:sp>",
            ),
            (
                3,
                3,
                5,
                5,
                "<xdr:graphicFrame><xdr:nvGraphicFramePr>\
             <xdr:cNvPr id='2' name='Chart' hidden='1'/></xdr:nvGraphicFramePr>\
             <a:graphic><a:graphicData><c:chart r:id='rIdChart'/></a:graphicData></a:graphic></xdr:graphicFrame>",
            ),
        ],
    );
    assert_pages(&pages(parts, 6, 6), &["A1"], None, None);
}

#[test]
fn chart_only_worksheet_uses_the_chart_extent() {
    let parts = drawing_fixture(
        false,
        &[(
            3,
            3,
            5,
            5,
            "<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id='rIdChart'/></a:graphicData></a:graphic></xdr:graphicFrame>",
        )],
    );
    assert_pages(&pages(parts, 6, 6), &["D4:E5"], None, None);
}

fn drawing_fixture(data: bool, objects: &[(u32, u32, u32, u32, &str)]) -> Vec<(String, Vec<u8>)> {
    let mut parts = fixture(&[10; 6], &[], None, None, "", LETTER_MARGINS);
    let sheet = &mut parts
        .iter_mut()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap()
        .1;
    let mut rows = String::new();
    for row in 1..=6 {
        let cell = if data && row == 1 {
            "<c r='A1'><v>1</v></c>"
        } else {
            ""
        };
        write!(rows, "<row r='{row}' ht='30' customHeight='1'>{cell}</row>").unwrap();
    }
    let drawing_ref = "<drawing xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' r:id='rIdDrawing'/>";
    *sheet = std::str::from_utf8(sheet)
        .unwrap()
        .replace("</sheetData>", &format!("{rows}</sheetData>"))
        .replace("</worksheet>", &format!("{drawing_ref}</worksheet>"))
        .into_bytes();
    let mut drawing = String::from(
        "<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' \
         xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' \
         xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' \
         xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>",
    );
    for (col, row, end_col, end_row, object) in objects {
        write!(
            drawing,
            "<xdr:twoCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>\
             <xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>\
             <xdr:to><xdr:col>{end_col}</xdr:col><xdr:colOff>0</xdr:colOff>\
             <xdr:row>{end_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>\
             {object}<xdr:clientData/></xdr:twoCellAnchor>"
        )
        .unwrap();
    }
    drawing.push_str("</xdr:wsDr>");
    parts.extend([
        ("xl/worksheets/_rels/sheet1.xml.rels".into(),
            b"<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>\
              <Relationship Id='rIdDrawing' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing' Target='../drawings/drawing1.xml'/>\
              </Relationships>".to_vec()),
        ("xl/drawings/drawing1.xml".into(), drawing.into_bytes()),
        ("xl/drawings/_rels/drawing1.xml.rels".into(),
            b"<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>\
              <Relationship Id='rIdChart' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart' Target='../charts/chart1.xml'/>\
              <Relationship Id='rIdImage' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/image' Target='../media/image1.png'/>\
              </Relationships>".to_vec()),
        ("xl/charts/chart1.xml".into(),
            b"<c:chartSpace xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart'/>".to_vec()),
    ]);
    parts
}

#[test]
fn print_sheet_selection_skips_chart_dialog_and_hidden_sheets() {
    let workbook = "<workbook xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>\
        <sheets><sheet name='Chart' sheetId='1' r:id='rId1'/>\
        <sheet name='Dialog' sheetId='2' r:id='rId2'/>\
        <sheet name='Hidden' sheetId='3' state='hidden' r:id='rId3'/>\
        <sheet name='Visible' sheetId='4' r:id='rId4'/></sheets></workbook>";
    let mut rels = String::from(
        "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>",
    );
    let mut parts = vec![("xl/workbook.xml".into(), workbook.as_bytes().to_vec())];
    for (index, kind) in (1..).zip(["chartsheet", "dialogsheet", "worksheet", "worksheet"]) {
        let target = format!("{kind}s/sheet{index}.xml");
        write!(rels, "<Relationship Id='rId{index}' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}' Target='{target}'/>").unwrap();
        parts.push((format!("xl/{target}"), format!("<{kind}/>").into_bytes()));
    }
    rels.push_str("</Relationships>");
    parts.push(("xl/_rels/workbook.xml.rels".into(), rels.into_bytes()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(select_print_worksheet(&parsed.package, None), Ok(3));
    for index in 0..2 {
        assert_eq!(
            select_print_worksheet(&parsed.package, Some(index)),
            Err("selected sheet is not a worksheet"),
        );
    }
    assert_eq!(select_print_worksheet(&parsed.package, Some(2)), Ok(2));
}

#[test]
fn print_metrics_fall_back_for_empty_normal_font_and_zero_size() {
    let mut workbook = Workbook::default();
    workbook.styles.fonts.push(Font {
        name: Some(String::new()),
        size_pt: Some(0.0),
        ..Default::default()
    });
    let mut sheet = Sheet::new("Sheet1");
    for (declared, expected_height) in [(None, 15.0), (Some(0.0), 0.0), (Some(500.0), 409.0)] {
        sheet.format.default_row_height_pt = declared;
        let metrics =
            print_metrics_for_sheet(&sheet, &workbook.styles, 72.0, |family, size, _, _| {
                assert_eq!((family, size), ("Calibri", 11.0));
                Ok::<_, ()>((5.6, 9.0, 3.0))
            })
            .unwrap();
        assert!(metrics.is_valid());
        assert_eq!(metrics.default_row_height_pt, expected_height);
        assert_eq!(metrics.max_digit_width, 6.0);
    }
}
