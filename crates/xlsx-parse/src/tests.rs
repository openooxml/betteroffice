//! fixtures are raw xml parts written from the ecma-376 spec. the parser
//! matches local element names, so fixtures omit namespace declarations.

use xlsx_model::styles::{BorderStyle, Color, Fill, FormatCode, HAlign, PatternType, VAlign};
use xlsx_model::{
    Cell, CellRange, CellRef, CellValue, ColStyle, DateSystem, DefinedName, ErrorValue, FreezePane,
    Hyperlink, SheetId, Workbook,
};

use crate::write::{
    serialize_workbook_with_package, serialize_workbook_with_package_and_origins,
    serialize_workbook_with_package_and_origins_after_edits,
};
use crate::{
    ParseError, SaveEdits, SharedStringCells, SheetAxes, serialize_workbook,
    serialize_workbook_with_package_and_origins_after_edits_and_active_sheet_with_axes,
    worksheet_has_alternate_content,
};

/// Materializes entries a borrowed-entry save returns, so a fixture stays
/// usable after the parse; production callers hand ownership to
/// `crate::parse_workbook_with_package` instead.
fn owned_parts<S: AsRef<[u8]>>(parts: &[(String, S)]) -> Vec<(String, Vec<u8>)> {
    parts
        .iter()
        .map(|(path, bytes)| (path.clone(), bytes.as_ref().to_vec()))
        .collect()
}

pub(super) fn parse_workbook_with_package(
    parts: &[(String, impl AsRef<[u8]>)],
) -> Result<crate::ParsedWorkbook, ParseError> {
    crate::parse_workbook_with_owned_package(owned_parts(parts))
}

fn parse_workbook(parts: &[(String, impl AsRef<[u8]>)]) -> Result<Workbook, ParseError> {
    crate::parse_workbook(&owned_parts(parts))
}

fn zero_height_parts() -> Vec<(String, Vec<u8>)> {
    package(
        r#"<sheetFormatPr defaultRowHeight="12.75" zeroHeight="1"/><sheetData><row r="1" ht="15" customHeight="1"/><row r="2"><c r="A2" t="inlineStr"><is><t>visible</t></is></c></row><row r="4" hidden="1"/><row r="5"/><row r="7"><c r="A7" s="0"/></row><row r="8" s="0" customFormat="1"/></sheetData>"#,
        &[],
        false,
    )
}

#[test]
fn sheet_format_reads_default_column_widths() {
    for (format, default, base) in [
        (
            r#"<sheetFormatPr baseColWidth="10" defaultColWidth="10.66" defaultRowHeight="13"/>"#,
            Some(10.66),
            Some(10),
        ),
        (r#"<sheetFormatPr baseColWidth="12"/>"#, None, Some(12)),
        (
            r#"<sheetFormatPr defaultColWidth="300" baseColWidth="-1"/>"#,
            None,
            None,
        ),
    ] {
        let parts = package(&format!("{format}<sheetData/>"), &[], false);
        let sheet = &parse_workbook(&parts).unwrap().sheets[0];
        assert_eq!(sheet.format.default_col_width, default, "{format}");
        assert_eq!(sheet.format.base_col_width, base, "{format}");
    }
}

#[test]
fn zero_height_keeps_content_rows_visible_and_empty_rows_hidden() {
    let workbook = parse_workbook(&zero_height_parts()).unwrap();
    let sheet = &workbook.sheets[0];
    assert!(!sheet.row_hidden(0));
    assert!(!sheet.row_hidden(1));
    assert!(sheet.row_hidden(2));
    assert!(sheet.row_hidden(3));
    assert!(sheet.row_hidden(4));
    assert!(!sheet.row_hidden(6));
    assert!(!sheet.row_hidden(7));
    assert_eq!(
        sheet.hidden_row_spans(0..=8).collect::<Vec<_>>(),
        [(2, 5), (8, 8)]
    );
}

#[test]
fn zero_height_round_trip_preserves_row_visibility_and_attributes() {
    let parts = zero_height_parts();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let unchanged = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    for (path, source) in &parts {
        assert_eq!(&part_bytes(&unchanged, path), source);
    }
    let mut edited = parsed.workbook.clone();
    edited.sheets[0].set_cell(
        CellRef::new(1, 0),
        Cell {
            value: CellValue::Text {
                value: "edited".into(),
            },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&edited, &parsed.package).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(xml.contains(r#"<row r="2">"#));
    assert!(xml.contains(r#"<row r="5"/>"#));
    assert!(xml.contains(r#"<row r="7">"#));
    assert!(xml.contains(r#"<row r="8" s="0" customFormat="1"/>"#));
    let reopened = parse_workbook(&saved).unwrap();
    assert!(!reopened.sheets[0].row_hidden(1));
    assert!(reopened.sheets[0].row_hidden(4));
    assert!(reopened.sheets[0].row_hidden(2));
    assert!(reopened.sheets[0].row_hidden(3));
    assert!(!reopened.sheets[0].row_hidden(6));
    assert!(!reopened.sheets[0].row_hidden(7));
    assert_eq!(cell_at(&reopened, "A2").value, cell_at(&edited, "A2").value);
}

#[test]
fn row_style_defaults_are_sparse_and_require_custom_format() {
    let parts = package(
        r#"<cols><col min="1" max="16384" style="2"/></cols><sheetData><row r="5" s="1" customFormat="1"><c r="A5"/></row><row r="6" s="3" customFormat="0"/><row r="7" s="4"/><row r="8" s="5" customFormat="true"/></sheetData>"#,
        &[],
        false,
    );
    let workbook = parse_workbook(&parts).unwrap();
    let sheet = &workbook.sheets[0];
    assert_eq!(sheet.row_styles, [(4, 1), (7, 5)].into_iter().collect());
    assert_eq!(sheet.effective_style(CellRef::new(4, 0)), Some(0));
    assert_eq!(sheet.effective_style(CellRef::new(4, 1)), Some(1));
    assert_eq!(sheet.effective_style(CellRef::new(5, 1)), Some(2));
    assert_eq!(sheet.iter_cells().count(), 1);
}

#[test]
fn a_worksheet_past_the_row_style_cap_is_refused() {
    let rows = r#"<row r="5" s="1" customFormat="1"/>"#.repeat(crate::MAX_ROW_STYLES + 1);
    let parts = package(&format!("<sheetData>{rows}</sheetData>"), &[], false);
    assert!(matches!(
        parse_workbook(&parts),
        Err(ParseError::TooManyRowStyles)
    ));
}

#[test]
fn parsing_a_large_sheet_reports_progress() {
    thread_local! {
        static CALLS: std::cell::Cell<u32> = const { std::cell::Cell::new(0) };
    }
    fn count() {
        CALLS.with(|calls| calls.set(calls.get() + 1));
    }
    let rows: String = (1..=20_000)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#))
        .collect();
    let parts = package(&format!("<sheetData>{rows}</sheetData>"), &[], false);

    xlsx_model::progress::set_hook(Some(count));
    let parsed = parse_workbook(&parts);
    xlsx_model::progress::set_hook(None);

    assert!(parsed.is_ok());
    assert!(CALLS.with(std::cell::Cell::get) >= 4);
}

#[test]
fn malformed_custom_format_is_refused_during_parse() {
    let parts = package(
        r#"<sheetData><row r="1" customFormat="&missing;"><c r="A1"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    assert!(matches!(parse_workbook(&parts), Err(ParseError::Xml(_))));
}

#[test]
fn empty_cells_without_an_inherited_style_stay_sparse() {
    let parts = package(
        r#"<sheetData><row r="1"><c r="A1"/><c r="B1"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    assert_eq!(
        parse_workbook(&parts).unwrap().sheets[0]
            .iter_cells()
            .count(),
        1
    );
}

/// `(min, max, element)` for each `<col>` in document order.
fn col_elements(xml: &str) -> Vec<(u32, u32, String)> {
    let number = |element: &str, name: &str| -> u32 {
        let start = element.find(&format!(r#" {name}=""#)).unwrap() + name.len() + 3;
        element[start..].split('"').next().unwrap().parse().unwrap()
    };
    xml.match_indices("<col ")
        .map(|(start, _)| {
            let element = &xml[start..start + xml[start..].find('>').unwrap() + 1];
            (
                number(element, "min"),
                number(element, "max"),
                element.to_owned(),
            )
        })
        .collect()
}

fn assert_ascending_and_disjoint(cols: &[(u32, u32, String)]) {
    for pair in cols.windows(2) {
        assert!(pair[0].1 < pair[1].0, "{} then {}", pair[0].2, pair[1].2);
    }
}

#[test]
fn regenerated_cols_resolve_overlapping_style_runs_in_column_order() {
    let body = r#"<cols><col min="1" max="16384" style="7"/><col min="2" max="3" width="12.5" style="9" customWidth="1"/></cols><sheetData/>"#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    let saved = serialize_workbook(&wb).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    let cols = col_elements(&xml);
    assert_ascending_and_disjoint(&cols);
    assert_eq!(
        cols.iter()
            .map(|(min, max, _)| (*min, *max))
            .collect::<Vec<_>>(),
        [(1, 1), (2, 2), (3, 3), (4, 16384)]
    );
    let reopened = parse_workbook(&saved).unwrap();
    let sheet = &reopened.sheets[0];
    for (col, style) in [(0, 7), (1, 9), (2, 9), (3, 7), (16383, 7)] {
        assert_eq!(sheet.col_style(col), Some(style), "column {col}");
    }
    assert_eq!(sheet.col_widths, wb.sheets[0].col_widths);
}

#[test]
fn a_whole_sheet_column_style_saves_as_one_col() {
    let body = r#"<cols><col min="1" max="16384" style="3"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    let parts = package(body, &[], false);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut wb = parsed.workbook.clone();
    wb.sheets[0].set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Number { value: 2.0 },
            ..Cell::default()
        },
    );
    for saved in [
        serialize_workbook(&wb).unwrap(),
        serialize_workbook_with_package(&wb, &parsed.package).unwrap(),
    ] {
        let xml = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
        let cols = col_elements(&xml);
        assert_eq!(cols.len(), 1, "{xml}");
        assert_eq!((cols[0].0, cols[0].1), (1, 16384));
    }
}

#[test]
fn patched_cols_coalesce_generated_runs_between_source_columns() {
    let body = concat!(
        r#"<cols><col min="1" max="1" width="12" customWidth="1"/>"#,
        r#"<col min="6" max="6" width="9" style="1" customWidth="1"/></cols>"#,
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
    );
    let parts = package(body, &[], false);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut wb = parsed.workbook.clone();
    let sheet = &mut wb.sheets[0];
    sheet.col_styles = vec![ColStyle {
        first: 1,
        last: 16383,
        xf: 1,
    }];
    sheet.col_widths.insert(3, 20.0);
    sheet.set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Number { value: 2.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    let cols = col_elements(&xml);
    assert_ascending_and_disjoint(&cols);
    assert_eq!(
        cols.iter()
            .map(|(min, max, _)| (*min, *max))
            .collect::<Vec<_>>(),
        [(1, 1), (2, 3), (4, 4), (5, 5), (6, 6), (7, 16384)]
    );
    assert_eq!(
        cols[0].2,
        r#"<col min="1" max="1" width="12" customWidth="1"/>"#
    );
    assert_eq!(
        cols[4].2,
        r#"<col min="6" max="6" width="9" style="1" customWidth="1"/>"#
    );
    let reopened = parse_workbook(&saved).unwrap();
    let sheet = &reopened.sheets[0];
    assert_eq!(sheet.col_style(0), None);
    for col in [1, 2, 3, 4, 5, 6, 16383] {
        assert_eq!(sheet.col_style(col), Some(1), "column {col}");
    }
    assert_eq!(sheet.col_widths, wb.sheets[0].col_widths);
}

#[test]
fn patched_cols_write_changed_and_cleared_source_column_styles() {
    let body = concat!(
        r#"<cols><col min="2" max="4" width="15" style="1" customWidth="1"/></cols>"#,
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
    );
    let parsed = parse_workbook_with_package(&package(body, &[], false)).unwrap();
    let save = |styles: Vec<ColStyle>| {
        let mut wb = parsed.workbook.clone();
        wb.sheets[0].col_styles = styles;
        let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
        let xml = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
        let cols = col_elements(&xml);
        assert_ascending_and_disjoint(&cols);
        let reopened = parse_workbook(&saved).unwrap();
        assert_eq!(
            reopened.sheets[0].col_widths, wb.sheets[0].col_widths,
            "{xml}"
        );
        let styles = (1..=3)
            .map(|col| reopened.sheets[0].col_style(col))
            .collect::<Vec<_>>();
        (cols.len(), styles)
    };
    let run = |first, last, xf| ColStyle { first, last, xf };
    assert_eq!(save(vec![run(1, 3, 2)]), (1, vec![Some(2); 3]));
    assert_eq!(save(Vec::new()), (1, vec![None; 3]));
    assert_eq!(
        save(vec![run(1, 3, 1), run(2, 2, 2)]),
        (3, vec![Some(1), Some(2), Some(1)])
    );
}

#[test]
fn a_row_default_change_alone_is_saved() {
    let body = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="3" s="1" customFormat="1"/></sheetData>"#;
    let parsed = parse_workbook_with_package(&package(body, &[], false)).unwrap();
    let mut wb = parsed.workbook.clone();
    wb.sheets[0].row_styles.insert(2, 2);
    let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
    assert_eq!(
        parse_workbook(&saved).unwrap().sheets[0].row_styles,
        wb.sheets[0].row_styles
    );
}

/// assemble a one-sheet package around a worksheet body and optional shared
/// strings, so each test only spells out the part under exercise.
pub(super) fn package(
    worksheet_body: &str,
    shared: &[&str],
    date1904: bool,
) -> Vec<(String, Vec<u8>)> {
    let pr = if date1904 {
        r#"<workbookPr date1904="1"/>"#
    } else {
        ""
    };
    let workbook = format!(
        r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{pr}<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    );
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let worksheet = format!("<worksheet>{worksheet_body}</worksheet>");

    let mut parts = vec![
        ("xl/workbook.xml".to_string(), workbook.into_bytes()),
        (
            "xl/_rels/workbook.xml.rels".to_string(),
            rels.as_bytes().to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".to_string(),
            worksheet.into_bytes(),
        ),
    ];
    if !shared.is_empty() {
        let items: String = shared
            .iter()
            .map(|s| format!("<si><t>{s}</t></si>"))
            .collect();
        let sst = format!("<sst>{items}</sst>");
        parts.push(("xl/sharedStrings.xml".to_string(), sst.into_bytes()));
    }
    parts
}

fn cell_at(wb: &Workbook, a1: &str) -> Cell {
    let addr = CellRef::parse_a1(a1).unwrap();
    wb.sheets[0].cell(addr).cloned().unwrap_or_default()
}

#[test]
fn pattern_border_round_trip_all_tokens_and_colors() {
    for pattern in [
        "gray125",
        "gray0625",
        "mediumGray",
        "darkGray",
        "lightGray",
        "darkHorizontal",
        "darkVertical",
        "darkDown",
        "darkUp",
        "darkGrid",
        "darkTrellis",
        "lightHorizontal",
        "lightVertical",
        "lightDown",
        "lightUp",
        "lightGrid",
        "lightTrellis",
    ] {
        for border in [
            "thin",
            "medium",
            "dashed",
            "dotted",
            "thick",
            "double",
            "hair",
            "mediumDashed",
            "dashDot",
            "mediumDashDot",
            "dashDotDot",
            "mediumDashDotDot",
            "slantDashDot",
        ] {
            let fill_xml = format!(
                r#"<fill><patternFill patternType="{pattern}"><fgColor theme="4" tint="0.25"/><bgColor rgb="FF123456"/></patternFill></fill>"#
            );
            let border_xml =
                format!(r#"<border><top style="{border}"><color indexed="5"/></top></border>"#);
            let styles = format!(
                r#"<fills>{fill_xml}</fills><borders>{border_xml}</borders><cellXfs><xf fillId="0" borderId="0"/></cellXfs>"#
            );
            let parts = package_styled(
                r#"<sheetData><row r="1"><c r="A1" s="0"><v>1</v></c></row></sheetData>"#,
                Some(&styles),
                None,
            );
            let parsed = parse_workbook_with_package(&parts).unwrap();
            let workbook = &parsed.workbook;
            assert!(
                format!("{:?}", workbook.styles.fills[0]).starts_with("Pattern"),
                "{pattern}"
            );
            assert_eq!(
                workbook.styles.borders[0]
                    .top
                    .as_ref()
                    .unwrap()
                    .style
                    .as_sml(),
                border
            );
            let saved = serialize_workbook(workbook).unwrap();
            let xml = String::from_utf8(part_bytes(&saved, "xl/styles.xml")).unwrap();
            assert!(xml.contains(&fill_xml), "{xml}");
            assert!(
                xml.contains(&format!(
                    r#"<top style="{border}"><color indexed="5"/></top>"#
                )),
                "{xml}"
            );
            let reopened = parse_workbook(&saved).unwrap();
            assert_eq!(workbook.styles.fills, reopened.styles.fills);
            assert_eq!(workbook.styles.borders, reopened.styles.borders);
            let reused = serialize_workbook_with_package(workbook, &parsed.package).unwrap();
            assert_eq!(
                part_bytes(&reused, "xl/styles.xml"),
                part_bytes(&parts, "xl/styles.xml")
            );
        }
    }
}

#[test]
fn pattern_border_same_cell_bold_preserves_source_and_regenerated_styles() {
    let fill_xml = r#"<fill><patternFill patternType="lightUp"><fgColor rgb="FF123456"/><bgColor rgb="FFFEDCBA"/></patternFill></fill>"#;
    let border_xml = r#"<border><top style="mediumDashed"><color rgb="FF654321"/></top></border>"#;
    let styles = format!(
        r#"<fonts><font/></fonts><fills>{fill_xml}</fills><borders>{border_xml}</borders><cellXfs><xf fontId="0" fillId="0" borderId="0"/></cellXfs>"#
    );
    let parts = package_styled(
        r#"<sheetData><row r="1"><c r="A1" s="0"><v>1</v></c></row></sheetData>"#,
        Some(&styles),
        None,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut wb = parsed.workbook.clone();
    let mut format = wb.styles.cell_format(Some(0));
    format.font.bold = true;
    let style = wb.styles.intern_cell_format(&format).unwrap();
    wb.sheets[0].cell_mut(CellRef::new(0, 0)).unwrap().style = style;
    let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/styles.xml")).unwrap();
    assert!(xml.contains(fill_xml));
    assert!(xml.contains(border_xml));
    let saved = serialize_workbook(&wb).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/styles.xml")).unwrap();
    assert!(xml.contains(fill_xml), "{xml}");
    assert!(xml.contains(r#"<top style="mediumDashed">"#), "{xml}");
}

#[test]
fn gradient_fill_remains_unrendered_and_source_markup_survives_bold() {
    let fill = r#"<fill><gradientFill degree="90"><stop position="0"><color rgb="FF123456"/></stop><stop position="1"><color rgb="FFFEDCBA"/></stop></gradientFill></fill>"#;
    let styles = format!(r#"<fills>{fill}</fills><cellXfs><xf fillId="0"/></cellXfs>"#);
    let parts = package_styled(
        r#"<sheetData><row r="1"><c r="A1" s="0"><v>1</v></c></row></sheetData>"#,
        Some(&styles),
        None,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(parsed.workbook.styles.fills, [Fill::None]);
    let mut wb = parsed.workbook.clone();
    let mut format = wb.styles.cell_format(Some(0));
    format.font.bold = true;
    wb.sheets[0].cell_mut(CellRef::new(0, 0)).unwrap().style =
        wb.styles.intern_cell_format(&format).unwrap();
    let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
    assert!(
        String::from_utf8(part_bytes(&saved, "xl/styles.xml"))
            .unwrap()
            .contains(fill)
    );
}

#[test]
fn pattern_border_style_match_compares_background_and_border_tokens() {
    let styles = r#"<fills><fill><patternFill patternType="lightUp"><fgColor rgb="FF123456"/><bgColor rgb="FF000000"/></patternFill></fill><fill><patternFill patternType="lightUp"><fgColor rgb="FF123456"/><bgColor rgb="FFFFFFFF"/></patternFill></fill></fills><borders><border><top style="medium"/></border><border><top style="mediumDashed"/></border></borders><cellXfs><xf fillId="0" borderId="0"/><xf fillId="1" borderId="0"/><xf fillId="0" borderId="1"/></cellXfs>"#;
    let wb = parse_workbook(&package_styled("<sheetData/>", Some(styles), None)).unwrap();
    let styles = crate::patch::StyleMatch::new(&wb.styles, &wb.styles);
    assert!(!styles.equivalent(Some(0), Some(1)));
    assert!(!styles.equivalent(Some(0), Some(2)));
}

/// One sheet plus a table part reached through the worksheet relationships.
pub(super) fn package_with_table(table: &str) -> Vec<(String, Vec<u8>)> {
    let mut parts = package("<sheetData/>", &[], false);
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".to_string(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="/xl/tables/table1.xml"/></Relationships>"#.to_vec(),
    ));
    parts.push((
        "xl/tables/table1.xml".to_string(),
        table.as_bytes().to_vec(),
    ));
    parts
}

#[test]
fn reads_a_table_part_through_the_worksheet_relationships() {
    let table = r#"<table id="1" name="Sales" displayName="Sales" ref="B2:D12" totalsRowCount="1"><tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Extra_x000a_Cost"/><tableColumn id="3" name="_x005F_x0041_"/></tableColumns></table>"#;
    let wb = parse_workbook(&package_with_table(table)).unwrap();

    assert_eq!(wb.tables.len(), 1);
    let parsed = &wb.tables[0];
    assert_eq!(parsed.name, "Sales");
    assert_eq!(parsed.sheet, SheetId(0));
    assert_eq!(parsed.range.to_a1(), "B2:D12");
    assert_eq!(parsed.header_rows, 1);
    assert_eq!(parsed.totals_rows, 1);
    assert_eq!(parsed.columns, ["Region", "Extra\nCost", "_x0041_"]);
    assert_eq!(parsed.data_rows(), Some((2, 10)));
    assert_eq!(parsed.header_range(), Some((1, 1)));
    assert_eq!(parsed.totals_range(), Some((11, 11)));
    assert_eq!(
        wb.table("sALES").map(|table| table.name.as_str()),
        Some("Sales")
    );
}

#[test]
fn a_table_is_filtered_once_a_value_is_chosen() {
    let part = |filter: &str| {
        format!(
            r#"<table id="1" displayName="Sales" ref="B2:D12"><autoFilter ref="B2:D12">{filter}</autoFilter><tableColumns count="1"><tableColumn id="1" name="Region"/></tableColumns></table>"#
        )
    };
    for (filter, filtered) in [
        ("", false),
        (r#"<filterColumn colId="0" hiddenButton="1"/>"#, false),
        (
            r#"<sortState ref="B3:D12"><sortCondition ref="B3:B12" customList="top10"/></sortState>"#,
            false,
        ),
        (
            r#"<filterColumn colId="0"><filters><filter val="North"/></filters></filterColumn>"#,
            true,
        ),
        (
            r#"<filterColumn colId="1"><filters blank="1"/></filterColumn>"#,
            true,
        ),
        (
            r#"<filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="5"/></customFilters></filterColumn>"#,
            true,
        ),
        (
            r#"<filterColumn colId="1"><top10 val="3"/></filterColumn>"#,
            true,
        ),
        (
            r#"<filterColumn colId="0"><dynamicFilter type="today"/></filterColumn>"#,
            true,
        ),
        (
            r#"<filterColumn colId="0"><colorFilter dxfId="0"/></filterColumn>"#,
            true,
        ),
        (
            r#"<filterColumn colId="0"><iconFilter iconSet="3Arrows" iconId="0"/></filterColumn>"#,
            true,
        ),
        // as newer kinds of filters may stand there
        (
            r#"<filterColumn colId="0"><extLst><ext uri="{0}"><x14:iconFilter xmlns:x14="urn:14" iconSet="3Stars" iconId="0"/></ext></extLst></filterColumn>"#,
            true,
        ),
        (
            r#"<filterColumn colId="0"><mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x14"><x14:iconFilter xmlns:x14="urn:14" iconSet="3Stars" iconId="0"/></mc:Choice></mc:AlternateContent></filterColumn>"#,
            true,
        ),
    ] {
        let wb = parse_workbook(&package_with_table(&part(filter))).unwrap();
        assert_eq!(wb.tables[0].filtered, filtered, "{filter}");
        assert_eq!(wb.tables[0].columns, ["Region"], "{filter}");
    }
}

#[test]
fn a_table_part_without_a_usable_ref_or_name_is_skipped() {
    for table in [
        r#"<table id="1" displayName="Sales"><tableColumns/></table>"#,
        r#"<table id="1" displayName="Sales" ref="not-a-range"><tableColumns/></table>"#,
        r#"<table id="1" ref="A1:B2"><tableColumns/></table>"#,
    ] {
        let wb = parse_workbook(&package_with_table(table)).unwrap();
        assert!(wb.tables.is_empty(), "{table}");
    }
}

#[test]
fn table_bands_are_clamped_to_the_rows_the_ref_spans() {
    let table = r#"<table id="1" displayName="Sales" ref="A1:A2" headerRowCount="9" totalsRowCount="9"><tableColumns><tableColumn id="1" name="Only"/></tableColumns></table>"#;
    let wb = parse_workbook(&package_with_table(table)).unwrap();
    let parsed = &wb.tables[0];
    assert_eq!(parsed.header_rows, 2);
    assert_eq!(parsed.totals_rows, 0);
    assert_eq!(parsed.data_rows(), None);
}

#[test]
fn a_table_column_flood_is_refused() {
    let columns: String = (0..=crate::MAX_TABLE_COLUMNS)
        .map(|index| format!(r#"<tableColumn id="{index}" name="c{index}"/>"#))
        .collect();
    let table = format!(
        r#"<table id="1" displayName="Sales" ref="A1:B2"><tableColumns>{columns}</tableColumns></table>"#
    );
    assert!(matches!(
        parse_workbook(&package_with_table(&table)),
        Err(ParseError::Malformed(_))
    ));
}

#[test]
fn a_table_survives_the_round_trip_untouched() {
    let table = r#"<table id="1" displayName="Sales" ref="A1:B3"><tableColumns><tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount"/></tableColumns></table>"#;
    let parts = package_with_table(table);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let saved = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    let table_part = saved
        .iter()
        .find(|(path, _)| path == "xl/tables/table1.xml")
        .expect("table part is preserved");
    assert_eq!(table_part.1.as_slice(), table.as_bytes());
}

#[test]
fn parses_shared_string_number_formula_bool_error() {
    let body = r#"
        <sheetData>
            <row r="1" ht="30">
                <c r="A1" t="s"><v>0</v></c>
                <c r="B1"><v>2.5</v></c>
                <c r="C1"><f>A1&amp;B1</f><v>5</v></c>
                <c r="D1" t="b"><v>1</v></c>
                <c r="E1" t="e"><v>#DIV/0!</v></c>
            </row>
        </sheetData>
        <mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>
        <cols><col min="2" max="3" width="12.5"/></cols>
    "#;
    let wb = parse_workbook(&package(body, &["hello"], false)).unwrap();

    assert_eq!(wb.sheets.len(), 1);
    assert_eq!(wb.sheets[0].name, "Sheet1");
    assert_eq!(
        cell_at(&wb, "A1").value,
        CellValue::Text {
            value: "hello".into()
        }
    );
    assert_eq!(cell_at(&wb, "B1").value, CellValue::Number { value: 2.5 });

    let c1 = cell_at(&wb, "C1");
    assert_eq!(c1.value, CellValue::Number { value: 5.0 });
    assert_eq!(c1.formula.as_deref(), Some("A1&B1"));

    assert_eq!(cell_at(&wb, "D1").value, CellValue::Bool { value: true });
    assert_eq!(
        cell_at(&wb, "E1").value,
        CellValue::Error {
            value: ErrorValue::Div0
        }
    );

    assert_eq!(wb.sheets[0].merges.len(), 1);
    assert_eq!(wb.sheets[0].merges[0].to_a1(), "A1:B2");
    assert_eq!(wb.sheets[0].col_widths.get(&1), Some(&12.5));
    assert_eq!(wb.sheets[0].col_widths.get(&2), Some(&12.5));
    assert_eq!(wb.sheets[0].row_heights.get(&0), Some(&30.0));
}

#[test]
fn parses_absolute_and_relative_concatenation() {
    for formula in [
        r#"$B$6&"A"&$B$4&"B"&$D$2"#,
        r#"B6&"A"&B4&"B"&D2"#,
        r#"$B6&"A"&B$4&"B"&D2"#,
    ] {
        let body = format!(
            r#"<sheetData><row r="1"><c r="A1" t="str"><f>{}</f><v/></c></row></sheetData>"#,
            formula.replace('&', "&amp;")
        );
        let wb = parse_workbook(&package(&body, &[], false)).unwrap();
        assert_eq!(cell_at(&wb, "A1").formula.as_deref(), Some(formula));
    }
}

#[test]
fn expands_shared_formulas_and_preserves_source_until_edited() {
    let mut parts = package("", &[], false);
    let source = include_bytes!("../tests/fixtures/shared-formulas.xml");
    parts[2].1 = source.to_vec();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    for address in ["A1", "A2", "A3"] {
        assert_eq!(
            cell_at(&parsed.workbook, address).formula.as_deref(),
            Some(r#"$B$6&"A"&$B$4&"B"&$D$2"#)
        );
    }
    let unchanged = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    assert_eq!(part_bytes(&unchanged, "xl/worksheets/sheet1.xml"), source);
    let mut edited = parsed.workbook.clone();
    edited.sheets[0].set_cell(
        CellRef::parse_a1("C1").unwrap(),
        Cell {
            value: CellValue::Number { value: 7.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&edited, &parsed.package).unwrap();
    let reopened = parse_workbook(&saved).unwrap();
    for address in ["A1", "A2", "A3"] {
        assert_eq!(
            cell_at(&reopened, address).formula,
            cell_at(&edited, address).formula
        );
    }
}

#[test]
fn package_save_borrows_unchanged_parts() {
    let workbook = r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets></workbook>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>"#;
    let body = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    let parts: Vec<(String, Vec<u8>)> = vec![
        ("xl/workbook.xml".into(), workbook.as_bytes().to_vec()),
        (
            "xl/_rels/workbook.xml.rels".into(),
            rels.as_bytes().to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".into(),
            format!("<worksheet>{body}</worksheet>").into_bytes(),
        ),
        (
            "xl/worksheets/sheet2.xml".into(),
            format!("<worksheet>{body}</worksheet>").into_bytes(),
        ),
    ];
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let origins = vec![Some(0), Some(1)];
    let shared = vec![
        parsed.package.source_shared_string_cells(0),
        parsed.package.source_shared_string_cells(1),
    ];

    let saved = serialize_workbook_with_package_and_origins_after_edits(
        &parsed.workbook,
        &parsed.package,
        &origins,
        &shared,
        SaveEdits::default(),
    )
    .unwrap();
    assert!(
        saved
            .iter()
            .all(|(_, bytes)| matches!(bytes, std::borrow::Cow::Borrowed(_)))
    );

    let mut edited = parsed.workbook.clone();
    edited.sheets[0].set_cell(
        CellRef::parse_a1("B2").unwrap(),
        Cell {
            value: CellValue::Number { value: 5.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package_and_origins_after_edits(
        &edited,
        &parsed.package,
        &origins,
        &shared,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    let mut borrowed = 0;
    for (path, bytes) in &saved {
        if path == "xl/worksheets/sheet1.xml" {
            assert!(matches!(bytes, std::borrow::Cow::Owned(_)), "{path}");
        }
        if path == "xl/worksheets/sheet2.xml" {
            assert!(matches!(bytes, std::borrow::Cow::Borrowed(_)), "{path}");
        }
        if matches!(bytes, std::borrow::Cow::Borrowed(_)) {
            borrowed += 1;
        }
    }
    assert!(borrowed > 0, "unchanged parts must stay borrowed");
}

const CALC_PR: &str = r#"<calcPr calcId="191029"/>"#;
const FULL_CALC_PR: &str = r#"<calcPr calcId="191029" fullCalcOnLoad="1"/>"#;
const PLAIN_BODY: &str = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>label</t></is></c><c r="B1"><v>2</v></c></row></sheetData>"#;

fn calc_package(body: &str, calc_pr: &str) -> Vec<(String, Vec<u8>)> {
    let mut parts = package(body, &[], false);
    parts[0].1 = format!(
        r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>{calc_pr}</workbook>"#
    )
    .into_bytes();
    parts
}

fn workbook_xml_after_edit(parts: &[(String, Vec<u8>)], at: &str, cell: Cell) -> String {
    let parsed = parse_workbook_with_package(parts).unwrap();
    let mut edited = parsed.workbook.clone();
    edited.sheets[0].set_cell(CellRef::parse_a1(at).unwrap(), cell);
    let saved = serialize_workbook_with_package(&edited, &parsed.package).unwrap();
    String::from_utf8(part_bytes(&saved, "xl/workbook.xml")).unwrap()
}

fn text_cell(value: &str) -> Cell {
    Cell {
        value: CellValue::Text {
            value: value.to_owned(),
        },
        ..Cell::default()
    }
}

#[test]
fn an_edit_without_formulas_keeps_the_source_calc_pr() {
    let xml = workbook_xml_after_edit(
        &calc_package(PLAIN_BODY, CALC_PR),
        "A1",
        text_cell("edited"),
    );
    assert!(xml.contains(CALC_PR), "{xml}");
    let xml = workbook_xml_after_edit(&calc_package(PLAIN_BODY, ""), "A1", text_cell("edited"));
    assert!(!xml.contains("calcPr"), "{xml}");
}

#[test]
fn an_edit_beside_a_formula_still_requests_a_full_calc_on_load() {
    let body = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row></sheetData>"#;
    let xml = workbook_xml_after_edit(&calc_package(body, CALC_PR), "C1", text_cell("edited"));
    assert!(xml.contains(FULL_CALC_PR), "{xml}");
}

#[test]
fn an_edit_that_adds_a_formula_requests_a_full_calc_on_load() {
    let formula = Cell {
        value: CellValue::Number { value: 4.0 },
        formula: Some("B1*2".to_owned()),
        ..Cell::default()
    };
    let xml = workbook_xml_after_edit(&calc_package(PLAIN_BODY, CALC_PR), "C1", formula);
    assert!(xml.contains(FULL_CALC_PR), "{xml}");
}

/// The model reads no cells from a macrosheet, so its formulas go unseen.
#[test]
fn an_edit_beside_a_macrosheet_requests_a_full_calc_on_load() {
    let mut parts = calc_package(PLAIN_BODY, CALC_PR);
    parts[0].1 = String::from_utf8(parts[0].1.clone())
        .unwrap()
        .replace(
            "</sheets>",
            r#"<sheet name="Macro1" sheetId="2" r:id="rId2"/></sheets>"#,
        )
        .into_bytes();
    parts[1].1 = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" Target="macrosheets/sheet1.xml"/></Relationships>"#.to_vec();
    parts.push((
        "xl/macrosheets/sheet1.xml".to_owned(),
        br#"<xm:macrosheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData><row r="1"><c r="A1"><f>Sheet1!B1*2</f><v>4</v></c></row></sheetData></xm:macrosheet>"#.to_vec(),
    ));
    let xml = workbook_xml_after_edit(&parts, "A1", text_cell("edited"));
    assert!(xml.contains(FULL_CALC_PR), "{xml}");
}

/// The model keeps the Fallback's literal, so the Choice's formula goes unseen.
#[test]
fn an_edit_beside_an_alternate_content_formula_requests_a_full_calc_on_load() {
    let mut parts = two_sheet_package(
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
        r#"<sheetData><row r="1"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><c r="A1"><f>Sheet1!A1*2</f><v>2</v></c></mc:Choice><mc:Fallback><c r="A1"><v>2</v></c></mc:Fallback></mc:AlternateContent></row></sheetData>"#,
    );
    parts[0].1 = String::from_utf8(parts[0].1.clone())
        .unwrap()
        .replace("</workbook>", &format!("{CALC_PR}</workbook>"))
        .into_bytes();
    let precedent = Cell {
        value: CellValue::Number { value: 5.0 },
        ..Cell::default()
    };
    let xml = workbook_xml_after_edit(&parts, "A1", precedent);
    assert!(xml.contains(FULL_CALC_PR), "{xml}");
}

#[test]
fn shared_formulas_resolve_late_masters_and_leave_unshared_cells_alone() {
    let body = r#"<sheetData>
        <row r="1"><c r="A1"><f t="shared" si="7">999</f><v>10</v></c></row>
        <row r="2"><c r="A2"><f>99</f><v>99</v></c><c r="B2"><f t="shared" si="7" ref="A1:C3">A1+$A1+A$1+$A$1</f><v>20</v></c></row>
        <row r="3"><c r="A3"><v>55</v></c><c r="C3"><f t="shared" si="7"/><v>30</v></c></row>
    </sheetData>"#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    assert_eq!(
        cell_at(&wb, "A1").formula.as_deref(),
        Some("#REF!+#REF!+#REF!+$A$1")
    );
    assert_eq!(cell_at(&wb, "A1").value, CellValue::Number { value: 10.0 });
    assert_eq!(
        cell_at(&wb, "C3").formula.as_deref(),
        Some("B2+$A2+B$1+$A$1")
    );
    assert_eq!(cell_at(&wb, "C3").value, CellValue::Number { value: 30.0 });
    assert_eq!(cell_at(&wb, "A2").formula.as_deref(), Some("99"));
    assert_eq!(cell_at(&wb, "A3").formula, None);
    assert_eq!(wb.sheets[0].iter_cells().count(), 5);
}

#[test]
fn shared_formula_indices_are_scoped_to_each_worksheet() {
    let first = r#"<sheetData><row r="1"><c r="A1"><f t="shared" si="0" ref="A1:B1">C1</f></c><c r="B1"><f t="shared" si="0"/></c></row></sheetData>"#;
    let second = first.replace(">C1</f>", ">$C$9</f>");
    let wb = parse_workbook(&two_sheet_package(first, &second)).unwrap();
    let address = CellRef::parse_a1("B1").unwrap();
    assert_eq!(
        wb.sheets[0].cell(address).unwrap().formula.as_deref(),
        Some("D1")
    );
    assert_eq!(
        wb.sheets[1].cell(address).unwrap().formula.as_deref(),
        Some("$C$9")
    );
}

#[test]
fn shared_formula_ranges_do_not_allocate_implicit_cells() {
    let body = r#"<sheetData><row r="1"><c r="A1"><f t="shared" si="0" ref="A1:XFD1048576">1</f></c></row></sheetData>"#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    assert_eq!(wb.sheets[0].iter_cells().count(), 1);
}

#[test]
fn malformed_shared_groups_fail_instead_of_losing_formulas() {
    for cells in [
        r#"<c r="A1"><f t="shared" si="0"/></c>"#,
        r#"<c r="A1"><f t="shared" ref="A1:A2">1</f></c>"#,
        r#"<c r="A1"><f t="shared" si="-1" ref="A1:A2">1</f></c>"#,
        r#"<c r="A1"><f t="shared" si="4294967296" ref="A1:A2">1</f></c>"#,
        r#"<c r="A1"><f t="shared" si="0" ref="B1:B2">1</f></c>"#,
        r#"<c r="A1"><f t="shared" si="0" ref="A1:A2"/></c>"#,
        r#"<c r="A1"><f t="shared" si="0" ref="A1:A2">1</f></c><c r="B1"><f t="shared" si="0"/></c>"#,
        r#"<c r="A1"><f t="shared" si="0" ref="A1:B1">1</f></c><c r="B1"><f t="shared" si="0" ref="A1:B1">2</f></c>"#,
    ] {
        let body = format!("<sheetData><row r=\"1\">{cells}</row></sheetData>");
        assert!(
            matches!(
                parse_workbook(&package(&body, &[], false)),
                Err(ParseError::Malformed(_))
            ),
            "{cells}"
        );
    }
}

#[test]
fn reads_a_valueless_inline_string_cell_as_blank() {
    let body = r#"<sheetData><row r="1"><c r="A1" s="2" t="inlineStr"/><c r="B1" t="inlineStr"><is><t></t></is></c></row></sheetData>"#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    assert_eq!(cell_at(&wb, "A1").value, CellValue::Empty);
    assert_eq!(cell_at(&wb, "A1").style, Some(2));
    assert_eq!(
        cell_at(&wb, "B1").value,
        CellValue::Text {
            value: String::new()
        }
    );
}

#[test]
fn parses_inline_string() {
    let body = r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>inline &lt;here&gt;</t></is></c></row></sheetData>"#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    assert_eq!(
        cell_at(&wb, "A1").value,
        CellValue::Text {
            value: "inline <here>".into()
        }
    );
}

#[test]
fn hidden_rows_and_columns_have_zero_render_extent() {
    let body = r#"
        <cols>
            <col min="2" max="3" width="12.5" hidden="1"/>
            <col min="4" max="4" hidden="1"/>
        </cols>
        <sheetData>
            <row r="2" ht="30" hidden="1"/>
            <row r="3" hidden="1"/>
        </sheetData>
    "#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    let sheet = &wb.sheets[0];
    assert_eq!(sheet.col_widths.get(&1), Some(&0.0));
    assert_eq!(sheet.col_widths.get(&2), Some(&0.0));
    assert_eq!(sheet.col_widths.get(&3), Some(&0.0));
    assert_eq!(sheet.row_heights.get(&1), Some(&0.0));
    assert_eq!(sheet.row_heights.get(&2), Some(&0.0));
    assert_eq!(sheet.hidden_col_widths.get(&1), Some(&12.5));
    assert_eq!(sheet.hidden_col_widths.get(&2), Some(&12.5));
    assert_eq!(sheet.hidden_col_widths.get(&3), None);
    assert_eq!(sheet.hidden_row_heights.get(&1), Some(&30.0));
    assert_eq!(sheet.hidden_row_heights.get(&2), None);
}

#[test]
fn hiding_resized_axes_writes_visibility_without_erasing_authored_sizes() {
    let body = r#"<cols><col min="1" max="1" width="24" customWidth="1"/></cols><sheetData><row r="1" ht="30" customHeight="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    let parsed = parse_workbook_with_package(&package(body, &[], false)).unwrap();
    let mut workbook = parsed.workbook;
    let sheet = &mut workbook.sheets[0];
    sheet.col_widths.insert(0, 0.0);
    sheet.row_heights.insert(0, 0.0);
    sheet.hidden_col_widths.insert(0, 24.0);
    sheet.hidden_row_heights.insert(0, 30.0);
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(
        xml.contains(r#"width="24" customWidth="1" hidden="1""#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"ht="30" customHeight="1" hidden="1""#),
        "{xml}"
    );
    let reopened = parse_workbook(&saved).unwrap();
    assert_eq!(reopened.sheets[0].hidden_col_widths.get(&0), Some(&24.0));
    assert_eq!(reopened.sheets[0].hidden_row_heights.get(&0), Some(&30.0));
}

/// a negative `<col>` width is unrenderable, so the model narrows it to zero
/// while the authored attribute survives a save untouched.
#[test]
fn negative_column_width_narrows_to_zero_and_saves_verbatim() {
    let body = r#"<cols><col min="1" max="1" width="-0.42" customWidth="1"/><col min="2" max="2" width="12.5" customWidth="1"/></cols><sheetData/>"#;
    let parts = package(body, &[], false);
    let source = parts[2].1.clone();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let sheet = &parsed.workbook.sheets[0];
    assert_eq!(sheet.col_widths.get(&0), Some(&0.0));
    assert_eq!(sheet.col_widths.get(&1), Some(&12.5));
    let saved = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    assert_eq!(part_bytes(&saved, "xl/worksheets/sheet1.xml"), source);
}

/// Excel opens a `<col>` wider than its 255-character limit at that limit, so
/// the model holds 255 while the authored attribute survives a save untouched.
#[test]
fn oversized_column_width_caps_at_excel_limit_and_saves_verbatim() {
    let body = r#"<cols><col min="2" max="2" width="300" customWidth="1"/><col min="3" max="3" width="255" customWidth="1"/></cols><sheetData/>"#;
    let parts = package(body, &[], false);
    let source = parts[2].1.clone();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let sheet = &parsed.workbook.sheets[0];
    assert_eq!(sheet.col_widths.get(&1), Some(&255.0));
    assert_eq!(sheet.col_widths.get(&2), Some(&255.0));
    let saved = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    assert_eq!(part_bytes(&saved, "xl/worksheets/sheet1.xml"), source);
}

#[test]
fn a_column_style_run_survives_without_a_width() {
    let body = r#"
        <cols>
            <col min="1" max="16384" style="7"/>
            <col min="2" max="3" width="12.5" style="9" customWidth="1"/>
        </cols>
        <sheetData/>
    "#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    let sheet = &wb.sheets[0];
    assert_eq!(
        sheet.col_styles,
        vec![
            ColStyle {
                first: 0,
                last: 16383,
                xf: 7
            },
            ColStyle {
                first: 1,
                last: 2,
                xf: 9
            },
        ]
    );
    assert_eq!(sheet.col_style(0), Some(7));
    assert_eq!(sheet.col_style(2), Some(9));
    assert_eq!(sheet.col_widths.get(&0), None);
    assert_eq!(sheet.col_widths.get(&1), Some(&12.5));
}

#[test]
fn a_worksheet_past_the_column_style_cap_is_refused() {
    let runs: String = (1..=crate::MAX_COL_STYLES + 1)
        .map(|i| format!(r#"<col min="{i}" max="{i}" style="1"/>"#))
        .collect();
    let body = format!("<cols>{runs}</cols><sheetData/>");
    assert!(matches!(
        parse_workbook(&package(&body, &[], false)),
        Err(ParseError::TooManyColumnStyles)
    ));
}

#[test]
fn flattens_rich_run_shared_string() {
    let sst = "<sst><si><r><t>Hello </t></r><r><t>World</t></r></si></sst>";
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_string(), sst.as_bytes().to_vec()));
    let wb = parse_workbook(&parts).unwrap();
    assert_eq!(
        cell_at(&wb, "A1").value,
        CellValue::Text {
            value: "Hello World".into()
        }
    );
}

#[test]
fn records_which_shared_strings_carry_runs() {
    let sst = "<sst>\n  <si><t>plain</t></si>\n  <si>\n    <r><rPr><b/></rPr><t>Bold</t></r>\n    <r><t> tail &amp; more</t></r>\n  </si>\n  <si><t xml:space=\"preserve\"> spaced </t><rPh><t>ph</t></rPh></si>\n</sst>";
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_string(), sst.as_bytes().to_vec()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(
        parsed.workbook.shared_strings,
        ["plain", "\n    Bold\n     tail & more\n  ", " spaced "]
    );
    assert!(!parsed.package.shared_string_is_rich(0));
    assert!(parsed.package.shared_string_is_rich(1));
    assert!(!parsed.package.shared_string_is_rich(2));
    let mut truncated = package("<sheetData/>", &[], false);
    truncated.push((
        "xl/sharedStrings.xml".to_string(),
        b"<sst><si><t>open".to_vec(),
    ));
    assert!(parse_workbook(&truncated).is_err());
}

fn phonetic_string_package(shared: &str, inline: &str) -> Vec<(String, Vec<u8>)> {
    let sst = format!(r#"<sst><si><t>A</t><rPh sb="0" eb="1"><t>{shared}</t></rPh></si></sst>"#);
    let body = format!(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>B</t><rPh sb="0" eb="1"><t>{inline}</t></rPh></is></c></row></sheetData>"#
    );
    let mut parts = package(&body, &[], false);
    parts.push(("xl/sharedStrings.xml".to_string(), sst.into_bytes()));
    parts
}

#[test]
fn rejects_unknown_entities_in_shared_and_inline_phonetic_text() {
    for (shared, inline) in [("&bogus;", "&amp;"), ("&amp;", "&bogus;")] {
        let parts = phonetic_string_package(shared, inline);
        assert!(
            matches!(
                parse_workbook(&parts),
                Err(ParseError::Malformed(message)) if message.contains("&bogus;")
            ),
            "shared={shared}, inline={inline}"
        );
    }
}

#[test]
fn rejects_invalid_utf8_in_shared_and_inline_phonetic_text() {
    for reading in ["~", "<![CDATA[~]]>"] {
        for path in ["xl/sharedStrings.xml", "xl/worksheets/sheet1.xml"] {
            let mut parts = phonetic_string_package(reading, reading);
            let (_, bytes) = parts.iter_mut().find(|(name, _)| name == path).unwrap();
            let marker = bytes.iter().position(|&byte| byte == b'~').unwrap();
            bytes[marker] = 0xff;
            assert!(
                matches!(parse_workbook(&parts), Err(ParseError::Xml(_))),
                "{path}, reading={reading}"
            );
        }
    }
}

#[test]
fn accepts_defined_phonetic_entities_without_appending_them_to_cell_text() {
    let wb = parse_workbook(&phonetic_string_package("&amp;", "&amp;")).unwrap();
    for (address, base) in [("A1", "A"), ("B1", "B")] {
        assert_eq!(
            cell_at(&wb, address).value,
            CellValue::Text {
                value: base.to_string()
            }
        );
    }
}

fn sources_package() -> Vec<(String, Vec<u8>)> {
    let workbook = r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Shown" sheetId="1" r:id="rId1"/><sheet name="Hidden" sheetId="2" state="hidden" r:id="rId2"/><sheet name="Deep" sheetId="3" state="veryHidden" r:id="rId3"/><sheet name="Odd" sheetId="4" state="folded" r:id="rId4"/><sheet name="Chart" sheetId="5" r:id="rId5"/></sheets></workbook>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>"#;
    let sheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/broken.xml"/></Relationships>"#;
    let anchor = |from: &str| {
        format!(
            "<xdr:twoCellAnchor><xdr:from><xdr:col>{from}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
        )
    };
    let drawing = format!(
        concat!(
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">"#,
            r#"{a}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Note box" descr="A note" title="Box" hidden="1"/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"#,
            r#"{b}<mc:AlternateContent><mc:Choice Requires="a14"><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="3" name="Group"/></xdr:nvGrpSpPr></xdr:grpSp></mc:Choice><mc:Fallback/></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>"#,
            r#"<mc:AlternateContent><mc:Choice Requires="x14">{c}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="Wrapped"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rIdImg"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></mc:Choice></mc:AlternateContent>"#,
            r#"<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Smart"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>"#,
            r#"</xdr:wsDr>"#
        ),
        a = anchor("1"),
        b = anchor("2"),
        c = anchor("3"),
    );
    let worksheet = r#"<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><conditionalFormatting sqref="A1"/><dataValidations count="0"/><drawing r:id="rId1"/></worksheet>"#;
    let plain = "<worksheet><sheetData/></worksheet>";
    [
        ("xl/workbook.xml", workbook.to_owned()),
        ("xl/_rels/workbook.xml.rels", rels.to_owned()),
        ("xl/worksheets/sheet1.xml", worksheet.to_owned()),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels.to_owned()),
        ("xl/worksheets/sheet2.xml", plain.to_owned()),
        ("xl/worksheets/sheet3.xml", plain.to_owned()),
        ("xl/worksheets/sheet4.xml", plain.to_owned()),
        ("xl/chartsheets/sheet1.xml", "<chartsheet/>".to_owned()),
        ("xl/drawings/drawing1.xml", drawing),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>"#.to_owned(),
        ),
        ("xl/drawings/broken.xml", "<xdr:wsDr".to_owned()),
        (
            "xl/comments1.xml",
            "<comments><commentList><comment ref=\"A1\"/><comment ref=\"B1\"/></commentList></comments>".to_owned(),
        ),
        (
            "xl/threadedComments/threadedComment1.xml",
            "<ThreadedComments><threadedComment ref=\"A1\"/></ThreadedComments>".to_owned(),
        ),
    ]
    .into_iter()
    .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
    .collect()
}

#[test]
fn reports_source_sheet_visibility_kind_and_part() {
    use crate::{SheetVisibility, SourceSheetKind};
    let parsed = parse_workbook_with_package(&sources_package()).unwrap();
    let package = &parsed.package;
    let visibility = (0..5)
        .map(|index| package.source_sheet_visibility(index).unwrap())
        .collect::<Vec<_>>();
    assert_eq!(
        visibility,
        [
            SheetVisibility::Visible,
            SheetVisibility::Hidden,
            SheetVisibility::VeryHidden,
            SheetVisibility::Unknown,
            SheetVisibility::Visible,
        ]
    );
    assert_eq!(
        package.source_sheet_kind(0),
        Some(SourceSheetKind::Worksheet)
    );
    assert_eq!(
        package.source_sheet_kind(4),
        Some(SourceSheetKind::Chartsheet)
    );
    assert_eq!(
        package.source_sheet_part(4),
        Some("xl/chartsheets/sheet1.xml")
    );
    assert_eq!(package.source_sheet_visibility(5), None);
}

#[test]
fn inventories_drawing_objects_comments_and_dropped_features() {
    use crate::DrawingObjectKind;
    use xlsx_model::ChartAnchor;
    let parsed = parse_workbook_with_package(&sources_package()).unwrap();
    let mut budget = ample();
    let inventory = parsed.package.source_sheet_inventory(0, &mut budget);
    assert_eq!(inventory.limited, None);
    assert_eq!(inventory.comments, 2);
    assert_eq!(inventory.threaded_comments, 1);
    assert_eq!(
        inventory.features,
        ["conditional formatting", "data validation", "pivot tables"]
    );
    assert!(inventory.unreadable_parts.is_empty());
    let mut objects = Vec::new();
    let mut unreadable = Vec::new();
    let finished = parsed
        .package
        .visit_source_sheet_objects(0, &mut ample(), |item| {
            match item {
                crate::SourceObject::Object(object) => objects.push(object),
                crate::SourceObject::Unreadable(part) => unreadable.push(part),
                crate::SourceObject::Limited(part) => panic!("{part} hit a limit"),
            }
            std::ops::ControlFlow::Continue(())
        });
    assert!(finished.is_continue());
    assert_eq!(unreadable, ["xl/drawings/broken.xml"]);
    let mut seen = 0;
    let stopped = parsed
        .package
        .visit_source_sheet_objects(0, &mut ample(), |_| {
            seen += 1;
            if seen == 2 {
                std::ops::ControlFlow::Break(())
            } else {
                std::ops::ControlFlow::Continue(())
            }
        });
    assert!(stopped.is_break() && seen == 2);
    assert_eq!(
        objects
            .iter()
            .map(|object| (object.kind, object.ordinal, object.anchor_index))
            .collect::<Vec<_>>(),
        [
            (DrawingObjectKind::Shape, 0, Some(0)),
            (DrawingObjectKind::Group, 1, Some(1)),
            (DrawingObjectKind::Picture, 2, None),
            (DrawingObjectKind::Diagram, 3, Some(2)),
        ]
    );
    assert_eq!(objects[0].name.as_deref(), Some("Note box"));
    assert_eq!(objects[0].description.as_deref(), Some("A note"));
    assert_eq!(objects[0].title.as_deref(), Some("Box"));
    assert!(objects[0].hidden);
    assert!(matches!(
        objects[0].anchor,
        Some(ChartAnchor::TwoCell { from, .. }) if from.col == 1 && from.row == 1
    ));
    assert_eq!(objects[2].target.as_deref(), Some("xl/media/image1.png"));
    assert!(matches!(
        objects[3].anchor,
        Some(ChartAnchor::Absolute { .. })
    ));
    assert_eq!(
        parsed.package.source_sheet_inventory(1, &mut ample()),
        crate::SheetInventory::default()
    );
}

fn ample() -> crate::InspectionBudget {
    crate::InspectionBudget {
        nodes: u64::MAX,
        bytes: u64::MAX,
    }
}

#[test]
fn inspection_stops_where_the_budget_runs_out() {
    let parsed = parse_workbook_with_package(&sources_package()).unwrap();
    let package = &parsed.package;
    let mut full = ample();
    package.source_sheet_inventory(0, &mut full);
    let _ =
        package.visit_source_sheet_objects(0, &mut full, |_| std::ops::ControlFlow::Continue(()));
    let spent = u64::MAX - full.nodes;
    assert!(spent > 40, "{spent}");

    let mut small = crate::InspectionBudget {
        nodes: 12,
        bytes: u64::MAX,
    };
    let inventory = package.source_sheet_inventory(0, &mut small);
    assert_eq!(
        inventory.limited.as_deref(),
        Some("xl/worksheets/_rels/sheet1.xml.rels")
    );
    assert_eq!(small.nodes, 0);
    assert_eq!(inventory.comments, 0);

    let mut visit_cost = ample();
    let _ = package
        .visit_source_sheet_objects(0, &mut visit_cost, |_| std::ops::ControlFlow::Continue(()));
    let visit_cost = u64::MAX - visit_cost.nodes;
    for nodes in [1, 20, visit_cost - 1] {
        let mut budget = crate::InspectionBudget {
            nodes,
            bytes: u64::MAX,
        };
        let mut seen = Vec::new();
        let stopped = package.visit_source_sheet_objects(0, &mut budget, |item| {
            seen.push(item);
            std::ops::ControlFlow::Continue(())
        });
        assert!(stopped.is_break(), "{nodes}");
        assert!(
            matches!(seen.as_slice(), [crate::SourceObject::Limited(_)]),
            "{nodes}: {seen:?}"
        );
    }

    let mut bytes = crate::InspectionBudget {
        nodes: u64::MAX,
        bytes: 10,
    };
    assert!(
        package
            .source_sheet_inventory(0, &mut bytes)
            .limited
            .is_some()
    );
}

#[test]
fn a_drawing_past_the_depth_cap_is_a_limit_and_malformed_xml_is_unreadable() {
    let mut parts = sources_package();
    let nested = format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">{}{}</xdr:wsDr>"#,
        "<xdr:grpSp>".repeat(70),
        "</xdr:grpSp>".repeat(70)
    );
    parts
        .iter_mut()
        .find(|(name, _)| name == "xl/drawings/drawing1.xml")
        .unwrap()
        .1 = nested.into_bytes();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut seen = Vec::new();
    let _ = parsed
        .package
        .visit_source_sheet_objects(0, &mut ample(), |item| {
            seen.push(item);
            std::ops::ControlFlow::Continue(())
        });
    assert!(matches!(
        seen.as_slice(),
        [crate::SourceObject::Limited(part)] if part == "xl/drawings/drawing1.xml"
    ));
}

#[test]
fn a_drawing_missing_from_the_package_is_unreadable() {
    let mut parts = sources_package();
    parts.retain(|(name, _)| name != "xl/drawings/drawing1.xml");
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut seen = Vec::new();
    let finished = parsed
        .package
        .visit_source_sheet_objects(0, &mut ample(), |item| {
            seen.push(item);
            std::ops::ControlFlow::Continue(())
        });
    assert!(finished.is_continue());
    assert_eq!(
        seen,
        [
            crate::SourceObject::Unreadable("xl/drawings/drawing1.xml".to_owned()),
            crate::SourceObject::Unreadable("xl/drawings/broken.xml".to_owned()),
        ]
    );
}

#[test]
fn records_uncached_formulas_and_rich_inline_strings() {
    let parts = package(
        concat!(
            r#"<sheetData><row r="1"><c r="A1" t="b"><f>TRUE()</f></c><c r="B1" t="str"><f>"x"</f></c>"#,
            r#"<c r="C1"><f>1+1</f><v>2</v></c><c r="D1" t="str"><f>"y"</f><v></v></c>"#,
            r#"<c r="E1" t="inlineStr"><is><r><rPr><b/></rPr><t>Bo</t></r><r><t>ld</t></r></is></c>"#,
            r#"<c r="F1" t="inlineStr"><is><t>plain</t></is></c></row></sheetData>"#
        ),
        &[],
        false,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let facts = parsed.package.source_cell_facts(0).unwrap();
    assert_eq!(
        facts.uncached_formulas.iter().copied().collect::<Vec<_>>(),
        [(0, 0), (0, 1)]
    );
    assert_eq!(
        facts.rich_inline.iter().collect::<Vec<_>>(),
        [(&(0, 4), &"Bold".to_owned())]
    );
    assert_eq!(
        cell_at(&parsed.workbook, "A1").value,
        CellValue::Bool { value: false }
    );
}

#[test]
fn records_blank_results() {
    let parts = package(
        r#"<sheetData><row r="1"><c r="A1"><f>1</f><v/></c><c r="B1" t="str"><f>""</f><v></v></c><c r="C1" t="b"/><c r="D1" s="1"/><c r="E1"><v>3</v></c></row></sheetData>"#,
        &[],
        false,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let facts = parsed.package.source_cell_facts(0).unwrap();
    assert_eq!(
        facts.blank_results.iter().copied().collect::<Vec<_>>(),
        [(0, 0), (0, 1), (0, 2)]
    );
}

#[test]
fn honors_1904_date_system() {
    let wb = parse_workbook(&package("<sheetData/>", &[], true)).unwrap();
    assert_eq!(wb.date_system, DateSystem::V1904);
    let wb = parse_workbook(&package("<sheetData/>", &[], false)).unwrap();
    assert_eq!(wb.date_system, DateSystem::V1900);
}

#[test]
fn reads_iso_dates_as_serial_numbers() {
    let read = |text: &str, date1904: bool| {
        let body =
            format!(r#"<sheetData><row r="1"><c r="A1" t="d"><v>{text}</v></c></row></sheetData>"#);
        cell_at(
            &parse_workbook(&package(&body, &[], date1904)).unwrap(),
            "A1",
        )
        .value
    };
    for (text, value) in [
        ("2023-03-20", 45_005.0),
        (" 2023-03-20Z ", 45_005.0),
        ("2023-03-20T12:00", 45_005.5),
        ("2023-03-20T06:00:00", 45_005.25),
        ("2023-03-20T18:00:00.000Z", 45_005.75),
        ("2024-02-29", 45_351.0),
        ("9999-12-31", 2_958_465.0),
    ] {
        assert_eq!(read(text, false), CellValue::Number { value }, "{text}");
        let value = value - 1_462.0;
        assert_eq!(read(text, true), CellValue::Number { value }, "{text}");
    }
    for (text, value) in [
        ("06:00", 0.25),
        ("12:00:00Z", 0.5),
        ("00:00:00.5", 0.5 / 86_400.0),
        ("45005", 45_005.0),
    ] {
        for date1904 in [false, true] {
            assert_eq!(read(text, date1904), CellValue::Number { value }, "{text}");
        }
    }
    for (text, date1904, value) in [
        ("12:34:59.999999999999999", false, 45_300.0 / 86_400.0),
        ("23:59:59.99999999999999999", false, 1_f64.next_down()),
        ("2023-03-20T23:59:59.9999999", false, 45_006_f64.next_down()),
        (
            "9999-12-31T23:59:59.9999999Z",
            false,
            2_958_466_f64.next_down(),
        ),
        ("1899-12-31T12:00:00", false, 0.5),
        ("1900-01-01", false, 1.0),
        ("1900-02-28", false, 59.0),
        ("1900-02-29", false, 60.0),
        ("1900-03-01", false, 61.0),
        ("1904-01-01", true, 0.0),
        ("1904-02-29", true, 59.0),
    ] {
        assert_eq!(read(text, date1904), CellValue::Number { value }, "{text}");
    }
    assert_eq!(read("", false), CellValue::Empty);
}

#[test]
fn keeps_an_unreadable_iso_date_as_text() {
    for (text, date1904) in [
        ("2023-02-29", false),
        ("2023-13-01", false),
        ("2023-3-20", false),
        ("2023-03-20T", false),
        ("2023-03-20T24:00:00", false),
        ("2023-03-20T10:00:60", false),
        ("2023-03-20T10:00:00.", false),
        ("2023-03-20T14:28:07+01:00", false),
        ("2023-03-20 10:00:00", false),
        ("1899-12-30", false),
        ("1900-02-29", true),
        ("1903-12-31", true),
        ("soon", false),
    ] {
        let body = format!(
            r#"<sheetData><row r="1"><c r="A1" t="d"><v>{text}</v></c><c r="B1"><v>1</v></c></row></sheetData>"#
        );
        let workbook = parse_workbook(&package(&body, &[], date1904)).unwrap();
        assert_eq!(cell_at(&workbook, "A1").value, text_cell(text).value);
        assert_eq!(
            cell_at(&workbook, "B1").value,
            CellValue::Number { value: 1.0 }
        );
    }
}

#[test]
fn parses_and_round_trips_frozen_sheet_views() {
    let body = r#"
        <sheetViews>
            <sheetView workbookViewId="0">
                <pane xSplit="2" ySplit="3" topLeftCell="E8" activePane="bottomRight" state="frozen"/>
            </sheetView>
        </sheetViews>
        <sheetData/>
    "#;
    let parsed = parse_workbook(&package(body, &[], false)).unwrap();
    assert_eq!(
        parsed.sheets[0].freeze_pane,
        Some(FreezePane::new(3, 2, CellRef::parse_a1("E8").unwrap()))
    );

    let reparsed = parse_workbook(&serialize_workbook(&parsed).unwrap()).unwrap();
    assert_eq!(reparsed.sheets[0].freeze_pane, parsed.sheets[0].freeze_pane);
}

#[test]
fn parses_and_round_trips_scoped_defined_names() {
    let mut parts = package("<sheetData/>", &[], false);
    let workbook = br#"
        <workbook>
            <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
            <definedNames>
                <definedName name="TaxRate">0.19</definedName>
                <definedName name="Input" localSheetId="0" hidden="1">Sheet1!$B$2</definedName>
            </definedNames>
        </workbook>
    "#;
    parts
        .iter_mut()
        .find(|(name, _)| name == "xl/workbook.xml")
        .unwrap()
        .1 = workbook.to_vec();

    let parsed = parse_workbook(&parts).unwrap();
    assert_eq!(
        parsed.defined_names,
        vec![
            DefinedName {
                name: "TaxRate".into(),
                formula: "0.19".into(),
                local_sheet: None,
                hidden: false,
            },
            DefinedName {
                name: "Input".into(),
                formula: "Sheet1!$B$2".into(),
                local_sheet: Some(SheetId(0)),
                hidden: true,
            },
        ]
    );

    let reparsed = parse_workbook(&serialize_workbook(&parsed).unwrap()).unwrap();
    assert_eq!(reparsed.defined_names, parsed.defined_names);
}

#[test]
fn parses_and_round_trips_external_and_internal_hyperlinks() {
    let body = r#"
        <sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>Website</t></is></c></row>
        </sheetData>
        <hyperlinks>
            <hyperlink ref="A1:B1" r:id="rId7" tooltip="Open site" display="Website"/>
            <hyperlink ref="C3" location="'Other Sheet'!$D$4" display="Jump"/>
        </hyperlinks>
    "#;
    let mut parts = package(body, &[], false);
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".into(),
        br#"
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId7"
                    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
                    Target="https://example.com/report?q=1&amp;lang=en"
                    TargetMode="External"/>
            </Relationships>
        "#
        .to_vec(),
    ));

    let parsed = parse_workbook(&parts).unwrap();
    assert_eq!(
        parsed.sheets[0].hyperlinks,
        vec![
            Hyperlink {
                range: xlsx_model::CellRange::parse_a1("A1:B1").unwrap(),
                external_target: Some("https://example.com/report?q=1&lang=en".into()),
                location: None,
                tooltip: Some("Open site".into()),
                display: Some("Website".into()),
            },
            Hyperlink {
                range: xlsx_model::CellRange::parse_a1("C3").unwrap(),
                external_target: None,
                location: Some("'Other Sheet'!$D$4".into()),
                tooltip: None,
                display: Some("Jump".into()),
            },
        ]
    );

    let serialized = serialize_workbook(&parsed).unwrap();
    assert!(
        serialized
            .iter()
            .any(|(name, _)| name == "xl/worksheets/_rels/sheet1.xml.rels")
    );
    let reparsed = parse_workbook(&serialized).unwrap();
    assert_eq!(reparsed.sheets[0].hyperlinks, parsed.sheets[0].hyperlinks);
}

#[test]
fn skips_unknown_elements() {
    let body = r#"
        <extLst><ext uri="whatever"><custom><deep/></custom></ext></extLst>
        <sheetData>
            <row r="1"><c r="A1"><v>1</v></c></row>
        </sheetData>
        <weird attr="x"/>
    "#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    assert_eq!(cell_at(&wb, "A1").value, CellValue::Number { value: 1.0 });
}

#[test]
fn rejects_malformed_cell_ref() {
    let body = r#"<sheetData><row r="1"><c r="not-a-ref"><v>1</v></c></row></sheetData>"#;
    let err = parse_workbook(&package(body, &[], false)).unwrap_err();
    assert!(matches!(err, ParseError::Malformed(_)), "got {err:?}");
}

#[test]
fn deep_nesting_hits_depth_cap_without_overflow() {
    let deep = format!("{}{}", "<x>".repeat(200), "</x>".repeat(200));
    let body = format!("<sheetData>{deep}</sheetData>");
    let err = parse_workbook(&package(&body, &[], false)).unwrap_err();
    assert_eq!(err, ParseError::DepthExceeded);
}

#[test]
fn missing_workbook_part_errors() {
    let err =
        parse_workbook(&[("xl/sharedStrings.xml".to_string(), b"<sst/>".to_vec())]).unwrap_err();
    assert!(matches!(err, ParseError::MissingPart(_)), "got {err:?}");
}

#[test]
fn refuses_workbook_roots_outside_spreadsheetml() {
    let with_workbook = |xml: &str| {
        let mut parts = package("<sheetData/>", &[], false);
        parts
            .iter_mut()
            .find(|(name, _)| name == "xl/workbook.xml")
            .unwrap()
            .1 = xml.as_bytes().to_vec();
        parts
    };
    let r = r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
    let sheets = r#"<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>"#;
    for (title, xml) in [
        (
            "foreign default namespace",
            format!(r#"<workbook xmlns="urn:unsupported-ooxml:main" {r}>{sheets}</workbook>"#),
        ),
        (
            "foreign prefixed namespace",
            format!(r#"<x:workbook xmlns:x="urn:unsupported-ooxml:main" {r}>{sheets}</x:workbook>"#),
        ),
        (
            "word document root",
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>"#.to_owned(),
        ),
    ] {
        let err = parse_workbook(&with_workbook(&xml)).unwrap_err();
        assert!(
            matches!(&err, ParseError::Malformed(message) if message.contains("xl/workbook.xml")),
            "{title}: {err:?}"
        );
    }
    for namespace in [
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "http://purl.oclc.org/ooxml/spreadsheetml/main",
    ] {
        for xml in [
            format!(r#"<workbook xmlns="{namespace}" {r}>{sheets}</workbook>"#),
            format!(r#"<x:workbook xmlns:x="{namespace}" {r}>{sheets}</x:workbook>"#),
        ] {
            assert_eq!(
                parse_workbook(&with_workbook(&xml)).unwrap().sheets.len(),
                1,
                "{xml}"
            );
        }
    }
}

#[test]
fn empty_cell_ref_uses_column_cursor() {
    let body = r#"<sheetData><row r="2"><c><v>10</v></c><c><v>20</v></c></row></sheetData>"#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    assert_eq!(cell_at(&wb, "A2").value, CellValue::Number { value: 10.0 });
    assert_eq!(cell_at(&wb, "B2").value, CellValue::Number { value: 20.0 });
}

#[test]
fn normalizes_overlapping_merges_in_declaration_order() {
    let body = r#"
        <sheetData/>
        <mergeCells count="5">
            <mergeCell ref="A1:B2"/>
            <mergeCell ref="B2:C3"/>
            <mergeCell ref="C3:D4"/>
            <mergeCell ref="D4:E5"/>
            <mergeCell ref="F1:G1"/>
        </mergeCells>
    "#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    let merges: Vec<_> = wb.sheets[0].merges.iter().map(|m| m.to_a1()).collect();

    assert_eq!(merges, ["A1:B2", "C3:D4", "F1:G1"]);
}

#[test]
fn non_overlapping_merges_are_byte_identical_after_parsing() {
    let mut wb = Workbook::default();
    let mut sheet = xlsx_model::Sheet::new("Sheet1");
    sheet.merges = ["A1:B2", "D3:E4", "G5:H6"]
        .into_iter()
        .map(|range| xlsx_model::CellRange::parse_a1(range).unwrap())
        .collect();
    wb.sheets.push(sheet);
    let parts = serialize_workbook(&wb).unwrap();

    let parsed = parse_workbook(&parts).unwrap();
    let serialized = serialize_workbook(&parsed).unwrap();

    assert_eq!(parts, serialized);
}

/// comparable projection of a workbook's observable shape.
type Snapshot = (
    Vec<(
        String,
        Vec<(String, Cell)>,
        Vec<String>,
        Vec<(u32, f64)>,
        Vec<(u32, f64)>,
        Option<FreezePane>,
        Vec<Hyperlink>,
    )>,
    DateSystem,
    Vec<String>,
    Vec<DefinedName>,
);

fn snapshot(wb: &Workbook) -> Snapshot {
    let sheets = wb
        .sheets
        .iter()
        .map(|s| {
            let cells = s
                .iter_cells()
                .map(|(a, c)| (a.to_a1(), c.clone()))
                .collect();
            let merges = s.merges.iter().map(|m| m.to_a1()).collect();
            let widths = s.col_widths.iter().map(|(&k, &v)| (k, v)).collect();
            let heights = s.row_heights.iter().map(|(&k, &v)| (k, v)).collect();
            (
                s.name.clone(),
                cells,
                merges,
                widths,
                heights,
                s.freeze_pane,
                s.hyperlinks.clone(),
            )
        })
        .collect();
    (
        sheets,
        wb.date_system,
        wb.shared_strings.clone(),
        wb.defined_names.clone(),
    )
}

#[test]
fn full_circle_parse_serialize_parse_is_stable() {
    let body = r#"
        <cols><col min="1" max="1" width="9"/></cols>
        <sheetData>
            <row r="1" ht="18">
                <c r="A1" t="s"><v>0</v></c>
                <c r="B1"><v>42</v></c>
                <c r="C1"><f>A1</f><v>7.5</v></c>
                <c r="D1" t="b"><v>0</v></c>
                <c r="E1" t="e"><v>#N/A</v></c>
                <c r="F1" t="inlineStr"><is><t>loose text</t></is></c>
            </row>
            <row r="3"><c r="A3" t="s"><v>1</v></c></row>
        </sheetData>
        <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
    "#;
    let wb1 = parse_workbook(&package(body, &["shared one", "shared two"], true)).unwrap();

    let reparts = serialize_workbook(&wb1).unwrap();
    let wb2 = parse_workbook(&reparts).unwrap();

    assert_eq!(snapshot(&wb1), snapshot(&wb2));

    let names: Vec<&str> = reparts.iter().map(|(n, _)| n.as_str()).collect();
    assert!(names.contains(&"[Content_Types].xml"));
    assert!(names.contains(&"_rels/.rels"));
    assert!(names.contains(&"xl/workbook.xml"));
    assert!(names.contains(&"xl/_rels/workbook.xml.rels"));
    assert!(names.contains(&"xl/sharedStrings.xml"));
    assert!(names.contains(&"xl/worksheets/sheet1.xml"));
}

#[test]
fn serialize_round_trips_inline_text_without_shared_table() {
    let mut wb = Workbook::default();
    let mut sheet = xlsx_model::Sheet::new("Only");
    sheet.set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Text {
                value: "no table".into(),
            },
            formula: None,
            style: None,
        },
    );
    wb.sheets.push(sheet);

    let parts = serialize_workbook(&wb).unwrap();
    assert!(!parts.iter().any(|(n, _)| n == "xl/sharedStrings.xml"));
    let wb2 = parse_workbook(&parts).unwrap();
    assert_eq!(
        cell_at(&wb2, "A1").value,
        CellValue::Text {
            value: "no table".into()
        }
    );
}

/// wrap a styles inner-body in `<styleSheet>` and attach it (plus an optional
/// theme part) to a bare one-sheet package.
fn package_styled(
    worksheet_body: &str,
    styles_inner: Option<&str>,
    theme: Option<&str>,
) -> Vec<(String, Vec<u8>)> {
    let mut parts = package(worksheet_body, &[], false);
    if let Some(s) = styles_inner {
        let doc = format!("<styleSheet>{s}</styleSheet>");
        parts.push(("xl/styles.xml".to_string(), doc.into_bytes()));
    }
    if let Some(t) = theme {
        parts.push(("xl/theme/theme1.xml".to_string(), t.as_bytes().to_vec()));
    }
    parts
}

#[test]
fn source_style_xml_markers_classify_styles_bytes_like_open() {
    for (inner, expected) in [
        (
            r#"<cellXfs><xf/><xf numFmtId="2"><extLst><ext uri="keep"/></extLst></xf><xf xr:uid="keep" xmlns:xr="urn:revision"/><xf><alignment horizontal="center"/></xf></cellXfs>"#,
            vec![1, 2],
        ),
        ("<cellXfs><xf/></cellXfs>", Vec::new()),
    ] {
        let xml = format!("<styleSheet>{inner}</styleSheet>");
        let classified = crate::source_style_xml_markers(xml.as_bytes()).unwrap();
        assert_eq!(classified, expected);
        let opened = parse_workbook(&package_styled("<sheetData/>", Some(inner), None)).unwrap();
        let opened_markers: Vec<_> = (0..opened.styles.cell_xfs.len() as u32)
            .filter(|&index| opened.styles.xf_has_extra_xml(index))
            .collect();
        assert_eq!(classified, opened_markers);
    }
}

#[test]
fn alternate_content_inside_an_xf_marks_it_extra() {
    let inner = concat!(
        r#"<cellXfs><xf/><xf numFmtId="2">"#,
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">"#,
        r#"<mc:Choice Requires="x14"><alignment horizontal="center"/></mc:Choice>"#,
        r#"<mc:Fallback><alignment horizontal="left"/></mc:Fallback>"#,
        r#"</mc:AlternateContent></xf></cellXfs>"#,
    );
    let xml = format!("<styleSheet>{inner}</styleSheet>");
    assert_eq!(
        crate::source_style_xml_markers(xml.as_bytes()).unwrap(),
        vec![1]
    );
    let opened = parse_workbook(&package_styled("<sheetData/>", Some(inner), None)).unwrap();
    assert!(opened.styles.xf_has_extra_xml(1));
    assert!(!opened.styles.xf_has_extra_xml(0));
}

/// a full styles fixture exercising every pool, including the gray125
/// convention fill.
const STYLED: &str = r#"
    <numFmts count="1"><numFmt numFmtId="164" formatCode="0.0&quot;%&quot;"/></numFmts>
    <fonts count="2">
        <font><sz val="11"/><name val="Calibri"/></font>
        <font><b/><sz val="12"/><color theme="4" tint="-0.25"/><name val="Arial"/></font>
    </fonts>
    <fills count="3">
        <fill><patternFill patternType="none"/></fill>
        <fill><patternFill patternType="gray125"/></fill>
        <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>
    </fills>
    <borders count="2">
        <border><left/><right/><top/><bottom/><diagonal/></border>
        <border>
            <left style="thin"><color rgb="FF000000"/></left>
            <right style="thin"/>
            <top style="medium"/>
            <bottom style="double"/>
            <diagonal/>
        </border>
    </borders>
    <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="2">
        <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
        <xf numFmtId="164" fontId="1" fillId="2" borderId="1" xfId="0"
            applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
            <alignment horizontal="center" vertical="center" wrapText="1"/>
        </xf>
    </cellXfs>
"#;

#[test]
fn indexed_palettes_round_trip_and_preserve_other_color_metadata() {
    let palette = r#"<colors><indexedColors><rgbColor rgb="00000000"/><rgbColor rgb="FF5E88B1"/><rgbColor rgb="FF99CC00"/></indexedColors><mruColors><color rgb="FF123456"/></mruColors></colors>"#;
    let source = package_styled("<sheetData/>", Some(palette), None);
    let parsed = parse_workbook_with_package(&source).unwrap();
    assert_eq!(
        parsed.workbook.styles.indexed_colors,
        ["#000000", "#5e88b1", "#99cc00"]
    );
    assert_eq!(
        parsed
            .workbook
            .styles
            .resolve_color(&Color::Indexed(1))
            .as_deref(),
        Some("#5e88b1")
    );
    let fresh = parse_workbook(&serialize_workbook(&parsed.workbook).unwrap()).unwrap();
    assert_eq!(fresh.styles, parsed.workbook.styles);

    let mut edited = parsed.workbook.clone();
    edited.styles.fonts.push(xlsx_model::Font::default());
    let saved = serialize_workbook_with_package(&edited, &parsed.package).unwrap();
    let styles = &saved
        .iter()
        .find(|(name, _)| name == "xl/styles.xml")
        .unwrap()
        .1;
    assert!(String::from_utf8_lossy(styles).contains(palette));

    edited.styles.indexed_colors[1] = "#abcdef".into();
    let saved = serialize_workbook_with_package(&edited, &parsed.package).unwrap();
    let styles = &saved
        .iter()
        .find(|(name, _)| name == "xl/styles.xml")
        .unwrap()
        .1;
    assert!(
        String::from_utf8_lossy(styles)
            .contains(r#"<mruColors><color rgb="FF123456"/></mruColors>"#)
    );
    assert_eq!(parse_workbook(&saved).unwrap().styles, edited.styles);

    edited.styles.indexed_colors.clear();
    let saved = serialize_workbook_with_package(&edited, &parsed.package).unwrap();
    let styles = &saved
        .iter()
        .find(|(name, _)| name == "xl/styles.xml")
        .unwrap()
        .1;
    assert!(!String::from_utf8_lossy(styles).contains("indexedColors"));
    assert!(String::from_utf8_lossy(styles).contains("mruColors"));
    assert!(
        parse_workbook(&saved)
            .unwrap()
            .styles
            .indexed_colors
            .is_empty()
    );
}

#[test]
fn indexed_palette_missing_colors_preserve_slots_through_saves() {
    let palette = r#"<colors><indexedColors><rgbColor/><rgbColor rgb="FF5E88B1"/><rgbColor/></indexedColors><mruColors><color rgb="FF123456"/></mruColors></colors>"#;
    let source = package_styled("<sheetData/>", Some(palette), None);
    let parsed = parse_workbook_with_package(&source).unwrap();
    let mut edited = parsed.workbook.clone();
    assert_eq!(edited.styles.indexed_colors, ["", "#5e88b1", ""]);
    for index in [0, 2] {
        assert_eq!(
            edited.styles.resolve_color(&Color::Indexed(index)),
            Color::Indexed(index).resolve(&edited.styles.theme)
        );
    }
    assert_eq!(
        edited.styles.resolve_color(&Color::Indexed(1)).as_deref(),
        Some("#5e88b1")
    );
    assert_eq!(
        serialize_workbook_with_package(&edited, &parsed.package).unwrap(),
        source
    );
    edited.styles.fonts.push(xlsx_model::Font::default());
    let saved = serialize_workbook_with_package(&edited, &parsed.package).unwrap();
    let styles = &saved
        .iter()
        .find(|(name, _)| name == "xl/styles.xml")
        .unwrap()
        .1;
    assert!(String::from_utf8_lossy(styles).contains(palette));
    edited.styles.indexed_colors[1] = "#abcdef".into();
    for saved in [
        serialize_workbook(&edited).unwrap(),
        serialize_workbook_with_package(&edited, &parsed.package).unwrap(),
    ] {
        assert_eq!(parse_workbook(&saved).unwrap().styles, edited.styles);
        let styles = &saved
            .iter()
            .find(|(name, _)| name == "xl/styles.xml")
            .unwrap()
            .1;
        assert!(String::from_utf8_lossy(styles).contains(
            r#"<indexedColors><rgbColor/><rgbColor rgb="FFABCDEF"/><rgbColor/></indexedColors>"#
        ));
    }
}

#[test]
fn indexed_palette_saves_reject_invalid_model_colors() {
    let source = package_styled("<sheetData/>", Some(STYLED), None);
    let parsed = parse_workbook_with_package(&source).unwrap();
    for value in [
        "#GGGGGG",
        "#12345",
        "#1234567",
        "#FF123456",
        "##123456",
        "😀1234",
        " ",
        "#123456 ",
    ] {
        let mut edited = parsed.workbook.clone();
        edited.styles.indexed_colors = vec![String::new(), value.into()];
        for result in [
            serialize_workbook(&edited),
            serialize_workbook_with_package(&edited, &parsed.package),
        ] {
            assert!(
                matches!(result, Err(ParseError::Malformed(ref message)) if message.contains("indexed palette color at index 1")),
                "accepted invalid palette color: {value}"
            );
        }
    }
}

#[test]
fn indexed_palette_saves_normalize_hex_case_and_optional_prefix() {
    let palette = r#"<colors><indexedColors><rgbColor rgb="FF123456"/></indexedColors></colors>"#;
    let parsed =
        parse_workbook_with_package(&package_styled("<sheetData/>", Some(palette), None)).unwrap();
    let mut edited = parsed.workbook.clone();
    edited.styles.indexed_colors = vec!["#aBcDeF".into(), "fedCBA".into()];
    for saved in [
        serialize_workbook(&edited).unwrap(),
        serialize_workbook_with_package(&edited, &parsed.package).unwrap(),
    ] {
        assert_eq!(
            parse_workbook(&saved).unwrap().styles.indexed_colors,
            ["#abcdef", "#fedcba"]
        );
        let styles = &saved
            .iter()
            .find(|(name, _)| name == "xl/styles.xml")
            .unwrap()
            .1;
        assert!(String::from_utf8_lossy(styles).contains(
            r#"<indexedColors><rgbColor rgb="FFABCDEF"/><rgbColor rgb="FFFEDCBA"/></indexedColors>"#
        ));
    }
}

#[test]
fn indexed_palettes_are_scoped_bounded_and_reject_invalid_entries() {
    let ignored = r#"<extLst><ext><colors><indexedColors><rgbColor rgb="FF123456"/></indexedColors></colors></ext></extLst>"#;
    assert!(
        parse_workbook(&package_styled("<sheetData/>", Some(ignored), None))
            .unwrap()
            .styles
            .indexed_colors
            .is_empty()
    );
    for value in ["", "FFGGGGGG", "GG123456", "😀1234"] {
        let styles =
            format!(r#"<colors><indexedColors><rgbColor rgb="{value}"/></indexedColors></colors>"#);
        assert!(parse_workbook(&package_styled("<sheetData/>", Some(&styles), None)).is_err());
    }
    let styles = format!(
        "<colors><indexedColors>{}</indexedColors></colors>",
        r#"<rgbColor rgb="FF123456"/>"#.repeat(crate::MAX_STYLE_ENTRIES + 1)
    );
    assert!(matches!(
        parse_workbook(&package_styled("<sheetData/>", Some(&styles), None)),
        Err(ParseError::TooManyStyles)
    ));
}

#[test]
fn parses_full_styled_workbook() {
    let body = r#"<sheetData><row r="1"><c r="A1" s="1"><v>3.5</v></c></row></sheetData>"#;
    let wb = parse_workbook(&package_styled(body, Some(STYLED), None)).unwrap();
    let ss = &wb.styles;

    assert_eq!(cell_at(&wb, "A1").style, Some(1));

    assert_eq!(ss.num_fmts, vec![(164u16, "0.0\"%\"".to_string())]);
    assert_eq!(ss.format_code_for(1), FormatCode::Custom("0.0\"%\""));

    let font = ss.font_for(1).unwrap();
    assert!(font.bold);
    assert_eq!(font.size_pt, Some(12.0));
    assert_eq!(font.name.as_deref(), Some("Arial"));
    assert_eq!(
        font.color,
        Some(Color::Theme {
            idx: 4,
            tint: -0.25
        })
    );
    // accent1 #4472C4 darkened 25% -> excel's 2F5597
    assert_eq!(
        font.color.as_ref().unwrap().resolve(&ss.theme).as_deref(),
        Some("#2f5597")
    );

    assert_eq!(
        ss.fill_for(1),
        Some(&Fill::Solid(Color::Rgb("#ffff00".into())))
    );
    assert_eq!(
        ss.fills[1],
        Fill::Pattern {
            pattern: PatternType::Gray125,
            fg: None,
            bg: None
        }
    );

    let border = ss.border_for(1).unwrap();
    let left = border.left.as_ref().unwrap();
    assert_eq!(left.style, BorderStyle::Thin);
    assert_eq!(left.color, Some(Color::Rgb("#000000".into())));
    assert_eq!(border.right.as_ref().unwrap().style, BorderStyle::Thin);
    assert!(border.right.as_ref().unwrap().color.is_none());
    assert_eq!(border.top.as_ref().unwrap().style, BorderStyle::Medium);
    assert_eq!(border.bottom.as_ref().unwrap().style, BorderStyle::Double);

    let align = ss.alignment_for(1).unwrap();
    assert_eq!(align.h, Some(HAlign::Center));
    assert_eq!(align.v, Some(VAlign::Center));
    assert!(align.wrap_text);

    assert_eq!(ss.font_for(0).unwrap().name.as_deref(), Some("Calibri"));
    assert_eq!(ss.fill_for(0), Some(&Fill::None));
    assert_eq!(ss.format_code_for(0), FormatCode::Builtin(0));
}

#[test]
fn an_xf_without_apply_flags_still_carries_its_indexed_facets() {
    let styles = r#"
        <fonts count="2">
            <font><sz val="11"/><name val="Calibri"/></font>
            <font><sz val="30"/><name val="Comic Sans MS"/></font>
        </fonts>
        <fills count="2">
            <fill><patternFill patternType="none"/></fill>
            <fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>
        </fills>
        <cellXfs count="3">
            <xf numFmtId="0" fontId="1" fillId="1" borderId="0" applyAlignment="1"/>
            <xf numFmtId="0" fontId="1" fillId="1" borderId="0" applyFont="0" applyFill="0"/>
            <xf numFmtId="0" fontId="1" fillId="1" borderId="0" applyFont="false"/>
        </cellXfs>
    "#;
    let wb = parse_workbook(&package_styled("<sheetData/>", Some(styles), None)).unwrap();
    let ss = &wb.styles;

    assert_eq!(ss.font_for(0).unwrap().size_pt, Some(30.0));
    assert_eq!(
        ss.fill_for(0),
        Some(&Fill::Solid(Color::Rgb("#ff0000".into())))
    );
    assert!(ss.font_for(1).is_none());
    assert!(ss.fill_for(1).is_none());
    assert!(ss.font_for(2).is_none());
    assert_eq!(
        ss.fill_for(2),
        Some(&Fill::Solid(Color::Rgb("#ff0000".into())))
    );
}

#[test]
fn resolves_custom_theme_and_indexed_colors() {
    let theme = r#"
        <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:themeElements><a:clrScheme name="Custom">
            <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
            <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
            <a:dk2><a:srgbClr val="44546A"/></a:dk2>
            <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
            <a:accent1><a:srgbClr val="FF0000"/></a:accent1>
            <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
            <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
            <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
            <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
            <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
            <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
            <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
          </a:clrScheme></a:themeElements>
        </a:theme>
    "#;
    let styles = r#"
        <fonts count="1"><font><color theme="4" tint="0"/></font></fonts>
        <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyFont="1"/></cellXfs>
    "#;
    let body = r#"<sheetData><row r="1"><c r="A1" s="0"><v>1</v></c></row></sheetData>"#;
    let wb = parse_workbook(&package_styled(body, Some(styles), Some(theme))).unwrap();

    assert_eq!(wb.styles.theme.slot(4), Some("#ff0000"));
    let font = wb.styles.font_for(0).unwrap();
    assert_eq!(
        font.color
            .as_ref()
            .unwrap()
            .resolve(&wb.styles.theme)
            .as_deref(),
        Some("#ff0000")
    );
    assert_eq!(wb.styles.theme.colors[0], "#000000");
    assert_eq!(
        Color::Indexed(2).resolve(&wb.styles.theme).as_deref(),
        Some("#ff0000")
    );
}

#[test]
fn missing_styles_yields_default_stylesheet() {
    let body = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    let wb = parse_workbook(&package(body, &[], false)).unwrap();
    assert!(wb.styles.is_empty());
    assert_eq!(wb.styles.theme.slot(4), Some("#4472c4"));
}

#[test]
fn rejects_style_pool_over_cap() {
    let over = crate::MAX_STYLE_ENTRIES + 1;
    let fonts = format!("<fonts count=\"{over}\">{}</fonts>", "<font/>".repeat(over));
    let body = "<sheetData/>";
    let err = parse_workbook(&package_styled(body, Some(&fonts), None)).unwrap_err();
    assert_eq!(err, ParseError::TooManyStyles);
}

#[test]
fn full_circle_styles_round_trip() {
    let body = r#"<sheetData><row r="1"><c r="A1" s="1"><v>3.5</v></c></row></sheetData>"#;
    let wb1 = parse_workbook(&package_styled(body, Some(STYLED), None)).unwrap();

    let reparts = serialize_workbook(&wb1).unwrap();
    let wb2 = parse_workbook(&reparts).unwrap();

    assert_eq!(wb1.styles, wb2.styles);
    assert_eq!(cell_at(&wb2, "A1").style, Some(1));

    let names: Vec<&str> = reparts.iter().map(|(n, _)| n.as_str()).collect();
    assert!(names.contains(&"xl/styles.xml"));
    assert!(names.contains(&"xl/theme/theme1.xml"));

    let ct = reparts
        .iter()
        .find(|(n, _)| n == "[Content_Types].xml")
        .map(|(_, b)| String::from_utf8_lossy(b))
        .unwrap();
    assert!(ct.contains("/xl/styles.xml"));
    assert!(ct.contains("/xl/theme/theme1.xml"));
}

#[test]
fn preserved_shared_strings_keep_rich_items_and_replace_only_changed_indices() {
    let rich_item = r#"<si><r><rPr><b/></rPr><t>Rich </t></r><r><rPr><i/></rPr><t>Text</t></r><phoneticPr fontId="2"/></si>"#;
    let sst = format!(
        r#"<sst count="2" uniqueCount="2">{rich_item}<si><t>plain</t></si><extLst><ext uri="{{fixture}}"/></extLst></sst>"#
    );
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.as_bytes().to_vec()));

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let unchanged = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    assert_eq!(unchanged, parts);

    let mut workbook = parsed.workbook;
    workbook.shared_strings[1] = "changed".to_owned();
    let changed = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let changed_sst = String::from_utf8(
        changed
            .iter()
            .find(|(path, _)| path == "xl/sharedStrings.xml")
            .unwrap()
            .1
            .clone(),
    )
    .unwrap();
    assert!(changed_sst.contains(rich_item));
    assert!(changed_sst.contains("<si><t xml:space=\"preserve\">changed</t></si>"));
    assert!(!changed_sst.contains("<si><t>plain</t></si>"));
    assert!(changed_sst.contains("<extLst>"));
}

/// The rich `<si>` is retained by its parsed value, so it must survive every
/// way the serializer can move it to another index.
#[test]
fn preserved_shared_strings_follow_rich_items_through_index_moves() {
    let rich_item = r#"<si><r><rPr><b/></rPr><t>Rich </t></r><r><rPr><i/></rPr><t>Text</t></r><phoneticPr fontId="2"/></si>"#;
    let sst = format!(
        r#"<sst count="3" uniqueCount="3"><si><t>first</t></si>{rich_item}<si><t>last</t></si></sst>"#
    );
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.as_bytes().to_vec()));
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let moves: [(&str, Vec<&str>); 4] = [
        ("insert", vec!["added", "first", "Rich Text", "last"]),
        ("delete", vec!["first", "Rich Text"]),
        ("reorder", vec!["last", "Rich Text", "first"]),
        ("both", vec!["Rich Text", "added"]),
    ];
    for (label, strings) in moves {
        let mut workbook = parsed.workbook.clone();
        workbook.shared_strings = strings.iter().map(|s| (*s).to_owned()).collect();
        let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
        let written = shared_strings_text(&saved);
        assert!(written.contains(rich_item), "{label} lost the rich item");
        assert_eq!(
            written.matches("<si>").count(),
            strings.len(),
            "{label} wrote the wrong item count"
        );
    }

    let mut workbook = parsed.workbook.clone();
    workbook.shared_strings[1] = "Rich Prose".to_owned();
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = shared_strings_text(&saved);
    assert!(!written.contains("<r>"), "edited rich item must regenerate");
    assert!(written.contains("<si><t xml:space=\"preserve\">Rich Prose</t></si>"));
}

/// Duplicate plain values claim the source items in order, so an item shifted
/// past a same-valued sibling keeps its own markup.
#[test]
fn preserved_shared_strings_pair_duplicate_values_in_order() {
    let rich_item = r#"<si><r><rPr><b/></rPr><t>Dup</t></r></si>"#;
    let sst = format!(r#"<sst count="2" uniqueCount="2">{rich_item}<si><t>Dup</t></si></sst>"#);
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.as_bytes().to_vec()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(
        serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap(),
        parts
    );

    let mut workbook = parsed.workbook.clone();
    workbook.shared_strings.insert(0, "added".to_owned());
    let written =
        shared_strings_text(&serialize_workbook_with_package(&workbook, &parsed.package).unwrap());
    assert!(written.contains(&format!("{rich_item}<si><t>Dup</t></si>")));
}

#[test]
fn new_duplicate_shared_strings_do_not_claim_authored_rich_items() {
    let bold = r#"<si><r><rPr><b/></rPr><t>Dup</t></r></si>"#;
    let italic = r#"<si><r><rPr><i/></rPr><t>Dup</t></r></si>"#;
    let sst = format!(r#"<sst count="2" uniqueCount="1">{bold}{italic}</sst>"#);
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.into_bytes()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook;
    workbook.shared_strings.insert(0, "Dup".to_owned());
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("C1").unwrap(),
        Cell {
            value: CellValue::Text {
                value: "Dup".into(),
            },
            ..Cell::default()
        },
    );

    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let strings = shared_strings_text(&saved);
    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(strings.contains(&format!(
        r#"<si><t xml:space="preserve">Dup</t></si>{bold}{italic}"#
    )));
    assert!(sheet.contains(r#"<c r="A1" t="s"><v>1</v></c>"#));
    assert!(sheet.contains(r#"<c r="B1" t="s"><v>2</v></c>"#));
    assert!(sheet.contains(r#"<c r="C1" t="s"><v>0</v></c>"#));
}

#[test]
fn new_duplicates_do_not_consume_previously_unique_rich_items() {
    let rich = r#"<si><r><rPr><b/></rPr><t>Dup</t></r></si>"#;
    let sst = format!(r#"<sst count="1" uniqueCount="1">{rich}</sst>"#);
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.into_bytes()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook;
    workbook.shared_strings.insert(0, "Dup".to_owned());
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("B1").unwrap(),
        Cell {
            value: CellValue::Text {
                value: "Dup".into(),
            },
            ..Cell::default()
        },
    );

    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let strings = shared_strings_text(&saved);
    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(strings.contains(&format!(
        r#"<si><t xml:space="preserve">Dup</t></si>{rich}"#
    )));
    assert!(sheet.contains(r#"<c r="A1" t="s"><v>1</v></c>"#));
    assert!(sheet.contains(r#"<c r="B1" t="s"><v>0</v></c>"#));
}

#[test]
fn new_duplicate_cells_without_table_entries_use_inline_text() {
    let bold = r#"<si><r><rPr><b/></rPr><t>Dup</t></r></si>"#;
    let italic = r#"<si><r><rPr><i/></rPr><t>Dup</t></r></si>"#;
    let sst = format!(r#"<sst count="2" uniqueCount="1">{bold}{italic}</sst>"#);
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.into_bytes()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook;
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("C1").unwrap(),
        Cell {
            value: CellValue::Text {
                value: "Dup".into(),
            },
            ..Cell::default()
        },
    );

    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let strings = shared_strings_text(&saved);
    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(strings.contains(&format!("{bold}{italic}")));
    assert!(sheet.contains(r#"<c r="A1" t="s"><v>0</v></c>"#));
    assert!(sheet.contains(r#"<c r="B1" t="s"><v>1</v></c>"#));
    assert!(
        sheet.contains(r#"<c r="C1" t="inlineStr"><is><t xml:space="preserve">Dup</t></is></c>"#)
    );
}

#[test]
fn duplicate_removal_keeps_the_entry_still_used_by_a_cell() {
    let bold = r#"<si><r><rPr><b/></rPr><t>Dup</t></r></si>"#;
    let italic = r#"<si><r><rPr><i/></rPr><t>Dup</t></r></si>"#;
    let sst = format!(r#"<sst count="2" uniqueCount="1">{bold}{italic}</sst>"#);
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.into_bytes()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook;
    workbook.shared_strings.pop();

    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let strings = shared_strings_text(&saved);
    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(!strings.contains("<b/>"));
    assert!(strings.contains(italic));
    assert!(sheet.contains(r#"<c r="A1" t="s"><v>0</v></c>"#));
}

#[test]
fn ambiguous_duplicate_removal_is_refused() {
    let bold = r#"<si><r><rPr><b/></rPr><t>Dup</t></r></si>"#;
    let italic = r#"<si><r><rPr><i/></rPr><t>Dup</t></r></si>"#;
    let sst = format!(r#"<sst count="2" uniqueCount="1">{bold}{italic}</sst>"#);
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.into_bytes()));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook;
    workbook.shared_strings.pop();

    let error = serialize_workbook_with_package(&workbook, &parsed.package).unwrap_err();

    assert!(matches!(error, ParseError::UnsupportedEdit(_)));
}

/// Two worksheets sharing one workbook, so an edit to the second can be
/// checked against the first.
fn two_sheet_package(first_body: &str, second_body: &str) -> Vec<(String, Vec<u8>)> {
    let workbook = r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets></workbook>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#;
    vec![
        ("xl/workbook.xml".to_owned(), workbook.as_bytes().to_vec()),
        (
            "xl/_rels/workbook.xml.rels".to_owned(),
            rels.as_bytes().to_vec(),
        ),
        (
            "xl/worksheets/sheet1.xml".to_owned(),
            format!("<worksheet>{first_body}</worksheet>").into_bytes(),
        ),
        (
            "xl/worksheets/sheet2.xml".to_owned(),
            format!("<worksheet>{second_body}</worksheet>").into_bytes(),
        ),
    ]
}

fn check_source_sheet_after_unrelated_edit(body: &str, axes: SheetAxes, borrowed: bool) {
    let parts = two_sheet_package(
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
        body,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Number { value: 2.0 },
            ..Cell::default()
        },
    );
    assert_eq!(workbook.sheets[1], parsed.workbook.sheets[1]);
    let provenance = [
        parsed.package.source_shared_string_cells(0),
        parsed.package.source_shared_string_cells(1),
    ];
    let axes = [Some(SheetAxes::default()), Some(axes)];
    let save = || {
        serialize_workbook_with_package_and_origins_after_edits_and_active_sheet_with_axes(
            &workbook,
            &parsed.package,
            &[Some(0), Some(1)],
            &provenance,
            &axes,
            SaveEdits {
                changed: true,
                moved_references: false,
            },
            SheetId(0),
        )
        .unwrap()
    };
    let saved = save();
    let (legacy, dispatches) = crate::with_legacy_save_path(save);
    assert!(dispatches > 0);
    assert_eq!(saved, legacy);
    for saved in [&saved, &legacy] {
        let (_, sheet) = saved
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
            .unwrap();
        if borrowed {
            assert!(matches!(sheet, std::borrow::Cow::Borrowed(_)));
            assert_eq!(
                sheet.as_ref(),
                part_bytes(&parts, "xl/worksheets/sheet2.xml")
            );
        } else {
            assert!(matches!(sheet, std::borrow::Cow::Owned(_)));
            assert_ne!(
                sheet.as_ref(),
                part_bytes(&parts, "xl/worksheets/sheet2.xml")
            );
            assert!(
                !String::from_utf8(sheet.to_vec())
                    .unwrap()
                    .contains("outlineLevel")
            );
        }
        let reopened = parse_workbook(saved).unwrap();
        assert_eq!(reopened.sheets[1], parsed.workbook.sheets[1]);
        assert_eq!(reopened, workbook);
    }
}

#[test]
fn source_tab_color_survives_unrelated_edit_and_distant_row_insert() {
    let body = r#"<sheetPr><tabColor rgb="FF112233"/></sheetPr><sheetData><row outlineLevel="1"><c><v>1</v></c></row></sheetData>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(100, 1);
    check_source_sheet_after_unrelated_edit(body, axes, true);
}

#[test]
fn source_implicit_empty_rows_survive_unrelated_edit_and_row_insert() {
    let body = r#"<sheetData><row/><row outlineLevel="1"/></sheetData>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(2, 1);
    check_source_sheet_after_unrelated_edit(body, axes, true);
}

#[test]
fn rows_and_cells_without_references_follow_the_previous_one() {
    let parts = package(
        concat!(
            r#"<sheetData><row><c><v>1</v></c><c><v>2</v></c></row><row/>"#,
            r#"<row ht="30" customHeight="1"><c><v>3</v></c></row><row r="10"><c r="C10"><v>4</v></c><c><v>5</v></c></row>"#,
            r#"<row><c><v>6</v></c></row></sheetData>"#,
        ),
        &[],
        false,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let cells = [
        ("A1", 1.0),
        ("B1", 2.0),
        ("A3", 3.0),
        ("C10", 4.0),
        ("D10", 5.0),
        ("A11", 6.0),
    ];
    let mut workbook = parsed.workbook.clone();
    set_number(&mut workbook, 0, "F1", 7.0);
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    for workbook in [&parsed.workbook, &parse_workbook(&saved).unwrap()] {
        for (at, value) in cells {
            assert_eq!(
                cell_at(workbook, at).value,
                CellValue::Number { value },
                "{at}"
            );
        }
        assert_eq!(workbook.sheets[0].row_heights.get(&2), Some(&30.0));
    }
    let last = r#"<sheetData><row r="1048576"/><row/></sheetData>"#;
    assert!(parse_workbook(&package(last, &[], false)).is_err());
}

#[test]
fn control_anchor_rows_after_the_last_sheet_row_are_not_sheet_rows() {
    let parts = package(
        concat!(
            r#"<sheetData><row r="1048576"><c r="A1048576" t="inlineStr"><is>"#,
            r#"<r><rPr><b/></rPr><t>la</t></r><r><t>st</t></r></is></c></row></sheetData>"#,
            r#"<controls><control><controlPr><anchor><from><xdr:row>4</xdr:row></from>"#,
            r#"<to><xdr:row>6</xdr:row></to></anchor></controlPr></control></controls>"#,
        ),
        &[],
        false,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let last = CellRef::parse_a1("A1048576").unwrap();
    assert_eq!(
        cell_at(&parsed.workbook, "A1048576").value,
        CellValue::Text {
            value: "last".into()
        }
    );
    let runs = parsed.package.inline_string_text_runs(0, last).unwrap();
    assert_eq!(runs.len(), 2);
}

#[test]
fn row_elements_outside_the_sheet_rows_do_not_move_them() {
    let extension = r#"<extLst><ext uri="u"><x:row/><x:sheetData/></ext></extLst>"#;
    let last = format!(
        r#"<sheetData><row r="1048576"><c r="A1048576"><v>1</v></c>{extension}</row></sheetData>"#
    );
    let workbook = parse_workbook(&package(&last, &[], false)).unwrap();
    assert_eq!(
        cell_at(&workbook, "A1048576").value,
        CellValue::Number { value: 1.0 }
    );
    let controls = concat!(
        "<controls><control><controlPr><anchor><from><xdr:row>4</xdr:row></from>",
        "</anchor></controlPr></control></controls>",
    );
    let body = format!(
        concat!(
            r#"{0}<sheetData><row><c><v>1</v>{1}</c>{1}</row>"#,
            r#"<row ht="30"><c t="inlineStr"><is><r><rPr><b/></rPr><t>x</t></r></is></c></row></sheetData>"#,
        ),
        controls, extension
    );
    let parsed = parse_workbook_with_package(&package(&body, &[], false)).unwrap();
    assert_eq!(
        cell_at(&parsed.workbook, "A1").value,
        CellValue::Number { value: 1.0 }
    );
    assert_eq!(parsed.workbook.sheets[0].row_heights.get(&1), Some(&30.0));
    let runs = parsed
        .package
        .inline_string_text_runs(0, CellRef::new(1, 0))
        .unwrap();
    assert_eq!(runs[0].style.bold, Some(true));
}

#[test]
fn source_implicit_row_after_explicit_row_is_dropped_when_deleted() {
    let body = r#"<sheetData><row r="5"/><row outlineLevel="1"/></sheetData>"#;
    let mut axes = SheetAxes::default();
    axes.rows.delete(5, 1);
    axes.rows.insert(5, 1);
    check_source_sheet_after_unrelated_edit(body, axes, false);
}

fn check_extension_formula_after_unrelated_edit(
    extension: &str,
    axes: [Option<SheetAxes>; 2],
    borrowed: bool,
) {
    let grid = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    let parts = two_sheet_package(grid, &format!("{grid}{extension}"));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    set_number(&mut workbook, 0, "A1", 2.0);
    assert_eq!(workbook.sheets[1], parsed.workbook.sheets[1]);
    let provenance = [
        parsed.package.source_shared_string_cells(0),
        parsed.package.source_shared_string_cells(1),
    ];
    let save = || {
        serialize_workbook_with_package_and_origins_after_edits_and_active_sheet_with_axes(
            &workbook,
            &parsed.package,
            &[Some(0), Some(1)],
            &provenance,
            &axes,
            SaveEdits {
                changed: true,
                moved_references: true,
            },
            SheetId(0),
        )
        .unwrap()
    };
    let saved = save();
    let (legacy, dispatches) = crate::with_legacy_save_path(save);
    assert!(dispatches > 0);
    assert_eq!(saved, legacy);
    for saved in [&saved, &legacy] {
        let (_, sheet) = saved
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
            .unwrap();
        if borrowed {
            assert!(matches!(sheet, std::borrow::Cow::Borrowed(_)));
            assert_eq!(
                sheet.as_ref(),
                part_bytes(&parts, "xl/worksheets/sheet2.xml")
            );
        } else {
            assert!(matches!(sheet, std::borrow::Cow::Owned(_)));
        }
        let reopened = parse_workbook(saved).unwrap();
        assert_eq!(reopened.sheets[1], parsed.workbook.sheets[1]);
        assert_eq!(reopened, workbook);
    }
}

#[test]
fn source_extension_formula_sparkline_moved_range_refuses_borrowing() {
    let extension = r#"<extLst><ext uri="{05C60535-1F16-4FD2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet2!E5:E6</xm:f><xm:sqref>A1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(3, 1);
    assert_eq!(axes.rows.current(4), Some(5));
    assert_eq!(axes.rows.current(5), Some(6));
    check_extension_formula_after_unrelated_edit(
        extension,
        [Some(SheetAxes::default()), Some(axes)],
        false,
    );
}

#[test]
fn source_extension_formula_unmoved_rows_borrow_byte_identically() {
    let extension = r#"<extLst xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><ext><x14:dataValidations><x14:dataValidation><x14:formula1><xm:f>SUM('Sheet2'!$E$1:$E$2)</xm:f></x14:formula1><xm:sqref>A1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(3, 1);
    check_extension_formula_after_unrelated_edit(
        extension,
        [Some(SheetAxes::default()), Some(axes)],
        true,
    );
}

#[test]
fn source_extension_formula_other_sheet_moved_axes_refuse_borrowing() {
    let extension = r#"<extLst xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><ext><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression"><xm:f>'Sheet1'!$E$5&gt;1</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(3, 1);
    check_extension_formula_after_unrelated_edit(
        extension,
        [Some(axes), Some(SheetAxes::default())],
        false,
    );
}

#[test]
fn source_extension_formula_without_references_borrows() {
    let extension = r#"<extLst xmlns:x="urn:generic"><ext><x:f>IF(TRUE,SQRT(100),&quot;Sheet2!E5:E6&quot;)</x:f></ext></extLst>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(3, 1);
    check_extension_formula_after_unrelated_edit(
        extension,
        [Some(SheetAxes::default()), Some(axes)],
        true,
    );
}

fn extension_formula_package(formula: &str, names: &str) -> Vec<(String, Vec<u8>)> {
    let grid = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    let mut parts = two_sheet_package(
        grid,
        &format!(
            r#"{grid}<extLst xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><ext><xm:f>{formula}</xm:f></ext></extLst>"#
        ),
    );
    let workbook = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/workbook.xml")
        .unwrap();
    workbook.1 = String::from_utf8(workbook.1.clone())
        .unwrap()
        .replace("</workbook>", &format!("{names}</workbook>"))
        .into_bytes();
    parts
}

fn check_extension_formula_save(
    parts: &[(String, Vec<u8>)],
    parsed: &crate::ParsedWorkbook,
    workbook: &Workbook,
    axes: &[Option<SheetAxes>],
    borrowed: bool,
) {
    let origins = (0..workbook.sheets.len()).map(Some).collect::<Vec<_>>();
    let provenance = (0..workbook.sheets.len())
        .map(|origin| parsed.package.source_shared_string_cells(origin))
        .collect::<Vec<_>>();
    let save = || {
        serialize_workbook_with_package_and_origins_after_edits_and_active_sheet_with_axes(
            workbook,
            &parsed.package,
            &origins,
            &provenance,
            axes,
            SaveEdits {
                changed: true,
                moved_references: true,
            },
            SheetId(0),
        )
        .unwrap()
    };
    let saved = save();
    let (legacy, dispatches) = crate::with_legacy_save_path(save);
    assert!(dispatches > 0);
    assert_eq!(saved, legacy);
    for saved in [&saved, &legacy] {
        let (_, sheet) = saved
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
            .unwrap();
        if borrowed {
            assert!(matches!(sheet, std::borrow::Cow::Borrowed(_)));
            assert_eq!(
                sheet.as_ref(),
                part_bytes(parts, "xl/worksheets/sheet2.xml")
            );
        } else {
            assert!(matches!(sheet, std::borrow::Cow::Owned(_)));
        }
        let reopened = parse_workbook(saved).unwrap();
        assert_eq!(reopened.sheets[1], parsed.workbook.sheets[1]);
        assert_eq!(&reopened, workbook);
    }
}

#[test]
fn source_extension_formula_parenthesized_intersection_refuses_borrowing() {
    let extension = r#"<extLst xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><ext><xm:f>SUM($E$5 (E:E))</xm:f></ext></extLst>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(3, 1);
    assert_eq!(axes.rows.current(4), Some(5));
    check_extension_formula_after_unrelated_edit(
        extension,
        [Some(SheetAxes::default()), Some(axes)],
        false,
    );
}

#[test]
fn source_extension_formula_renamed_sheet_names_refuse_borrowing() {
    let mut parts = extension_formula_package("Data!E5", "");
    for (path, bytes) in &mut parts {
        let source = String::from_utf8(bytes.clone()).unwrap();
        if path == "xl/workbook.xml" {
            *bytes = source
                .replace("Sheet1", "Data")
                .replace("Sheet2", "View")
                .replace(
                    "</sheets>",
                    r#"<sheet name="Other" sheetId="3" r:id="rId3"/></sheets>"#,
                )
                .into_bytes();
        } else if path == "xl/_rels/workbook.xml.rels" {
            *bytes = source
                .replace(
                    "</Relationships>",
                    r#"<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/></Relationships>"#,
                )
                .into_bytes();
        }
    }
    parts.push((
        "xl/worksheets/sheet3.xml".to_owned(),
        br#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
            .to_vec(),
    ));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut axes = SheetAxes::default();
    axes.rows.insert(3, 1);
    assert_eq!(axes.rows.current(4), Some(5));
    let axes = [
        Some(SheetAxes::default()),
        Some(SheetAxes::default()),
        Some(axes),
    ];
    for reuse_name in [false, true] {
        let mut workbook = parsed.workbook.clone();
        workbook.sheets[0].name = "OldData".to_owned();
        if reuse_name {
            workbook.sheets[2].name = "Data".to_owned();
        }
        set_number(&mut workbook, 0, "A1", 2.0);
        check_extension_formula_save(&parts, &parsed, &workbook, &axes, false);
    }
}

#[test]
fn source_extension_formula_cell_shaped_defined_name_refuses_borrowing() {
    for scope in ["", r#" localSheetId="0""#, r#" localSheetId="1""#] {
        let names = format!(
            r#"<definedNames><definedName name="AB1"{scope}>Sheet1!$E$5</definedName></definedNames>"#
        );
        let parts = extension_formula_package("AB1", &names);
        let parsed = parse_workbook_with_package(&parts).unwrap();
        assert_eq!(parsed.workbook.defined_names[0].name, "AB1");
        assert_eq!(parsed.workbook.defined_names[0].formula, "Sheet1!$E$5");
        let mut workbook = parsed.workbook.clone();
        workbook.defined_names[0].formula = "Sheet1!$E$6".to_owned();
        set_number(&mut workbook, 0, "A1", 2.0);
        let mut axes = SheetAxes::default();
        axes.rows.insert(3, 1);
        assert_eq!(axes.rows.current(4), Some(5));
        check_extension_formula_save(
            &parts,
            &parsed,
            &workbook,
            &[Some(axes), Some(SheetAxes::default())],
            false,
        );
    }
}

#[test]
fn source_extension_formula_identity_intersection_and_name_borrow_byte_identically() {
    let names = r#"<definedNames><definedName name="AB1">Sheet1!$E$5</definedName></definedNames>"#;
    let parts = extension_formula_package("SUM($E$5 (E:E))+AB1", names);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    set_number(&mut workbook, 0, "A1", 2.0);
    check_extension_formula_save(
        &parts,
        &parsed,
        &workbook,
        &[Some(SheetAxes::default()), Some(SheetAxes::default())],
        true,
    );
}

#[test]
fn source_extension_formula_unmoved_function_reference_borrows_byte_identically() {
    let extension = r#"<extLst xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><ext><xm:f>SUM(E5)</xm:f></ext></extLst>"#;
    let mut axes = SheetAxes::default();
    axes.rows.insert(3, 1);
    check_extension_formula_after_unrelated_edit(
        extension,
        [Some(axes), Some(SheetAxes::default())],
        true,
    );
}

fn part_bytes<S: AsRef<[u8]>>(parts: &[(String, S)], path: &str) -> Vec<u8> {
    parts
        .iter()
        .find(|(name, _)| name == path)
        .unwrap_or_else(|| panic!("missing {path}"))
        .1
        .as_ref()
        .to_vec()
}

/// The parser models a subset of row, column and cell markup. An edit to one
/// sheet must not push every other sheet through that lossy round-trip.
#[test]
fn leaves_untouched_worksheets_byte_identical() {
    let untouched = concat!(
        r#"<sheetPr><outlinePr summaryBelow="0"/></sheetPr>"#,
        r#"<cols><col min="1" max="1" width="12" hidden="1" outlineLevel="1"/></cols>"#,
        r#"<sheetData>"#,
        r#"<row r="1" hidden="1" outlineLevel="2" collapsed="1" s="3" customFormat="1">"#,
        r#"<c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>Rich</t></r><r><t> mix</t></r></is></c>"#,
        r#"<c r="B1"><f t="shared" si="0" ref="B1:B2">SUM(A1:A2)</f><v>3</v></c>"#,
        r#"</row>"#,
        r#"<row r="2"><c r="B2"><f t="shared" si="0"/><v>3</v></c></row>"#,
        r#"</sheetData>"#,
    );
    let parts = two_sheet_package(untouched, r#"<sheetData/>"#);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut workbook = parsed.workbook.clone();
    workbook.sheets[1].set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Number { value: 7.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();

    assert_eq!(
        String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap(),
        String::from_utf8(part_bytes(&parts, "xl/worksheets/sheet1.xml")).unwrap(),
    );
    assert!(
        String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet2.xml"))
            .unwrap()
            .contains("<v>7</v>")
    );
}

/// A rename touches only the workbook part, so worksheet bytes still survive.
#[test]
fn keeps_worksheet_bytes_across_a_rename() {
    let body = r#"<sheetData><row r="1" hidden="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
    let parts = two_sheet_package(body, r#"<sheetData/>"#);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].name = "Renamed".to_owned();
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();

    assert_eq!(
        part_bytes(&saved, "xl/worksheets/sheet1.xml"),
        part_bytes(&parts, "xl/worksheets/sheet1.xml")
    );
    assert!(
        String::from_utf8(part_bytes(&saved, "xl/workbook.xml"))
            .unwrap()
            .contains(r#"name="Renamed""#)
    );
}

const MARKUP_COLS: &str = concat!(
    r#"<cols>"#,
    r#"<col min="1" max="2" width="12" customWidth="1" style="3" outlineLevel="1" bestFit="1" x:custom="keep"/>"#,
    r#"<col min="3" max="3" width="9" hidden="1"/>"#,
    r#"</cols>"#,
);
const MARKUP_ROW_1: &str = concat!(
    r#"<row r="1" spans="1:4" s="2" customFormat="1" ht="20" customHeight="1" thickTop="1" thickBot="1" ph="1" x14ac:dyDescent="0.25">"#,
    r#"<c r="A1" s="1" cm="1" vm="2"><f t="array" ref="A1">ROW()</f><v>1</v></c>"#,
    r#"<c r="B1" t="inlineStr" ph="1"><is><r><rPr><b/></rPr><t>Rich</t></r><r><t xml:space="preserve"> text</t></r><rPh sb="0" eb="4"><t>Furigana</t></rPh></is></c>"#,
    r#"<c r="D1" x:pin="1"><v>4</v><extLst><ext uri="{cell}"><x:marker/></ext></extLst></c>"#,
    r#"</row>"#,
);
const MARKUP_ROW_2: &str = concat!(
    r#"<row r="2" hidden="1" outlineLevel="2" collapsed="1">"#,
    r#"<c r="A2"><f t="shared" si="0" ref="A2:A3">2*2</f><v>4</v></c>"#,
    r#"<c r="B2" t="s"><v>0</v></c>"#,
    r#"<extLst><ext uri="{row}"><x:rowMarker/></ext></extLst>"#,
    r#"</row>"#,
);
const MARKUP_ROW_3: &str =
    r#"<row r="3"><c r="A3"><f t="shared" si="0"/><v>4</v></c><c r="D3" s="4"/></row>"#;
const MARKUP_SHEETDATA_EXT: &str = r#"<extLst><ext uri="{sheetData}"><x:marker/></ext></extLst>"#;

/// Two sheets whose first carries every row, column and cell attribute and
/// child the model does not represent.
fn markup_package() -> Vec<(String, Vec<u8>)> {
    let root = concat!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
        r#"xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" "#,
        r#"xmlns:x="urn:fixture-extension">"#,
    );
    let first = format!(
        "{root}{MARKUP_COLS}<sheetData>{MARKUP_ROW_1}{MARKUP_ROW_2}{MARKUP_ROW_3}{MARKUP_SHEETDATA_EXT}</sheetData></worksheet>"
    );
    let mut parts = two_sheet_package("", r#"<sheetData><row r="1" hidden="1"/></sheetData>"#);
    parts[2].1 = first.into_bytes();
    parts.push((
        "xl/sharedStrings.xml".to_owned(),
        br#"<sst><si><t>Total</t></si></sst>"#.to_vec(),
    ));
    parts
}

fn set_number(workbook: &mut Workbook, sheet: usize, address: &str, value: f64) {
    workbook.sheets[sheet].set_cell(
        CellRef::parse_a1(address).unwrap(),
        Cell {
            value: CellValue::Number { value },
            ..Cell::default()
        },
    );
}

fn sheet_text<S: AsRef<[u8]>>(parts: &[(String, S)], path: &str) -> String {
    String::from_utf8(part_bytes(parts, path)).unwrap()
}

/// An edit to one cell rewrites that cell; every other row, column and cell
/// keeps the markup the model does not represent, byte for byte.
#[test]
fn edited_sheet_keeps_unmodeled_row_column_and_cell_markup() {
    let parts = markup_package();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    set_number(&mut workbook, 0, "D2", 7.0);
    workbook.sheets[0].row_heights.insert(2, 30.0);
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();

    let sheet = sheet_text(&saved, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(MARKUP_COLS), "{sheet}");
    assert!(sheet.contains(MARKUP_ROW_1), "{sheet}");
    assert!(sheet.contains(MARKUP_SHEETDATA_EXT), "{sheet}");
    let row_2 = MARKUP_ROW_2.replace(
        r#"<c r="B2" t="s"><v>0</v></c>"#,
        r#"<c r="B2" t="s"><v>0</v></c><c r="D2"><v>7</v></c>"#,
    );
    assert!(sheet.contains(&row_2), "{sheet}");
    let row_3 = MARKUP_ROW_3.replace(r#"<row r="3">"#, r#"<row r="3" ht="30" customHeight="1">"#);
    assert!(sheet.contains(&row_3), "{sheet}");
    assert_eq!(
        part_bytes(&saved, "xl/worksheets/sheet2.xml"),
        part_bytes(&parts, "xl/worksheets/sheet2.xml")
    );

    let reopened = parse_workbook(&saved).unwrap();
    assert_eq!(
        cell_at(&reopened, "D2").value,
        CellValue::Number { value: 7.0 }
    );
    assert_eq!(cell_at(&reopened, "A3").formula.as_deref(), Some("2*2"));
    assert_eq!(reopened.sheets[0].row_heights.get(&2), Some(&30.0));
    assert_eq!(reopened.sheets[0].col_widths.get(&2), Some(&0.0));
    for address in ["A1", "B1", "D1", "A2", "B2", "A3", "D3"] {
        assert_eq!(cell_at(&reopened, address), cell_at(&workbook, address));
    }
}

/// A row insert shifts preserved rows down: their unmodeled markup moves with
/// them while only `r` (and the array `ref` tied to it) is rewritten.
#[test]
fn row_insert_shifts_preserved_row_and_cell_markup() {
    let parts = markup_package();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    let cells: Vec<(CellRef, Cell)> = workbook.sheets[0]
        .iter_cells()
        .map(|(at, cell)| (at, cell.clone()))
        .collect();
    for (at, _) in &cells {
        workbook.sheets[0].set_cell(*at, Cell::default());
    }
    for (at, cell) in cells {
        workbook.sheets[0].set_cell(CellRef::new(at.row + 1, at.col), cell);
    }
    let arrays: Vec<(CellRef, CellRange)> = workbook.sheets[0].array_formulas().collect();
    for (at, _) in &arrays {
        workbook.sheets[0].clear_array_formula(*at);
    }
    let down = |at: CellRef| CellRef::new(at.row + 1, at.col);
    for (at, spill) in arrays {
        workbook.sheets[0]
            .set_array_formula(down(at), CellRange::new(down(spill.start), down(spill.end)));
    }
    let heights: Vec<(u32, f64)> = workbook.sheets[0]
        .row_heights
        .iter()
        .map(|(&row, &height)| (row, height))
        .collect();
    workbook.sheets[0].row_heights.clear();
    for (row, height) in heights {
        workbook.sheets[0].row_heights.insert(row + 1, height);
    }
    workbook.sheets[0].row_styles = std::mem::take(&mut workbook.sheets[0].row_styles)
        .into_iter()
        .map(|(row, style)| (row + 1, style))
        .collect();
    let mut provenance = vec![SharedStringCells::new(); 2];
    for ((row, col), index) in parsed.package.source_shared_string_cells(0) {
        provenance[0].insert((row + 1, col), index);
    }
    let mut axes = vec![Some(SheetAxes::default()), Some(SheetAxes::default())];
    axes[0].as_mut().unwrap().rows.insert(0, 1);
    let saved = serialize_workbook_with_package_and_origins_after_edits_and_active_sheet_with_axes(
        &workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &provenance,
        &axes,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
        SheetId(0),
    )
    .unwrap();

    let sheet = sheet_text(&saved, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(MARKUP_COLS), "{sheet}");
    assert!(sheet.contains(MARKUP_SHEETDATA_EXT), "{sheet}");
    assert!(!sheet.contains(r#"<row r="1""#), "{sheet}");
    let row_1 = MARKUP_ROW_1
        .replace(r#"<row r="1""#, r#"<row r="2""#)
        .replace(r#"r="A1""#, r#"r="A2""#)
        .replace(r#"ref="A1""#, r#"ref="A2""#)
        .replace(r#"r="B1""#, r#"r="B2""#)
        .replace(r#"r="D1""#, r#"r="D2""#);
    assert!(sheet.contains(&row_1), "{sheet}");
    let row_2 = MARKUP_ROW_2
        .replace(r#"<row r="2""#, r#"<row r="3""#)
        .replace(r#"r="A2""#, r#"r="A3""#)
        .replace(r#"ref="A2:A3""#, r#"ref="A3:A4""#)
        .replace(r#"r="B2""#, r#"r="B3""#);
    assert!(sheet.contains(&row_2), "{sheet}");
    let row_3 = MARKUP_ROW_3
        .replace(r#"<row r="3""#, r#"<row r="4""#)
        .replace(r#"r="A3""#, r#"r="A4""#)
        .replace(r#"r="D3""#, r#"r="D4""#);
    assert!(sheet.contains(&row_3), "{sheet}");
    assert_eq!(
        part_bytes(&saved, "xl/worksheets/sheet2.xml"),
        part_bytes(&parts, "xl/worksheets/sheet2.xml")
    );

    let reopened = parse_workbook(&saved).unwrap();
    assert_eq!(
        cell_at(&reopened, "A2").value,
        CellValue::Number { value: 1.0 }
    );
    assert_eq!(cell_at(&reopened, "A3").formula.as_deref(), Some("2*2"));
    assert_eq!(cell_at(&reopened, "A4").formula.as_deref(), Some("2*2"));
    assert_eq!(reopened.sheets[0].row_heights.get(&1), Some(&20.0));
}

/// Several local `_xlnm.Print_Area` entries are normal, and the model has no
/// source identity to tell them apart. Dropping one must not hand its markup
/// to the survivor.
#[test]
fn does_not_reattach_duplicate_defined_name_markup() {
    let workbook_xml = concat!(
        r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>"#,
        r#"<definedNames>"#,
        r#"<definedName name="_xlnm.Print_Area" localSheetId="0" comment="first">Sheet1!$A$1</definedName>"#,
        r#"<definedName name="_xlnm.Print_Area" localSheetId="1" comment="second">Sheet1!$B$1</definedName>"#,
        r#"</definedNames></workbook>"#,
    );
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        workbook_xml.as_bytes().to_vec(),
    );

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.defined_names.remove(0);
    workbook.defined_names[0].local_sheet = Some(SheetId(0));
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = String::from_utf8(part_bytes(&saved, "xl/workbook.xml")).unwrap();

    assert_eq!(written.matches("<definedName ").count(), 1, "{written}");
    assert!(
        !written.contains(r#"comment="first""#),
        "the removed entry's markup was reattached: {written}"
    );
    assert!(written.contains("Sheet1!$B$1"), "{written}");
}

/// A long root prefix used to be repeated on every generated element, turning
/// a bounded input into quadratic output.
#[test]
fn binds_generated_fragments_once_instead_of_repeating_a_long_prefix() {
    let prefix = "p".repeat(4096);
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[2] = (
        "xl/worksheets/sheet1.xml".to_owned(),
        format!(
            r#"<{prefix}:worksheet xmlns:{prefix}="{main}"><{prefix}:sheetData/></{prefix}:worksheet>"#
        )
        .into_bytes(),
    );

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    for row in 0..256 {
        workbook.sheets[0].set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Number { value: 1.0 },
                ..Cell::default()
            },
        );
    }
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = part_bytes(&saved, "xl/worksheets/sheet1.xml");

    assert!(
        written.len() < 32 * 1024,
        "generated worksheet grew to {} bytes",
        written.len()
    );
    assert_eq!(
        parse_workbook(&saved).unwrap().sheets[0]
            .iter_cells()
            .count(),
        256
    );
}

const MCE_NAMESPACES: &str = concat!(
    r#" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#,
    r#" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#,
    r#" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main""#,
);

fn mce_package(worksheet_body: &str) -> Vec<(String, Vec<u8>)> {
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[2] = (
        "xl/worksheets/sheet1.xml".to_owned(),
        format!("<worksheet{MCE_NAMESPACES}>{worksheet_body}</worksheet>").into_bytes(),
    );
    parts
}

/// An `mc:AlternateContent` branch stands in for the element inside it, so a
/// newly inserted sibling has to be ordered against that element's rank.
#[test]
fn orders_new_children_against_alternate_content_branches() {
    let body = concat!(
        r#"<sheetData/>"#,
        r#"<mc:AlternateContent><mc:Choice Requires="x14">"#,
        r#"<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>TRUE()</formula></cfRule></conditionalFormatting>"#,
        r#"</mc:Choice></mc:AlternateContent>"#,
        r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#,
    );
    let parsed = parse_workbook_with_package(&mce_package(body)).unwrap();

    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0]
        .merges
        .push(xlsx_model::CellRange::parse_a1("D1:E1").unwrap());
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    let merges = written.find("<mergeCells").unwrap();
    let branch = written.find("<mc:AlternateContent").unwrap();
    let margins = written.find("<pageMargins").unwrap();
    assert!(
        merges < branch && branch < margins,
        "mergeCells must precede the conditionalFormatting branch: {written}"
    );
}

/// Patching inside a compatibility branch is out of reach, so a save that
/// would duplicate an owned singleton is refused instead.
#[test]
fn refuses_to_duplicate_a_singleton_hidden_in_a_branch() {
    let body = concat!(
        r#"<mc:AlternateContent><mc:Choice Requires="x14">"#,
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
        r#"</mc:Choice></mc:AlternateContent>"#,
    );
    let parsed = parse_workbook_with_package(&mce_package(body)).unwrap();

    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 9.0);
    let error = serialize_workbook_with_package(&workbook, &parsed.package).unwrap_err();

    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message) if message.contains("sheetData")),
        "{error:?}"
    );
}

/// Freeze-pane edits used to vanish, because the retained-sheet renderer never
/// replaced `sheetViews`.
#[test]
fn overlays_freeze_panes_onto_retained_sheet_views() {
    let body = r#"<sheetViews><sheetView tabSelected="1" zoomScale="120" workbookViewId="0"><selection activeCell="C3" sqref="C3"/></sheetView></sheetViews><sheetData/>"#;
    let parts = package(body, &[], false);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].freeze_pane = Some(FreezePane::new(1, 2, CellRef::parse_a1("C2").unwrap()));
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(written.contains(r#"state="frozen""#), "{written}");
    assert!(written.contains(r#"zoomScale="120""#), "{written}");
    assert!(
        written.contains(r#"<selection activeCell="C3""#),
        "{written}"
    );
    assert!(
        written.find("<pane").unwrap() < written.find("<selection").unwrap(),
        "pane must precede selection: {written}"
    );

    let reparsed = parse_workbook(&saved).unwrap();
    assert_eq!(
        reparsed.sheets[0].freeze_pane,
        workbook.sheets[0].freeze_pane
    );
}

#[test]
fn removes_the_pane_when_a_sheet_is_unfrozen() {
    let body = r#"<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/></sheetView></sheetViews><sheetData/>"#;
    let parts = package(body, &[], false);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert!(parsed.workbook.sheets[0].freeze_pane.is_some());

    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].freeze_pane = None;
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(!written.contains("<pane"), "{written}");
    assert!(written.contains("<selection"), "{written}");
    assert!(
        parse_workbook(&saved).unwrap().sheets[0]
            .freeze_pane
            .is_none()
    );
}

/// Hyperlink edits must reach both the worksheet and its relationship part,
/// without disturbing the drawings and comments living in the same part.
#[test]
fn overlays_hyperlinks_and_merges_the_worksheet_relationships() {
    let body = r#"<sheetData/><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks><drawing r:id="rId2"/>"#;
    let mut parts = package(body, &[], false);
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://old.example" TargetMode="External"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#.to_vec(),
    ));

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].hyperlinks = vec![Hyperlink {
        range: xlsx_model::CellRange::parse_a1("B2").unwrap(),
        external_target: Some("https://new.example/".to_owned()),
        location: None,
        tooltip: None,
        display: None,
    }];
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    let rels =
        String::from_utf8(part_bytes(&saved, "xl/worksheets/_rels/sheet1.xml.rels")).unwrap();

    assert!(sheet.contains(r#"ref="B2""#), "{sheet}");
    assert!(sheet.contains(r#"<drawing r:id="rId2"/>"#), "{sheet}");
    assert!(rels.contains("../drawings/drawing1.xml"), "{rels}");
    assert!(rels.contains("https://new.example/"), "{rels}");
    assert!(!rels.contains("https://old.example"), "{rels}");

    let id = sheet
        .split_once("r:id=\"")
        .map(|(_, rest)| rest.split_once('"').unwrap().0.to_owned())
        .unwrap();
    assert!(
        rels.contains(&format!(r#"Id="{id}""#)),
        "hyperlink id {id} is not backed by {rels}"
    );
    assert_eq!(
        parse_workbook(&saved).unwrap().sheets[0].hyperlinks,
        workbook.sheets[0].hyperlinks
    );
}

/// A new sheet emitted `r:id` values with no relationship part behind them.
#[test]
fn writes_relationships_for_hyperlinks_on_new_sheets() {
    let parts = package(r#"<sheetData/>"#, &[], false);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut workbook = parsed.workbook.clone();
    let mut added = xlsx_model::Sheet::new("Added");
    added.hyperlinks = vec![Hyperlink {
        range: xlsx_model::CellRange::parse_a1("A1").unwrap(),
        external_target: Some("https://example.test/".to_owned()),
        location: None,
        tooltip: None,
        display: None,
    }];
    workbook.sheets.push(added);
    let saved =
        serialize_workbook_with_package_and_origins(&workbook, &parsed.package, &[Some(0), None])
            .unwrap();

    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet2.xml")).unwrap();
    let rels =
        String::from_utf8(part_bytes(&saved, "xl/worksheets/_rels/sheet2.xml.rels")).unwrap();
    let id = sheet
        .split_once("r:id=\"")
        .map(|(_, rest)| rest.split_once('"').unwrap().0.to_owned())
        .unwrap();
    assert!(rels.contains(&format!(r#"Id="{id}""#)), "{rels}");
    assert_eq!(
        parse_workbook(&saved).unwrap().sheets[1].hyperlinks,
        workbook.sheets[1].hyperlinks
    );
}

/// A Strict package binds `r` to the Strict relationships namespace, so a new
/// sheet must not hard-code the Transitional one.
#[test]
fn binds_new_strict_sheets_to_the_strict_relationship_namespace() {
    let workbook_xml = r#"<workbook xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        workbook_xml.as_bytes().to_vec(),
    );

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    let mut added = xlsx_model::Sheet::new("Added");
    added.hyperlinks = vec![Hyperlink {
        range: xlsx_model::CellRange::parse_a1("A1").unwrap(),
        external_target: Some("https://example.test/".to_owned()),
        location: None,
        tooltip: None,
        display: None,
    }];
    workbook.sheets.push(added);
    let saved =
        serialize_workbook_with_package_and_origins(&workbook, &parsed.package, &[Some(0), None])
            .unwrap();

    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet2.xml")).unwrap();
    assert!(
        sheet.contains(r#"xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships""#),
        "{sheet}"
    );
}

#[test]
fn a_created_table_takes_the_namespaces_and_place_of_its_sheet() {
    let strict = "http://purl.oclc.org/ooxml";
    for prefix in ["", "x:"] {
        let bound = if prefix.is_empty() { "" } else { ":x" };
        let main = format!(r#"xmlns{bound}="{strict}/spreadsheetml/main""#);
        let workbook_xml = format!(
            r#"<{prefix}workbook {main} xmlns:rel="{strict}/officeDocument/relationships"><{prefix}sheets><{prefix}sheet name="Sheet1" sheetId="1" rel:id="rId1"/></{prefix}sheets></{prefix}workbook>"#
        );
        let sheet_xml = format!(
            r#"<{prefix}worksheet {main}><{prefix}sheetData><{prefix}row r="1"><{prefix}c r="A1" t="inlineStr"><{prefix}is><{prefix}t>A &amp; B</{prefix}t></{prefix}is></{prefix}c></{prefix}row></{prefix}sheetData><{prefix}pageMargins left="1" right="1" top="1" bottom="1" header="1" footer="1"/><{prefix}extLst><{prefix}ext uri="kept"/></{prefix}extLst></{prefix}worksheet>"#
        );
        let mut parts = package("<sheetData/>", &[], false);
        for (path, bytes) in &mut parts {
            match path.as_str() {
                "xl/workbook.xml" => *bytes = workbook_xml.clone().into_bytes(),
                "xl/worksheets/sheet1.xml" => *bytes = sheet_xml.clone().into_bytes(),
                _ => {}
            }
        }
        let parsed = parse_workbook_with_package(&parts).unwrap();
        let mut workbook = parsed.workbook.clone();
        workbook.tables.push(xlsx_model::Table {
            name: "Sales".into(),
            sheet: xlsx_model::SheetId(0),
            range: xlsx_model::CellRange::parse_a1("A1:A2").unwrap(),
            header_rows: 1,
            totals_rows: 0,
            columns: vec!["A & B".into()],
            style: Vec::new(),
            filtered: false,
            created: Some(xlsx_model::CreatedTable::default()),
        });
        let saved =
            serialize_workbook_with_package_and_origins(&workbook, &parsed.package, &[Some(0)])
                .unwrap();
        let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
        let (margins, list, rest) = (
            sheet.find("pageMargins").unwrap(),
            sheet.find("tableParts").unwrap(),
            sheet.find("extLst").unwrap(),
        );
        assert!(margins < list && list < rest, "{sheet}");
        assert!(sheet.contains(&format!("{strict}/officeDocument/relationships")));
        let table = String::from_utf8(part_bytes(&saved, "xl/tables/table1.xml")).unwrap();
        assert!(
            table.contains(&format!("{strict}/spreadsheetml/main")),
            "{table}"
        );
        let reopened = parse_workbook_with_package(&saved).unwrap();
        assert_eq!(reopened.workbook.tables[0].columns, ["A & B"]);
        assert_eq!(reopened.workbook.tables[0].range, workbook.tables[0].range);
        let mut again = reopened.workbook.clone();
        again.tables.push(xlsx_model::Table {
            name: "More".into(),
            range: xlsx_model::CellRange::parse_a1("C1:C2").unwrap(),
            header_rows: 0,
            columns: vec!["Column1".into()],
            ..workbook.tables[0].clone()
        });
        let twice =
            serialize_workbook_with_package_and_origins(&again, &reopened.package, &[Some(0)])
                .unwrap();
        for (parts, count) in [(&saved, 1), (&twice, 2)] {
            let sheet = String::from_utf8(part_bytes(parts, "xl/worksheets/sheet1.xml")).unwrap();
            let list = &sheet[sheet.find("tableParts").unwrap()..];
            let list = &list[..list.find('>').unwrap()];
            assert!(list.contains(&format!(r#"count="{count}""#)), "{list}");
            assert!(list.matches("xmlns=").count() <= 1, "{list}");
        }
        assert_eq!(
            parse_workbook_with_package(&twice)
                .unwrap()
                .workbook
                .tables
                .len(),
            2
        );
    }
}

fn edit_a1(workbook: &mut Workbook, value: f64) {
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Number { value },
            ..Cell::default()
        },
    );
}

/// The model carries a subset of the stylesheet, so an edit that does not
/// touch styles must not push the part through that subset.
#[test]
fn keeps_the_stylesheet_when_styles_are_untouched() {
    let parts = package_styled(r#"<sheetData/>"#, Some(STYLED), None);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 5.0);
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();

    assert_eq!(
        part_bytes(&saved, "xl/styles.xml"),
        part_bytes(&parts, "xl/styles.xml")
    );
}

/// A stylesheet holding only differential formats still backs `dxfId`
/// references from conditional formatting; deleting it breaks the workbook.
#[test]
fn keeps_a_stylesheet_that_models_nothing() {
    let styles = r#"<dxfs count="1"><dxf><font><b/></font></dxf></dxfs><tableStyles count="0"/>"#;
    let body = r#"<sheetData/><conditionalFormatting sqref="A1:A9"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE()</formula></cfRule></conditionalFormatting>"#;
    let parts = package_styled(body, Some(styles), None);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert!(!parsed.workbook.styles.is_empty());

    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 5.0);
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();

    assert_eq!(
        part_bytes(&saved, "xl/styles.xml"),
        part_bytes(&parts, "xl/styles.xml")
    );
    assert!(content_types_text(&saved).contains("/xl/styles.xml"));
}

/// A `dxf` number format belongs to its conditional format; promoting one to
/// the cell pool would redefine a builtin id for untouched cells.
#[test]
fn dxf_number_formats_stay_out_of_the_cell_pool() {
    let num_fmts = r#"<numFmts count="2"><numFmt numFmtId="3" formatCode="0.0"/><numFmt numFmtId="164" formatCode="0.000"/></numFmts>"#;
    let dxfs = r#"<dxfs count="2"><dxf><numFmt numFmtId="14" formatCode="0.00%"/></dxf><dxf><font><b/></font><numFmt numFmtId="165" formatCode="@"/></dxf></dxfs>"#;
    let ext = r#"<extLst><ext uri="{46F421CA-312F-682f-3DD2-61675219B42D}"><dxfs count="1"><dxf><numFmt numFmtId="166" formatCode="0%"/></dxf></dxfs></ext></extLst>"#;
    let styles = format!(
        r#"{num_fmts}<fonts count="1"><font><sz val="11"/></font></fonts><cellXfs count="2"><xf numFmtId="0" fontId="0"/><xf numFmtId="14" fontId="0" applyNumberFormat="1"/></cellXfs>{dxfs}{ext}"#
    );
    let parts = package_styled(
        r#"<sheetData><row r="1"><c r="A1" s="1"><v>43678</v></c><c r="B1"><v>1</v></c></row></sheetData>"#,
        Some(&styles),
        None,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let pool = vec![(3, "0.0".to_string()), (164, "0.000".to_string())];
    assert_eq!(parsed.workbook.styles.num_fmts, pool);

    let mut wb = parsed.workbook.clone();
    let mut format = wb.styles.cell_format(None);
    format.font.bold = true;
    wb.sheets[0].cell_mut(CellRef::new(0, 1)).unwrap().style =
        wb.styles.intern_cell_format(&format).unwrap();
    let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/styles.xml")).unwrap();
    assert!(xml.contains(num_fmts), "{xml}");
    assert!(xml.contains(dxfs), "{xml}");
    assert!(xml.contains(ext), "{xml}");

    let reopened = parse_workbook(&saved).unwrap();
    assert_eq!(reopened.styles.num_fmts, pool);
    assert_eq!(reopened.styles.format_code_for(1), FormatCode::Builtin(14));
    let bold = reopened.styles.cell_format(cell_at(&reopened, "B1").style);
    assert!(bold.font.bold);
}

/// Pools close with their element, so a `dxf` font is never a cell font.
#[test]
fn dxf_fonts_stay_out_of_the_font_pool() {
    let styles = r#"<fonts count="1"><font><sz val="11"/></font></fonts><dxfs count="1"><dxf><font><b/></font></dxf></dxfs>"#;
    let parts = package_styled("<sheetData/>", Some(styles), None);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(parsed.workbook.styles.fonts.len(), 1);
}

#[test]
fn font_underline_kinds_read_and_round_trip() {
    use xlsx_model::RunUnderline;
    let source = [
        ("<u/>", RunUnderline::Single),
        (r#"<u val="single"/>"#, RunUnderline::Single),
        (r#"<u val="double"/>"#, RunUnderline::Double),
        (
            r#"<u val="singleAccounting"/>"#,
            RunUnderline::SingleAccounting,
        ),
        (
            r#"<u val="doubleAccounting"/>"#,
            RunUnderline::DoubleAccounting,
        ),
        (r#"<u val="none"/>"#, RunUnderline::None),
        (r#"<u val="none"></u>"#, RunUnderline::None),
        ("", RunUnderline::None),
    ];
    let fonts: String = source
        .iter()
        .map(|(u, _)| format!(r#"<font>{u}<sz val="11"/></font>"#))
        .collect();
    let styles = format!(r#"<fonts count="{}">{fonts}</fonts>"#, source.len());
    let parts = package_styled("<sheetData/>", Some(&styles), None);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let read: Vec<_> = parsed
        .workbook
        .styles
        .fonts
        .iter()
        .map(|f| f.underline)
        .collect();
    assert_eq!(read, source.map(|(_, kind)| kind));
    let unchanged = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    assert_eq!(
        part_bytes(&unchanged, "xl/styles.xml"),
        part_bytes(&parts, "xl/styles.xml")
    );

    let kinds = [
        RunUnderline::Single,
        RunUnderline::Double,
        RunUnderline::SingleAccounting,
        RunUnderline::DoubleAccounting,
    ];
    let mut workbook = parsed.workbook.clone();
    for (col, underline) in kinds.into_iter().enumerate() {
        let mut format = workbook.styles.cell_format(None);
        format.font.bold = true;
        format.font.underline = underline;
        let style = workbook.styles.intern_cell_format(&format).unwrap();
        workbook.sheets[0].set_cell(
            CellRef::new(0, col as u32),
            Cell {
                value: CellValue::Number { value: 1.0 },
                style,
                ..Cell::default()
            },
        );
    }
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let xml = String::from_utf8(part_bytes(&saved, "xl/styles.xml")).unwrap();
    assert!(xml.contains(r#"<font><b/><u val="double"/>"#), "{xml}");
    let reopened = parse_workbook(&saved).unwrap();
    for (col, underline) in kinds.into_iter().enumerate() {
        let cell = reopened.sheets[0]
            .cell(CellRef::new(0, col as u32))
            .unwrap();
        assert_eq!(
            reopened.styles.cell_format(cell.style).font.underline,
            underline
        );
    }
}

fn style_branch(content: &str, branch: &str) -> String {
    format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:{branch}>{content}</mc:{branch}></mc:AlternateContent>"#
    )
}

#[test]
fn wrapped_number_format_entries_read_fallback() {
    let entry = style_branch(r#"<numFmt numFmtId="164" formatCode="0.000"/>"#, "Fallback");
    let styles = format!(r#"<numFmts count="1">{entry}</numFmts>"#);
    let workbook = parse_workbook(&package_styled("<sheetData/>", Some(&styles), None)).unwrap();
    assert_eq!(workbook.styles.num_fmts, [(164, "0.000".into())]);
}

#[test]
fn wrapped_number_format_pools_read_one_choice() {
    let styles = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><numFmts><numFmt numFmtId="164" formatCode="0.000"/></numFmts></mc:Choice><mc:Choice Requires="x15"><numFmts><numFmt numFmtId="165" formatCode="0%"/></numFmts></mc:Choice><mc:Fallback><numFmts><numFmt numFmtId="166" formatCode="@"/></numFmts></mc:Fallback></mc:AlternateContent>"#;
    let workbook = parse_workbook(&package_styled("<sheetData/>", Some(styles), None)).unwrap();
    assert_eq!(workbook.styles.num_fmts, [(164, "0.000".into())]);
}

#[test]
fn wrapped_style_pools_and_entries_keep_indices_and_exclude_dxfs() {
    let font = style_branch(r#"<font><b/></font>"#, "Choice");
    let fonts = style_branch(&format!("<fonts><font/>{font}</fonts>"), "Fallback");
    let xf = style_branch(r#"<xf fontId="1" fillId="1" borderId="1"/>"#, "Fallback");
    let xfs = style_branch(&format!("<cellXfs><xf/>{xf}</cellXfs>"), "Choice");
    let fills = style_branch(
        r#"<fills><fill/><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills>"#,
        "Fallback",
    );
    let border = style_branch(r#"<border><left style="thin"/></border>"#, "Choice");
    let styles = format!(
        r#"{fonts}{fills}<borders><border/>{border}</borders>{xfs}<dxfs><dxf><font><i/></font><fill/><border/><numFmt numFmtId="14" formatCode="@"/></dxf></dxfs><extLst><ext><fonts><font><i/></font></fonts><numFmts><numFmt numFmtId="165" formatCode="0%"/></numFmts></ext></extLst>"#
    );
    let workbook = parse_workbook(&package_styled("<sheetData/>", Some(&styles), None)).unwrap();
    assert_eq!(workbook.styles.fonts.len(), 2);
    assert_eq!(workbook.styles.fills.len(), 2);
    assert_eq!(workbook.styles.borders.len(), 2);
    assert_eq!(workbook.styles.cell_xfs.len(), 2);
    assert!(workbook.styles.num_fmts.is_empty());
    let format = workbook.styles.cell_format(Some(1));
    assert!(format.font.bold);
    assert_eq!(format.fill, Fill::Solid(Color::Rgb("#ff0000".into())));
    assert_eq!(format.border.left.unwrap().style, BorderStyle::Thin);
}

#[test]
fn style_edits_refuse_wrapped_pools_without_reusing_number_format_ids() {
    for branch in ["Fallback", "Choice"] {
        for wrapped_pool in [false, true] {
            let entry = r#"<numFmt numFmtId="164" formatCode="0.000"/>"#;
            let pool = if wrapped_pool {
                style_branch(
                    &style_branch(&format!("<numFmts>{entry}</numFmts>"), branch),
                    branch,
                )
            } else {
                format!("<numFmts>{}</numFmts>", style_branch(entry, branch))
            };
            let styles = format!(r#"{pool}<cellXfs><xf numFmtId="164"/></cellXfs>"#);
            let parts = package_styled(
                r#"<sheetData><row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData>"#,
                Some(&styles),
                None,
            );
            let parsed = parse_workbook_with_package(&parts).unwrap();
            let unchanged =
                serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
            assert_eq!(
                part_bytes(&unchanged, "xl/styles.xml"),
                part_bytes(&parts, "xl/styles.xml")
            );
            let mut workbook = parsed.workbook.clone();
            let format = xlsx_model::CellFormat {
                number_format: xlsx_model::NumberFormat::Custom {
                    pattern: "0.0000".into(),
                },
                ..Default::default()
            };
            let style = workbook
                .styles
                .intern_cell_format(&format)
                .unwrap()
                .unwrap();
            assert_ne!(
                workbook.styles.cell_xfs[style as usize].num_fmt_id,
                Some(164)
            );
            assert_eq!(workbook.styles.num_fmts[0], (164, "0.000".into()));
            assert_eq!(
                workbook.styles.format_code_for(0),
                FormatCode::Custom("0.000")
            );
            workbook.sheets[0]
                .cell_mut(CellRef::new(0, 1))
                .unwrap()
                .style = Some(style);
            let error = serialize_workbook_with_package(&workbook, &parsed.package).unwrap_err();
            assert!(matches!(error, ParseError::UnsupportedEdit(_)), "{error:?}");
        }
    }
}

#[test]
fn style_edits_refuse_wrapped_font_entries() {
    let font = style_branch("<font><b/></font>", "Fallback");
    let styles = format!("<fonts>{font}</fonts><cellXfs><xf fontId=\"0\"/></cellXfs>");
    let parts = package_styled("<sheetData/>", Some(&styles), None);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    let mut format = workbook.styles.cell_format(Some(0));
    format.font.italic = true;
    workbook.styles.intern_cell_format(&format).unwrap();
    let error = serialize_workbook_with_package(&workbook, &parsed.package).unwrap_err();
    assert!(matches!(error, ParseError::UnsupportedEdit(_)), "{error:?}");
}

/// Interning a new format appends one `xf`; every pool entry the model left
/// alone must keep its source markup.
#[test]
fn patches_only_the_style_pool_entries_that_changed() {
    let parts = package_styled(r#"<sheetData/>"#, Some(STYLED), None);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut workbook = parsed.workbook.clone();
    let mut format = workbook.styles.cell_format(None);
    format.font.italic = true;
    let style = workbook
        .styles
        .intern_cell_format(&format)
        .unwrap()
        .unwrap();
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Number { value: 1.0 },
            style: Some(style),
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = String::from_utf8(part_bytes(&saved, "xl/styles.xml")).unwrap();

    assert!(
        written.contains(r#"<patternFill patternType="gray125"/>"#),
        "lost the gray125 convention fill: {written}"
    );
    assert!(
        written.contains(r#"<bgColor indexed="64"/>"#),
        "lost an unmodeled fill child: {written}"
    );
    assert!(
        written.contains(r#"<numFmt numFmtId="164" formatCode="0.0&quot;%&quot;"/>"#),
        "lost the source number format markup: {written}"
    );
    assert!(
        written.contains("<i/>"),
        "new font was not written: {written}"
    );
}

/// A Strict package must not gain a Transitional DrawingML theme.
#[test]
fn writes_a_strict_theme_for_a_strict_package() {
    let workbook_xml = r#"<workbook xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        workbook_xml.as_bytes().to_vec(),
    );

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.styles.fonts.push(xlsx_model::styles::Font {
        bold: true,
        ..Default::default()
    });
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let theme = String::from_utf8(part_bytes(&saved, "xl/theme/theme1.xml")).unwrap();

    assert!(
        theme.contains(r#"xmlns:a="http://purl.oclc.org/ooxml/drawingml/main""#),
        "strict package gained a transitional theme: {theme}"
    );
}

fn content_types_text<S: AsRef<[u8]>>(parts: &[(String, S)]) -> String {
    String::from_utf8(
        parts
            .iter()
            .find(|(path, _)| path == "[Content_Types].xml")
            .unwrap()
            .1
            .as_ref()
            .to_vec(),
    )
    .unwrap()
}

/// A part typed by `<Default Extension=…>` must keep that type; inventing an
/// override retypes chartsheets and macro-enabled workbooks.
#[test]
fn keeps_content_types_resolved_through_default_extensions() {
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/vnd.ms-excel.worksheet+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>"#);

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("A1").unwrap(),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let types = content_types_text(&saved);

    assert!(types.contains("application/vnd.ms-excel.sheet.macroEnabled.main+xml"));
    assert!(
        !types.contains("spreadsheetml.worksheet+xml"),
        "worksheet was retyped away from its Default: {types}"
    );
    assert!(
        !types.contains(r#"PartName="/xl/worksheets/sheet1.xml""#),
        "redundant override added over a Default: {types}"
    );
}

/// `saturating_add` handed every new sheet `u32::MAX` once the source used it.
#[test]
fn allocates_distinct_sheet_ids_past_the_maximum() {
    let workbook_xml = format!(
        r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="{}" r:id="rId1"/></sheets></workbook>"#,
        u32::MAX
    );
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = ("xl/workbook.xml".to_owned(), workbook_xml.into_bytes());

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets.push(xlsx_model::Sheet::new("Added"));
    workbook.sheets.push(xlsx_model::Sheet::new("AlsoAdded"));
    let saved = serialize_workbook_with_package_and_origins(
        &workbook,
        &parsed.package,
        &[Some(0), None, None],
    )
    .unwrap();

    let written = String::from_utf8(
        saved
            .iter()
            .find(|(path, _)| path == "xl/workbook.xml")
            .unwrap()
            .1
            .clone(),
    )
    .unwrap();
    let mut ids = written
        .match_indices("sheetId=\"")
        .map(|(index, needle)| {
            let rest = &written[index + needle.len()..];
            rest[..rest.find('"').unwrap()].to_owned()
        })
        .collect::<Vec<_>>();
    assert_eq!(ids.len(), 3);
    ids.sort();
    ids.dedup();
    assert_eq!(ids.len(), 3, "duplicate sheetId in {written}");
}

/// `<sst/>` and `<styleSheet/>` are schema-valid; capture must treat a
/// self-closing root as an empty template rather than a missing one.
#[test]
fn captures_self_closing_template_roots() {
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts.push((
        "xl/sharedStrings.xml".to_owned(),
        br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#.to_vec(),
    ));
    parts.push((
        "xl/styles.xml".to_owned(),
        br#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#
            .to_vec(),
    ));

    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert!(parsed.workbook.shared_strings.is_empty());

    let mut workbook = parsed.workbook.clone();
    workbook.shared_strings = vec!["added".to_owned()];
    let written =
        shared_strings_text(&serialize_workbook_with_package(&workbook, &parsed.package).unwrap());
    assert!(written.starts_with("<sst "));
    assert!(written.contains(r#"<si><t xml:space="preserve">added</t></si>"#));
    assert!(written.ends_with("</sst>"));
}

const BOM: &[u8] = b"\xEF\xBB\xBF";

fn with_bom(parts: Vec<(String, Vec<u8>)>) -> Vec<(String, Vec<u8>)> {
    parts
        .into_iter()
        .map(|(path, bytes)| {
            let mut prefixed = BOM.to_vec();
            prefixed.extend_from_slice(
                b"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n",
            );
            prefixed.extend_from_slice(&bytes);
            (path, prefixed)
        })
        .collect()
}

#[test]
fn edits_save_over_parts_that_start_with_a_byte_order_mark() {
    let mut parts = package_styled(
        r#"<cols><col min="1" max="2" width="12" customWidth="1"/></cols><sheetData><row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" t="s"><v>0</v></c></row><row r="5"><c r="D5"><f>A1*2</f><v>2</v></c></row></sheetData>"#,
        Some(
            r#"<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf fontId="0" fillId="0" borderId="0"/></cellXfs>"#,
        ),
        None,
    );
    parts.push((
        "xl/sharedStrings.xml".into(),
        br#"<sst count="1" uniqueCount="1"><si><t>kept</t></si></sst>"#.to_vec(),
    ));
    let parts = with_bom(parts);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut wb = parsed.workbook.clone();
    let mut format = wb.styles.cell_format(Some(0));
    format.font.bold = true;
    let bold = wb.styles.intern_cell_format(&format).unwrap();
    let a1 = wb.sheets[0].cell_mut(CellRef::new(0, 0)).unwrap();
    a1.value = CellValue::Number { value: 2.0 };
    a1.style = bold;
    wb.shared_strings.push("added".into());
    wb.sheets[0].set_cell(
        CellRef::parse_a1("C1").unwrap(),
        Cell {
            value: CellValue::Text {
                value: "added".into(),
            },
            ..Cell::default()
        },
    );

    let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
    for path in [
        "xl/workbook.xml",
        "xl/worksheets/sheet1.xml",
        "xl/sharedStrings.xml",
        "xl/styles.xml",
    ] {
        let bytes = part_bytes(&saved, path);
        assert!(bytes.starts_with(BOM), "{path} lost its byte order mark");
        assert_ne!(bytes, part_bytes(&parts, path), "{path} was not rewritten");
    }
    let sheet = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(
        sheet.contains(r#"<cols><col min="1" max="2" width="12" customWidth="1"/></cols>"#),
        "{sheet}"
    );
    let reopened = parse_workbook(&saved).unwrap();
    let a1 = cell_at(&reopened, "A1");
    assert_eq!(a1.value, CellValue::Number { value: 2.0 });
    assert!(reopened.styles.cell_format(a1.style).font.bold);
    assert_eq!(
        cell_at(&reopened, "B1").value,
        CellValue::Text {
            value: "kept".into()
        }
    );
    assert_eq!(
        cell_at(&reopened, "C1").value,
        CellValue::Text {
            value: "added".into()
        }
    );
    assert_eq!(cell_at(&reopened, "D5").formula.as_deref(), Some("A1*2"));
}

#[test]
fn edits_save_over_a_byte_order_mark_without_a_declaration_and_a_self_closing_root() {
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts.push(("xl/sharedStrings.xml".into(), b"<sst/>".to_vec()));
    for (_, bytes) in &mut parts {
        bytes.splice(0..0, BOM.iter().copied());
    }
    let parsed = parse_workbook_with_package(&parts).unwrap();

    let mut wb = parsed.workbook.clone();
    wb.shared_strings.push("added".into());
    wb.sheets[0].set_cell(
        CellRef::parse_a1("B1").unwrap(),
        Cell {
            value: CellValue::Text {
                value: "added".into(),
            },
            ..Cell::default()
        },
    );

    let saved = serialize_workbook_with_package(&wb, &parsed.package).unwrap();
    let strings = part_bytes(&saved, "xl/sharedStrings.xml");
    assert!(strings.starts_with(BOM));
    assert!(strings.ends_with(b"</sst>"));
    for path in ["xl/workbook.xml", "xl/worksheets/sheet1.xml"] {
        assert!(part_bytes(&saved, path).starts_with(BOM), "{path}");
    }
    let reopened = parse_workbook(&saved).unwrap();
    assert_eq!(
        cell_at(&reopened, "A1").value,
        CellValue::Number { value: 1.0 }
    );
    assert_eq!(
        cell_at(&reopened, "B1").value,
        CellValue::Text {
            value: "added".into()
        }
    );
}

/// Two `<si>` entries can carry the same text with different runs. A cell must
/// keep pointing at the entry it was authored against.
#[test]
fn keeps_cells_on_their_own_shared_string_entry() {
    let rich = r#"<si><r><rPr><b/></rPr><t>Total</t></r></si>"#;
    let sst = format!(r#"<sst count="2" uniqueCount="1"><si><t>Total</t></si>{rich}</sst>"#);
    let body = r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>"#;
    let mut parts = package(body, &[], false);
    parts.push(("xl/sharedStrings.xml".to_owned(), sst.into_bytes()));

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("C1").unwrap(),
        Cell {
            value: CellValue::Number { value: 1.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet1.xml")).unwrap();

    assert!(
        written.contains(r#"<c r="A1" t="s"><v>0</v></c>"#),
        "{written}"
    );
    assert!(
        written.contains(r#"<c r="B1" t="s"><v>1</v></c>"#),
        "B1 was moved onto another entry with the same text: {written}"
    );
}

/// A shared-string part reached through a non-conventional relationship target
/// parsed as empty, so an edited save deleted it and blanked every cell.
#[test]
fn resolves_shared_strings_through_the_workbook_relationship() {
    let mut parts = package(
        r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>"#,
        &[],
        false,
    );
    parts[1] = (
        "xl/_rels/workbook.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="strings/custom.xml"/></Relationships>"#.to_vec(),
    );
    parts.push((
        "xl/strings/custom.xml".to_owned(),
        br#"<sst count="1" uniqueCount="1"><si><t>Hello</t></si></sst>"#.to_vec(),
    ));

    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(parsed.workbook.shared_strings, vec!["Hello".to_owned()]);
    assert_eq!(
        cell_at(&parsed.workbook, "A1").value,
        CellValue::Text {
            value: "Hello".into()
        }
    );

    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("B1").unwrap(),
        Cell {
            value: CellValue::Number { value: 2.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    assert_eq!(
        part_bytes(&saved, "xl/strings/custom.xml"),
        part_bytes(&parts, "xl/strings/custom.xml")
    );
    assert_eq!(
        cell_at(&parse_workbook(&saved).unwrap(), "A1").value,
        CellValue::Text {
            value: "Hello".into()
        }
    );
}

fn shared_strings_text<S: AsRef<[u8]>>(parts: &[(String, S)]) -> String {
    String::from_utf8(
        parts
            .iter()
            .find(|(path, _)| path == "xl/sharedStrings.xml")
            .unwrap()
            .1
            .as_ref()
            .to_vec(),
    )
    .unwrap()
}

/// A relationship prefix is source-controlled, so repeating it on every
/// generated sheet and hyperlink amplifies it. Generated attributes use a
/// fixed prefix and bind the source URI on the fragment instead.
#[test]
fn generated_relationship_attributes_never_repeat_a_source_prefix() {
    let prefix = "p".repeat(4096);
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        format!(
            r#"<workbook xmlns:{prefix}="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" {prefix}:id="rId1"/></sheets></workbook>"#
        )
        .into_bytes(),
    );

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets.push(xlsx_model::Sheet::new("Added"));
    workbook.sheets[1].hyperlinks.push(Hyperlink {
        range: xlsx_model::CellRange::parse_a1("A1").unwrap(),
        external_target: Some("https://example.invalid/".to_owned()),
        location: None,
        tooltip: None,
        display: None,
    });
    let origins = vec![Some(0), None];
    let saved =
        serialize_workbook_with_package_and_origins(&workbook, &parsed.package, &origins).unwrap();

    let written = String::from_utf8(part_bytes(&saved, "xl/workbook.xml")).unwrap();
    assert_eq!(written.matches(&prefix).count(), 2, "{written}");
    assert!(written.contains(r#"r:id="rId2""#), "{written}");
    assert!(
        written.contains(
            r#"<sheets xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
        ),
        "{written}"
    );

    let added = String::from_utf8(part_bytes(&saved, "xl/worksheets/sheet2.xml")).unwrap();
    assert!(!added.contains(&prefix), "generated worksheet repeats it");
    assert!(added.contains(r#"<hyperlink ref="A1" r:id="#), "{added}");
    assert_eq!(parse_workbook(&saved).unwrap().sheets.len(), 2);
}

/// Every generated fragment carries the source relationship URI once, so an
/// absurd one is refused before any of them is built.
#[test]
fn refuses_an_oversized_relationship_namespace() {
    let namespace = format!(
        "http://example.invalid/{}/officeDocument/relationships",
        "x".repeat(2048)
    );
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        format!(
            r#"<workbook xmlns:r="{namespace}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
        )
        .into_bytes(),
    );

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);
    let error = serialize_workbook_with_package(&workbook, &parsed.package).unwrap_err();

    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message) if message.contains("relationship namespace")),
        "{error:?}"
    );
}

/// A two-sheet package whose first sheet anchors a chart through a drawing,
/// wired the way Excel writes it: sheet rels -> drawing -> drawing rels ->
/// chart part.
fn charted_package() -> Vec<(String, Vec<u8>)> {
    let mut parts = package(r#"<sheetData/><drawing r:id="rIdDrawing"/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets></workbook>"#.to_vec(),
    );
    parts[1] = (
        "xl/_rels/workbook.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#.to_vec(),
    );
    parts.extend([
        (
            "xl/worksheets/sheet2.xml".to_owned(),
            br#"<worksheet><sheetData/></worksheet>"#.to_vec(),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/drawings/drawing1.xml".to_owned(), DRAWING.to_vec()),
        (
            "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/charts/chart1.xml".to_owned(), CHART.to_vec()),
    ]);
    set_or_push_part(&mut parts, "[Content_Types].xml", CONFORMING_TYPES);
    parts
}

const DRAWING: &[u8] = br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;

const CHART: &[u8] = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:pt idx="0"><c:v>Series</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></c:spPr><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f><c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;

/// A two-sheet package whose sheets each anchor the same chart part through
/// their own drawing. The package format permits it, and the chart's
/// references are unqualified, so each sheet resolves them against itself.
fn shared_chart_package() -> Vec<(String, Vec<u8>)> {
    let mut parts = package(r#"<sheetData/><drawing r:id="rIdDrawing"/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="First" sheetId="1" r:id="rId1"/><sheet name="Second" sheetId="2" r:id="rId2"/></sheets></workbook>"#.to_vec(),
    );
    parts[1] = (
        "xl/_rels/workbook.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#.to_vec(),
    );
    let sheet_rels = |drawing: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/{drawing}"/></Relationships>"#
        )
        .into_bytes()
    };
    parts.extend([
        (
            "xl/worksheets/sheet2.xml".to_owned(),
            br#"<worksheet><sheetData/><drawing r:id="rIdDrawing"/></worksheet>"#.to_vec(),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
            sheet_rels("drawing1.xml"),
        ),
        (
            "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
            sheet_rels("drawing2.xml"),
        ),
        ("xl/drawings/drawing1.xml".to_owned(), DRAWING.to_vec()),
        ("xl/drawings/drawing2.xml".to_owned(), DRAWING.to_vec()),
        (
            "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
            SHARED_DRAWING_RELS.to_vec(),
        ),
        (
            "xl/drawings/_rels/drawing2.xml.rels".to_owned(),
            SHARED_DRAWING_RELS.to_vec(),
        ),
        ("xl/charts/chart1.xml".to_owned(), SHARED_CHART.to_vec()),
    ]);
    parts
}

const SHARED_DRAWING_RELS: &[u8] = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#;

const SHARED_CHART: &[u8] = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>$A$1:$A$2</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;

fn pivoted_package() -> Vec<(String, Vec<u8>)> {
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets></workbook>"#.to_vec(),
    );
    parts[1] = (
        "xl/_rels/workbook.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#.to_vec(),
    );
    parts.push((
        "xl/worksheets/sheet2.xml".to_owned(),
        br#"<worksheet><sheetData/></worksheet>"#.to_vec(),
    ));
    parts.push((
        "xl/pivotcache/pivotCacheDefinition1.xml".to_owned(),
        br#"<pivotCacheDefinition><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#.to_vec(),
    ));
    set_or_push_part(&mut parts, "[Content_Types].xml", CONFORMING_TYPES);
    parts
}

fn unclaimed_chart_package() -> Vec<(String, Vec<u8>)> {
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets></workbook>"#.to_vec(),
    );
    parts[1] = (
        "xl/_rels/workbook.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#.to_vec(),
    );
    parts.push((
        "xl/worksheets/sheet2.xml".to_owned(),
        br#"<worksheet><sheetData/></worksheet>"#.to_vec(),
    ));
    parts.push((
        "xl/charts/chart1.xml".to_owned(),
        br#"<chartSpace><f>Data!$A$1:$A$2</f></chartSpace>"#.to_vec(),
    ));
    set_or_push_part(&mut parts, "[Content_Types].xml", CONFORMING_TYPES);
    parts
}

#[test]
fn refuses_to_strand_pivot_references_at_the_serialization_boundary() {
    let parsed = parse_workbook_with_package(&pivoted_package()).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);

    let provenance = vec![SharedStringCells::new(); 2];
    let reordered = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(1), Some(0)],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(
        matches!(&reordered, ParseError::UnsupportedEdit(message) if message.contains("pivotCacheDefinition1.xml")),
        "{reordered:?}"
    );

    let removed = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[None, Some(1)],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(matches!(removed, ParseError::UnsupportedEdit(_)));

    crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), None],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .expect("dropping a sheet the cache does not name strands nothing");

    let mut renamed = workbook.clone();
    renamed.sheets[0].name = "Renamed".to_owned();
    let renamed = crate::serialize_workbook_with_package_and_origins_after_edits(
        &renamed,
        &parsed.package,
        &[Some(0), Some(1)],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(matches!(renamed, ParseError::UnsupportedEdit(_)));

    let save_in_place = |moved_references| {
        crate::serialize_workbook_with_package_and_origins_after_edits(
            &workbook,
            &parsed.package,
            &[Some(0), Some(1)],
            &provenance,
            SaveEdits {
                changed: true,
                moved_references,
            },
        )
    };
    save_in_place(false).expect("a cell edit strands nothing");
    let axis_edit = save_in_place(true).unwrap_err();
    assert!(
        matches!(&axis_edit, ParseError::UnsupportedEdit(message) if message.contains("pivotCacheDefinition1.xml")),
        "{axis_edit:?}"
    );
}

/// The cache names one range on one sheet, and that is all a structural edit
/// has to stay clear of.
#[test]
fn resolves_the_range_a_pivot_cache_is_built_from() {
    let parsed = parse_workbook_with_package(&pivoted_package()).unwrap();
    let package = &parsed.package;

    assert!(package.reference_naming_sheet("Data").is_some());
    assert!(package.reference_moved_by_rows("Data", 3).is_some());
    assert!(package.reference_moved_by_cols("Data", 1).is_some());
    assert_eq!(package.reference_naming_sheet("Report"), None);
    assert_eq!(package.reference_moved_by_rows("Report", 0), None);
    assert_eq!(package.reference_moved_by_rows("Data", 4), None);
    assert_eq!(package.reference_moved_by_cols("Data", 2), None);
}

/// A cache source this crate does not read names every cell, so nothing
/// structural gets through while one is preserved.
#[test]
fn refuses_everything_for_a_pivot_source_it_cannot_resolve() {
    for (label, attributes, source) in [
        (
            "defined name",
            "",
            r#"<worksheetSource name="SalesRange"/>"#,
        ),
        ("no ref", "", r#"<worksheetSource sheet="Data"/>"#),
        ("no sheet", "", r#"<worksheetSource ref="A1:B4"/>"#),
        (
            "ref and name",
            "",
            r#"<worksheetSource sheet="Data" ref="A1:B4" name="SalesRange"/>"#,
        ),
        (
            "another book",
            "",
            r#"<worksheetSource xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" sheet="Data" ref="A1:B4" r:id="rIdBook"/>"#,
        ),
        (
            "another book, undeclared prefix",
            "",
            r#"<worksheetSource sheet="Data" ref="A1:B4" r:id="rIdBook"/>"#,
        ),
        (
            "an extension beside it",
            "",
            r#"<worksheetSource sheet="Data" ref="A1:B4"/><extLst><ext uri="{F1C0A1B2}"><x14:cacheSource><xm:f>Notes!A1:B100</xm:f></x14:cacheSource></ext></extLst>"#,
        ),
        (
            "external",
            r#" type="external""#,
            r#"<worksheetSource sheet="Data" ref="A1:B4"/>"#,
        ),
        (
            "scenario",
            r#" type="scenario""#,
            r#"<worksheetSource sheet="Data" ref="A1:B4"/>"#,
        ),
        (
            "consolidation carrying an unmodelled child",
            r#" type="consolidation""#,
            r#"<consolidation><rangeSets><rangeSet sheet="Data" ref="A1:B4"/></rangeSets><extLst/></consolidation>"#,
        ),
        ("empty", "", ""),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            format!(
                "<pivotCacheDefinition><cacheSource{attributes}>{source}</cacheSource></pivotCacheDefinition>"
            )
            .as_bytes(),
        );
        let parsed = parse_workbook_with_package(&parts).unwrap();
        assert!(
            parsed
                .package
                .reference_moved_by_rows("Report", 999)
                .is_some(),
            "{label} was resolved"
        );
    }
}

/// A veto that reasons per part must find every part, because one it never
/// discovers gets no cover at all — worse than the unresolved it would get for
/// a source it could not read. A cache written outside the conventional
/// directory is still typed as one, so its `Override` finds it.
#[test]
fn finds_a_pivot_part_outside_the_conventional_directory() {
    let mut parts = pivoted_package();
    let cache = parts
        .iter()
        .position(|(path, _)| path == "xl/pivotcache/pivotCacheDefinition1.xml")
        .expect("the fixture holds a cache");
    parts[cache].0 = "xl/pivotCacheDefinition1.xml".to_owned();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#);
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;

    assert_eq!(
        package.reference_naming_sheet("Data"),
        Some("xl/pivotCacheDefinition1.xml")
    );
    assert!(package.reference_moved_by_rows("Data", 3).is_some());
    assert_eq!(package.reference_moved_by_rows("Data", 4), None);
    assert_eq!(package.reference_naming_sheet("Report"), None);
}

/// Discovery unions the conventional scan with what the typing names, so an
/// `Override` disagreeing about a conventionally pathed part cannot take it
/// away — only add parts beside it.
#[test]
fn keeps_a_conventional_pivot_part_an_override_disagrees_with() {
    let mut parts = pivoted_package();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>"#);
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert_eq!(
        package.unpatchable_reference_part(),
        Some("xl/pivotcache/pivotCacheDefinition1.xml"),
        "typing must never take away a part the conventional scan names"
    );
}

/// Markup compatibility lets a part carry nodes a conforming consumer drops. A
/// foreign namespace makes a node a different one that merely spells its name
/// the same way, so the real `sheet` and `ref` are still what the cache is read
/// from however a decoy is ordered around them.
#[test]
fn reads_past_a_pivot_source_decoy_to_the_real_one() {
    for (label, worksheet_source) in [
        (
            "decoy first",
            r#"<worksheetSource xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:future" mc:Ignorable="u" u:sheet="Report" u:ref="A1" sheet="Data" ref="A1:B4"/>"#,
        ),
        (
            "decoy last",
            r#"<worksheetSource xmlns:u="urn:future" sheet="Data" ref="A1:B4" u:sheet="Report" u:ref="A1"/>"#,
        ),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            format!(
                "<pivotCacheDefinition><cacheSource>{worksheet_source}</cacheSource></pivotCacheDefinition>"
            )
            .as_bytes(),
        );
        let package = parse_workbook_with_package(&parts).unwrap().package;
        assert!(
            package.reference_naming_sheet("Data").is_some(),
            "{label}: the cache stopped naming Data"
        );
        assert_eq!(
            package.reference_naming_sheet("Report"),
            None,
            "{label}: the decoy captured Report"
        );
        assert_eq!(
            package.reference_moved_by_rows("Data", 4),
            None,
            "{label}: the decoy's A1 was read instead of A1:B4"
        );
        assert!(
            package.reference_moved_by_rows("Data", 3).is_some(),
            "{label}"
        );
    }
}

/// The same, one level deeper: a name only a foreign node answers to is a name
/// nothing answers to. Where the source cannot be read without it, that is
/// unresolved — never the foreign node standing in for the real one.
#[test]
fn refuses_a_pivot_source_only_a_foreign_node_answers_for() {
    for (label, definition) in [
        (
            "foreign cacheSource",
            r#"<pivotCacheDefinition xmlns:u="urn:future"><u:cacheSource><worksheetSource sheet="Report" ref="A1"/></u:cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "foreign worksheetSource",
            r#"<pivotCacheDefinition xmlns:u="urn:future"><cacheSource><u:worksheetSource sheet="Report" ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "foreign sheet and ref",
            r#"<pivotCacheDefinition xmlns:u="urn:future"><cacheSource><worksheetSource u:sheet="Report" u:ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "foreign ref beside a real sheet",
            r#"<pivotCacheDefinition xmlns:u="urn:future"><cacheSource><worksheetSource sheet="Data" u:ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "undeclared cacheSource prefix",
            r#"<pivotCacheDefinition><u:cacheSource><worksheetSource sheet="Report" ref="A1"/></u:cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "undeclared worksheetSource prefix",
            r#"<pivotCacheDefinition><cacheSource><u:worksheetSource sheet="Report" ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "undeclared attribute prefix",
            r#"<pivotCacheDefinition><cacheSource><worksheetSource u:sheet="Report" u:ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "foreign root",
            r#"<u:pivotCacheDefinition xmlns:u="urn:future"><cacheSource><worksheetSource sheet="Report" ref="A1"/></cacheSource></u:pivotCacheDefinition>"#,
        ),
        (
            "undeclared root prefix",
            r#"<u:pivotCacheDefinition><cacheSource><worksheetSource sheet="Report" ref="A1"/></cacheSource></u:pivotCacheDefinition>"#,
        ),
        (
            "foreign default namespace",
            r#"<pivotCacheDefinition xmlns="urn:future"><cacheSource><worksheetSource sheet="Report" ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "subtree that left the default namespace",
            r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource xmlns=""><worksheetSource sheet="Report" ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "source that left the default namespace",
            r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource><worksheetSource xmlns="" sheet="Report" ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "prefix bound to ours through an invalid qname",
            r#"<x:pivotCacheDefinition xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:cacheSource><x:junk:worksheetSource sheet="Report" ref="A1"/></x:cacheSource></x:pivotCacheDefinition>"#,
        ),
        (
            "invalid qname on the attributes",
            r#"<x:pivotCacheDefinition xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:cacheSource><x:worksheetSource x:junk:sheet="Report" x:junk:ref="A1"/></x:cacheSource></x:pivotCacheDefinition>"#,
        ),
        (
            "empty prefix on the source",
            r#"<pivotCacheDefinition><cacheSource><:worksheetSource sheet="Report" ref="A1"/></cacheSource></pivotCacheDefinition>"#,
        ),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            definition.as_bytes(),
        );
        let package = parse_workbook_with_package(&parts).unwrap().package;
        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} was resolved"
        );
        assert!(
            package.reference_naming_sheet("Data").is_some(),
            "{label}: Data was left unprotected"
        );
    }
}

/// An `mc:AlternateContent` branch can supply the very node being read, and
/// choosing between branches is markup-compatibility processing this crate does
/// not do. A pivot part carrying one names everything rather than reading past
/// it into whichever branch happens to sit first.
#[test]
fn refuses_a_pivot_part_carrying_alternate_content() {
    for (label, definition) in [
        (
            "the source only a branch supplies",
            r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:future" mc:Ignorable="u"><u:cacheSource><u:worksheetSource u:sheet="Report" u:ref="A1"/></u:cacheSource><mc:AlternateContent><mc:Choice Requires="u"><u:extension/></mc:Choice><mc:Fallback><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></mc:Fallback></mc:AlternateContent></pivotCacheDefinition>"#,
        ),
        (
            "a branch beside a source that does resolve",
            r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:future" mc:Ignorable="u"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource><mc:AlternateContent><mc:Choice Requires="u"><cacheSource><worksheetSource sheet="Report" ref="A1"/></cacheSource></mc:Choice></mc:AlternateContent></pivotCacheDefinition>"#,
        ),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            definition.as_bytes(),
        );
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} was resolved"
        );
        assert!(
            package.reference_naming_sheet("Data").is_some(),
            "{label}: Data was left unprotected"
        );
    }
}

/// A foreign decoy over an optional name reads as absent, which is what it is:
/// the default still applies rather than the whole part going unresolved.
#[test]
fn defaults_optional_pivot_names_only_a_foreign_node_carries() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/pivotcache/pivotCacheDefinition1.xml",
        br#"<pivotCacheDefinition xmlns:u="urn:future"><cacheSource u:type="external"><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
    );
    parts.push((
        "xl/pivottables/pivotTable1.xml".to_owned(),
        br#"<pivotTableDefinition xmlns:u="urn:future" cacheId="1"><location ref="C3:E8" u:colPageCount="9"/></pivotTableDefinition>"#.to_vec(),
    ));
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivottables/pivotTable1.xml"/></Relationships>"#.to_vec(),
    ));
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(package.reference_moved_by_rows("Data", 3).is_some());
    assert_eq!(
        package.reference_moved_by_rows("Data", 4),
        None,
        "a foreign type must read as the worksheet default, not leave the cache unresolved"
    );
    assert!(package.reference_moved_by_cols("Report", 4).is_some());
    assert_eq!(
        package.reference_moved_by_cols("Report", 5),
        None,
        "a foreign page count must read as none, not widen the grid"
    );
}

/// Real parts declare the spreadsheetml namespace and hand-built ones declare
/// none. Both are ours, and narrowing to expanded names must not quietly stop
/// resolving either.
#[test]
fn resolves_a_pivot_source_however_the_part_declares_its_namespace() {
    for (label, definition) in [
        (
            "no namespace",
            r#"<pivotCacheDefinition><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "default namespace",
            r#"<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "prefixed namespace",
            r#"<x:pivotCacheDefinition xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:cacheSource><x:worksheetSource sheet="Data" ref="A1:B4"/></x:cacheSource></x:pivotCacheDefinition>"#,
        ),
        (
            "strict default namespace",
            r#"<pivotCacheDefinition xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
        ),
        (
            "strict prefixed namespace",
            r#"<x:pivotCacheDefinition xmlns:x="http://purl.oclc.org/ooxml/spreadsheetml/main"><x:cacheSource><x:worksheetSource x:sheet="Data" x:ref="A1:B4"/></x:cacheSource></x:pivotCacheDefinition>"#,
        ),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            definition.as_bytes(),
        );
        let package = parse_workbook_with_package(&parts).unwrap().package;
        assert!(
            package.reference_moved_by_rows("Data", 3).is_some(),
            "{label}"
        );
        assert_eq!(
            package.reference_moved_by_rows("Data", 4),
            None,
            "{label} stopped resolving"
        );
        assert_eq!(package.reference_naming_sheet("Report"), None, "{label}");
    }
}

/// A pivot table's own grid is reached by the same lookups, so a decoy over
/// `location` or its `ref` must not be read in place of the real one, and a
/// `location` only a foreign node answers for leaves the table unresolved.
#[test]
fn reads_past_a_pivot_location_decoy_to_the_real_one() {
    let package = |definition: &str| {
        let mut parts = pivoted_package();
        parts.push((
            "xl/pivottables/pivotTable1.xml".to_owned(),
            definition.as_bytes().to_vec(),
        ));
        parts.push((
            "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivottables/pivotTable1.xml"/></Relationships>"#.to_vec(),
        ));
        parse_workbook_with_package(&parts).unwrap().package
    };

    for (label, definition) in [
        (
            "shadowed ref",
            r#"<pivotTableDefinition xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:future" mc:Ignorable="u" cacheId="1"><location u:ref="A1" ref="C3:E8"/></pivotTableDefinition>"#,
        ),
        (
            "shadowed location",
            r#"<pivotTableDefinition xmlns:u="urn:future" cacheId="1"><u:location ref="A1"/><location ref="C3:E8"/></pivotTableDefinition>"#,
        ),
        (
            "shadowed page count",
            r#"<pivotTableDefinition xmlns:u="urn:future" cacheId="1"><location ref="C3:E8" u:colPageCount="0" colPageCount="4"/></pivotTableDefinition>"#,
        ),
    ] {
        let package = package(definition);
        assert_eq!(
            package.reference_moved_by_rows("Data", 999),
            None,
            "{label}: the pivot table stopped resolving"
        );
        assert!(
            package.reference_moved_by_rows("Report", 7).is_some(),
            "{label}"
        );
    }

    let only_foreign = package(
        r#"<pivotTableDefinition xmlns:u="urn:future" cacheId="1"><u:location ref="C3:E8"/></pivotTableDefinition>"#,
    );
    assert!(
        only_foreign.reference_moved_by_rows("Data", 999).is_some(),
        "a location only a foreign node answers for must leave the table unresolved"
    );
}

/// A consolidated cache names one range per set, and all of them resolve or
/// none do.
#[test]
fn resolves_every_range_a_consolidated_cache_names() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/pivotcache/pivotCacheDefinition1.xml",
        br#"<pivotCacheDefinition><cacheSource type="consolidation"><consolidation><rangeSets><rangeSet sheet="Data" ref="A1:B4"/><rangeSet sheet="Report" ref="A1:C2"/></rangeSets></consolidation></cacheSource></pivotCacheDefinition>"#,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;

    assert!(package.reference_moved_by_rows("Data", 3).is_some());
    assert_eq!(package.reference_moved_by_rows("Data", 4), None);
    assert!(package.reference_moved_by_cols("Report", 2).is_some());
    assert_eq!(package.reference_moved_by_cols("Report", 3), None);
}

/// A sheet the workbook does not hold exactly one of is not one a reference can
/// be bound to: a later rename could put a different sheet under that name, so
/// the part names everything instead.
#[test]
fn refuses_everything_for_a_source_sheet_the_workbook_does_not_hold() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/pivotcache/pivotCacheDefinition1.xml",
        br#"<pivotCacheDefinition><cacheSource><worksheetSource sheet="Gone" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
    );
    let parsed = parse_workbook_with_package(&parts).unwrap();

    assert!(parsed.package.reference_naming_sheet("Report").is_some());
    assert!(parsed.package.reference_naming_sheet("Data").is_some());
    assert!(
        parsed
            .package
            .reference_moved_by_rows("Report", 999)
            .is_some()
    );
}

/// A relationships part that will not parse costs the ownership it carried, not
/// the open: the workbook still opens and whatever could not be followed names
/// everything.
#[test]
fn opens_a_workbook_whose_pivot_relationships_do_not_parse() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/pivotcache/pivotCacheDefinition1.xml",
        br#"<pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdRecords"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
    );
    parts.push((
        "xl/pivotcache/pivotCacheRecords1.xml".to_owned(),
        b"<pivotCacheRecords/>".to_vec(),
    ));
    parts.push((
        "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
        b"<Relationships><Relationship Id=".to_vec(),
    ));
    parts.push((
        "xl/pivottables/pivotTable1.xml".to_owned(),
        br#"<pivotTableDefinition cacheId="1"><location ref="C3:E8"/></pivotTableDefinition>"#
            .to_vec(),
    ));
    let parsed = parse_workbook_with_package(&parts).expect("the workbook still opens");
    let package = &parsed.package;

    assert!(
        package.reference_moved_by_rows("Report", 999).is_some(),
        "a package whose relationships do not parse names everything"
    );
    assert!(package.reference_naming_sheet("Data").is_some());
}

/// A pivot table is laid out on the sheet whose relationships anchor it, and
/// an edit above or left of that block moves it.
#[test]
fn resolves_the_grid_a_pivot_table_is_laid_out_on() {
    let mut parts = pivoted_package();
    parts.push((
        "xl/pivottables/pivotTable1.xml".to_owned(),
        br#"<pivotTableDefinition cacheId="1"><location ref="C3:E8"/></pivotTableDefinition>"#
            .to_vec(),
    ));
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivottables/pivotTable1.xml"/></Relationships>"#.to_vec(),
    ));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;

    assert_eq!(
        package.reference_naming_sheet("Report"),
        Some("xl/pivottables/pivotTable1.xml")
    );
    assert!(package.reference_moved_by_rows("Report", 7).is_some());
    assert_eq!(package.reference_moved_by_rows("Report", 8), None);
    assert!(package.reference_moved_by_cols("Report", 4).is_some());
    assert_eq!(package.reference_moved_by_cols("Report", 5), None);
}

/// `ref` covers the body; the filter area sits beside it and is occupied just
/// as much, so the page counts widen what an edit has to stay clear of.
#[test]
fn counts_the_filter_area_a_pivot_table_reserves() {
    let package = |location: &str| {
        let mut parts = pivoted_package();
        parts.push((
            "xl/pivottables/pivotTable1.xml".to_owned(),
            format!(r#"<pivotTableDefinition cacheId="1">{location}</pivotTableDefinition>"#)
                .into_bytes(),
        ));
        parts.push((
            "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivottables/pivotTable1.xml"/></Relationships>"#.to_vec(),
        ));
        parse_workbook_with_package(&parts).unwrap().package
    };

    let paged = package(r#"<location ref="A10:B20" rowPageCount="1" colPageCount="4"/>"#);
    assert!(paged.reference_moved_by_cols("Report", 2).is_some());
    assert!(paged.reference_moved_by_cols("Report", 5).is_some());
    assert_eq!(paged.reference_moved_by_cols("Report", 6), None);
    assert!(paged.reference_moved_by_rows("Report", 20).is_some());
    assert_eq!(paged.reference_moved_by_rows("Report", 21), None);

    let unreadable = package(r#"<location ref="A10:B20" colPageCount="lots"/>"#);
    assert!(unreadable.reference_moved_by_cols("Report", 999).is_some());
}

/// One pivot table part two sheets anchor is laid out on both of them, and
/// neither may quietly lose its claim to the other.
#[test]
fn keeps_every_sheet_a_shared_pivot_table_is_anchored_by() {
    let mut parts = pivoted_package();
    parts.push((
        "xl/pivottables/pivotTable1.xml".to_owned(),
        br#"<pivotTableDefinition cacheId="1"><location ref="C3:E8"/></pivotTableDefinition>"#
            .to_vec(),
    ));
    let anchor = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPivot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivottables/pivotTable1.xml"/></Relationships>"#;
    parts.push((
        "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
        anchor.to_vec(),
    ));
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
        anchor.to_vec(),
    ));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;

    assert!(package.reference_moved_by_rows("Report", 7).is_some());
    assert_eq!(
        package.reference_moved_by_rows("Data", 7),
        Some("xl/pivottables/pivotTable1.xml")
    );
    assert_eq!(package.reference_moved_by_rows("Data", 8), None);
}

/// Cached records hold the source range's values, so they move with the range
/// the definition that owns them names.
#[test]
fn carries_a_cache_source_range_to_its_records() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/pivotcache/pivotCacheDefinition1.xml",
        br#"<pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdRecords"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
    );
    parts.push((
        "xl/pivotcache/pivotCacheRecords1.xml".to_owned(),
        b"<pivotCacheRecords/>".to_vec(),
    ));
    parts.push((
        "xl/pivotcache/pivotCacheRecords9.xml".to_owned(),
        b"<pivotCacheRecords/>".to_vec(),
    ));
    parts.push((
        "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/><Relationship Id="rIdStale" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords9.xml"/></Relationships>"#.to_vec(),
    ));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;

    assert_eq!(package.unpatchable_references().len(), 3);
    assert_eq!(
        package.reference_moved_by_rows("Data", 3),
        Some("xl/pivotcache/pivotCacheDefinition1.xml")
    );
    assert_eq!(
        package.reference_moved_by_rows("Data", 4),
        Some("xl/pivotcache/pivotCacheRecords9.xml"),
        "only the records the definition's own r:id names inherit its range"
    );
    assert_eq!(
        package.reference_naming_sheet("Report"),
        Some("xl/pivotcache/pivotCacheRecords9.xml")
    );
}

/// Classifying a part by its first tag says nothing about whether the rest of
/// it parses. A records part that never closes, or that carries a second root
/// beside the first, is not one this crate has read — it inherits nothing.
#[test]
fn refuses_records_whose_part_does_not_parse_whole() {
    for (label, records) in [
        ("unclosed root", "<pivotCacheRecords>"),
        ("a second root", "<pivotCacheRecords/><secondRoot/>"),
        (
            "an unclosed child",
            "<pivotCacheRecords><r></pivotCacheRecords>",
        ),
        ("trailing junk", "<pivotCacheRecords/></stray>"),
        ("trailing text", "<pivotCacheRecords/>garbage"),
        (
            "an attribute that does not parse",
            "<pivotCacheRecords broken/>",
        ),
        (
            "a broken attribute deeper in",
            "<pivotCacheRecords><r broken/></pivotCacheRecords>",
        ),
        ("trailing cdata", "<pivotCacheRecords/><![CDATA[garbage]]>"),
        ("leading text", "garbage<pivotCacheRecords/>"),
        (
            "a root that declared its way out",
            r#"<pivotCacheRecords xmlns=""/>"#,
        ),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            br#"<pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdRecords"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
        );
        parts.push((
            "xl/pivotcache/pivotCacheRecords1.xml".to_owned(),
            records.as_bytes().to_vec(),
        ));
        parts.push((
            "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#.to_vec(),
        ));
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} inherited a narrow area"
        );
        assert!(
            package.reference_naming_sheet("Data").is_some(),
            "{label}: Data was left unprotected"
        );
    }
}

/// A definition claims its records through `r:id`, and a qname namespace
/// resolution cannot be applied to is not that attribute however its prefix is
/// bound. Records claimed only that way are not claimed at all.
#[test]
fn refuses_records_a_definition_claims_through_an_invalid_qname() {
    for (label, id) in [
        ("second colon", r#"r:junk:id="rIdRecords""#),
        ("empty prefix", r#":id="rIdRecords""#),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            format!(
                r#"<pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" {id}><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#
            )
            .as_bytes(),
        );
        parts.push((
            "xl/pivotcache/pivotCacheRecords1.xml".to_owned(),
            b"<pivotCacheRecords/>".to_vec(),
        ));
        parts.push((
            "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#.to_vec(),
        ));
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} claimed the records"
        );
        assert!(
            package.reference_naming_sheet("Data").is_some(),
            "{label}: Data was left unprotected"
        );
    }
}

/// Relationships are read by local name by shared code this path does not own,
/// so the pivot path checks the part before it trusts the lookup: a foreign
/// `Id`, or two relationships answering to the same one, buys no claim.
#[test]
fn refuses_records_claimed_through_relationships_it_cannot_trust() {
    for (label, relationships) in [
        (
            "foreign id",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:u="urn:future"><Relationship u:Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#,
        ),
        (
            "duplicate ids",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="elsewhere.xml"/></Relationships>"#,
        ),
        (
            "a foreign target the shared reader takes first",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:u="urn:future"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" u:Target="pivotCacheRecords1.xml" Target="elsewhere.xml"/></Relationships>"#,
        ),
        (
            "a foreign id the shared reader takes first",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:u="urn:future"><Relationship u:Id="rIdRecords" Id="rIdOther" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#,
        ),
        (
            "a foreign type the shared reader takes first",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:u="urn:future"><Relationship Id="rIdRecords" u:Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Type="urn:not-records" Target="pivotCacheRecords1.xml"/></Relationships>"#,
        ),
        (
            "foreign relationship element",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:u="urn:future"><u:Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#,
        ),
    ] {
        let mut parts = pivoted_package();
        set_part(
            &mut parts,
            "xl/pivotcache/pivotCacheDefinition1.xml",
            br#"<pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdRecords"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
        );
        parts.push((
            "xl/pivotcache/pivotCacheRecords1.xml".to_owned(),
            b"<pivotCacheRecords/>".to_vec(),
        ));
        parts.push((
            "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
            relationships.as_bytes().to_vec(),
        ));
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} claimed the records"
        );
        assert!(
            package.reference_naming_sheet("Data").is_some(),
            "{label}: Data was left unprotected"
        );
    }
}

/// OPC types parts by local name, so a foreign `Override` could answer for a
/// real one and rule a pivot part out entirely. A content-type part this path
/// cannot trust leaves the pivot part vetoing everything, never untyped.
#[test]
fn refuses_a_pivot_part_a_foreign_override_would_rule_out() {
    const THEME: &str = "application/vnd.openxmlformats-officedocument.theme+xml";
    for (label, types) in [
        (
            "a foreign override",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default Extension="xml" ContentType="application/xml"/><u:Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType="{THEME}"/></Types>"#
            ),
        ),
        (
            "a foreign part name the shared reader takes first",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default Extension="xml" ContentType="application/xml"/><Override u:PartName="/xl/pivotcache/pivotCacheDefinition1.xml" PartName="/xl/elsewhere.xml" ContentType="{THEME}"/></Types>"#
            ),
        ),
        (
            "a foreign content type the shared reader takes first",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" u:ContentType="{THEME}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#
            ),
        ),
        (
            "an override at the root, where the shared reader still reads it",
            format!(
                r#"<u:Override xmlns:u="urn:future" PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType="{THEME}"/>"#
            ),
        ),
        (
            "an override nested where only the shared reader looks",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><wrapper><Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType="{THEME}"/></wrapper></Types>"#
            ),
        ),
        (
            "two overrides that disagree",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType="{THEME}"/><Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#
            ),
        ),
    ] {
        let mut parts = pivoted_package();
        set_or_push_part(&mut parts, "[Content_Types].xml", types.as_bytes());
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert!(package.unpatchable_reference_part().is_some(), "{label}");
        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label}: a cache typed by a part this path cannot trust must name everything"
        );
    }
}

/// Narrowing the veto rests on reading the package's own metadata. When any of
/// it is not exactly what OPC specifies, the whole workbook falls back to the
/// blanket veto that shipped before narrowing existed, rather than this crate
/// reconstructing trust over readers more permissive than the format.
#[test]
fn falls_back_to_the_blanket_veto_when_the_package_metadata_does_not_conform() {
    const TYPES: &str = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#;
    const RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#;

    for (label, types, rels) in [
        (
            "a foreign name in the content types",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default u:Extension="xml" Extension="xml" ContentType="application/xml"/></Types>"#,
            RELS,
        ),
        (
            "an element the content types should not hold",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><wrapper><Override PartName="/x.xml" ContentType="application/xml"/></wrapper></Types>"#,
            RELS,
        ),
        (
            "a content-type root that is not Types",
            r#"<wrapper xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></wrapper>"#,
            RELS,
        ),
        (
            "two defaults for one extension",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="xml" ContentType="application/other"/></Types>"#,
            RELS,
        ),
        (
            "a default carrying no content type",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml"/></Types>"#,
            RELS,
        ),
        (
            "a relationships root that is not Relationships",
            TYPES,
            r#"<wrapper xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></wrapper>"#,
        ),
        (
            "a relationship carrying no type",
            TYPES,
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#,
        ),
        (
            "a foreign name on a relationship",
            TYPES,
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:u="urn:future"><Relationship Id="rIdRecords" u:Target="a.xml" Target="pivotCacheRecords1.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords"/></Relationships>"#,
        ),
        (
            "two relationships answering to one id",
            TYPES,
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="elsewhere.xml"/></Relationships>"#,
        ),
    ] {
        let mut parts = pivoted_package();
        set_or_push_part(&mut parts, "[Content_Types].xml", types.as_bytes());
        parts.push((
            "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
            rels.as_bytes().to_vec(),
        ));
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert!(
            package.unpatchable_reference_part().is_some(),
            "{label}: the workbook stopped being vetoed"
        );
        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} narrowed on metadata it could not read"
        );
        assert!(
            package.reference_naming_sheet("Data").is_some(),
            "{label}: Data was left unprotected"
        );
    }
}

/// A value the metadata carries but does not fill in is metadata this path
/// cannot read either. An empty content type makes OPC typing rule a
/// conventional pivot out, and a target mode outside the two OPC defines makes
/// the shared reader take an external relationship for an internal one.
#[test]
fn falls_back_to_the_blanket_veto_on_values_the_metadata_leaves_unusable() {
    for (label, types, rels) in [
        (
            "an override with no content type",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType=""/></Types>"#,
            None,
        ),
        (
            "an override with a relative part name",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="xl/pivotcache/pivotCacheDefinition1.xml" ContentType="application/xml"/></Types>"#,
            None,
        ),
        (
            "a default with an empty extension",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="" ContentType="application/xml"/></Types>"#,
            None,
        ),
        (
            "a relationship with an empty target",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            Some(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target=""/></Relationships>"#,
            ),
        ),
        (
            "a target mode OPC does not define",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#,
            Some(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml" TargetMode="bogus"/></Relationships>"#,
            ),
        ),
    ] {
        let mut parts = pivoted_package();
        set_or_push_part(&mut parts, "[Content_Types].xml", types.as_bytes());
        if let Some(rels) = rels {
            parts.push((
                "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
                rels.as_bytes().to_vec(),
            ));
        }
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert!(
            package.unpatchable_reference_part().is_some(),
            "{label}: the workbook stopped being vetoed"
        );
        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} narrowed on a value it could not use"
        );
    }
}

/// Discovery is monotonic over the blanket veto: metadata may add parts to look
/// at, never take one away. An out-of-directory pivot found only through its
/// override, beside metadata that does not conform, still has to be looked at:
/// the fallback names the whole package precisely so nothing can drop out.
#[test]
fn names_every_part_when_the_metadata_does_not_conform() {
    let mut parts = pivoted_package();
    let cache = parts
        .iter()
        .position(|(path, _)| path == "xl/pivotcache/pivotCacheDefinition1.xml")
        .expect("the fixture holds a cache");
    parts[cache].0 = "xl/pivotCacheDefinition1.xml".to_owned();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/><u:Override PartName="/xl/unrelated.xml" ContentType="application/xml"/></Types>"#);
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(
        package
            .unpatchable_references()
            .iter()
            .any(|reference| reference.part() == "xl/pivotCacheDefinition1.xml"),
        "the pivot dropped out of a set that is supposed to be every part"
    );
    assert!(package.reference_moved_by_rows("Report", 999).is_some());
}

/// The same invariant on the chart side: typing this path cannot read must not
/// suppress a chart the conventional layout names.
#[test]
fn keeps_a_conventional_chart_an_override_disagrees_with() {
    let mut parts = unrebuildable_chart_package(charted_package(), "Data!$A$2:$B$4");
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>"#);
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert_eq!(
        package.unpatchable_reference_part(),
        Some("xl/charts/chart1.xml"),
        "typing must never take away a chart the conventional layout names"
    );
}

/// OPC has no package without a content-type stream, so a package missing one
/// is not one this path may read typing from.
#[test]
fn falls_back_to_the_blanket_veto_without_a_content_type_part() {
    let mut parts = pivoted_package();
    parts.retain(|(path, _)| path != "[Content_Types].xml");
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(package.unpatchable_reference_part().is_some());
    assert!(package.reference_moved_by_rows("Report", 999).is_some());
}

/// Sheet parts come from the workbook's own relationships, so a pivot table's
/// host is only as certain as they are. Two relationships answering to one id
/// can swap which part a sheet resolves to, which would fence off the wrong
/// sheet entirely.
#[test]
fn falls_back_to_the_blanket_veto_when_the_workbook_relationships_are_ambiguous() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/_rels/workbook.xml.rels",
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
    );
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(package.unpatchable_reference_part().is_some());
    assert!(package.reference_moved_by_rows("Report", 999).is_some());
}

/// A drawing's relationships decide which sheet claims which chart. Swapping
/// two of them is a permutation, so both charts stay claimed exactly once and
/// nothing looks unknown — while each unqualified reference resolves against
/// the other sheet, and an edit passes on the sheet whose range was swapped
/// away.
#[test]
fn falls_back_to_the_blanket_veto_when_a_drawing_relationship_is_ambiguous() {
    let swapped = |ambiguous: bool| {
        let mut parts = two_charted_sheets();
        for (drawing, own, other) in [(1, 1, 2), (2, 2, 1)] {
            let decoy = if ambiguous {
                format!(r#" xmlns:u="urn:future" u:Target="../charts/chart{other}.xml""#)
            } else {
                String::new()
            };
            set_part(
                &mut parts,
                &format!("xl/drawings/_rels/drawing{drawing}.xml.rels"),
                format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart"{decoy} Target="../charts/chart{own}.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"/></Relationships>"#
                )
                .as_bytes(),
            );
        }
        parse_workbook_with_package(&parts).unwrap().package
    };

    let honest = swapped(false);
    assert_eq!(
        honest.reference_moved_by_rows("Data", 9),
        None,
        "the sheet with the small range should be free below it"
    );
    assert_eq!(
        honest.reference_moved_by_rows("Data", 999),
        None,
        "a resolved claim leaves everything past the range free"
    );

    let ambiguous = swapped(true);
    assert!(
        ambiguous.reference_moved_by_rows("Data", 999).is_some(),
        "a swapped claim was read as a range instead of falling back"
    );
    assert!(
        ambiguous.reference_moved_by_rows("Report", 999).is_some(),
        "a swapped claim was read as a range instead of falling back"
    );
}

/// Two sheets, each anchoring its own chart through its own drawing, with
/// ranges of different heights so a swapped claim is observable.
fn two_charted_sheets() -> Vec<(String, Vec<u8>)> {
    let mut parts = charted_package();
    let chart = |reference: &str| {
        String::from_utf8(CHART.to_vec())
            .unwrap()
            .replace("Data!$B$2:$B$4", reference)
            .replace("<c:f>Data!$B$1</c:f>", "<c:f>$B$1</c:f>")
            .replace("<c:f>Data!$A$2:$A$4</c:f>", "<c:f>$A$2:$A$4</c:f>")
            .into_bytes()
    };
    set_part(&mut parts, "xl/charts/chart1.xml", &chart("$A$2:$B$4"));
    parts.push(("xl/charts/chart2.xml".to_owned(), chart("$A$2:$B$40")));
    set_part(
        &mut parts,
        "xl/worksheets/sheet2.xml",
        br#"<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rIdDrawing"/></worksheet>"#,
    );
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing2.xml"/></Relationships>"#.to_vec(),
    ));
    parts.push(("xl/drawings/drawing2.xml".to_owned(), DRAWING.to_vec()));
    parts.push((
        "xl/drawings/_rels/drawing2.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"/></Relationships>"#.to_vec(),
    ));
    parts
}

/// The shared reader follows a relationship whose type merely ENDS IN the
/// standard segment, so a type this path never enumerated can still steer chart
/// ownership. A package carrying one is not one to read relationships from.
#[test]
fn falls_back_to_the_blanket_veto_on_a_relationship_type_only_the_reader_follows() {
    let mut parts = unrebuildable_chart_package(charted_package(), "Data!$A$2:$B$4");
    set_part(
        &mut parts,
        "xl/worksheets/_rels/sheet1.xml.rels",
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="https://example.invalid/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
    );
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(
        package.reference_moved_by_rows("Report", 999).is_some(),
        "a drawing reached by a non-standard type steered ownership unchecked"
    );
}

/// The claim is followed by taking the first `c:chart` under an anchor, so a
/// second one lets two anchors swap which chart each is taken to hold.
#[test]
fn falls_back_to_the_blanket_veto_when_a_drawing_anchor_claims_twice() {
    let mut parts = unrebuildable_chart_package(charted_package(), "Data!$A$2:$B$4");
    let drawing = String::from_utf8(DRAWING.to_vec()).unwrap().replace(
        r#"<c:chart r:id="rIdChart"/>"#,
        r#"<c:chart r:id="rIdChart"/><c:chart r:id="rIdOther"/>"#,
    );
    set_part(&mut parts, "xl/drawings/drawing1.xml", drawing.as_bytes());
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(
        package.reference_moved_by_rows("Report", 999).is_some(),
        "an anchor claiming twice narrowed anyway"
    );
}

/// A sheet resolves to its part through the first attribute whose local name is
/// `id`, so a foreign one before the real `r:id` swaps which part a sheet is —
/// leaving every sheet claimed while a pivot table is attributed to the wrong
/// one.
#[test]
fn falls_back_to_the_blanket_veto_when_a_sheet_names_its_part_ambiguously() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/workbook.xml",
        br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:u="urn:future"><sheets><sheet name="Data" sheetId="1" u:id="rId2" r:id="rId1"/><sheet name="Report" sheetId="2" u:id="rId1" r:id="rId2"/></sheets></workbook>"#,
    );
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(package.unpatchable_reference_part().is_some());
    assert!(package.reference_moved_by_rows("Report", 999).is_some());
}

/// Metadata this path cannot read costs a workbook nothing when the package
/// holds nothing a save could strand. Such a workbook is edited and saved
/// exactly as it was before narrowing existed — the fallback is a veto over
/// references, not a penalty for imperfect typing.
#[test]
fn leaves_a_package_bearing_no_references_alone() {
    let mut parts = two_sheet_package(r#"<sheetData/>"#, r#"<sheetData/>"#);
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default u:Extension="xml" Extension="xml" ContentType="application/xml"/></Types>"#);
    let parsed = parse_workbook_with_package(&parts).unwrap();

    assert_eq!(parsed.package.unpatchable_reference_part(), None);

    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].name = "Renamed".to_owned();
    let saved = serialize_workbook_with_package(&workbook, &parsed.package)
        .expect("a workbook with nothing to strand still saves a rename");
    assert!(
        String::from_utf8(part_bytes(&saved, "xl/workbook.xml"))
            .unwrap()
            .contains(r#"name="Renamed""#)
    );
}

/// The trigger is read loosely on purpose: a decoy attribute cannot hide a
/// reference-bearing part, because the genuine content type still answers to
/// "any attribute anywhere".
#[test]
fn triggers_the_fallback_on_a_content_type_a_decoy_would_hide() {
    let mut parts = two_sheet_package(r#"<sheetData/>"#, r#"<sheetData/>"#);
    parts.push((
        "custom/cache.pvt".to_owned(),
        br#"<pivotCacheDefinition><cacheSource><worksheetSource sheet="Sheet1" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#.to_vec(),
    ));
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/custom/cache.pvt" u:ContentType="application/xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#);
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(
        package.unpatchable_reference_part().is_some(),
        "a decoy content type hid the part that should have triggered the veto"
    );
    assert!(package.reference_moved_by_rows("Sheet2", 999).is_some());
}

/// The fallback is workbook-wide: an unmodelled chart stops narrowing too,
/// exactly as it did before narrowing existed.
#[test]
fn falls_back_to_the_blanket_veto_for_charts_too() {
    let mut parts = unrebuildable_chart_package(charted_package(), "Data!$A$2:$B$4");
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default u:Extension="xml" Extension="xml" ContentType="application/xml"/></Types>"#);
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(package.unpatchable_reference_part().is_some());
    assert!(
        package.reference_moved_by_rows("Report", 999).is_some(),
        "the chart narrowed on metadata this crate could not read"
    );
}

/// A conforming package still narrows, which is the whole point of the change.
#[test]
fn still_narrows_when_the_package_metadata_conforms() {
    let mut parts = pivoted_package();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/pivotcache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#);
    parts.push((
        "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#.to_vec(),
    ));
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(package.reference_moved_by_rows("Data", 3).is_some());
    assert_eq!(package.reference_moved_by_rows("Data", 4), None);
    assert_eq!(package.reference_naming_sheet("Report"), None);
}

/// The typing slice is produced by a reader that keeps the first local-name
/// `ContentType`, so a foreign one before the real one both fails conformance
/// and misclassifies the part. Discovery must not consult that slice at all in
/// the fallback: an unconventionally pathed pivot has to stay in the set.
#[test]
fn names_an_unconventionally_pathed_part_the_typing_slice_misreads() {
    let mut parts = pivoted_package();
    let cache = parts
        .iter()
        .position(|(path, _)| path == "xl/pivotcache/pivotCacheDefinition1.xml")
        .expect("the fixture holds a cache");
    parts[cache].0 = "xl/pivotCacheDefinition1.xml".to_owned();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:u="urn:future"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/pivotCacheDefinition1.xml" u:ContentType="application/xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>"#);
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(
        package
            .unpatchable_references()
            .iter()
            .any(|reference| reference.part() == "xl/pivotCacheDefinition1.xml"),
        "a part the typing slice misreads dropped out of discovery"
    );
    assert!(package.reference_moved_by_rows("Report", 999).is_some());
}

/// The model is built by a reader that takes every local-name `sheet` wherever
/// it sits, while the sheet-to-part mapping records only the canonical
/// children. One more elsewhere shifts the two out of step.
#[test]
fn falls_back_to_the_blanket_veto_on_a_sheet_element_outside_the_canonical_list() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/workbook.xml",
        br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><extra><sheet name="Decoy" sheetId="9" r:id="rId1"/></extra><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
    );
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(package.reference_moved_by_rows("Report", 999).is_some());
    assert!(package.reference_naming_sheet("Data").is_some());
}

/// The claim is followed by taking the first relationships-namespace `id` on a
/// `c:chart`, so two of them under different prefixes both survive a count of
/// chart elements alone.
#[test]
fn falls_back_to_the_blanket_veto_when_a_chart_claim_carries_two_ids() {
    let mut parts = two_charted_sheets();
    for drawing in [1, 2] {
        let other = 3 - drawing;
        set_part(
            &mut parts,
            &format!("xl/drawings/_rels/drawing{drawing}.xml.rels"),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{drawing}.xml"/><Relationship Id="rIdOther" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{other}.xml"/></Relationships>"#
            )
            .as_bytes(),
        );
        set_part(
            &mut parts,
            &format!("xl/drawings/drawing{drawing}.xml"),
            String::from_utf8(DRAWING.to_vec())
                .unwrap()
                .replace(
                    r#"<c:chart r:id="rIdChart"/>"#,
                    r#"<c:chart xmlns:r2="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r2:id="rIdOther" r:id="rIdChart"/>"#,
                )
                .as_bytes(),
        );
    }
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(
        package.reference_moved_by_rows("Data", 999).is_some(),
        "a claim carrying two ids was read as a range instead of falling back"
    );
    assert!(
        package.reference_moved_by_rows("Report", 999).is_some(),
        "a claim carrying two ids was read as a range instead of falling back"
    );
}

/// A relationship claims records by its type, not by pointing at them. With
/// conforming metadata the exact type can be required, so a relationship of
/// another kind carrying the cache's own id claims nothing.
#[test]
fn refuses_records_claimed_by_a_relationship_of_another_type() {
    let mut parts = pivoted_package();
    set_part(
        &mut parts,
        "xl/pivotcache/pivotCacheDefinition1.xml",
        br#"<pivotCacheDefinition xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdRecords"><cacheSource><worksheetSource sheet="Data" ref="A1:B4"/></cacheSource></pivotCacheDefinition>"#,
    );
    parts.push((
        "xl/pivotcache/pivotCacheRecords1.xml".to_owned(),
        b"<pivotCacheRecords/>".to_vec(),
    ));
    parts.push((
        "xl/pivotcache/_rels/pivotCacheDefinition1.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdRecords" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="pivotCacheRecords1.xml"/></Relationships>"#.to_vec(),
    ));
    let package = parse_workbook_with_package(&parts).unwrap().package;

    assert!(
        package.reference_moved_by_rows("Report", 999).is_some(),
        "an image relationship handed the records a narrow range"
    );
    assert!(package.reference_naming_sheet("Data").is_some());
}

/// Records the definition does not point its own `r:id` at are not its records,
/// so they inherit nothing and name everything.
#[test]
fn refuses_everything_for_records_no_definition_claims() {
    let mut parts = pivoted_package();
    parts.push((
        "xl/pivotcache/pivotCacheRecords1.xml".to_owned(),
        b"<pivotCacheRecords/>".to_vec(),
    ));
    let parsed = parse_workbook_with_package(&parts).unwrap();

    assert_eq!(parsed.package.unpatchable_references().len(), 2);
    assert!(
        parsed
            .package
            .reference_moved_by_rows("Report", 999)
            .is_some()
    );
}

#[test]
fn refuses_to_strand_unclaimed_chart_references_at_the_serialization_boundary() {
    let parsed = parse_workbook_with_package(&unclaimed_chart_package()).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);
    let provenance = vec![SharedStringCells::new(); 2];

    let reordered = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(1), Some(0)],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(
        matches!(&reordered, ParseError::UnsupportedEdit(message) if message.contains("chart1.xml")),
        "{reordered:?}"
    );

    let removed = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), None],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(matches!(removed, ParseError::UnsupportedEdit(_)));

    let mut renamed = workbook.clone();
    renamed.sheets[0].name = "Renamed".to_owned();
    let renamed = crate::serialize_workbook_with_package_and_origins_after_edits(
        &renamed,
        &parsed.package,
        &[Some(0), Some(1)],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(matches!(renamed, ParseError::UnsupportedEdit(_)));
}

/// Charts are modelled now: the anchor, its `editAs` mode and every `c:f` come
/// through, and the shared parser reads the part with the workbook theme.
#[test]
fn reads_the_chart_anchor_and_every_reference() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let charts = &parsed.workbook.sheets[0].charts;
    assert_eq!(charts.len(), 1);
    assert!(parsed.workbook.sheets[1].charts.is_empty());
    let chart = &charts[0];
    assert_eq!(chart.part, "xl/charts/chart1.xml");
    assert_eq!(chart.drawing, "xl/drawings/drawing1.xml");
    assert_eq!(chart.anchor_index, 0);
    assert_eq!(
        chart.anchor,
        xlsx_model::ChartAnchor::TwoCell {
            from: xlsx_model::AnchorCell {
                col: 2,
                col_off: 12_700,
                row: 4,
                row_off: 0,
            },
            to: xlsx_model::AnchorCell {
                col: 8,
                col_off: 0,
                row: 19,
                row_off: 0,
            },
            edit_as: xlsx_model::AnchorEditAs::OneCell,
        }
    );
    assert_eq!(
        chart
            .refs
            .iter()
            .map(|reference| (reference.kind, reference.formula.as_str()))
            .collect::<Vec<_>>(),
        vec![
            (xlsx_model::ChartRefKind::SeriesName, "Data!$B$1"),
            (xlsx_model::ChartRefKind::Categories, "Data!$A$2:$A$4"),
            (xlsx_model::ChartRefKind::Values, "Data!$B$2:$B$4"),
        ]
    );

    let mut theme = xlsx_model::styles::Theme::default();
    theme.colors[5] = "#123456".to_owned();
    let space = crate::chart_space(CHART, &theme).expect("chart parses");
    assert_eq!(space.chart_type, "column");
    assert_eq!(space.plot_groups[0].series[0].color, "#123456");
    assert_eq!(
        space.plot_groups[0].series[0].value_formula.as_deref(),
        Some("Data!$B$2:$B$4")
    );
}

#[test]
fn chart_colours_apply_their_drawingml_transforms() {
    let fill = |color: &str| format!("<c:spPr><a:solidFill>{color}</a:solidFill></c:spPr>");
    let series = |color: &str| {
        format!(
            r#"<c:ser>{}<c:val><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:val></c:ser>"#,
            fill(color)
        )
    };
    let part = format!(
        concat!(
            r#"<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:barChart>{}{}{}{}{}"#,
            r#"<c:axId val="1"/><c:axId val="2"/></c:barChart>"#,
            r#"<c:catAx><c:axId val="1"/><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:solidFill>"#,
            r#"<a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr>"#,
            r#"</a:solidFill></a:defRPr></a:pPr></a:p></c:txPr><c:crossAx val="2"/></c:catAx>"#,
            r#"<c:valAx><c:axId val="2"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill>"#,
            r#"<a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr>"#,
            r#"</a:solidFill></a:ln></c:spPr></c:majorGridlines><c:crossAx val="1"/></c:valAx>"#,
            r#"</c:plotArea></c:chart><c:spPr><a:solidFill><a:sysClr val="window" lastClr="FFFFFF">"#,
            r#"<a:lumMod val="50000"/></a:sysClr></a:solidFill></c:spPr></c:chartSpace>"#,
        ),
        series(r#"<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>"#),
        series(r#"<a:schemeClr val="accent2"><a:shade val="50000"/></a:schemeClr>"#),
        series(r#"<a:srgbClr val="4472C4"><a:tint val="40000"/></a:srgbClr>"#),
        series(r#"<a:prstClr val="red"><a:alpha val="50000"/></a:prstClr>"#),
        series(r#"<a:schemeClr val="accent1"/>"#),
    );
    let space = crate::chart_space(part.as_bytes(), &Default::default()).expect("chart");
    let shared = |base: &str, transform| {
        ooxml_drawingml::resolve_color_value_to_hex(Some(&ooxml_drawingml::ColorValue {
            rgb: Some(base.to_owned()),
            transforms: vec![transform],
            ..Default::default()
        }))
        .unwrap()
    };
    let colors = space.plot_groups[0]
        .series
        .iter()
        .map(|series| series.color.as_str())
        .collect::<Vec<_>>();
    assert_eq!(
        colors,
        [
            "#2F5597",
            &shared("ED7D31", ooxml_drawingml::ColorTransform::Shade(0.5)),
            &shared("4472C4", ooxml_drawingml::ColorTransform::Tint(0.4)),
            "#FF000080",
            "#4472C4",
        ]
    );
    let axes = space.axis_list.as_ref().expect("axes");
    assert_eq!(
        axes[0].text.as_ref().and_then(|text| text.color.as_deref()),
        Some("#595959")
    );
    assert_eq!(
        axes[1]
            .major_gridline_line
            .as_ref()
            .and_then(|line| line.color.as_deref()),
        Some("#D9D9D9")
    );
    assert_eq!(
        space.fill,
        Some(ooxml_drawingml::chart::ChartFill::Solid {
            color: "#808080".to_owned()
        })
    );
}

#[test]
fn negative_luminance_offsets_darken_chart_colours() {
    let series = |color: &str| {
        format!(
            r#"<c:ser><c:spPr><a:solidFill>{color}</a:solidFill></c:spPr><c:val><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:val></c:ser>"#
        )
    };
    let part = format!(
        concat!(
            r#"<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:barChart>{}{}"#,
            r#"<c:axId val="1"/><c:axId val="2"/></c:barChart>"#,
            r#"<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>"#,
            r#"</c:plotArea></c:chart></c:chartSpace>"#,
        ),
        series(r#"<a:srgbClr val="FF0000"><a:lumOff val="-25000"/></a:srgbClr>"#),
        series(
            r#"<a:srgbClr val="4472C4"><a:lumMod val="75000"/><a:lumOff val="-25000"/></a:srgbClr>"#
        ),
    );
    let space = crate::chart_space(part.as_bytes(), &Default::default()).expect("chart");
    let colors = space.plot_groups[0]
        .series
        .iter()
        .map(|series| series.color.as_str())
        .collect::<Vec<_>>();
    assert_eq!(colors, ["#800000", "#111E36"]);
}

/// Saving a charted workbook whose references moved patches the chart part in
/// place: the reference and the cache beside it move together, and every byte
/// neither owns is left alone.
#[test]
fn patches_a_moved_chart_reference_together_with_its_cache() {
    let source = charted_package();
    let parsed = parse_workbook_with_package(&source).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("B3").unwrap(),
        Cell {
            value: CellValue::Number { value: 7.5 },
            ..Cell::default()
        },
    );
    workbook.sheets[0].charts[0].refs[2].formula = "Data!$B$2:$B$3".to_owned();

    let saved = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    let patched = String::from_utf8(part_bytes(&saved, "xl/charts/chart1.xml")).unwrap();
    let original = String::from_utf8(CHART.to_vec()).unwrap();
    assert_eq!(
        patched,
        original
            .replace("Data!$B$2:$B$4", "Data!$B$2:$B$3")
            .replace(
                r#"<c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache>"#,
                r#"<c:numCache><c:ptCount val="2"/><c:pt idx="1"><c:v>7.5</c:v></c:pt></c:numCache>"#,
            ),
        "the moved reference and its cache must both change, and nothing else"
    );
    assert_eq!(
        part_bytes(&saved, "xl/drawings/drawing1.xml"),
        DRAWING.to_vec()
    );
}

/// A cache that cannot be rebuilt correctly refuses the save rather than
/// leaving a reference pointing at one range while its cache holds another's.
#[test]
fn refuses_a_moved_reference_whose_cache_cannot_be_regenerated() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut refs = parsed.workbook.sheets[0].charts[0].refs.clone();
    for (formula, reason) in [
        ("Missing!$B$2:$B$4", "sheet this workbook does not hold"),
        ("Data!$A$2:$B$4", "more than one row and column"),
        (
            "(Data!$B$2:$B$4,Data!$D$2:$D$4)",
            "is not a single same-workbook area",
        ),
        ("Data!$B$2:$B$1000000", "more points than a chart can carry"),
    ] {
        refs[2].formula = formula.to_owned();
        let error = patch_refs(CHART, &refs).unwrap_err();
        assert!(
            matches!(&error, ParseError::UnsupportedEdit(message) if message.contains(reason)),
            "{formula}: {error:?}"
        );
    }
}

/// A cache that cannot be rebuilt follows a reference that moves without
/// changing shape, as a row or column shift moves it, whatever the cells it
/// lands on now read: it stands for the cells it always did, as an unmoved
/// reference's cache does after an edit. A reshaped reference, or one that
/// names no cells, still refuses.
#[test]
fn keeps_an_unrebuildable_cache_whose_moved_reference_keeps_its_shape() {
    let mut parts = charted_package();
    let sheet = String::from_utf8(
        parts
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap()
            .1
            .clone(),
    )
    .unwrap()
    .replace(
        "<sheetData/>",
        r#"<sheetData><row r="2"><c r="B2"><v>1</v></c></row><row r="3"><c r="B3"><v>2</v></c></row><row r="4"><c r="B4"><v>3</v></c></row><row r="5"><c r="B5"><v>4</v></c></row></sheetData>"#,
    );
    set_part(&mut parts, "xl/worksheets/sheet1.xml", sheet.as_bytes());
    let workbook = parse_workbook(&parts).unwrap();
    assert_eq!(
        workbook.sheets[0].cell(CellRef::new(4, 1)).unwrap().value,
        CellValue::Number { value: 4.0 }
    );
    let unmodelled = r#"<c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt><c:extLst><c:ext uri="{9F0C0C0A}"/></c:extLst></c:numCache>"#;
    let part = String::from_utf8(CHART.to_vec()).unwrap().replace(
        r#"<c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache>"#,
        unmodelled,
    );
    let mut refs = parse_workbook_with_package(&charted_package())
        .unwrap()
        .workbook
        .sheets[0]
        .charts[0]
        .refs
        .clone();
    let patch = |refs: &[xlsx_model::ChartRef]| {
        crate::chart::patch_chart_refs(
            part.as_bytes(),
            "xl/charts/chart1.xml",
            refs,
            &workbook,
            "Data",
        )
    };

    refs[2].formula = "Data!$B$3:$B$5".to_owned();
    let kept = String::from_utf8(patch(&refs).unwrap()).unwrap();
    assert_eq!(
        kept,
        part.replace("<c:f>Data!$B$2:$B$4</c:f>", "<c:f>Data!$B$3:$B$5</c:f>")
    );

    for (formula, reason) in [
        ("Data!$B$2:$B$5", "does not model"),
        ("Missing!$B$3:$B$5", "does not model"),
    ] {
        refs[2].formula = formula.to_owned();
        let error = patch(&refs).unwrap_err();
        assert!(
            matches!(&error, ParseError::UnsupportedEdit(message) if message.contains(reason)),
            "{formula}: {error:?}"
        );
    }
}

/// A cache may legally carry an `extLst` beside its points, and a string
/// point carries no `formatCode` (`CT_StrVal`). Neither survives a rebuild,
/// so the save is refused rather than quietly changing the labels a consumer
/// reads back.
#[test]
fn refuses_to_rebuild_a_cache_holding_content_it_does_not_model() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut refs = parsed.workbook.sheets[0].charts[0].refs.clone();
    refs[2].formula = "Data!$B$2:$B$3".to_owned();
    let source = String::from_utf8(CHART.to_vec()).unwrap();
    for (label, cache) in [
        (
            "extension list",
            r#"<c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt><c:extLst><c:ext uri="{9F0C0C0A}"/></c:extLst></c:numCache>"#,
        ),
        (
            "format code on a string point",
            r#"<c:numCache><c:pt idx="0"><c:v>3</c:v><c:formatCode>0.00</c:formatCode></c:pt></c:numCache>"#,
        ),
    ] {
        let part = source.replace(
            r#"<c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache>"#,
            cache,
        );
        let error = patch_refs(part.as_bytes(), &refs).unwrap_err();
        assert!(
            matches!(&error, ParseError::UnsupportedEdit(message)
                if message.contains("does not model")),
            "{label}: {error:?}"
        );
    }
}

/// The writer is the last line: a reference carrying a character xml 1.0
/// cannot express is refused rather than written raw into a part Excel would
/// then have to repair.
#[test]
fn refuses_to_write_a_reference_xml_cannot_carry() {
    const CACHELESS: &[u8] = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:dLbls><c:f>Data!$C$1</c:f></c:dLbls></c:chart></c:chartSpace>"#;
    let reference = |formula: &str| {
        vec![xlsx_model::ChartRef {
            kind: xlsx_model::ChartRefKind::DataLabels,
            formula: formula.to_owned(),
        }]
    };
    let error = patch_refs(CACHELESS, &reference("Data!\u{7}$C$1")).unwrap_err();
    assert!(
        crate::chart::is_unwritable_chart_reference(&error),
        "{error:?}"
    );

    let patched =
        String::from_utf8(patch_refs(CACHELESS, &reference("Data!$C$1\r\n")).unwrap()).unwrap();
    assert!(patched.contains("<c:f>Data!$C$1&#13;\n</c:f>"), "{patched}");
}

/// A chart may only be patched through the drawing and anchor it was read
/// from; a peer that repoints either is refused rather than moving somebody
/// else's anchor.
#[test]
fn refuses_a_chart_that_no_longer_names_its_source_anchor() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    for mutate in [
        (|chart: &mut xlsx_model::SheetChart| chart.anchor_index = 3) as fn(&mut _),
        |chart: &mut xlsx_model::SheetChart| chart.drawing = "xl/drawings/drawing9.xml".to_owned(),
    ] {
        let mut workbook = parsed.workbook.clone();
        let chart = &mut workbook.sheets[0].charts[0];
        chart.refs[2].formula = "Data!$B$2:$B$3".to_owned();
        mutate(chart);
        let error = crate::serialize_workbook_with_package_and_origins_after_edits(
            &workbook,
            &parsed.package,
            &[Some(0), Some(1)],
            &vec![SharedStringCells::new(); 2],
            SaveEdits {
                changed: true,
                moved_references: false,
            },
        )
        .unwrap_err();
        assert!(
            matches!(&error, ParseError::UnsupportedEdit(message)
                if message.contains("drawing and anchor it was read from")),
            "{error:?}"
        );
    }
}

/// A drawing may anchor one chart part twice, so a part names no single frame.
/// Each anchor is written back on its own, and a frame the source never held
/// is still refused, because this crate cannot create one.
#[test]
fn writes_each_anchor_of_a_twice_anchored_chart_part() {
    let mut source = charted_package();
    set_part(&mut source, "xl/drawings/drawing1.xml", TWIN_DRAWING);
    let parsed = parse_workbook_with_package(&source).unwrap();
    let charts = &parsed.workbook.sheets[0].charts;
    assert_eq!(charts.len(), 2);
    assert_eq!(charts[0].part, charts[1].part);
    assert_eq!((charts[0].anchor_index, charts[1].anchor_index), (0, 1));

    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);
    let xlsx_model::ChartAnchor::TwoCell { from, to, edit_as } =
        workbook.sheets[0].charts[1].anchor
    else {
        panic!("two-cell anchor");
    };
    workbook.sheets[0].charts[1].anchor = xlsx_model::ChartAnchor::TwoCell {
        from: xlsx_model::AnchorCell {
            row: from.row + 3,
            ..from
        },
        to: xlsx_model::AnchorCell {
            row: to.row + 3,
            ..to
        },
        edit_as,
    };
    let saved = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    assert_eq!(
        String::from_utf8(part_bytes(&saved, "xl/drawings/drawing1.xml")).unwrap(),
        String::from_utf8(TWIN_DRAWING.to_vec())
            .unwrap()
            .replace("<xdr:row>30</xdr:row>", "<xdr:row>33</xdr:row>")
            .replace("<xdr:row>40</xdr:row>", "<xdr:row>43</xdr:row>"),
        "the twin anchor is written back and the first one is left alone"
    );

    let mut duplicated = parsed.workbook.clone();
    let mut extra = duplicated.sheets[0].charts[0].clone();
    extra.anchor_index = 5;
    duplicated.sheets[0].charts.push(extra);
    let error = crate::serialize_workbook_with_package_and_origins_after_edits(
        &duplicated,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("drawing and anchor it was read from")),
        "{error:?}"
    );
}

/// A worksheet may reach one drawing through more than one relationship. It is
/// still one drawing: following each relationship on its own would emit every
/// anchor twice, and the twins would then share an ordinal and address each
/// other. The parser is the only guard direct users of this crate get.
#[test]
fn follows_a_drawing_named_by_two_relationships_once() {
    let mut source = charted_package();
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rIdDrawingAgain" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
    );
    let charts = &parse_workbook_with_package(&source)
        .unwrap()
        .workbook
        .sheets[0]
        .charts;
    assert_eq!(charts.len(), 1);
    assert_eq!(charts[0].anchor_index, 0);
}

fn sheet_rels_naming_the_drawing(targets: &[String]) -> Vec<u8> {
    let mut rels = String::from(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for (index, target) in targets.iter().enumerate() {
        rels.push_str(&format!(
            r#"<Relationship Id="rIdDrawing{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="{target}"/>"#
        ));
    }
    rels.push_str("</Relationships>");
    rels.into_bytes()
}

/// A package part name has no leading slash, so a target spelled with any
/// number of them names the same drawing and is followed once.
#[test]
fn follows_a_drawing_named_with_extra_leading_slashes_once() {
    let mut source = charted_package();
    let drawing = String::from_utf8(DRAWING.to_vec()).unwrap().replace(
        "</xdr:wsDr>",
        r#"<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp/><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    set_part(&mut source, "xl/drawings/drawing1.xml", drawing.as_bytes());
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &sheet_rels_naming_the_drawing(&[
            "../drawings/drawing1.xml".to_owned(),
            "//xl/drawings/drawing1.xml".to_owned(),
            "///xl/drawings/drawing1.xml".to_owned(),
        ]),
    );
    let sheet = "xl/worksheets/sheet1.xml";
    let drawings = crate::chart::sheet_drawings(&source, sheet).unwrap().len();
    let anchors =
        crate::drawing_anchors::sheet_drawing_anchors(&source, sheet, &Default::default()).len();
    let parsed = parse_workbook_with_package(&source).unwrap();
    let charts = parsed.workbook.sheets[0].charts.len();
    let mut objects = 0;
    let finished = parsed
        .package
        .visit_source_sheet_objects(0, &mut ample(), |_| {
            objects += 1;
            std::ops::ControlFlow::Continue(())
        });
    assert!(finished.is_continue());
    assert_eq!(
        (drawings, anchors, charts, objects),
        (1, 1, 1, 2),
        "drawing parts read, drawings with movable anchors, charts, inventoried objects"
    );
}

/// One chart named through more spellings than the per-sheet chart cap is
/// still one chart, so the workbook opens.
#[test]
fn opens_a_chart_whose_drawing_is_named_past_the_chart_cap() {
    let mut source = charted_package();
    let targets = (1..=crate::MAX_CHART_ANCHORS + 1)
        .map(|slashes| format!("{}xl/drawings/drawing1.xml", "/".repeat(slashes)))
        .collect::<Vec<_>>();
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &sheet_rels_naming_the_drawing(&targets),
    );
    assert_eq!(
        parse_workbook_with_package(&source).map(|parsed| parsed.workbook.sheets[0].charts.len()),
        Ok(1)
    );
}

/// Opening a package parses a drawing and its relationships as often when
/// several relationships name it as when one does.
#[test]
fn parses_a_drawing_named_by_several_relationships_as_often_as_one() {
    let decodes = |source: &[(String, Vec<u8>)]| {
        let bytes = |path: &str| {
            source
                .iter()
                .find(|(name, _)| name == path)
                .unwrap()
                .1
                .clone()
        };
        let drawing = bytes("xl/drawings/drawing1.xml");
        let drawing_rels = bytes("xl/drawings/_rels/drawing1.xml.rels");
        crate::tree::watch_decodes(&[&drawing, &drawing_rels]);
        parse_workbook_with_package(source).unwrap();
        crate::tree::watched_decodes()
    };
    let named_once = decodes(&charted_package());
    let mut source = charted_package();
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &sheet_rels_naming_the_drawing(
            &[
                "../drawings/drawing1.xml",
                "../drawings/drawing1.xml",
                "/xl/drawings/drawing1.xml",
                "//xl/drawings/drawing1.xml",
            ]
            .map(str::to_owned),
        ),
    );
    assert_eq!(
        decodes(&source),
        named_once,
        "parses of the drawing, parses of its relationships"
    );
}

/// Telling a new drawing name from one already seen costs one lookup per
/// relationship, however many distinct drawings a sheet names.
#[test]
fn looks_up_each_drawing_name_once() {
    let mut source = charted_package();
    let targets = (0..2_000)
        .map(|index| format!("../drawings/missing{index}.xml"))
        .collect::<Vec<_>>();
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &sheet_rels_naming_the_drawing(&targets),
    );
    let parsed = parse_workbook_with_package(&source).unwrap();
    crate::xml::take_name_probes();
    crate::chart::sheet_drawings(&source, "xl/worksheets/sheet1.xml").unwrap();
    let chart_walk = crate::xml::take_name_probes();
    let finished = parsed
        .package
        .visit_source_sheet_objects(0, &mut ample(), |_| std::ops::ControlFlow::Continue(()));
    assert!(finished.is_continue());
    let inventory = crate::xml::take_name_probes();
    assert_eq!(
        (chart_walk, inventory),
        (2_000, 2_000),
        "names looked up by the chart walk, by the inventory"
    );
}

const REL_TABLE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
const REL_COMMENTS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const SALES_TABLE: &str = r#"<table id="1" name="Sales" displayName="Sales" ref="B2:D12"><tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Cost"/><tableColumn id="3" name="Units"/></tableColumns></table>"#;

fn sheet_rels_naming(kind: &str, targets: &[&str]) -> Vec<u8> {
    let mut rels = String::from(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for (index, target) in targets.iter().enumerate() {
        rels.push_str(&format!(
            r#"<Relationship Id="rIdNamed{index}" Type="{kind}" Target="{target}"/>"#
        ));
    }
    rels.push_str("</Relationships>");
    rels.into_bytes()
}

/// A table part a sheet relates several ways is one table, read once.
#[test]
fn reads_a_table_related_several_ways_once() {
    let mut source = package_with_table(SALES_TABLE);
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &sheet_rels_naming(
            REL_TABLE,
            &[
                "../tables/table1.xml",
                "../tables/table1.xml",
                "//xl/tables/table1.xml",
            ],
        ),
    );
    crate::read::take_table_parses();
    let tables = parse_workbook(&source).unwrap().tables.len();
    assert_eq!(
        (tables, crate::read::take_table_parses()),
        (1, 1),
        "tables, table parses"
    );
}

/// One table related more times than the table cap still opens as one table.
#[test]
fn opens_a_table_related_past_the_table_cap() {
    let mut source = package_with_table(SALES_TABLE);
    let targets = vec!["../tables/table1.xml"; crate::MAX_TABLES + 1];
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &sheet_rels_naming(REL_TABLE, &targets),
    );
    assert_eq!(
        parse_workbook(&source).map(|workbook| workbook.tables.len()),
        Ok(1)
    );
}

/// A comments part a sheet relates several ways is counted once, and a
/// missing one is reported once.
#[test]
fn counts_comments_related_several_ways_once() {
    let inventory = |targets: &[&str]| {
        let mut source = sources_package();
        set_part(
            &mut source,
            "xl/worksheets/_rels/sheet1.xml.rels",
            &sheet_rels_naming(REL_COMMENTS, targets),
        );
        parse_workbook_with_package(&source)
            .unwrap()
            .package
            .source_sheet_inventory(0, &mut ample())
    };
    let found = inventory(&["../comments1.xml", "../comments1.xml", "//xl/comments1.xml"]);
    assert_eq!(
        (found.comments, found.unreadable_parts.len()),
        (2, 0),
        "comments counted, unreadable parts"
    );
    let missing = inventory(&["../missing.xml", "/xl/missing.xml", "//xl/missing.xml"]);
    assert_eq!(missing.unreadable_parts, ["xl/missing.xml"]);
}

/// The cell-move guard reads a table part a sheet relates several ways once.
#[test]
fn move_guard_reads_a_table_related_several_ways_once() {
    let mut source = package_with_table(SALES_TABLE);
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &sheet_rels_naming(
            REL_TABLE,
            &[
                "../tables/table1.xml",
                "../tables/table1.xml",
                "//xl/tables/table1.xml",
            ],
        ),
    );
    let parsed = parse_workbook_with_package(&source).unwrap();
    crate::package::take_move_guard_reads();
    let blocked = parsed
        .package
        .range_move_unsupported_part(|_, _| false, |_, _| false, |_, _| false)
        .map(str::to_owned);
    assert_eq!(
        (blocked, crate::package::take_move_guard_reads()),
        (None, 1),
        "blocking part, parts read by the guard"
    );
}

/// One drawing anchor cannot hold two frames, so a model carrying one source
/// frame twice has nothing to write back: the pair would collapse into one on
/// reopen. The save is refused instead.
#[test]
fn refuses_a_chart_frame_a_sheet_carries_twice() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut duplicated = parsed.workbook.clone();
    let twin = duplicated.sheets[0].charts[0].clone();
    duplicated.sheets[0].charts.push(twin);
    let error = crate::serialize_workbook_with_package_and_origins_after_edits(
        &duplicated,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("twice")),
        "{error:?}"
    );
}

/// `DRAWING` with a second anchor on the same chart relationship.
const TWIN_DRAWING: &[u8] = br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>30</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>40</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#;

/// This crate patches chart parts in place, so it can neither create one nor
/// delete one. A chart that appeared on a sheet, one that vanished from a
/// retained sheet and one carried onto a sheet with no source are all refused.
#[test]
fn refuses_chart_state_with_no_one_to_one_source() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let save = |workbook: &xlsx_model::Workbook, origins: &[Option<usize>]| {
        crate::serialize_workbook_with_package_and_origins_after_edits(
            workbook,
            &parsed.package,
            origins,
            &vec![SharedStringCells::new(); origins.len()],
            SaveEdits {
                changed: true,
                moved_references: false,
            },
        )
    };

    let mut appeared = parsed.workbook.clone();
    let chart = appeared.sheets[0].charts[0].clone();
    appeared.sheets[1].charts.push(chart.clone());
    let error = save(&appeared, &[Some(0), Some(1)]).unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("cannot create one")),
        "{error:?}"
    );

    let mut dropped = parsed.workbook.clone();
    dropped.sheets[0].charts.clear();
    let error = save(&dropped, &[Some(0), Some(1)]).unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("cannot delete one")),
        "{error:?}"
    );

    let mut added_sheet = parsed.workbook.clone();
    let mut sheet = xlsx_model::Sheet::new("Added");
    sheet.charts.push(chart);
    added_sheet.sheets.push(sheet);
    let error = save(&added_sheet, &[Some(0), Some(1), None]).unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("cannot create one")),
        "{error:?}"
    );
}

fn save_shared(
    parsed: &crate::ParsedWorkbook,
    workbook: &Workbook,
) -> Result<Vec<(String, Vec<u8>)>, ParseError> {
    crate::serialize_workbook_with_package_and_origins_after_edits(
        workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .map(|parts| parts.iter().map(|(p, b)| (p.clone(), b.to_vec())).collect())
}

/// One chart part cannot hold two sheets' references at once. A save where the
/// sheets sharing it no longer want the same references in it is refused,
/// rather than writing whichever sheet came last and silently rewriting the
/// chart the other one shows.
#[test]
fn refuses_a_shared_chart_part_its_sheets_disagree_on() {
    let parsed = parse_workbook_with_package(&shared_chart_package()).unwrap();
    assert_eq!(
        parsed.workbook.sheets[0].charts[0].part,
        "xl/charts/chart1.xml"
    );
    assert_eq!(
        parsed.workbook.sheets[1].charts[0].part,
        "xl/charts/chart1.xml"
    );
    assert_eq!(
        parsed.workbook.sheets[0].charts[0].refs[0].formula,
        "$A$1:$A$2"
    );
    assert_eq!(
        parsed.workbook.sheets[1].charts[0].refs[0].formula,
        "$A$1:$A$2"
    );

    let mut one_sheet_moved = parsed.workbook.clone();
    one_sheet_moved.sheets[0].charts[0].refs[0].formula = "$A$2:$A$3".to_owned();
    let error = save_shared(&parsed, &one_sheet_moved).unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("xl/charts/chart1.xml")
                && message.contains("sheet First")
                && message.contains("sheet Second")),
        "{error:?}"
    );
}

/// Sheets writing the same unqualified references into a shared part still
/// rebuild its cache from their own cells. That is no disagreement about what
/// the part references, and what the cells read must never fail a save: the
/// part takes the cache of the first sheet anchoring it.
#[test]
fn a_shared_chart_part_its_sheets_cache_differently_takes_the_first_sheets_cache() {
    let parsed = parse_workbook_with_package(&shared_chart_package()).unwrap();
    for (edited, expect_five) in [(0, true), (1, false)] {
        let mut owners_diverge = parsed.workbook.clone();
        owners_diverge.sheets[edited].set_cell(
            CellRef::parse_a1("A2").unwrap(),
            Cell {
                value: CellValue::Number { value: 5.0 },
                ..Cell::default()
            },
        );
        for sheet in &mut owners_diverge.sheets {
            sheet.charts[0].refs[0].formula = "$A$2:$A$3".to_owned();
        }
        let saved = save_shared(&parsed, &owners_diverge).unwrap();
        let patched = String::from_utf8(part_bytes(&saved, "xl/charts/chart1.xml")).unwrap();
        assert!(patched.contains("<c:f>$A$2:$A$3</c:f>"), "{patched}");
        assert_eq!(
            patched.contains(r#"<c:pt idx="0"><c:v>5</c:v></c:pt>"#),
            expect_five,
            "edited sheet {edited}: {patched}"
        );
        let reopened = parse_workbook_with_package(&saved).unwrap();
        for sheet in &reopened.workbook.sheets {
            assert_eq!(sheet.charts[0].refs[0].formula, "$A$2:$A$3");
        }
    }
}

/// Sharing a chart part between two sheets is legal, and the common case is
/// that both want the same thing out of it. That must keep saving: untouched,
/// byte for byte; moved on both sheets alike, patched once.
#[test]
fn saves_a_shared_chart_part_its_sheets_agree_on() {
    let source = shared_chart_package();
    let parsed = parse_workbook_with_package(&source).unwrap();

    let mut untouched = parsed.workbook.clone();
    edit_a1(&mut untouched, 1.0);
    let saved = save_shared(&parsed, &untouched).unwrap();
    for path in [
        "xl/charts/chart1.xml",
        "xl/drawings/drawing1.xml",
        "xl/drawings/drawing2.xml",
    ] {
        assert_eq!(
            part_bytes(&saved, path),
            part_bytes(&source, path),
            "{path} must not change when no chart did"
        );
    }

    let mut both_moved = parsed.workbook.clone();
    for sheet in &mut both_moved.sheets {
        sheet.charts[0].refs[0].formula = "$A$2:$A$3".to_owned();
    }
    let saved = save_shared(&parsed, &both_moved).unwrap();
    let patched = String::from_utf8(part_bytes(&saved, "xl/charts/chart1.xml")).unwrap();
    assert_eq!(
        patched,
        String::from_utf8(SHARED_CHART.to_vec())
            .unwrap()
            .replace("$A$1:$A$2", "$A$2:$A$3")
            .replace(
                r#"<c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache>"#,
                r#"<c:numCache><c:ptCount val="2"/></c:numCache>"#,
            )
    );
    let reopened = parse_workbook_with_package(&saved).unwrap();
    for sheet in &reopened.workbook.sheets {
        assert_eq!(sheet.charts[0].refs[0].formula, "$A$2:$A$3");
    }

    let mut renamed = parsed.workbook.clone();
    renamed.sheets[0].set_cell(
        CellRef::parse_a1("A2").unwrap(),
        Cell {
            value: CellValue::Number { value: 5.0 },
            ..Cell::default()
        },
    );
    for sheet in &mut renamed.sheets {
        sheet.charts[0].refs[0].formula = "First!$A$1:$A$2".to_owned();
    }
    let saved = save_shared(&parsed, &renamed).unwrap();
    let patched = String::from_utf8(part_bytes(&saved, "xl/charts/chart1.xml")).unwrap();
    assert!(
        patched.contains("<c:f>First!$A$1:$A$2</c:f>")
            && patched
                .contains(r#"<c:ptCount val="2"/><c:pt idx="1"><c:v>5</c:v></c:pt></c:numCache>"#),
        "a qualified reference both sheets took resolves the same either way: {patched}"
    );
}

#[test]
fn saves_authored_caches_when_shared_chart_owners_disagree_only_on_refresh() {
    let parsed = parse_workbook_with_package(&shared_chart_package()).unwrap();
    for values in [
        [Some(17.0), None],
        [None, Some(23.0)],
        [Some(17.0), Some(23.0)],
    ] {
        let mut workbook = parsed.workbook.clone();
        for (sheet, value) in workbook.sheets.iter_mut().zip(values) {
            if let Some(value) = value {
                sheet.set_cell(
                    CellRef::new(0, 0),
                    Cell {
                        value: CellValue::Number { value },
                        ..Cell::default()
                    },
                );
            }
        }
        let saved = save_shared(&parsed, &workbook).unwrap();
        assert_eq!(part_bytes(&saved, "xl/charts/chart1.xml"), SHARED_CHART);
        let reopened = parse_workbook_with_package(&saved).unwrap();
        for (sheet, value) in reopened.workbook.sheets.iter().zip(values) {
            if let Some(value) = value {
                assert_eq!(
                    sheet.cell(CellRef::new(0, 0)).unwrap().value,
                    CellValue::Number { value }
                );
            }
            assert_eq!(sheet.charts[0].refs[0].formula, "$A$1:$A$2");
        }
    }
}

#[cfg(feature = "test-counters")]
#[test]
fn saving_a_shared_qualified_chart_resolves_and_rebuilds_once_per_part() {
    let mut source = shared_chart_package();
    let chart = std::str::from_utf8(SHARED_CHART)
        .unwrap()
        .replace("$A$1:$A$2", "First!$A$1:$A$2");
    set_part(&mut source, "xl/charts/chart1.xml", chart.as_bytes());
    let parsed = parse_workbook_with_package(&source).unwrap();
    for (at, rebuilds) in [(CellRef::new(19, 25), 0), (CellRef::new(0, 0), 1)] {
        let mut workbook = parsed.workbook.clone();
        workbook.sheets[0].set_cell(
            at,
            Cell {
                value: CellValue::Number { value: 17.0 },
                ..Cell::default()
            },
        );
        crate::reset_chart_counters();
        let saved = save_shared(&parsed, &workbook).unwrap();
        assert_eq!(crate::chart_counters(), (1, 0));
        assert_eq!(crate::chart_save_counters(), (4, rebuilds));
        let saved_chart = part_bytes(&saved, "xl/charts/chart1.xml");
        if rebuilds == 0 {
            assert_eq!(saved_chart, chart.as_bytes());
        } else {
            assert!(
                String::from_utf8(saved_chart)
                    .unwrap()
                    .contains("<c:v>17</c:v>")
            );
        }
    }
}

#[cfg(feature = "test-counters")]
#[test]
fn saving_a_chart_bounds_source_comparisons_across_all_sites() {
    let mut source = charted_package();
    let series = (0..64).map(|index| {
        let start = index * 128 + 1;
        let end = start + 127;
        format!(r#"<c:ser><c:idx val="{index}"/><c:val><c:numRef><c:f>Data!$A${start}:$A${end}</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>"#)
    }).collect::<String>();
    let chart = format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart>{series}</c:barChart></c:plotArea></c:chart></c:chartSpace>"#
    );
    set_part(&mut source, "xl/charts/chart1.xml", chart.as_bytes());
    let parsed = parse_workbook_with_package(&source).unwrap();
    let mut workbook = parsed.workbook.clone();
    for index in 0..64 {
        workbook.sheets[0].set_cell(
            CellRef::new(index * 128, 0),
            Cell {
                value: CellValue::Number { value: 100.0 },
                ..Cell::default()
            },
        );
    }
    crate::reset_chart_counters();
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    assert_eq!(crate::chart_counters(), (1, 0));
    assert_eq!(
        crate::chart_save_counters(),
        (
            crate::MAX_PROJECTED_CACHE_POINTS * 2,
            crate::MAX_PROJECTED_CACHE_POINTS / 128
        )
    );
    let saved_chart = String::from_utf8(part_bytes(&saved, "xl/charts/chart1.xml")).unwrap();
    assert!(saved_chart.contains("<c:v>100</c:v>"));
    assert!(
        saved_chart
            .rsplit_once("<c:ser>")
            .unwrap()
            .1
            .contains("<c:v>1</c:v>")
    );
}

#[test]
fn saving_a_chart_with_divergent_reference_counts_declines_refresh() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let plan = crate::ChartRefreshPlan::new(CHART);
    let mut refresh = plan.save_refresh(&parsed.workbook, &parsed.workbook);
    assert!(refresh.refresh_changed("Data", "Data", &[]).is_none());
    let mut refs = parsed.workbook.sheets[0].charts[0].refs.clone();
    refs.push(refs[0].clone());
    assert!(refresh.refresh_changed("Data", "Data", &refs).is_none());
}

#[test]
fn saving_a_cross_sheet_source_edit_preserves_the_other_series() {
    let mut source = charted_package();
    let original = std::str::from_utf8(CHART).unwrap();
    let start = original.find("<c:ser>").unwrap();
    let end = original.find("</c:ser>").unwrap() + "</c:ser>".len();
    let untouched = &original[start..end];
    let edited = untouched.replace("Data!", "Report!");
    let chart = original.replace(untouched, &format!("{edited}{untouched}"));
    set_part(&mut source, "xl/charts/chart1.xml", chart.as_bytes());
    set_part(&mut source, "xl/worksheets/sheet2.xml", br#"<worksheet><sheetData><row r="1"><c r="B1" t="inlineStr"><is><t>Series</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Q1</t></is></c></row></sheetData></worksheet>"#);
    let parsed = parse_workbook_with_package(&source).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets[1].set_cell(
        CellRef::new(1, 1),
        Cell {
            value: CellValue::Number { value: 96.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let saved_chart = String::from_utf8(part_bytes(&saved, "xl/charts/chart1.xml")).unwrap();
    assert!(saved_chart.contains("<c:v>96</c:v>"));
    let last_series = saved_chart.rsplit_once("<c:ser>").unwrap().1;
    let last_series = format!(
        "<c:ser>{}",
        &last_series[..last_series.find("</c:ser>").unwrap() + "</c:ser>".len()]
    );
    assert_eq!(last_series, untouched);
}

/// The same aliasing reaches drawing parts: two sheets may relate to one
/// drawing, whose anchors then belong to both. An anchor one sheet moved and
/// the other did not is refused for the same reason a chart part is.
#[test]
fn refuses_a_shared_drawing_its_sheets_disagree_on() {
    let mut source = shared_chart_package();
    set_part(
        &mut source,
        "xl/worksheets/_rels/sheet2.xml.rels",
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
    );
    let parsed = parse_workbook_with_package(&source).unwrap();
    assert_eq!(
        parsed.workbook.sheets[1].charts[0].drawing,
        "xl/drawings/drawing1.xml"
    );

    let moved = |anchor: xlsx_model::ChartAnchor| match anchor {
        xlsx_model::ChartAnchor::TwoCell { from, to, edit_as } => {
            xlsx_model::ChartAnchor::TwoCell {
                from: xlsx_model::AnchorCell {
                    row: from.row + 1,
                    ..from
                },
                to: xlsx_model::AnchorCell {
                    row: to.row + 1,
                    ..to
                },
                edit_as,
            }
        }
        other => other,
    };

    let mut one_sheet_moved = parsed.workbook.clone();
    one_sheet_moved.sheets[0].charts[0].anchor = moved(one_sheet_moved.sheets[0].charts[0].anchor);
    let error = save_shared(&parsed, &one_sheet_moved).unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("xl/drawings/drawing1.xml")
                && message.contains("sheet First")
                && message.contains("sheet Second")),
        "{error:?}"
    );

    let mut both_moved = parsed.workbook.clone();
    for sheet in &mut both_moved.sheets {
        sheet.charts[0].anchor = moved(sheet.charts[0].anchor);
    }
    let saved = save_shared(&parsed, &both_moved).unwrap();
    let patched = String::from_utf8(part_bytes(&saved, "xl/drawings/drawing1.xml")).unwrap();
    assert_eq!(
        patched,
        String::from_utf8(DRAWING.to_vec())
            .unwrap()
            .replace("<xdr:row>4</xdr:row>", "<xdr:row>5</xdr:row>")
            .replace("<xdr:row>19</xdr:row>", "<xdr:row>20</xdr:row>"),
        "an anchor both sheets moved alike is written once"
    );
}

/// A save writes an anchor's grid position back and nothing else, so a model
/// that also moved its mode, extent or kind is refused rather than saved with
/// that change dropped.
#[test]
fn refuses_an_anchor_change_the_drawing_patcher_would_drop() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let xlsx_model::ChartAnchor::TwoCell { from, to, .. } =
        parsed.workbook.sheets[0].charts[0].anchor
    else {
        panic!("two-cell anchor");
    };
    for (label, anchor) in [
        (
            "edit mode",
            xlsx_model::ChartAnchor::TwoCell {
                from,
                to,
                edit_as: xlsx_model::AnchorEditAs::TwoCell,
            },
        ),
        (
            "kind",
            xlsx_model::ChartAnchor::OneCell {
                from,
                extent: xlsx_model::AnchorExtent { cx: 100, cy: 100 },
            },
        ),
    ] {
        let mut workbook = parsed.workbook.clone();
        workbook.sheets[0].charts[0].anchor = anchor;
        let error = crate::serialize_workbook_with_package_and_origins_after_edits(
            &workbook,
            &parsed.package,
            &[Some(0), Some(1)],
            &vec![SharedStringCells::new(); 2],
            SaveEdits {
                changed: true,
                moved_references: false,
            },
        )
        .unwrap_err();
        assert!(
            matches!(&error, ParseError::UnsupportedEdit(message)
                if message.contains("more than the grid position")),
            "{label}: {error:?}"
        );
    }
}

/// A reference the edit deletes outright carries an empty cache, not the
/// values it used to hold.
#[test]
fn a_deleted_reference_empties_its_cache() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut refs = parsed.workbook.sheets[0].charts[0].refs.clone();
    refs[2].formula = "#REF!".to_owned();
    let patched = String::from_utf8(patch_refs(CHART, &refs).unwrap()).unwrap();
    assert!(
        patched.contains(r#"<c:f>#REF!</c:f><c:numCache><c:ptCount val="0"/></c:numCache>"#),
        "{patched}"
    );
}

/// A moved anchor is written back as the markers' `col`/`colOff`/`row`/`rowOff`
/// alone; the rest of the drawing stays as authored.
#[test]
fn patches_only_the_moved_anchor_markers() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);
    let xlsx_model::ChartAnchor::TwoCell { from, to, edit_as } =
        workbook.sheets[0].charts[0].anchor
    else {
        panic!("two-cell anchor");
    };
    workbook.sheets[0].charts[0].anchor = xlsx_model::ChartAnchor::TwoCell {
        from: xlsx_model::AnchorCell {
            row: 7,
            col_off: 4_242,
            ..from
        },
        to: xlsx_model::AnchorCell {
            row: 22,
            row_off: 1_234,
            ..to
        },
        edit_as,
    };

    let saved = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    let patched = String::from_utf8(part_bytes(&saved, "xl/drawings/drawing1.xml")).unwrap();
    let original = String::from_utf8(DRAWING.to_vec()).unwrap();
    assert_eq!(
        patched,
        original
            .replace("<xdr:row>4</xdr:row>", "<xdr:row>7</xdr:row>")
            .replace(
                "<xdr:colOff>12700</xdr:colOff>",
                "<xdr:colOff>4242</xdr:colOff>"
            )
            .replace("<xdr:row>19</xdr:row>", "<xdr:row>22</xdr:row>")
            .replacen(
                "<xdr:rowOff>0</xdr:rowOff></xdr:to>",
                "<xdr:rowOff>1234</xdr:rowOff></xdr:to>",
                1
            )
    );
}

/// A drawing that never wrote `colOff`/`rowOff` reads as zero, so there is no
/// span to splice a moved offset into. The marker is regenerated whole rather
/// than saving an anchor that silently lost half its move — and a move that
/// lands on a cell boundary still patches in place, leaving the omission alone.
#[test]
fn synthesises_anchor_offsets_a_drawing_never_wrote() {
    let offsetless = String::from_utf8(DRAWING.to_vec())
        .unwrap()
        .replace("<xdr:colOff>12700</xdr:colOff>", "")
        .replace("<xdr:colOff>0</xdr:colOff>", "")
        .replace("<xdr:rowOff>0</xdr:rowOff>", "");
    let mut parts = charted_package();
    for part in &mut parts {
        if part.0 == "xl/drawings/drawing1.xml" {
            part.1 = offsetless.clone().into_bytes();
        }
    }
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let xlsx_model::ChartAnchor::TwoCell { from, to, edit_as } =
        parsed.workbook.sheets[0].charts[0].anchor
    else {
        panic!("two-cell anchor");
    };
    assert_eq!((from.col_off, from.row_off), (0, 0));

    let save = |anchor| {
        let mut workbook = parsed.workbook.clone();
        edit_a1(&mut workbook, 1.0);
        workbook.sheets[0].charts[0].anchor = anchor;
        crate::serialize_workbook_with_package_and_origins_after_edits(
            &workbook,
            &parsed.package,
            &[Some(0), Some(1)],
            &vec![SharedStringCells::new(); 2],
            SaveEdits {
                changed: true,
                moved_references: false,
            },
        )
        .unwrap()
    };

    let saved = save(xlsx_model::ChartAnchor::TwoCell {
        from: xlsx_model::AnchorCell {
            col_off: 161_925,
            row_off: 85_725,
            ..from
        },
        to,
        edit_as,
    });
    let patched = String::from_utf8(part_bytes(&saved, "xl/drawings/drawing1.xml")).unwrap();
    assert!(
        patched.contains(
            "<xdr:from><xdr:col>2</xdr:col><xdr:colOff>161925</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>85725</xdr:rowOff></xdr:from>"
        ),
        "{patched}"
    );
    let reparsed = parse_workbook_with_package(&saved).unwrap();
    let xlsx_model::ChartAnchor::TwoCell { from: reopened, .. } =
        reparsed.workbook.sheets[0].charts[0].anchor
    else {
        panic!("two-cell anchor");
    };
    assert_eq!((reopened.col_off, reopened.row_off), (161_925, 85_725));

    let whole_cells = save(xlsx_model::ChartAnchor::TwoCell {
        from: xlsx_model::AnchorCell { col: 3, ..from },
        to,
        edit_as,
    });
    assert_eq!(
        String::from_utf8(part_bytes(&whole_cells, "xl/drawings/drawing1.xml")).unwrap(),
        offsetless.replacen("<xdr:col>2</xdr:col>", "<xdr:col>3</xdr:col>", 1)
    );
}

#[test]
fn keeps_saving_ordinary_edits_to_a_charted_workbook() {
    let source = charted_package();
    let parsed = parse_workbook_with_package(&source).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);

    let edited = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    assert_eq!(
        part_bytes(&edited, "xl/charts/chart1.xml"),
        part_bytes(&source, "xl/charts/chart1.xml")
    );

    workbook.sheets.insert(1, xlsx_model::Sheet::new("Added"));
    let added = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), None, Some(1)],
        &vec![SharedStringCells::new(); 3],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    assert_eq!(parse_workbook(&added).unwrap().sheets.len(), 3);
}

#[test]
fn keeps_saving_ordinary_edits_with_an_unclaimed_chart_part() {
    let source = unclaimed_chart_package();
    let parsed = parse_workbook_with_package(&source).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);

    let edited = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &vec![SharedStringCells::new(); 2],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    assert_eq!(
        part_bytes(&edited, "xl/charts/chart1.xml"),
        part_bytes(&source, "xl/charts/chart1.xml")
    );

    workbook.sheets.push(xlsx_model::Sheet::new("Added"));
    let added = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        &parsed.package,
        &[Some(0), Some(1), None],
        &vec![SharedStringCells::new(); 3],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    assert_eq!(parse_workbook(&added).unwrap().sheets.len(), 3);
}

/// A drawing may bind the relationship namespace to any prefix; discovery
/// resolves expanded names, so the chart is still found.
#[test]
fn discovers_a_chart_through_an_alternate_relationship_prefix() {
    let mut parts = charted_package();
    let drawing = String::from_utf8(DRAWING.to_vec())
        .unwrap()
        .replace("xmlns:r=", "xmlns:rel=")
        .replace("r:id=", "rel:id=");
    set_part(&mut parts, "xl/drawings/drawing1.xml", drawing.as_bytes());
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(parsed.workbook.sheets[0].charts.len(), 1);
    assert_eq!(parsed.package.unpatchable_reference_part(), None);
}

/// A chartsheet carries a drawing too, and the charts it anchors move with the
/// cells they name just like a worksheet's.
#[test]
fn discovers_the_charts_a_chartsheet_anchors() {
    let parts = chartsheet_package();
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(parsed.workbook.sheets[1].charts.len(), 1);
    assert_eq!(
        parsed.workbook.sheets[1].charts[0].part,
        "xl/charts/chart1.xml"
    );
    assert_eq!(parsed.package.unpatchable_reference_part(), None);
}

/// Every chart part the package holds must be one the model covers. A ChartEx
/// part, a chart no sheet claims, an externally cached chart, a pivot chart and
/// a chart carrying `sqref` extension references are all refused instead.
#[test]
fn refuses_structural_edits_while_a_chart_part_is_not_covered() {
    let unreachable = {
        let mut parts = charted_package();
        parts.push((
            "xl/charts/chart2.xml".to_owned(),
            b"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>"
                .to_vec(),
        ));
        parts
    };
    let chart_ex = {
        let mut parts = charted_package();
        set_part(
            &mut parts,
            "xl/charts/chart1.xml",
            br#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data><cx:strDim><cx:f>Data!$A$2:$A$4</cx:f></cx:strDim></cx:data></cx:chartData></cx:chartSpace>"#,
        );
        parts
    };
    let filtered = {
        let mut parts = charted_package();
        let chart = String::from_utf8(CHART.to_vec()).unwrap().replace(
            "<c:f>Data!$A$2:$A$4</c:f>",
            r#"<c:f>Data!$A$2:$A$4</c:f><c:extLst><c:ext xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"><c15:fullRef><c15:sqref>Data!$A$2:$A$6</c15:sqref></c15:fullRef></c:ext></c:extLst>"#,
        );
        set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
        parts
    };
    let pivoted = {
        let mut parts = charted_package();
        let chart = String::from_utf8(CHART.to_vec()).unwrap().replace(
            "<c:chart>",
            "<c:pivotSource><c:name>[1]Data!PivotTable1</c:name></c:pivotSource><c:chart>",
        );
        set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
        parts
    };
    let external = {
        let mut parts = charted_package();
        let chart = String::from_utf8(CHART.to_vec()).unwrap().replace(
            "</c:chartSpace>",
            r#"<c:externalData r:id="rIdData"/></c:chartSpace>"#,
        );
        set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
        parts
    };

    for (label, parts) in [
        ("unreachable", unreachable),
        ("chartex", chart_ex),
        ("filtered", filtered),
        ("pivoted", pivoted),
        ("external", external),
    ] {
        let parsed = parse_workbook_with_package(&parts).unwrap();
        let refused = parsed
            .package
            .unpatchable_reference_part()
            .unwrap_or_else(|| panic!("{label} chart part must be refused"));
        assert!(refused.starts_with("xl/charts/"), "{label}: {refused}");
    }
}

/// OPC types a part by its `Override` or, failing that, by the `Default` for
/// its extension. A chart typed the second way, at a path nothing conventional
/// would find, must still be refused.
#[test]
fn refuses_a_chart_typed_by_a_default_extension_mapping() {
    let mut parts = charted_package();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="cxml" ContentType="application/vnd.ms-office.chartex+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#);
    parts.push((
        "xl/extras/plot1.cxml".to_owned(),
        br#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"/>"#
            .to_vec(),
    ));

    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(
        parsed.package.unpatchable_reference_part(),
        Some("xl/extras/plot1.cxml")
    );
}

/// Every part of an ordinary package resolves to `application/xml` through a
/// `Default`, so a chart type must not be the only thing discovery trusts.
#[test]
fn still_covers_a_conventional_chart_a_default_types_as_plain_xml() {
    let mut parts = charted_package();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>"#);
    parts.push((
        "xl/charts/chart2.xml".to_owned(),
        b"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>"
            .to_vec(),
    ));

    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(
        parsed.package.unpatchable_reference_part(),
        Some("xl/charts/chart2.xml")
    );
}

/// `charted_package` with the plotted values widened to an area no save can
/// rebuild a cache from, which is what leaves the chart part unmodelled while
/// its `c:f` references stay perfectly readable.
fn unrebuildable_chart_package(
    mut parts: Vec<(String, Vec<u8>)>,
    values: &str,
) -> Vec<(String, Vec<u8>)> {
    let chart = String::from_utf8(CHART.to_vec())
        .unwrap()
        .replace("Data!$B$2:$B$4", values);
    set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
    parts
}

/// A chart the model does not cover is still only as wide as what its `c:f`
/// name. The sheet it plots is fenced off to the far corner of those
/// references; every other sheet, and everything past that corner, is free.
#[test]
fn resolves_what_an_unmodelled_chart_references() {
    let parts = unrebuildable_chart_package(charted_package(), "Data!$A$2:$B$4");
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;

    assert_eq!(
        package.unpatchable_reference_part(),
        Some("xl/charts/chart1.xml")
    );
    assert_eq!(
        package.reference_naming_sheet("Data"),
        Some("xl/charts/chart1.xml")
    );
    assert_eq!(package.reference_naming_sheet("Report"), None);
    assert!(package.reference_moved_by_rows("Data", 3).is_some());
    assert_eq!(package.reference_moved_by_rows("Data", 4), None);
    assert!(package.reference_moved_by_cols("Data", 1).is_some());
    assert_eq!(package.reference_moved_by_cols("Data", 2), None);
    assert_eq!(package.reference_moved_by_rows("Report", 0), None);
}

/// The chart walk matches expanded names through shared code that resolves a
/// prefix at the first colon and compares the local name after the last, so a
/// qname carrying a second colon could be read as a `c:f`. A chart part holding
/// one is not read at all.
#[test]
fn refuses_a_chart_holding_a_name_resolution_cannot_be_applied_to() {
    for (label, chart) in [
        (
            "invalid reference element",
            String::from_utf8(CHART.to_vec()).unwrap().replace(
                "<c:f>Data!$B$2:$B$4</c:f>",
                "<c:junk:f>Data!$B$2:$B$4</c:junk:f>",
            ),
        ),
        (
            "invalid attribute name",
            String::from_utf8(CHART.to_vec())
                .unwrap()
                .replace(r#"<c:idx val="0"/>"#, r#"<c:idx c:junk:val="0"/>"#),
        ),
    ] {
        let mut parts = charted_package();
        set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
        let package = parse_workbook_with_package(&parts).unwrap().package;

        assert_eq!(
            package.unpatchable_reference_part(),
            Some("xl/charts/chart1.xml"),
            "{label}"
        );
        assert!(
            package.reference_moved_by_rows("Report", 999).is_some(),
            "{label} was read"
        );
    }
}

/// A `c:f` naming a sheet the workbook does not hold binds to nothing, so the
/// chart names everything rather than a range some later rename could capture.
#[test]
fn refuses_everything_for_a_chart_naming_a_sheet_the_workbook_lost() {
    let parts = unrebuildable_chart_package(charted_package(), "Gone!$A$2:$B$4");
    let parsed = parse_workbook_with_package(&parts).unwrap();

    assert!(parsed.package.reference_naming_sheet("Report").is_some());
    assert!(
        parsed
            .package
            .reference_moved_by_rows("Report", 999)
            .is_some()
    );
}

/// A chart part no sheet anchors is one this crate has not read the shape of —
/// it has no owner to resolve an unqualified reference against — so it keeps
/// the workbook-wide veto.
#[test]
fn refuses_everything_for_a_chart_no_sheet_claims() {
    let mut parts = charted_package();
    parts.push(("xl/charts/chart2.xml".to_owned(), CHART.to_vec()));
    let parsed = parse_workbook_with_package(&parts).unwrap();

    assert_eq!(
        parsed.package.reference_naming_sheet("Report"),
        Some("xl/charts/chart2.xml")
    );
    assert!(
        parsed
            .package
            .reference_moved_by_cols("Report", 999)
            .is_some()
    );
}

/// A chart reading another workbook (`[1]Report!…`, quoted or not) or
/// carrying series text as a literal names no sheet of this workbook through
/// those references; it is fenced off only from what it names here.
#[test]
fn an_external_area_or_a_literal_in_a_chart_names_no_sheet_here() {
    for values in ["[1]Report!$B$2:$B$4", "'[1]Report two'!$B$2:$B$4"] {
        let parts = unrebuildable_chart_package(charted_package(), values);
        let parsed = parse_workbook_with_package(&parts).unwrap();
        let package = &parsed.package;
        assert_eq!(
            package.unpatchable_reference_part(),
            Some("xl/charts/chart1.xml"),
            "{values}"
        );
        assert!(package.reference_naming_sheet("Data").is_some(), "{values}");
        assert_eq!(package.reference_naming_sheet("Report"), None, "{values}");
        assert_eq!(package.reference_naming_sheet("Nowhere"), None, "{values}");
    }

    let parts = unrebuildable_chart_package(charted_package(), "[1]Report!$B$2:$B$4");
    let chart = String::from_utf8(
        parts
            .iter()
            .find(|(name, _)| name == "xl/charts/chart1.xml")
            .unwrap()
            .1
            .clone(),
    )
    .unwrap()
    .replace("<c:f>Data!$B$1</c:f>", "<c:f>\"Series\"</c:f>");
    let mut parts = parts;
    set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert!(parsed.package.reference_naming_sheet("Data").is_some());
    assert_eq!(parsed.package.reference_naming_sheet("Report"), None);
}

/// The 2012 chart extensions' ranges, such as the full range behind a
/// filtered series, are references of their own: they fence off the sheet
/// they name, not every sheet. `Sheet!#REF!` names its sheet and no cell.
#[test]
fn extension_ranges_and_lost_areas_name_only_their_sheets() {
    let chart = String::from_utf8(CHART.to_vec()).unwrap().replace(
        "</c:ser>",
        r#"<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:fullRef><c15:sqref>Report!$C$1:$C$9</c15:sqref></c15:fullRef></c:ext></c:extLst></c:ser>"#,
    );
    let mut parts = charted_package();
    set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;
    assert_eq!(
        package.unpatchable_reference_part(),
        Some("xl/charts/chart1.xml")
    );
    assert!(package.reference_naming_sheet("Report").is_some());
    assert!(package.reference_naming_sheet("Data").is_some());
    assert_eq!(package.reference_naming_sheet("Nowhere"), None);
    assert!(package.reference_moved_by_rows("Report", 0).is_some());
    assert_eq!(package.reference_moved_by_rows("Report", 9), None);

    let parts = unrebuildable_chart_package(charted_package(), "Report!#REF!");
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert!(parsed.package.reference_naming_sheet("Report").is_some());
    assert_eq!(parsed.package.reference_naming_sheet("Nowhere"), None);
}

/// A pivot chart still names everything: its source is a pivot table, not a
/// range this crate reads.
#[test]
fn a_pivot_chart_still_names_everything() {
    let chart = String::from_utf8(CHART.to_vec()).unwrap().replace(
        "<c:chart>",
        "<c:pivotSource><c:name>[Book.xlsx]Report!PivotTable1</c:name><c:fmtId val=\"0\"/></c:pivotSource><c:chart>",
    );
    let mut parts = charted_package();
    set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert!(parsed.package.reference_naming_sheet("Nowhere").is_some());
}

/// When the package's own metadata cannot be trusted every part names
/// everything, and the refusal names a part where charts and pivots are
/// kept rather than the typing part or the workbook.
#[test]
fn an_untrusted_package_refuses_naming_a_chart_part() {
    let parts = charted_package()
        .into_iter()
        .filter(|(path, _)| path != "[Content_Types].xml")
        .collect::<Vec<_>>();
    let parsed = parse_workbook_with_package(&parts).expect("the workbook still opens");
    assert_eq!(
        parsed.package.reference_naming_sheet("Nowhere"),
        Some("xl/charts/chart1.xml")
    );
}

/// The chart plots `Data` but hangs off the chartsheet, so nothing it names
/// moves when that chartsheet goes. Dropping it is allowed, and the save takes
/// the chart's whole part graph with it rather than leaving it behind.
#[test]
fn allows_dropping_the_sheet_an_unmodelled_chart_hangs_off() {
    let mut parts = unrebuildable_chart_package(chartsheet_package(), "Data!$A$2:$B$4");
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#);
    parts.push((
        "_rels/.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdBook" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#.to_vec(),
    ));
    let parsed = parse_workbook_with_package(&parts).unwrap();
    let package = &parsed.package;

    assert_eq!(
        package.unpatchable_reference_part(),
        Some("xl/charts/chart1.xml")
    );
    assert_eq!(package.reference_naming_sheet("Chart"), None);
    assert_eq!(
        package.reference_naming_sheet("Data"),
        Some("xl/charts/chart1.xml")
    );

    let mut workbook = parsed.workbook.clone();
    workbook.sheets.remove(1);
    let saved = crate::serialize_workbook_with_package_and_origins_after_edits(
        &workbook,
        package,
        &[Some(0)],
        &[SharedStringCells::new()],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .expect("dropping the anchoring sheet strands nothing the chart names");
    assert!(
        !saved.iter().any(|(path, _)| path == "xl/charts/chart1.xml"),
        "the chart part must not outlive the sheet that anchored it"
    );
}

/// A cache is only patchable when the reference beside it is one this crate
/// can resolve. A defined name, a union, an external book and a two-
/// dimensional area all survive a structural edit unchanged, so their caches
/// would keep pre-edit values; the package is refused instead.
#[test]
fn refuses_a_cache_this_crate_could_not_rebuild() {
    for (label, formula) in [
        ("defined name", "SalesRange"),
        ("union", "(Data!$B$2:$B$4,Data!$D$2:$D$4)"),
        ("external book", "[1]Data!$B$2:$B$4"),
        ("two dimensional", "Data!$A$2:$B$4"),
        ("whole column", "Data!$B:$B"),
    ] {
        let mut parts = charted_package();
        let chart = String::from_utf8(CHART.to_vec())
            .unwrap()
            .replace("Data!$B$2:$B$4", formula);
        set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
        let parsed = parse_workbook_with_package(&parts).unwrap();
        assert_eq!(
            parsed.package.unpatchable_reference_part(),
            Some("xl/charts/chart1.xml"),
            "{label}"
        );
    }
}

#[test]
fn multi_level_caches_allow_only_bounded_direct_ranges() {
    for (formula, patchable) in [
        ("Data!$A$2:$A$4", true),
        ("Data!$A$2:$B$4", true),
        ("SalesRange", false),
        ("(Data!$A$2:$A$4,Data!$B$2:$B$4)", false),
        ("[1]Data!$A$2:$B$4", false),
        ("Data!$A$1:$B$32769", false),
    ] {
        let mut parts = charted_package();
        let chart = String::from_utf8(CHART.to_vec())
            .unwrap()
            .replace("strCache>", "multiLvlStrCache>")
            .replace("Data!$A$2:$A$4", formula);
        set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
        let parsed = parse_workbook_with_package(&parts).unwrap();
        assert_eq!(
            parsed.package.unpatchable_reference_part().is_none(),
            patchable,
            "{formula}"
        );
    }
}

/// A reference with no cache beside it carries nothing that could go stale,
/// so it does not have to be resolvable.
#[test]
fn accepts_a_reference_no_cache_depends_on() {
    let mut parts = charted_package();
    let chart = String::from_utf8(CHART.to_vec()).unwrap().replace(
        r#"<c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f><c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val>"#,
        r#"<c:val><c:numRef><c:f>SalesRange</c:f></c:numRef></c:val>"#,
    );
    set_part(&mut parts, "xl/charts/chart1.xml", chart.as_bytes());
    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(parsed.package.unpatchable_reference_part(), None);
}

/// OPC permits utf-8 and utf-16 alike. A utf-16 chart part must parse, and a
/// rewrite must come back in the encoding it was authored in.
#[test]
fn reads_and_rewrites_a_utf16_chart_part() {
    let text = String::from_utf8(CHART.to_vec()).unwrap();
    for (label, big_endian, bom) in [
        ("le+bom", false, true),
        ("be+bom", true, true),
        ("le", false, false),
        ("be", true, false),
    ] {
        let encoded = encode_utf16(&text, big_endian, bom);
        let mut parts = charted_package();
        set_part(&mut parts, "xl/charts/chart1.xml", &encoded);
        let parsed = parse_workbook_with_package(&parts).unwrap();
        let charts = &parsed.workbook.sheets[0].charts;
        assert_eq!(charts.len(), 1, "{label}");
        assert_eq!(charts[0].refs.len(), 3, "{label}");
        assert_eq!(parsed.package.unpatchable_reference_part(), None, "{label}");

        let mut refs = charts[0].refs.clone();
        refs[1].formula = "Data!$A$2:$A$5".to_owned();
        let utf8 = patch_refs(CHART, &refs).unwrap();
        assert_eq!(
            patch_refs(&encoded, &refs).unwrap(),
            encode_utf16(std::str::from_utf8(&utf8).unwrap(), big_endian, bom),
            "{label}"
        );
        assert!(
            crate::chart_space(&encoded, &Default::default()).is_some(),
            "{label}"
        );
    }
}

/// A part whose declaration names an encoding we cannot write back is refused
/// rather than reinterpreted as utf-8.
#[test]
fn refuses_a_part_declaring_a_foreign_encoding() {
    let source = br#"<?xml version="1.0" encoding="windows-1252"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#;
    assert!(matches!(
        patch_refs(source, &[]).unwrap_err(),
        ParseError::Malformed(message) if message.contains("windows-1252")
    ));
}

/// Patch a chart part against a workbook holding the sheet its references name.
fn patch_refs(part: &[u8], refs: &[xlsx_model::ChartRef]) -> Result<Vec<u8>, ParseError> {
    let workbook = parse_workbook(&charted_package()).unwrap();
    crate::chart::patch_chart_refs(part, "xl/charts/chart1.xml", refs, &workbook, "Data")
}

fn encode_utf16(text: &str, big_endian: bool, bom: bool) -> Vec<u8> {
    let mut out = Vec::new();
    if bom {
        out.extend_from_slice(if big_endian { b"\xFE\xFF" } else { b"\xFF\xFE" });
    }
    for unit in text.encode_utf16() {
        out.extend_from_slice(&if big_endian {
            unit.to_be_bytes()
        } else {
            unit.to_le_bytes()
        });
    }
    out
}

/// The conforming package metadata the narrowing path requires before it will
/// read a package's typing or relationships at all.
const CONFORMING_TYPES: &[u8] = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;

fn set_or_push_part(parts: &mut Vec<(String, Vec<u8>)>, path: &str, bytes: &[u8]) {
    match parts.iter_mut().find(|(name, _)| name == path) {
        Some(slot) => slot.1 = bytes.to_vec(),
        None => parts.push((path.to_owned(), bytes.to_vec())),
    }
}

fn set_part(parts: &mut [(String, Vec<u8>)], path: &str, bytes: &[u8]) {
    let slot = parts
        .iter_mut()
        .find(|(name, _)| name == path)
        .unwrap_or_else(|| panic!("{path} is not in the package"));
    slot.1 = bytes.to_vec();
}

/// A package whose second sheet is a chartsheet anchoring the chart.
fn chartsheet_package() -> Vec<(String, Vec<u8>)> {
    let mut parts = package(r#"<sheetData/>"#, &[], false);
    parts[0] = (
        "xl/workbook.xml".to_owned(),
        br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Chart" sheetId="2" r:id="rId2"/></sheets></workbook>"#.to_vec(),
    );
    parts[1] = (
        "xl/_rels/workbook.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>"#.to_vec(),
    );
    parts.extend([
        (
            "xl/chartsheets/sheet1.xml".to_owned(),
            br#"<chartsheet><drawing r:id="rIdDrawing"/></chartsheet>"#.to_vec(),
        ),
        (
            "xl/chartsheets/_rels/sheet1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/drawings/drawing1.xml".to_owned(), DRAWING.to_vec()),
        (
            "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#.to_vec(),
        ),
        ("xl/charts/chart1.xml".to_owned(), CHART.to_vec()),
    ]);
    set_or_push_part(&mut parts, "[Content_Types].xml", CONFORMING_TYPES);
    parts
}

/// Dropping a charted sheet must take its whole part graph with it, so deleted
/// user data is not still recoverable from the saved package.
#[test]
fn dropping_a_charted_sheet_prunes_its_unreachable_parts() {
    let mut parts = charted_package();
    set_or_push_part(&mut parts, "[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#);
    parts.push((
        "_rels/.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdBook" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#.to_vec(),
    ));
    parts[1] = (
        "xl/_rels/workbook.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#.to_vec(),
    );

    let parsed = parse_workbook_with_package(&parts).unwrap();
    assert_eq!(parsed.workbook.sheets[0].charts.len(), 1);
    let mut dropped = parsed.workbook.clone();
    dropped.sheets.remove(0);

    let saved = crate::serialize_workbook_with_package_and_origins_after_edits(
        &dropped,
        &parsed.package,
        &[Some(1)],
        &vec![SharedStringCells::new(); 1],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .unwrap();
    let names = saved
        .iter()
        .map(|(path, _)| path.as_str())
        .collect::<Vec<_>>();
    for orphan in [
        "xl/worksheets/sheet1.xml",
        "xl/drawings/drawing1.xml",
        "xl/drawings/_rels/drawing1.xml.rels",
        "xl/charts/chart1.xml",
    ] {
        assert!(!names.contains(&orphan), "{orphan} is still in {names:?}");
    }
    let content_types = String::from_utf8(part_bytes(&saved, "[Content_Types].xml")).unwrap();
    assert!(!content_types.contains("chart1.xml"), "{content_types}");
    assert!(names.contains(&"xl/worksheets/sheet2.xml"), "{names:?}");
}

/// Reordering, dropping and renaming sheets no longer trips the guard now that
/// chart references are modelled.
#[test]
fn saves_sheet_moves_on_a_charted_workbook() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut workbook = parsed.workbook.clone();
    edit_a1(&mut workbook, 1.0);
    let provenance = vec![SharedStringCells::new(); 2];

    for origins in [[Some(1), Some(0)], [Some(0), Some(1)]] {
        let mut moved = workbook.clone();
        if origins[0] == Some(1) {
            moved.sheets.swap(0, 1);
        }
        crate::serialize_workbook_with_package_and_origins_after_edits(
            &moved,
            &parsed.package,
            &origins,
            &provenance,
            SaveEdits {
                changed: true,
                moved_references: false,
            },
        )
        .expect("reordering a charted workbook saves");
    }

    let mut renamed = workbook.clone();
    renamed.sheets[0].name = "Renamed".to_owned();
    crate::serialize_workbook_with_package_and_origins_after_edits(
        &renamed,
        &parsed.package,
        &[Some(0), Some(1)],
        &provenance,
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .expect("renaming a charted workbook saves");

    let mut dropped = workbook.clone();
    dropped.sheets.pop();
    crate::serialize_workbook_with_package_and_origins_after_edits(
        &dropped,
        &parsed.package,
        &[Some(0)],
        &vec![SharedStringCells::new(); 1],
        SaveEdits {
            changed: true,
            moved_references: false,
        },
    )
    .expect("dropping a sheet from a charted workbook saves");
}

/// Chart XML is untrusted input reaching wasm, so the tree builder must bound
/// or reject it rather than recurse or allocate without a ceiling.
#[test]
fn hostile_chart_markup_is_refused_not_survived() {
    let deep = format!(
        "<c:chartSpace xmlns:c=\"c\">{}{}</c:chartSpace>",
        "<x>".repeat(crate::MAX_DEPTH + 2),
        "</x>".repeat(crate::MAX_DEPTH + 2)
    );
    assert_eq!(
        patch_refs(deep.as_bytes(), &[]).unwrap_err(),
        ParseError::DepthExceeded
    );

    let self_closing = format!(
        "<c:chartSpace xmlns:c=\"c\">{}<x/>{}</c:chartSpace>",
        "<x>".repeat(crate::MAX_DEPTH - 1),
        "</x>".repeat(crate::MAX_DEPTH - 1)
    );
    assert_eq!(
        patch_refs(self_closing.as_bytes(), &[]).unwrap_err(),
        ParseError::DepthExceeded
    );

    let doctype = br#"<!DOCTYPE c:chartSpace [<!ENTITY x "boom">]><c:chartSpace xmlns:c="c"/>"#;
    assert!(matches!(
        patch_refs(doctype, &[]).unwrap_err(),
        ParseError::Malformed(_)
    ));

    let unclosed = br#"<c:chartSpace xmlns:c="c"><c:chart>"#;
    assert!(matches!(
        patch_refs(unclosed, &[]).unwrap_err(),
        ParseError::Malformed(_)
    ));

    assert!(crate::chart_space(b"<c:chartSpace xmlns:c=\"c\"/>", &Default::default()).is_none());
    assert!(crate::chart_space(b"not xml at all", &Default::default()).is_none());
}

#[test]
fn three_d_depth_axes_drop_and_surfaces_stay_refused() {
    let part = |plot: &str, ids: &str, extra_axis: &str| {
        format!(
            concat!(
                r#"<c:chartSpace xmlns:c="c"><c:chart><c:plotArea><c:{plot}><c:barDir val="col"/><c:grouping val="stacked"/>"#,
                r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1:$A$2</c:f>"#,
                r#"<c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache>"#,
                r#"</c:numRef></c:val></c:ser>{ids}</c:{plot}>"#,
                r#"<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>{extra_axis}"#,
                r#"</c:plotArea></c:chart></c:chartSpace>"#,
            ),
            plot = plot,
            ids = ids,
            extra_axis = extra_axis,
        )
    };
    let axis_ids = |xml: String| {
        crate::chart_space(xml.as_bytes(), &Default::default())
            .expect("chart")
            .plot_groups[0]
            .axis_ids
            .clone()
    };
    let three = r#"<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/>"#;
    assert_eq!(axis_ids(part("bar3DChart", three, "")), ["1", "2"]);
    assert_eq!(
        axis_ids(part(
            "bar3DChart",
            three,
            r#"<c:serAx><c:axId val="3"/><c:crossAx val="2"/></c:serAx>"#
        )),
        ["1", "2"]
    );
    let to_value = r#"<c:axId val="1"/><c:axId val="2"/><c:axId val="2"/>"#;
    assert_eq!(axis_ids(part("bar3DChart", to_value, "")), ["1", "2", "2"]);
    let padded = r#"<c:axId val="1"/><c:axId val="2"/><c:axId val="002"/>"#;
    assert_eq!(axis_ids(part("bar3DChart", padded, "")), ["1", "2", "002"]);
    assert_eq!(axis_ids(part("barChart", three, "")), ["1", "2", "3"]);
    assert!(
        crate::chart_space(
            part("surface3DChart", three, "").as_bytes(),
            &Default::default()
        )
        .is_none()
    );
}

#[test]
fn three_d_charts_read_as_their_flat_families() {
    for (flat_plot, deep_plot) in [
        ("barChart", "bar3DChart"),
        ("pieChart", "pie3DChart"),
        ("lineChart", "line3DChart"),
        ("areaChart", "area3DChart"),
    ] {
        let part = |plot: &str, view: &str| {
            format!(
                concat!(
                    r#"<c:chartSpace xmlns:c="c"><c:chart>{view}<c:plotArea><c:{plot}>"#,
                    r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1:$A$2</c:f>"#,
                    r#"<c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache>"#,
                    r#"</c:numRef></c:val></c:ser></c:{plot}></c:plotArea></c:chart></c:chartSpace>"#,
                ),
                plot = plot,
                view = view,
            )
        };
        let flat = crate::chart_space(part(flat_plot, "").as_bytes(), &Default::default())
            .expect("flat chart");
        let mut deep = crate::chart_space(
            part(
                deep_plot,
                r#"<c:view3D><c:rotX val="15"/><c:rotY val="20"/></c:view3D>"#,
            )
            .as_bytes(),
            &Default::default(),
        )
        .expect("3-D chart");
        if deep_plot == "pie3DChart" {
            let group = &mut deep.plot_groups[0];
            assert_eq!(group.pie_tilt.take(), Some(15.0));
            assert_eq!(group.first_slice_angle.take(), Some(20.0));
        }
        assert_eq!(deep, flat, "{deep_plot}");
    }
}

#[test]
fn a_three_d_pie_without_an_elevation_has_the_one_of_office() {
    for (view, tilt) in [
        ("", 15.0),
        (r#"<c:view3D><c:perspective val="30"/></c:view3D>"#, 15.0),
        (r#"<c:view3D><c:rotX val="40"/></c:view3D>"#, 40.0),
        (
            r#"<c:extLst><c:ext><c:view3D><c:rotX val="70"/></c:view3D></c:ext></c:extLst>"#,
            15.0,
        ),
    ] {
        let part = format!(
            concat!(
                r#"<c:chartSpace xmlns:c="c"><c:chart>{view}<c:plotArea><c:pie3DChart>"#,
                r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>S!$A$1</c:f>"#,
                r#"<c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache>"#,
                r#"</c:numRef></c:val></c:ser></c:pie3DChart></c:plotArea></c:chart></c:chartSpace>"#,
            ),
            view = view,
        );
        let space = crate::chart_space(part.as_bytes(), &Default::default()).expect("3-D pie");
        assert_eq!(space.plot_groups[0].pie_tilt, Some(tilt), "{view}");
        assert_eq!(space.plot_groups[0].first_slice_angle, None);
    }
}

/// Every text a one-series chart over 3750 and 33750, cached as `"$"#,##0`,
/// draws.
fn chart_texts(plot: &str, labels: &str, value_axis: &str) -> Vec<String> {
    let part = format!(
        concat!(
            r#"<c:chartSpace xmlns:c="c"><c:chart><c:plotArea><c:{plot}><c:ser><c:idx val="0"/><c:order val="0"/>{labels}"#,
            r#"<c:cat><c:strRef><c:f>S!$A$1:$A$2</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat>"#,
            r##"<c:val><c:numRef><c:f>S!$B$1:$B$2</c:f><c:numCache><c:formatCode>"$"#,##0</c:formatCode><c:ptCount val="2"/>"##,
            r#"<c:pt idx="0"><c:v>3750</c:v></c:pt><c:pt idx="1"><c:v>33750</c:v></c:pt></c:numCache></c:numRef></c:val>"#,
            r#"</c:ser><c:axId val="1"/><c:axId val="2"/></c:{plot}>"#,
            r#"<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/>{value_axis}<c:crossAx val="1"/></c:valAx>"#,
            r#"</c:plotArea></c:chart></c:chartSpace>"#,
        ),
        plot = plot,
        labels = labels,
        value_axis = value_axis,
    );
    part_texts(&part)
}

/// Every text a bar chart over 0.123 and 0.8 draws, its cache carrying
/// `cache_format` (a `c:formatCode`, or nothing).
fn fraction_texts(labels: &str, cache_format: &str) -> Vec<String> {
    part_texts(&format!(
        concat!(
            r#"<c:chartSpace xmlns:c="c"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/>{labels}"#,
            r#"<c:cat><c:strRef><c:f>S!$A$1:$A$2</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat>"#,
            r#"<c:val><c:numRef><c:f>S!$B$1:$B$2</c:f><c:numCache>{cache_format}<c:ptCount val="2"/>"#,
            r#"<c:pt idx="0"><c:v>0.123</c:v></c:pt><c:pt idx="1"><c:v>0.8</c:v></c:pt></c:numCache></c:numRef></c:val>"#,
            r#"</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>"#,
            r#"<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>"#,
            r#"</c:plotArea></c:chart></c:chartSpace>"#,
        ),
        labels = labels,
        cache_format = cache_format,
    ))
}

/// Every text a chart part draws, through the xlsx chart parser.
fn part_texts(part: &str) -> Vec<String> {
    let space = crate::chart_space(part.as_bytes(), &Default::default()).expect("chart");
    let rect = ooxml_drawingml::chart::PlotRect {
        x: 0.0,
        y: 0.0,
        w: 400.0,
        h: 300.0,
    };
    ooxml_drawingml::chart::plot_chart(&ooxml_drawingml::chart::PlotChart::from(&space), rect)
        .into_iter()
        .filter_map(|op| match op {
            ooxml_drawingml::chart::PlotOp::Text { text, .. } => Some(text),
            _ => None,
        })
        .collect()
}

#[test]
fn source_linked_labels_and_value_axes_read_the_cached_cell_format() {
    let linked = r#"<c:numFmt formatCode="General" sourceLinked="1"/>"#;
    let texts = chart_texts(
        "barChart",
        &format!(r#"<c:dLbls>{linked}<c:showVal val="1"/></c:dLbls>"#),
        linked,
    );
    assert!(texts.contains(&"$3,750".to_owned()), "{texts:?}");
    assert!(texts.contains(&"$33,750".to_owned()), "{texts:?}");
    assert!(texts.contains(&"$40,000".to_owned()), "{texts:?}");
}

#[test]
fn an_unlinked_label_number_format_wins_over_the_cached_cell_format() {
    let texts = chart_texts(
        "barChart",
        r#"<c:dLbls><c:numFmt formatCode="0.0" sourceLinked="0"/><c:showVal val="1"/></c:dLbls>"#,
        r#"<c:numFmt formatCode="General" sourceLinked="1"/>"#,
    );
    assert!(texts.contains(&"3750.0".to_owned()), "{texts:?}");
    assert!(texts.contains(&"33750.0".to_owned()), "{texts:?}");
    assert!(texts.contains(&"$40,000".to_owned()), "{texts:?}");
    assert!(!texts.contains(&"$3,750".to_owned()), "{texts:?}");
}

#[test]
fn a_linked_label_without_a_cached_format_keeps_its_own_code() {
    let texts = fraction_texts(
        r#"<c:dLbls><c:numFmt formatCode="0.00%" sourceLinked="1"/><c:showVal val="1"/></c:dLbls>"#,
        "",
    );
    assert!(texts.contains(&"12.30%".to_owned()), "{texts:?}");
    assert!(texts.contains(&"80.00%".to_owned()), "{texts:?}");
}

#[test]
fn a_linked_point_label_reads_the_cache_not_its_unlinked_parent() {
    let texts = fraction_texts(
        concat!(
            r#"<c:dLbls><c:dLbl><c:idx val="0"/><c:numFmt formatCode="General" sourceLinked="1"/><c:showVal val="1"/></c:dLbl>"#,
            r#"<c:numFmt formatCode="[$$-409]#,##0" sourceLinked="0"/><c:showVal val="1"/></c:dLbls>"#,
        ),
        "<c:formatCode>0%</c:formatCode>",
    );
    assert!(texts.contains(&"12%".to_owned()), "{texts:?}");
    assert!(texts.contains(&"$1".to_owned()), "{texts:?}");
    assert!(!texts.contains(&"$0".to_owned()), "{texts:?}");
}

#[test]
fn a_scatter_y_axis_linked_to_its_cells_reads_the_y_cache_format() {
    let texts = part_texts(concat!(
        r#"<c:chartSpace xmlns:c="c"><c:chart><c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/>"#,
        r#"<c:xVal><c:numRef><c:f>S!$A$1:$A$2</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:xVal>"#,
        r#"<c:yVal><c:numRef><c:f>S!$B$1:$B$2</c:f><c:numCache><c:formatCode>[$$-409]#,##0</c:formatCode><c:ptCount val="2"/>"#,
        r#"<c:pt idx="0"><c:v>3750</c:v></c:pt><c:pt idx="1"><c:v>33750</c:v></c:pt></c:numCache></c:numRef></c:yVal>"#,
        r#"</c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart>"#,
        r#"<c:valAx><c:axId val="1"/><c:axPos val="b"/><c:numFmt formatCode="0.0" sourceLinked="1"/><c:crossAx val="2"/></c:valAx>"#,
        r#"<c:valAx><c:axId val="2"/><c:axPos val="l"/><c:numFmt formatCode="0.0" sourceLinked="1"/><c:crossAx val="1"/></c:valAx>"#,
        r#"</c:plotArea></c:chart></c:chartSpace>"#,
    ));
    assert!(
        texts
            .iter()
            .any(|text| text.starts_with('$') && text.contains(',')),
        "{texts:?}"
    );
    // The x axis plots `c:xVal`, which caches no format, so it keeps its own.
    assert!(
        texts.iter().any(|text| text == "1.0" || text == "2.0"),
        "{texts:?}"
    );
}

#[test]
fn a_pie_share_reads_an_unlinked_label_code_but_not_the_cached_one() {
    let share = |source_linked: &str| {
        chart_texts(
            "pieChart",
            &format!(
                r##"<c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="{source_linked}"/><c:showVal val="0"/><c:showPercent val="1"/></c:dLbls>"##
            ),
            "",
        )
    };
    let unlinked = share("0");
    assert!(unlinked.contains(&"0".to_owned()), "{unlinked:?}");
    assert!(unlinked.contains(&"1".to_owned()), "{unlinked:?}");
    let linked = share("1");
    assert!(linked.contains(&"10%".to_owned()), "{linked:?}");
    assert!(linked.contains(&"90%".to_owned()), "{linked:?}");
    assert!(!linked.contains(&"$0".to_owned()), "{linked:?}");
}

#[test]
fn a_pie_percent_label_reads_its_own_number_format() {
    let texts = chart_texts(
        "pieChart",
        r#"<c:dLbls><c:numFmt formatCode="0.0%" sourceLinked="0"/><c:showVal val="0"/><c:showPercent val="1"/></c:dLbls>"#,
        "",
    );
    assert!(texts.contains(&"10.0%".to_owned()), "{texts:?}");
    assert!(texts.contains(&"90.0%".to_owned()), "{texts:?}");
}

/// A reference carrying markup-significant characters must come back escaped,
/// so a rewrite can never reshape the part.
#[test]
fn a_rewritten_reference_is_escaped_into_the_part() {
    let source = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>Data!$A$1</c:f></c:chartSpace>"#;
    let patched = patch_refs(
        source,
        &[xlsx_model::ChartRef {
            kind: xlsx_model::ChartRefKind::Values,
            formula: "'A<B&C'!$A$1".to_owned(),
        }],
    )
    .unwrap();
    assert_eq!(
        String::from_utf8(patched).unwrap(),
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>&apos;A&lt;B&amp;C&apos;!$A$1</c:f></c:chartSpace>"#
            .replace("&apos;", "'")
    );
}

/// The patcher addresses `c:f` by document order, so a part that no longer
/// holds the same references is refused rather than rewritten into the wrong
/// slots.
#[test]
fn refuses_to_patch_a_chart_part_that_no_longer_matches() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut refs = parsed.workbook.sheets[0].charts[0].refs.clone();
    refs.pop();
    let error = patch_refs(CHART, &refs).unwrap_err();
    assert!(
        matches!(&error, ParseError::UnsupportedEdit(message)
            if message.contains("holds 3 references but the model carries 2")),
        "{error:?}"
    );
}

/// A workbook holding the cells [`CHART`] and [`imported_chart`] reference.
fn imported_source() -> Workbook {
    let mut sheet = xlsx_model::Sheet::new("Data");
    for (a1, text) in [("B1", "Live name"), ("A2", "Spring"), ("A3", "Summer")] {
        sheet.set_cell(
            CellRef::parse_a1(a1).unwrap(),
            Cell {
                value: CellValue::Text {
                    value: text.to_owned(),
                },
                ..Cell::default()
            },
        );
    }
    for (a1, value) in [("B2", 100.0), ("B3", 200.0)] {
        sheet.set_cell(
            CellRef::parse_a1(a1).unwrap(),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    }
}

/// One imported `c:ser` whose category and value references are the caller's,
/// with caches that disagree with the cells so a refresh is visible.
fn imported_chart(categories: &str, values: &str) -> Vec<u8> {
    format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:cat><c:strRef><c:f>{categories}</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Stale one</c:v></c:pt><c:pt idx="1"><c:v>Stale two</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>{values}</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
    )
    .into_bytes()
}

fn imported_series(part: &[u8], workbook: &Workbook) -> ooxml_drawingml::chart::ChartSeries {
    crate::chart::preserved_chart_space(part, workbook, "Data", &workbook.styles.theme)
        .unwrap()
        .plot_groups[0]
        .series[0]
        .clone()
}

fn range_chart(other_series: &str, extra: &str) -> String {
    format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart><c:plotArea><c:barChart><c:barDir val="col"/>
        <c:ser><c:idx val="0"/><c:order val="0"/>
        <c:cat><c:numRef><c:f>'Data'!$A$2:$A$3</c:f></c:numRef></c:cat>
        <c:val><c:numRef><c:f>'Data'!$B$2:$B$3</c:f></c:numRef></c:val>
        </c:ser>{other_series}</c:barChart></c:plotArea></c:chart>{extra}</c:chartSpace>"#
    )
}

#[test]
fn openpyxl_ranges_draw_without_caches() {
    use ooxml_drawingml::chart::{PlotChart, PlotRect, plot_chart};

    let workbook = imported_source();
    let theme = &workbook.styles.theme;
    let xml = range_chart("", "")
        .replace("xmlns:c", "xmlns")
        .replace("c:", "");
    let part = xml.as_bytes();
    let space = crate::preserved_chart_space(part, &workbook, "Data", theme).unwrap();
    let series = &space.plot_groups[0].series[0];
    assert_eq!(series.categories, ["Spring", "Summer"]);
    assert_eq!(series.values, [100.0, 200.0]);
    let rect = PlotRect {
        x: 0.0,
        y: 0.0,
        w: 400.0,
        h: 300.0,
    };
    let cached = imported_chart("Data!A2:A3", "Data!B2:B3");
    let expected = crate::preserved_chart_space(&cached, &workbook, "Data", theme).unwrap();
    assert_eq!(
        plot_chart(&PlotChart::from(&space), rect),
        plot_chart(&PlotChart::from(&expected), rect)
    );
    assert_eq!(
        crate::edited_chart_space(part, &workbook, "Data", theme).unwrap(),
        space
    );
}

#[test]
fn shared_categories_keep_their_cached_labels() {
    let xml = range_chart(
        r#"<c:ser><c:idx val="1"/><c:order val="1"/>
        <c:cat><c:strRef><c:f>'Data'!$A$2:$A$3</c:f><c:strCache>
        <c:pt idx="0"><c:v>Old</c:v></c:pt></c:strCache></c:strRef></c:cat>
        <c:val><c:numRef><c:f>'Data'!$B$2:$B$3</c:f><c:numCache>
        <c:pt idx="0"><c:v>7</c:v></c:pt><c:extLst/></c:numCache></c:numRef></c:val></c:ser>"#,
        "",
    );
    let workbook = imported_source();
    let theme = &workbook.styles.theme;
    let space = crate::preserved_chart_space(xml.as_bytes(), &workbook, "Data", theme).unwrap();
    assert_eq!(space, crate::chart_space(xml.as_bytes(), theme).unwrap());
    let series = &space.plot_groups[0].series;
    assert!(series[0].categories.is_empty());
    assert!(series[0].values.is_empty());
    assert_eq!(series[1].categories, ["Old"]);
    assert_eq!(series[1].values, [7.0]);
}

#[test]
fn extension_caches_and_literals_block_generation() {
    for tag in [
        "numCache",
        "strCache",
        "multiLvlStrCache",
        "numLit",
        "strLit",
    ] {
        let extra = format!("<c:extLst><c:ext><c:{tag}/></c:ext></c:extLst>");
        let series = imported_series(range_chart("", &extra).as_bytes(), &imported_source());
        assert!(series.categories.is_empty(), "{tag}");
        assert!(series.values.is_empty(), "{tag}");
    }
}

#[test]
fn extension_cache_and_literal_suffixes_block_generation() {
    for tag in ["dlblRangeCache", "vendorLit"] {
        let extra = format!(
            r#"<c:extLst><c:ext xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">
            <c15:{tag}/></c:ext></c:extLst>"#
        );
        let xml = range_chart("", &extra);
        let part = xml.as_bytes();
        let workbook = imported_source();
        let theme = &workbook.styles.theme;
        let authored = crate::chart_space(part, theme).unwrap();
        assert!(authored.plot_groups[0].series[0].values.is_empty());
        assert_eq!(
            crate::preserved_chart_space(part, &workbook, "Data", theme).unwrap(),
            authored
        );
        assert_eq!(
            crate::edited_chart_space(part, &workbook, "Data", theme).unwrap(),
            authored
        );
    }
}

#[test]
fn oversized_generated_caches_leave_the_whole_chart_unchanged() {
    let mut workbook = imported_source();
    let label = "&".repeat(crate::MAX_TREE_BYTES / 128 / 2 / "&amp;".len());
    for row in [1, 2] {
        workbook.sheets[0].set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Text {
                    value: label.clone(),
                },
                ..Cell::default()
            },
        );
    }
    let series = r#"<c:ser>
        <c:cat><c:strRef><c:f>Data!A2:A3</c:f></c:strRef></c:cat>
        <c:val><c:numRef><c:f>Data!B2:B3</c:f></c:numRef></c:val></c:ser>"#;
    let xml = range_chart(&series.repeat(127), "");
    let part = xml.as_bytes();
    let plan = crate::ChartRefreshPlan::new(part);
    let refresh = plan.refresh(&workbook, "Data");
    let no_edits = plan.refresh(&Workbook::default(), "Data");
    assert!(refresh == no_edits);
    let theme = &workbook.styles.theme;
    assert_eq!(
        plan.chart_space(&refresh, part, theme),
        crate::chart_space(part, theme)
    );
}

#[test]
fn a_vendor_string_cache_blocks_generation_in_render_and_preview() {
    let part = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:x="urn:vendor">
        <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/>
        <c:cat><c:strRef><c:f>Data!A2:A3</c:f><c:extLst><c:ext><x:strCache>
        <x:pt idx="0"><x:v>Old one</x:v></x:pt><x:pt idx="1"><x:v>Old two</x:v></x:pt>
        </x:strCache></c:ext></c:extLst></c:strRef></c:cat>
        <c:val><c:numRef><c:f>Data!B2:B3</c:f></c:numRef></c:val>
        </c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let workbook = imported_source();
    let theme = &workbook.styles.theme;
    let authored = crate::chart_space(part, theme).unwrap();
    let series = &authored.plot_groups[0].series[0];
    assert_eq!(series.categories, ["Old one", "Old two"]);
    assert!(series.values.is_empty());
    assert_eq!(
        crate::preserved_chart_space(part, &workbook, "Data", theme).unwrap(),
        authored
    );
    assert_eq!(
        crate::edited_chart_space(part, &workbook, "Data", theme).unwrap(),
        authored
    );
}

#[test]
fn nested_series_do_not_supply_points() {
    let nested = r#"<c:extLst><c:ext><c:ser><c:val><c:numRef><c:f>Data!B2:B3</c:f>
        </c:numRef></c:val></c:ser></c:ext></c:extLst>"#;
    let chart = range_chart("", "");
    let values = "<c:numRef><c:f>'Data'!$B$2:$B$3</c:f></c:numRef>";
    let xml = chart.replace(values, nested);
    let series = imported_series(xml.as_bytes(), &imported_source());
    assert_eq!(series.categories, ["Spring", "Summer"]);
    assert!(series.values.is_empty());

    let literal = format!(r#"<c:numLit><c:pt idx="0"><c:v>7</c:v></c:pt>{nested}</c:numLit>"#);
    let xml = chart.replace(values, &literal);
    let series = imported_series(xml.as_bytes(), &imported_source());
    assert!(series.categories.is_empty());
    assert_eq!(series.values, [7.0]);
}

#[test]
fn a_chart_space_cache_refreshes_on_save() {
    let chart = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:f>Data!B2</c:f><c:numCache><c:pt idx="0"><c:v>7</c:v></c:pt></c:numCache>
        </c:chartSpace>"#;
    let mut source = charted_package();
    set_part(&mut source, "xl/charts/chart1.xml", chart);
    let parsed = parse_workbook_with_package(&source).unwrap();
    let mut workbook = parsed.workbook.clone();
    workbook.sheets[0].set_cell(
        CellRef::new(1, 1),
        Cell {
            value: CellValue::Number { value: 42.0 },
            ..Cell::default()
        },
    );
    let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
    let written = part_bytes(&saved, "xl/charts/chart1.xml");
    let expected = std::str::from_utf8(chart).unwrap().replace(
        r#"<c:pt idx="0"><c:v>7</c:v>"#,
        r#"<c:ptCount val="1"/><c:pt idx="0"><c:v>42</c:v>"#,
    );
    assert_eq!(written, expected.as_bytes());
}

#[test]
fn fully_cached_series_refresh_without_rewriting_the_source() {
    let part = imported_chart("Data!A2:A3", "Data!B2:B3");
    let workbook = imported_source();
    let series = imported_series(&part, &workbook);
    assert_eq!(series.categories, ["Spring", "Summer"]);
    assert_eq!(series.values, [100.0, 200.0]);
    let mut source = charted_package();
    set_part(&mut source, "xl/charts/chart1.xml", &part);
    let parsed = parse_workbook_with_package(&source).unwrap();
    let saved = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
    assert_eq!(part_bytes(&saved, "xl/charts/chart1.xml"), part);
}

/// An imported chart replayed the cache the file was saved with, so a cell
/// edit never reached it. Every reference this crate can resolve now comes
/// from the grid instead.
#[test]
fn an_imported_chart_projects_the_cells_its_references_name() {
    let series = imported_series(
        &imported_chart("Data!$A$2:$A$3", "Data!$B$2:$B$3"),
        &imported_source(),
    );
    assert_eq!(series.values, vec![100.0, 200.0]);
    assert_eq!(
        series.categories,
        vec!["Spring".to_owned(), "Summer".to_owned()]
    );
}

/// A series is the unit a renderer pairs values and categories within, so it
/// is the unit a projection accepts or declines whole. Refreshing resolvable
/// categories over authored values would draw live labels against numbers they
/// never belonged to.
#[test]
fn one_unresolvable_reference_declines_its_whole_series() {
    let series = imported_series(
        &imported_chart("Data!$A$2:$A$3", "Revenues"),
        &imported_source(),
    );
    assert_eq!(series.values, vec![1.0, 2.0]);
    assert_eq!(
        series.categories,
        vec!["Stale one".to_owned(), "Stale two".to_owned()]
    );
}

/// Every reference form this crate cannot resolve keeps the values the file
/// was authored with, because a wrong number is worse than a stale one.
#[test]
fn an_imported_chart_keeps_a_cache_it_cannot_resolve() {
    let workbook = imported_source();
    for (values, reason) in [
        ("(Data!$B$2,Data!$B$3)", "a union"),
        ("Revenues", "a defined name"),
        ("[1]Data!$B$2:$B$3", "an external book"),
        ("Data!$A$2:$B$3", "a two-dimensional area"),
        ("Elsewhere!$B$2:$B$3", "a sheet this workbook does not hold"),
        ("Data!$D$2:$D$3", "cells the grid reads as empty"),
    ] {
        let series = imported_series(&imported_chart("Data!$A$2:$A$3", values), &workbook);
        assert_eq!(series.values, vec![1.0, 2.0], "{reason}");
    }
}

/// A part whose reference vocabulary is not the one this crate reads declines
/// live projection whole: the references beside a pivot, external or filtered
/// source do not mean what a plain `c:f` means.
#[test]
fn a_chart_with_a_foreign_reference_vocabulary_is_never_projected() {
    let workbook = imported_source();
    for (extra, reason) in [
        (
            r#"<c:pivotSource><c:name>P</c:name></c:pivotSource>"#,
            "a pivot source",
        ),
        (
            r#"<c:externalData xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId9"/>"#,
            "an external data part",
        ),
        (
            r#"<c:extLst><c:ext><c15:filteredSeriesTitle xmlns:c15="x"><c15:tx><c15:strRef><c15:sqref>A1</c15:sqref></c15:strRef></c15:tx></c15:filteredSeriesTitle></c:ext></c:extLst>"#,
            "a filtered-series sqref",
        ),
    ] {
        let part = String::from_utf8(imported_chart("Data!$A$2:$A$3", "Data!$B$2:$B$3"))
            .unwrap()
            .replace("<c:chart>", &format!("<c:chart>{extra}"));
        let series = imported_series(part.as_bytes(), &workbook);
        assert_eq!(series.values, vec![1.0, 2.0], "{reason}");
        assert_eq!(
            series.categories,
            vec!["Stale one".to_owned(), "Stale two".to_owned()],
            "{reason}"
        );
    }
}

#[test]
fn saving_an_imported_chart_refreshes_edited_series_caches_in_place() {
    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut model = parsed.workbook.clone();
    for (a1, text) in [("A2", "Live"), ("B1", "Series")] {
        model.sheets[0].set_cell(
            CellRef::parse_a1(a1).unwrap(),
            Cell {
                value: CellValue::Text {
                    value: text.to_owned(),
                },
                ..Cell::default()
            },
        );
    }
    model.sheets[0].set_cell(
        CellRef::parse_a1("B2").unwrap(),
        Cell {
            value: CellValue::Number { value: 4242.0 },
            ..Cell::default()
        },
    );
    let space =
        crate::chart::preserved_chart_space(CHART, &model, "Data", &model.styles.theme).unwrap();
    assert_eq!(space.plot_groups[0].series[0].values, vec![4242.0]);
    assert_eq!(space.plot_groups[0].series[0].categories, vec!["Live"]);

    let saved = serialize_workbook_with_package(&model, &parsed.package).unwrap();
    let written = saved
        .iter()
        .find(|(path, _)| path == "xl/charts/chart1.xml")
        .map(|(_, bytes)| bytes.as_slice())
        .unwrap();
    let expected = std::str::from_utf8(CHART)
        .unwrap()
        .replace(
            r#"<c:strCache><c:pt idx="0"><c:v>Series</c:v></c:pt></c:strCache>"#,
            r#"<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Series</c:v></c:pt></c:strCache>"#,
        )
        .replace(
            r#"<c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache>"#,
            r#"<c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Live</c:v></c:pt></c:strCache>"#,
        )
        .replace(
            r#"<c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache>"#,
            r#"<c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>4242</c:v></c:pt></c:numCache>"#,
        );
    assert_eq!(written, expected.as_bytes());
    let space = crate::chart::chart_space(written, &model.styles.theme).unwrap();
    assert_eq!(space.plot_groups[0].series[0].values, vec![4242.0]);
    assert_eq!(space.plot_groups[0].series[0].categories, vec!["Live"]);
}

#[test]
fn saving_a_declined_cache_refresh_preserves_authored_series() {
    let budget = crate::MAX_PROJECTED_CACHE_POINTS;
    let ordinary = imported_chart("Data!$A$2:$A$3", "Data!$B$2:$B$3");
    let mut charts = vec![
        imported_chart("Data!$A$2:$A$3", "Revenues"),
        String::from_utf8(ordinary)
            .unwrap()
            .replace("</c:numCache>", "<c:extLst/></c:numCache>")
            .into_bytes(),
    ];
    for count in [budget / 2 + 1, budget + 1] {
        charts.push(imported_chart(
            &format!("Data!$A$2:$A${}", count + 1),
            &format!("Data!$B$2:$B${}", count + 1),
        ));
    }
    for chart in charts {
        let mut source = charted_package();
        set_part(&mut source, "xl/charts/chart1.xml", &chart);
        let parsed = parse_workbook_with_package(&source).unwrap();
        let mut workbook = parsed.workbook.clone();
        for (at, value) in [
            (
                CellRef::new(1, 0),
                CellValue::Text {
                    value: "Live".into(),
                },
            ),
            (CellRef::new(1, 1), CellValue::Number { value: 4242.0 }),
        ] {
            workbook.sheets[0].set_cell(
                at,
                Cell {
                    value,
                    ..Cell::default()
                },
            );
        }
        let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
        assert_eq!(part_bytes(&saved, "xl/charts/chart1.xml"), chart);
    }
}

/// A three-point source, so a hole can sit between two live points.
fn holed_source(middle: CellValue) -> Workbook {
    let mut sheet = xlsx_model::Sheet::new("Data");
    for (a1, text) in [("A2", "Q1"), ("A3", "Q2"), ("A4", "Q3")] {
        sheet.set_cell(
            CellRef::parse_a1(a1).unwrap(),
            Cell {
                value: CellValue::Text {
                    value: text.to_owned(),
                },
                ..Cell::default()
            },
        );
    }
    for (a1, value) in [("B2", 12.0), ("B4", 9.0)] {
        sheet.set_cell(
            CellRef::parse_a1(a1).unwrap(),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    sheet.set_cell(
        CellRef::parse_a1("B3").unwrap(),
        Cell {
            value: middle,
            ..Cell::default()
        },
    );
    Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    }
}

fn three_point_chart() -> Vec<u8> {
    br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:cat><c:strRef><c:f>Data!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt><c:pt idx="2"><c:v>9</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_vec()
}

fn package_of(workbook: &Workbook) -> crate::PreservedPackage {
    let parts = crate::serialize_workbook(workbook).unwrap();
    parse_workbook_with_package(&parts).unwrap().package
}

/// `package` with its one sheet where the file has it.
fn unmoved(package: &crate::PreservedPackage) -> crate::chart::ChartFile<'_> {
    static AXES: std::sync::LazyLock<[Option<crate::SheetAxes>; 1]> =
        std::sync::LazyLock::new(|| [Some(crate::SheetAxes::default())]);
    (package, &[Some(0)], &*AXES)
}

/// The first series as drawn when the file held the cells of `before`.
fn edited_series(
    part: &[u8],
    workbook: &Workbook,
    before: &Workbook,
) -> ooxml_drawingml::chart::ChartSeries {
    let package = package_of(before);
    let plan = crate::ChartRefreshPlan::new(part);
    let file = || Some(unmoved(&package));
    let refresh = plan.refresh_with_file(&plan, workbook, "Data", file);
    let space = plan.chart_space(&refresh, part, &workbook.styles.theme);
    space.unwrap().plot_groups[0].series[0].clone()
}

/// A chart that stores a point for a cell the file leaves without a number stays as it is. With no
/// such point it follows an edit, unless a formula nobody calculated yet leaves the blank.
#[test]
fn an_interior_hole_of_the_file_keeps_the_stored_points() {
    let holed = holed_source(CellValue::Empty);
    let mut uncalculated = holed.clone();
    uncalculated.sheets[0].set_cell(
        CellRef::parse_a1("B3").unwrap(),
        Cell {
            formula: Some("3+4".to_owned()),
            ..Cell::default()
        },
    );
    let mut edited = uncalculated.clone();
    edited.sheets[0].set_cell(
        CellRef::parse_a1("B2").unwrap(),
        Cell {
            value: CellValue::Number { value: 13.0 },
            ..Cell::default()
        },
    );
    let chart = three_point_chart();
    for series in [
        imported_series(&chart, &holed),
        edited_series(&chart, &holed, &holed),
        edited_series(&chart, &uncalculated, &uncalculated),
        edited_series(&chart, &edited, &uncalculated),
    ] {
        assert_eq!(series.values, [12.0, 7.0, 9.0]);
        assert_eq!(series.categories, ["Q1", "Q2", "Q3"]);
    }

    let saved = |part: &[u8], workbook: &Workbook, before: &Workbook| {
        let package = package_of(before);
        let plan = crate::ChartRefreshPlan::new(part);
        let part = plan.saved_with_gaps(&plan, workbook, "Data", unmoved(&package));
        part.map(|part| String::from_utf8(part).unwrap())
    };
    let fitting = String::from_utf8(chart.clone()).unwrap();
    let fitting = fitting.replace(r#"<c:pt idx="1"><c:v>7</c:v></c:pt>"#, "");
    let fitting = fitting.as_bytes();
    assert!(saved(&chart, &edited, &uncalculated).is_none());
    assert!(saved(fitting, &holed, &holed).is_none());
    assert!(saved(fitting, &edited, &uncalculated).is_none());
    edited.sheets[0].set_cell(CellRef::parse_a1("B3").unwrap(), Cell::default());
    assert!(saved(&chart, &edited, &holed).is_none());
    assert!(
        saved(fitting, &edited, &holed)
            .unwrap()
            .contains(r#"<c:pt idx="0"><c:v>13</c:v></c:pt><c:pt idx="2">"#)
    );
}

/// A series that stores no points is drawn from its cells, with a hole of the file or of an edit.
#[test]
fn an_interior_hole_is_drawn_where_no_points_are_stored() {
    let mut chart = String::from_utf8(three_point_chart()).unwrap();
    for cache in ["strCache", "numCache"] {
        let from = chart.find(&format!("<c:{cache}>")).unwrap();
        let end = format!("</c:{cache}>");
        let to = chart.find(&end).unwrap() + end.len();
        chart.replace_range(from..to, "");
    }
    let holed = holed_source(CellValue::Empty);
    let whole = holed_source(CellValue::Number { value: 7.0 });
    for before in [&holed, &whole] {
        let series = edited_series(chart.as_bytes(), &holed, before);
        assert_eq!(series.values.len(), 3);
        assert!(series.values[1].is_nan());
        assert_eq!([series.values[0], series.values[2]], [12.0, 9.0]);
        assert_eq!(series.categories, ["Q1", "Q2", "Q3"]);
    }
}

/// A word among the numbers of a series counts as zero and an error is told from a blank, in an
/// edited chart and in one whose file stores no point for such a cell. Any stored point stays.
#[test]
fn a_word_and_an_error_among_the_numbers_are_no_hole() {
    let part = three_point_chart();
    let point = r#"<c:pt idx="1"><c:v>7</c:v></c:pt>"#;
    let without = String::from_utf8(part.clone()).unwrap().replace(point, "");
    assert!(without.len() < part.len());
    let before = holed_source(CellValue::Number { value: 7.0 });
    let word = CellValue::Text {
        value: "n/a".to_owned(),
    };
    let error = |value| CellValue::Error { value };
    for (cell, point, value, [not_available, errors]) in [
        (word, "0", Some(0.0), [&[][..], &[]]),
        (error(ErrorValue::NA), "#N/A", None, [&[1], &[]]),
        (error(ErrorValue::Div0), "#DIV/0!", None, [&[], &[1]]),
    ] {
        let workbook = holed_source(cell);
        for series in [
            edited_series(&part, &workbook, &before),
            edited_series(without.as_bytes(), &workbook, &workbook),
        ] {
            assert_eq!(series.values.len(), 3, "{point}");
            let middle = series.values[1];
            assert_eq!(middle.is_finite().then_some(middle), value, "{point}");
            assert_eq!([series.values[0], series.values[2]], [12.0, 9.0], "{point}");
            assert_eq!(series.not_available_indices, not_available, "{point}");
            assert_eq!(series.error_indices, errors, "{point}");
        }
        let kept = edited_series(&part, &workbook, &workbook);
        assert_eq!(kept.values, [12.0, 7.0, 9.0], "{point}");
    }
}

/// The value after a hole keeps its slot, under its own category label.
#[test]
fn an_interior_hole_projects_as_a_gap() {
    let before = holed_source(CellValue::Number { value: 7.0 });
    let holed = holed_source(CellValue::Empty);
    let series = edited_series(&three_point_chart(), &holed, &before);
    assert_eq!(series.values.len(), 3);
    assert!(series.values[1].is_nan());
    assert!(series.not_available_indices.is_empty() && series.error_indices.is_empty());
    assert_eq!([series.values[0], series.values[2]], [12.0, 9.0]);
    assert_eq!(series.categories, ["Q1", "Q2", "Q3"]);
}

#[test]
fn an_interior_category_hole_leaves_its_label_blank() {
    let before = holed_source(CellValue::Number { value: 7.0 });
    let mut workbook = before.clone();
    workbook.sheets[0].set_cell(CellRef::parse_a1("A3").unwrap(), Cell::default());
    workbook.sheets[0].set_cell(
        CellRef::parse_a1("B2").unwrap(),
        Cell {
            value: CellValue::Number { value: 4242.0 },
            ..Cell::default()
        },
    );
    let series = edited_series(&three_point_chart(), &workbook, &before);
    assert_eq!(series.categories, vec!["Q1", "", "Q3"]);
    assert_eq!(series.values, vec![4242.0, 7.0, 9.0]);
}

#[test]
fn a_trailing_hole_still_projects() {
    let mut workbook = holed_source(CellValue::Number { value: 7.0 });
    workbook.sheets[0].set_cell(CellRef::parse_a1("B4").unwrap(), Cell::default());
    let series = imported_series(&three_point_chart(), &workbook);
    assert_eq!(series.values, vec![12.0, 7.0]);
}

/// The save's per-reference cache bound is its own, far larger than the bound a
/// render projects under, and it is charged per reference rather than across
/// the part. Narrowing either — which a shared budget would do silently — is
/// what this pins: a range over the projection bound but under the save bound
/// must still save, and two such references must both save.
#[test]
fn a_save_keeps_its_own_cache_bound_rather_than_the_projections() {
    let over_projection = crate::MAX_PROJECTED_CACHE_POINTS + 1;
    assert!(over_projection < crate::chart::MAX_CACHE_POINTS as usize);

    let parsed = parse_workbook_with_package(&charted_package()).unwrap();
    let mut refs = parsed.workbook.sheets[0].charts[0].refs.clone();
    let wide = format!("Data!$B$2:$B${}", over_projection + 1);
    refs[1].formula = wide.clone();
    refs[2].formula = wide;
    let patched = patch_refs(CHART, &refs).expect("a save carries its own, larger bound");
    assert!(
        String::from_utf8_lossy(&patched)
            .contains(&format!("<c:ptCount val=\"{over_projection}\"/>"))
    );

    let mut refs = parsed.workbook.sheets[0].charts[0].refs.clone();
    let each = 4_000;
    assert!(each * 2 > crate::MAX_PROJECTED_CACHE_POINTS);
    refs[1].formula = format!("Data!$A$2:$A${}", each + 1);
    refs[2].formula = format!("Data!$B$2:$B${}", each + 1);
    patch_refs(CHART, &refs).expect("the save bound is charged per reference, not across the part");
}

/// Sparse cell runs, height-only rows and the stream boundaries must serialize
/// as one ascending `sheetData` pass with byte-stable output.
#[test]
fn writes_sparse_and_height_only_rows_in_one_ascending_pass() {
    let mut wb = Workbook::default();
    let mut sheet = xlsx_model::Sheet::new("Sheet1");
    for (a1, v) in [("A1", 7.5), ("B5", 1.0), ("C100", 42.0)] {
        sheet.set_cell(
            CellRef::parse_a1(a1).unwrap(),
            Cell {
                value: CellValue::Number { value: v },
                ..Cell::default()
            },
        );
    }
    sheet.row_heights.insert(0, 20.0);
    sheet.row_heights.insert(2, 15.0);
    sheet.row_heights.insert(119, 0.0);
    wb.sheets.push(sheet);

    let parts = serialize_workbook(&wb).unwrap();
    let written = String::from_utf8(part_bytes(&parts, "xl/worksheets/sheet1.xml")).unwrap();

    let expected = concat!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
        r#"<sheetData>"#,
        r#"<row r="1" ht="20" customHeight="1"><c r="A1"><v>7.5</v></c></row>"#,
        r#"<row r="3" ht="15" customHeight="1"></row>"#,
        r#"<row r="5"><c r="B5"><v>1</v></c></row>"#,
        r#"<row r="100"><c r="C100"><v>42</v></c></row>"#,
        r#"<row r="120" ht="0" customHeight="1" hidden="1"></row>"#,
        r#"</sheetData></worksheet>"#,
    );
    assert_eq!(written, expected);

    let reparsed = parse_workbook(&parts).unwrap();
    assert_eq!(
        reparsed.sheets[0]
            .cell(CellRef::parse_a1("A1").unwrap())
            .map(|c| c.value.clone()),
        Some(CellValue::Number { value: 7.5 })
    );
    assert_eq!(
        reparsed.sheets[0]
            .cell(CellRef::parse_a1("B5").unwrap())
            .map(|c| c.value.clone()),
        Some(CellValue::Number { value: 1.0 })
    );
    assert_eq!(
        reparsed.sheets[0]
            .cell(CellRef::parse_a1("C100").unwrap())
            .map(|c| c.value.clone()),
        Some(CellValue::Number { value: 42.0 })
    );
    assert_eq!(reparsed.sheets[0].row_heights.get(&0), Some(&20.0));
    assert_eq!(reparsed.sheets[0].row_heights.get(&2), Some(&15.0));
    assert_eq!(reparsed.sheets[0].row_heights.get(&119), Some(&0.0));
}

/// `<f t="array" ref>` records the rectangle the result occupies; a shared
/// formula's `ref` and an oversized array `ref` are not array anchors.
#[test]
fn captures_array_formula_rectangles() {
    let body = r#"<sheetData>
      <row r="1">
        <c r="A1"><f t="array" ref="A1:B2">SEQUENCE(2,2)</f></c>
        <c r="D1"><f t="shared" ref="D1:D2" si="0">1+1</f></c>
        <c r="F1"><f t="array" ref="F1:XFD1048576">SEQUENCE(1)</f></c>
        <c r="H1"><f t="array" ref="ZZZ">1</f></c>
      </row>
      <row r="2"><c r="D2"><f t="shared" si="0"/></c></row>
    </sheetData>"#;
    let parsed = parse_workbook_with_package(&package(body, &[], false)).unwrap();
    let sheet = &parsed.workbook.sheets[0];
    assert_eq!(
        sheet.array_formula(CellRef::parse_a1("A1").unwrap()),
        Some(xlsx_model::CellRange::parse_a1("A1:B2").unwrap())
    );
    for address in ["D1", "F1", "H1"] {
        assert_eq!(
            sheet.array_formula(CellRef::parse_a1(address).unwrap()),
            None,
            "{address} is not an array anchor"
        );
    }
    assert_eq!(sheet.array_formulas().count(), 1);
}

#[test]
fn calc_pr_full_precision_defaults_and_boolean_values() {
    for (calc_pr, expected) in [
        ("", true),
        (r#"<calcPr calcId="191029"/>"#, true),
        (r#"<calcPr fullPrecision="1"/>"#, true),
        (r#"<calcPr fullPrecision="true"/>"#, true),
        (r#"<calcPr fullPrecision="0"/>"#, false),
        (r#"<calcPr fullPrecision="false"/>"#, false),
    ] {
        let mut parts = package("<sheetData/>", &[], false);
        let xml = String::from_utf8(parts[0].1.clone()).unwrap();
        parts[0].1 = xml
            .replace("</workbook>", &format!("{calc_pr}</workbook>"))
            .into_bytes();
        assert_eq!(parse_workbook(&parts).unwrap().full_precision, expected);
    }
}

#[test]
fn calc_pr_attributes_round_trip_byte_identically() {
    for attribute in [
        "",
        r#" fullPrecision="0""#,
        r#" fullPrecision="false""#,
        r#" fullPrecision="1""#,
        r#" fullPrecision="true""#,
    ] {
        let mut parts = package("<sheetData/>", &[], false);
        let xml = String::from_utf8(parts[0].1.clone()).unwrap();
        parts[0].1 = xml
            .replace(
                "</workbook>",
                &format!(r#"<calcPr calcId="191029"{attribute} calcMode="auto" custom="kept"/><extLst><ext uri="unknown"/></extLst></workbook>"#),
            )
            .into_bytes();
        let parsed = parse_workbook_with_package(&parts).unwrap();
        let saved = serialize_workbook_with_package(&parsed.workbook, &parsed.package).unwrap();
        assert_eq!(saved, parts, "{attribute}");
        assert_eq!(
            parse_workbook(&saved).unwrap().full_precision,
            parsed.workbook.full_precision
        );
    }
}

#[test]
fn changed_precision_is_saved_into_the_source_calc_pr() {
    for (calc_pr, full_precision, expected) in [
        (
            r#"<calcPr calcId="191029" custom="kept"/>"#,
            false,
            r#"<calcPr calcId="191029" custom="kept" fullPrecision="0"/>"#,
        ),
        (
            r#"<calcPr calcId="191029" fullPrecision="0" custom="kept"/>"#,
            true,
            r#"<calcPr calcId="191029" custom="kept"/>"#,
        ),
        ("", false, r#"<calcPr fullPrecision="0"/>"#),
    ] {
        let mut parts = package("<sheetData/>", &[], false);
        let xml = String::from_utf8(parts[0].1.clone()).unwrap();
        parts[0].1 = xml
            .replace("</workbook>", &format!("{calc_pr}</workbook>"))
            .into_bytes();
        let parsed = parse_workbook_with_package(&parts).unwrap();
        let mut workbook = parsed.workbook.clone();
        workbook.full_precision = full_precision;
        let saved = serialize_workbook_with_package(&workbook, &parsed.package).unwrap();
        let written = String::from_utf8(part_bytes(&saved, "xl/workbook.xml")).unwrap();
        assert!(written.contains(expected), "{calc_pr}: {written}");
        assert_eq!(
            parse_workbook(&saved).unwrap().full_precision,
            full_precision
        );
    }
}

#[test]
fn full_precision_false_survives_serializing_a_new_workbook() {
    let workbook = Workbook {
        full_precision: false,
        ..Workbook::default()
    };
    let parts = serialize_workbook(&workbook).unwrap();
    assert!(!parse_workbook(&parts).unwrap().full_precision);
}

/// A number format code is an `ST_Xstring`, written the way Excel writes one
/// as element text and as an attribute value, and every code decodes back.
#[test]
fn format_codes_are_written_as_xstrings_and_decode_back() {
    for (code, text, attribute) in [
        ("0.0%", "0.0%", "0.0%"),
        ("0\u{1}", "0_x0001_", "0_x0001_"),
        ("0\t0\n0\r", "0\t0\n0_x000D_", "0_x0009_0_x000A_0_x000D_"),
        (
            "_x0041_ _X0041_ _x00 _x12G4_",
            "_x005F_x0041_ _x005F_X0041_ _x00 _x12G4_",
            "_x005F_x0041_ _x005F_X0041_ _x00 _x12G4_",
        ),
        (
            r#"#,##0" & <a>""#,
            "#,##0&quot; &amp; &lt;a&gt;&quot;",
            "#,##0&quot; &amp; &lt;a&gt;&quot;",
        ),
        ("\u{0}\u{fffe}", "_x0000__xFFFE_", "_x0000__xFFFE_"),
    ] {
        assert_eq!(crate::xml::format_code_text(code), text, "{code:?}");
        assert_eq!(
            crate::xml::xstring_attribute_value(code),
            attribute,
            "{code:?}"
        );
        for written in [text, attribute] {
            let unescaped = quick_xml::escape::unescape(written).unwrap();
            assert_eq!(crate::read::unescape_name(&unescaped), code, "{written:?}");
        }
    }
}

/// A chart reference xml 1.0 cannot carry is never written: one the part
/// already holds is left in place, and one that would have to be written anew
/// is refused with its own reason, which a save answers by keeping the part.
#[test]
fn a_chart_reference_holding_a_character_xml_cannot_carry_is_never_written() {
    let part = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>'A&#1;B'!$B$2:$B$4</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let reference = |formula: &str| xlsx_model::ChartRef {
        kind: xlsx_model::ChartRefKind::Values,
        formula: formula.to_owned(),
    };
    assert_eq!(
        patch_refs(part, &[reference("'A\u{1}B'!$B$2:$B$4")]).unwrap(),
        part.to_vec()
    );
    for rewritten in ["'A\u{1}B'!$B$3:$B$5", "Data!$B$2\u{0}"] {
        assert!(matches!(
            patch_refs(part, &[reference(rewritten)]).unwrap_err(),
            ParseError::UnsupportedEdit(reason) if reason == crate::chart::UNWRITABLE_REFERENCE
        ));
    }
}

const MC: &str = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#;

#[test]
fn worksheet_wrapper_probe_stays_inside_sheet_data() {
    let xml = br#"<s:worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:m="urn:mc">
        <s:sheetData>
            <!-- </s:sheetData><m:AlternateContent/> -->
            <![CDATA[</s:sheetData><m:AlternateContent/>]]>
            <?extra </s:sheetData><m:AlternateContent/> ?>
            <m:AlternateContentExtra/>
        </s:sheetData >
        <m:AlternateContent/>
    </s:worksheet>"#;
    assert!(!worksheet_has_alternate_content(xml).unwrap());
    let xml = core::str::from_utf8(xml)
        .unwrap()
        .replace("<m:AlternateContentExtra/>", "<m:AlternateContent/>");
    assert!(worksheet_has_alternate_content(xml.as_bytes()).unwrap());
    let empty = br#"<worksheet><sheetData/><AlternateContent/></worksheet>"#;
    assert!(!worksheet_has_alternate_content(empty).unwrap());
}

#[test]
fn worksheet_wrapper_probe_resolves_the_sheet_data_namespace() {
    for namespace in [crate::write::NS_MAIN, crate::write::NS_STRICT_MAIN] {
        for foreign in [
            "<x:sheetData/>",
            "<x:sheetData><m:AlternateContent/></x:sheetData>",
            r#"<sheetData xmlns="urn:test"/>"#,
            "<sheetData/>",
        ] {
            let worksheet = |grid| {
                format!(
                    r#"<s:worksheet xmlns:s="{namespace}" xmlns:x="urn:test" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006">{foreign}{grid}</s:worksheet>"#
                )
            };
            let wrapped = worksheet("<s:sheetData><m:AlternateContent/></s:sheetData>");
            assert!(worksheet_has_alternate_content(wrapped.as_bytes()).unwrap());
            let empty = worksheet("<s:sheetData/>");
            assert!(!worksheet_has_alternate_content(empty.as_bytes()).unwrap());
        }
    }
    let unqualified = br#"<worksheet xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><sheetData><m:AlternateContent/></sheetData></worksheet>"#;
    assert!(!worksheet_has_alternate_content(unqualified).unwrap());
}

fn alternate_cell(cell: &str) -> Workbook {
    let body = format!(r#"<sheetData><row r="1">{cell}</row></sheetData>"#);
    parse_workbook_with_package(&package(&body, &[], false))
        .unwrap()
        .workbook
}

#[test]
fn a_cached_value_inside_cell_alternate_content_is_read() {
    let workbook = alternate_cell(&format!(
        r#"<c r="A1"><mc:AlternateContent {MC}><mc:Choice Requires="x14"><f>1+1</f><v>2</v></mc:Choice><mc:Fallback><f>1+1</f><v>2</v></mc:Fallback></mc:AlternateContent></c>"#
    ));
    let cell = cell_at(&workbook, "A1");
    assert_eq!(cell.value, CellValue::Number { value: 2.0 });
    assert_eq!(cell.formula.as_deref(), Some("1+1"));
}

#[test]
fn cell_alternate_content_reads_only_its_fallback() {
    let workbook = alternate_cell(&format!(
        r#"<c r="A1"><mc:AlternateContent {MC}><mc:Choice Requires="x14"><v>9</v></mc:Choice><mc:Fallback><v>3</v></mc:Fallback></mc:AlternateContent></c>"#
    ));
    assert_eq!(
        cell_at(&workbook, "A1").value,
        CellValue::Number { value: 3.0 }
    );
    let workbook = alternate_cell(&format!(
        r#"<c r="A1"><mc:AlternateContent {MC}><mc:Choice Requires="x14"><v>9</v></mc:Choice></mc:AlternateContent></c>"#
    ));
    assert_eq!(cell_at(&workbook, "A1").value, CellValue::Empty);
}

#[test]
fn a_cell_with_direct_children_and_alternate_content_keeps_the_last_value() {
    let workbook = alternate_cell(&format!(
        r#"<c r="A1"><f>1+1</f><v>2</v><mc:AlternateContent {MC}><mc:Choice Requires="x14"><v>9</v></mc:Choice><mc:Fallback><v>3</v></mc:Fallback></mc:AlternateContent></c>"#
    ));
    let cell = cell_at(&workbook, "A1");
    assert_eq!(cell.value, CellValue::Number { value: 3.0 });
    assert_eq!(cell.formula.as_deref(), Some("1+1"));
}

#[test]
fn a_shared_formula_inside_cell_alternate_content_is_recorded_once() {
    let workbook = alternate_cell(&format!(
        concat!(
            r#"<c r="A1"><mc:AlternateContent {mc}><mc:Choice Requires="x14"><f t="shared" ref="A1:B1" si="0">1+1</f><v>2</v></mc:Choice>"#,
            r#"<mc:Fallback><f t="shared" ref="A1:B1" si="0">1+1</f><v>2</v></mc:Fallback></mc:AlternateContent></c>"#,
            r#"<c r="B1"><f t="shared" si="0"/><v>2</v></c>"#
        ),
        mc = MC
    ));
    assert_eq!(cell_at(&workbook, "A1").formula.as_deref(), Some("1+1"));
    assert_eq!(cell_at(&workbook, "B1").formula.as_deref(), Some("1+1"));
    assert_eq!(
        cell_at(&workbook, "B1").value,
        CellValue::Number { value: 2.0 }
    );
}

#[test]
fn a_model_save_keeps_a_cached_value_from_cell_alternate_content() {
    let workbook = alternate_cell(&format!(
        r#"<c r="A1"><mc:AlternateContent {MC}><mc:Choice Requires="x14"><f>1+1</f><v>2</v></mc:Choice><mc:Fallback><f>1+1</f><v>2</v></mc:Fallback></mc:AlternateContent></c>"#
    ));
    let reopened = parse_workbook(&serialize_workbook(&workbook).unwrap()).unwrap();
    assert_eq!(
        cell_at(&reopened, "A1").value,
        CellValue::Number { value: 2.0 }
    );
}

#[test]
fn a_later_child_never_reads_from_an_ended_alternate_content_fallback() {
    let workbook = alternate_cell(&format!(
        concat!(
            r#"<c r="A1"><mc:AlternateContent {mc}><mc:Choice Requires="x14"><v>9</v></mc:Choice><mc:Fallback><v>2</v></mc:Fallback></mc:AlternateContent>"#,
            r#"<x:payload xmlns:x="urn:example"><x:Fallback><x:v>99</x:v></x:Fallback></x:payload></c>"#
        ),
        mc = MC
    ));
    assert_eq!(
        cell_at(&workbook, "A1").value,
        CellValue::Number { value: 2.0 }
    );
}

#[test]
fn a_shared_master_given_directly_and_in_a_fallback_is_recorded_once() {
    let workbook = alternate_cell(&format!(
        concat!(
            r#"<c r="A1"><f t="shared" ref="A1:B1" si="0">1+1</f><v>2</v><mc:AlternateContent {mc}><mc:Choice Requires="x14"><v>2</v></mc:Choice>"#,
            r#"<mc:Fallback><f t="shared" ref="A1:B1" si="0">1+1</f><v>2</v></mc:Fallback></mc:AlternateContent></c>"#,
            r#"<c r="B1"><f t="shared" si="0"/><v>2</v></c>"#
        ),
        mc = MC
    ));
    assert_eq!(cell_at(&workbook, "B1").formula.as_deref(), Some("1+1"));
}

#[test]
fn inline_strings_inside_cell_alternate_content_are_read() {
    for (inline, text) in [
        ("<is><t>plain</t></is>", "plain"),
        (
            "<is><r><rPr><b/></rPr><t>Bo</t></r><r><t>ld</t></r></is>",
            "Bold",
        ),
    ] {
        let workbook = alternate_cell(&format!(
            r#"<c r="A1" t="inlineStr"><mc:AlternateContent {MC}><mc:Choice Requires="x14"><is><t>choice</t></is></mc:Choice><mc:Fallback>{inline}</mc:Fallback></mc:AlternateContent></c>"#
        ));
        assert_eq!(
            cell_at(&workbook, "A1").value,
            CellValue::Text {
                value: text.to_owned()
            },
            "{inline}"
        );
    }
}

#[test]
fn two_direct_formulas_keep_the_last_one() {
    let workbook = alternate_cell(r#"<c r="A1"><f>1+1</f><f>2+2</f><v>4</v></c>"#);
    assert_eq!(cell_at(&workbook, "A1").formula.as_deref(), Some("2+2"));
}
