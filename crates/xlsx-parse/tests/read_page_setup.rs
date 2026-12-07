use xlsx_model::{CellRange, DefinedName, Sheet, SheetId, Workbook};
use xlsx_parse::{
    PageOrientation, SaveEdits, SheetPageSetup, SheetPrintRanges, parse_page_setup,
    parse_print_ranges, parse_workbook_with_package, serialize_workbook,
    serialize_workbook_with_package_and_origins_after_edits,
};

#[test]
fn reading_page_setup_and_ranges_preserves_the_worksheet_bytes() {
    let mut workbook = Workbook::default();
    workbook.sheets.push(Sheet::new("My Sheet's Data"));
    workbook.sheets.push(Sheet::new("Other"));
    for (name, formula) in [
        ("_xlnm.Print_Area", "'My Sheet''s Data'!$A$1:$H$40"),
        (
            "_xlnm.Print_Titles",
            "'My Sheet''s Data'!$1:$2,'My Sheet''s Data'!$A:$B",
        ),
    ] {
        workbook.defined_names.push(DefinedName {
            name: name.into(),
            formula: formula.into(),
            local_sheet: Some(SheetId(0)),
            hidden: false,
        });
    }

    let mut parts = serialize_workbook(&workbook).unwrap();
    let path = "xl/worksheets/sheet1.xml";
    let worksheet = br#"<?xml version="1.0" encoding="UTF-8"?>
<s:worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <s:sheetPr><s:pageSetUpPr fitToPage="1"/></s:sheetPr>
    <s:sheetData/>
    <s:printOptions horizontalCentered="1" verticalCentered="0" headings="1"
        gridLines="true" gridLinesSet="false"/>
    <s:pageMargins left=".7" right=".7" top=".75" bottom=".75" header=".3" footer=".3"/>
    <s:pageSetup paperSize="9" paperWidth="210mm" paperHeight="297mm" orientation="portrait"
        scale="90" firstPageNumber="2" useFirstPageNumber="1" fitToWidth="1" fitToHeight="0"
        pageOrder="downThenOver" blackAndWhite="0" draft="1" horizontalDpi="600"
        verticalDpi="300" cellComments="asDisplayed" errors="dash"/>
    <s:rowBreaks><s:brk id="12" min="0" max="16383" man="1" pt="0"/></s:rowBreaks>
    <s:colBreaks><s:brk id="4" min="0" max="1048575" man="0" pt="1"/></s:colBreaks>
</s:worksheet>"#;
    parts.iter_mut().find(|(name, _)| name == path).unwrap().1 = worksheet.to_vec();

    let parsed = parse_workbook_with_package(&parts).unwrap();
    let setup = parsed.package.source_sheet_page_setup(0).unwrap();
    assert_eq!(parse_page_setup(worksheet), Some(setup.clone()));
    assert_eq!(setup.orientation, PageOrientation::Portrait);
    assert_eq!(setup.fit_dimensions(), (1, 0));
    assert!(setup.fit_to_page);
    assert!(setup.horizontal_centered);
    assert_eq!(setup.margins.unwrap().left, 0.7);
    assert_eq!(setup.row_breaks[0].id, 12);
    assert_eq!(setup.col_breaks[0].id, 4);
    assert_eq!(
        parsed.package.source_sheet_page_setup(1),
        Some(SheetPageSetup::default())
    );
    assert_eq!(
        parse_print_ranges(
            &parsed.workbook.defined_names,
            SheetId(0),
            &parsed.workbook.sheets[0].name,
        ),
        SheetPrintRanges {
            print_area: vec![CellRange::parse_a1("$A$1:$H$40").unwrap()],
            title_rows: Some((0, 1)),
            title_cols: Some((0, 1)),
        }
    );

    let saved = serialize_workbook_with_package_and_origins_after_edits(
        &parsed.workbook,
        &parsed.package,
        &[Some(0), Some(1)],
        &[
            parsed.package.source_shared_string_cells(0),
            parsed.package.source_shared_string_cells(1),
        ],
        SaveEdits::default(),
    )
    .unwrap();
    let (_, saved_worksheet) = saved.iter().find(|(name, _)| name == path).unwrap();
    assert_eq!(saved_worksheet.as_ref(), worksheet.as_slice());
}
