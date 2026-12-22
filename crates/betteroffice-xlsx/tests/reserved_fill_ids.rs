use std::collections::BTreeMap;

use betteroffice_xlsx::{
    CalculationOptions, CellRange, Sheet, SheetId, StylePatch, Workbook, WorkbookModel,
};

const NONE_FILL: &str = r#"<fill><patternFill patternType="none"/></fill>"#;
const GRAY_FILL: &str = r#"<fill><patternFill patternType="gray125"/></fill>"#;
const RED_FILL: &str =
    r#"<fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill>"#;
const BLUE_FILL: &str =
    r#"<fill><patternFill patternType="solid"><fgColor rgb="FF0000FF"/></patternFill></fill>"#;
const GREEN_FILL: &str = r#"<fill><patternFill patternType="solid"><fgColor rgb="FF00AA00"/><bgColor rgb="FF00AA00"/></patternFill></fill>"#;

fn opts() -> CalculationOptions {
    CalculationOptions::default()
}

fn colour(workbook: &mut Workbook, range: &str, value: &str) {
    workbook
        .patch_range_style(
            SheetId(0),
            CellRange::parse_a1(range).unwrap(),
            StylePatch {
                fill_color: Some(value.into()),
                ..StylePatch::default()
            },
            opts(),
        )
        .unwrap();
}

fn styles_xml(bytes: &[u8]) -> String {
    let parts: BTreeMap<String, Vec<u8>> = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .collect();
    parts
        .get("xl/styles.xml")
        .map(|part| String::from_utf8(part.clone()).unwrap())
        .unwrap_or_default()
}

fn fill_entries(styles: &str) -> Vec<String> {
    let Some(start) = styles.find("<fills") else {
        return Vec::new();
    };
    let Some(open_end) = styles[start..].find('>') else {
        return Vec::new();
    };
    let body_start = start + open_end + 1;
    if styles[start..body_start].ends_with("/>") {
        return Vec::new();
    }
    let Some(close) = styles[body_start..].find("</fills>") else {
        return Vec::new();
    };
    let body = &styles[body_start..body_start + close];
    let mut entries = Vec::new();
    let mut rest = body;
    while let Some(at) = rest.find("<fill") {
        let entry = &rest[at..];
        if entry.starts_with("<fill/>") {
            entries.push("<fill/>".to_string());
            rest = &entry["<fill/>".len()..];
        } else if let Some(end) = entry.find("</fill>") {
            entries.push(entry[..end + "</fill>".len()].to_string());
            rest = &entry[end + "</fill>".len()..];
        } else {
            break;
        }
    }
    entries
}

fn assert_fills(styles: &str, expected: &[&str]) {
    let expected: Vec<String> = expected.iter().map(|entry| entry.to_string()).collect();
    assert_eq!(fill_entries(styles), expected, "{styles}");
}

fn saved_styles(workbook: &Workbook) -> String {
    styles_xml(&workbook.save().unwrap())
}

fn model_workbook() -> Workbook {
    Workbook::from_model(WorkbookModel {
        sheets: vec![Sheet::new("Sheet1")],
        ..WorkbookModel::default()
    })
    .unwrap()
}

fn package(styles: Option<String>, sheet: String) -> Vec<u8> {
    let mut rels = String::from(
        r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>"#,
    );
    let mut parts: Vec<(String, Vec<u8>)> = vec![
        (
            "xl/workbook.xml".into(),
            br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
                .to_vec(),
        ),
        ("xl/worksheets/sheet1.xml".into(), sheet.into_bytes()),
    ];
    if let Some(styles) = styles {
        rels.push_str(
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
        );
        parts.push(("xl/styles.xml".into(), styles.into_bytes()));
    }
    parts.push((
        "xl/_rels/workbook.xml.rels".into(),
        format!("<Relationships>{rels}</Relationships>").into_bytes(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn sheet_with_a1() -> String {
    r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
        .into()
}

fn styles_with_fills(fills: &str, cell_xfs: &str) -> String {
    format!(
        concat!(
            r#"<styleSheet><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>"#,
            "{fills}",
            r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
            r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
            "{cell_xfs}</styleSheet>",
        ),
        fills = fills,
        cell_xfs = cell_xfs,
    )
}

fn one_xf() -> String {
    r#"<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>"#
        .into()
}

fn one_none_package() -> Vec<u8> {
    package(
        Some(styles_with_fills(
            &format!(r#"<fills count="1">{NONE_FILL}</fills>"#),
            &one_xf(),
        )),
        sheet_with_a1(),
    )
}

#[test]
fn model_cell_colour_is_saved_at_id_two() {
    let mut workbook = model_workbook();
    colour(&mut workbook, "A1", "#FF0000");
    let saved = workbook.save().unwrap();
    let styles = styles_xml(&saved);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.model().styles.fills.len(), 3);
    assert!(matches!(
        &reopened.model().styles.fills[2],
        xlsx_model::Fill::Solid(xlsx_model::Color::Rgb(rgb)) if rgb.eq_ignore_ascii_case("#ff0000")
    ));
}

#[test]
fn model_row_colour_is_saved_at_id_two() {
    let mut workbook = model_workbook();
    colour(&mut workbook, "A3:XFD3", "#FF0000");
    let saved = workbook.save().unwrap();
    let styles = styles_xml(&saved);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
    assert_eq!(Workbook::open(&saved).unwrap().model().styles.fills.len(), 3);
}

#[test]
fn model_column_colour_is_saved_at_id_two() {
    let mut workbook = model_workbook();
    colour(&mut workbook, "C1:C1048576", "#FF0000");
    let saved = workbook.save().unwrap();
    let styles = styles_xml(&saved);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
    assert_eq!(Workbook::open(&saved).unwrap().model().styles.fills.len(), 3);
}

#[test]
fn model_two_colours_append_in_order() {
    let mut workbook = model_workbook();
    colour(&mut workbook, "A1", "#FF0000");
    colour(&mut workbook, "A2", "#0000FF");
    let styles = saved_styles(&workbook);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL, BLUE_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
    assert!(styles.contains(r#"fillId="3""#), "{styles}");
}

#[test]
fn file_without_styles_gets_a_colour_at_id_two() {
    let source = package(None, sheet_with_a1());
    let mut workbook = Workbook::open(&source).unwrap();
    colour(&mut workbook, "A1", "#FF0000");
    let styles = saved_styles(&workbook);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
}

#[test]
fn file_with_only_none_gets_a_colour_at_id_two() {
    let mut workbook = Workbook::open(&one_none_package()).unwrap();
    colour(&mut workbook, "A1", "#FF0000");
    let styles = saved_styles(&workbook);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
}

#[test]
fn file_with_the_usual_two_keeps_one_gray125() {
    let source = package(
        Some(styles_with_fills(
            &format!(r#"<fills count="2">{NONE_FILL}{GRAY_FILL}</fills>"#),
            &one_xf(),
        )),
        sheet_with_a1(),
    );
    let mut workbook = Workbook::open(&source).unwrap();
    colour(&mut workbook, "A1", "#FF0000");
    let styles = saved_styles(&workbook);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert_eq!(styles.matches("gray125").count(), 1, "{styles}");
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
}

#[test]
fn file_with_a_solid_colour_at_id_one_keeps_it() {
    let fills = format!(r#"<fills count="2">{NONE_FILL}{GREEN_FILL}</fills>"#);
    let cell_xfs = r#"<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="1" borderId="0" xfId="0" applyFill="1"/></cellXfs>"#.to_string();
    let sheet = r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>2</v></c></row></sheetData></worksheet>"#.to_string();
    let source = package(Some(styles_with_fills(&fills, &cell_xfs)), sheet);
    let mut workbook = Workbook::open(&source).unwrap();
    colour(&mut workbook, "A1", "#FF0000");
    let styles = saved_styles(&workbook);
    assert_fills(&styles, &[NONE_FILL, GREEN_FILL, RED_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
}

#[test]
fn file_with_a_solid_colour_at_id_one_reuses_it() {
    let fills = format!(r#"<fills count="2">{NONE_FILL}{GREEN_FILL}</fills>"#);
    let source = package(
        Some(styles_with_fills(&fills, &one_xf())),
        sheet_with_a1(),
    );
    let mut workbook = Workbook::open(&source).unwrap();
    colour(&mut workbook, "A1", "#00AA00");
    let styles = saved_styles(&workbook);
    assert_fills(&styles, &[NONE_FILL, GREEN_FILL]);
    assert!(styles.contains(r#"fillId="1""#), "{styles}");
}

#[test]
fn bold_only_leaves_the_fill_list_unchanged() {
    let mut workbook = Workbook::open(&one_none_package()).unwrap();
    let before = saved_styles(&workbook);
    workbook
        .patch_range_style(
            SheetId(0),
            CellRange::parse_a1("A1").unwrap(),
            StylePatch {
                bold: Some(true),
                ..StylePatch::default()
            },
            opts(),
        )
        .unwrap();
    let styles = saved_styles(&workbook);
    assert_eq!(fill_entries(&styles), fill_entries(&before));
    assert_fills(&styles, &[NONE_FILL]);
}

#[test]
fn undo_leaves_the_fill_list_unchanged() {
    let mut workbook = Workbook::open(&one_none_package()).unwrap();
    colour(&mut workbook, "A1", "#FF0000");
    workbook.undo(opts()).unwrap();
    assert_fills(&saved_styles(&workbook), &[NONE_FILL]);
}

#[test]
fn large_xf_pool_with_one_fill_gets_a_colour_at_id_two() {
    let cell_xfs = format!(
        "<cellXfs count=\"130\">{}</cellXfs>",
        r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#.repeat(130)
    );
    let source = package(
        Some(styles_with_fills(
            &format!(r#"<fills count="1">{NONE_FILL}</fills>"#),
            &cell_xfs,
        )),
        sheet_with_a1(),
    );
    let mut workbook = Workbook::open(&source).unwrap();
    assert_eq!(workbook.model().styles.cell_xfs.len(), 130);
    colour(&mut workbook, "A1", "#FF0000");
    let styles = saved_styles(&workbook);
    assert_fills(&styles, &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert!(styles.contains(r#"fillId="2""#), "{styles}");
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_eq!(reopened.model().styles.fills.len(), 3);
}

#[test]
fn collaborative_replicas_end_with_equal_fill_lists() {
    let source = one_none_package();
    let mut left = Workbook::open_collaborative(&source, 21).unwrap();
    let mut right = Workbook::open_collaborative(&source, 22).unwrap();
    colour(&mut left, "A1", "#FF0000");
    colour(&mut right, "A2", "#FF0000");
    let to_right = left
        .encode_diff_v1(&right.encode_state_vector_v1())
        .unwrap();
    let to_left = right
        .encode_diff_v1(&left.encode_state_vector_v1())
        .unwrap();
    right.apply_update_v1(&to_right, opts()).unwrap();
    left.apply_update_v1(&to_left, opts()).unwrap();
    assert_eq!(left.model().styles.fills, right.model().styles.fills);
    assert_eq!(left.model(), right.model());
    assert_fills(&saved_styles(&left), &[NONE_FILL, GRAY_FILL, RED_FILL]);
    assert_eq!(
        fill_entries(&saved_styles(&left)),
        fill_entries(&saved_styles(&right))
    );
}
