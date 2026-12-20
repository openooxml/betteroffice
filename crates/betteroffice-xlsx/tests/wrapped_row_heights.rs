use betteroffice_xlsx::{CalculationOptions, CellRef, CellState, CellValue, Op, SheetId, Workbook};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const DEFAULT_ROW_PT: f64 = 15.0;

fn package(sheet_data: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            concat!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                r#"<Default Extension="xml" ContentType="application/xml"/>"#,
                r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
                r#"<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
                r#"<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>"#,
                r#"</Types>"#,
            )
            .to_owned(),
        ),
        (
            "_rels/.rels",
            concat!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
                r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>"#,
                r#"</Relationships>"#,
            )
            .to_owned(),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            concat!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
                r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>"#,
                r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
                r#"</Relationships>"#,
            )
            .to_owned(),
        ),
        (
            "xl/styles.xml",
            format!(
                concat!(
                    r#"<styleSheet xmlns="{main}">"#,
                    r#"<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>"#,
                    r#"<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>"#,
                    r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
                    r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
                    r#"<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#,
                    r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>"#,
                    r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#,
                ),
                main = MAIN,
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}"><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="10" customWidth="1"/></cols><sheetData>{sheet_data}</sheetData></worksheet>"#
            ),
        ),
    ];
    let parts: Vec<(String, Vec<u8>)> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

const SOURCE: &str = concat!(
    r#"<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>short</t></is></c></row>"#,
    r#"<row r="2" ht="45"><c r="A2" s="1" t="inlineStr"><is><t>kept at its own height</t></is></c></row>"#,
    r#"<row r="3"><c r="A3" t="inlineStr"><is><t>plain</t></is></c></row>"#,
);

const LONG: &str = "this wrapped text needs several lines in a narrow column";

fn sheet_xml(bytes: &[u8]) -> String {
    let (_, xml) = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

fn row_tag(xml: &str, row: u32) -> String {
    let start = xml.find(&format!(r#"<row r="{row}""#)).unwrap();
    xml[start..start + xml[start..].find('>').unwrap() + 1].to_owned()
}

fn height(tag: &str) -> Option<f64> {
    let value = tag.split(r#" ht=""#).nth(1)?;
    value[..value.find('"')?].parse().ok()
}

fn write_long(workbook: &mut Workbook, at: &str, style: Option<u32>) {
    workbook
        .apply_ops(
            vec![Op::SetCell {
                sheet: SheetId(0),
                at: CellRef::parse_a1(at).unwrap(),
                cell: CellState {
                    value: CellValue::Text {
                        value: LONG.to_owned(),
                    },
                    style,
                    ..CellState::default()
                },
            }],
            CalculationOptions::default(),
        )
        .unwrap();
}

#[test]
fn a_row_grown_by_wrapped_text_saves_its_height_without_marking_it_custom() {
    let mut workbook = Workbook::open(&package(SOURCE)).unwrap();
    write_long(&mut workbook, "A1", Some(1));
    let xml = sheet_xml(&workbook.save().unwrap());
    let tag = row_tag(&xml, 1);
    assert!(
        height(&tag).is_some_and(|ht| ht >= 3.0 * DEFAULT_ROW_PT),
        "{tag}"
    );
    assert!(!tag.contains("customHeight"), "{tag}");
    assert_eq!(row_tag(&xml, 2), r#"<row r="2" ht="45">"#);
    assert_eq!(row_tag(&xml, 3), r#"<row r="3">"#);
}

#[test]
fn unwrapped_text_and_an_unedited_file_save_no_new_heights() {
    let source = package(SOURCE);
    let mut workbook = Workbook::open(&source).unwrap();
    assert_eq!(workbook.save().unwrap(), source);
    write_long(&mut workbook, "A3", None);
    let xml = sheet_xml(&workbook.save().unwrap());
    assert_eq!(row_tag(&xml, 3), r#"<row r="3">"#);
}

#[test]
fn a_new_wrapped_row_saves_its_height_and_reopens_at_it() {
    let mut workbook = Workbook::open(&package(SOURCE)).unwrap();
    write_long(&mut workbook, "A5", Some(1));
    let saved = workbook.save().unwrap();
    let tag = row_tag(&sheet_xml(&saved), 5);
    let ht = height(&tag).unwrap();
    assert!(
        ht >= 3.0 * DEFAULT_ROW_PT && !tag.contains("customHeight"),
        "{tag}"
    );
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.model().sheets[0].row_heights.get(&4), Some(&ht));
    let again = sheet_xml(&reopened.save().unwrap());
    assert_eq!(row_tag(&again, 5), tag);
}
