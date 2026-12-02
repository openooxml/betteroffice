use betteroffice_xlsx::{CalculationOptions, CellRef, SheetId, Workbook};

fn package() -> Vec<u8> {
    let header = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"{header}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"{header}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"{header}<workbook xmlns="{main}" xmlns:r="{rel}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"{header}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"{header}<worksheet xmlns="{main}"><sheetData><row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1*2</f><v>6</v></c></row></sheetData></worksheet>"#
            ),
        ),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn edit_and_save(mut workbook: Workbook) -> String {
    let edit = workbook
        .edit_cell(
            SheetId(0),
            CellRef::parse_a1("A1").unwrap(),
            "5",
            CalculationOptions::default(),
        )
        .unwrap();
    assert!(edit.applied);
    let (_, sheet) = ooxml_opc::unzip_parts(&workbook.save().unwrap())
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap();
    String::from_utf8(sheet).unwrap()
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_workbook_opens_edits_and_saves() {
    let sheet = edit_and_save(Workbook::open(&package()).unwrap());
    assert!(sheet.contains(r#"<c r="A1"><v>5</v></c>"#));
    assert!(sheet.contains("<f>A1*2</f><v>10</v>"));
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_collaborative_workbook_opens_edits_and_saves() {
    let sheet = edit_and_save(Workbook::open_collaborative(&package(), 7).unwrap());
    assert!(sheet.contains(r#"<c r="A1"><v>5</v></c>"#));
    assert!(sheet.contains("<f>A1*2</f><v>10</v>"));
}
