use betteroffice_xlsx::{CalculationOptions, CellRef, CellValue, EditRequest, Op, SheetId, Workbook};
use serde_json::json;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const OFFICE_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const DRAWING: &str = "xl/drawings/drawing1.xml";
const IMAGE: &str = "xl/media/image1.gif";
const IMAGE_BYTES: &[u8] = b"GIF89a\x01\x00\x01\x00\x80\x00\x00\x00\x00\x00\xff\xff\xff\x21\xf9\x04\x01\x00\x00\x00\x00\x2c\x00\x00\x00\x00\x01\x00\x01\x00\x00\x02\x02\x44\x01\x00\x3b";

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let entries = entries
        .iter()
        .map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{OFFICE_RELS}/{kind}" Target="{target}"/>"#)
        })
        .collect::<String>();
    format!(r#"<Relationships xmlns="{RELS}">{entries}</Relationships>"#)
}

fn marker(tag: &str, col: u32, row: u32) -> String {
    format!(
        "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>"
    )
}

fn package(picture: bool) -> Vec<u8> {
    let object = if picture {
        r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="Picture"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="image"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>"#
    } else {
        r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>"#
    };
    let mut parts = [
        (
            "[Content_Types].xml",
            concat!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                r#"<Default Extension="xml" ContentType="application/xml"/>"#,
                r#"<Default Extension="gif" ContentType="image/gif"/>"#,
                r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
                r#"<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
                r#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#,
                r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>"#,
                r#"</Types>"#,
            )
            .to_owned(),
        ),
        (
            "_rels/.rels",
            relationships(&[("rId1", "officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{OFFICE_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                ("rId1", "worksheet", "worksheets/sheet1.xml"),
                ("rId2", "sharedStrings", "sharedStrings.xml"),
            ]),
        ),
        (
            SHEET,
            format!(
                r#"<worksheet xmlns="{MAIN}" xmlns:r="{OFFICE_RELS}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Alpha</t></is></c></row></sheetData><drawing r:id="rIdDrawing"/></worksheet>"#
            ),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships(&[("rIdDrawing", "drawing", "../drawings/drawing1.xml")]),
        ),
        (
            "xl/sharedStrings.xml",
            format!(
                r#"<sst xmlns="{MAIN}" count="1" uniqueCount="1"><si><r><rPr><b/></rPr><t>Al</t></r><r><t>pha</t></r></si></sst>"#
            ),
        ),
        (
            DRAWING,
            format!(
                concat!(
                    r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{office_rels}">"#,
                    r#"<xdr:twoCellAnchor>{}{}{object}<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
                ),
                marker("from", 1, 1),
                marker("to", 3, 4),
                object = object,
                office_rels = OFFICE_RELS,
            ),
        ),
    ]
    .into_iter()
    .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
    .collect::<Vec<_>>();
    if picture {
        parts.push((
            "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
            relationships(&[("image", "image", "../media/image1.gif")]).into_bytes(),
        ));
        parts.push((IMAGE.to_owned(), IMAGE_BYTES.to_vec()));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn xml<'a>(parts: &'a [(String, Vec<u8>)], path: &str) -> &'a str {
    let (_, bytes) = parts.iter().find(|(name, _)| name == path).unwrap();
    std::str::from_utf8(bytes).unwrap()
}

fn text_at(workbook: &Workbook, cell: CellRef) -> Option<&str> {
    match &workbook.sheet(SheetId(0)).ok()?.cell(cell)?.value {
        CellValue::Text { value } => Some(value),
        _ => None,
    }
}

#[test]
fn restore_row_deletion_writes_the_shifted_cell_from_the_model() {
    let source = package(false);
    let sheet = SheetId(0);
    let a1 = CellRef::parse_a1("A1").unwrap();
    let a2 = CellRef::parse_a1("A2").unwrap();
    let options = CalculationOptions::default();
    let mut standalone = Workbook::open(&source).unwrap();
    assert_eq!(text_at(&standalone, a1), Some("Alpha"));
    assert_eq!(text_at(&standalone, a2), Some("Alpha"));
    assert!(standalone.cell_text_runs(sheet, a1).is_some());
    assert!(standalone.cell_text_runs(sheet, a2).is_none());
    standalone
        .apply_ops(
            vec![Op::DeleteRows {
                sheet,
                at: 0,
                count: 1,
            }],
            options,
        )
        .unwrap();
    let snapshot = standalone.encode_state_as_update_v1();

    let mut restored = Workbook::open_collaborative(&source, 7).unwrap();
    assert!(restored.apply_update_v1(&snapshot, options).unwrap().applied);
    let saved = restored.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let sheet_xml = xml(&parts, SHEET);
    assert!(sheet_xml.contains(r#"r="A1""#), "{sheet_xml}");
    assert!(!sheet_xml.contains(r#"r="A2""#), "{sheet_xml}");
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(text_at(&reopened, a1), Some("Alpha"));
    let plain = reopened.cell_text_runs(sheet, a1).is_none();

    let drawing = xml(&parts, DRAWING);
    let anchors_at_source =
        drawing.contains(&marker("from", 1, 1)) && drawing.contains(&marker("to", 3, 4));

    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": restored.version(),
        "steps": [{
            "op": "replaceText",
            "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "A1" } },
            "query": "Alpha",
            "replacement": "Omega",
            "entireCell": true,
            "lookIn": "values"
        }]
    }))
    .unwrap();
    let replacement = restored.apply_edits(&request);
    let stats = replacement
        .as_ref()
        .ok()
        .and_then(|outcome| outcome.as_ref().ok())
        .and_then(|application| application.receipts.first())
        .and_then(|receipt| receipt.replace.as_ref())
        .map(|stats| (stats.matched, stats.replaced, stats.refused));

    assert_eq!(
        (plain, anchors_at_source, stats, text_at(&restored, a1)),
        (true, true, Some((1, 1, 0)), Some("Omega")),
        "worksheet: {sheet_xml}\ndrawing: {drawing}\nreplace result: {replacement:?}",
    );
}

#[test]
fn restore_row_insertion_keeps_picture_and_its_source_anchor() {
    let source = package(true);
    let options = CalculationOptions::default();
    let mut standalone = Workbook::open(&source).unwrap();
    standalone.try_client_id().unwrap();
    assert_eq!(standalone.media_bytes(IMAGE).unwrap().as_slice(), IMAGE_BYTES);
    let result = standalone
        .apply_ops(
            vec![Op::InsertRows {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            }],
            options,
        )
        .unwrap();
    assert!(result.applied);
    let snapshot = standalone.encode_state_as_update_v1();

    let mut restored = Workbook::open_collaborative(&source, 7).unwrap();
    assert!(restored.apply_update_v1(&snapshot, options).unwrap().applied);
    let saved = restored.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let drawing = xml(&parts, DRAWING);
    assert!(drawing.contains(&marker("from", 1, 1)), "{drawing}");
    assert!(drawing.contains(&marker("to", 3, 4)), "{drawing}");
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.media_bytes(IMAGE).unwrap().as_slice(), IMAGE_BYTES);
}
