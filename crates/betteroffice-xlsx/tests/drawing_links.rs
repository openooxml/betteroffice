//! A text box whose text is a cell's, a picture of a range and a box laid over a chart name their
//! cells in drawing parts. The names follow the cells, as formulas do.

use betteroffice_xlsx::{CalculationOptions, Op, SheetId, Workbook};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DRAW: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const DATA: SheetId = SheetId(0);
const OTHER: SheetId = SheetId(1);
const SOURCE: [&str; 4] = ["$B$5", "Other!$B$5", "$A$4:$B$5", "Data!$B$5"];

fn anchored(object: &str) -> String {
    format!(
        "<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{object}<xdr:clientData/></xdr:twoCellAnchor>"
    )
}

fn text_box(link: &str) -> String {
    anchored(&format!(
        r#"<xdr:sp macro="" textlink="{link}"><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>shown</a:t></a:r></a:p></xdr:txBody></xdr:sp>"#
    ))
}

fn file() -> Vec<u8> {
    let rels = |entries: &[(&str, &str, &str)]| {
        let entries: String = entries
            .iter()
            .map(|(id, kind, target)| {
                format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
            })
            .collect();
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#
        )
    };
    let rows: String = (1..=20)
        .map(|row| {
            format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}"><v>{row}</v></c></row>"#)
        })
        .collect();
    let sheet = |tail: &str| {
        format!(
            r#"<worksheet xmlns="{SHEET}" xmlns:r="{REL}"><sheetData>{rows}</sheetData>{tail}</worksheet>"#
        )
    };
    let camera = anchored(
        r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Camera"/><xdr:cNvPicPr><a:extLst><a:ext uri="{84589F7E-364E-4C9E-8A38-B11213B215E9}"><a14:cameraTool xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" cellRange="$A$4:$B$5"/></a:ext></a:extLst></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="i1"/></xdr:blipFill><xdr:spPr/></xdr:pic>"#,
    );
    let frame = anchored(&format!(
        r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" r:id="c1"/></a:graphicData></a:graphic></xdr:graphicFrame>"#
    ));
    let drawing = [
        text_box(SOURCE[0]),
        text_box(SOURCE[1]),
        text_box(""),
        camera,
        frame,
    ]
    .concat();
    let types: String = [
        ("xl/workbook.xml", "spreadsheetml.sheet.main"),
        ("xl/worksheets/sheet1.xml", "spreadsheetml.worksheet"),
        ("xl/worksheets/sheet2.xml", "spreadsheetml.worksheet"),
        ("xl/drawings/drawing1.xml", "drawing"),
        ("xl/drawings/drawing2.xml", "drawingml.chartshapes"),
        ("xl/charts/chart1.xml", "drawingml.chart"),
    ]
    .iter()
    .map(|(part, kind)| {
        format!(r#"<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>"#)
    })
    .collect();
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>{types}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            rels(&[("r1", "officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{SHEET}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="s1"/><sheet name="Other" sheetId="2" r:id="s2"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels(&[
                ("s1", "worksheet", "worksheets/sheet1.xml"),
                ("s2", "worksheet", "worksheets/sheet2.xml"),
            ]),
        ),
        ("xl/worksheets/sheet1.xml", sheet(r#"<drawing r:id="d1"/>"#)),
        ("xl/worksheets/sheet2.xml", sheet("")),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels(&[("d1", "drawing", "../drawings/drawing1.xml")]),
        ),
        (
            "xl/drawings/drawing1.xml",
            format!(
                r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="{DRAW}" xmlns:r="{REL}">{drawing}</xdr:wsDr>"#
            ),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            rels(&[
                ("i1", "image", "../media/image1.png"),
                ("c1", "chart", "../charts/chart1.xml"),
            ]),
        ),
        ("xl/media/image1.png", "image".into()),
        (
            "xl/charts/chart1.xml",
            format!(
                r#"<c:chartSpace xmlns:c="{CHART}" xmlns:a="{DRAW}" xmlns:r="{REL}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart><c:userShapes r:id="u1"/></c:chartSpace>"#
            ),
        ),
        (
            "xl/charts/_rels/chart1.xml.rels",
            rels(&[("u1", "chartUserShapes", "../drawings/drawing2.xml")]),
        ),
        (
            "xl/drawings/drawing2.xml",
            format!(
                r#"<c:userShapes xmlns:c="{CHART}" xmlns:a="{DRAW}"><cdr:relSizeAnchor xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.5</cdr:x><cdr:y>0.3</cdr:y></cdr:to><cdr:sp macro="" textlink="{}"><cdr:nvSpPr><cdr:cNvPr id="2" name="Box"/><cdr:cNvSpPr/></cdr:nvSpPr><cdr:spPr/><cdr:txBody><a:bodyPr/><a:p><a:r><a:t>shown</a:t></a:r></a:p></cdr:txBody></cdr:sp></cdr:relSizeAnchor></c:userShapes>"#,
                SOURCE[3]
            ),
        ),
    ];
    let parts: Vec<(String, Vec<u8>)> = parts
        .into_iter()
        .map(|(name, text)| (name.to_owned(), text.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The file with `from` replaced by `to` in the part at `path`.
fn file_with(path: &str, from: &str, to: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&file()).unwrap();
    let (_, part) = parts.iter_mut().find(|(name, _)| name == path).unwrap();
    let text = String::from_utf8(std::mem::take(part)).unwrap();
    assert!(text.contains(from), "{path}");
    *part = text.replace(from, to).into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The saved links of the two boxes, the picture of a range and the box over the chart.
fn links(book: &Workbook) -> [String; 4] {
    let parts = ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
    let text = |path: &str| {
        let part = parts.iter().find(|(name, _)| name == path);
        String::from_utf8(part.unwrap().1.clone()).unwrap()
    };
    let named = |text: &str, name: &str| -> Vec<String> {
        let start = format!(r#"{name}=""#);
        let after = text.split(&start).skip(1);
        after
            .map(|rest| rest.split('"').next().unwrap().replace("&apos;", "'"))
            .collect()
    };
    let (sheet, chart) = (
        text("xl/drawings/drawing1.xml"),
        text("xl/drawings/drawing2.xml"),
    );
    assert_eq!(sheet.matches("<a:t>shown</a:t>").count(), 3);
    let boxes = named(&sheet, "textlink");
    assert_eq!((boxes.len(), boxes[2].as_str()), (3, ""));
    [
        boxes[0].clone(),
        boxes[1].clone(),
        named(&sheet, "cellRange").remove(0),
        named(&chart, "textlink").remove(0),
    ]
}

#[test]
fn a_link_follows_its_cells_through_every_edit_and_back() {
    let options = CalculationOptions::default();
    let row = |sheet, at| Op::InsertRows {
        sheet,
        at,
        count: 1,
    };
    let delete = |at, count| Op::DeleteRows {
        sheet: DATA,
        at,
        count,
    };
    let name = |sheet, name: &str| Op::RenameSheet {
        sheet,
        name: name.into(),
    };
    let rename = || name(DATA, "Q1 & Q2");
    let cases: [(&str, Vec<Op>, [&str; 4]); 12] = [
        (
            "a row above",
            vec![row(DATA, 1)],
            ["$B$6", "Other!$B$5", "$A$5:$B$6", "Data!$B$6"],
        ),
        ("a row below", vec![row(DATA, 7)], SOURCE),
        (
            "a column before",
            vec![Op::InsertCols {
                sheet: DATA,
                at: 0,
                count: 1,
            }],
            ["$C$5", "Other!$B$5", "$B$4:$C$5", "Data!$C$5"],
        ),
        (
            "a row on the other sheet",
            vec![row(OTHER, 1)],
            ["$B$5", "Other!$B$6", "$A$4:$B$5", "Data!$B$5"],
        ),
        (
            "its row deleted",
            vec![delete(4, 1)],
            ["#REF!", "Other!$B$5", "$A$4:$B$4", "Data!#REF!"],
        ),
        (
            "all its rows deleted",
            vec![delete(3, 2)],
            ["#REF!", "Other!$B$5", "#REF!", "Data!#REF!"],
        ),
        (
            "a row above deleted",
            vec![delete(0, 1)],
            ["$B$4", "Other!$B$5", "$A$3:$B$4", "Data!$B$4"],
        ),
        (
            "the sheet renamed",
            vec![rename()],
            ["$B$5", "Other!$B$5", "$A$4:$B$5", "'Q1 &amp; Q2'!$B$5"],
        ),
        (
            "an apostrophe in the name",
            vec![name(DATA, "It's")],
            ["$B$5", "Other!$B$5", "$A$4:$B$5", "'It''s'!$B$5"],
        ),
        (
            "the two names swapped",
            vec![name(DATA, "x"), name(OTHER, "Data"), name(DATA, "Other")],
            ["$B$5", "Data!$B$5", "$A$4:$B$5", "Other!$B$5"],
        ),
        (
            "renamed and a row above",
            vec![rename(), row(DATA, 1)],
            ["$B$6", "Other!$B$5", "$A$5:$B$6", "'Q1 &amp; Q2'!$B$6"],
        ),
        (
            "the other sheet removed",
            vec![Op::RemoveSheet { index: 1 }],
            ["$B$5", "#REF!", "$A$4:$B$5", "Data!$B$5"],
        ),
    ];
    for (name, ops, expected) in cases {
        let mut book = Workbook::open(&file()).unwrap();
        book.apply_ops(ops.clone(), options).unwrap();
        assert_eq!(links(&book), expected, "{name}");
        let reopened = Workbook::open(&book.save().unwrap()).unwrap();
        assert_eq!(links(&reopened), expected, "{name}, opened again");
        book.undo(options).unwrap();
        assert_eq!(links(&book), SOURCE, "{name}, undone");
        book.redo(options).unwrap();
        assert_eq!(links(&book), expected, "{name}, redone");

        // the name of a VML element, on a sheet, a macro and a shape, is only a name
        let mut parts = ooxml_opc::unzip_parts(&file()).unwrap();
        for (_, part) in &mut parts {
            let Ok(text) = String::from_utf8(part.clone()) else {
                continue;
            };
            let text = text.replace("Other", "ClientData");
            let text = text.replace(r#"macro="""#, r#"macro="[0]!ClientData""#);
            *part = text
                .replace(r#"name="Box""#, r#"name="ClientData""#)
                .into_bytes();
        }
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut book = Workbook::open(&source).unwrap();
        let ops = ops.into_iter().map(|op| match op {
            Op::RenameSheet { sheet, name } if name == "Other" => Op::RenameSheet {
                sheet,
                name: "ClientData".into(),
            },
            op => op,
        });
        book.apply_ops(ops.collect(), options).unwrap();
        let expected = expected.map(|link| link.replace("Other", "ClientData"));
        assert_eq!(links(&book), expected, "{name}, as ClientData");
    }
}

#[test]
fn a_link_keeps_its_sheet_when_the_new_name_cannot_be_written() {
    let source = file_with("xl/charts/chart1.xml", "Data!", "Other!");
    let mut book = Workbook::open(&source).unwrap();
    let rename = |name: &str| Op::RenameSheet {
        sheet: DATA,
        name: name.into(),
    };
    let options = CalculationOptions::default();
    book.apply_ops(vec![rename("a\u{b}b")], options).unwrap();
    assert_eq!(links(&book), SOURCE);
    Workbook::open(&book.save().unwrap()).unwrap();
    book.apply_ops(vec![rename("New")], options).unwrap();
    let row = Op::InsertRows {
        sheet: DATA,
        at: 1,
        count: 1,
    };
    book.apply_ops(vec![row], options).unwrap();
    assert_eq!(
        links(&book),
        ["$B$6", "Other!$B$5", "$A$5:$B$6", "New!$B$6"]
    );
}

#[test]
fn a_link_into_another_workbook_stays_and_refuses_nothing() {
    let source = file_with("xl/drawings/drawing1.xml", "Other!$B$5", "[1]Other!$B$5");
    let options = CalculationOptions::default();
    let mut book = Workbook::open(&source).unwrap();
    for sheet in [DATA, OTHER] {
        let row = Op::InsertRows {
            sheet,
            at: 1,
            count: 1,
        };
        book.apply_ops(vec![row], options).unwrap();
    }
    assert_eq!(
        links(&book),
        ["$B$6", "[1]Other!$B$5", "$A$5:$B$6", "Data!$B$6"]
    );
}

#[test]
fn an_edit_beside_the_links_leaves_their_parts_as_they_are() {
    let mut book = Workbook::open(&file()).unwrap();
    let source = ooxml_opc::unzip_parts(&file()).unwrap();
    book.apply_ops(
        vec![Op::InsertRows {
            sheet: DATA,
            at: 17,
            count: 2,
        }],
        CalculationOptions::default(),
    )
    .unwrap();
    let saved = ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
    for path in ["xl/drawings/drawing1.xml", "xl/drawings/drawing2.xml"] {
        let part = |parts: &[(String, Vec<u8>)]| {
            let part = parts.iter().find(|(name, _)| name == path);
            part.unwrap().1.clone()
        };
        assert_eq!(part(&saved), part(&source), "{path}");
    }
}
