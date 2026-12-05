use std::collections::BTreeMap;
use std::sync::{Arc, Mutex};

use betteroffice_xlsx::{
    CalculationOptions, CellRef, ProposalEditInput, ProposalRequest, SheetId, Workbook,
};
use serde_json::json;

const EDITED: &str = "xl/worksheets/sheet1.xml";

const SHEET: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" "#,
    r#"mc:Ignorable="x14ac">"#,
    r#"<dimension ref="A1:D5"/>"#,
    r#"<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B3" sqref="B3"/></sheetView></sheetViews>"#,
    r#"<sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/>"#,
    r#"<cols><col min="1" max="1" width="14" customWidth="1"/></cols>"#,
    r#"<sheetData>"#,
    r#"<row r="1" spans="1:4" x14ac:dyDescent="0.25"><c r="A1" s="1" t="s"><v>0</v></c><c r="B1" s="1" t="s"><v>1</v></c><c r="C1" s="1" t="s"><v>2</v></c><c r="D1" s="1" t="s"><v>3</v></c></row>"#,
    r#"<row r="2" spans="1:4" x14ac:dyDescent="0.25"><c r="A2" t="s"><v>4</v></c><c r="B2"><v>3</v></c><c r="C2"><v>12</v></c><c r="D2"><f>C2*2</f><v>24</v></c></row>"#,
    r#"<row r="3" spans="1:4" x14ac:dyDescent="0.25"><c r="A3" t="s"><v>5</v></c><c r="B3"><v>4</v></c><c r="C3"><v>18</v></c><c r="D3"><f>C3*2</f><v>36</v></c></row>"#,
    r#"<row r="4" spans="1:4" x14ac:dyDescent="0.25"><c r="A4" t="s"><v>6</v></c><c r="B4"><v>5</v></c><c r="C4"><v>15</v></c><c r="D4"><f>C4*2</f><v>30</v></c></row>"#,
    r#"<row r="5" spans="1:4" x14ac:dyDescent="0.25"><c r="A5" t="s"><v>7</v></c><c r="B5"><v>6</v></c><c r="C5"><v>24</v></c><c r="D5"><f>C5*2</f><v>48</v></c></row>"#,
    r#"</sheetData>"#,
    r#"<conditionalFormatting sqref="C2:C5"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{00000000-000E-0000-0000-000001000000}</x14:id></ext></extLst></cfRule></conditionalFormatting>"#,
    r#"<dataValidations count="1"><dataValidation type="whole" allowBlank="1" showErrorMessage="1" sqref="B2:B5"><formula1>0</formula1><formula2>100</formula2></dataValidation></dataValidations>"#,
    r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#,
    r#"<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>"#,
    r#"<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">"#,
    r#"<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">"#,
    r#"<x14:cfRule type="dataBar" id="{00000000-000E-0000-0000-000001000000}"><x14:dataBar minLength="0" maxLength="100" gradient="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule>"#,
    r#"<xm:sqref>C2:C5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#,
    r#"</worksheet>"#,
);

const OTHER: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" "#,
    r#"mc:Ignorable="x14ac"><dimension ref="A1"/>"#,
    r#"<sheetViews><sheetView workbookViewId="0"/></sheetViews>"#,
    r#"<sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/>"#,
    r#"<sheetData><row r="1" spans="1:1" x14ac:dyDescent="0.25"><c r="A1" t="s"><v>0</v></c></row></sheetData>"#,
    r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#,
    r#"</worksheet>"#,
);

const CHART: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
    r#"<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>"#,
    r#"<c:ser><c:idx val="0"/><c:order val="0"/>"#,
    r#"<c:tx><c:strRef><c:f>Data!$C$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx>"#,
    r#"<c:cat><c:strRef><c:f>Data!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt><c:pt idx="3"><c:v>Q4</c:v></c:pt></c:strCache></c:strRef></c:cat>"#,
    r#"<c:val><c:numRef><c:f>Data!$C$2:$C$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt><c:pt idx="2"><c:v>15</c:v></c:pt><c:pt idx="3"><c:v>24</c:v></c:pt></c:numCache></c:numRef></c:val>"#,
    r#"</c:ser><c:axId val="1001"/><c:axId val="1002"/></c:barChart>"#,
    r#"<c:catAx><c:axId val="1001"/><c:axPos val="b"/><c:crossAx val="1002"/></c:catAx>"#,
    r#"<c:valAx><c:axId val="1002"/><c:axPos val="l"/><c:crossAx val="1001"/></c:valAx>"#,
    r#"</c:plotArea></c:chart></c:chartSpace>"#,
);

fn package() -> Vec<u8> {
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let header = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
    let relationships = |entries: &[(&str, &str, &str)]| {
        let entries = entries
            .iter()
            .map(|(id, kind, target)| {
                format!(r#"<Relationship Id="{id}" Type="{rel}/{kind}" Target="{target}"/>"#)
            })
            .collect::<String>();
        format!(
            r#"{header}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#
        )
    };
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                concat!(
                    r#"{header}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                    r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                    r#"<Default Extension="xml" ContentType="application/xml"/>"#,
                    r#"<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>"#,
                    r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
                    r#"<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
                    r#"<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
                    r#"<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>"#,
                    r#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#,
                    r#"<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>"#,
                    r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>"#,
                    r#"<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#,
                    r#"<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>"#,
                    r#"</Types>"#,
                ),
                header = header,
            ),
        ),
        (
            "_rels/.rels",
            relationships(&[("rId1", "officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                concat!(
                    r#"{header}<workbook xmlns="{main}" xmlns:r="{rel}">"#,
                    r#"<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12300"/></bookViews>"#,
                    r#"<sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets>"#,
                    r#"<definedNames><definedName name="Revenue">Data!$C$2:$C$5</definedName></definedNames>"#,
                    r#"<calcPr calcId="191029"/></workbook>"#,
                ),
                header = header,
                main = main,
                rel = rel,
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                ("rId1", "worksheet", "worksheets/sheet1.xml"),
                ("rId2", "worksheet", "worksheets/sheet2.xml"),
                ("rId3", "styles", "styles.xml"),
                ("rId4", "sharedStrings", "sharedStrings.xml"),
                ("rId5", "calcChain", "calcChain.xml"),
            ]),
        ),
        (
            "xl/styles.xml",
            format!(
                concat!(
                    r#"{header}<styleSheet xmlns="{main}">"#,
                    r#"<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>"#,
                    r#"<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>"#,
                    r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
                    r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
                    r#"<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>"#,
                    r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#,
                    r#"<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2"/></styleSheet>"#,
                ),
                header = header,
                main = main,
            ),
        ),
        (
            "xl/sharedStrings.xml",
            format!(
                concat!(
                    r#"{header}<sst xmlns="{main}" count="9" uniqueCount="8">"#,
                    r#"<si><t>Quarter</t></si><si><t>Units</t></si><si><t>Revenue</t></si><si><t>Double</t></si>"#,
                    r#"<si><t>Q1</t></si><si><t>Q2</t></si><si><t>Q3</t></si><si><t>Q4</t></si></sst>"#,
                ),
                header = header,
                main = main,
            ),
        ),
        (
            "xl/calcChain.xml",
            format!(
                r#"{header}<calcChain xmlns="{main}"><c r="D2" i="1"/><c r="D3"/><c r="D4"/><c r="D5"/></calcChain>"#
            ),
        ),
        ("xl/worksheets/sheet1.xml", SHEET.to_owned()),
        ("xl/worksheets/sheet2.xml", OTHER.to_owned()),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships(&[
                ("rId1", "drawing", "../drawings/drawing1.xml"),
                ("rId2", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
                ("rId3", "comments", "../comments1.xml"),
            ]),
        ),
        (
            "xl/drawings/drawing1.xml",
            format!(
                concat!(
                    r#"{header}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="{rel}">"#,
                    r#"<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"#,
                    r#"<xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#,
                    r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"#,
                    r#"<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>"#,
                    r#"<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic>"#,
                    r#"</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
                ),
                header = header,
                rel = rel,
            ),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            relationships(&[("rId1", "chart", "../charts/chart1.xml")]),
        ),
        ("xl/charts/chart1.xml", CHART.to_owned()),
        (
            "xl/comments1.xml",
            format!(
                r#"{header}<comments xmlns="{main}"><authors><author>Reviewer</author></authors><commentList><comment ref="C3" authorId="0"><text><r><rPr><b/><sz val="9"/></rPr><t>Reviewer:</t></r><r><t xml:space="preserve"> check Q2</t></r></text></comment></commentList></comments>"#
            ),
        ),
        (
            "xl/drawings/vmlDrawing1.vml",
            concat!(
                r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">"#,
                r#"<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>"#,
                r#"<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>"#,
                r##"<v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">"##,
                r#"<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>2</x:Column></x:ClientData></v:shape></xml>"#,
            )
            .to_owned(),
        ),
    ]
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn cell(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn options() -> CalculationOptions {
    CalculationOptions::default()
}

fn saved(workbook: &Workbook) -> BTreeMap<String, Vec<u8>> {
    let (bytes, warnings) = workbook.save_with_warnings().unwrap();
    assert_eq!(warnings, []);
    parts(&bytes)
}

fn edit(workbook: &mut Workbook, edits: &[(&str, &str)]) {
    for (address, input) in edits {
        workbook
            .edit_cell(SheetId(0), cell(address), input, options())
            .unwrap();
    }
}

fn direct(source: &[u8], edits: &[(&str, &str)]) -> BTreeMap<String, Vec<u8>> {
    let mut workbook = Workbook::open(source).unwrap();
    edit(&mut workbook, edits);
    saved(&workbook)
}

fn batch(source: &[u8], address: &str, input: f64) -> BTreeMap<String, Vec<u8>> {
    let mut workbook = Workbook::open(source).unwrap();
    let request = json!({
        "expectVersion": workbook.version(),
        "source": "agent",
        "steps": [{
            "op": "setCellValues",
            "target": { "sheetId": "sheet:0", "range": { "kind": "a1", "a1": address } },
            "values": [[{ "kind": "number", "value": input }]]
        }]
    });
    workbook.apply_edits_json(&request.to_string()).unwrap();
    saved(&workbook)
}

fn proposal(source: &[u8], address: &str, input: &str) -> BTreeMap<String, Vec<u8>> {
    let mut workbook = Workbook::open(source).unwrap();
    let id = workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell(address),
                    input: input.into(),
                    number_format: None,
                }],
            },
            options(),
        )
        .unwrap()
        .id;
    workbook.accept_proposal(&id, false, options()).unwrap();
    saved(&workbook)
}

fn remote(source: &[u8], edits: &[(&str, &str)]) -> BTreeMap<String, Vec<u8>> {
    let mut local = Workbook::open_collaborative(source, 1).unwrap();
    let mut peer = Workbook::open_collaborative(source, 2).unwrap();
    let updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&updates);
    let _subscription = local
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    edit(&mut local, edits);
    for update in updates.lock().unwrap().iter() {
        peer.apply_update_v1(update, options()).unwrap();
    }
    saved(&peer)
}

fn changed(before: &BTreeMap<String, Vec<u8>>, after: &BTreeMap<String, Vec<u8>>) -> Vec<String> {
    before
        .keys()
        .chain(after.keys())
        .filter(|name| before.get(*name) != after.get(*name))
        .cloned()
        .collect::<std::collections::BTreeSet<_>>()
        .into_iter()
        .collect()
}

fn census(parts: &BTreeMap<String, Vec<u8>>, part: &str) -> ooxml_fidelity::Census {
    ooxml_fidelity::element_census(&[(part.to_owned(), parts[part].clone())]).unwrap()
}

#[test]
fn every_edit_path_saves_the_same_surgical_package() {
    let source = package();
    let before = parts(&source);
    let direct = direct(&source, &[("B3", "42")]);
    let saves = [
        ("apply_edits", batch(&source, "B3", 42.0)),
        ("accept_proposal", proposal(&source, "B3", "42")),
        ("remote update", remote(&source, &[("B3", "42")])),
    ];

    assert_eq!(
        changed(&before, &direct),
        [
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
            "xl/calcChain.xml",
            "xl/workbook.xml",
            EDITED,
        ]
    );
    assert_eq!(
        String::from_utf8(direct[EDITED].clone()).unwrap(),
        SHEET.replace(r#"<c r="B3"><v>4</v></c>"#, r#"<c r="B3"><v>42</v></c>"#)
    );
    assert_eq!(
        ooxml_fidelity::losses(&census(&before, EDITED), &census(&direct, EDITED)),
        []
    );
    for (path, saved) in saves {
        assert_eq!(changed(&direct, &saved), Vec::<String>::new(), "{path}");
    }
}

#[test]
fn a_remote_text_edit_keeps_shared_strings_and_row_markup() {
    let source = package();
    let expected = direct(&source, &[("A3", "Q2b")]);
    assert_eq!(
        changed(&expected, &remote(&source, &[("A3", "Q2b")])),
        Vec::<String>::new()
    );
    assert_eq!(
        String::from_utf8(expected[EDITED].clone()).unwrap(),
        SHEET.replace(
            r#"<c r="A3" t="s"><v>5</v></c>"#,
            r#"<c r="A3" t="inlineStr"><is><t xml:space="preserve">Q2b</t></is></c>"#
        )
    );
}

#[test]
fn successive_remote_updates_stay_surgical() {
    let source = package();
    let edits = [("B2", "7"), ("C4", "16"), ("B3", "42")];
    assert_eq!(
        changed(&direct(&source, &edits), &remote(&source, &edits)),
        Vec::<String>::new()
    );
}

#[test]
fn collaborative_undo_redo_and_snapshot_restore_stay_surgical() {
    let source = package();
    let mut local = Workbook::open_collaborative(&source, 1).unwrap();
    edit(&mut local, &[("B2", "7"), ("B3", "42")]);
    let both = direct(&source, &[("B2", "7"), ("B3", "42")]);

    let mut restored = Workbook::open_collaborative(&source, 3).unwrap();
    assert!(
        restored
            .apply_update_v1(&local.encode_state_as_update_v1(), options())
            .unwrap()
            .applied
    );
    assert_eq!(changed(&both, &saved(&restored)), Vec::<String>::new());

    assert!(local.undo(options()).unwrap().applied);
    assert_eq!(
        changed(&direct(&source, &[("B2", "7")]), &saved(&local)),
        Vec::<String>::new()
    );
    assert!(local.redo(options()).unwrap().applied);
    assert_eq!(changed(&both, &saved(&local)), Vec::<String>::new());
}
