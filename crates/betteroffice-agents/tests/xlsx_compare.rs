use betteroffice_agents::xlsx::{Comparison, ProposeCellsRequest};
use betteroffice_agents::{CompareOptions, XlsxAgentWorkbook, attach_xlsx, open_xlsx};
use betteroffice_xlsx::Workbook;

const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CELLS: &str = r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="str"><v>text</v></c><c r="C1"><f>A1*2</f><v>2</v></c><c r="D1" s="1"><v>42</v></c></row>"#;
const TABLE: &str =
    r#"<row r="8"><c r="K8" t="str"><v>Head</v></c></row><row r="9"><c r="K9"><v>1</v></c></row>"#;

/// Two sheets with one thing of each kind on the first, after `changes` to their XML.
fn book(changes: &[(&str, &str)]) -> XlsxAgentWorkbook {
    let kind = |part: &str, kind: &str| {
        format!(
            r#"<Override PartName="/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>"#
        )
    };
    let rels = |links: &[(&str, &str, &str)]| {
        let links = links.iter().map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{RELS}/{kind}" Target="{target}"/>"#)
        });
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>"#,
            links.collect::<String>()
        )
    };
    let mut parts = vec![
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{}{}{}{}{}{}{}{}</Types>"#,
                kind("xl/theme/theme1", "theme"),
                kind("xl/workbook", "spreadsheetml.sheet.main"),
                kind("xl/worksheets/sheet1", "spreadsheetml.worksheet"),
                kind("xl/worksheets/sheet2", "spreadsheetml.worksheet"),
                kind("xl/styles", "spreadsheetml.styles"),
                kind("xl/tables/table1", "spreadsheetml.table"),
                kind("xl/drawings/drawing1", "drawing"),
                kind("xl/charts/chart1", "drawingml.chart"),
            ),
        ),
        (
            "_rels/.rels",
            rels(&[("doc", "officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><workbookPr date1904="0"/><sheets><sheet name="Data" sheetId="1" r:id="s1"/><sheet name="Other" sheetId="2" r:id="s2"/></sheets><definedNames><definedName name="Total">Data!$C$1</definedName></definedNames></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels(&[
                ("s1", "worksheet", "worksheets/sheet1.xml"),
                ("s2", "worksheet", "worksheets/sheet2.xml"),
                ("styles", "styles", "styles.xml"),
                ("theme", "theme", "theme/theme1.xml"),
            ]),
        ),
        (
            "xl/theme/theme1.xml",
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Office"><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>"#.to_owned(),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN}"><fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/><xf numFmtId="27" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}" xmlns:r="{RELS}"><cols><col min="5" max="5" width="20" customWidth="1"/></cols><sheetData>{CELLS}{TABLE}</sheetData><mergeCells count="1"><mergeCell ref="F1:F2"/></mergeCells><conditionalFormatting sqref="A1"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting><hyperlinks><hyperlink ref="B1" location="Other!A1" tooltip="Old"/></hyperlinks><headerFooter><oddFooter>Page</oddFooter></headerFooter><drawing r:id="drawing"/><tableParts count="1"><tablePart r:id="table"/></tableParts></worksheet>"#
            ),
        ),
        (
            "xl/worksheets/sheet2.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels(&[
                ("table", "table", "../tables/table1.xml"),
                ("drawing", "drawing", "../drawings/drawing1.xml"),
            ]),
        ),
        (
            "xl/tables/table1.xml",
            format!(r#"<table xmlns="{MAIN}" id="1" name="List" displayName="List" ref="K8:K9"><tableColumns count="1"><tableColumn id="1" name="Head"/></tableColumns></table>"#),
        ),
        (
            "xl/drawings/drawing1.xml",
            format!(
                r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{RELS}"><xdr:twoCellAnchor><xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="chart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#
            ),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            rels(&[("chart", "chart", "../charts/chart1.xml")]),
        ),
        (
            "xl/charts/chart1.xml",
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Data!$A$1</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#.to_owned(),
        ),
    ];
    for (from, to) in changes {
        let part = parts.iter_mut().find(|(_, xml)| xml.contains(from));
        let (_, xml) = part.unwrap_or_else(|| panic!("no {from}"));
        *xml = xml.replacen(from, to, 1);
    }
    let parts = parts.into_iter();
    let parts: Vec<_> = parts
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    open_xlsx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn compare(book: &XlsxAgentWorkbook, revised: &XlsxAgentWorkbook) -> Comparison {
    let options = CompareOptions {
        author: "Agent".into(),
        note: None,
    };
    book.compare(revised, &options).unwrap()
}

fn accept(book: &mut XlsxAgentWorkbook, requests: Vec<ProposeCellsRequest>) {
    for request in requests {
        let id = book.propose_cells(request).unwrap().id;
        book.accept(&id).unwrap();
    }
}

fn reopen(book: &XlsxAgentWorkbook) -> XlsxAgentWorkbook {
    open_xlsx(&book.export(None).unwrap()).unwrap()
}

fn codes(found: &Comparison) -> Vec<&str> {
    found.differences.iter().map(|d| d.code.as_str()).collect()
}

fn inputs(found: &Comparison) -> Vec<(&str, &str)> {
    let edits = found.requests.iter().flat_map(|request| &request.edits);
    edits.map(|e| (e.cell.as_str(), e.input.as_str())).collect()
}

/// Where a new content is not requested.
fn refused(found: &Comparison) -> Vec<&str> {
    let cells = found.differences.iter().filter(|d| d.code == "CELL_INPUT");
    cells.map(|d| &*d.anchor.as_ref().unwrap().range).collect()
}

fn rows(count: usize, value: usize) -> String {
    (1..=count)
        .map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}"><v>{}</v></c></row>"#,
                row * value
            )
        })
        .collect()
}

#[test]
fn all_requests_accepted_give_the_revised_cells() {
    let mut old = book(&[]);
    let cells = r#"<row r="1"><c r="A1"><v>1.5</v></c><c r="B1" t="str"><v>007</v></c><c r="C1"><f>A1*3</f><v>4.5</v></c><c r="D1" s="1" t="str"><v>43</v></c><c r="E1" t="b"><v>1</v></c></row><row r="3"><c r="A3" t="str"><v>=not a formula</v></c><c r="B3" t="str"><v>'quoted</v></c><c r="C3" t="str"><v>two
lines 😀</v></c></row>"#;
    let new = book(&[(CELLS, cells), ("<v>7</v>", "")]);
    let before = old.export(None).unwrap();
    let found = compare(&old, &new);
    assert_eq!(codes(&found), Vec::<&str>::new());
    let cells: Vec<_> = inputs(&found).into_iter().map(|(cell, _)| cell).collect();
    assert_eq!(
        cells,
        ["A1", "B1", "C1", "D1", "E1", "A3", "B3", "C3", "A1"]
    );
    assert!(!found.truncated);
    assert_eq!(old.export(None).unwrap(), before);

    accept(&mut old, found.requests);
    for old in [&old, &reopen(&old)] {
        let left = compare(old, &new);
        assert_eq!((left.requests.len(), codes(&left)), (0, Vec::new()));
    }
}

/// What a request would turn into something else stays a difference.
#[test]
fn a_number_in_a_text_cell_is_not_requested() {
    let old = book(&[]);
    let found = compare(&old, &book(&[("<v>42</v>", "<v>43</v>")]));
    assert_eq!(
        (inputs(&found), codes(&found)),
        (Vec::new(), vec!["CELL_INPUT"])
    );
    let found = compare(&old, &book(&[(r#"<c r="D1" s="1">"#, r#"<c r="D1">"#)]));
    assert_eq!(
        (inputs(&found), codes(&found)),
        (Vec::new(), vec!["CELL_FORMATS"])
    );
    let found = compare(&old, &book(&[("<v>text</v>", "<v>a_x0001_b</v>")]));
    assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["B1"]));
}

#[test]
fn numbers_in_text_cells_do_not_hide_later_edits() {
    let open = |value| {
        let rows: String = (10..3010)
            .map(|r| format!(r#"<row r="{r}"><c r="A{r}" s="1"><v>{value}</v></c></row>"#))
            .collect();
        let end = format!(
            r#"{rows}<row r="3010"><c r="A3010"><v>{value}</v></c></row><row r="3011"><c r="B3011"><v>{value}</v></c></row></sheetData>"#
        );
        book(&[("</sheetData>", &end)])
    };
    let (mut old, new) = (open(1), open(2));
    let found = compare(&old, &new);
    assert_eq!(inputs(&found), [("A3010", "2"), ("B3011", "2")]);
    assert_eq!(refused(&found), ["A10:A3009"]);
    assert!(!found.truncated);
    assert!(found.differences[0].message.contains("something else"));
    accept(&mut old, found.requests);
    assert!(compare(&reopen(&old), &new).requests.is_empty());
}

#[test]
fn changes_far_apart_keep_their_own_contents() {
    let rows = [10, 26, 43, 4_096, 4_097, 4_113, 8_192, 8_193];
    let open = |value: usize| {
        let cells = rows.map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}"><v>{}</v></c></row>"#,
                row * value
            )
        });
        book(&[(TABLE, ""), (CELLS, &cells.concat())])
    };
    let found = compare(&open(1), &open(2));
    let expected = rows.map(|row| (format!("A{row}"), (row * 2).to_string()));
    let expected = expected
        .each_ref()
        .map(|(cell, input)| (cell.as_str(), input.as_str()));
    assert_eq!(inputs(&found), expected);
}

#[test]
fn merged_followers_do_not_hide_later_edits() {
    let merges: String = (10..610)
        .step_by(2)
        .map(|r| format!(r#"<mergeCell ref="A{r}:B{r}"/>"#))
        .collect();
    let rows: String = (10..610)
        .step_by(2)
        .map(|r| format!(r#"<row r="{r}"><c r="B{r}"><v>1</v></c></row>"#))
        .collect();
    let from = r#"</sheetData><mergeCells count="1"><mergeCell ref="F1:F2"/></mergeCells>"#;
    let before = format!(r#"</sheetData><mergeCells count="300">{merges}</mergeCells>"#);
    let after = format!(
        r#"{rows}<row r="610"><c r="A610"><v>2</v></c></row><row r="611"><c r="B611"><v>3</v></c></row></sheetData>"#
    );
    let mut old = book(&[(from, &before)]);
    let new = book(&[(from, &after)]);
    let found = compare(&old, &new);
    assert_eq!(inputs(&found), [("A610", "2"), ("B611", "3")]);
    assert_eq!(found.differences.len(), 256);
    assert!(found.truncated);
    assert_eq!(found.differences[0].code, "MERGED_CELLS");
    assert_eq!(found.differences[1].code, "CELL_INPUT");
    assert!(found.differences[1].message.contains("merged cell"));
    accept(&mut old, found.requests);
    assert!(compare(&reopen(&old), &new).requests.is_empty());
}

#[test]
fn what_no_request_can_carry_is_a_difference() {
    let cases = [
        (r#"<c r="A1">"#, r#"<c r="A1" s="2">"#, "CELL_FORMATS"),
        (r#"<c r="A1">"#, r#"<c r="A1" s="3">"#, "CELL_FORMATS"),
        (r#"tooltip="Old""#, r#"tooltip="New""#, "HYPERLINKS"),
        ("Data!$C$1", "Data!$B$1", "DEFINED_NAMES"),
        ("F1:F2", "F1:F3", "MERGED_CELLS"),
        (
            "<mergeCells",
            r#"<autoFilter ref="A1:D1"/><mergeCells"#,
            "FILTER",
        ),
        ("4472C4", "4472C5", "THEME"),
        (
            "</cellXfs>",
            r#"</cellXfs><colors><indexedColors><rgbColor rgb="00123456"/></indexedColors></colors>"#,
            "PALETTE",
        ),
        (r#"width="20""#, r#"width="30""#, "SHEET_LAYOUT"),
        (
            "<formula>5</formula>",
            "<formula>6</formula>",
            "CONDITIONAL_FORMATS",
        ),
        (
            r#"operator="greaterThan""#,
            r#"operator="greaterThan" stopIfTrue="1""#,
            "CONDITIONAL_FORMATS",
        ),
        (
            r#"operator="greaterThan""#,
            r#"operator="greaterThan" stopIfTrue="true""#,
            "CONDITIONAL_FORMATS",
        ),
        ("Page</oddFooter>", "Side</oddFooter>", "HEADER_FOOTER"),
        (r#"displayName="List""#, r#"displayName="Items""#, "TABLES"),
        ("<a:t>Sales", "<a:t>Costs", "CHARTS"),
        ("<xdr:col>7", "<xdr:col>6", "CHARTS"),
        (r#"date1904="0""#, r#"date1904="1""#, "CALCULATION"),
        (r#"name="Other""#, r#"name="other""#, "SHEET_NAME"),
        (
            r#"name="Other""#,
            r#"name="Other" state="hidden""#,
            "SHEET_STATE",
        ),
        (
            "<mergeCells",
            r#"<sheetProtection sheet="1"/><mergeCells"#,
            "SHEET_STATE",
        ),
        (
            r#"<row r="9">"#,
            r#"<row r="9" s="2" customFormat="1">"#,
            "LINE_FORMATS",
        ),
    ];
    let old = book(&[]);
    assert_eq!(codes(&compare(&old, &old)), Vec::<&str>::new());
    let stops = ["1", "true"].map(|stop| {
        let to = format!(r#"operator="greaterThan" stopIfTrue="{stop}""#);
        book(&[(r#"operator="greaterThan""#, &to)])
    });
    assert_eq!(codes(&compare(&stops[0], &stops[1])), Vec::<&str>::new());
    let black =
        r#"</cellXfs><colors><indexedColors><rgbColor rgb="00000000"/></indexedColors></colors>"#;
    let usual = book(&[("</cellXfs>", black)]);
    assert_eq!(codes(&compare(&old, &usual)), Vec::<&str>::new());
    for (from, to, code) in cases {
        let found = compare(&old, &book(&[(from, to)]));
        assert_eq!(
            (inputs(&found), codes(&found)),
            (Vec::new(), vec![code]),
            "{to}"
        );
    }
    let [data, other] = [
        r#"<sheet name="Data" sheetId="1" r:id="s1"/>"#,
        r#"<sheet name="Other" sheetId="2" r:id="s2"/>"#,
    ];
    let both = format!("{data}{other}");
    let found = compare(&old, &book(&[(&*both, &*format!("{other}{data}"))]));
    assert_eq!(codes(&found), ["SHEET_ORDER"]);
    let one = book(&[(other, "")]);
    assert_eq!(codes(&compare(&old, &one)), ["SHEET_REMOVED"]);
    assert_eq!(codes(&compare(&one, &old)), ["SHEET_ADDED"]);
    let cache = book(&[("<c:v>3</c:v>", "<c:v>4</c:v>")]);
    assert_eq!(codes(&compare(&old, &cache)), Vec::<&str>::new());
}

#[test]
fn locked_cells_of_a_protected_sheet_are_differences() {
    let protection = ("<mergeCells", r#"<sheetProtection sheet="1"/><mergeCells"#);
    let open = |last: usize, value: usize| {
        let cells = format!(
            r#"{}<row r="700"><c r="A700" s="4"><v>{value}</v></c></row>"#,
            rows(last, value)
        );
        book(&[protection, (TABLE, ""), (CELLS, &cells)])
    };
    let mut old = open(100, 1);
    let found = compare(&old, &open(100, 2));
    assert_eq!(inputs(&found), [("A700", "2")]);
    assert_eq!(refused(&found), ["A1:A100"]);
    accept(&mut old, found.requests);
    assert!(compare(&old, &open(100, 2)).requests.is_empty());
}

#[test]
fn results_of_an_array_formula_are_not_requested() {
    let array = |last: usize| {
        let cells = format!(
            r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">C1:C3*{last}</f><v>1</v></c></row><row r="2"><c r="A2"><v>{last}</v></c></row><row r="3"><c r="A3"><v>{last}</v></c></row>"#
        );
        book(&[(CELLS, &cells)])
    };
    let found = compare(&array(1), &array(2));
    assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["A1"]));
}

/// Some programs store only the first cell of an array formula.
#[test]
fn a_cell_that_an_array_formula_fills_there_is_not_cleared() {
    let old = r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="A3"><v>99</v></c></row>"#;
    let new = r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">C1:C3*2</f><v>0</v></c></row>"#;
    let found = compare(&book(&[(CELLS, old)]), &book(&[(CELLS, new)]));
    assert_eq!(
        (inputs(&found), refused(&found)),
        (vec![], vec!["A1", "A3"])
    );
    let message = &found.differences.last().unwrap().message;
    assert!(message.contains("array formula"), "{message}");
}

#[test]
fn many_changes_come_in_several_comparisons() {
    let filled = |value| book(&[(TABLE, ""), (CELLS, &rows(2_100, value))]);
    let (mut old, new) = (filled(1), filled(2));
    let first = compare(&old, &new);
    assert_eq!(first.differences, []);
    assert_eq!((inputs(&first).len(), first.truncated), (2_048, true));
    accept(&mut old, first.requests);
    let second = compare(&old, &new);
    assert_eq!((inputs(&second).len(), second.truncated), (52, false));
    accept(&mut old, second.requests);
    assert!(compare(&old, &new).requests.is_empty());
}

#[test]
fn what_waits_for_the_last_changes_comes_in_the_next_comparison() {
    let open = |size: usize, last: usize, value: usize| {
        let rows: String = (4..=2_051)
            .map(|row| format!(r#"<row r="{row}"><c r="A{row}"><v>{value}</v></c></row>"#))
            .collect();
        let cells = format!(
            r#"<row r="2"><c r="A2"><f t="array" ref="A2:A{last}">_xlfn.SEQUENCE(B3000)</f><v>1</v></c></row>{rows}<row r="3000"><c r="B3000"><v>{size}</v></c></row>"#
        );
        book(&[(TABLE, ""), (CELLS, &cells)])
    };
    let (mut old, new) = (open(2_050, 2_051, 1), open(2, 3, 7));
    let first = compare(&old, &new);
    assert_eq!(inputs(&first), [("B3000", "2")]);
    assert_eq!((refused(&first), first.truncated), (vec![], true));
    accept(&mut old, first.requests);
    let second = compare(&old, &new);
    assert_eq!((inputs(&second).len(), second.truncated), (2_048, false));
    accept(&mut old, second.requests);
    assert!(compare(&old, &new).requests.is_empty());
}

#[test]
fn an_array_formula_over_more_cells_is_a_difference() {
    let array = |last: usize, third: &str| {
        let cells = format!(
            r#"<row r="1"><c r="A1"><f t="array" ref="A1:A{last}">1</f><v>1</v></c><c r="B1"><v>5</v></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3">{third}</c></row>"#
        );
        book(&[(CELLS, &cells)])
    };
    let new = array(3, "<v>1</v>");
    let found = compare(&array(2, "<f>B1</f><v>5</v>"), &new);
    assert!(found.requests.is_empty());
    assert_eq!(codes(&found), ["CELL_INPUT", "ARRAY_RANGE"]);
    let found = compare(&array(2, ""), &new);
    assert_eq!(
        (inputs(&found), codes(&found)),
        (vec![], vec!["ARRAY_RANGE"])
    );
    let found = compare(&new, &array(1, "<v>9</v>"));
    assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["A2:A3"]));
}

#[test]
fn a_filter_set_here_is_the_same_after_saving() {
    let mut old = book(&[]);
    let book = old.workbook_mut();
    let step = serde_json::json!({
        "op": "setAutoFilter", "enabled": true,
        "target": { "sheetId": book.sheet_ids()[0], "range": { "kind": "a1", "a1": "A1:D1" } }
    });
    let request = serde_json::json!({ "expectVersion": book.version(), "steps": [step] });
    let request = serde_json::from_value(request).unwrap();
    book.apply_edits(&request).unwrap().unwrap();
    assert_eq!(codes(&compare(&old, &reopen(&old))), Vec::<&str>::new());
}

#[test]
fn a_formula_on_what_is_not_here_is_a_difference() {
    let old = book(&[("A1*2", "Other!A1")]);
    for (name, formula) in [
        ("Costs", "Costs!A1"),
        ("My costs", "IFERROR('My costs'!A1,0)"),
    ] {
        let name = format!(r#"name="{name}""#);
        let found = compare(
            &old,
            &book(&[("A1*2", formula), (r#"name="Other""#, &name)]),
        );
        assert!(found.requests.is_empty());
        assert_eq!(
            codes(&found),
            ["SHEET_REMOVED", "SHEET_ADDED", "CELL_INPUT"]
        );
    }
    let rate = r#"<definedNames><definedName name="Rate">Data!$B$1</definedName>"#;
    let new = book(&[("A1*2", "A1*rate"), ("<definedNames>", rate)]);
    let found = compare(&old, &new);
    assert_eq!(
        (inputs(&found), codes(&found)),
        (vec![], vec!["DEFINED_NAMES", "CELL_INPUT"])
    );
}

#[test]
fn requests_are_tried_as_they_are_accepted() {
    let cells = |first: usize, fourth: &str, sixth: usize| {
        let names = ('A'..='Z').map(String::from);
        let names = names.chain(('A'..='F').map(|c| format!("A{c}")));
        let row = names.map(|name| format!(r#"<c r="{name}1"><v>{first}</v></c>"#));
        let cells = format!(
            r#"<row r="1">{}</row><row r="2"><c r="A2"><f t="array" ref="A2:A3">_xlfn.SEQUENCE(A1-A6)</f><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4">{fourth}</c></row><row r="6"><c r="A6"><v>{sixth}</v></c></row>"#,
            row.collect::<String>()
        );
        book(&[(TABLE, ""), (CELLS, &cells)])
    };
    let mut old = cells(2, "", 0);
    let new = cells(3, "<v>7</v>", 1);
    let found = compare(&old, &new);
    let last = found.requests.last().unwrap();
    assert_eq!((&*last.edits[0].cell, last.edits.len()), ("A4", 1));
    assert_eq!((inputs(&found).len(), codes(&found)), (34, vec![]));
    accept(&mut old, found.requests);
    let left = compare(&old, &new);
    assert_eq!((inputs(&left), codes(&left)), (vec![], vec![]));
}

/// Two sheets where `C1` of the first has `formula` with the result 5 in the second one only.
fn formula(formula: &str, changes: &[(&str, &str)]) -> (XlsxAgentWorkbook, XlsxAgentWorkbook) {
    let cell = format!("<f>{formula}</f><v>5</v>");
    let new = [&[("<f>A1*2</f><v>2</v>", cell.as_str())], changes].concat();
    (book(&[]), book(&new))
}

#[test]
fn a_name_counts_where_the_formula_can_see_it() {
    let names = |sheets: &[usize]| -> String {
        let name = |sheet| {
            format!(r#"<definedName name="TaxPct" localSheetId="{sheet}">Data!$A$1</definedName>"#)
        };
        let names = sheets.iter().map(name).collect::<String>();
        format!("<definedNames>{names}")
    };
    let [one, both] = [names(&[0]), names(&[0, 1])];
    let (from, cell) = ("<definedNames>", ("<v>7</v>", "<f>TaxPct</f><v>1</v>"));
    let old = book(&[(from, &one)]);
    let found = compare(&old, &book(&[(from, &both), cell]));
    assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["A1"]));
    let found = compare(&book(&[(from, &both)]), &book(&[(from, &both), cell]));
    assert_eq!(inputs(&found), [("A1", "=TaxPct")]);
    let masked = ("<v>7</v>", "<f>IFERROR(TaxPct,0)</f><v>1</v>");
    let found = compare(&old, &book(&[(from, &both), masked]));
    assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["A1"]));
}

#[test]
fn a_table_and_its_columns_have_to_be_here() {
    let column = [
        ("K8:K9", "K8:L9"),
        (
            r#"count="1"><tableColumn id="1" name="Head"/>"#,
            r#"count="2"><tableColumn id="1" name="Head"/><tableColumn id="2" name="Tax"/>"#,
        ),
        (
            "<v>Head</v></c>",
            r#"<v>Head</v></c><c r="L8" t="str"><v>Tax</v></c>"#,
        ),
        (
            r#"<c r="K9"><v>1</v></c>"#,
            r#"<c r="K9"><v>1</v></c><c r="L9"><v>5</v></c>"#,
        ),
    ];
    for sum in ["SUM(List[Tax])", "IFERROR(SUM(List[Tax]),0)"] {
        let (old, new) = formula(sum, &column);
        assert_eq!(refused(&compare(&old, &new)), ["C1"], "{sum}");
        let found = compare(&book(&column), &new);
        assert_eq!(inputs(&found), [("C1", &*format!("={sum}"))]);
    }

    let table = [
        (r#"displayName="List""#, r#"displayName="Sales""#),
        (r#"name="List""#, r#"name="Sales""#),
    ];
    let (_, new) = formula("SUM(Sales[Head])", &table);
    let old = book(&[(r#"name="Total""#, r#"name="Sales""#)]);
    assert_eq!(refused(&compare(&old, &new)), ["C1"]);
}

#[test]
fn a_column_is_not_a_name_and_an_escape_hides_nothing() {
    let name = r#"<definedNames><definedName name="Head">Data!$A$1</definedName>"#;
    let (old, new) = formula("SUM(List[Head])", &[("<definedNames>", name)]);
    let found = compare(&old, &new);
    assert_eq!(inputs(&found), [("C1", "=SUM(List[Head])")]);
    assert_eq!(codes(&found), ["DEFINED_NAMES"]);

    let header = [
        ("<v>Head</v>", "<v>#Head</v>"),
        (r#"name="Head""#, r##"name="#Head""##),
    ];
    let sum = "SUM(List['#Head])+'New Sheet'!A1";
    let sheet = (r#"name="Other""#, r#"name="New Sheet""#);
    let (_, new) = formula(sum, &[&header[..], &[sheet]].concat());
    assert_eq!(refused(&compare(&book(&header), &new)), ["C1"]);
}

#[test]
fn an_error_that_only_appears_here_is_a_difference() {
    let sheet = [(r#"name="Other""#, r#"name="Costs""#)];
    let (old, new) = formula(r#"INDIRECT("Costs!A1")"#, &sheet);
    let found = compare(&old, &new);
    assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["C1"]));
    let message = &found.differences.last().unwrap().message;
    assert!(message.contains("#REF!"), "{message}");

    for unknown in [r#"WEBSERVICE("https://example.com")"#, "ELSEWHERE(1)"] {
        let (old, new) = formula(unknown, &[]);
        assert_eq!(inputs(&compare(&old, &new)).len(), 1, "{unknown}");
    }
    let old = book(&[]);
    let without = [("<f>A1*2</f><v>2</v>", "<f>1/0</f>")];
    let new = book(&without);
    assert_eq!(inputs(&compare(&old, &new)), [("C1", "=1/0")]);
    let attached = attach_xlsx(Workbook::open(&new.export(None).unwrap()).unwrap());
    let found = compare(&old, &attached);
    assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["C1"]));
    let message = &found.differences[0].message;
    assert!(message.contains("no result"), "{message}");
    let error = r#"<c r="C1" t="e"><f>1/0</f><v>#DIV/0!</v>"#;
    let new = book(&[(r#"<c r="C1"><f>A1*2</f><v>2</v>"#, error)]);
    assert_eq!(inputs(&compare(&old, &new)), [("C1", "=1/0")]);
}

#[test]
fn a_formula_on_another_file_is_a_difference() {
    for other in ["[1]Budget!A1", "[1]!Rate(2)"] {
        let (old, new) = formula(other, &[]);
        let found = compare(&old, &new);
        assert_eq!(refused(&found), ["C1"], "{other}");
        let message = &found.differences[0].message;
        assert!(message.contains("not here"), "{message}");
    }
}

#[test]
fn a_whole_column_of_formulas_is_one_difference() {
    let open = |formula: &str| {
        let rows = (1..=3_000).map(|row| {
            format!(r#"<row r="{row}"><c r="B{row}"><f>{formula}{row}</f><v>1</v></c></row>"#)
        });
        rows.collect::<String>()
    };
    let old = book(&[(TABLE, ""), (CELLS, &open("A"))]);
    let sheet = (r#"name="Other""#, r#"name="Costs""#);
    let new = book(&[(TABLE, ""), (CELLS, &open("Costs!A")), sheet]);
    let found = compare(&old, &new);
    assert_eq!(
        (inputs(&found), refused(&found)),
        (vec![], vec!["B1:B3000"])
    );
    assert!(!found.truncated);
}

#[test]
fn a_trial_has_the_clock_of_an_accepted_request() {
    let cells = |first: usize, fourth: &str| {
        let row = ('A'..='Z').map(String::from);
        let row = row.chain(('A'..='F').map(|c| format!("A{c}")));
        let row = row.map(|name| format!(r#"<c r="{name}1"><v>{first}</v></c>"#));
        let cells = format!(
            r#"<row r="1">{}</row><row r="2"><c r="A2"><f t="array" ref="A2:A3">_xlfn.SEQUENCE(A1+0*TODAY())</f><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4">{fourth}</c></row>"#,
            row.collect::<String>()
        );
        book(&[(TABLE, ""), (CELLS, &cells)])
    };
    let mut old = cells(2, "");
    let new = cells(3, "<v>7</v>");
    let found = compare(&old, &new);
    assert_eq!(refused(&found), ["A4"]);
    accept(&mut old, found.requests);
}

#[test]
fn what_a_dropped_change_blocked_is_tried_again() {
    let open = |last: &str, value: usize, fourth: &str| {
        let names = ('A'..='Z').map(String::from);
        let names = names.chain(('A'..='H').map(|c| format!("A{c}")));
        let names: Vec<_> = names.collect();
        let row = names.iter().map(|name| match &**name {
            "A" => format!(r#"<c r="A1"><f t="array" ref="A1:{last}1">1</f><v>1</v></c>"#),
            _ => format!(r#"<c r="{name}1"><v>{value}</v></c>"#),
        });
        let cells = format!(
            r#"<row r="1">{}</row><row r="2"><c r="A2"><f t="array" ref="A2:A3">_xlfn.SEQUENCE(3-C1)</f><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4">{fourth}</c></row>"#,
            row.collect::<String>()
        );
        book(&[(TABLE, ""), (CELLS, &cells)])
    };
    let mut old = open("B", 1, "");
    let found = compare(&old, &open("AH", 1, "<v>7</v>"));
    assert_eq!(inputs(&found), [("A4", "7")]);
    accept(&mut old, found.requests);
}

#[test]
fn a_cell_is_cleared_only_for_its_own_array() {
    let open = |last: usize, size: usize, third: &str, end: &str| {
        let cells = format!(
            r#"<row r="1"><c r="C1"><f t="array" ref="C1:C{last}">1</f><v>1</v></c><c r="D1"><v>{size}</v></c></row><row r="2"><c r="C2"><v>1</v></c></row><row r="3">{third}<c r="C3">{end}</c></row>"#
        );
        book(&[(TABLE, ""), (CELLS, &cells)])
    };
    let array = r#"<c r="A3"><f t="array" ref="A3:B3">_xlfn.SEQUENCE(1,D1)</f><v>1</v></c><c r="B3"><v>2</v></c>"#;
    let mut old = open(2, 2, array, "<f>D1*0</f><v>0</v>");
    let new = open(3, 3, "", "<v>1</v>");
    let found = compare(&old, &new);
    assert!(!inputs(&found).contains(&("C3", "")), "{found:?}");
    accept(&mut old, found.requests);
}

const END: &str = "</sheetData><mergeCells";

/// `cells` after the last row of the first sheet.
fn below(cells: &str) -> (&'static str, String) {
    (END, format!("{cells}{END}"))
}

#[test]
fn a_renamed_table_column_is_a_difference() {
    let (old, new) = formula(
        "SUM(List[Cost])",
        &[
            (r#"<c r="A1"><v>1</v>"#, r#"<c r="A1"><v>3</v>"#),
            ("<v>Head</v>", "<v>Cost</v>"),
            (r#"name="Head""#, r#"name="Cost""#),
        ],
    );
    let found = compare(&old, &new);
    assert_eq!(inputs(&found), [("A1", "3")]);
    assert_eq!(refused(&found), ["C1", "K8"]);
    assert!(
        found
            .differences
            .iter()
            .any(|d| d.message.contains("header"))
    );

    let mut shared =
        attach_xlsx(Workbook::open_collaborative(&old.export(None).unwrap(), 7).unwrap());
    let found = compare(&shared, &new);
    assert_eq!(refused(&found), ["C1", "K8"]);
    accept(&mut shared, found.requests);
    assert!(compare(&shared, &new).requests.is_empty());
}

#[test]
fn results_of_a_data_table_are_not_requested() {
    let table = |input: &str, results: [u32; 3]| {
        let [a, b, c] = results;
        below(&format!(
            r#"<row r="12"><c r="M12"><f t="dataTable" ref="M12:M14" dt2D="0" dtr="0" r1="{input}"/><v>{a}</v></c></row><row r="13"><c r="M13"><v>{b}</v></c></row><row r="14"><c r="M14"><v>{c}</v></c></row>"#
        ))
    };
    let typed = below(
        r#"<row r="12"><c r="M12"><v>4</v></c></row><row r="13"><c r="M13"><v>5</v></c></row><row r="14"><c r="M14"><v>6</v></c></row>"#,
    );
    let with = |(at, cells): &(&'static str, String), first: &str| {
        let first = format!(r#"<c r="A1"><v>{first}</v>"#);
        book(&[
            (*at, cells.as_str()),
            (r#"<c r="A1"><v>1</v>"#, first.as_str()),
        ])
    };
    let mut old = with(&table("A1", [1, 2, 3]), "1");
    let found = compare(&old, &with(&table("A1", [4, 5, 6]), "3"));
    assert_eq!((inputs(&found), codes(&found)), (vec![("A1", "3")], vec![]));
    accept(&mut old, found.requests);
    let parts = ooxml_opc::unzip_parts(&old.export(None).unwrap()).unwrap();
    let (_, sheet) = parts
        .iter()
        .find(|(name, _)| name.ends_with("sheet1.xml"))
        .unwrap();
    assert!(String::from_utf8_lossy(sheet).contains(r#"t="dataTable" ref="M12:M14""#));

    let moved = compare(&old, &with(&table("B1", [1, 2, 3]), "3"));
    assert_eq!(
        (inputs(&moved), codes(&moved)),
        (vec![], vec!["DATA_TABLES"])
    );
    let typed = with(&typed, "3");
    for (here, there) in [(&old, &typed), (&typed, &old)] {
        let found = compare(here, there);
        assert_eq!((inputs(&found), refused(&found)), (vec![], vec!["M12:M14"]));
    }
}

#[test]
fn numbers_and_formulas_are_differences_when_dates_count_from_another_year() {
    let file = |start: &str, cells: &str| {
        let start = format!(r#"date1904="{start}""#);
        book(&[(r#"date1904="0""#, start.as_str()), (CELLS, cells)])
    };
    let cells = r#"<row r="1"><c r="A1"><v>43844</v></c><c r="B1" t="str"><v>new</v></c><c r="C1"><f>DATE(2024,1,1)&gt;44500</f><v>1</v></c><c r="D1" s="1"/><c r="E1" t="b"><v>1</v></c><c r="G1" t="d"><v>2024-01-15</v></c></row>"#;
    let old = file("1", CELLS);
    let found = compare(&old, &file("0", cells));
    assert_eq!(inputs(&found), [("B1", "new"), ("D1", ""), ("E1", "TRUE")]);
    assert_eq!(refused(&found), ["A1", "C1", "G1"]);
    let found = compare(&old, &file("1", cells));
    assert_eq!((inputs(&found).len(), refused(&found)), (6, vec![]));
}

#[test]
fn a_formula_beyond_the_limit_is_requested_with_changes_on_two_sheets() {
    let (at, corner) = below(r#"<row r="1048576"><c r="XFD1048576"><v>1</v></c></row>"#);
    let other = (r#"<c r="A1"><v>7</v>"#, r#"<c r="A1"><v>8</v>"#);
    let (old, new) = formula("SUM(D1:XFD1048576)", &[(at, corner.as_str()), other]);
    let found = compare(&old, &new);
    assert_eq!((inputs(&found).len(), refused(&found)), (3, vec![]));
}

#[test]
fn functions_that_files_store_with_a_prefix_are_requested() {
    for stored in [
        "_xlfn.IFS(A1=A1,2)",
        "_xlfn.CONCAT(A1,A1)",
        "_xlfn.XLOOKUP(A1,A1:A1,A1:A1)",
        "_xlfn.STDEV.S(1,2)",
        "_xlfn.LET(_xlpm.x,A1,_xlpm.x+1)",
    ] {
        let (mut old, new) = formula(stored, &[]);
        let found = compare(&old, &new);
        let typed = stored.replace("_xlfn.", "").replace("_xlpm.", "");
        let input = format!("={typed}");
        assert_eq!(inputs(&found), [("C1", input.as_str())]);
        assert_eq!(codes(&found), Vec::<&str>::new());
        accept(&mut old, found.requests);
        for book in [&old, &reopen(&old)] {
            let again = compare(book, &new);
            assert_eq!((inputs(&again), codes(&again)), (vec![], vec![]));
        }
    }
}
