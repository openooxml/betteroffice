use super::*;
use crate::workbook::edit_tests::{options, r};

const CHART_PART: &str = "xl/charts/chart1.xml";

const CHART: &str = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>Sheet1!$B$5:$B$7</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1" formatCode="0.00"><c:v>20</c:v></c:pt><c:pt idx="2"><c:formatCode>0.0</c:formatCode><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:ser><c:idx val="1"/><c:val><c:numRef><c:f>Data!$C$2:$C$3</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:formatCode>0.0</c:formatCode><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>6</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;

/// Sheet1 anchors a chart whose first series plots its own B5:B7 and whose
/// second plots Data!C2:C3, both through caches with a `formatCode` element
/// inside a point, content the cache regenerator does not model.
fn charted_workbook() -> Workbook {
    charted_workbook_with_chart(CHART)
}

fn charted_workbook_with_chart(chart: &str) -> Workbook {
    let parts: Vec<(String, Vec<u8>)> = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        ),
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Data" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="5"><c r="A5" t="inlineStr"><is><t>North</t></is></c><c r="B5"><v>10</v></c></row><row r="6"><c r="A6" t="inlineStr"><is><t>North</t></is></c><c r="B6"><v>20</v></c></row><row r="7"><c r="A7" t="inlineStr"><is><t>South</t></is></c><c r="B7"><v>30</v></c></row></sheetData><drawing r:id="rIdDrawing"/></worksheet>"#,
        ),
        (
            "xl/worksheets/sheet2.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="C2"><v>5</v></c></row><row r="3"><c r="C3"><v>6</v></c></row></sheetData></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#,
        ),
        (CHART_PART, chart),
    ]
    .into_iter()
    .map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec()))
    .collect();
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn multi_level_chart() -> String {
    CHART.replace(
        r#"<c:idx val="0"/>"#,
        r#"<c:idx val="0"/><c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$5:$B$7</c:f><c:multiLvlStrCache><c:ptCount val="3"/><c:lvl><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="2"><c:v>South</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>"#,
    )
}

fn apply(workbook: &mut Workbook, op: Op) {
    workbook.apply_ops(vec![op], options()).unwrap();
}

fn saved_chart(workbook: &Workbook) -> String {
    let parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    let (_, bytes) = parts
        .into_iter()
        .find(|(path, _)| path == CHART_PART)
        .unwrap();
    String::from_utf8(bytes).unwrap()
}

#[test]
fn shifting_a_multi_level_chart_cache_keeps_it_verbatim_and_moves_its_reference() {
    let chart = multi_level_chart();
    let mut workbook = charted_workbook_with_chart(&chart);
    apply(
        &mut workbook,
        Op::InsertRows {
            sheet: SheetId(0),
            at: 1,
            count: 1,
        },
    );

    assert_eq!(
        saved_chart(&workbook),
        chart
            .replace("Sheet1!$A$5:$B$7", "Sheet1!$A$6:$B$8")
            .replace("Sheet1!$B$5:$B$7", "Sheet1!$B$6:$B$8")
    );
}

const REFUSAL: &str =
    "xl/charts/chart1.xml references cells this edit would move, and it cannot be rewritten";

const MODELLED_CHART: &str = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>Sheet1!$B$5:$B$7</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;

/// a chart whose only obstacle to a rebuilt cache is its multi-level category
/// cache: the values beside it are fully modelled.
fn modelled_multi_level_chart() -> String {
    MODELLED_CHART.replace(
        r#"<c:idx val="0"/>"#,
        r#"<c:idx val="0"/><c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$5:$B$7</c:f><c:multiLvlStrCache><c:ptCount val="3"/><c:lvl><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="2"><c:v>South</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>"#,
    )
}

fn assert_refused_up_front(workbook: &mut Workbook, op: Op, label: &str) {
    let saved = workbook.save().unwrap();
    let version = workbook.version();
    let error = workbook.apply_ops(vec![op], options()).unwrap_err();
    assert_eq!(error.to_string(), REFUSAL, "{label}");
    assert_eq!(workbook.version(), version, "{label}");
    assert!(!workbook.can_undo(), "{label}");
    assert_eq!(workbook.save().unwrap(), saved, "{label}");
}

#[test]
fn reshaping_a_multi_level_chart_cache_is_refused_before_it_applies() {
    for (label, op) in [
        (
            "rows inserted inside",
            Op::InsertRows {
                sheet: SheetId(0),
                at: 5,
                count: 1,
            },
        ),
        (
            "rows deleted inside",
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 5,
                count: 1,
            },
        ),
        (
            "columns inserted inside",
            Op::InsertCols {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            },
        ),
        (
            "columns deleted inside",
            Op::DeleteCols {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            },
        ),
    ] {
        let mut workbook = charted_workbook_with_chart(&modelled_multi_level_chart());
        assert_refused_up_front(&mut workbook, op, label);
    }
}

#[test]
fn reshaping_a_batch_around_a_multi_level_chart_cache_is_refused_whole() {
    let mut workbook = charted_workbook_with_chart(&modelled_multi_level_chart());
    let saved = workbook.save().unwrap();
    let error = workbook
        .apply_ops(
            vec![
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 1,
                    count: 1,
                },
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 7,
                    count: 1,
                },
            ],
            options(),
        )
        .unwrap_err();
    assert_eq!(error.to_string(), REFUSAL);
    assert_eq!(workbook.save().unwrap(), saved);
}

#[test]
fn edits_beside_a_multi_level_chart_cache_still_apply_and_save() {
    let chart = modelled_multi_level_chart();
    for (label, op, from, to) in [
        (
            "rows inserted below",
            Op::InsertRows {
                sheet: SheetId(0),
                at: 7,
                count: 2,
            },
            None,
            None,
        ),
        (
            "rows deleted below",
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 8,
                count: 1,
            },
            None,
            None,
        ),
        (
            "columns inserted after",
            Op::InsertCols {
                sheet: SheetId(0),
                at: 2,
                count: 1,
            },
            None,
            None,
        ),
        (
            "rows deleted above",
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 1,
                count: 2,
            },
            Some(["Sheet1!$A$5:$B$7", "Sheet1!$B$5:$B$7"]),
            Some(["Sheet1!$A$3:$B$5", "Sheet1!$B$3:$B$5"]),
        ),
        (
            "columns inserted before",
            Op::InsertCols {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            },
            Some(["Sheet1!$A$5:$B$7", "Sheet1!$B$5:$B$7"]),
            Some(["Sheet1!$B$5:$C$7", "Sheet1!$C$5:$C$7"]),
        ),
    ] {
        let mut workbook = charted_workbook_with_chart(&chart);
        apply(&mut workbook, op);
        let saved = saved_chart(&workbook);
        let cache = &chart[chart.find("<c:multiLvlStrCache>").unwrap()
            ..chart.find("</c:multiLvlStrCache>").unwrap()];
        assert!(saved.contains(cache), "{label}: {saved}");
        match (from, to) {
            (Some(from), Some(to)) => {
                for (from, to) in from.into_iter().zip(to) {
                    assert!(
                        !saved.contains(&format!("<c:f>{from}</c:f>"))
                            && saved.contains(&format!("<c:f>{to}</c:f>")),
                        "{label}: {saved}"
                    );
                }
            }
            _ => assert_eq!(saved, chart, "{label}"),
        }
    }
}

#[test]
fn changing_either_column_under_a_moved_multi_level_chart_cache_keeps_it_and_saves() {
    for address in ["A7", "B7"] {
        for change_format in [false, true] {
            let mut workbook = charted_workbook_with_chart(&multi_level_chart());
            apply(
                &mut workbook,
                Op::InsertRows {
                    sheet: SheetId(0),
                    at: 1,
                    count: 1,
                },
            );
            if change_format {
                workbook
                    .set_range_number_format(
                        SheetId(0),
                        CellRange::new(r(address), r(address)),
                        NumberFormatMutation::Percent,
                        options(),
                    )
                    .unwrap();
            } else {
                workbook
                    .edit_cell(SheetId(0), r(address), "changed", options())
                    .unwrap();
            }

            let chart = multi_level_chart();
            let saved = saved_chart(&workbook);
            assert_eq!(
                saved,
                chart
                    .replace("Sheet1!$A$5:$B$7", "Sheet1!$A$6:$B$8")
                    .replace("Sheet1!$B$5:$B$7", "Sheet1!$B$6:$B$8"),
                "{address}, change_format={change_format}"
            );
            Workbook::open(&workbook.save().unwrap()).unwrap();
        }
    }
}

#[test]
fn edit_beside_an_unmodelled_chart_cache_saves_it_verbatim() {
    let mut workbook = charted_workbook();
    workbook
        .edit_cell(SheetId(0), r("A1"), "2", options())
        .unwrap();

    assert_eq!(saved_chart(&workbook), CHART);
}

#[test]
fn shifting_cells_under_unmodelled_chart_caches_moves_references_and_keeps_caches() {
    for (label, op, from, to) in [
        (
            "rows inserted above",
            Op::InsertRows {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            },
            "Sheet1!$B$5:$B$7",
            "Sheet1!$B$6:$B$8",
        ),
        (
            "rows deleted above",
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 1,
                count: 2,
            },
            "Sheet1!$B$5:$B$7",
            "Sheet1!$B$3:$B$5",
        ),
        (
            "columns inserted before",
            Op::InsertCols {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            },
            "Sheet1!$B$5:$B$7",
            "Sheet1!$C$5:$C$7",
        ),
        (
            "columns deleted before",
            Op::DeleteCols {
                sheet: SheetId(0),
                at: 0,
                count: 1,
            },
            "Sheet1!$B$5:$B$7",
            "Sheet1!$A$5:$A$7",
        ),
        (
            "rows inserted above on another sheet",
            Op::InsertRows {
                sheet: SheetId(1),
                at: 0,
                count: 3,
            },
            "Data!$C$2:$C$3",
            "Data!$C$5:$C$6",
        ),
    ] {
        let mut workbook = charted_workbook();
        apply(&mut workbook, op);
        workbook
            .edit_cell(SheetId(0), r("A1"), "2", options())
            .unwrap();

        assert_eq!(saved_chart(&workbook), CHART.replace(from, to), "{label}");
    }
}

#[test]
fn reshaping_an_unmodelled_chart_cache_is_refused_before_it_applies() {
    for (label, op) in [
        (
            "rows inserted inside",
            Op::InsertRows {
                sheet: SheetId(0),
                at: 5,
                count: 1,
            },
        ),
        (
            "rows deleted inside",
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 5,
                count: 1,
            },
        ),
        (
            "rows deleted inside on another sheet",
            Op::DeleteRows {
                sheet: SheetId(1),
                at: 2,
                count: 1,
            },
        ),
    ] {
        let mut workbook = charted_workbook();
        assert_refused_up_front(&mut workbook, op, label);
    }
}

#[test]
fn reshaping_a_modelled_chart_cache_regenerates_it() {
    let mut workbook = charted_workbook_with_chart(MODELLED_CHART);
    apply(
        &mut workbook,
        Op::InsertRows {
            sheet: SheetId(0),
            at: 5,
            count: 1,
        },
    );
    let saved = saved_chart(&workbook);
    assert!(
        saved.contains("<c:f>Sheet1!$B$5:$B$8</c:f>") && saved.contains(r#"<c:ptCount val="4"/>"#),
        "{saved}"
    );
}

/// A numeric cache whose points carry their own `formatCode`, the way Excel
/// writes a point whose cell is formatted differently from the series. The
/// authored code on idx 1 is deliberately not the cell's.
fn point_format_chart(reference: &str, points: &str) -> String {
    format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>{reference}</c:f><c:numCache><c:formatCode>General</c:formatCode>{points}</c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
    )
}

fn format_cell(workbook: &mut Workbook, address: &str, pattern: &str) {
    workbook
        .set_range_number_format(
            SheetId(0),
            CellRange::new(r(address), r(address)),
            NumberFormatMutation::Custom {
                pattern: pattern.into(),
            },
            options(),
        )
        .unwrap();
}

/// Each cached point of the first numeric cache as (idx, value, format), the
/// format being the point's own `formatCode` or else the cache's, which is
/// what a consumer reading the cache formats the value with.
fn cached_points(saved: &str) -> (usize, Vec<(usize, String, String)>) {
    let start = saved.find("<c:numCache>").unwrap();
    let cache = &saved[start..saved.find("</c:numCache>").unwrap()];
    let between = |text: &str, open: &str, close: &str| {
        text.find(open).map(|at| {
            let rest = &text[at + open.len()..];
            rest[..rest.find(close).unwrap()].to_owned()
        })
    };
    let series = between(cache, "<c:formatCode>", "</c:formatCode>").unwrap_or("General".into());
    let count = between(cache, "<c:ptCount val=\"", "\"")
        .unwrap()
        .parse()
        .unwrap();
    let points = cache
        .split("<c:pt ")
        .skip(1)
        .map(|point| {
            let head = &point[..point.find('>').unwrap()];
            let index = between(head, "idx=\"", "\"").unwrap().parse().unwrap();
            let format = between(head, "formatCode=\"", "\"")
                .map(|code| code.replace("&quot;", "\"").replace("&amp;", "&"))
                .unwrap_or_else(|| series.clone());
            (index, between(point, "<c:v>", "</c:v>").unwrap(), format)
        })
        .collect();
    (count, points)
}

fn expect_points(saved: &str, count: usize, expected: &[(usize, &str, &str)], label: &str) {
    let expected = expected
        .iter()
        .map(|(index, value, format)| (*index, (*value).to_owned(), (*format).to_owned()))
        .collect::<Vec<_>>();
    assert_eq!(cached_points(saved), (count, expected), "{label}: {saved}");
}

#[test]
fn reshaping_a_cache_with_point_formats_rebuilds_them_from_the_cells() {
    let column = point_format_chart(
        "Sheet1!$B$5:$B$7",
        r#"<c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1" formatCode="0.00%"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt>"#,
    );
    for (label, op, reference, count, points) in [
        (
            "row inserted inside",
            Op::InsertRows {
                sheet: SheetId(0),
                at: 5,
                count: 1,
            },
            "Sheet1!$B$5:$B$8",
            4,
            vec![
                (0, "10", "General"),
                (2, "20", "0.0%"),
                (3, "30", "General"),
            ],
        ),
        (
            "row deleted inside",
            Op::DeleteRows {
                sheet: SheetId(0),
                at: 6,
                count: 1,
            },
            "Sheet1!$B$5:$B$6",
            2,
            vec![(0, "10", "General"), (1, "20", "0.0%")],
        ),
        (
            "row inserted above",
            Op::InsertRows {
                sheet: SheetId(0),
                at: 1,
                count: 1,
            },
            "Sheet1!$B$6:$B$8",
            3,
            vec![
                (0, "10", "General"),
                (1, "20", "0.0%"),
                (2, "30", "General"),
            ],
        ),
    ] {
        let mut workbook = charted_workbook_with_chart(&column);
        format_cell(&mut workbook, "B6", "0.0%");
        apply(&mut workbook, op);
        let saved = saved_chart(&workbook);
        assert!(
            saved.contains(&format!("<c:f>{reference}</c:f>")),
            "{label}: {saved}"
        );
        expect_points(&saved, count, &points, label);
        Workbook::open(&workbook.save().unwrap()).unwrap();
    }

    let row = point_format_chart(
        "Sheet1!$B$5:$D$5",
        r##"<c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1" formatCode="0.0%"><c:v>0.5</c:v></c:pt><c:pt idx="2" formatCode="#,##0.00"><c:v>1234.5</c:v></c:pt>"##,
    );
    for (label, op, reference, count, points) in [
        (
            "column inserted inside",
            Op::InsertCols {
                sheet: SheetId(0),
                at: 2,
                count: 1,
            },
            "Sheet1!$B$5:$E$5",
            4,
            vec![
                (0, "10", "General"),
                (2, "0.5", "0.0%"),
                (3, "1234.5", "#,##0.00"),
            ],
        ),
        (
            "column deleted inside",
            Op::DeleteCols {
                sheet: SheetId(0),
                at: 2,
                count: 1,
            },
            "Sheet1!$B$5:$C$5",
            2,
            vec![(0, "10", "General"), (1, "1234.5", "#,##0.00")],
        ),
    ] {
        let mut workbook = charted_workbook_with_chart(&row);
        for (address, input, pattern) in [("C5", "0.5", "0.0%"), ("D5", "1234.5", "#,##0.00")] {
            workbook
                .edit_cell(SheetId(0), r(address), input, options())
                .unwrap();
            format_cell(&mut workbook, address, pattern);
        }
        apply(&mut workbook, op);
        let saved = saved_chart(&workbook);
        assert!(
            saved.contains(&format!("<c:f>{reference}</c:f>")),
            "{label}: {saved}"
        );
        expect_points(&saved, count, &points, label);
        Workbook::open(&workbook.save().unwrap()).unwrap();
    }
}

/// Reads a format code back from xml text or an attribute value: its entities
/// and character references, then its `ST_Xstring` escapes, `_xHHHH_` or
/// `_XHHHH_` as the workbook reader decodes them.
fn read_format_code(raw: &str) -> String {
    let text = read_xml_text(raw);
    let mut out = String::new();
    let mut rest = text.as_str();
    while let Some(at) = rest.find('_') {
        out.push_str(&rest[..at]);
        let candidate = rest[at..].get(..7).filter(|candidate| {
            matches!(&candidate[1..2], "x" | "X")
                && candidate.ends_with('_')
                && candidate[2..6]
                    .chars()
                    .all(|digit| digit.is_ascii_hexdigit())
        });
        match candidate {
            Some(escape) => {
                out.push(char::from_u32(u32::from_str_radix(&escape[2..6], 16).unwrap()).unwrap());
                rest = &rest[at + 7..];
            }
            None => {
                out.push('_');
                rest = &rest[at + 1..];
            }
        }
    }
    out.push_str(rest);
    out
}

/// Reads xml text or an attribute value back: its entities and character
/// references, and nothing else.
fn read_xml_text(raw: &str) -> String {
    let mut out = String::new();
    let mut rest = raw;
    while let Some(at) = rest.find('&') {
        out.push_str(&rest[..at]);
        let end = at + rest[at..].find(';').unwrap();
        let name = &rest[at + 1..end];
        out.push(match name {
            "quot" => '"',
            "apos" => '\'',
            "lt" => '<',
            "gt" => '>',
            "amp" => '&',
            _ => char::from_u32(name.strip_prefix('#').unwrap().parse().unwrap()).unwrap(),
        });
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    out
}

/// The format a consumer applies to cached point `index`: its own
/// `formatCode` attribute, or else the cache's `formatCode`.
fn point_format(chart: &str, index: usize) -> String {
    let point = &chart[chart.find(&format!(r#"<c:pt idx="{index}""#)).unwrap()..];
    let head = &point[..point.find('>').unwrap()];
    let raw = match head.find(r#"formatCode=""#) {
        Some(at) => {
            let value = &head[at + r#"formatCode=""#.len()..];
            value[..value.find('"').unwrap()].to_owned()
        }
        None => {
            let start = chart.find("<c:formatCode>").unwrap() + "<c:formatCode>".len();
            chart[start..start + chart[start..].find("</c:formatCode>").unwrap()].to_owned()
        }
    };
    read_format_code(&raw)
}

/// A point's format reads back as the cell's number format, whatever
/// characters it holds: written as an `ST_Xstring`, as the cache's own
/// `formatCode` is, so markup and quotes are entities, tab, line feed and
/// control characters are `_xHHHH_`, and a literal `_xHHHH_` gets a leading
/// `_x005F_`. Setting such a format after the cache was reshaped never fails
/// the save.
#[test]
fn point_formats_with_any_characters_save_and_read_back() {
    let column = point_format_chart(
        "Sheet1!$B$5:$B$7",
        r#"<c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1" formatCode="0.0%"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt>"#,
    );
    let long = format!("[$-409]#,##0.00\" units & <more>\";{}", "0".repeat(200));
    for pattern in [
        "0\u{1}",
        "0\t0\n",
        "0_x0041_0",
        "0_X0041_0",
        "0\u{0}0",
        long.as_str(),
    ] {
        let mut workbook = charted_workbook_with_chart(&column);
        apply(
            &mut workbook,
            Op::InsertRows {
                sheet: SheetId(0),
                at: 5,
                count: 1,
            },
        );
        format_cell(&mut workbook, "B7", pattern);
        let saved = workbook
            .save()
            .unwrap_or_else(|error| panic!("{pattern:?}: {error}"));
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let chart = String::from_utf8(
            parts
                .into_iter()
                .find(|(path, _)| path == CHART_PART)
                .unwrap()
                .1,
        )
        .unwrap();
        assert!(
            chart.contains("<c:f>Sheet1!$B$5:$B$8</c:f>"),
            "{pattern:?}: {chart}"
        );
        assert_eq!(point_format(&chart, 2), pattern, "{chart}");
        assert_eq!(point_format(&chart, 0), "General", "{chart}");
        assert!(!chart.contains('\u{1}'), "{chart}");
        Workbook::open(&saved).unwrap();
    }
    let mut workbook = charted_workbook_with_chart(&column);
    apply(
        &mut workbook,
        Op::InsertRows {
            sheet: SheetId(0),
            at: 5,
            count: 1,
        },
    );
    format_cell(&mut workbook, "B7", "0\u{1}");
    assert!(
        saved_chart(&workbook)
            .contains(r#"<c:pt idx="2" formatCode="0_x0001_"><c:v>20</c:v></c:pt>"#)
    );
}

#[test]
fn point_formats_are_modelled_only_on_numeric_points() {
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:cat><c:strRef><c:f>Sheet1!$A$5:$A$7</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0" formatCode="@"><c:v>North</c:v></c:pt></c:strCache></c:strRef></c:cat></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let mut workbook = charted_workbook_with_chart(chart);
    assert_refused_up_front(
        &mut workbook,
        Op::InsertRows {
            sheet: SheetId(0),
            at: 5,
            count: 1,
        },
        "string point with a format code",
    );
}

#[test]
fn edited_chart_previews_read_cleared_cells_the_way_saves_write_them() {
    let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>Sheet1!$B$5:$B$7</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#;
    let mut workbook = charted_workbook_with_chart(chart);
    workbook
        .edit_charts(
            vec![crate::ChartMutation {
                sheet: SheetId(0),
                chart: 0,
                edit: crate::ChartEdit::SetSeries {
                    series: 0,
                    name: None,
                    categories: None,
                    values: Some("Data!$C$2:$C$3".into()),
                },
            }],
            options(),
        )
        .unwrap();
    let points = |values: &[f64]| {
        values
            .iter()
            .map(|value| value.is_finite().then_some(*value))
            .collect::<Vec<_>>()
    };
    let agree = |workbook: &Workbook, expected: &[Option<f64>]| {
        let chart = workbook.model.sheets[0].charts[0].clone();
        let preview = workbook.resolve_chart_space("Sheet1", &chart).unwrap();
        let saved = saved_chart(workbook);
        let reopened =
            xlsx_parse::chart_space(saved.as_bytes(), &workbook.model.styles.theme).unwrap();
        assert_eq!(points(&preview.series[0].values), expected, "{saved}");
        assert_eq!(points(&reopened.series[0].values), expected, "{saved}");
    };
    agree(&workbook, &[Some(5.0), Some(6.0)]);
    workbook
        .edit_cell(SheetId(1), r("C2"), "", options())
        .unwrap();
    agree(&workbook, &[None, Some(6.0)]);
    workbook
        .edit_cell(SheetId(1), r("C3"), "", options())
        .unwrap();
    agree(&workbook, &[]);
}

#[test]
fn a_control_character_under_a_reshaped_chart_cache_saves_as_an_escape() {
    let chart = MODELLED_CHART.replace(
        r#"<c:idx val="0"/>"#,
        r#"<c:idx val="0"/><c:cat><c:strRef><c:f>Sheet1!$A$5:$A$7</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>North</c:v></c:pt><c:pt idx="2"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat>"#,
    );
    let mut workbook = charted_workbook_with_chart(&chart);
    apply(
        &mut workbook,
        Op::InsertRows {
            sheet: SheetId(0),
            at: 5,
            count: 1,
        },
    );
    workbook
        .edit_cell(SheetId(0), r("A5"), "=CHAR(1)", options())
        .unwrap();

    let saved = saved_chart(&workbook);
    assert!(
        saved.contains("<c:f>Sheet1!$A$5:$A$8</c:f>")
            && saved.contains(r#"<c:pt idx="0"><c:v>_x0001_</c:v></c:pt>"#)
            && !saved.contains('\u{1}'),
        "{saved}"
    );
    Workbook::open(&workbook.save().unwrap()).unwrap();
}

#[test]
fn only_batches_that_change_charts_run_the_chart_check() {
    let mut workbook = charted_workbook_with_chart(MODELLED_CHART);
    let before = super::charts::chart_check_count();
    workbook
        .edit_cell(SheetId(0), r("A1"), "9", options())
        .unwrap();
    apply(
        &mut workbook,
        Op::AddSheet {
            index: 2,
            name: "Plain".into(),
        },
    );
    apply(
        &mut workbook,
        Op::InsertRows {
            sheet: SheetId(2),
            at: 0,
            count: 1,
        },
    );
    assert_eq!(super::charts::chart_check_count(), before);
    apply(
        &mut workbook,
        Op::InsertRows {
            sheet: SheetId(0),
            at: 1,
            count: 1,
        },
    );
    assert_eq!(super::charts::chart_check_count(), before + 1);
}

#[test]
fn finding_changed_chart_parts_is_linear_in_the_charts() {
    let template = charted_workbook().model.sheets[0].charts[0].clone();
    let mut before = xlsx_model::Workbook::default();
    let mut sheet = xlsx_model::Sheet::new("Many");
    sheet.charts = (0..60_000)
        .map(|index| xlsx_model::SheetChart {
            part: format!("xl/charts/chart{index}.xml"),
            anchor_index: index,
            ..template.clone()
        })
        .collect();
    before.sheets.push(sheet);
    let mut after = before.clone();
    after.sheets.push(xlsx_model::Sheet::new("Added"));
    assert!(super::charts::changed_chart_parts(&before, &after).is_empty());
    after.sheets[0].charts[59_999].refs[0].formula = "Sheet1!$B$6:$B$8".into();
    assert_eq!(
        super::charts::changed_chart_parts(&before, &after)
            .into_iter()
            .collect::<Vec<_>>(),
        vec!["xl/charts/chart59999.xml"]
    );
}

/// The first series of the chart on Sheet1 as it is drawn, and as the saved file stores it. A
/// point without a number is `None`.
fn drawn_and_saved(workbook: &Workbook) -> [(Vec<Option<f64>>, Vec<String>); 2] {
    let sheet = &workbook.model.sheets[0];
    let drawn = workbook
        .resolve_chart_space(&sheet.name, &sheet.charts[0])
        .unwrap();
    let saved = xlsx_parse::chart_space(saved_chart(workbook).as_bytes(), &Default::default());
    [(*drawn).clone(), saved.unwrap()].map(|space| {
        let series = &space.plot_groups[0].series[0];
        let values = series.values.iter();
        (
            values.map(|v| v.is_finite().then_some(*v)).collect(),
            series.categories.clone(),
        )
    })
}

fn assert_shows(workbook: &Workbook, values: &[Option<f64>], label: &str) {
    let [drawn, saved] = drawn_and_saved(workbook);
    assert_eq!(drawn.0, values, "{label}, drawn");
    assert_eq!(saved.0, values, "{label}, saved");
    assert_eq!(drawn.1, saved.1, "{label}, labels");
}

fn type_in(workbook: &mut Workbook, address: &str, input: &str) {
    let at = CellRef::parse_a1(address).unwrap();
    workbook
        .edit_cell(SheetId(0), at, input, options())
        .unwrap();
}

/// `MODELLED_CHART` with the labels of A5:A7, as stored.
fn labelled_chart() -> String {
    MODELLED_CHART.replace(
        r#"<c:idx val="0"/>"#,
        r#"<c:idx val="0"/><c:cat><c:strRef><c:f>Sheet1!$A$5:$A$7</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>North</c:v></c:pt><c:pt idx="2"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat>"#,
    )
}

#[test]
fn a_chart_follows_its_cells_when_one_between_them_is_cleared() {
    let mut workbook = charted_workbook_with_chart(&labelled_chart());
    let (ten, twenty, thirty) = (Some(10.0), Some(20.0), Some(30.0));
    assert_shows(&workbook, &[ten, twenty, thirty], "as opened");
    type_in(&mut workbook, "B6", "");
    assert_shows(&workbook, &[ten, None, thirty], "cleared");
    type_in(&mut workbook, "B7", "40");
    assert_shows(&workbook, &[ten, None, Some(40.0)], "the next value typed");
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert_shows(&reopened, &[ten, None, Some(40.0)], "opened again");
    type_in(&mut workbook, "B6", "25");
    assert_shows(&workbook, &[ten, Some(25.0), Some(40.0)], "filled");
    type_in(&mut workbook, "B6", "=NA()");
    assert_shows(&workbook, &[ten, None, Some(40.0)], "no value");
    for _ in 0..4 {
        workbook.undo(options()).unwrap();
    }
    assert_shows(&workbook, &[ten, twenty, thirty], "undone");
}

/// B1:B4 are blank in the file, but the chart stores numbers for them: it says nothing about
/// where its values belong and stays as it is.
#[test]
fn a_chart_with_points_for_blank_cells_stays_as_stored() {
    let chart = MODELLED_CHART
        .replace("$B$5:$B$7", "$B$1:$B$5")
        .replace(r#"<c:ptCount val="3"/>"#, r#"<c:ptCount val="5"/>"#)
        .replace(
            r#"<c:pt idx="2"><c:v>30</c:v></c:pt>"#,
            r#"<c:pt idx="2"><c:v>30</c:v></c:pt><c:pt idx="3"><c:v>40</c:v></c:pt><c:pt idx="4"><c:v>10</c:v></c:pt>"#,
        );
    let stored = [10.0, 20.0, 30.0, 40.0, 10.0].map(Some);
    let mut workbook = charted_workbook_with_chart(&chart);
    assert_shows(&workbook, &stored, "as opened");
    type_in(&mut workbook, "A1", "5");
    assert_shows(&workbook, &stored, "another cell edited");
    format_cell(&mut workbook, "B5", "0.00");
    assert_shows(&workbook, &stored, "a cell of the series formatted");
    assert_eq!(saved_chart(&workbook), chart);
    type_in(&mut workbook, "B5", "11");
    assert_shows(&workbook, &stored, "a cell of the series edited");
    assert_eq!(saved_chart(&workbook), chart);
}

/// A row put in takes no part in the number formats of a series and the points around it.
#[test]
fn a_row_put_in_leaves_the_number_formats_of_a_series_with_their_points() {
    let points = r#"<c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1" formatCode="0%"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt>"#;
    let chart = point_format_chart("Sheet1!$B$5:$B$7", points);
    let mut workbook = charted_workbook_with_chart(&chart);
    format_cell(&mut workbook, "B6", "0%");
    let mut parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    let (_, part) = parts
        .iter_mut()
        .find(|(path, _)| path == CHART_PART)
        .unwrap();
    *part = chart.into_bytes();
    let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    apply(&mut workbook, row_put_in());
    let rest = [(2, "20", "0%"), (3, "30", "General")];
    let points = |first: &'static str| [&[(0, first, "General")][..], &rest[..]].concat();
    for (input, label) in [("10", "a row put in"), ("11", "then an edit")] {
        type_in(&mut workbook, "B5", input);
        let saved = saved_chart(&workbook);
        expect_points(&saved, 4, &points(input), label);
        assert!(saved.contains("<c:formatCode>General</c:formatCode>"));
    }
}

fn row_put_in() -> Op {
    Op::InsertRows {
        sheet: SheetId(0),
        at: 5,
        count: 1,
    }
}

/// The labels stand on another sheet, where the file has a blank and the chart a label for it. A
/// row put in between the values edits neither, and an edited value no label.
#[test]
fn a_row_put_in_keeps_the_stored_labels_of_another_sheet() {
    let chart = labelled_chart()
        .replace("Sheet1!$A$5:$A$7", "Data!$C$1:$C$3")
        .replace(
            r#"<c:pt idx="1"><c:v>North</c:v></c:pt><c:pt idx="2"><c:v>South</c:v></c:pt>"#,
            r#"<c:pt idx="1"><c:v>5</c:v></c:pt><c:pt idx="2"><c:v>6</c:v></c:pt>"#,
        );
    let mut workbook = charted_workbook_with_chart(&chart);
    apply(&mut workbook, row_put_in());
    assert!(saved_chart(&workbook).contains("<c:v>North</c:v>"));
    type_in(&mut workbook, "B5", "11");
    let edited = saved_chart(&workbook);
    assert!(edited.contains("<c:v>North</c:v>") && edited.contains("<c:v>11</c:v>"));
}

/// Dates as labels stay dates when a value beside a blank is edited.
#[test]
fn labels_keep_their_format_beside_a_gap() {
    let mut workbook = charted_workbook_with_chart(&labelled_chart());
    for (address, input) in [
        ("A5", "45658"),
        ("A6", "45659"),
        ("A7", "45660"),
        ("B6", ""),
    ] {
        type_in(&mut workbook, address, input);
    }
    for address in ["A5", "A6", "A7"] {
        format_cell(&mut workbook, address, "yyyy-mm-dd");
    }
    let mut workbook = Workbook::open(&workbook.save().unwrap()).unwrap();
    type_in(&mut workbook, "B5", "12");
    assert_shows(&workbook, &[Some(12.0), None, Some(30.0)], "edited");
    let [(_, labels), _] = drawn_and_saved(&workbook);
    assert_eq!(labels, ["2025-01-01", "2025-01-02", "2025-01-03"]);
}

fn type_on(workbook: &mut Workbook, sheet: u32, address: &str, input: &str) {
    let at = CellRef::parse_a1(address).unwrap();
    workbook
        .edit_cell(SheetId(sheet), at, input, options())
        .unwrap();
}

fn stored_cache(tag: &str, count: usize, points: &[&str]) -> String {
    let points = points
        .iter()
        .enumerate()
        .filter(|(_, value)| !value.is_empty())
        .map(|(index, value)| format!(r#"<c:pt idx="{index}"><c:v>{value}</c:v></c:pt>"#))
        .collect::<String>();
    let format = if tag == "numCache" {
        "<c:formatCode>General</c:formatCode>"
    } else {
        ""
    };
    format!(r#"<c:{tag}>{format}<c:ptCount val="{count}"/>{points}</c:{tag}>"#)
}

/// One series: the label range and its cache, the value range and its cache.
fn labelled_series(index: usize, labels: (&str, String), values: (&str, String)) -> String {
    format!(
        r#"<c:ser><c:idx val="{index}"/><c:order val="{index}"/><c:cat><c:strRef><c:f>{}</c:f>{}</c:strRef></c:cat><c:val><c:numRef><c:f>{}</c:f>{}</c:numRef></c:val></c:ser>"#,
        labels.0, labels.1, values.0, values.1
    )
}

/// A workbook that holds `cells` and this chart in its file, `change` applied to Sheet1's xml.
fn file_with_chart(
    series: &[String],
    cells: &[(u32, &str, &str)],
    change: (&str, &str),
) -> Workbook {
    let chart = format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{}</c:barChart></c:plotArea></c:chart></c:chartSpace>"#,
        series.concat()
    );
    let mut workbook = charted_workbook();
    for address in ["A5", "B5", "A6", "B6", "A7", "B7"] {
        type_on(&mut workbook, 0, address, "");
    }
    for (sheet, address, input) in cells {
        type_on(&mut workbook, *sheet, address, input);
    }
    let mut parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    for (path, bytes) in &mut parts {
        if path == CHART_PART {
            *bytes = chart.clone().into_bytes();
        } else if path == "xl/worksheets/sheet1.xml" && !change.0.is_empty() {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            assert_eq!(text.matches(change.0).count(), 1, "{text}");
            *bytes = text.replace(change.0, change.1).into_bytes();
        }
    }
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

/// Drawing a chart with a gap must not read a deferred package again while nobody edited it.
#[test]
fn an_unedited_chart_with_a_gap_leaves_the_package_deferred() {
    let labels = stored_cache("strCache", 3, &["North", "", "South"]);
    let values = stored_cache("numCache", 3, &["10", "20.0", "#N/A"]);
    let mut workbook = file_with_chart(
        &[labelled_series(
            0,
            ("Sheet1!$A$5:$A$7", labels),
            ("Sheet1!$B$5:$B$7", values),
        )],
        &[
            (0, "A5", "North"),
            (0, "A7", "South"),
            (0, "B5", "10"),
            (0, "B6", "20"),
            (0, "B7", "=NA()"),
        ],
        ("", ""),
    );
    workbook.defer_source_package_for_test().unwrap();
    let drawn = |workbook: &Workbook| {
        let sheet = &workbook.model.sheets[0];
        let space = workbook.resolve_chart_space(&sheet.name, &sheet.charts[0]);
        let space = space.unwrap();
        let values = space.plot_groups[0].series[0].values.iter();
        values
            .map(|value| value.is_finite().then_some(*value))
            .collect::<Vec<_>>()
    };
    assert_eq!(drawn(&workbook)[..2], [Some(10.0), Some(20.0)]);
    type_in(&mut workbook, "D1", "1");
    assert_eq!(drawn(&workbook)[..2], [Some(10.0), Some(20.0)]);
    assert!(workbook.source_package_is_unmaterialized_for_test());

    type_in(&mut workbook, "B5", "");
    assert_eq!(drawn(&workbook)[..2], [None, Some(20.0)]);
    assert!(!workbook.source_package_is_unmaterialized_for_test());
}

/// Nor after an edit elsewhere, where the cells of the chart still give what it stores.
fn assert_an_edit_elsewhere_leaves_the_package(workbook: &mut Workbook, expected: &str) {
    workbook.defer_source_package_for_test().unwrap();
    type_in(workbook, "D1", "1");
    let sheet = &workbook.model.sheets[0];
    let space = workbook.resolve_chart_space(&sheet.name, &sheet.charts[0]);
    assert_eq!(pairs(&space.unwrap()), expected);
    assert!(workbook.source_package_is_unmaterialized_for_test());
}

#[test]
fn a_word_among_the_numbers_leaves_the_package_deferred() {
    let values = three("numCache", ["10", "", "30"]);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values))];
    let values = [(0, "B5", "10"), (0, "B6", "pending"), (0, "B7", "30")];
    let mut workbook = file_with_chart(&series, &[values, QUARTERS].concat(), ("", ""));
    assert_an_edit_elsewhere_leaves_the_package(&mut workbook, "[Q1=10 Q2=0 Q3=30 | General]");
}

/// The name of a series and its labels are dates and percents the file stores as text. They stay
/// so beside a word or an error, whether the file has a point for that cell or not.
#[test]
fn names_and_labels_stay_as_stored_beside_a_word() {
    let name = stored_cache("strCache", 1, &["Jan-24"]);
    let name = format!("<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>{name}</c:strRef></c:tx><c:cat>");
    let labels = three("strCache", ["Jan-24", "50%", "Total"]);
    let texts = |workbook: &Workbook| {
        let sheet = &workbook.model.sheets[0];
        let space = workbook.resolve_chart_space(&sheet.name, &sheet.charts[0]);
        let series = space.unwrap().plot_groups[0].series[0].clone();
        (series.name.unwrap_or_default(), series.categories)
    };
    let expected = ["Jan-24", "50%", "Total"].map(str::to_owned).to_vec();
    let expected = ("Jan-24".to_owned(), expected);
    for (middle, stored) in [
        ("pending", "0"),
        ("pending", ""),
        ("=NA()", "#N/A"),
        ("=NA()", ""),
        ("=1/0", "#DIV/0!"),
        ("", ""),
    ] {
        let values = ("Sheet1!$B$5:$B$7", three("numCache", ["10", stored, "30"]));
        let series = labelled_series(0, ("Sheet1!$A$5:$A$7", labels.clone()), values);
        let series = [series.replace("<c:cat>", &name)];
        let cells = [
            (0, "B1", "45292"),
            (0, "A5", "45292"),
            (0, "A6", "0.5"),
            (0, "A7", "Total"),
            (0, "B5", "10"),
            (0, "B6", middle),
            (0, "B7", "30"),
        ];
        let mut workbook = file_with_chart(&series, &cells, ("", ""));
        let chart = saved_chart(&workbook);
        for (address, pattern) in [("B1", "mmm-yy"), ("A5", "mmm-yy"), ("A6", "0%")] {
            format_cell(&mut workbook, address, pattern);
        }
        let mut parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
        let part = parts.iter_mut().find(|(path, _)| path == CHART_PART);
        part.unwrap().1 = chart.into_bytes();
        let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let step = |workbook: &Workbook, step: &str| {
            assert_eq!(texts(workbook), expected, "{middle} {stored} {step}");
        };
        step(&workbook, "opened");
        type_on(&mut workbook, 0, "B5", "11");
        step(&workbook, "edited");
        workbook.undo(options()).unwrap();
        step(&workbook, "undone");
        let row = Op::InsertRows {
            sheet: SheetId(0),
            at: 2,
            count: 1,
        };
        apply(&mut workbook, row);
        step(&workbook, "a row above");
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        step(&reopened, "saved");
    }
}

/// A chart whose file leaves out a number, as for a filtered row, stays as stored beside a word.
#[test]
fn a_number_without_a_point_stays_out_beside_a_word() {
    let stored = |tag, points: [&str; 4]| stored_cache(tag, 4, &points);
    let labels = stored("strCache", ["Q1", "", "Q3", "Q4"]);
    let values = stored("numCache", ["10", "", "", "30"]);
    let series = [labelled_series(
        0,
        ("Sheet1!$A$5:$A$8", labels),
        ("Sheet1!$B$5:$B$8", values),
    )];
    let values = [
        (0, "B5", "10"),
        (0, "B6", "20"),
        (0, "B7", "pending"),
        (0, "A8", "Q4"),
        (0, "B8", "30"),
    ];
    let cells = [&values[..], &QUARTERS].concat();
    let workbook = file_with_chart(&series, &cells, ("", ""));
    assert_eq!(everywhere(&workbook)[0], "[Q1=10 Q4=30 | General]");
}

/// Numbers as labels, which a name gives, do not keep a word among the values from its place.
#[test]
fn a_word_is_a_point_beside_number_labels_of_a_name() {
    let years = ("Years", three("numCache", ["2024", "2025", "2026"]));
    let values = three("numCache", ["10", "", "30"]);
    let series = labelled_series(0, years, ("Sheet1!$B$5:$B$7", values));
    let cells = [(0, "B5", "10"), (0, "B6", "open"), (0, "B7", "30")];
    let workbook = file_with_chart(&[series.replace("strRef", "numRef")], &cells, ("", ""));
    let expected = "[2024=10 2025=0 2026=30 | General]";
    assert_eq!(everywhere(&workbook)[0], expected);
}

/// A scatter chart whose file stores other positions than its cells hold stays as stored: a word
/// among the values is no point beside a position it never had.
#[test]
fn a_word_is_no_point_beside_a_position_the_cells_do_not_hold() {
    let positions = three("numCache", ["1", "2", "3"]);
    let values = three("numCache", ["10", "", "30"]);
    let labels = ("Sheet1!$A$5:$A$7", positions);
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values))];
    for (position, middle) in [("2", Some(0.0)), ("20", None)] {
        let cells = [
            (0, "A5", "1"),
            (0, "A6", position),
            (0, "A7", "3"),
            (0, "B5", "10"),
            (0, "B6", "open"),
            (0, "B7", "30"),
        ];
        let workbook = file_with_chart(&series, &cells, ("", ""));
        let mut parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
        let part = parts.iter_mut().find(|(path, _)| path == CHART_PART);
        let bytes = &mut part.unwrap().1;
        let mut chart = String::from_utf8(std::mem::take(bytes)).unwrap();
        for (bar, scatter) in [
            ("barChart", "scatterChart"),
            ("strRef", "numRef"),
            ("c:cat>", "c:xVal>"),
            ("c:val>", "c:yVal>"),
        ] {
            assert!(chart.contains(bar));
            chart = chart.replace(bar, scatter);
        }
        *bytes = chart.into_bytes();
        let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let sheet = &workbook.model.sheets[0];
        let space = workbook.resolve_chart_space(&sheet.name, &sheet.charts[0]);
        let drawn = space.unwrap().plot_groups[0].series[0].clone();
        assert_eq!(drawn.x_values, Some(vec![1.0, 2.0, 3.0]));
        let value = drawn.values[1];
        assert_eq!(value.is_finite().then_some(value), middle, "{position}");
    }
}

#[test]
fn a_point_with_a_format_of_its_own_leaves_the_package_deferred() {
    let values = three("numCache", ["10", "", "30"]);
    let values = values.replace("General", "$#,##0");
    let values = values.replace(r#"idx="2""#, r##"idx="2" formatCode="#,##0""##);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values))];
    let values = [(0, "B5", "10"), (0, "B6", ""), (0, "B7", "30")];
    let mut workbook = file_with_chart(&series, &[values, QUARTERS].concat(), ("", ""));
    format_cell(&mut workbook, "B5", "$#,##0");
    format_cell(&mut workbook, "B7", "#,##0");
    let mut workbook = Workbook::open(&workbook.save().unwrap()).unwrap();
    assert!(saved_chart(&workbook).contains(r##"formatCode="#,##0""##));
    assert_an_edit_elsewhere_leaves_the_package(&mut workbook, "[Q1=10 Q3=30 | $#,##0]");
}

/// Each series as label=value pairs, with the labels the drawing takes: the first series'.
fn pairs(space: &ChartSpace) -> String {
    let series = &space.plot_groups[0].series;
    let labels = &series[0].categories;
    series
        .iter()
        .map(|series| {
            let pairs = series
                .values
                .iter()
                .enumerate()
                .filter(|(_, value)| value.is_finite())
                .map(|(index, value)| {
                    let label = labels.get(index).map_or("?", String::as_str);
                    format!("{}={value}", label.chars().take(12).collect::<String>())
                })
                .collect::<Vec<_>>();
            let format = series.value_format.as_deref().unwrap_or("-");
            format!("[{} | {format}]", pairs.join(" "))
        })
        .collect::<Vec<_>>()
        .join(" ")
}

/// The chart as drawn, as the saved part stores it, and as drawn from the saved file.
fn everywhere(workbook: &Workbook) -> [String; 3] {
    let drawn = |workbook: &Workbook| {
        let sheet = &workbook.model.sheets[0];
        let space = workbook.resolve_chart_space(&sheet.name, &sheet.charts[0]);
        pairs(&space.unwrap())
    };
    let part = xlsx_parse::chart_space(saved_chart(workbook).as_bytes(), &Default::default());
    let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    [drawn(workbook), pairs(&part.unwrap()), drawn(&reopened)]
}

fn assert_everywhere(workbook: &Workbook, expected: &str) {
    assert_eq!(everywhere(workbook), [expected; 3]);
}

fn three(tag: &str, points: [&str; 3]) -> String {
    stored_cache(tag, 3, &points)
}

const QUARTERS: [(u32, &str, &str); 3] = [(0, "A5", "Q1"), (0, "A6", "Q2"), (0, "A7", "Q3")];

fn quarters(cells: &str) -> (&str, String) {
    (cells, three("strCache", ["Q1", "Q2", "Q3"]))
}

/// Two series over the same labels, `rows` rows long, of which three are filled.
fn two_series(rows: usize) -> Workbook {
    let wide = |col: &str, tag: &str, points: [&str; 3]| {
        let cells = format!("Sheet1!${col}$2:${col}${}", rows + 1);
        (cells, stored_cache(tag, rows, &points))
    };
    let series = [("B", ["1", "", "3"]), ("C", ["10", "20", "30"])];
    let series = series
        .iter()
        .enumerate()
        .map(|(index, (col, points))| {
            let labels = wide("A", "strCache", ["North", "East", "South"]);
            let values = wide(col, "numCache", *points);
            labelled_series(index, (&labels.0, labels.1), (&values.0, values.1))
        })
        .collect::<Vec<_>>();
    let cells = [
        (0, "A2", "North"),
        (0, "B2", "1"),
        (0, "C2", "10"),
        (0, "A3", "East"),
        (0, "C3", "20"),
        (0, "A4", "South"),
        (0, "B4", "3"),
        (0, "C4", "30"),
    ];
    file_with_chart(&series, &cells, ("", ""))
}

/// Series share the labels the chart draws, so they are updated together or not at all.
#[test]
fn series_over_the_same_labels_never_part_from_them() {
    let edits = [
        ("A2", "South"),
        ("B2", "3"),
        ("C2", "30"),
        ("A4", "North"),
        ("B4", "1"),
        ("C4", "10"),
    ];
    for (rows, expected) in [
        (
            1000,
            "[South=3 North=1 | General] [South=30 East=20 North=10 | General]",
        ),
        // too many cells to rebuild
        (
            1025,
            "[North=1 South=3 | General] [North=10 East=20 South=30 | General]",
        ),
    ] {
        let mut workbook = two_series(rows);
        for (address, input) in edits {
            type_on(&mut workbook, 0, address, input);
        }
        assert_everywhere(&workbook, expected);
    }
}

/// Labels of several levels cannot be rebuilt, so no value may move away from the stored ones.
#[test]
fn values_never_move_under_labels_of_several_levels() {
    let months = three("lvl", ["Jan", "Feb", "Mar"]);
    let regions = three("lvl", ["North", "", "South"]);
    let levels = [months, regions].concat();
    let levels = levels.replace(r#"<c:ptCount val="3"/>"#, "");
    let labels = three("multiLvlStrCache", ["", "", ""]);
    let labels = labels.replace("</c:multi", &format!("{levels}</c:multi"));
    let values = three("numCache", ["10", "", "30"]);
    let values = ("Sheet1!$C$5:$C$7", values);
    let series = labelled_series(0, ("Sheet1!$A$5:$B$7", labels), values);
    let series = series.replace("c:strRef", "c:multiLvlStrRef");
    let cells = [
        (0, "A5", "North"),
        (0, "B5", "Jan"),
        (0, "C5", "10"),
        (0, "B6", "Feb"),
        (0, "A7", "South"),
        (0, "B7", "Mar"),
        (0, "C7", "30"),
    ];
    let mut workbook = file_with_chart(&[series], &cells, ("", ""));
    let stored = everywhere(&workbook);
    for (address, input) in [
        ("A5", "South"),
        ("B5", "Mar"),
        ("C5", "30"),
        ("A7", "North"),
        ("B7", "Jan"),
        ("C7", "10"),
    ] {
        type_on(&mut workbook, 0, address, input);
    }
    assert_everywhere(&workbook, &stored[0]);
}

/// Nor under labels named, joined from two areas or taken from a whole column.
#[test]
fn values_never_move_under_labels_that_cannot_be_read() {
    let union = "(Sheet1!$A$5:$A$6,Sheet1!$A$7)";
    for range in ["Quarters", union, "Sheet1!$A:$A"] {
        let values = three("numCache", ["10", "", "30"]);
        let values = ("Sheet1!$B$5:$B$7", values);
        let series = labelled_series(0, quarters(range), values);
        let values = [(0, "B5", "10"), (0, "B6", ""), (0, "B7", "30")];
        let cells = [values, QUARTERS].concat();
        let mut workbook = file_with_chart(&[series], &cells, ("", ""));
        for (address, input) in [("A5", "Q3"), ("B5", "30"), ("A7", "Q1"), ("B7", "10")] {
            type_on(&mut workbook, 0, address, input);
        }
        assert_everywhere(&workbook, "[Q1=10 Q3=30 | General]");
    }
}

/// A label typed over by a number of the same value shows its new form, drawn as saved.
#[test]
fn a_text_label_beside_a_gap_follows_a_number_of_the_same_value() {
    let labels = ("Sheet1!$A$5:$A$7", three("strCache", ["10", "", "30"]));
    let values = three("numCache", ["1", "2", "3"]);
    let series = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let cells = [
        (0, "A5", "'10"),
        (0, "A7", "'30"),
        (0, "B5", "1"),
        (0, "B6", "2"),
        (0, "B7", "3"),
    ];
    let mut workbook = file_with_chart(&[series], &cells, ("", ""));
    assert_everywhere(&workbook, "[10=1 =2 30=3 | General]");
    type_on(&mut workbook, 0, "A5", "1000%");
    assert_everywhere(&workbook, "[1000%=1 =2 30=3 | General]");
}

/// The file stores other labels than its cells hold, and the range ends in a blank.
#[test]
fn stale_labels_of_a_range_that_ends_in_a_blank_follow_the_cells() {
    let labels = stored_cache("strCache", 4, &["West", "East", "South", ""]);
    let series = [("B", ["10", "20", "30", ""]), ("C", ["1", "", "3", ""])];
    let series = series
        .iter()
        .enumerate()
        .map(|(index, (col, points))| {
            let labels = ("Sheet1!$A$2:$A$5", labels.clone());
            let cells = format!("Sheet1!${col}$2:${col}$5");
            labelled_series(index, labels, (&cells, stored_cache("numCache", 4, points)))
        })
        .collect::<Vec<_>>();
    let cells = [
        (0, "A2", "East"),
        (0, "B2", "10"),
        (0, "C2", "1"),
        (0, "A3", "West"),
        (0, "B3", "20"),
        (0, "A4", "South"),
        (0, "B4", "30"),
        (0, "C4", "3"),
    ];
    let mut workbook = file_with_chart(&series, &cells, ("", ""));
    type_on(&mut workbook, 0, "B2", "11");
    let expected = "[East=11 West=20 South=30 | General] [East=1 South=3 | General]";
    assert_everywhere(&workbook, expected);
}

/// Text under labels stored as numbers, and a point stored beyond the end of the range.
#[test]
fn a_chart_that_came_in_with_other_points_stays_as_stored() {
    let numbers = three("numCache", ["1", "2", "3"]);
    let values = three("numCache", ["10", "", "30"]);
    let labels = ("Sheet1!$A$5:$A$7", numbers);
    let texts = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let texts = texts.replacen("strRef", "numRef", 2);
    let values = stored_cache("numCache", 4, &["30", "", "10", "40"]);
    let labels = ("Sheet1!$A$5:$A$7", three("strCache", ["3", "2", "1"]));
    let longer = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let cells = [
        (0, "A5", "'3"),
        (0, "A6", "'2"),
        (0, "A7", "'1"),
        (0, "B5", "30"),
        (0, "B7", "10"),
    ];
    for series in [texts, longer] {
        let mut workbook = file_with_chart(&[series], &cells, ("", ""));
        let stored = everywhere(&workbook);
        type_on(&mut workbook, 0, "B5", "31");
        assert_everywhere(&workbook, &stored[0]);
    }
}

/// The label of a single point stands beside its value too, and a name cannot be read.
#[test]
fn values_never_move_under_a_point_label_linked_by_a_name() {
    let label = three("strCache", ["North", "", ""]);
    let label = format!("<c:tx><c:strRef><c:f>First</c:f>{label}</c:strRef></c:tx>");
    let shown = r#"<c:showVal val="1"/>"#;
    let label = format!(r#"<c:dLbl><c:idx val="0"/>{label}{shown}</c:dLbl>"#);
    let values = three("numCache", ["10", "", "30"]);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let labelled = format!("<c:dLbls>{label}</c:dLbls><c:cat>");
    let series = series.replacen("<c:cat>", &labelled, 1);
    let values = [(0, "B5", "10"), (0, "B6", ""), (0, "B7", "30")];
    let cells = [values, QUARTERS].concat();
    let mut workbook = file_with_chart(&[series], &cells, ("", ""));
    type_on(&mut workbook, 0, "B5", "30");
    type_on(&mut workbook, 0, "B7", "10");
    assert_everywhere(&workbook, "[Q1=10 Q3=30 | General]");
}

/// A row deleted and another put in leave a range as long as the file has it, over other cells.
#[test]
fn a_row_put_in_for_a_deleted_one_takes_no_stored_label() {
    let values = [(0, "B5", "10"), (0, "B6", "20"), (0, "B7", "30")];
    let stored = three("numCache", ["10", "20", "30"]);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", stored))];
    let sheet = SheetId(0);
    for (deleted, address, input, expected) in [
        (4, "B5", "21", "[Q2=21 Q3=30 | General]"),
        (5, "B6", "25", "[Q1=10 =25 Q3=30 | General]"),
    ] {
        let mut workbook = file_with_chart(&series, &[values, QUARTERS].concat(), ("", ""));
        let (at, count) = (deleted, 1);
        apply(&mut workbook, Op::DeleteRows { sheet, at, count });
        apply(&mut workbook, row_put_in());
        type_on(&mut workbook, 0, address, input);
        assert_everywhere(&workbook, expected);
    }
}

/// The format of a series that ends in a blank arrives with the edit of the one beside it.
#[test]
fn a_new_format_beside_a_gap_reaches_a_series_that_ends_in_a_blank() {
    let labels = quarters("Sheet1!$A$5:$A$7");
    let shares = three("numCache", ["0.1", "0.2", ""]);
    let counts = three("numCache", ["1", "", "3"]);
    let series = [
        labelled_series(0, labels.clone(), ("Sheet1!$B$5:$B$7", shares)),
        labelled_series(1, labels, ("Sheet1!$C$5:$C$7", counts)),
    ];
    let values = [(0, "B5", "0.1"), (0, "B6", "0.2"), (0, "C5", "1")];
    let mut cells = [values, QUARTERS].concat();
    cells.push((0, "C7", "3"));
    let mut workbook = file_with_chart(&series, &cells, ("", ""));
    format_cell(&mut workbook, "B5", "0%");
    format_cell(&mut workbook, "B6", "0%");
    type_on(&mut workbook, 0, "C5", "4");
    let expected = "[Q1=0.1 Q2=0.2 | 0%] [Q1=4 Q3=3 | General]";
    assert_everywhere(&workbook, expected);
}

/// A chart too large to update is drawn as stored, without a look at the file.
#[test]
fn an_edited_chart_too_large_to_update_leaves_the_package_deferred() {
    let mut workbook = two_series(1025);
    workbook.defer_source_package_for_test().unwrap();
    type_in(&mut workbook, "B2", "2");
    let sheet = &workbook.model.sheets[0];
    let space = workbook.resolve_chart_space(&sheet.name, &sheet.charts[0]);
    let stored = "[North=1 South=3 | General] [North=10 East=20 South=30 | General]";
    assert_eq!(pairs(&space.unwrap()), stored);
    assert!(workbook.source_package_is_unmaterialized_for_test());
}

/// The file stores the labels as numbers. A word among them leaves the chart as stored, a blank
/// one does not.
#[test]
fn a_word_among_number_labels_leaves_the_chart_as_stored() {
    let labels = ("Sheet1!$A$5:$A$7", three("numCache", ["1", "2", "3"]));
    let values = three("numCache", ["10", "20", "30"]);
    let series = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let series = series.replacen("strRef", "numRef", 2);
    let cells = [
        (0, "A5", "1"),
        (0, "A6", "2"),
        (0, "A7", "3"),
        (0, "B5", "10"),
        (0, "B6", "20"),
        (0, "B7", "30"),
    ];
    let mut workbook = file_with_chart(&[series], &cells, ("", ""));
    type_on(&mut workbook, 0, "A6", "two");
    type_on(&mut workbook, 0, "B7", "40");
    assert_everywhere(&workbook, "[1=10 2=20 3=30 | General]");
    type_on(&mut workbook, 0, "A6", "");
    assert_everywhere(&workbook, "[1=10 =20 3=40 | General]");
}

/// Nor does an error among them, which the file stores a label for, though nobody edited it.
#[test]
fn an_error_among_number_labels_leaves_the_chart_as_stored() {
    let labels = three("numCache", ["1", "#N/A", "3"]);
    let values = three("numCache", ["10", "20", "30"]);
    let labels = ("Sheet1!$A$5:$A$7", labels);
    let series = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let series = series.replacen("strRef", "numRef", 2);
    let values = [(0, "B5", "10"), (0, "B6", "20"), (0, "B7", "30")];
    let labels = [(0, "A5", "1"), (0, "A6", "=NA()"), (0, "A7", "3")];
    let cells = [values, labels].concat();
    let mut workbook = file_with_chart(&[series], &cells, ("", ""));
    let stored = everywhere(&workbook);
    assert!(stored[0].contains("#N/A=20"), "{}", stored[0]);
    type_on(&mut workbook, 0, "B5", "11");
    assert_everywhere(&workbook, &stored[0]);
}

/// A renamed sheet makes the chart store its cells anew, which hides that one was edited.
#[test]
fn a_format_given_before_a_rename_is_drawn_as_it_is_saved() {
    let values = three("numCache", ["0.1", "0.2", "0.3"]);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values))];
    let values = [(0, "B5", "0.1"), (0, "B6", "0.2"), (0, "B7", "0.3")];
    let mut workbook = file_with_chart(&series, &[values, QUARTERS].concat(), ("", ""));
    type_on(&mut workbook, 0, "B6", "");
    for address in ["B5", "B6", "B7"] {
        format_cell(&mut workbook, address, "0%");
    }
    let (sheet, name) = (SheetId(0), "Shares".to_owned());
    apply(&mut workbook, Op::RenameSheet { sheet, name });
    assert_everywhere(&workbook, "[Q1=0.1 Q3=0.3 | 0%]");
}

/// Where points have formats of their own, a chart that moved holds a new one at its point only,
/// beside the old one its axis is drawn with.
#[test]
fn a_format_given_before_a_move_reaches_a_chart_with_formats_at_its_points() {
    let values = three("numCache", ["0.1", "", "0.3"]);
    let values = values.replace("General", "$0.00");
    let values = values.replace(r#"idx="2""#, r#"idx="2" formatCode="0.0""#);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values))];
    let values = [(0, "B5", "0.1"), (0, "B6", ""), (0, "B7", "0.3")];
    let mut file = file_with_chart(&series, &[values, QUARTERS].concat(), ("", ""));
    format_cell(&mut file, "B5", "$0.00");
    format_cell(&mut file, "B7", "0.0");
    let file = file.save().unwrap();
    let (sheet, at, count) = (SheetId(0), 0, 1);
    let name = "Shares".to_owned();
    for op in [
        Op::InsertRows { sheet, at, count },
        Op::RenameSheet { sheet, name },
    ] {
        let mut workbook = Workbook::open(&file).unwrap();
        type_on(&mut workbook, 0, "B5", "0.2");
        format_cell(&mut workbook, "B5", "0%");
        assert_everywhere(&workbook, "[Q1=0.2 Q3=0.3 | 0%]");
        apply(&mut workbook, op);
        assert_everywhere(&workbook, "[Q1=0.2 Q3=0.3 | 0%]");
    }
}

/// A word typed into the blank counts as zero and leaves the format of the numbers beside it.
#[test]
fn a_format_given_beside_a_word_in_the_gap_is_drawn_as_it_is_saved() {
    let values = three("numCache", ["0.1", "", "0.3"]);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values))];
    let values = [(0, "B5", "0.1"), (0, "B6", ""), (0, "B7", "0.3")];
    let mut workbook = file_with_chart(&series, &[values, QUARTERS].concat(), ("", ""));
    type_on(&mut workbook, 0, "B6", "none yet");
    for address in ["B5", "B7"] {
        format_cell(&mut workbook, address, "0%");
    }
    assert_everywhere(&workbook, "[Q1=0.1 Q2=0 Q3=0.3 | 0%]");
}

/// Whether a chart came in with its own points is asked once, not with every key typed.
#[test]
fn an_edit_elsewhere_reads_no_part_of_an_updated_chart_again() {
    let mut workbook = charted_workbook_with_chart(&labelled_chart());
    type_in(&mut workbook, "B6", "");
    let shown = [Some(10.0), None, Some(30.0)];
    assert_shows(&workbook, &shown, "cleared");
    xlsx_parse::reset_chart_counters();
    type_in(&mut workbook, "D1", "1");
    let sheet = &workbook.model.sheets[0];
    let space = workbook.resolve_chart_space(&sheet.name, &sheet.charts[0]);
    assert!(space.unwrap().plot_groups[0].series[0].values[1].is_nan());
    assert_eq!(xlsx_parse::chart_counters(), (0, 0));
}

/// The chart keeps its stored values where every value of a series is gone, and then as a whole.
#[test]
fn a_chart_with_a_series_cleared_throughout_stays_as_stored() {
    let mut workbook = two_series(3);
    for address in ["C2", "C3", "C4", "B2"] {
        type_on(&mut workbook, 0, address, "");
    }
    let stored = "[North=1 South=3 | General] [North=10 East=20 South=30 | General]";
    assert_everywhere(&workbook, stored);
    type_on(&mut workbook, 0, "C2", "11");
    assert_everywhere(&workbook, "[South=3 | General] [North=11 | General]");
}

#[test]
fn a_cleared_value_shows_after_a_row_was_put_in_above_labels_of_another_sheet() {
    let values = three("numCache", ["10", "20", "30"]);
    let labels = quarters("Data!$A$2:$A$4");
    let series = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let cells = [
        (0, "B5", "10"),
        (0, "B6", "20"),
        (0, "B7", "30"),
        (1, "A2", "Q1"),
        (1, "A3", "Q2"),
        (1, "A4", "Q3"),
    ];
    let mut workbook = file_with_chart(&[series], &cells, ("", ""));
    let row = Op::InsertRows {
        sheet: SheetId(1),
        at: 0,
        count: 1,
    };
    apply(&mut workbook, row);
    type_on(&mut workbook, 0, "B6", "");
    assert_everywhere(&workbook, "[Q1=10 Q3=30 | General]");
}

#[test]
fn a_chart_with_a_number_for_a_formula_without_a_value_stays_as_stored() {
    let values = three("numCache", ["12", "7", "9"]);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values));
    let values = [(0, "B5", "12"), (0, "B6", "7"), (0, "B7", "=3+6")];
    let no_value = ("<f>3+6</f><v>9</v>", "<f>3+6</f>");
    let mut workbook = file_with_chart(&[series], &[values, QUARTERS].concat(), no_value);
    type_on(&mut workbook, 0, "A6", "");
    assert_everywhere(&workbook, "[Q1=12 Q2=7 Q3=9 | General]");
}

/// Formats of the cells reach the chart with an edit, also when a row of it was deleted.
#[test]
fn number_formats_follow_the_cells_of_an_edited_chart() {
    let values = three("numCache", ["0.1", "0.2", "0.3"]);
    let labels = quarters("Sheet1!$A$5:$A$7");
    let series = [labelled_series(0, labels, ("Sheet1!$B$5:$B$7", values))];
    let values = [(0, "B5", "0.1"), (0, "B6", "0.2"), (0, "B7", "0.3")];
    let open = || file_with_chart(&series, &[values, QUARTERS].concat(), ("", ""));
    let percent = |workbook: &mut Workbook| {
        for address in ["B5", "B6", "B7"] {
            format_cell(workbook, address, "0%");
        }
    };
    let mut workbook = open();
    type_on(&mut workbook, 0, "B6", "");
    percent(&mut workbook);
    assert_everywhere(&workbook, "[Q1=0.1 Q3=0.3 | 0%]");

    let mut workbook = open();
    percent(&mut workbook);
    let row = Op::DeleteRows {
        sheet: SheetId(0),
        at: 6,
        count: 1,
    };
    apply(&mut workbook, row);
    let [_, saved, reopened] = everywhere(&workbook);
    assert_eq!([saved, reopened], ["[Q1=0.1 Q2=0.2 | 0%]"; 2]);
}

/// A chart that stores no values: a series too large to draw does not cost the one beside it.
#[test]
fn a_large_series_with_a_blank_label_leaves_the_others_drawn() {
    let bare = |index, labels: &str, values: &str| {
        labelled_series(index, (labels, String::new()), (values, String::new()))
    };
    let long = "&".repeat(32_000);
    let rows = (2..=212).map(|row| (format!("C{row}"), format!("D{row}")));
    let rows = rows.collect::<Vec<_>>();
    let mut cells = vec![
        (0, "A2", "Spring"),
        (0, "A3", "Summer"),
        (0, "B2", "100"),
        (0, "B3", "200"),
    ];
    for (index, (label, value)) in rows.iter().enumerate() {
        if index != 1 {
            cells.push((0, label.as_str(), long.as_str()));
        }
        cells.push((0, value.as_str(), "1"));
    }
    let series = [
        bare(0, "Sheet1!$A$2:$A$3", "Sheet1!$B$2:$B$3"),
        bare(1, "Sheet1!$C$2:$C$212", "Sheet1!$D$2:$D$212"),
    ];
    let mut workbook = file_with_chart(&series, &cells, ("", ""));
    type_on(&mut workbook, 0, "B2", "101");
    let [drawn, ..] = everywhere(&workbook);
    assert_eq!(drawn, "[Spring=101 Summer=200 | -] [ | -]");
}
