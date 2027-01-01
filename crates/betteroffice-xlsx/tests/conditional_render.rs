use std::collections::HashSet;

use betteroffice_xlsx::{
    CalculationOptions, CellRef, DrawCmd, GridGeometry, Op, Sheet, SheetId, Viewport, Workbook,
    WorkbookModel,
};

const RED: &str = "#ffc7ce";
const GREEN: &str = "#c6efce";
const BLUE: &str = "#bdd7ee";

fn workbook(values: &[(&str, &str)], formats: &str, dxfs: &[&str]) -> Workbook {
    workbook_named(values, formats, dxfs, "")
}

/// [`workbook`] whose workbook part also holds `names`, a `definedNames`
/// element or nothing.
fn workbook_named(values: &[(&str, &str)], formats: &str, dxfs: &[&str], names: &str) -> Workbook {
    let cells: String = values
        .iter()
        .map(|(at, value)| {
            let row: String = at.chars().filter(char::is_ascii_digit).collect();
            let cell = match value.parse::<f64>() {
                Ok(_) => format!(r#"<c r="{at}"><v>{value}</v></c>"#),
                Err(_) => format!(r#"<c r="{at}" t="inlineStr"><is><t>{value}</t></is></c>"#),
            };
            format!(r#"<row r="{row}">{cell}</row>"#)
        })
        .collect();
    let dxfs: String = dxfs.iter().map(|dxf| format!("<dxf>{dxf}</dxf>")).collect();
    let parts: Vec<(String, Vec<u8>)> = vec![
        ("xl/workbook.xml".into(), format!(r#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>{names}</workbook>"#).into_bytes()),
        ("xl/_rels/workbook.xml.rels".into(), br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.to_vec()),
        ("xl/worksheets/sheet1.xml".into(), format!("<worksheet><sheetData>{cells}</sheetData>{formats}</worksheet>").into_bytes()),
        ("xl/styles.xml".into(), format!(r#"<styleSheet><cellXfs count="1"><xf/></cellXfs><dxfs count="{}">{dxfs}</dxfs></styleSheet>"#, dxfs.len()).into_bytes()),
    ];
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn fill(color: &str) -> String {
    format!(
        r#"<fill><patternFill><bgColor rgb="FF{}"/></patternFill></fill>"#,
        &color[1..]
    )
}

/// The rule-colored fills a display list paints, by `(row, col)`.
fn fills(workbook: &Workbook, viewport: &Viewport) -> Vec<((u32, u32), String)> {
    let geometry = GridGeometry::new(
        workbook.sheet(SheetId(0)).unwrap(),
        &workbook.model().styles,
    );
    let list = workbook.display_list(viewport).unwrap();
    list.commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::FillRect { x, y, color, .. } if [RED, GREEN, BLUE].contains(&&**color) => {
                let at = |offset: f32, start: fn(&GridGeometry, u32) -> f32| {
                    (0..200).rfind(|&index| start(&geometry, index) <= offset + 0.5)
                };
                Some((
                    (
                        at(y + viewport.y, GridGeometry::row_y)?,
                        at(x + viewport.x, GridGeometry::col_x)?,
                    ),
                    color.to_string(),
                ))
            }
            _ => None,
        })
        .collect()
}

/// `(text, color, bold, italic)` of each text run a display list paints.
fn texts(workbook: &Workbook) -> Vec<(String, String, bool, bool)> {
    let list = workbook.display_list(&viewport(0.0)).unwrap();
    list.commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::Text {
                text,
                color,
                bold,
                italic,
                ..
            } => Some((text.to_string(), color.to_string(), *bold, *italic)),
            _ => None,
        })
        .collect()
}

fn viewport(y: f32) -> Viewport {
    Viewport {
        x: 0.0,
        y,
        width: 400.0,
        height: 200.0,
    }
}

fn red(rows: &[u32]) -> Vec<((u32, u32), String)> {
    rows.iter().map(|&row| ((row, 0), RED.to_owned())).collect()
}

#[test]
fn a_cell_is_rule_paints_only_the_cells_it_matches() {
    let workbook = workbook(
        &[("A1", "1"), ("A2", "10"), ("A3", "3"), ("A4", "20")],
        r#"<conditionalFormatting sqref="A1:A4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>"#,
        &[&format!(
            r#"<font><b/><i/><color rgb="FF9C0006"/></font>{}"#,
            fill(RED)
        )],
    );
    assert_eq!(fills(&workbook, &viewport(0.0)), red(&[1, 3]));
    let styled = |text: &str| (text.to_owned(), "#9c0006".to_owned(), true, true);
    let texts = texts(&workbook);
    assert!(texts.contains(&styled("10")), "{texts:?}");
    assert!(texts.contains(&styled("20")), "{texts:?}");
    assert!(!texts.iter().any(|run| run.0 == "1" && run.2), "{texts:?}");
}

#[test]
fn an_expression_rule_shifts_its_relative_references_per_cell() {
    let workbook = workbook(
        &[("B1", "1"), ("B2", "0"), ("B3", "1"), ("B4", "0")],
        r#"<conditionalFormatting sqref="A1:A4"><cfRule type="expression" dxfId="0" priority="1"><formula>AND(B1&gt;0,$B$2=0)</formula></cfRule></conditionalFormatting>"#,
        &[&fill(RED)],
    );
    assert_eq!(fills(&workbook, &viewport(0.0)), red(&[0, 2]));
}

/// The formula of a rule on several areas counts from the top left corner of the rectangle around
/// them, in whatever order they stand, also where that corner is in none of them.
#[test]
fn a_rule_on_areas_in_any_order_counts_from_their_corner() {
    let values = [
        ("E1", "0"),
        ("E2", "0"),
        ("E4", "1"),
        ("E5", "0"),
        ("E6", "1"),
    ];
    let painted = |areas: &str, formula: &str| {
        let format = rule(areas, &expression(1, formula));
        fills(&workbook(&values, &format, &[&fill(RED)]), &viewport(0.0))
    };
    for areas in ["A1:A2 A4:A6", "A4:A6 A1:A2"] {
        assert_eq!(painted(areas, "E1=1"), red(&[3, 5]), "{areas}");
    }
    // counted from A2: A4 reads E4, and C2 reads G2, which is empty
    for areas in ["A4 C2", "C2 A4"] {
        assert_eq!(painted(areas, "E2=1"), red(&[3]), "{areas}");
    }
}

#[test]
fn priority_and_stop_if_true_pick_each_property() {
    let workbook = workbook(
        &[("A1", "1"), ("A2", "10"), ("A3", "20")],
        &format!(
            "{}{}",
            r#"<conditionalFormatting sqref="A1:A3"><cfRule type="cellIs" dxfId="2" priority="3" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>"#,
            r#"<conditionalFormatting sqref="A1:A3"><cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="greaterThan"><formula>15</formula></cfRule><cfRule type="cellIs" dxfId="1" priority="2" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>"#,
        ),
        &[
            &fill(RED),
            &fill(GREEN),
            &format!("<font><b/></font>{}", fill(BLUE)),
        ],
    );
    assert_eq!(
        fills(&workbook, &viewport(0.0)),
        [
            ((0, 0), BLUE.to_owned()),
            ((1, 0), GREEN.to_owned()),
            ((2, 0), RED.to_owned())
        ]
    );
    let bold: Vec<_> = texts(&workbook)
        .into_iter()
        .map(|(text, _, bold, _)| (text, bold))
        .collect();
    assert_eq!(
        bold,
        [
            ("1".into(), true),
            ("10".into(), true),
            ("20".into(), false)
        ]
    );
}

#[test]
fn a_top_rule_ranks_its_whole_range_when_part_is_in_view() {
    let values: Vec<(String, String)> = (1..=60)
        .map(|row| (format!("A{row}"), row.to_string()))
        .collect();
    let values: Vec<(&str, &str)> = values
        .iter()
        .map(|(at, value)| (at.as_str(), value.as_str()))
        .collect();
    let workbook = workbook(
        &values,
        r#"<conditionalFormatting sqref="A1:A60"><cfRule type="top10" dxfId="0" priority="1" rank="3"/><cfRule type="top10" dxfId="0" priority="2" rank="5" percent="1" bottom="1"/></conditionalFormatting>"#,
        &[&fill(RED)],
    );
    assert_eq!(fills(&workbook, &viewport(0.0)), red(&[0, 1, 2]));
    let geometry = GridGeometry::new(
        workbook.sheet(SheetId(0)).unwrap(),
        &workbook.model().styles,
    );
    assert_eq!(
        fills(&workbook, &viewport(geometry.row_y(50))),
        red(&[57, 58, 59])
    );
}

#[test]
fn average_duplicate_and_text_rules_paint_their_matches() {
    let workbook = workbook(
        &[
            ("A1", "1"),
            ("A2", "2"),
            ("A3", "9"),
            ("B1", "x"),
            ("B2", "Y"),
            ("B3", "y"),
            ("C1", "overdue"),
            ("C2", "paid"),
        ],
        r#"<conditionalFormatting sqref="A1:A3"><cfRule type="aboveAverage" dxfId="0" priority="1"/></conditionalFormatting><conditionalFormatting sqref="B1:B3"><cfRule type="duplicateValues" dxfId="0" priority="2"/></conditionalFormatting><conditionalFormatting sqref="C1:C2"><cfRule type="containsText" dxfId="0" priority="3" operator="containsText" text="due"><formula>NOT(ISERROR(SEARCH("due",C1)))</formula></cfRule></conditionalFormatting>"#,
        &[&fill(RED)],
    );
    let mut painted: Vec<_> = fills(&workbook, &viewport(0.0))
        .into_iter()
        .map(|(at, _)| at)
        .collect();
    painted.sort();
    assert_eq!(painted, [(0, 2), (1, 1), (2, 0), (2, 1)]);
}

fn rule(sqref: &str, rules: &str) -> String {
    format!(r#"<conditionalFormatting sqref="{sqref}">{rules}</conditionalFormatting>"#)
}

fn expression(priority: u32, formula: &str) -> String {
    format!(
        r#"<cfRule type="expression" dxfId="0" priority="{priority}"><formula>{formula}</formula></cfRule>"#
    )
}

/// A rule above zero painting `dxfId` 0 at `priority`.
fn positive(priority: u32) -> String {
    format!(
        r#"<cfRule type="cellIs" dxfId="0" priority="{priority}" operator="greaterThan"><formula>0</formula></cfRule>"#
    )
}

/// A time period rule painting `dxfId` 1, a kind not evaluated.
fn time_period(priority: u32, stop: bool) -> String {
    format!(
        r#"<cfRule type="timePeriod" dxfId="1" priority="{priority}" stopIfTrue="{}" timePeriod="today"><formula>FLOOR(A1,1)=TODAY()</formula></cfRule>"#,
        u8::from(stop)
    )
}

fn assert_unpainted(workbook: &Workbook, case: &str) {
    let painted = fills(workbook, &viewport(0.0));
    assert!(painted.is_empty(), "{case}: {painted:?}");
}

#[test]
fn a_not_between_rule_with_an_error_bound_paints_nothing() {
    let workbook = workbook(
        &[("A1", "5"), ("A2", "50")],
        &rule(
            "A1:A2",
            r#"<cfRule type="cellIs" dxfId="0" priority="1" operator="notBetween"><formula>1/0</formula><formula>10</formula></cfRule>"#,
        ),
        &[&fill(RED)],
    );
    assert_unpainted(&workbook, "notBetween");
    assert_eq!(workbook.conditional_stats().withheld_error_bound, 2);
}

#[test]
fn a_rule_formula_unreadable_at_the_sheet_edge_withholds_the_rules_below_it() {
    let workbook = workbook(
        &[("A1", "1"), ("B1", "1"), ("C1", "1")],
        &rule(
            "A1:C1",
            &format!(
                r#"<cfRule type="expression" dxfId="1" priority="1" stopIfTrue="1"><formula>ISERROR(SUM(XFB:XFC))</formula></cfRule>{}"#,
                positive(2)
            ),
        ),
        &[&fill(RED), &fill(GREEN)],
    );
    assert_eq!(
        fills(&workbook, &viewport(0.0)),
        [((0, 0), RED.to_owned()), ((0, 1), RED.to_owned())]
    );
    assert_eq!(workbook.conditional_stats().withheld_unparsable, 1);
}

#[test]
fn a_rule_the_calc_engine_refuses_for_size_paints_nothing() {
    let workbook = workbook(
        &[("A1", "1"), ("A2", "1")],
        &[
            rule("A1:A2", &expression(1, "ISERROR(SUM($B$1:$Z$50000))")),
            rule("C1:C2", &expression(2, "ISERROR(SUM(D1:Z50000))")),
        ]
        .concat(),
        &[&fill(RED)],
    );
    assert_unpainted(&workbook, "refused");
    assert_eq!(workbook.conditional_stats().withheld_refused, 4);
}

#[test]
fn an_unsupported_rule_withholds_every_format_on_the_cells_it_covers() {
    let book = |rules: String| {
        workbook(
            &[("A1", "1"), ("A2", "2")],
            &rule("A1:A2", &rules),
            &[&fill(RED), &fill(GREEN)],
        )
    };
    for unsupported in [
        time_period(1, true),
        time_period(1, false),
        r#"<cfRule type="cellIs" dxfId="1" priority="1" operator="sometimes"><formula>0</formula></cfRule>"#.to_owned(),
        r#"<cfRule type="top10" dxfId="1" priority="1"/>"#.to_owned(),
    ] {
        let workbook = book(unsupported.clone() + &positive(2));
        assert_unpainted(&workbook, &unsupported);
        assert_eq!(
            workbook.conditional_stats().withheld_unsupported,
            2,
            "{unsupported}"
        );
    }
    let bar = r#"<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/></dataBar></cfRule>"#;
    assert_eq!(
        fills(&book(bar.to_owned() + &positive(2)), &viewport(0.0)),
        red(&[0, 1])
    );
}

/// A scale from black at the smallest number to white at the stop `upper`.
fn color_scale(upper: &str) -> String {
    format!(
        r#"<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/>{upper}<color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule>"#
    )
}

/// The fill of A1, A2... in a sheet whose column A holds `values`.
fn scale_fills(values: &[&str], scale: &str) -> Vec<Option<String>> {
    let cells: Vec<(String, &str)> = values
        .iter()
        .enumerate()
        .map(|(row, value)| (format!("A{}", row + 1), *value))
        .collect();
    let cells: Vec<(&str, &str)> = cells.iter().map(|(at, value)| (&**at, *value)).collect();
    let rules = format!(
        r#"<cfRule type="colorScale" priority="1"><colorScale>{scale}</colorScale></cfRule>"#
    );
    let book = workbook(&cells, &rule("A1:A9", &rules), &[]);
    column_fills(&book, values.len() as u32)
}

/// The fill of A1, A2... of `book` in its first `rows` rows.
fn column_fills(book: &Workbook, rows: u32) -> Vec<Option<String>> {
    let geometry = GridGeometry::new(book.sheet(SheetId(0)).unwrap(), &book.model().styles);
    let list = book.display_list(&viewport(0.0)).unwrap();
    (0..rows)
        .map(|row| {
            list.commands.iter().find_map(|command| match command {
                DrawCmd::FillRect { x, y, h, color, .. }
                    if (x - geometry.col_x(0)).abs() < 0.5
                        && (y - geometry.row_y(row)).abs() < 0.5
                        && *h < 100.0 =>
                {
                    Some(color.to_string())
                }
                _ => None,
            })
        })
        .collect()
}

#[test]
fn a_color_scale_blends_between_its_stops() {
    let two =
        r#"<cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/>"#;
    assert_eq!(
        scale_fills(&["0", "5", "10", "text"], two),
        [
            Some("#ff0000".into()),
            Some("#808000".into()),
            Some("#00ff00".into()),
            None
        ]
    );
    let three = r#"<cfvo type="num" val="2"/><cfvo type="percentile" val="50"/><cfvo type="percent" val="80"/><color rgb="FF000000"/><color rgb="FF0000FF"/><color rgb="FFFFFFFF"/>"#;
    assert_eq!(
        scale_fills(&["0", "4", "10", "3"], three),
        [
            Some("#000000".into()),
            Some("#1c1cff".into()),
            Some("#ffffff".into()),
            Some("#0000aa".into())
        ]
    );
}

#[test]
fn a_color_scale_reads_its_percentiles_from_cells_in_any_order() {
    let scale = r#"<cfvo type="percentile" val="10"/><cfvo type="percentile" val="50"/><cfvo type="percentile" val="90"/><color rgb="FF000000"/><color rgb="FF0000FF"/><color rgb="FFFFFFFF"/>"#;
    assert_eq!(
        scale_fills(&["9", "1", "5", "3", "7"], scale),
        ["#ffffff", "#000000", "#0000ff", "#000060", "#9f9fff"].map(|color| Some(color.into()))
    );
}

#[test]
fn a_color_scale_with_a_stop_that_is_no_number_leaves_the_other_rules_alone() {
    for value in [
        "$A$2",
        "RAND()",
        "SUM(1,",
        "Data!$A$2",
        "NaN",
        "Inf",
        "1e999",
        "",
    ] {
        for kind in ["num", "percent", "percentile", "formula"] {
            let scale = color_scale(&format!(r#"<cfvo type="{kind}" val="{value}"/>"#));
            let book = workbook(
                &[("A1", "10"), ("A2", "20")],
                &rule("A1:A2", &(scale + &expression(2, "TRUE"))),
                &[&fill(RED)],
            );
            let red = [Some(RED.to_owned()), Some(RED.to_owned())];
            assert_eq!(column_fills(&book, 2), red, "{kind} {value}");
        }
    }
}

#[test]
fn a_color_scale_with_more_than_three_stops_is_not_painted() {
    let stops = |count: usize| {
        r#"<cfvo type="num" val="0"/>"#.repeat(count) + &r#"<color rgb="FF000000"/>"#.repeat(count)
    };
    assert_eq!(scale_fills(&["5"], &stops(3)), [Some("#000000".into())]);
    assert_eq!(scale_fills(&["5"], &stops(4)), [None]);
}

#[test]
fn a_color_scale_moved_by_a_row_edit_is_unpainted_until_undo() {
    let sheet = SheetId(0);
    let options = CalculationOptions::default();
    let painted = ["#000000", "#808080", "#ffffff", "", ""];
    let fills = |book: &Workbook| {
        let fills = column_fills(book, 5).into_iter();
        fills.map(Option::unwrap_or_default).collect::<Vec<_>>()
    };
    let edited = |sqref: &str, stop: &str, op: Op| {
        let mut book = workbook(
            &[("A1", "0"), ("A2", "5"), ("A3", "10"), ("B9", "1")],
            &rule(sqref, &color_scale(stop)),
            &[],
        );
        assert_eq!(fills(&book), painted);
        assert!(book.apply_ops(vec![op], options).unwrap().applied);
        let edited = fills(&book);
        book.undo(options).unwrap();
        assert_eq!(fills(&book), painted);
        book.redo(options).unwrap();
        assert_eq!(fills(&book), edited);
        edited
    };
    let insert = |at| Op::InsertRows {
        sheet,
        at,
        count: 1,
    };
    let delete = |at| Op::DeleteRows {
        sheet,
        at,
        count: 1,
    };
    let max = r#"<cfvo type="max"/>"#;
    for at in 0..3 {
        assert_eq!(edited("A1:A3", max, insert(at)), [""; 5]);
        assert_eq!(edited("A1:A3", max, delete(at)), [""; 5]);
    }
    assert_eq!(edited("A1:A3", max, insert(3)), painted);
    assert_eq!(edited("A1:A3", max, delete(3)), painted);
    let column = edited("A1:A1048576", max, insert(0));
    assert_eq!(column, ["", "#000000", "#808080", "#ffffff", ""]);
}

#[test]
fn an_edit_of_blank_rows_counts_when_it_moves_a_color_scale() {
    let sheet = SheetId(0);
    let options = CalculationOptions::default();
    let open = |sqref: &str| {
        workbook(
            &[("A1", "0"), ("A2", "5"), ("A3", "10")],
            &rule(sqref, &color_scale(r#"<cfvo type="max"/>"#)),
            &[],
        )
    };
    let fills = |book: &Workbook| {
        let fills = column_fills(book, 8).into_iter();
        fills.map(Option::unwrap_or_default).collect::<Vec<_>>()
    };
    let insert = |at| Op::InsertRows {
        sheet,
        at,
        count: 1,
    };
    let delete = |at| Op::DeleteRows {
        sheet,
        at,
        count: 1,
    };
    let painted = ["#000000", "#808080", "#ffffff", "", "", "", "", ""];
    let mut book = open("A1:A8");
    assert!(!book.apply_ops(vec![insert(8)], options).unwrap().applied);
    assert_eq!(fills(&book), painted);
    for edit in [insert(5), insert(6), delete(5)] {
        assert!(book.apply_ops(vec![edit], options).unwrap().applied);
        assert_eq!(fills(&book), [""; 8]);
    }
    assert!(book.apply_ops(vec![delete(5)], options).unwrap().applied);
    assert_eq!(fills(&book), painted);
    assert_eq!(fills(&open("A1:A3 B:B")), [""; 8]);
}

#[test]
fn an_edit_of_blank_rows_beside_the_sheet_of_a_moved_color_scale_does_not_count() {
    let sheet = |formats: &str| {
        format!(
            r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>{formats}</worksheet>"#
        )
    };
    let scale = rule("A1:A3", &color_scale(r#"<cfvo type="max"/>"#));
    let parts: Vec<(String, Vec<u8>)> = vec![
        ("xl/workbook.xml".into(), br#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets></workbook>"#.to_vec()),
        ("xl/_rels/workbook.xml.rels".into(), br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#.to_vec()),
        ("xl/worksheets/sheet1.xml".into(), sheet(&scale).into_bytes()),
        ("xl/worksheets/sheet2.xml".into(), sheet("").into_bytes()),
    ];
    let mut book = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let options = CalculationOptions::default();
    let mut insert = |sheet, at| {
        let count = 1;
        let ops = vec![Op::InsertRows { sheet, at, count }];
        book.apply_ops(ops, options).unwrap().applied
    };
    assert!(insert(SheetId(0), 0));
    assert!(!insert(SheetId(1), 50));
    assert!(insert(SheetId(0), 50));
}

#[test]
fn a_color_scale_is_unpainted_without_its_file() {
    let opened = workbook(
        &[("A1", "1")],
        &rule("A1", &color_scale(r#"<cfvo type="max"/>"#)),
        &[],
    );
    assert_eq!(column_fills(&opened, 1), [Some("#000000".into())]);
    let bare = Workbook::from_model(opened.model().clone()).unwrap();
    assert_eq!(column_fills(&bare, 1), [None]);
}

#[test]
fn a_color_scale_moved_by_a_column_edit_is_unpainted() {
    let sheet = SheetId(0);
    let scale = color_scale(r#"<cfvo type="max"/>"#);
    let mut book = workbook(
        &[("A1", "0"), ("A2", "5"), ("B1", "10")],
        &rule("A1:B2", &scale),
        &[],
    );
    let painted = |book: &Workbook| {
        let geometry = GridGeometry::new(book.sheet(sheet).unwrap(), &book.model().styles);
        let list = book.display_list(&viewport(0.0)).unwrap();
        let fills = list.commands.iter().filter_map(|command| match command {
            DrawCmd::FillRect { x, h, color, .. } if *h < 100.0 => {
                let col = (0..5).find(|&col| (x - geometry.col_x(col)).abs() < 0.5)?;
                ["#000000", "#808080", "#ffffff"]
                    .contains(&&**color)
                    .then(|| (col, color.to_string()))
            }
            _ => None,
        });
        fills.collect::<HashSet<_>>()
    };
    let at = |cols: [u32; 3]| {
        let colors = ["#000000", "#ffffff", "#808080"].map(str::to_owned);
        cols.into_iter().zip(colors).collect::<HashSet<_>>()
    };
    assert_eq!(painted(&book), at([0, 1, 0]));
    let mut insert = |col| {
        let insert = Op::InsertCols {
            sheet,
            at: col,
            count: 1,
        };
        book.apply_ops(vec![insert], CalculationOptions::default())
            .unwrap();
        painted(&book)
    };
    assert_eq!(insert(2), at([0, 1, 0]));
    assert!(insert(1).is_empty());
}

#[test]
fn a_color_scale_paints_between_the_rules_above_and_below_it() {
    let book = workbook(
        &[("A1", "0"), ("A2", "5"), ("A3", "10")],
        &rule(
            "A1:A3",
            &(expression(1, "A1=5")
                + r#"<cfRule type="colorScale" priority="2" stopIfTrue="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule>"#
                + &expression(3, "TRUE")),
        ),
        &[&format!("<font><b/></font>{}", fill(RED))],
    );
    assert_eq!(
        column_fills(&book, 3),
        ["#000000", RED, "#ffffff"].map(|color| Some(color.to_owned()))
    );
    for value in ["0", "5", "10"] {
        assert!(texts(&book).iter().any(|text| text.0 == value && text.2));
    }
}

#[test]
fn an_undecidable_color_scale_withholds_only_the_fill_of_cells_with_numbers() {
    let scale = color_scale(r#"<cfvo type="max"/>"#);
    let book = workbook(
        &[("A1", "1"), ("A2", "text")],
        &rule("A1:A2 A2", &(scale + &expression(2, "TRUE"))),
        &[&format!("<font><b/></font>{}", fill(RED))],
    );
    assert_eq!(fills(&book, &viewport(0.0)), red(&[1]));
    assert!(texts(&book).iter().all(|text| text.2));
    assert_eq!(withheld(&book, "overlapping"), 1);
}

#[test]
fn an_unknown_rule_a_cell_reaches_withholds_the_formats_of_certain_rules() {
    let book = |rules: String| {
        workbook(
            &[("A1", "1")],
            &rule("A1", &rules),
            &[&format!("<font><b/></font>{}", fill(RED)), &fill(GREEN)],
        )
    };
    let bold = |workbook: &Workbook| texts(workbook).iter().any(|run| run.0 == "1" && run.2);
    for rules in [
        positive(1) + &time_period(2, false),
        time_period(1, false) + &positive(2),
    ] {
        let workbook = book(rules.clone());
        assert_unpainted(&workbook, &rules);
        assert!(!bold(&workbook), "{rules}");
    }
    let stopping = r#"<cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="greaterThan"><formula>0</formula></cfRule>"#;
    let stopped = book(stopping.to_owned() + &time_period(2, false));
    assert_eq!(fills(&stopped, &viewport(0.0)), red(&[0]));
    assert!(bold(&stopped));
}

/// A solid differential fill naming `foreground` and `background`, each
/// written only when given.
fn solid(foreground: Option<&str>, background: Option<&str>) -> String {
    let side = |name: &str, color: Option<&str>| {
        color.map_or(String::new(), |color| {
            format!(r#"<{name} rgb="FF{}"/>"#, &color[1..])
        })
    };
    format!(
        r#"<fill><patternFill patternType="solid">{}{}</patternFill></fill>"#,
        side("fgColor", foreground),
        side("bgColor", background)
    )
}

#[test]
fn a_conditional_fill_paints_one_color_and_withholds_two_different_ones() {
    for (dxf, shown) in [
        (fill(RED), true),
        (solid(None, Some(RED)), true),
        (solid(Some(RED), None), true),
        (solid(Some(RED), Some(RED)), true),
        (solid(Some(RED), Some(GREEN)), false),
    ] {
        let workbook = workbook(
            &[("A1", "1"), ("A2", "2")],
            &rule(
                "A1:A2",
                r#"<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1</formula></cfRule><cfRule type="cellIs" dxfId="1" priority="2" operator="greaterThan"><formula>0</formula></cfRule>"#,
            ),
            &[&format!("<font><b/></font>{dxf}"), &fill(BLUE)],
        );
        let mut expected = vec![((0, 0), BLUE.to_owned())];
        if shown {
            expected.push(((1, 0), RED.to_owned()));
        }
        assert_eq!(fills(&workbook, &viewport(0.0)), expected, "{dxf}");
        let bold: Vec<_> = texts(&workbook)
            .into_iter()
            .map(|(text, _, bold, _)| (text, bold))
            .collect();
        assert_eq!(bold, [("1".into(), false), ("2".into(), true)], "{dxf}");
        assert_eq!(
            workbook.conditional_stats().withheld_fill,
            u64::from(!shown),
            "{dxf}"
        );
    }
}

#[test]
fn a_table_style_with_two_fill_colors_paints_and_saves_as_read_before() {
    let dxf = r#"<dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FF0000FF"/></patternFill></fill></dxf>"#;
    let rels = |body: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>"#
        )
    };
    let link = |id: &str, kind: &str, target: &str| {
        format!(
            r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#
        )
    };
    let parts: Vec<(String, Vec<u8>)> = [
        (
            "xl/workbook.xml",
            r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_owned(),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels(&(link("rId1", "worksheet", "worksheets/sheet1.xml")
                + &link("rId2", "styles", "styles.xml"))),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet><cellXfs count="1"><xf/></cellXfs><dxfs count="1">{dxf}</dxfs><tableStyles count="1"><tableStyle name="Mixed" pivot="0" count="1"><tableStyleElement type="headerRow" dxfId="0"/></tableStyle></tableStyles></styleSheet>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c><c r="B1" t="inlineStr"><is><t>b</t></is></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row></sheetData></worksheet>"#.to_owned(),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels(&link("rId1", "table", "../tables/table1.xml")),
        ),
        (
            "xl/tables/table1.xml",
            r#"<table id="1" name="T" displayName="T" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns><tableStyleInfo name="Mixed" showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="0"/></table>"#.to_owned(),
        ),
    ]
    .into_iter()
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
    .collect();
    let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let colors: Vec<String> = workbook
        .display_list(&viewport(0.0))
        .unwrap()
        .commands
        .iter()
        .filter_map(|command| match command {
            DrawCmd::FillRect { color, .. } => Some(color.to_string()),
            _ => None,
        })
        .collect();
    assert!(colors.iter().any(|color| color == "#ff0000"), "{colors:?}");
    assert!(!colors.iter().any(|color| color == "#0000ff"), "{colors:?}");
    let saved = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
    let styles = saved
        .iter()
        .find(|(path, _)| path == "xl/styles.xml")
        .map(|(_, bytes)| String::from_utf8_lossy(bytes).into_owned())
        .unwrap();
    assert!(styles.contains(dxf), "{styles}");
}

#[test]
fn a_rule_reading_random_numbers_paints_nothing() {
    let names = r#"<definedNames><definedName name="Draw">RAND()</definedName><definedName name="Later">Draw+1</definedName></definedNames>"#;
    for formula in [
        "SUM(RANDARRAY(1))&gt;=0",
        "RAND()&gt;=0",
        "RANDBETWEEN(1,1)=1",
        "ISERROR(Later)",
    ] {
        let workbook = workbook_named(
            &[("A1", "1")],
            &rule("A1", &expression(1, formula)),
            &[&fill(RED)],
            names,
        );
        assert_unpainted(&workbook, formula);
        assert_eq!(
            workbook.conditional_stats().withheld_volatile,
            1,
            "{formula}"
        );
    }
}

#[test]
fn a_rule_reading_a_volatile_released_definition_is_withheld() {
    let names = r#"<definedNames><definedName name="RandPath">RAND()+IFERROR('C:\Books\Data.xlsx'!A1,0)</definedName></definedNames>"#;
    let formula = "RandPath&gt;=0";
    let workbook = workbook_named(
        &[("A1", "1")],
        &rule("A1", &expression(1, formula)),
        &[&fill(RED)],
        names,
    );
    assert_unpainted(&workbook, formula);
    assert_eq!(workbook.conditional_stats().withheld_volatile, 1);
}

#[test]
fn a_range_rule_over_overlapping_areas_paints_nothing() {
    for kind in [
        r#"type="duplicateValues""#,
        r#"type="top10" rank="1""#,
        r#"type="aboveAverage""#,
    ] {
        let workbook = workbook(
            &[("A1", "1"), ("A2", "2"), ("A3", "3")],
            &rule(
                "A1:A2 A2:A3",
                &format!(r#"<cfRule {kind} dxfId="0" priority="1"/>"#),
            ),
            &[&fill(RED)],
        );
        assert_unpainted(&workbook, kind);
        assert_eq!(
            workbook.conditional_stats().withheld_overlapping,
            3,
            "{kind}"
        );
    }
}

/// The cells withheld for `reason`, read from the counters by name: none
/// when no counter has that name.
fn withheld(workbook: &Workbook, reason: &str) -> u64 {
    let stats = format!("{:?}", workbook.conditional_stats());
    let Some((_, rest)) = stats.split_once(&format!(" withheld_{reason}: ")) else {
        return 0;
    };
    let digits: String = rest.chars().take_while(char::is_ascii_digit).collect();
    digits.parse().unwrap()
}

/// A call to a function the calc engine does not implement, whose error a
/// handler turns into `TRUE` where Excel computes `FALSE`.
const GAP: &str = r#"ISERROR(REGEXTEST("abc","^a"))"#;

fn gap_book(sqref: &str, rules: &str) -> Workbook {
    workbook(
        &[
            ("A1", "1"),
            ("A2", "1"),
            ("A3", "1"),
            ("B1", "abc"),
            ("B2", "abc"),
            ("B3", "abc"),
        ],
        &rule(sqref, rules),
        &[&fill(RED), &fill(GREEN)],
    )
}

#[test]
fn a_rule_the_calc_engine_cannot_evaluate_in_full_paints_nothing() {
    for (sqref, formula, cells) in [
        ("A1", GAP.to_owned(), 1),
        ("A1:A3", GAP.to_owned(), 3),
        ("A1:A3", r#"ISERROR(REGEXTEST(B1,"^a"))"#.to_owned(), 3),
        ("A1:A3", format!("AND({GAP},SUM(1:1)&gt;=0)"), 3),
        ("A1:A3", "ISERROR(SUM('[1]Data'!$B$1:$B$2))".to_owned(), 3),
    ] {
        let workbook = gap_book(sqref, &expression(1, &formula));
        assert_unpainted(&workbook, &formula);
        assert_eq!(withheld(&workbook, "engine_gap"), cells, "{formula}");
    }
}

#[test]
fn a_rule_the_calc_engine_cannot_evaluate_withholds_the_certain_rules_beside_it() {
    for rules in [
        expression(1, GAP) + &positive(2),
        positive(1) + &expression(2, GAP),
    ] {
        let workbook = gap_book("A1", &rules);
        assert_unpainted(&workbook, &rules);
        assert_eq!(withheld(&workbook, "engine_gap"), 1, "{rules}");
    }
    let stopping = r#"<cfRule type="cellIs" dxfId="1" priority="1" stopIfTrue="1" operator="greaterThan"><formula>0</formula></cfRule>"#;
    let stopped = gap_book("A1", &(stopping.to_owned() + &expression(2, GAP)));
    assert_eq!(
        fills(&stopped, &viewport(0.0)),
        [((0, 0), GREEN.to_owned())]
    );
    assert_eq!(withheld(&stopped, "engine_gap"), 0);
}

#[test]
fn a_rule_whose_formula_meets_an_error_value_still_paints() {
    let workbook = gap_book("A1", &expression(1, "ISERROR(1/0)"));
    assert_eq!(fills(&workbook, &viewport(0.0)), red(&[0]));
    assert_eq!(withheld(&workbook, "engine_gap"), 0);
}

/// The cells the whole-range builds of one edit may read: twice the calc
/// engine's cell visits per evaluation.
const WHOLE_RANGE_BUDGET: u64 = 2 * xlsx_calc::eval::MAX_EVALUATION_CELL_VISITS;
/// The rows a budget sheet uses, its last cell being in this one.
const USED_ROWS: u64 = 50_000;

/// The letters of the 0-based column `index`.
fn column(index: u64) -> String {
    let mut letters = Vec::new();
    let mut rest = index + 1;
    while rest > 0 {
        rest -= 1;
        letters.push(char::from(b'A' + (rest % 26) as u8));
        rest /= 26;
    }
    letters.iter().rev().collect()
}

/// The last column of a band from column C whose used rows hold `cells`.
fn band_end(cells: u64) -> String {
    assert_eq!(cells % USED_ROWS, 0);
    column(2 + cells / USED_ROWS - 1)
}

/// The band from column C whose used rows hold `cells`.
fn band(cells: u64) -> String {
    format!("C1:{}{USED_ROWS}", band_end(cells))
}

fn duplicates(priority: u32) -> String {
    format!(r#"<cfRule type="duplicateValues" dxfId="0" priority="{priority}"/>"#)
}

/// A sheet using `USED_ROWS` rows whose duplicate pairs are 7 in A1:A2 and 8
/// in B1:B2, with `column_c` in C1:C2, `extra` and `rules`.
fn budget_book(column_c: [&str; 2], extra: &[(&str, &str)], rules: &[String]) -> Workbook {
    let end = format!("AU{USED_ROWS}");
    let mut values = vec![
        ("A1", "7"),
        ("A2", "7"),
        ("B1", "8"),
        ("B2", "8"),
        ("C1", column_c[0]),
        ("C2", column_c[1]),
        (end.as_str(), "1"),
    ];
    values.extend_from_slice(extra);
    workbook(&values, &rules.concat(), &[&fill(RED), &fill(GREEN)])
}

/// Duplicate rules over A and over B, each reading two cells once built.
fn first_rules() -> Vec<String> {
    vec![
        rule(&format!("A1:A{USED_ROWS}"), &duplicates(1)),
        rule(&format!("B1:B{USED_ROWS}"), &duplicates(2)),
    ]
}

fn sorted_fills(workbook: &Workbook) -> Vec<((u32, u32), String)> {
    let mut painted = fills(workbook, &viewport(0.0));
    painted.sort();
    painted
}

fn red_at(cells: &[(u32, u32)]) -> Vec<((u32, u32), String)> {
    cells.iter().map(|&at| (at, RED.to_owned())).collect()
}

const PAIRS_OF_A_AND_B: [(u32, u32); 4] = [(0, 0), (0, 1), (1, 0), (1, 1)];

/// Cells evaluated rendering `workbook` less those evaluated rendering
/// `without`, the same sheet without the rule past the budget.
fn evaluated_beyond(workbook: &Workbook, without: &Workbook) -> u64 {
    fills(without, &viewport(0.0));
    let beyond =
        workbook.conditional_stats().evaluated_cells - without.conditional_stats().evaluated_cells;
    assert!(beyond > 0);
    beyond
}

/// A direct edit of AV1, a cell no budget rule covers.
fn edit_outside(workbook: &mut Workbook) {
    workbook
        .edit_cell(
            SheetId(0),
            CellRef::new(0, 47),
            "1",
            CalculationOptions::default(),
        )
        .unwrap();
}

#[test]
fn a_duplicate_rule_past_the_edit_budget_paints_nothing() {
    let mut rules = first_rules();
    rules.push(rule(&band(WHOLE_RANGE_BUDGET), &duplicates(3)));
    let mut workbook = budget_book(["9", "9"], &[], &rules);
    assert_eq!(sorted_fills(&workbook), red_at(&PAIRS_OF_A_AND_B));
    assert_eq!(workbook.conditional_stats().aggregate_builds, 2);
    let without = budget_book(["9", "9"], &[], &first_rules());
    let refused = workbook.conditional_stats().withheld_refused;
    assert_eq!(refused, evaluated_beyond(&workbook, &without));

    edit_outside(&mut workbook);
    assert_eq!(sorted_fills(&workbook), red_at(&PAIRS_OF_A_AND_B));
    let stats = workbook.conditional_stats();
    assert_eq!(stats.aggregate_builds, 4);
    assert_eq!(stats.withheld_refused, 2 * refused);
}

#[test]
fn a_count_table_past_the_edit_budget_is_not_built_and_paints_nothing() {
    let range = format!("$C$1:${}${USED_ROWS}", band_end(WHOLE_RANGE_BUDGET));
    let rules = [
        rule(&format!("A1:A{USED_ROWS}"), &duplicates(1)),
        rule(
            "C1:C2",
            &expression(2, &format!("COUNTIF({range},C1)&gt;1")),
        ),
    ];
    let workbook = budget_book(["9", "9"], &[], &rules);
    assert_eq!(sorted_fills(&workbook), red_at(&[(0, 0), (1, 0)]));
    assert_eq!(workbook.conditional_stats().withheld_refused, 2);
    assert_eq!(workbook.conditional_stats().aggregate_builds, 1);
}

#[test]
fn a_top_rule_past_the_edit_budget_paints_nothing() {
    let first = rule(&format!("A1:A{USED_ROWS}"), &duplicates(1));
    let top = rule(
        &band(WHOLE_RANGE_BUDGET),
        r#"<cfRule type="top10" dxfId="0" priority="2" rank="1"/>"#,
    );
    let workbook = budget_book(["9", "3"], &[], &[first.clone(), top]);
    assert_eq!(sorted_fills(&workbook), red_at(&[(0, 0), (1, 0)]));
    assert_eq!(workbook.conditional_stats().aggregate_builds, 1);
    let without = budget_book(["9", "3"], &[], &[first]);
    assert_eq!(
        workbook.conditional_stats().withheld_refused,
        evaluated_beyond(&workbook, &without)
    );
}

/// The duplicate pairs of A, B and C.
const PAIRS_OF_A_B_AND_C: [(u32, u32); 6] = [(0, 0), (0, 1), (0, 2), (1, 0), (1, 1), (1, 2)];

#[test]
fn whole_range_builds_within_the_edit_budget_all_paint() {
    let mut rules = first_rules();
    rules.push(rule(&band(WHOLE_RANGE_BUDGET - USED_ROWS), &duplicates(3)));
    let workbook = budget_book(["9", "9"], &[], &rules);
    assert_eq!(sorted_fills(&workbook), red_at(&PAIRS_OF_A_B_AND_C));
    assert_eq!(workbook.conditional_stats().aggregate_builds, 3);
    assert_eq!(workbook.conditional_stats().withheld_refused, 0);

    let wide = format!(
        "A1:{}{USED_ROWS}",
        column(WHOLE_RANGE_BUDGET / 2 / USED_ROWS - 1)
    );
    let sparse = budget_book(
        ["9", "9"],
        &[],
        &[
            rule(&wide, &duplicates(1)),
            rule(&wide, &duplicates(2)),
            rule(&wide, &duplicates(3)),
        ],
    );
    assert_eq!(sorted_fills(&sparse), red_at(&PAIRS_OF_A_B_AND_C));
    assert_eq!(sparse.conditional_stats().aggregate_builds, 3);
    assert_eq!(sparse.conditional_stats().withheld_refused, 0);
}

#[test]
fn a_rule_without_a_whole_range_build_paints_beside_a_rule_past_the_budget() {
    let mut rules = first_rules();
    rules.push(rule(&band(WHOLE_RANGE_BUDGET), &duplicates(3)));
    rules.push(rule(
        "A3:A4",
        r#"<cfRule type="cellIs" dxfId="1" priority="4" operator="greaterThan"><formula>0</formula></cfRule>"#,
    ));
    let workbook = budget_book(["9", "9"], &[("A3", "5"), ("A4", "6")], &rules);
    let green: Vec<_> = sorted_fills(&workbook)
        .into_iter()
        .filter(|(_, color)| color == GREEN)
        .collect();
    assert_eq!(
        green,
        [((2, 0), GREEN.to_owned()), ((3, 0), GREEN.to_owned())]
    );
}

#[test]
fn each_edit_starts_the_whole_range_budget_again() {
    let mut alone = budget_book(
        ["9", "9"],
        &[],
        &[rule(&band(WHOLE_RANGE_BUDGET), &duplicates(1))],
    );
    assert_eq!(sorted_fills(&alone), red_at(&[(0, 2), (1, 2)]));
    edit_outside(&mut alone);
    assert_eq!(sorted_fills(&alone), red_at(&[(0, 2), (1, 2)]));
    assert_eq!(alone.conditional_stats().aggregate_builds, 2);
}

#[test]
fn a_color_scale_leaves_the_other_rules_their_edit_budget() {
    let rules = [
        rule("A1:A2", &color_scale(r#"<cfvo type="max"/>"#)),
        rule(&band(WHOLE_RANGE_BUDGET), &duplicates(2)),
    ];
    let workbook = budget_book(["9", "9"], &[], &rules);
    assert_eq!(sorted_fills(&workbook), red_at(&[(0, 2), (1, 2)]));
    assert_eq!(workbook.conditional_stats().withheld_refused, 0);
}

#[test]
fn a_color_scale_past_the_edit_budget_leaves_its_cells_without_a_fill() {
    let rules = [rule(
        &band(WHOLE_RANGE_BUDGET + USED_ROWS),
        &(color_scale(r#"<cfvo type="max"/>"#) + &expression(2, "C1=9")),
    )];
    let workbook = budget_book(["9", "9"], &[], &rules);
    assert!(sorted_fills(&workbook).is_empty());
    assert_eq!(workbook.conditional_stats().withheld_refused, 2);
}

/// A workbook whose A1 is a shared string with a bold run, A2 a plain text and
/// B1 the number 1, with `dxf` as the format `formats` names.
fn rich_book(formats: &str, dxf: &str) -> Workbook {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Sheet1")],
        ..WorkbookModel::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let sheet = format!(
        r#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>1</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>plain</t></is></c></row></sheetData>{formats}</worksheet>"#
    );
    let strings = r#"<sst><si><r><rPr><b/></rPr><t>Rich</t></r><r><t>text</t></r></si></sst>"#;
    let styles = format!(
        r#"<styleSheet><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf>{dxf}</dxf></dxfs></styleSheet>"#
    );
    for (path, xml) in [
        ("xl/worksheets/sheet1.xml", sheet.as_str()),
        ("xl/sharedStrings.xml", strings),
        ("xl/styles.xml", styles.as_str()),
    ] {
        match parts.iter_mut().find(|(part, _)| part == path) {
            Some(part) => part.1 = xml.as_bytes().to_vec(),
            None => parts.push((path.into(), xml.as_bytes().to_vec())),
        }
    }
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn text_command(workbook: &Workbook, wanted: &str) -> DrawCmd {
    workbook
        .display_list(&viewport(0.0))
        .unwrap()
        .commands
        .into_iter()
        .find(|command| matches!(command, DrawCmd::Text { text, .. } if &**text == wanted))
        .unwrap()
}

/// Paints [`rich_book`] under a rule whose format holds `font` and a fill,
/// asserts that the rich cell is painted as it is without the rule, on the
/// rule's fill, and returns the `(color, bold, italic)` of the plain cell.
fn plain_beside_rich(font: &str) -> (String, bool, bool) {
    let ruled = rich_book(
        &rule("A1:A2", &expression(1, "$B$1&gt;0")),
        &format!("<font>{font}</font>{}", fill(RED)),
    );
    let rich = text_command(&ruled, "Richtext");
    let painted_runs = matches!(&rich, DrawCmd::Text { runs, .. } if !runs.is_empty());
    assert!(painted_runs, "{rich:?}");
    assert_eq!(rich, text_command(&rich_book("", ""), "Richtext"));
    assert_eq!(fills(&ruled, &viewport(0.0)), red(&[0, 1]));
    match text_command(&ruled, "plain") {
        DrawCmd::Text {
            color,
            bold,
            italic,
            ..
        } => (color.to_string(), bold, italic),
        _ => unreachable!(),
    }
}

#[test]
fn a_conditional_font_color_leaves_a_rich_text_cell_as_painted_without_it() {
    let plain = plain_beside_rich(r#"<color rgb="FF9C0006"/>"#);
    assert_eq!(plain, ("#9c0006".to_owned(), false, false));
}

#[test]
fn a_conditional_bold_leaves_a_rich_text_cell_as_painted_without_it() {
    let (_, bold, italic) = plain_beside_rich("<b/>");
    assert_eq!((bold, italic), (true, false));
}

#[test]
fn a_conditional_italic_leaves_a_rich_text_cell_as_painted_without_it() {
    let (_, bold, italic) = plain_beside_rich("<i/>");
    assert_eq!((bold, italic), (false, true));
}

#[test]
fn a_rich_text_cell_left_its_own_font_is_counted() {
    for (font, kept) in [("<font><b/></font>", 1), ("", 0)] {
        let workbook = rich_book(
            &rule("A1:A2", &expression(1, "$B$1&gt;0")),
            &format!("{font}{}", fill(RED)),
        );
        assert_eq!(fills(&workbook, &viewport(0.0)), red(&[0, 1]), "{font}");
        let stats = workbook.conditional_stats();
        assert_eq!(stats.withheld_rich_text, kept, "{font}");
    }
}

/// A striped table, a rule on today's date and a rule whose fill has two colors.
fn looks() -> Vec<u8> {
    let rels = |links: &[(&str, &str)]| {
        let links: String = links
            .iter()
            .enumerate()
            .map(|(index, (kind, target))| {
                format!(
                    r#"<Relationship Id="rId{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#,
                    index + 1
                )
            })
            .collect();
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#
        )
    };
    let rule = |at: &str, dxf: u32, formula: &str| {
        format!(
            r#"<conditionalFormatting sqref="{at}"><cfRule type="expression" dxfId="{dxf}" priority="{}"><formula>{formula}</formula></cfRule></conditionalFormatting>"#,
            dxf + 1
        )
    };
    let mixed = r#"<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor rgb="FFC6EFCE"/></patternFill></fill>"#;
    let parts: Vec<(String, Vec<u8>)> = [
        (
            "xl/workbook.xml",
            r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_owned(),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels(&[("worksheet", "worksheets/sheet1.xml"), ("styles", "styles.xml")]),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet><cellXfs count="1"><xf/></cellXfs><dxfs count="2"><dxf>{}</dxf><dxf>{mixed}</dxf></dxfs></styleSheet>"#,
                fill(BLUE)
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c><c r="B1" t="inlineStr"><is><t>b</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="5"><c r="A5"><v>46000</v></c><c r="B5"><v>3</v></c></row></sheetData>{}{}<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#,
                rule("A5", 0, "A5=TODAY()"),
                rule("B5", 1, "B5=3")
            ),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels(&[("table", "../tables/table1.xml")]),
        ),
        (
            "xl/tables/table1.xml",
            r#"<table id="1" name="T" displayName="T" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>"#.to_owned(),
        ),
    ]
    .into_iter()
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
    .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// What a workbook restored from its checkpoint paints is what the open one paints.
#[test]
fn a_checkpoint_keeps_table_styles_the_clock_of_rules_and_withheld_fills() {
    let bytes = looks();
    let painted = |workbook: &Workbook| {
        serde_json::to_value(workbook.display_list(&viewport(0.0)).unwrap()).unwrap()
    };
    for edit in [false, true] {
        let mut open = Workbook::open(&bytes).unwrap();
        let options = CalculationOptions {
            now_serial: Some(46_000.25),
        };
        open.recalculate_all(options);
        if edit {
            open.edit_cell(SheetId(0), CellRef::new(7, 0), "later", options)
                .unwrap();
        }
        assert!(!open.model().tables[0].style.is_empty());
        assert_eq!(
            fills(&open, &viewport(0.0))
                .iter()
                .filter(|(_, color)| [RED, BLUE].contains(&color.as_str()))
                .collect::<Vec<_>>(),
            [&((4, 0), BLUE.to_owned())]
        );
        let shown = painted(&open);
        let checkpoint = open.recovery_checkpoint(0, None).unwrap();
        let (restored, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
        assert_eq!(restored.model().tables, open.model().tables);
        assert_eq!(painted(&restored), shown);
        let state = open.state().unwrap();
        open.edit_cell(SheetId(0), CellRef::new(8, 0), "gone", options)
            .unwrap();
        open.replace_state(&state).unwrap();
        assert_eq!(painted(&open), shown);
    }
}

#[test]
fn a_workbook_restored_from_its_checkpoint_saves_the_same_file() {
    let options = CalculationOptions {
        now_serial: Some(46_000.25),
    };
    let mut open = Workbook::open(&looks()).unwrap();
    open.recalculate_all(options);
    open.edit_cell(SheetId(0), CellRef::new(1, 1), "typed", options)
        .unwrap();
    let checkpoint = open.recovery_checkpoint(0, None).unwrap();
    let (restored, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    let parts = |book: &Workbook| ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
    assert_eq!(parts(&restored), parts(&open));
}
