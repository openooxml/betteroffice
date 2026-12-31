use xlsx_model::CellRange;
use xlsx_parse::{
    SaveEdits, parse_workbook, parse_workbook_with_package,
    serialize_workbook_with_package_and_origins_after_edits,
};

fn parts(sheet: &str) -> Vec<(String, Vec<u8>)> {
    vec![
        ("xl/workbook.xml".into(), br#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data 7" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_vec()),
        ("xl/_rels/workbook.xml.rels".into(), br#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#.to_vec()),
        ("xl/worksheets/sheet1.xml".into(), sheet.as_bytes().to_vec()),
        ("customXml/item1.xml".into(), b"<extra>keep me</extra>".to_vec()),
    ]
}

#[test]
fn only_the_ref_value_changes_with_source_attributes_children_and_prefixes() {
    for prefix in ["", "s:"] {
        let namespace = if prefix.is_empty() {
            "xmlns"
        } else {
            "xmlns:s"
        };
        let sheet = format!(
            r#"<{prefix}worksheet {namespace}="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><{prefix}sheetData/><{prefix}autoFilter custom="keep" ref = 'A3:A30'><{prefix}filterColumn colId = '0'><{prefix}filters><{prefix}filter val="x" /></{prefix}filters></{prefix}filterColumn><{prefix}extLst><extra xmlns="urn:extra"> keep </extra></{prefix}extLst></{prefix}autoFilter><{prefix}mergeCells count = '1'><{prefix}mergeCell ref = 'H1:I1' /></{prefix}mergeCells></{prefix}worksheet>"#
        );
        let source = parts(&sheet);
        let parsed = parse_workbook_with_package(&source).unwrap();
        let mut model = parsed.workbook.clone();
        model.sheets[0].auto_filter.as_mut().unwrap().range =
            CellRange::parse_a1("A3:F30").unwrap();
        let saved = serialize_workbook_with_package_and_origins_after_edits(
            &model,
            &parsed.package,
            &[Some(0)],
            &[Default::default()],
            SaveEdits {
                changed: true,
                moved_references: false,
            },
        )
        .unwrap();
        let xml = &saved
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap()
            .1;
        assert_eq!(xml.as_ref(), sheet.replace("A3:A30", "A3:F30").as_bytes());
        assert_eq!(
            saved
                .iter()
                .find(|(path, _)| path == "customXml/item1.xml")
                .unwrap()
                .1
                .as_ref(),
            b"<extra>keep me</extra>"
        );
    }
}

#[test]
fn untouched_elements_and_duplicate_filters_round_trip() {
    let sheet = r#"<worksheet><sheetData/><autoFilter ref='A3:A30'><filterColumn colId="0"/></autoFilter><autoFilter ref="B1:B5"/></worksheet>"#;
    let source = parts(sheet);
    let parsed = parse_workbook_with_package(&source).unwrap();
    assert_eq!(
        parsed.workbook.sheets[0]
            .auto_filter
            .as_ref()
            .unwrap()
            .source_count,
        2
    );
    let saved = serialize_workbook_with_package_and_origins_after_edits(
        &parsed.workbook,
        &parsed.package,
        &[Some(0)],
        &[Default::default()],
        SaveEdits {
            changed: false,
            moved_references: false,
        },
    )
    .unwrap();
    assert_eq!(
        saved
            .iter()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap()
            .1
            .as_ref(),
        sheet.as_bytes()
    );
}

#[test]
fn filters_without_a_usable_ref_open_and_round_trip() {
    for filter in [
        r#"<autoFilter/>"#,
        r#"<autoFilter><filterColumn colId="0"/></autoFilter>"#,
        r#"<autoFilter ref="not a range"/>"#,
    ] {
        let sheet = format!(r#"<worksheet><sheetData/>{filter}</worksheet>"#);
        let source = parts(&sheet);
        let parsed = parse_workbook_with_package(&source).unwrap();
        assert!(parsed.workbook.sheets[0].auto_filter.is_none());
        for changed in [false, true] {
            let saved = serialize_workbook_with_package_and_origins_after_edits(
                &parsed.workbook,
                &parsed.package,
                &[Some(0)],
                &[Default::default()],
                SaveEdits {
                    changed,
                    moved_references: false,
                },
            )
            .unwrap();
            let xml = &saved
                .iter()
                .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
                .unwrap()
                .1;
            assert!(
                String::from_utf8_lossy(xml).contains(filter),
                "{filter} lost when changed={changed}"
            );
        }
    }
}

#[test]
fn rules_and_the_filter_are_read_the_same_whatever_the_cells_hold() {
    let rule = |name: &str, at: &str| {
        format!(
            r#"<{name} sqref = '{at}'><cfRule type="expression" priority="1"><formula>A1&lt;2</formula></cfRule></{name}>"#
        )
    };
    let filter = r#"<autoFilter ref="A1:B9"><filterColumn colId="1"/></autoFilter>"#;
    let groups = rule("conditionalFormatting", "A1") + &rule("conditionalFormatting", "B2");
    let read = |start: &str, cells: &str, end: &str| {
        let sheet = format!("{start}{cells}{end}</worksheet>");
        let sheet = parse_workbook_with_package(&parts(&sheet))
            .unwrap()
            .workbook
            .sheets
            .remove(0);
        (sheet.conditional_formats, sheet.auto_filter)
    };
    let cells = [
        r#"<sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>"#.to_owned(),
        r#"<sheetData ><row r="1"/></sheetData >"#.to_owned(),
        format!("<sheetData><!-- </sheetData>{filter} --><row r=\"1\"/></sheetData>"),
        r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t><![CDATA[</sheetData><autoFilter ref="C1:C2"/>]]></t></is></c></row></sheetData>"#.to_owned(),
        format!("<sheetData>{filter}{}</sheetData>", rule("conditionalFormatting", "C3")),
        r#"<sheetData><row r="1"/></sheetData><sheetData><row r="2"/></sheetData>"#.to_owned(),
        r#"<sheetData><row r="1" xmlns:q="urn:q"/></sheetData>"#.to_owned(),
    ];
    for start in [
        "<worksheet>".to_owned(),
        "\u{feff}<worksheet>".to_owned(),
        format!("<worksheet>{}", rule("conditionalFormatting", "D4")),
    ] {
        for end in [
            String::new(),
            format!(
                "<extLst><ext>{}{filter}</ext></extLst>",
                rule("conditionalFormatting", "Z1")
            ),
            groups.clone(),
            filter.to_owned(),
            format!("{filter}{groups}"),
        ] {
            let expected = read(&start, "<sheetData/>", &end);
            let own = usize::from(start.contains("D4")) + 2 * usize::from(end.contains("B2"));
            assert_eq!(expected.0.len(), own);
            assert_eq!(expected.1.is_some(), end.starts_with(filter));
            for cells in &cells {
                assert_eq!(read(&start, cells, &end), expected, "{start}{cells}{end}");
            }
        }
    }
    let (rules, found) = read("<worksheet>", &cells[0], &format!("{filter}{groups}"));
    assert_eq!(rules[1].sqref, "B2");
    assert_eq!(rules[1].rules[0].id, "cf2");
    assert_eq!(
        rules[1].rules[0].raw_xml.as_deref(),
        Some(r#"<cfRule type="expression" priority="1"><formula>A1&lt;2</formula></cfRule>"#)
    );
    assert_eq!(found.unwrap().raw_xml.as_deref(), Some(filter));
}

#[test]
fn a_broken_sheet_that_names_a_filter_only_in_its_cells_is_refused() {
    for sheet in [
        r#"<worksheet><sheetData><row r="1" xmlns:xml="urn:wrong"/></sheetData><autoFilter ref="A1:B2"/></worksheet>"#,
        r#"<worksheet><sheetData xmlns:xml="urn:wrong"><!--autoFilter--></sheetData></worksheet>"#,
        r#"<worksheet a="1" a="2"><sheetData><!--autoFilter--></sheetData></worksheet>"#,
        r#"<worksheet a="&wrong;" xmlns="&wrong;"><sheetData><!--autoFilter--></sheetData></worksheet>"#,
        r#"<worksheet><sheetData><!--autoFilter--></sheetData>"#,
    ] {
        assert!(parse_workbook(&parts(sheet)).is_err(), "{sheet}");
    }
}
