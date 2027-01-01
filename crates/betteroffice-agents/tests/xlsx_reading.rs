use betteroffice_agents::xlsx::{
    Anchor, CellEdit, OutlineOptions, ProposeCellsRequest, ReadField, ReadFrom, ReadOptions,
};
use betteroffice_agents::{GrepOptions, XlsxAgentWorkbook, attach_xlsx, open_xlsx};
use betteroffice_xlsx::{
    Cell, CellRange, CellRef, CellValue, DefinedName, NumberFormatMutation, Op, Sheet, SheetId,
    Workbook, WorkbookModel,
};
use serde_json::json;

fn text(value: &str) -> Cell {
    Cell {
        value: CellValue::Text {
            value: value.into(),
        },
        ..Default::default()
    }
}

fn book(sheet: Sheet) -> XlsxAgentWorkbook {
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    attach_xlsx(Workbook::from_model(model).unwrap())
}

fn mixed() -> XlsxAgentWorkbook {
    let mut data = Sheet::new("Data");
    data.set_cell(CellRef::new(1, 0), text("cat cat"));
    data.set_cell(
        CellRef::new(1, 2),
        Cell {
            formula: Some("6*7".into()),
            value: CellValue::Number { value: 42.0 },
            ..Default::default()
        },
    );
    let mut hidden = Sheet::new("Hidden");
    hidden.set_cell(CellRef::new(4, 1), text("Cat"));
    let model = WorkbookModel {
        sheets: vec![data, Sheet::new("Chart"), hidden, Sheet::new("Empty")],
        defined_names: vec![DefinedName {
            name: "Total".into(),
            formula: "Data!$C$2".into(),
            local_sheet: Some(SheetId(0)),
            hidden: false,
        }],
        ..Default::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    for (path, bytes) in &mut parts {
        match path.as_str() {
            "xl/workbook.xml" => {
                *bytes = String::from_utf8_lossy(bytes)
                    .replace(r#"name="Hidden""#, r#"name="Hidden" state="veryHidden""#)
                    .into_bytes();
            }
            "xl/_rels/workbook.xml.rels" => {
                *bytes = String::from_utf8_lossy(bytes)
                    .replace(
                        r#"relationships/worksheet" Target="worksheets/sheet2.xml"#,
                        r#"relationships/chartsheet" Target="worksheets/sheet2.xml"#,
                    )
                    .into_bytes();
            }
            "xl/worksheets/sheet2.xml" => {
                *bytes = br#"<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#.to_vec();
            }
            _ => {}
        }
    }
    open_xlsx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn query(query: &str) -> GrepOptions {
    GrepOptions {
        query: query.into(),
        ..Default::default()
    }
}

#[test]
fn outline_pages_include_chart_and_empty_sheets_without_cell_anchors() {
    let book = mixed();
    let mut options = OutlineOptions {
        limit: Some(2),
        ..Default::default()
    };
    let first = book.outline(&options).unwrap();
    assert_eq!(first.total, 4);
    assert_eq!(first.defined_name_count, 1);
    assert_eq!(first.next_offset, Some(2));
    assert_eq!(
        json!(first.items[0]),
        json!({
            "sheetId": "sheet:0", "index": 0, "name": "Data", "kind": "worksheet",
            "visibility": "visible", "usedRange": "A2:C2",
            "anchor": { "sheet": "sheet:0", "range": "A2:C2" },
            "tableCount": 0, "chartCount": 0, "formulaCount": 1, "definedNameCount": 1
        })
    );
    assert_eq!(json!(first.items[1].kind), "chartsheet");
    assert!(first.items[1].anchor.is_none());
    options.offset = first.next_offset.unwrap();
    let last = book.outline(&options).unwrap();
    assert_eq!(last.next_offset, None);
    assert_eq!(json!(last.items[0].visibility), "veryHidden");
    assert!(last.items[1].used_range.is_none());
    assert!(last.items[1].anchor.is_none());
    let only = book
        .outline(&OutlineOptions {
            sheet: Some("Hidden".into()),
            ..Default::default()
        })
        .unwrap();
    assert_eq!(only.total, 1);
    assert_eq!(only.items[0], last.items[0]);
    let page = book
        .read_from(&ReadFrom {
            from: first.items[0].anchor.clone(),
            to: last.items[0].anchor.clone(),
            ..Default::default()
        })
        .unwrap();
    assert_eq!(page.text, "[Data]\nA2: cat cat\tC2: 42\n");
    assert_eq!(page.parts.len(), 1);
}

#[test]
fn a_sheet_keeps_its_id_in_the_list_when_another_goes() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("First"), Sheet::new("Second")],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    let sheets = |book: &XlsxAgentWorkbook| {
        let list = book.list(&Default::default()).unwrap();
        let sheets = list.items.into_iter().map(|one| (one.name, one.sheet_id));
        sheets.collect::<Vec<_>>()
    };
    let second = ("Second".to_owned(), "sheet:1".to_owned());
    assert_eq!(
        sheets(&book),
        [("First".to_owned(), "sheet:0".to_owned()), second.clone()]
    );
    let remove = Op::RemoveSheet { index: 0 };
    book.workbook_mut()
        .apply_ops(vec![remove], Default::default())
        .unwrap();
    assert_eq!(sheets(&book), [second]);
}

#[test]
fn chart_sheets_are_skipped_and_refused_at_both_ends() {
    let book = mixed();
    let all = book.read_from(&ReadFrom::default()).unwrap();
    assert_eq!(all.text, "[Data]\nA2: cat cat\tC2: 42\n[Hidden]\nB5: Cat\n");
    assert_eq!(
        book.anchor_at("Chart", "A1").unwrap_err().code,
        "UNSUPPORTED"
    );
    #[cfg(feature = "raster")]
    assert_eq!(
        book.hit_test("Chart", 1.0, 1.0).unwrap_err().code,
        "UNSUPPORTED"
    );
    let chart = Anchor {
        sheet: "sheet:1".into(),
        range: "A1".into(),
    };
    for (from, to) in [(Some(chart.clone()), None), (None, Some(chart))] {
        let error = book
            .read_from(&ReadFrom {
                from,
                to,
                max_chars: None,
            })
            .unwrap_err();
        assert_eq!(error.code, "UNSUPPORTED");
    }
}

#[test]
fn one_match_per_cell_even_when_the_cursor_falls_between_repeated_hits() {
    let mut book = mixed();
    let mut options = GrepOptions {
        limit: Some(1),
        ..query("cat")
    };
    let exact = book.grep(&options).unwrap();
    assert_eq!(exact.matches.len(), 1);
    assert!(exact.next_cursor.is_none());
    options.case_sensitive = Some(false);
    options.whole_word = true;
    let first = book.grep(&options).unwrap();
    assert_eq!(first.matches[0].reference, "sheet:0!A2");
    assert!(first.next_cursor.is_some());
    options.cursor = first.next_cursor;
    let last = book.grep(&options).unwrap();
    assert_eq!(last.matches[0].reference, "sheet:2!B5");
    assert!(last.next_cursor.is_none());
    options.story = Some("Hidden".into());
    assert_eq!(book.grep(&options).unwrap_err().code, "STALE_CURSOR");
    options.cursor = None;
    let mut again = book.grep(&options).unwrap();
    again.matches[0].cell.clone_from(&last.matches[0].cell);
    assert_eq!(again, last);
    let anchor = first.matches[0].anchor.clone();
    let proposal = book
        .propose_cells(ProposeCellsRequest {
            author: "Agent".into(),
            note: None,
            edits: vec![CellEdit {
                sheet: Some(anchor.sheet),
                cell: anchor.range,
                input: "dog".into(),
            }],
        })
        .unwrap();
    assert_eq!(proposal.changes[0].reference, first.matches[0].reference);
}

#[test]
fn formula_results_are_marked_and_read_separately_from_the_source() {
    let book = mixed();
    let found = book.grep(&query("42")).unwrap();
    let hit = &found.matches[0];
    assert_eq!(
        json!(hit),
        json!({
            "ref": "sheet:0!C2", "cell": hit.cell, "sheet": "sheet:0", "a1": "C2",
            "anchor": { "sheet": "sheet:0", "range": "C2" },
            "text": "42", "length": 2, "formula": true
        })
    );
    assert!(book.grep(&query("6*7")).unwrap().matches.is_empty());
    for (field, expected) in [(ReadField::Formula, "6*7"), (ReadField::Value, "42")] {
        let options = ReadOptions {
            field,
            ..Default::default()
        };
        let read = book.read(&hit.reference, &options).unwrap();
        assert_eq!(read.anchor, hit.anchor);
        assert_eq!(json!(read)["text"], expected);
        assert_eq!(read.display_text, "42");
    }
}

#[test]
fn search_and_rows_use_the_display_format_while_value_reads_the_number() {
    let mut sheet = Sheet::new("Data");
    let at = CellRef::new(0, 0);
    sheet.set_cell(
        at,
        Cell {
            value: CellValue::Number { value: 0.25 },
            ..Default::default()
        },
    );
    let mut book = book(sheet);
    book.workbook_mut()
        .set_range_number_format(
            SheetId(0),
            CellRange::new(at, at),
            NumberFormatMutation::Custom {
                pattern: "0%".into(),
            },
            Default::default(),
        )
        .unwrap();
    let found = book.grep(&query("25%")).unwrap();
    let options = ReadOptions {
        field: ReadField::Value,
        ..Default::default()
    };
    let read = book.read(&found.matches[0].reference, &options).unwrap();
    assert_eq!(read.window.text, "0.25");
    assert_eq!(read.display_text, "25%");
    assert_eq!(
        book.read_from(&ReadFrom::default()).unwrap().text,
        "[Data]\nA1: 25%\n"
    );
}

#[test]
fn long_cells_are_searched_past_the_preview_and_read_in_utf16_units() {
    let mut sheet = Sheet::new("Data");
    let prefix = "😀".repeat(4_000);
    let value = format!("{prefix}needle needle");
    for row in 0..64 {
        sheet.set_cell(CellRef::new(row, 0), text(&value));
    }
    let book = book(sheet);
    let page = book.grep(&query("needle")).unwrap();
    assert_eq!(page.matches.len(), 20);
    assert!(page.next_cursor.is_some());
    assert_eq!(page.matches[19].a1, "A20");
    let hit = &page.matches[0];
    assert_eq!(hit.text, "😀".repeat(200));
    assert!(page.matches.iter().all(|m| m.text.capacity() < value.len()));
    assert_eq!(hit.length, 8_013);
    assert!(!hit.formula);
    let options = ReadOptions {
        start: 7_998,
        length: Some(8),
        ..Default::default()
    };
    let read = book.read(&hit.reference, &options).unwrap();
    assert_eq!(read.window.text, "😀needle");
    assert_eq!(read.window.next_start, Some(8_006));
    assert_eq!(read.display_text, hit.text);
    assert!(read.truncated);
    let mut options = GrepOptions {
        limit: Some(100),
        ..query("needle")
    };
    let page = book.grep(&options).unwrap();
    let size: usize = page
        .matches
        .iter()
        .map(|hit| json!(hit).to_string().encode_utf16().count() + 100)
        .sum();
    assert!(size <= 16_000);
    assert!(page.next_cursor.is_some());
    options.cursor = page.next_cursor;
    let next = book.grep(&options).unwrap();
    assert_eq!(next.matches[0].a1, format!("A{}", page.matches.len() + 1));
}

#[test]
fn a_cursor_goes_on_in_any_row_column_and_sheet() {
    let sheets = ["One", "Two"].map(|name| {
        let mut sheet = Sheet::new(name);
        for (row, col) in [
            (0, 0),
            (0, 16_383),
            (1, 5),
            (1_048_575, 0),
            (1_048_575, 16_383),
        ] {
            sheet.set_cell(CellRef::new(row, col), text("cat"));
        }
        sheet
    });
    let model = WorkbookModel {
        sheets: sheets.into(),
        ..Default::default()
    };
    let book = attach_xlsx(Workbook::from_model(model).unwrap());
    let mut options = GrepOptions {
        limit: Some(1),
        ..query("cat")
    };
    let mut found = Vec::new();
    loop {
        let page = book.grep(&options).unwrap();
        found.extend(page.matches.into_iter().map(|m| m.reference));
        options.cursor = page.next_cursor;
        if options.cursor.is_none() {
            break;
        }
    }
    let cells = ["A1", "XFD1", "F2", "A1048576", "XFD1048576"];
    let all = [0, 1].map(|i| cells.map(|cell| format!("sheet:{i}!{cell}")));
    assert_eq!(found, all.concat());
}

#[test]
fn tiny_pages_split_a_wide_row_and_seek_past_empty_columns() {
    let mut sheet = Sheet::new("Data");
    let long = "x".repeat(2_000);
    for col in 0..32 {
        sheet.set_cell(CellRef::new(0, col), text(&long));
    }
    sheet.set_cell(CellRef::new(0, 16_383), text("end"));
    sheet.set_cell(CellRef::new(99_999, 0), text("a\tb\nc\rd"));
    sheet.set_cell(CellRef::new(99_999, 16_383), text("😀"));
    sheet.set_cell(CellRef::new(100_000, 0), text("last"));
    let book = book(sheet);
    let mut request = ReadFrom {
        max_chars: Some(1),
        ..Default::default()
    };
    let first = book.read_from(&request).unwrap();
    assert_eq!(first.text, format!("[Data]\nA1: {long}\t"));
    assert_eq!(first.parts[0].anchor.range, "A1");
    assert_eq!(first.next.as_ref().unwrap().range, "B1:XFD1");
    request.from = first.next;
    let second = book.read_from(&request).unwrap();
    assert_eq!(second.text, format!("B1: {long}\t"));
    assert_eq!(second.next.unwrap().range, "C1:XFD1");
    request.from = Some(book.anchor_at("Data", "$a$100000").unwrap());
    let sparse = book.read_from(&request).unwrap();
    assert_eq!(sparse.text, "A100000: a b c d\t");
    assert_eq!(sparse.next.as_ref().unwrap().range, "XFD100000");
    request.from = sparse.next;
    request.max_chars = None;
    let last = book.read_from(&request).unwrap();
    assert_eq!(last.text, "XFD100000: 😀\nA100001: last\n");
    assert_eq!(
        last.parts[1].start,
        "XFD100000: 😀\n".encode_utf16().count()
    );
    assert!(last.next.is_none());
}

#[test]
fn a_row_is_one_part_however_many_cells_it_has() {
    let mut sheet = Sheet::new("Data");
    for col in 0..1_500 {
        sheet.set_cell(CellRef::new(0, col), text("x"));
    }
    let request = ReadFrom {
        max_chars: Some(20_000),
        ..Default::default()
    };
    let page = book(sheet).read_from(&request).unwrap();
    assert_eq!((page.parts.len(), page.next), (1, None));
}

#[test]
fn ranges_are_half_open_and_resume_at_the_first_cell_of_an_anchor() {
    let book = mixed();
    let hit = book.grep(&query("42")).unwrap().matches.remove(0);
    let mut request = ReadFrom {
        from: Some(book.anchor_at("sheet:0", "A2").unwrap()),
        to: Some(hit.anchor.clone()),
        max_chars: None,
    };
    let part = book.read_from(&request).unwrap();
    assert_eq!(part.text, "[Data]\nA2: cat cat\n");
    assert!(part.next.is_none());
    request.from = request.to.take();
    assert_eq!(
        book.read_from(&request).unwrap().text,
        "C2: 42\n[Hidden]\nB5: Cat\n"
    );
    request.to = Some(part.parts[0].anchor.clone());
    assert_eq!(
        book.read_from(&request).unwrap_err().code,
        "INVALID_ARGUMENT"
    );
}

#[test]
fn malformed_refs_ranges_stories_and_limits_have_distinct_errors() {
    let book = mixed();
    for reference in ["Data!A2", "sheet:9!A1", "sheet:0!A1:B2", "sheet:0!A0", "A2"] {
        let error = book.read(reference, &ReadOptions::default()).unwrap_err();
        assert_eq!(error.code, "UNKNOWN_REF");
    }
    assert_eq!(
        book.anchor_at("data", "A1").unwrap_err().code,
        "UNKNOWN_SHEET"
    );
    assert_eq!(
        book.anchor_at("Data", "A1:A1").unwrap_err().code,
        "INVALID_RANGE"
    );
    let grep = GrepOptions {
        story: Some("data".into()),
        ..query("cat")
    };
    assert_eq!(book.grep(&grep).unwrap_err().code, "UNKNOWN_SHEET");
    let outline = OutlineOptions {
        limit: Some(101),
        ..Default::default()
    };
    assert_eq!(book.outline(&outline).unwrap_err().code, "INVALID_ARGUMENT");
    let read = ReadFrom {
        max_chars: Some(0),
        ..Default::default()
    };
    assert_eq!(book.read_from(&read).unwrap_err().code, "INVALID_ARGUMENT");
    assert!(serde_json::from_value::<ReadFrom>(json!({ "format": "markdown" })).is_err());
    assert!(serde_json::from_value::<OutlineOptions>(json!({ "story": "Data" })).is_err());
}
