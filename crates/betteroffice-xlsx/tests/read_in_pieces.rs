use betteroffice_xlsx::{
    Budget, Cell, CellRead, CellRef, CellValue, EditFailureCode, EditRequest, FindQuery, Location,
    OutlineKind, OutlineOptions, RangeAddress, RangeTarget, ReadFormat, ReadRange, ReadRequest,
    Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::{Value, json};
use xlsx_model::workbook::DefinedName;

const DATA: &str = "sheet:0";

fn put(sheet: &mut Sheet, address: &str, value: CellValue, formula: Option<&str>) {
    sheet.set_cell(
        CellRef::parse_a1(address).unwrap(),
        Cell {
            value,
            formula: formula.map(str::to_owned),
            style: None,
        },
    );
}

fn text(value: &str) -> CellValue {
    CellValue::Text {
        value: value.to_owned(),
    }
}

fn fixture() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    let mut data = Sheet::new("Data");
    put(&mut data, "A1", text("Name"), None);
    put(&mut data, "B1", text("Qty"), None);
    put(&mut data, "C1", text("Note"), None);
    for row in 2..=40_u32 {
        put(
            &mut data,
            &format!("A{row}"),
            text(&format!("Item {row}")),
            None,
        );
        put(
            &mut data,
            &format!("B{row}"),
            CellValue::Number {
                value: f64::from(row),
            },
            None,
        );
        let note = match row {
            3 => "alpha beta alpha".to_owned(),
            row if row % 7 == 0 => format!("Alpha {row}"),
            _ => String::new(),
        };
        if !note.is_empty() {
            put(&mut data, &format!("C{row}"), text(&note), None);
        }
    }
    put(&mut data, "A50", text("Total"), None);
    put(
        &mut data,
        "B50",
        CellValue::Number { value: 819.0 },
        Some("SUM(B2:B40)"),
    );
    let mut notes = Sheet::new("Notes");
    put(&mut notes, "A1", text("pipes | and\nlines"), None);
    put(&mut notes, "B2", text("alphabet"), None);
    model.sheets.extend([data, notes, Sheet::new("Empty")]);
    model.defined_names.push(DefinedName {
        name: "Local".to_owned(),
        formula: "Data!$B$2".to_owned(),
        local_sheet: Some(SheetId(0)),
        hidden: false,
    });
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
}

fn workbook() -> Workbook {
    Workbook::open(&fixture()).unwrap()
}

fn read_all(book: &Workbook, format: ReadFormat, budget: Budget) -> (String, usize) {
    let mut content = String::new();
    let mut pages = 0;
    let mut from = None;
    loop {
        let page = book
            .read(&ReadRange {
                from: from.clone(),
                to: None,
                budget,
                format,
            })
            .unwrap()
            .unwrap();
        assert!(!page.anchors.is_empty());
        assert_eq!(page.truncated, page.next.is_some());
        content.push_str(&page.content);
        pages += 1;
        match page.next {
            Some(next) => {
                assert_ne!(Some(&next), from.as_ref());
                from = Some(next);
            }
            None => return (content, pages),
        }
    }
}

fn a1(sheet: &str, a1: &str) -> RangeTarget {
    RangeTarget {
        sheet_id: sheet.to_owned(),
        range: RangeAddress::A1 { a1: a1.to_owned() },
    }
}

#[test]
fn the_outline_lists_every_worksheet_with_an_anchor_read_accepts() {
    let book = workbook();
    let outline = book.outline(&OutlineOptions::default()).unwrap().unwrap();
    assert_eq!(outline.version, book.version());
    assert_eq!(outline.summary.defined_names, 1);
    let sheets: Vec<_> = outline
        .entries
        .iter()
        .map(|entry| {
            (
                entry.kind,
                entry.text.as_str(),
                entry.detail.used_range.as_deref(),
            )
        })
        .collect();
    assert_eq!(
        sheets,
        [
            (OutlineKind::Sheet, "Data", Some("A1:C50")),
            (OutlineKind::Sheet, "Notes", Some("A1:B2")),
            (OutlineKind::Sheet, "Empty", None),
        ]
    );
    let data = &outline.entries[0].detail;
    assert_eq!(
        (
            data.formula_count,
            data.named_ranges,
            data.tables,
            data.charts
        ),
        (1, 1, 0, 0)
    );
    for entry in &outline.entries {
        let page = book
            .read(&ReadRange {
                from: Some(entry.anchor.clone()),
                budget: Budget::Chars(5),
                format: ReadFormat::Text,
                ..ReadRange::default()
            })
            .unwrap()
            .unwrap();
        if entry.detail.used_range.is_some() {
            assert_eq!(page.anchors[0].offset, 0);
            assert!(page.content.starts_with(&format!("## {} (", entry.text)));
        }
    }
    let limited = book
        .outline(&OutlineOptions {
            limit: Some(1),
            ..OutlineOptions::default()
        })
        .unwrap()
        .unwrap();
    assert_eq!(limited.entries.len(), 1);
    assert!(limited.truncated);
}

#[test]
fn following_next_reproduces_the_whole_read_without_gaps_or_repeats() {
    let book = workbook();
    for format in [
        ReadFormat::Text,
        ReadFormat::Markdown,
        ReadFormat::Structured,
    ] {
        let (whole, one) = read_all(&book, format, Budget::Chars(10_000_000));
        assert_eq!(one, 1);
        for budget in [Budget::Chars(1), Budget::Chars(200), Budget::Tokens(80)] {
            let (content, pages) = read_all(&book, format, budget);
            if format == ReadFormat::Structured {
                let rows: Vec<Vec<Value>> = serde_json::Deserializer::from_str(&content)
                    .into_iter()
                    .collect::<Result<_, _>>()
                    .unwrap();
                assert_eq!(rows.iter().map(Vec::len).sum::<usize>(), 43);
            } else {
                assert_eq!(content, whole, "{format:?} {budget:?}");
            }
            assert!(pages > 1);
        }
    }
    let (text, _) = read_all(&book, ReadFormat::Text, Budget::Chars(10_000_000));
    assert!(text.starts_with("## Data (A1:C50)\n\tA\tB\tC\n1\tName\tQty\tNote\n2\tItem 2\t2\t\n"));
    assert!(text.contains("\n40\tItem 40\t40\t\n50\tTotal\t819\t\n## Notes (A1:B2)"));
    assert!(text.contains("1\tpipes | and lines\t\n"));
    assert!(!text.contains("## Empty"));
    let (markdown, _) = read_all(&book, ReadFormat::Markdown, Budget::Chars(10_000_000));
    assert!(
        markdown
            .contains("## Data\n\n| | A | B | C |\n|---|---|---|---|\n| 1 | Name | Qty | Note |\n")
    );
    assert!(markdown.contains("| 50 | Total | 819 |  |\n\n## Notes"));
    assert!(markdown.contains("| 1 | pipes \\| and lines |  |\n"));
}

#[test]
fn structured_rows_equal_the_cells_a_range_read_returns() {
    let book = workbook();
    let page = book
        .read(&ReadRange {
            format: ReadFormat::Structured,
            budget: Budget::Chars(10_000_000),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap();
    let rows: Vec<Value> = serde_json::from_str(&page.content).unwrap();
    assert_eq!(rows.len(), page.anchors.len());
    for (row, anchor) in rows.iter().zip(&page.anchors) {
        let read = book
            .read_cells(&ReadRequest {
                ranges: vec![anchor.anchor.clone()],
            })
            .unwrap()
            .unwrap();
        let expected: Vec<CellRead> = read.ranges[0].cells[0]
            .iter()
            .filter(|cell| cell.value != CellValue::Empty)
            .cloned()
            .collect();
        assert_eq!(row["cells"], serde_json::to_value(expected).unwrap());
    }
}

#[test]
fn from_and_to_bound_a_read_by_rows() {
    let book = workbook();
    let slice = book
        .read(&ReadRange {
            from: Some(a1(DATA, "A5:C5")),
            to: Some(a1(DATA, "A8")),
            budget: Budget::Chars(10_000),
            format: ReadFormat::Text,
        })
        .unwrap()
        .unwrap();
    assert_eq!(
        slice.content,
        "5\tItem 5\t5\t\n6\tItem 6\t6\t\n7\tItem 7\t7\tAlpha 7\n"
    );
    assert!(slice.next.is_none());

    let paged = book
        .read(&ReadRange {
            from: Some(a1(DATA, "A39")),
            budget: Budget::Chars(15),
            format: ReadFormat::Text,
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap();
    assert_eq!(paged.next, Some(a1(DATA, "A40:C40")));
    let jump = book
        .read(&ReadRange {
            from: paged.next,
            budget: Budget::Chars(15),
            format: ReadFormat::Text,
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap();
    assert_eq!(jump.next, Some(a1(DATA, "A50:C50")));

    let reversed = book
        .read(&ReadRange {
            from: Some(a1(DATA, "A9")),
            to: Some(a1(DATA, "A2")),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap_err();
    assert_eq!(reversed.failure.code, EditFailureCode::InvalidStep);
    let missing = book
        .read(&ReadRange {
            from: Some(a1("sheet:9", "A1")),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap_err();
    assert_eq!(missing.failure.code, EditFailureCode::MissingTarget);
}

fn stored_text(book: &Workbook, target: &RangeTarget) -> String {
    let read = book
        .read_cells(&ReadRequest {
            ranges: vec![target.clone()],
        })
        .unwrap()
        .unwrap();
    read.ranges[0].cells[0][0].display_text.clone()
}

#[test]
fn every_match_replaces_exactly_the_matched_text() {
    let book = workbook();
    let mut query = FindQuery::<RangeTarget>::new("alpha");
    query.match_case = true;
    let found = book.find(&query).unwrap().unwrap();
    assert_eq!(found.version, book.version());
    assert_eq!(found.matches.len(), 2);
    assert!(found.matches.iter().all(|m| m.text == "alpha"));

    for found in &found.matches {
        let mut fresh = workbook();
        let before = stored_text(&fresh, &found.anchor);
        assert!(before.contains(&found.text));
        let request: EditRequest = serde_json::from_value(json!({
            "expectVersion": fresh.version(),
            "steps": [{
                "op": "replaceText",
                "target": serde_json::to_value(&found.anchor).unwrap(),
                "query": found.text,
                "replacement": "<<>>",
                "matchCase": true,
            }],
        }))
        .unwrap();
        assert!(fresh.apply_edits(&request).unwrap().unwrap().applied);
        assert_eq!(
            stored_text(&fresh, &found.anchor),
            before.replace(&found.text, "<<>>")
        );
        let untouched = fresh.find(&query).unwrap().unwrap();
        assert_eq!(untouched.matches.len(), 1);
    }

    let loose = book.find(&FindQuery::new("ALPHA")).unwrap().unwrap();
    assert_eq!(loose.matches.len(), 7);
    assert_eq!(
        loose.matches.iter().filter(|m| m.text == "Alpha").count(),
        5
    );
}

#[test]
fn find_honours_regex_whole_word_scope_and_limit() {
    let book = workbook();
    let mut query = FindQuery::<RangeTarget>::new(r"Item (\d)\b");
    query.regex = true;
    let found = book.find(&query).unwrap().unwrap();
    assert_eq!(found.matches.len(), 8);
    assert!(found.matches.iter().all(|m| m.context == m.text));

    let mut whole = FindQuery::<RangeTarget>::new("alpha");
    whole.whole_word = true;
    assert_eq!(book.find(&whole).unwrap().unwrap().matches.len(), 6);

    let mut scoped = FindQuery::<RangeTarget>::new("alpha");
    scoped.within = Some(a1("sheet:1", "A1:Z9"));
    let scoped = book.find(&scoped).unwrap().unwrap();
    assert_eq!(scoped.matches.len(), 1);
    assert_eq!(scoped.matches[0].anchor, a1("sheet:1", "B2"));

    let mut limited = FindQuery::<RangeTarget>::new("item");
    limited.limit = Some(5);
    let limited = book.find(&limited).unwrap().unwrap();
    assert_eq!(limited.matches.len(), 5);
    assert!(limited.truncated);

    let mut broken = FindQuery::<RangeTarget>::new("[");
    broken.regex = true;
    assert_eq!(
        book.find(&broken).unwrap().unwrap_err().failure.code,
        EditFailureCode::InvalidStep
    );
}

#[test]
fn a_sheet_and_cell_location_anchors_an_edit_target() {
    let mut book = workbook();
    let by_name = book
        .anchor_at(&Location::Cell {
            sheet: "notes".to_owned(),
            cell: "b2".to_owned(),
        })
        .unwrap()
        .unwrap();
    assert_eq!(by_name, a1("sheet:1", "B2"));
    let by_id = book
        .anchor_at(&Location::Cell {
            sheet: "sheet:0".to_owned(),
            cell: "$C$9".to_owned(),
        })
        .unwrap()
        .unwrap();
    assert_eq!(by_id, a1("sheet:0", "C9"));

    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": book.version(),
        "steps": [{
            "op": "setCellInputs",
            "target": serde_json::to_value(&by_id).unwrap(),
            "inputs": [["edited"]],
        }],
    }))
    .unwrap();
    assert!(book.apply_edits(&request).unwrap().unwrap().applied);
    assert_eq!(stored_text(&book, &by_id), "edited");

    for location in [
        Location::Cell {
            sheet: "Nowhere".to_owned(),
            cell: "A1".to_owned(),
        },
        Location::Cell {
            sheet: "Data".to_owned(),
            cell: "ZZZZZZ1".to_owned(),
        },
        Location::Page { page: 1, offset: 0 },
    ] {
        assert!(book.anchor_at(&location).unwrap().is_err());
    }
}

#[test]
fn a_long_sheet_is_read_from_the_middle_without_scanning_from_the_top() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Long");
    for row in 1..=100_000_u32 {
        put(
            &mut sheet,
            &format!("A{row}"),
            text(&format!("row {row}")),
            None,
        );
        put(
            &mut sheet,
            &format!("B{row}"),
            CellValue::Number {
                value: f64::from(row),
            },
            None,
        );
    }
    model.sheets.push(sheet);
    let book = Workbook::open(
        &ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap(),
    )
    .unwrap();
    let started = std::time::Instant::now();
    let page = book
        .read(&ReadRange {
            from: Some(a1("sheet:0", "A60000")),
            budget: Budget::Tokens(50),
            format: ReadFormat::Text,
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap();
    assert!(page.content.starts_with("60000\trow 60000\t60000\n"));
    assert_eq!(page.next, Some(a1("sheet:0", "A60009:B60009")));
    assert!(started.elapsed() < std::time::Duration::from_secs(2));
}

#[test]
fn following_next_scans_each_sheet_once_per_version() {
    use xlsx_model::workbook::{reset_used_range_scans, used_range_scans};
    let mut book = workbook();
    let read_from = |book: &Workbook, from: Option<RangeTarget>| {
        book.read(&ReadRange {
            from,
            budget: Budget::Chars(40),
            ..ReadRange::default()
        })
        .unwrap()
        .unwrap()
    };
    reset_used_range_scans();
    let mut page = read_from(&book, None);
    let mut pages = 1;
    while let Some(next) = page.next.clone() {
        page = read_from(&book, Some(next));
        pages += 1;
    }
    assert!(pages > 10);
    assert_eq!(used_range_scans(), 3);

    let request: EditRequest = serde_json::from_value(json!({
        "expectVersion": book.version(),
        "steps": [{
            "op": "replaceText",
            "target": a1(DATA, "A2"),
            "query": "Item",
            "replacement": "Thing",
        }],
    }))
    .unwrap();
    assert!(book.apply_edits(&request).unwrap().unwrap().applied);
    reset_used_range_scans();
    let edited = read_from(&book, Some(a1(DATA, "A2")));
    assert!(edited.content.starts_with("2\tThing 2"));
    assert_eq!(used_range_scans(), 1);
}
