use betteroffice_agents::xlsx::{CellEdit, Proposal, ProposalStatus, ProposeCellsRequest};
use betteroffice_agents::{XlsxAgentWorkbook, attach_xlsx, open_xlsx};
use betteroffice_xlsx::{
    Cell, CellRange, CellRef, CellValue, DefinedName, Op, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::json;
use xlsx_model::Table;

fn book() -> XlsxAgentWorkbook {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    };
    attach_xlsx(Workbook::from_model(model).unwrap())
}

fn put(book: &mut XlsxAgentWorkbook, at: &str, input: &str) {
    let cell = CellRef::parse_a1(at).unwrap();
    book.workbook_mut()
        .edit_cell(SheetId(0), cell, input, Default::default())
        .unwrap();
}

fn request(cell: &str, input: &str) -> ProposeCellsRequest {
    ProposeCellsRequest {
        author: "Agent".into(),
        note: Some("Budget".into()),
        edits: vec![CellEdit {
            sheet: "Data".into(),
            cell: cell.into(),
            input: input.into(),
        }],
    }
}

#[test]
fn export_preserves_history_and_proposals_and_matches_accept_with_recalculation() {
    let mut book = book();
    put(&mut book, "A1", "3");
    put(&mut book, "B1", "=A1*2");
    let before = book.export(None).unwrap();
    let version = book.workbook().version().to_string();
    let wire = json!({
        "author": "Agent", "note": "Budget",
        "edits": [{ "sheet": "Data", "cell": "$a$1", "input": "5" }]
    });
    let edit = request("$a$1", "5");
    assert_eq!(serde_json::to_value(&edit).unwrap(), wire);
    let p = book
        .propose_cells(serde_json::from_value(wire).unwrap())
        .unwrap();
    assert_eq!(book.export(None).unwrap(), before);
    let wire = json!({
        "id": "proposal1", "author": "Agent", "note": "Budget", "status": "pending",
        "version": version, "stale": false, "staleRefs": [], "changes": [{
            "ref": "sheet:0!A1", "sheet": "sheet:0", "a1": "A1",
            "before": {
                "a1": "A1", "value": { "kind": "number", "value": 3.0 },
                "formula": null, "displayText": "3"
            },
            "input": "5",
            "valueAfter": { "kind": "number", "value": 5.0 }
        }]
    });
    assert_eq!(serde_json::to_value(&p).unwrap(), wire);
    assert_eq!(serde_json::from_value::<Proposal>(wire).unwrap(), p);
    let other = book.propose_cells(request("C1", "10")).unwrap();
    let history = book.workbook().history_state();
    let pending = book.workbook().proposals().to_vec();
    let bytes = book.export(Some(&p.id)).unwrap();
    assert_eq!(book.export(None).unwrap(), before);
    assert_eq!(book.workbook().history_state(), history);
    assert_eq!(book.workbook().proposals(), pending.as_slice());
    assert_eq!(book.accept(&p.id).unwrap().changes, 1);
    assert_eq!(book.export(None).unwrap(), bytes);
    let sheet = book.workbook().sheet(SheetId(0)).unwrap();
    let value = &sheet.cell(CellRef::new(0, 1)).unwrap().value;
    assert_eq!(*value, CellValue::Number { value: 10.0 });
    assert_eq!(book.review(&other.id).unwrap(), other);
    assert_eq!(book.review(&p.id).unwrap().status, ProposalStatus::Accepted);
    assert_eq!(book.reject(&p.id).unwrap_err().code, "PROPOSAL_CLOSED");
}

#[test]
fn the_receipt_counts_the_sheets_and_cells_that_changed() {
    let sheets = ["Data", "Sums", "Notes"].map(Sheet::new).to_vec();
    let model = WorkbookModel {
        sheets,
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    let inputs = [(0, "B1", "=A1*2"), (1, "A1", "=Data!A1+1"), (2, "A1", "7")];
    for (sheet, at, input) in inputs {
        let at = CellRef::parse_a1(at).unwrap();
        book.workbook_mut()
            .edit_cell(SheetId(sheet), at, input, Default::default())
            .unwrap();
    }
    let mut edit = request("A1", "5");
    edit.edits.extend(request("A1", "7").edits);
    edit.edits[1].sheet = "Notes".into();
    let id = book.propose_cells(edit.clone()).unwrap().id;
    let accepted = book.accept(&id).unwrap();
    let version = book.workbook().version().to_string();
    assert_ne!(version, book.review(&id).unwrap().version);
    assert_eq!(
        serde_json::to_value(&accepted).unwrap(),
        json!({
            "id": id, "status": "accepted", "changes": 2, "receipt": {
                "applied": true, "version": version, "changedSheets": 2,
                "calculation": {
                    "changedCells": 2, "cycleCells": 0, "limitedCells": 0, "truncated": false
                }
            }
        })
    );
    let id = book.propose_cells(edit).unwrap().id;
    let receipt = book.accept(&id).unwrap().receipt;
    assert_eq!((receipt.applied, receipt.changed_sheets), (false, 0));
    assert_eq!(receipt.version, version);
}

#[test]
fn listing_follows_the_sheets_through_their_names() {
    let sheets = ["Data", "Other"].map(Sheet::new).to_vec();
    let model = WorkbookModel {
        sheets,
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    let rename = |book: &mut XlsxAgentWorkbook, sheet, name: &str| {
        let op = Op::RenameSheet {
            sheet: SheetId(sheet),
            name: name.into(),
        };
        book.workbook_mut()
            .apply_ops(vec![op], Default::default())
            .unwrap();
    };
    rename(&mut book, 0, "Archive");
    assert!(book.list_proposals().unwrap().is_empty());
    rename(&mut book, 1, "Data");
    let mut edit = request("A1", "1");
    edit.edits[0].sheet = "sheet:0".into();
    assert_eq!(book.propose_cells(edit).unwrap_err().code, "UNKNOWN_SHEET");
}

#[test]
fn the_list_finds_what_the_review_finds() {
    let mut book = book();
    put(&mut book, "A1", "1");
    let moved = book.propose_cells(request("C1", "=A1*2")).unwrap().id;
    let other = book.propose_cells(request("D1", "7")).unwrap().id;
    let stale = |book: &XlsxAgentWorkbook| {
        let listed = book.list_proposals().unwrap();
        for one in &listed {
            let review = book.review(&one.id).unwrap();
            assert_eq!(
                (one.stale, &one.stale_refs),
                (review.stale, &review.stale_refs)
            );
        }
        listed.iter().map(|one| one.stale).collect::<Vec<_>>()
    };
    assert_eq!(stale(&book), [false, false]);
    put(&mut book, "A1", "3");
    assert_eq!(stale(&book), [true, false]);
    assert_eq!(book.accept(&moved).unwrap_err().code, "STALE_TARGET");
    book.accept(&other).unwrap();
    assert_eq!(stale(&book), [true, false]);
}

#[test]
fn a_new_name_of_a_column_changes_the_sheets_whose_formulas_name_it() {
    let sheets = ["Data", "Sums", "Notes"].map(Sheet::new).to_vec();
    let table = Table {
        name: "Table1".into(),
        sheet: SheetId(0),
        range: CellRange::new(CellRef::new(0, 0), CellRef::new(2, 0)),
        header_rows: 1,
        totals_rows: 0,
        columns: vec!["Status".into()],
        style: Vec::new(),
        created: Some(Default::default()),
    };
    let model = WorkbookModel {
        sheets,
        tables: vec![table],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    let inputs = [
        (0, "A1", "Status"),
        (0, "A2", "open"),
        (1, "A1", "=COUNTA(Table1[Status])"),
        (2, "A1", "=LEN(\"[Status]\")"),
    ];
    for (sheet, at, input) in inputs {
        let at = CellRef::parse_a1(at).unwrap();
        book.workbook_mut()
            .edit_cell(SheetId(sheet), at, input, Default::default())
            .unwrap();
    }
    let id = book.propose_cells(request("A1", "State")).unwrap().id;
    let receipt = book.accept(&id).unwrap().receipt;
    let formula = book.workbook().sheet(SheetId(1)).unwrap();
    let formula = formula.cell(CellRef::new(0, 0)).unwrap().formula.clone();
    assert_eq!(formula.as_deref(), Some("COUNTA(Table1[State])"));
    assert_eq!(
        (receipt.changed_sheets, receipt.calculation.changed_cells),
        (2, 0)
    );
}

#[test]
fn the_receipt_stops_counting_cells_where_the_npm_package_does() {
    for (rows, counted, truncated) in [(10_000, 10_000, false), (10_001, 10_000, true)] {
        let mut sheet = Sheet::new("Data");
        for row in 0..rows {
            let cell = Cell {
                formula: Some("$A$1".into()),
                ..Default::default()
            };
            sheet.set_cell(CellRef::new(row, 1), cell);
        }
        let model = WorkbookModel {
            sheets: vec![sheet],
            ..Default::default()
        };
        let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
        put(&mut book, "A1", "1");
        let id = book.propose_cells(request("A1", "2")).unwrap().id;
        let calculation = book.accept(&id).unwrap().receipt.calculation;
        assert_eq!(
            (calculation.changed_cells, calculation.truncated),
            (counted, truncated)
        );
    }
}

#[test]
fn renamed_sheets_use_the_current_catalog_and_stale_cells_keep_their_refs() {
    let mut book = book();
    let id = book.propose_cells(request("A1", "1")).unwrap().id;
    let rename = Op::RenameSheet {
        sheet: SheetId(0),
        name: "Sales".into(),
    };
    book.workbook_mut()
        .apply_ops(vec![rename], Default::default())
        .unwrap();
    put(&mut book, "C2", "2");
    assert!(book.list_proposals().unwrap()[0].stale_refs.is_empty());
    assert_eq!(book.review(&id).unwrap().changes[0].sheet, "sheet:1");
    let mut edit = request("B1", "9");
    edit.edits[0].sheet = "sheet:0".into();
    let error = book.propose_cells(edit.clone()).unwrap_err();
    assert_eq!(error.code, "UNKNOWN_SHEET");
    edit.edits[0].sheet = "sheet:1".into();
    book.propose_cells(edit).unwrap();
    put(&mut book, "A1", "3");
    let refs = ["sheet:1!A1"];
    assert_eq!(book.review(&id).unwrap().stale_refs, refs);
    assert_eq!(book.list_proposals().unwrap()[0].stale_refs, refs);
    assert!(book.review(&id).unwrap().stale);
    assert!(book.list_proposals().unwrap()[0].stale);
    for failure in [
        book.export(Some(&id)).unwrap_err(),
        book.accept(&id).unwrap_err(),
    ] {
        assert_eq!(failure.code, "STALE_TARGET");
        assert_eq!(failure.details, Some(json!({ "refs": refs })));
    }
}

#[test]
fn dependency_drift_and_deleted_targets_are_stale() {
    let mut book = book();
    put(&mut book, "A1", "1");
    let id = book.propose_cells(request("C1", "=A1*2")).unwrap().id;
    put(&mut book, "A1", "3");
    assert_eq!(book.review(&id).unwrap().stale_refs, ["sheet:0!C1"]);
    assert_eq!(book.accept(&id).unwrap_err().code, "STALE_TARGET");
    book.workbook_mut().undo(Default::default()).unwrap();
    assert!(book.review(&id).unwrap().stale_refs.is_empty());
    let delete = Op::DeleteRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    book.workbook_mut()
        .apply_ops(vec![delete], Default::default())
        .unwrap();
    assert_eq!(book.review(&id).unwrap().stale_refs, ["sheet:0!C1"]);
    assert_eq!(book.accept(&id).unwrap_err().code, "STALE_TARGET");
}

#[test]
fn clocks_and_random_numbers_do_not_make_a_proposal_stale() {
    let mut book = book();
    put(&mut book, "A1", "=RAND()");
    put(&mut book, "A2", "=TODAY()");
    put(&mut book, "A3", "=NOW()");
    let id = book.propose_cells(request("B1", "5")).unwrap().id;
    assert!(book.review(&id).unwrap().stale_refs.is_empty());
    let bytes = book.export(Some(&id)).unwrap();
    book.accept(&id).unwrap();
    assert_eq!(book.export(None).unwrap(), bytes);
    let sheet = book.workbook().sheet(SheetId(0)).unwrap();
    let today = &sheet.cell(CellRef::new(1, 0)).unwrap().value;
    assert!(matches!(today, CellValue::Number { value } if *value > 46_000.0));
}

#[test]
fn a_formula_that_lost_its_input_is_refused_once() {
    let mut book = book();
    put(&mut book, "A2", "0");
    let edit = request("C1", "=IFERROR(A2,0)");
    let id = book.propose_cells(edit).unwrap().id;
    let delete = Op::DeleteRows {
        sheet: SheetId(0),
        at: 1,
        count: 1,
    };
    book.workbook_mut()
        .apply_ops(vec![delete], Default::default())
        .unwrap();
    assert_eq!(book.accept(&id).unwrap_err().code, "STALE_TARGET");
    let input = &book.review(&id).unwrap().changes[0].input;
    assert!(input.contains("#REF!"));
    book.accept(&id).unwrap();
}

#[test]
fn a_removed_sheet_leaves_the_cells_of_the_next_one_alone() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data"), Sheet::new("Other")],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    let mut edit = request("A1", "1");
    edit.edits.extend(request("A1", "2").edits);
    edit.edits[1].sheet = "Other".into();
    let id = book.propose_cells(edit).unwrap().id;
    book.workbook_mut()
        .apply_ops(vec![Op::RemoveSheet { index: 0 }], Default::default())
        .unwrap();
    let refs = ["sheet:0!A1"];
    assert_eq!(book.review(&id).unwrap().stale_refs, refs);
    assert_eq!(book.list_proposals().unwrap()[0].stale_refs, refs);
}

#[test]
fn a_stale_cell_is_named_once_when_another_moves_onto_its_address() {
    let mut book = book();
    let mut edit = request("A1", "1");
    edit.edits.extend(request("A2", "2").edits);
    let id = book.propose_cells(edit).unwrap().id;
    let delete = Op::DeleteRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    book.workbook_mut()
        .apply_ops(vec![delete], Default::default())
        .unwrap();
    assert_eq!(book.review(&id).unwrap().stale_refs, ["sheet:0!A1"]);
    assert_eq!(book.list_proposals().unwrap()[0].stale_refs, ["sheet:0!A1"]);
}

#[test]
fn a_stale_cell_that_moved_is_named_at_its_new_place() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        defined_names: vec![DefinedName {
            name: "Start_1".into(),
            formula: "Data!$A$1".into(),
            local_sheet: None,
            hidden: false,
        }],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    let edit = request("C1", "=SUM(Start_1:Data!B2)");
    let id = book.propose_cells(edit).unwrap().id;
    let insert = Op::InsertRows {
        sheet: SheetId(0),
        at: 0,
        count: 1,
    };
    book.workbook_mut()
        .apply_ops(vec![insert], Default::default())
        .unwrap();
    assert_eq!(book.review(&id).unwrap().stale_refs, ["sheet:0!C2"]);
    assert_eq!(book.list_proposals().unwrap()[0].stale_refs, ["sheet:0!C2"]);
}

#[test]
fn export_keeps_the_charts_of_an_opened_file() {
    let source = include_bytes!("../../../packages/xlsx/test-fixtures/charts.xlsx");
    let mut book = open_xlsx(source).unwrap();
    let mut edit = request("B2", "42");
    edit.edits[0].sheet = "sheet:0".into();
    let id = book.propose_cells(edit).unwrap().id;
    let bytes = book.export(Some(&id)).unwrap();
    let paths = |bytes: &[u8]| {
        let parts = ooxml_opc::unzip_parts(bytes).unwrap();
        parts.into_iter().map(|(path, _)| path).collect::<Vec<_>>()
    };
    assert_eq!(paths(&bytes), paths(&book.export(None).unwrap()));
    let saved = ooxml_opc::unzip_parts(&bytes).unwrap();
    let mut charts = saved
        .iter()
        .filter(|(path, _)| path.starts_with("xl/charts/chart"));
    assert_eq!(charts.clone().count(), 4);
    assert!(charts.all(|(_, xml)| String::from_utf8_lossy(xml).contains("plotArea")));
    book.accept(&id).unwrap();
    assert_eq!(book.export(None).unwrap(), bytes);
}

#[test]
fn a_replaced_workbook_does_not_hand_its_proposals_to_older_ids() {
    let mut book = book();
    let old = book.propose_cells(request("A1", "1")).unwrap().id;
    let bytes = book.export(None).unwrap();
    *book.workbook_mut() = Workbook::open(&bytes).unwrap();
    let new = book.propose_cells(request("A2", "2")).unwrap();
    assert_eq!(book.workbook().proposals().len(), 1);
    assert_eq!(book.review(&old).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(book.accept(&old).unwrap_err().code, "PROPOSAL_CLOSED");
    book.discard(&old).unwrap();
    assert_eq!(book.review(&new.id).unwrap(), new);
    book.accept(&new.id).unwrap();
}

#[test]
fn refused_edits_never_reach_the_pending_list() {
    let mut book = book();
    for at in ["A1:A1", "XFE1", "A0", "Data!A1"] {
        let error = book.propose_cells(request(at, "1")).unwrap_err();
        assert_eq!(error.code, "INVALID_RANGE");
    }
    let mut repeated = request("$a1", "1");
    repeated.edits.push(CellEdit {
        sheet: "sheet:0".into(),
        cell: "A$1".into(),
        input: "2".into(),
    });
    let error = book.propose_cells(repeated).unwrap_err();
    assert_eq!(error.code, "overlapping-steps");
    assert!(book.workbook().proposals().is_empty());
    assert!(book.list_proposals().unwrap().is_empty());
    let first = book.propose_cells(request("A1", "1")).unwrap();
    assert_eq!(first.id, "proposal1");
}

#[test]
fn covered_cells_of_a_merged_range_refuse_proposals() {
    let mut book = book();
    let merge = Op::MergeCells {
        sheet: SheetId(0),
        range: CellRange::parse_a1("A1:B1").unwrap(),
    };
    book.workbook_mut()
        .apply_ops(vec![merge], Default::default())
        .unwrap();
    let error = book.propose_cells(request("B1", "hidden")).unwrap_err();
    assert_eq!(error.code, "locked-target");
    assert!(error.details.unwrap().get("target").is_none());
    assert!(book.workbook().proposals().is_empty());
    book.propose_cells(request("A1", "shown")).unwrap();
}

#[test]
fn protected_sheets_refuse_proposals() {
    let mut book = book();
    put(&mut book, "A1", "3");
    let mut parts = ooxml_opc::unzip_parts(&book.export(None).unwrap()).unwrap();
    let (_, sheet) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap();
    *sheet = std::str::from_utf8(sheet)
        .unwrap()
        .replace(
            "</sheetData>",
            r#"</sheetData><sheetProtection sheet="1"/>"#,
        )
        .into_bytes();
    let mut locked = open_xlsx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let error = locked.propose_cells(request("A1", "42")).unwrap_err();
    assert_eq!(error.code, "locked-target");
    assert!(locked.workbook().proposals().is_empty());
    assert!(locked.list_proposals().unwrap().is_empty());
}

#[test]
fn externally_removed_proposals_are_closed() {
    let mut book = book();
    let id = book.propose_cells(request("A1", "1")).unwrap().id;
    let engine = book.workbook().proposals()[0].id.clone();
    assert!(book.workbook_mut().reject_proposal(&engine));
    assert_eq!(book.review(&id).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(book.export(Some(&id)).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(book.accept(&id).unwrap_err().code, "PROPOSAL_CLOSED");
    assert_eq!(book.reject(&id).unwrap_err().code, "PROPOSAL_CLOSED");
    book.discard(&id).unwrap();
}

#[test]
fn only_closed_proposals_make_room() {
    let mut book = book();
    for _ in 0..64 {
        book.propose_cells(request("A1", "1")).unwrap();
    }
    let error = book.propose_cells(request("A1", "1")).unwrap_err();
    assert_eq!(error.code, "PROPOSAL_LIMIT");
    for id in ["proposal3", "proposal2"] {
        assert_eq!(book.reject(id).unwrap().status, ProposalStatus::Rejected);
        assert_eq!(book.accept(id).unwrap_err().code, "PROPOSAL_CLOSED");
        assert_eq!(book.export(Some(id)).unwrap_err().code, "PROPOSAL_CLOSED");
    }
    let next = book.propose_cells(request("A1", "1")).unwrap();
    assert_eq!(next.id, "proposal65");
    let evicted = book.review("proposal2").unwrap_err();
    assert_eq!(evicted.code, "UNKNOWN_PROPOSAL");
    let closed = book.review("proposal3").unwrap();
    assert_eq!(closed.status, ProposalStatus::Rejected);
    book.discard(&closed.id).unwrap();
    book.discard("proposal1").unwrap();
    assert_eq!(book.workbook().proposals().len(), 62);
}
