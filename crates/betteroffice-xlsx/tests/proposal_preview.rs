use std::sync::Arc;
use std::sync::atomic::{AtomicUsize, Ordering};

use betteroffice_xlsx::{
    CalculationOptions, CellAddress, CellRef, CellValue, Error, ProposalEditInput, ProposalRequest,
    Sheet, SheetId, Workbook, WorkbookModel,
};

fn cell(value: &str) -> CellRef {
    CellRef::parse_a1(value).unwrap()
}

fn number(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn workbook(collaborative: bool) -> Workbook {
    let mut model = WorkbookModel::default();
    model.sheets.push(Sheet::new("Data"));
    let mut workbook = if collaborative {
        Workbook::from_model_collaborative(model, 7).unwrap()
    } else {
        Workbook::from_model(model).unwrap()
    };
    for (at, input) in [("A1", "10"), ("B1", "=A1*2"), ("D1", "=B1+C1")] {
        workbook
            .edit_cell(SheetId(0), cell(at), input, CalculationOptions::default())
            .unwrap();
    }
    workbook
}

fn propose(workbook: &mut Workbook) -> String {
    let edit = |at: &str, input: &str| ProposalEditInput {
        sheet: SheetId(0),
        cell: cell(at),
        input: input.into(),
        number_format: None,
    };
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![edit("A1", "5"), edit("C1", "=A1+1")],
            },
            CalculationOptions::default(),
        )
        .unwrap()
        .id
}

#[test]
fn preview_keeps_the_address_as_it_was_proposed() {
    let mut workbook = workbook(false);
    let request = ProposalRequest {
        agent_id: "agent".into(),
        note: None,
        edits: vec![ProposalEditInput {
            sheet: SheetId(0),
            cell: cell("$A$1"),
            input: "5".into(),
            number_format: None,
        }],
    };
    let id = workbook.propose(request, Default::default()).unwrap().id;
    let preview = workbook.preview_proposal(&id, Default::default()).unwrap();
    assert_eq!(preview.cells[0].a1, "$A$1");
    assert_eq!(preview.cells[0].a1, preview.proposal.edits[0].a1);
}

fn value(workbook: &Workbook, at: &str) -> CellValue {
    workbook
        .sheet(SheetId(0))
        .unwrap()
        .cell(cell(at))
        .map(|cell| cell.value.clone())
        .unwrap_or_default()
}

#[test]
fn preview_reports_edited_and_recalculated_cells() {
    let mut workbook = workbook(false);
    let id = propose(&mut workbook);
    let preview = workbook
        .preview_proposal(&id, CalculationOptions::default())
        .unwrap();

    assert_eq!(preview.proposal.id, id);
    let edited: Vec<_> = preview
        .cells
        .iter()
        .map(|change| {
            (
                change.a1.as_str(),
                change.input_before.as_str(),
                change.input_after.as_str(),
                change.value_before.clone(),
                change.value_after.clone(),
            )
        })
        .collect();
    assert_eq!(
        edited,
        [
            ("A1", "10", "5", number(10.0), number(5.0)),
            ("C1", "", "=A1+1", CellValue::Empty, number(6.0)),
        ]
    );
    let recalculated: Vec<_> = preview
        .recalculated
        .iter()
        .map(|change| {
            (
                change.address,
                change.value_before.clone(),
                change.value_after.clone(),
            )
        })
        .collect();
    let at = |a1| CellAddress {
        sheet: SheetId(0),
        cell: cell(a1),
    };
    assert_eq!(
        recalculated,
        [
            (at("B1"), number(20.0), number(10.0)),
            (at("D1"), number(20.0), number(16.0)),
        ]
    );
    let json = serde_json::to_value(&preview).unwrap();
    assert_eq!(json["cells"][0]["inputAfter"], "5");
    assert_eq!(json["recalculated"][0]["a1"], "B1");
}

#[test]
fn preview_leaves_the_workbook_and_proposal_unchanged() {
    let mut workbook = workbook(true);
    let id = propose(&mut workbook);
    let updates = Arc::new(AtomicUsize::new(0));
    let counter = Arc::clone(&updates);
    let _subscription = workbook
        .observe_update_v1(move |_| {
            counter.fetch_add(1, Ordering::Relaxed);
        })
        .unwrap();
    let version = workbook.version();
    let history = workbook.history_state();
    let model = workbook.model().clone();
    let proposals = workbook.proposals().to_vec();

    workbook
        .preview_proposal(&id, CalculationOptions::default())
        .unwrap();
    #[cfg(feature = "raster")]
    workbook
        .render_proposal(
            &id,
            SheetId(0),
            &Default::default(),
            CalculationOptions::default(),
        )
        .unwrap();

    assert_eq!(workbook.version(), version);
    assert_eq!(workbook.history_state(), history);
    assert_eq!(workbook.model(), &model);
    assert_eq!(workbook.proposals(), proposals);
    assert_eq!(updates.load(Ordering::Relaxed), 0);
}

#[test]
fn accepting_gives_the_previewed_values() {
    let mut workbook = workbook(false);
    let id = propose(&mut workbook);
    let preview = workbook
        .preview_proposal(&id, CalculationOptions::default())
        .unwrap();
    workbook
        .accept_proposal(&id, false, CalculationOptions::default())
        .unwrap();

    for change in &preview.cells {
        assert_eq!(value(&workbook, &change.a1), change.value_after);
        assert_eq!(
            workbook
                .cell(SheetId(0), change.address.cell)
                .unwrap()
                .input,
            change.input_after
        );
    }
    for change in &preview.recalculated {
        assert_eq!(value(&workbook, &change.a1), change.value_after);
    }
}

#[test]
fn a_stale_proposal_is_refused() {
    let mut workbook = workbook(false);
    let id = propose(&mut workbook);
    workbook
        .edit_cell(SheetId(0), cell("A1"), "11", CalculationOptions::default())
        .unwrap();

    let stale = [CellAddress {
        sheet: SheetId(0),
        cell: cell("A1"),
    }];
    assert!(matches!(
        workbook.preview_proposal(&id, CalculationOptions::default()),
        Err(Error::StaleProposal(cells)) if cells == stale
    ));
    #[cfg(feature = "raster")]
    assert!(matches!(
        workbook.render_proposal(&id, SheetId(0), &Default::default(), CalculationOptions::default()),
        Err(Error::StaleProposal(cells)) if cells == stale
    ));
    assert!(matches!(
        workbook.preview_proposal("p99", CalculationOptions::default()),
        Err(Error::ProposalNotFound(_))
    ));
}

#[cfg(feature = "raster")]
#[test]
fn render_proposal_matches_the_accepted_sheet() {
    let mut workbook = workbook(false);
    let id = propose(&mut workbook);
    let options = betteroffice_xlsx::RenderOptions::default();
    let pending = workbook.render_sheet(SheetId(0), &options).unwrap();
    let proposed = workbook
        .render_proposal(&id, SheetId(0), &options, CalculationOptions::default())
        .unwrap();
    assert_ne!(proposed, pending);

    workbook
        .accept_proposal(&id, false, CalculationOptions::default())
        .unwrap();
    assert_eq!(
        workbook.render_sheet(SheetId(0), &options).unwrap(),
        proposed
    );
}

fn propose_at(workbook: &mut Workbook, at: &str, input: &str) -> String {
    workbook
        .propose(
            ProposalRequest {
                agent_id: "agent".into(),
                note: None,
                edits: vec![ProposalEditInput {
                    sheet: SheetId(0),
                    cell: cell(at),
                    input: input.into(),
                    number_format: None,
                }],
            },
            CalculationOptions::default(),
        )
        .unwrap()
        .id
}

#[test]
fn preview_recalculates_only_what_accepting_does() {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("B1"),
        betteroffice_xlsx::Cell {
            formula: Some("1+1".into()),
            value: number(999.0),
            ..Default::default()
        },
    );
    model.sheets.push(sheet);
    let mut workbook = Workbook::from_model(model).unwrap();
    assert_eq!(value(&workbook, "B1"), number(999.0));
    for input in ["5", ""] {
        let id = propose_at(&mut workbook, "A1", input);
        let preview = workbook
            .preview_proposal(&id, CalculationOptions::default())
            .unwrap();
        assert_eq!(preview.recalculated, []);
        workbook
            .accept_proposal(&id, false, CalculationOptions::default())
            .unwrap();
        assert_eq!(value(&workbook, "B1"), number(999.0));
    }
}

#[test]
fn a_proposal_whose_results_moved_is_refused_and_kept() {
    let mut workbook = workbook(false);
    workbook
        .edit_cell(
            SheetId(0),
            cell("E1"),
            "=A1+F1",
            CalculationOptions::default(),
        )
        .unwrap();
    let id = propose_at(&mut workbook, "A1", "5");
    workbook
        .edit_cell(SheetId(0), cell("F1"), "1", CalculationOptions::default())
        .unwrap();
    let pending = workbook.proposals().to_vec();

    assert!(matches!(
        workbook.preview_proposal(&id, CalculationOptions::default()),
        Err(Error::StaleProposal(_))
    ));
    #[cfg(feature = "raster")]
    assert!(matches!(
        workbook.render_proposal(
            &id,
            SheetId(0),
            &Default::default(),
            CalculationOptions::default()
        ),
        Err(Error::StaleProposal(_))
    ));
    assert_eq!(workbook.proposals(), pending);
    assert!(matches!(
        workbook.accept_proposal(&id, false, CalculationOptions::default()),
        Err(Error::StaleProposal(_))
    ));
}

/// A1 holds a shared string with a bold run, under a rule whose format sets a font color.
#[cfg(feature = "raster")]
fn rich_book() -> Workbook {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Sheet1")],
        ..WorkbookModel::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let sheet = r#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData><conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting></worksheet>"#;
    let strings = r#"<sst><si><r><rPr><b/></rPr><t>Rich</t></r><r><t>text</t></r></si></sst>"#;
    let styles = r#"<styleSheet><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font></dxf></dxfs></styleSheet>"#;
    for (path, xml) in [
        ("xl/worksheets/sheet1.xml", sheet),
        ("xl/sharedStrings.xml", strings),
        ("xl/styles.xml", styles),
    ] {
        match parts.iter_mut().find(|(part, _)| part == path) {
            Some(part) => part.1 = xml.as_bytes().to_vec(),
            None => parts.push((path.into(), xml.as_bytes().to_vec())),
        }
    }
    Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

#[cfg(feature = "raster")]
#[test]
fn rendered_rich_text_follows_the_cells_accepting_writes() {
    for (input, number_format) in [
        ("Richtext", None),
        (
            "Richtext",
            Some(betteroffice_xlsx::NumberFormatMutation::PlainText),
        ),
        ("Other", None),
    ] {
        let mut workbook = rich_book();
        let id = workbook
            .propose(
                ProposalRequest {
                    agent_id: "agent".into(),
                    note: None,
                    edits: vec![ProposalEditInput {
                        sheet: SheetId(0),
                        cell: cell("A1"),
                        input: input.into(),
                        number_format: number_format.clone(),
                    }],
                },
                CalculationOptions::default(),
            )
            .unwrap()
            .id;
        let options = betteroffice_xlsx::RenderOptions::default();
        let proposed = workbook
            .render_proposal(&id, SheetId(0), &options, CalculationOptions::default())
            .unwrap();
        workbook
            .accept_proposal(&id, false, CalculationOptions::default())
            .unwrap();
        assert_eq!(
            workbook.render_sheet(SheetId(0), &options).unwrap(),
            proposed,
            "{input} {number_format:?}"
        );
    }
}

#[test]
fn a_collaborative_peer_receives_nothing_from_a_preview_or_render() {
    let options = CalculationOptions::default();
    let mut local = workbook(true);
    let mut peer = Workbook::from_model_collaborative(
        WorkbookModel {
            sheets: vec![Sheet::new("Data")],
            ..WorkbookModel::default()
        },
        8,
    )
    .unwrap();
    peer.apply_update_v1(&local.encode_state_as_update_v1(), options)
        .unwrap();
    let cells = ["A1", "B1", "C1", "D1"];
    let peer_values = cells.map(|at| value(&peer, at));
    assert_eq!(
        peer_values,
        [number(10.0), number(20.0), CellValue::Empty, number(20.0)]
    );

    let id = propose_at(&mut local, "A1", "5");
    let updates = Arc::new(AtomicUsize::new(0));
    let counter = Arc::clone(&updates);
    let _subscription = local
        .observe_update_v1(move |_| {
            counter.fetch_add(1, Ordering::Relaxed);
        })
        .unwrap();
    let version = local.version();
    let history = local.history_state();
    let pending = local.proposals().to_vec();
    let state_vector = local.encode_state_vector_v1();
    let full_update = local.encode_state_as_update_v1();
    let peer_vector = peer.encode_state_vector_v1();
    let diff = local.encode_diff_v1(&peer_vector).unwrap();

    local.preview_proposal(&id, options).unwrap();
    #[cfg(feature = "raster")]
    local
        .render_proposal(&id, SheetId(0), &Default::default(), options)
        .unwrap();

    assert_eq!(updates.load(Ordering::Relaxed), 0);
    assert_eq!(local.version(), version);
    assert_eq!(local.history_state(), history);
    assert_eq!(local.proposals(), pending);
    assert_eq!(local.encode_state_vector_v1(), state_vector);
    assert_eq!(local.encode_state_as_update_v1(), full_update);
    let update = local.encode_diff_v1(&peer_vector).unwrap();
    assert_eq!(update, diff);
    peer.apply_update_v1(&update, options).unwrap();
    assert_eq!(cells.map(|at| value(&peer, at)), peer_values);

    local.accept_proposal(&id, false, options).unwrap();
    let update = local
        .encode_diff_v1(&peer.encode_state_vector_v1())
        .unwrap();
    assert!(peer.apply_update_v1(&update, options).unwrap().applied);
    assert_eq!(value(&peer, "A1"), number(5.0));
    assert_eq!(value(&peer, "B1"), number(10.0));
}
