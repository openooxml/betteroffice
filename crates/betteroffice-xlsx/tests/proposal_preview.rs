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
