use betteroffice_xlsx::{
    CalculationOptions, Cell, CellInput, CellRef, CellValue, CheckpointError, Error, Sheet,
    SheetId, Workbook, WorkbookModel,
};

fn cell(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn source() -> Vec<u8> {
    let mut model = WorkbookModel::default();
    let mut sheet = Sheet::new("Data");
    sheet.set_cell(
        cell("A1"),
        Cell {
            value: CellValue::Text {
                value: "seed".into(),
            },
            ..Default::default()
        },
    );
    model.sheets.push(sheet);
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
}

fn set(workbook: &mut Workbook, address: &str, input: &str) {
    let applied = workbook
        .edit_cells(
            SheetId(0),
            &[CellInput {
                cell: cell(address),
                input: input.into(),
            }],
            CalculationOptions::default(),
        )
        .unwrap()
        .applied;
    assert!(applied);
}

fn three_batches(workbook: &mut Workbook) {
    set(workbook, "A1", "one");
    set(workbook, "B2", "two");
    set(workbook, "C3", "three");
}

fn restores_and_redoes(mut workbook: Workbook) {
    let saved = workbook.save().unwrap();
    let checkpoint = workbook.checkpoint("before").unwrap();
    three_batches(&mut workbook);
    let edited = workbook.save().unwrap();
    assert_ne!(saved, edited);
    let depth = workbook.history_state().undo_depth;

    let outcome = workbook.restore(&checkpoint).unwrap();
    assert_eq!(outcome.steps, 3);
    assert!(!outcome.overlapped);
    assert_eq!(outcome.version, workbook.version());
    assert_eq!(workbook.save().unwrap(), saved);
    assert_eq!(workbook.history_state().redo_depth, 1);

    assert!(
        workbook
            .redo(CalculationOptions::default())
            .unwrap()
            .applied
    );
    assert_eq!(workbook.save().unwrap(), edited);
    assert_eq!(workbook.history_state().undo_depth, depth - 2);
    assert!(!workbook.history_state().can_redo);

    assert_eq!(workbook.restore(&checkpoint).unwrap().steps, 1);
    assert_eq!(workbook.save().unwrap(), saved);
}

#[test]
fn restore_returns_to_the_checkpoint_and_redo_replays_it() {
    restores_and_redoes(Workbook::open(&source()).unwrap());
}

#[test]
fn collaborative_restore_returns_to_the_checkpoint_and_redo_replays_it() {
    restores_and_redoes(Workbook::open_collaborative(&source(), 101).unwrap());
}

#[test]
fn a_peer_edit_survives_restore_and_overlap_is_reported() {
    let bytes = source();
    let options = CalculationOptions::default();
    let mut mine = Workbook::open_collaborative(&bytes, 101).unwrap();
    let mut theirs = Workbook::open_collaborative(&bytes, 202).unwrap();
    let sync = |from: &Workbook, to: &mut Workbook| {
        let update = from.encode_diff_v1(&to.encode_state_vector_v1()).unwrap();
        to.apply_update_v1(&update, options).unwrap();
    };

    let checkpoint = mine.checkpoint("try").unwrap();
    set(&mut mine, "B2", "mine");
    set(&mut theirs, "D4", "theirs");
    sync(&theirs, &mut mine);
    let outcome = mine.restore(&checkpoint).unwrap();
    assert_eq!(outcome.steps, 1);
    assert!(!outcome.overlapped);
    let model = mine.model();
    let sheet = model.sheet(SheetId(0)).unwrap();
    assert!(
        sheet
            .cell(cell("B2"))
            .is_none_or(|c| c.value == CellValue::Empty)
    );
    assert!(sheet.cell(cell("D4")).is_some());

    let checkpoint = mine.checkpoint("again").unwrap();
    set(&mut mine, "B2", "mine again");
    sync(&mine, &mut theirs);
    set(&mut theirs, "B2", "theirs overwrites");
    sync(&theirs, &mut mine);
    let outcome = mine.restore(&checkpoint).unwrap();
    assert!(outcome.overlapped);
    assert!(
        mine.model()
            .sheet(SheetId(0))
            .unwrap()
            .cell(cell("D4"))
            .is_some()
    );
}

#[test]
fn a_discarded_checkpoint_cannot_be_restored() {
    for mut workbook in [
        Workbook::open(&source()).unwrap(),
        Workbook::open_collaborative(&source(), 101).unwrap(),
    ] {
        let checkpoint = workbook.checkpoint("gone").unwrap();
        workbook.discard(&checkpoint);
        assert!(matches!(
            workbook.restore(&checkpoint),
            Err(Error::Checkpoint(CheckpointError::Unknown { .. }))
        ));
    }
}

#[test]
fn history_moved_below_the_checkpoint_is_stale() {
    for mut workbook in [
        Workbook::open(&source()).unwrap(),
        Workbook::open_collaborative(&source(), 101).unwrap(),
    ] {
        three_batches(&mut workbook);
        let checkpoint = workbook.checkpoint("deep").unwrap();
        assert!(
            workbook
                .undo(CalculationOptions::default())
                .unwrap()
                .applied
        );
        assert!(matches!(
            workbook.restore(&checkpoint),
            Err(Error::Checkpoint(CheckpointError::Stale { .. }))
        ));
    }
}

#[test]
fn a_replaced_branch_is_stale_even_when_its_inverse_matches() {
    for mut workbook in [
        Workbook::open(&source()).unwrap(),
        Workbook::open_collaborative(&source(), 101).unwrap(),
    ] {
        set(&mut workbook, "A1", "0");
        set(&mut workbook, "A1", "1");
        let checkpoint = workbook.checkpoint("one").unwrap();
        assert!(
            workbook
                .undo(CalculationOptions::default())
                .unwrap()
                .applied
        );
        set(&mut workbook, "A1", "2");
        assert!(matches!(
            workbook.restore(&checkpoint),
            Err(Error::Checkpoint(CheckpointError::Stale { .. }))
        ));
        let sheet = workbook.model().sheet(SheetId(0)).unwrap();
        assert_eq!(
            sheet.cell(cell("A1")).unwrap().value,
            CellValue::Number { value: 2.0 }
        );
    }
}
