use betteroffice_pptx::{CheckpointError, EditCtx, EditError, Error, Presentation};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn target(presentation: &Presentation) -> (String, String) {
    let snapshot = presentation.snapshot().unwrap();
    (
        snapshot.slides[0].id.clone(),
        snapshot.slides[0].shapes[0].id.clone(),
    )
}

fn three_batches(presentation: &Presentation, slide: &str, shape: &str) {
    let context = EditCtx::local("agent");
    for (x, y) in [(10, 20), (30, 40), (50, 60)] {
        presentation
            .move_shape(&context, slide, shape, x, y)
            .unwrap();
        presentation.add_undo_barrier();
    }
}

#[test]
fn restore_returns_to_the_checkpoint_and_redo_replays_it() {
    let mut deck = Presentation::open(FIXTURE).unwrap();
    let (slide, shape) = target(&deck);
    let saved = deck.save().unwrap();
    let checkpoint = deck.checkpoint("before").unwrap();
    three_batches(&deck, &slide, &shape);
    let edited = deck.save().unwrap();
    assert_ne!(saved, edited);

    let outcome = deck.restore(&checkpoint).unwrap();
    assert_eq!(outcome.steps, 3);
    assert!(!outcome.overlapped);
    assert_eq!(deck.save().unwrap(), saved);
    assert_eq!(outcome.version, deck.version());

    assert!(deck.redo());
    assert_eq!(deck.save().unwrap(), edited);
    assert!(!deck.can_redo());

    assert_eq!(deck.restore(&checkpoint).unwrap().steps, 1);
    assert_eq!(deck.save().unwrap(), saved);
}

#[test]
fn restore_without_changes_is_a_no_op() {
    let mut deck = Presentation::open(FIXTURE).unwrap();
    let checkpoint = deck.checkpoint("same").unwrap();
    let outcome = deck.restore(&checkpoint).unwrap();
    assert_eq!(outcome.steps, 0);
    assert!(!deck.can_redo());
}

#[test]
fn a_peer_edit_survives_restore_and_overlap_is_reported() {
    let mut mine = Presentation::open_collaborative(FIXTURE, 101).unwrap();
    let theirs = Presentation::open_collaborative(FIXTURE, 202).unwrap();
    theirs
        .apply_update_v1(
            &mine
                .encode_diff_v1(&theirs.encode_state_vector_v1())
                .unwrap(),
        )
        .unwrap();
    let snapshot = mine.snapshot().unwrap();
    let slides: Vec<_> = snapshot.slides.iter().map(|s| s.id.clone()).collect();
    assert!(slides.len() >= 2);
    let shape_on = |index: usize| snapshot.slides[index].shapes[0].id.clone();
    let context = EditCtx::local("agent");
    let sync = |from: &Presentation, to: &Presentation| {
        to.apply_update_v1(&from.encode_diff_v1(&to.encode_state_vector_v1()).unwrap())
            .unwrap();
    };

    let checkpoint = mine.checkpoint("try").unwrap();
    mine.move_shape(&context, &slides[0], &shape_on(0), 11, 22)
        .unwrap();
    theirs
        .move_shape(&context, &slides[1], &shape_on(1), 77, 88)
        .unwrap();
    sync(&theirs, &mine);
    let outcome = mine.restore(&checkpoint).unwrap();
    assert_eq!(outcome.steps, 1);
    assert!(!outcome.overlapped);
    let after = mine.snapshot().unwrap();
    assert_eq!(after.slides[0].shapes[0], snapshot.slides[0].shapes[0]);
    assert_ne!(after.slides[1].shapes[0], snapshot.slides[1].shapes[0]);

    let checkpoint = mine.checkpoint("again").unwrap();
    mine.move_shape(&context, &slides[0], &shape_on(0), 33, 44)
        .unwrap();
    theirs
        .move_shape(&context, &slides[0], &shape_on(0), 55, 66)
        .unwrap();
    sync(&theirs, &mine);
    assert!(mine.restore(&checkpoint).unwrap().overlapped);
}

#[test]
fn a_discarded_checkpoint_cannot_be_restored() {
    let mut deck = Presentation::open(FIXTURE).unwrap();
    let checkpoint = deck.checkpoint("gone").unwrap();
    deck.discard(&checkpoint);
    assert!(matches!(
        deck.restore(&checkpoint),
        Err(Error::Edit(EditError::Checkpoint(
            CheckpointError::Unknown { .. }
        )))
    ));
}

#[test]
fn history_moved_below_the_checkpoint_is_stale() {
    let mut deck = Presentation::open(FIXTURE).unwrap();
    let (slide, shape) = target(&deck);
    three_batches(&deck, &slide, &shape);
    let checkpoint = deck.checkpoint("deep").unwrap();
    assert!(deck.undo());
    assert!(matches!(
        deck.restore(&checkpoint),
        Err(Error::Edit(EditError::Checkpoint(
            CheckpointError::Stale { .. }
        )))
    ));
}
