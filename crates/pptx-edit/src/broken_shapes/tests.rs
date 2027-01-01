use std::cell::RefCell;
use std::rc::Rc;

use yrs::{Map, Transact};

use crate::{
    DeckSession, EditCtx, ShapeRect, ShapeSnapshot, SlideSize, TableInsertPosition, TextStyle,
    UndoCaptureMode, UpdateOrigin,
};

const DECK: &[u8] = include_bytes!("../../../../apps/demo/public/betteroffice-demo.pptx");

type Published = Rc<RefCell<Vec<Vec<u8>>>>;

/// Two people in one deck, and a relay that keeps each update they publish as it came.
struct Room {
    source: Option<&'static [u8]>,
    seed: Vec<u8>,
    people: [DeckSession; 2],
    sent: [Published; 2],
    relay: Vec<Vec<u8>>,
    slide: String,
    shape: String,
    story: String,
    _observers: Vec<yrs::Subscription>,
}

impl Room {
    fn new() -> Self {
        Self::of(&DeckSession::open(DECK, 1).unwrap(), Some(DECK))
    }

    fn of(deck: &DeckSession, source: Option<&'static [u8]>) -> Self {
        let seed = deck.encode_state_as_update_v1();
        let people = [11, 12].map(|id| opened(source, &seed, id));
        let sent: [Published; 2] = Default::default();
        let observers = people.iter().zip(&sent).map(|(person, sent)| {
            let sent = Rc::clone(sent);
            let keep = move |event: crate::UpdateEvent| {
                if event.origin == UpdateOrigin::Local {
                    sent.borrow_mut().push(event.update);
                }
            };
            person.observe_update_v1(keep).unwrap()
        });
        let observers = observers.collect();
        let slide = people[0].snapshot().unwrap().slides.remove(0);
        let shape = (slide.shapes.iter())
            .find(|shape| !shape.text_stories.is_empty())
            .unwrap();
        Self {
            shape: shape.id.clone(),
            story: shape.text_stories[0].id.clone(),
            slide: slide.id,
            relay: Vec::new(),
            _observers: observers,
            source,
            seed,
            people,
            sent,
        }
    }

    /// Goes on with the first shape in the deck that is `wanted`.
    fn choose(&mut self, wanted: impl Fn(&ShapeSnapshot) -> bool) {
        for slide in self.people[0].snapshot().unwrap().slides {
            if let Some(shape) = slide.shapes.into_iter().find(&wanted) {
                (self.slide, self.shape) = (slide.id, shape.id);
                return;
            }
        }
        panic!("no such shape");
    }

    /// Everybody gets what the others sent, one update at a time.
    fn meet(&mut self) {
        for person in [0, 1] {
            for update in self.sent[person].take() {
                self.people[1 - person].apply_update_v1(&update).unwrap();
                self.relay.push(update);
            }
        }
    }

    fn joined(&self, id: u64) -> DeckSession {
        let person = opened(self.source, &self.seed, id);
        for update in &self.relay {
            person.apply_update_v1(update).unwrap();
        }
        person
    }

    fn shape_of(&self, person: &DeckSession) -> ShapeSnapshot {
        let slides = person.snapshot().unwrap().slides;
        (slides.into_iter().flat_map(|slide| slide.shapes))
            .find(|shape| shape.id == self.shape)
            .unwrap()
    }

    fn turn(&self, person: usize, degrees: f64) {
        self.people[person]
            .set_shape_rotation(&ctx(), &self.slide, &self.shape, degrees)
            .unwrap();
    }

    fn write(&self, person: usize, text: &str) {
        self.people[person].add_undo_barrier();
        self.people[person]
            .insert_text(&ctx(), &self.story, 0, text, &TextStyle::default())
            .unwrap();
    }

    /// Both people, somebody who joins from the relay and a saved file hold `expected`.
    fn all_hold(&self, expected: &ShapeSnapshot, label: &str) {
        for person in &self.people {
            assert_eq!(&self.shape_of(person), expected, "{label}");
            if self.source.is_some() {
                person.save().unwrap();
            }
        }
        let joined = self.joined(13);
        assert_eq!(&self.shape_of(&joined), expected, "{label}: joined");
    }
}

fn opened(source: Option<&[u8]>, seed: &[u8], id: u64) -> DeckSession {
    match source {
        Some(source) => DeckSession::open_from_update_with_source(seed, source, id),
        None => DeckSession::open_from_update(seed, id),
    }
    .unwrap()
}

fn ctx() -> EditCtx {
    EditCtx::local("somebody")
}

type Change = fn(&Room, usize, i64);

const CHANGES: [(&str, Change); 3] = [
    ("move", |room, person, by| {
        room.people[person]
            .move_shape(&ctx(), &room.slide, &room.shape, by, by)
            .unwrap();
    }),
    ("resize", |room, person, by| {
        room.people[person]
            .resize_shape(&ctx(), &room.slide, &room.shape, by, by)
            .unwrap();
    }),
    ("move and resize", |room, person, by| {
        let rect = ShapeRect {
            x: by,
            y: by,
            width: by,
            height: by,
        };
        room.people[person]
            .set_shape_rect(&ctx(), &room.slide, &room.shape, rect)
            .unwrap();
    }),
];

/// Runs every pair of changes made at the same moment; the second person's wins.
fn at_once(run: impl Fn(Room, [&str; 2])) {
    for (one, first) in CHANGES {
        for (other, second) in CHANGES {
            let mut room = Room::new();
            first(&room, 0, 700_000);
            second(&room, 1, 900_000);
            room.meet();
            run(room, [one, other]);
        }
    }
}

/// Whether a change writes the place and the size.
fn writes(change: &str) -> [bool; 2] {
    [change != "resize", change != "move"]
}

#[test]
fn undoing_a_change_that_won_leaves_the_shape_readable_for_everybody() {
    let before = Room::new();
    let before = before.shape_of(&before.people[0]);
    at_once(|mut room, [one, other]| {
        let label = &format!("{one} against {other}");
        let (first, second) = (writes(one), writes(other));
        let left = |part: usize, before| match (first[part], second[part]) {
            (true, true) => 900_000,
            (true, false) => 700_000,
            (false, _) => before,
        };
        let undone = room.people[1].undo();
        let whole = [0, 1].iter().all(|part| first[*part] || !second[*part]);
        assert_eq!(undone, !whole, "{label}");
        assert_eq!(room.sent[1].borrow().len(), 1, "{label}: one update");
        room.meet();
        let mut expected = before.clone();
        (expected.x, expected.y) = (left(0, before.x), left(0, before.y));
        (expected.width, expected.height) = (left(1, before.width), left(1, before.height));
        room.all_hold(&expected, label);
        assert_eq!(room.people[1].can_redo(), undone, "{label}");
        room.write(0, "Later ");
        room.write(1, "Also ");
        room.meet();
        let shape = room.shape_of(&room.people[0]);
        let text = shape.text_stories[0].paragraphs[0].runs[0].text.clone();
        assert!(text.contains("Later "), "{label}: {text}");
        assert!(text.contains("Also "), "{label}: {text}");
        room.all_hold(&shape, label);
    });
}

#[test]
fn undos_of_both_people_leave_the_shape_readable_for_everybody() {
    for first in [0, 1] {
        at_once(|mut room, [one, other]| {
            let label = &format!("{one} against {other}");
            for person in [first, 1 - first] {
                room.people[person].undo();
                room.meet();
                room.all_hold(&room.shape_of(&room.people[person]), label);
            }
        });
    }
}

#[test]
fn undoing_a_change_that_lost_keeps_the_one_that_won() {
    let mut room = Room::new();
    CHANGES[0].1(&room, 0, 700_000);
    CHANGES[0].1(&room, 1, 900_000);
    room.meet();
    let met = room.shape_of(&room.people[1]);
    room.people[0].undo();
    room.meet();
    room.all_hold(&met, "the other move stays");
}

#[test]
fn a_second_undo_takes_back_the_step_before() {
    let mut room = Room::new();
    room.write(1, "Early ");
    room.meet();
    room.people[1].add_undo_barrier();
    CHANGES[0].1(&room, 0, 700_000);
    CHANGES[0].1(&room, 1, 900_000);
    room.meet();
    let met = room.shape_of(&room.people[1]);
    assert!(!room.people[1].undo());
    assert!(room.people[1].can_undo() && room.people[1].undo());
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.y), (met.x, met.y));
    assert_ne!(shape.text_stories, met.text_stories);
    room.all_hold(&shape, "two undos");
    assert!(room.people[1].redo());
    room.meet();
    room.all_hold(&met, "and a redo");
}

#[test]
fn a_redo_that_won_can_be_undone_or_leaves_the_shape_readable() {
    let mut room = Room::new();
    CHANGES[0].1(&room, 1, 900_000);
    assert!(room.people[1].undo());
    room.meet();
    CHANGES[0].1(&room, 0, 700_000);
    assert!(room.people[1].redo());
    room.meet();
    let met = room.shape_of(&room.people[1]);
    room.people[1].undo();
    room.meet();
    room.all_hold(&met, "undo of a redo that won");
}

#[test]
fn a_redo_that_would_break_the_shape_leaves_it_as_it_is() {
    let mut room = Room::new();
    let before = room.shape_of(&room.people[1]);
    CHANGES[0].1(&room, 1, 900_000);
    room.meet();
    CHANGES[0].1(&room, 0, 700_000);
    assert!(room.people[1].undo());
    room.meet();
    room.all_hold(&before, "the undo won");
    assert!(room.people[1].can_redo());
    assert!(!room.people[1].redo());
    assert_eq!(room.sent[1].borrow().len(), 1);
    assert!(!room.people[1].can_undo() && !room.people[1].can_redo());
    room.meet();
    room.all_hold(&before, "the redo changed nothing");
}

#[test]
fn the_rest_of_a_step_is_undone() {
    let mut room = Room::new();
    let before = room.shape_of(&room.people[1]);
    CHANGES[0].1(&room, 0, 700_000);
    room.people[1].set_undo_capture_mode(UndoCaptureMode::Manual);
    CHANGES[0].1(&room, 1, 900_000);
    room.people[1]
        .insert_text(&ctx(), &room.story, 0, "Same step ", &TextStyle::default())
        .unwrap();
    room.meet();
    assert!(room.people[1].undo());
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.y), (900_000, 900_000));
    assert_eq!(shape.text_stories, before.text_stories);
    room.all_hold(&shape, "the text goes, the place stays");
}

#[test]
fn an_undone_table_row_goes_with_its_cells() {
    let mut room = Room::of(&crate::owner_lookup_tests::table_session(1), None);
    let before = room.shape_of(&room.people[1]);
    assert!(before.graphic.is_some());
    CHANGES[0].1(&room, 0, 700_000);
    room.people[1].set_undo_capture_mode(UndoCaptureMode::Manual);
    CHANGES[0].1(&room, 1, 900_000);
    let after = TableInsertPosition::After;
    room.people[1]
        .insert_table_row(&ctx(), &room.slide, &room.shape, 0, after, &[])
        .unwrap();
    room.meet();
    assert!(room.people[1].undo());
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.y), (900_000, 900_000));
    assert_eq!(shape.text_stories, before.text_stories);
    room.all_hold(&shape, "the row goes, the place stays");
}

#[test]
fn undoing_a_move_and_a_removal_in_one_step_shows_the_shape_again() {
    let mut room = Room::new();
    CHANGES[0].1(&room, 0, 700_000);
    room.people[1].set_undo_capture_mode(UndoCaptureMode::Manual);
    CHANGES[0].1(&room, 1, 900_000);
    room.people[1]
        .remove_shape(&ctx(), &room.slide, &room.shape)
        .unwrap();
    room.meet();
    assert!(room.people[1].undo());
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.y), (900_000, 900_000));
    room.all_hold(&shape, "back at the place it had");
}

#[test]
fn undoing_the_move_of_a_shape_that_is_removed_leaves_it_ready_to_come_back() {
    let mut room = Room::new();
    CHANGES[0].1(&room, 0, 700_000);
    CHANGES[0].1(&room, 1, 900_000);
    room.meet();
    room.people[0].add_undo_barrier();
    room.people[0]
        .remove_shape(&ctx(), &room.slide, &room.shape)
        .unwrap();
    room.meet();
    assert!(room.people[1].undo(), "as without somebody else's move");
    assert!(room.people[1].can_redo());
    room.meet();
    assert!(room.people[0].undo());
    room.meet();
    let shape = room.shape_of(&room.people[0]);
    assert_eq!((shape.x, shape.y), (900_000, 900_000));
    room.all_hold(&shape, "back at the place it had");
}

#[test]
fn a_move_at_the_moment_of_the_undo_ends_alike_for_everybody() {
    let mut room = Room::new();
    CHANGES[0].1(&room, 0, 700_000);
    CHANGES[0].1(&room, 1, 900_000);
    room.meet();
    CHANGES[0].1(&room, 0, 300_000);
    room.people[1].undo();
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert!([300_000, 900_000].contains(&shape.x) && shape.x == shape.y);
    room.all_hold(&shape, "one of the two places");
}

#[test]
fn the_redo_of_the_rest_keeps_a_place_somebody_chose_meanwhile() {
    let mut room = Room::new();
    CHANGES[0].1(&room, 0, 700_000);
    room.people[1].set_undo_capture_mode(UndoCaptureMode::Manual);
    CHANGES[0].1(&room, 1, 900_000);
    room.people[1]
        .insert_text(&ctx(), &room.story, 0, "Same step ", &TextStyle::default())
        .unwrap();
    room.meet();
    let both = room.shape_of(&room.people[1]);
    assert!(room.people[1].undo());
    room.meet();
    CHANGES[0].1(&room, 0, 300_000);
    room.meet();
    assert!(room.people[1].redo());
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.y), (300_000, 300_000));
    assert_eq!(shape.text_stories, both.text_stories);
    room.all_hold(&shape, "the text is back, the new place stays");
}

#[test]
fn one_person_alone_undoes_the_first_move_of_a_placeholder_without_a_place_of_its_own() {
    let deck = include_bytes!("../../../pptx-parse/tests/fixtures/style-matrix-deck.pptx");
    let person = DeckSession::open(deck, 1).unwrap();
    let before = person.snapshot().unwrap();
    let mut moved = 0;
    for slide in &before.slides {
        for shape in slide
            .shapes
            .iter()
            .filter(|shape| shape.placeholder.is_some())
        {
            person.add_undo_barrier();
            person
                .move_shape(&ctx(), &slide.id, &shape.id, 700_000, 700_000)
                .unwrap();
            let after = person.snapshot().unwrap();
            assert_ne!(after, before);
            assert!(person.undo());
            assert_eq!(person.snapshot().unwrap(), before);
            assert!(person.redo());
            assert_eq!(person.snapshot().unwrap(), after);
            assert!(person.undo());
            moved += 1;
        }
    }
    assert!(moved > 0);
}

#[test]
fn values_written_again_unchanged_are_no_step_of_their_own() {
    let mut room = Room::new();
    let before = room.shape_of(&room.people[1]);
    CHANGES[1].1(&room, 0, 700_000);
    let rect = ShapeRect {
        x: before.x,
        y: before.y,
        width: 900_000,
        height: 900_000,
    };
    room.people[1]
        .set_shape_rect(&ctx(), &room.slide, &room.shape, rect)
        .unwrap();
    room.meet();
    let met = room.shape_of(&room.people[1]);
    assert!(!room.people[1].undo());
    assert!(!room.people[1].can_redo());
    room.meet();
    room.all_hold(&met, "the size stays, the place was never another");
}

#[test]
fn one_person_alone_undoes_the_move_and_then_the_insertion_of_a_shape() {
    let room = Room::new();
    let person = &room.people[1];
    let before = person.snapshot().unwrap();
    let draft = crate::ShapeDraft {
        name: "New".to_owned(),
        rect: ShapeRect {
            x: 100_000,
            y: 100_000,
            width: 900_000,
            height: 900_000,
        },
        text: "New".to_owned(),
        style: TextStyle::default(),
        text_anchor: None,
        autofit: None,
        text_insets: None,
    };
    let shape = person.add_text_box(&ctx(), &room.slide, &draft).unwrap();
    let added = person.snapshot().unwrap();
    person.add_undo_barrier();
    person
        .move_shape(&ctx(), &room.slide, &shape.shape_id, 700_000, 700_000)
        .unwrap();
    assert!(person.undo());
    assert_eq!(person.snapshot().unwrap(), added);
    assert!(person.undo());
    assert_eq!(person.snapshot().unwrap(), before);
    assert!(person.redo());
    assert_eq!(person.snapshot().unwrap(), added);
}

#[test]
fn one_person_alone_undoes_and_redoes_as_before() {
    for (label, change) in CHANGES {
        let mut room = Room::new();
        let before = room.shape_of(&room.people[1]);
        change(&room, 1, 900_000);
        let after = room.shape_of(&room.people[1]);
        assert!(room.people[1].undo());
        room.meet();
        room.all_hold(&before, label);
        assert!(room.people[1].redo());
        room.meet();
        room.all_hold(&after, label);
    }
}

/// The deck as an editor of an earlier version reads it: every update taken in as it is.
fn earlier_reads(seed: &[u8], updates: &[Vec<u8>]) -> crate::EditResult<crate::DeckSnapshot> {
    let doc = crate::doc_with_client_id(90);
    crate::hydrate_doc(&doc, seed)?;
    for update in updates {
        let update = crate::decode_update_v1(update).unwrap();
        doc.transact_mut().apply_update(update).unwrap();
    }
    crate::deck::validate_doc(&doc).map(|(_, snapshot)| snapshot)
}

impl Room {
    /// Both move the shape, the second person's move wins, and that person undoes it in an
    /// earlier version, which sends the deletion of the place and nothing for it.
    fn broken() -> (Self, ShapeSnapshot, Vec<u8>) {
        let mut room = Self::new();
        CHANGES[0].1(&room, 0, 700_000);
        CHANGES[0].1(&room, 1, 900_000);
        room.meet();
        let met = room.shape_of(&room.people[1]);
        let undo = room.earlier_undo(&["x", "y"]);
        assert!(
            earlier_reads(
                &room.seed,
                &[room.relay.clone(), vec![undo.clone()]].concat()
            )
            .is_err()
        );
        (room, met, undo)
    }

    /// What the second person's undo in an earlier version takes from the shape.
    fn earlier_undo(&self, keys: &[&str]) -> Vec<u8> {
        let doc = crate::doc_with_client_id(12);
        crate::hydrate_doc(&doc, &self.people[1].encode_state_as_update_v1()).unwrap();
        let mut txn = doc.transact_mut();
        let shape = crate::deck::shape_ref(&txn, &self.shape).unwrap();
        for key in keys {
            shape.remove(&mut txn, key).unwrap();
        }
        txn.encode_update_v1()
    }

    /// Somebody who was there before `updates` and gets them in every order, one by one and as one.
    fn in_every_order(&self, updates: [Vec<u8>; 2], check: impl Fn(&DeckSession, &str)) {
        let state = self.people[1].encode_state_as_update_v1();
        let [one, two] = updates;
        for (order, updates) in [("as named", [&one, &two]), ("the other way", [&two, &one])] {
            let apart = opened(self.source, &state, 14);
            for update in updates {
                apart.apply_update_v1(update).unwrap();
            }
            check(&apart, &format!("{order}, one by one"));
            let whole = opened(self.source, &state, 15);
            let merged = yrs::merge_updates_v1(updates).unwrap();
            whole.apply_update_v1(&merged).unwrap();
            check(&whole, &format!("{order}, as one"));
            let stored = yrs::merge_updates_v1([&state, &merged]).unwrap();
            check(
                &opened(self.source, &stored, 16),
                &format!("{order}, stored"),
            );
        }
    }

    fn earlier_editors_read(&self) -> bool {
        earlier_reads(&self.seed, &self.relay).is_ok()
    }
}

#[test]
fn a_change_that_breaks_a_shape_is_taken_in_without_it_and_nothing_is_sent() {
    let (mut room, met, undo) = Room::broken();
    for person in &room.people {
        person.apply_update_v1(&undo).unwrap();
        assert_eq!(room.shape_of(person), met);
        person.save().unwrap();
    }
    room.relay.push(undo);
    let viewer = room.joined(13);
    assert_eq!(room.shape_of(&viewer), met);
    let merged = yrs::merge_updates_v1(&room.relay).unwrap();
    let late = opened(room.source, &room.seed, 14);
    late.apply_update_v1(&merged).unwrap();
    assert_eq!(room.shape_of(&late), met);
    assert!(room.sent.iter().all(|sent| sent.borrow().is_empty()));
    assert!(!room.earlier_editors_read());
}

#[test]
fn an_update_that_waits_for_another_one_is_refused_as_before() {
    let mut room = Room::new();
    CHANGES[0].1(&room, 0, 700_000);
    let first = room.sent[0].borrow()[0].clone();
    room.meet();
    CHANGES[2].1(&room, 1, 900_000);
    let second = room.sent[1].take().remove(0);
    let third = opened(room.source, &room.seed, 13);
    let before = third.snapshot().unwrap();
    assert!(third.apply_update_v1(&second).is_err());
    assert_eq!(third.snapshot().unwrap(), before);
    third.apply_update_v1(&first).unwrap();
    third.apply_update_v1(&second).unwrap();
    assert_eq!(room.shape_of(&third), room.shape_of(&room.people[1]));
}

#[test]
fn an_update_that_is_broken_otherwise_is_refused_as_before() {
    let (room, met, _) = Room::broken();
    let doc = crate::doc_with_client_id(12);
    crate::hydrate_doc(&doc, &room.people[0].encode_state_as_update_v1()).unwrap();
    let mut txn = doc.transact_mut();
    let shape = crate::deck::shape_ref(&txn, &room.shape).unwrap();
    shape.remove(&mut txn, "x").unwrap();
    shape.insert(&mut txn, "width", "wide");
    let update = txn.encode_update_v1();
    assert!(room.people[0].apply_update_v1(&update).is_err());
    assert_eq!(room.shape_of(&room.people[0]), met);
}

#[test]
fn work_goes_on_and_nobody_writes_the_place_again() {
    let (mut room, met, undo) = Room::broken();
    for person in &room.people {
        person.apply_update_v1(&undo).unwrap();
    }
    room.relay.push(undo);
    room.write(0, "Later ");
    assert_eq!(room.sent[0].borrow().len(), 1);
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.y), (met.x, met.y));
    assert_ne!(shape.text_stories, met.text_stories);
    room.all_hold(&shape, "the text arrives, the place stays");
    assert!(!room.earlier_editors_read());
}

#[test]
fn a_move_beside_another_editors_next_change_stays() {
    for mover in [0, 1] {
        let (mut room, _, undo) = Room::broken();
        for person in &room.people {
            person.apply_update_v1(&undo).unwrap();
        }
        room.relay.push(undo);
        CHANGES[0].1(&room, mover, 300_000);
        room.write(1 - mover, "Later ");
        room.meet();
        let shape = room.shape_of(&room.people[0]);
        assert_eq!((shape.x, shape.y), (300_000, 300_000), "person {mover}");
        room.all_hold(&shape, "the move stays");
        assert!(room.earlier_editors_read());
    }
}

#[test]
fn a_refused_edit_and_an_empty_undo_send_nothing() {
    let (room, met, undo) = Room::broken();
    let viewer = opened(room.source, &room.people[0].encode_state_as_update_v1(), 14);
    viewer.apply_update_v1(&undo).unwrap();
    let before = viewer.encode_state_vector_v1();
    assert!(!viewer.undo());
    assert!(!viewer.redo());
    let missing = viewer.move_shape(&ctx(), &room.slide, "no such shape", 1, 1);
    assert!(missing.is_err());
    assert_eq!(viewer.encode_state_vector_v1(), before);
    assert_eq!(room.shape_of(&viewer), met);
}

#[test]
fn a_stored_deck_with_a_broken_shape_opens() {
    let (mut room, met, undo) = Room::broken();
    room.relay.push(undo);
    let updates = [&[room.seed.clone()][..], &room.relay].concat();
    let stored = yrs::merge_updates_v1(&updates).unwrap();
    assert!(earlier_reads(&stored, &[]).is_err());
    let person = opened(room.source, &stored, 14);
    assert_eq!(room.shape_of(&person), met);
    person.save().unwrap();
    let before = person.encode_state_vector_v1();
    person
        .insert_text(&ctx(), &room.story, 0, "Later ", &TextStyle::default())
        .unwrap();
    let after = person.encode_diff_v1(&before).unwrap();
    let stored = yrs::merge_updates_v1(&[stored, after]).unwrap();
    let next = opened(room.source, &stored, 15);
    assert_eq!(room.shape_of(&next), room.shape_of(&person));
}

/// Yrs has thrown the value away in a document that somebody keeps and tidies up.
#[test]
fn a_deck_whose_place_is_tidied_away_is_refused_as_before() {
    let (room, _, undo) = Room::broken();
    let server = crate::doc_with_client_id(99);
    for update in [&[room.seed.clone()][..], &room.relay, &[undo]].concat() {
        let update = crate::decode_update_v1(&update).unwrap();
        server.transact_mut().apply_update(update).unwrap();
    }
    let kept = {
        let txn = server.transact();
        yrs::ReadTxn::encode_state_as_update_v1(&txn, &yrs::StateVector::default())
    };
    let source = room.source.unwrap();
    assert!(DeckSession::open_from_update_with_source(&kept, source, 14).is_err());
}

#[test]
fn a_turn_of_ones_own_is_undone_with_the_move_beside_it() {
    let mut room = Room::new();
    room.turn(0, 10.0);
    room.turn(1, 20.0);
    room.meet();
    room.people[1].undo();
    room.meet();
    let before = room.shape_of(&room.people[1]).rotation_deg;
    room.people[1].set_undo_capture_mode(UndoCaptureMode::Manual);
    CHANGES[0].1(&room, 0, 700_000);
    CHANGES[0].1(&room, 1, 900_000);
    room.turn(1, 45.0);
    room.meet();
    assert!(room.people[1].undo());
    assert!(room.people[1].can_redo());
    room.meet();
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.rotation_deg), (900_000, before));
    room.all_hold(&shape, "the turn goes, the place stays");
}

#[test]
fn a_turn_taken_back_before_is_not_brought_back_with_the_place() {
    let mut room = Room::new();
    room.turn(1, 45.0);
    CHANGES[0].1(&room, 0, 700_000);
    CHANGES[0].1(&room, 1, 900_000);
    room.meet();
    let undos = [&["rotationDeg"][..], &["x", "y"]].map(|keys| room.earlier_undo(keys));
    for undo in undos {
        room.people[0].apply_update_v1(&undo).unwrap();
        room.relay.push(undo);
    }
    let late = opened(room.source, &room.seed, 14);
    let merged = yrs::merge_updates_v1(&room.relay).unwrap();
    late.apply_update_v1(&merged).unwrap();
    let shape = room.shape_of(&room.people[0]);
    assert_eq!((shape.x, shape.rotation_deg), (900_000, 0.0));
    assert_eq!(room.shape_of(&late), shape);
}

#[test]
fn a_removed_shape_comes_back_at_its_place_whatever_came_first() {
    for whole_slide in [false, true] {
        let (room, met, undo) = Room::broken();
        let person = &room.people[0];
        person.add_undo_barrier();
        if whole_slide {
            person.delete_slide(&ctx(), &room.slide).unwrap();
        } else {
            person
                .remove_shape(&ctx(), &room.slide, &room.shape)
                .unwrap();
        }
        let removal = room.sent[0].take().remove(0);
        person.apply_update_v1(&undo).unwrap();
        let gone = |deck: &DeckSession| {
            let slides = deck.snapshot().unwrap().slides;
            let mut shapes = slides.iter().flat_map(|slide| &slide.shapes);
            shapes.all(|shape| shape.id != room.shape)
        };
        assert!(gone(person));
        assert!(room.sent[0].borrow().is_empty());
        assert!(person.undo());
        assert_eq!(room.shape_of(person), met);
        let back = room.sent[0].take().remove(0);
        room.in_every_order([removal, undo], |deck, order| {
            assert!(gone(deck), "{order}");
            deck.apply_update_v1(&back).unwrap();
            assert_eq!(room.shape_of(deck), met, "{order}");
            deck.save().unwrap();
        });
    }
}

#[test]
fn three_changes_of_one_person_complete_each_other_in_another_order() {
    let room = Room::new();
    CHANGES[0].1(&room, 1, 700_000);
    room.write(1, "Between ");
    CHANGES[0].1(&room, 1, 900_000);
    let sent = room.sent[1].take();
    assert_eq!(sent.len(), 3);
    let deck = opened(room.source, &room.seed, 14);
    for change in [2, 0, 1] {
        deck.apply_update_v1(&sent[change]).unwrap();
    }
    assert_eq!(room.shape_of(&deck), room.shape_of(&room.people[1]));
}

#[test]
fn a_newer_place_counts_whatever_came_first() {
    let (room, _, undo) = Room::broken();
    CHANGES[0].1(&room, 0, 300_000);
    let newer = room.sent[0].take().remove(0);
    room.in_every_order([newer, undo], |deck, order| {
        let shape = room.shape_of(deck);
        assert_eq!((shape.x, shape.y), (300_000, 300_000), "{order}");
    });
}

#[test]
fn a_move_of_another_shape_arrives_beside_it() {
    let (room, met, undo) = Room::broken();
    let slide = room.people[0].snapshot().unwrap().slides.remove(0);
    let other = slide.shapes.iter().find(|shape| shape.id != room.shape);
    let other = other.unwrap().id.clone();
    room.people[0]
        .move_shape(&ctx(), &room.slide, &other, 400_000, 400_000)
        .unwrap();
    let moved = room.sent[0].take().remove(0);
    room.in_every_order([moved, undo], |deck, order| {
        let slide = deck.snapshot().unwrap().slides.remove(0);
        let shape = slide.shapes.iter().find(|shape| shape.id == other).unwrap();
        assert_eq!((shape.x, shape.y), (400_000, 400_000), "{order}");
        assert_eq!(room.shape_of(deck), met, "{order}");
    });
}

/// The first move of a placeholder writes the turn of its layout too.
#[test]
fn a_turn_beside_an_undo_stays() {
    let deck = include_bytes!("../../../pptx-parse/tests/fixtures/style-matrix-deck.pptx");
    for turned in [0, 1] {
        let mut room = Room::of(&DeckSession::open(deck, 1).unwrap(), Some(deck));
        room.choose(|shape| shape.placeholder.is_some() && shape.inherited.is_some());
        CHANGES[0].1(&room, 1 - turned, 700_000);
        CHANGES[0].1(&room, turned, 900_000);
        room.meet();
        room.turn(turned, 30.0);
        room.people[1 - turned].undo();
        room.meet();
        let shape = room.shape_of(&room.people[0]);
        assert_eq!(shape.rotation_deg, 30.0, "person {turned} turned it");
        room.all_hold(&shape, "the turn stays");
    }
}

const WIDE: SlideSize = SlideSize {
    width: 9_144_000,
    height: 5_143_500,
};
const TALL: SlideSize = SlideSize {
    width: 6_858_000,
    height: 9_906_000,
};

/// Both people, somebody who joins from the relay and the saved files have slides of one size.
fn size_everybody_has(room: &Room, label: &str) -> SlideSize {
    let size = room.people[0].slide_size().unwrap();
    for person in [&room.people[0], &room.people[1], &room.joined(13)] {
        assert_eq!(person.slide_size().unwrap(), size, "{label}");
        let snapshot = person.snapshot().unwrap();
        assert_eq!(snapshot.width_emu, size.width, "{label}");
        assert_eq!(snapshot.height_emu, size.height, "{label}");
        let saved = DeckSession::open(&person.save().unwrap(), 14).unwrap();
        assert_eq!(saved.slide_size().unwrap(), size, "{label}: saved");
    }
    size
}

#[test]
fn undoing_a_slide_size_that_won_leaves_everybody_with_a_size() {
    for [first, second] in [[WIDE, TALL], [TALL, WIDE]] {
        for order in [[0, 1], [1, 0]] {
            let mut room = Room::new();
            for (person, size) in [first, second].into_iter().enumerate() {
                room.people[person].set_slide_size(&ctx(), size).unwrap();
            }
            room.meet();
            assert_eq!(size_everybody_has(&room, "at once"), second);
            for person in order {
                for step in ["undo", "redo", "undo"] {
                    if step == "undo" {
                        room.people[person].undo();
                    } else {
                        room.people[person].redo();
                    }
                    room.meet();
                    size_everybody_has(&room, &format!("{step} by {person}"));
                }
            }
            room.people[0].set_slide_size(&ctx(), first).unwrap();
            room.meet();
            assert_eq!(size_everybody_has(&room, "set again"), first);
        }
    }
}

#[test]
fn redoing_a_slide_size_against_another_one_leaves_everybody_with_a_size() {
    for redoes in [0, 1] {
        let mut room = Room::new();
        room.people[redoes].set_slide_size(&ctx(), WIDE).unwrap();
        room.meet();
        room.people[redoes].undo();
        room.people[1 - redoes]
            .set_slide_size(&ctx(), TALL)
            .unwrap();
        room.meet();
        size_everybody_has(&room, "undone against another");
        for step in 0..3 {
            if step == 1 {
                room.people[redoes].undo();
            } else {
                room.people[redoes].redo();
            }
            room.meet();
            size_everybody_has(&room, "after a step");
        }
    }
}

#[test]
fn undoing_a_slide_size_that_won_does_not_count_as_a_step() {
    let mut room = Room::new();
    room.people[0].set_slide_size(&ctx(), WIDE).unwrap();
    room.people[1].set_slide_size(&ctx(), TALL).unwrap();
    room.meet();
    assert!(!room.people[1].undo());
    assert_eq!(room.people[1].slide_size().unwrap(), TALL);
}

#[test]
fn a_step_that_undoes_a_slide_size_and_a_place_that_won_leaves_both() {
    let mut room = Room::new();
    room.people[0].set_slide_size(&ctx(), WIDE).unwrap();
    CHANGES[0].1(&room, 0, 700_000);
    room.people[1].set_undo_capture_mode(UndoCaptureMode::Manual);
    room.people[1].set_slide_size(&ctx(), TALL).unwrap();
    CHANGES[0].1(&room, 1, 900_000);
    room.meet();
    assert!(!room.people[1].undo());
    assert_eq!(room.sent[1].borrow().len(), 1);
    room.meet();
    assert_eq!(size_everybody_has(&room, "one step"), TALL);
    let shape = room.shape_of(&room.people[1]);
    assert_eq!((shape.x, shape.y), (900_000, 900_000));
    room.all_hold(&shape, "one step");
}

#[test]
fn a_deck_that_lost_its_slide_size_has_that_of_its_file() {
    let file = DeckSession::open(DECK, 1).unwrap().slide_size().unwrap();
    let both = ["widthEmu", "heightEmu"];
    for lost in [&both[..1], &both[1..], &both[..]] {
        let broken = DeckSession::open(DECK, 1).unwrap();
        let seed = broken.encode_state_as_update_v1();
        let reader = DeckSession::open_from_update_with_source(&seed, DECK, 2).unwrap();
        broken.set_slide_size(&ctx(), WIDE).unwrap();
        {
            let meta = crate::deck::required_map(&broken.doc.transact(), crate::META).unwrap();
            let mut txn = broken.doc.transact_mut();
            for key in lost {
                meta.remove(&mut txn, key);
            }
        }
        let state = broken.encode_state_as_update_v1();
        reader.apply_update_v1(&state).unwrap();
        let opened = DeckSession::open_from_update_with_source(&state, DECK, 3).unwrap();
        for deck in [&broken, &reader, &opened] {
            assert_eq!(deck.slide_size().unwrap(), file, "{lost:?}");
            assert_eq!(deck.snapshot().unwrap().width_emu, file.width);
            deck.save().unwrap();
            deck.set_slide_size(&ctx(), TALL).unwrap();
            assert_eq!(deck.slide_size().unwrap(), TALL, "{lost:?}");
        }
    }
}
