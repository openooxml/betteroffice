use std::cell::RefCell;
use std::rc::Rc;

use crate::{
    DeckSession, EditCtx, ShapeRect, ShapeSnapshot, TableInsertPosition, TextStyle,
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
        let slide = person.snapshot().unwrap().slides.remove(0);
        (slide.shapes.into_iter())
            .find(|shape| shape.id == self.shape)
            .unwrap()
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
