//! Changes that reach somebody in another order than they were typed are all there as soon as the
//! last of them is.

use std::cell::RefCell;
use std::rc::Rc;

use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position};

const BODY: &str = "body";

#[test]
fn letters_arrive_in_any_order() {
    let author = EditingDoc::new(1);
    author.create_story(BODY, "Next", "Normal", "left").unwrap();
    let before = author.encode_state_as_update_v1();
    let sent = Rc::new(RefCell::new(Vec::new()));
    let updates = Rc::clone(&sent);
    let _observed = author
        .observe_update_v1(move |update, _| updates.borrow_mut().push(update.to_vec()))
        .unwrap();
    let ctx = EditCtx::local("Ada", "2026-01-02T00:00:00Z");
    // "A" does not stand beside the others: it goes in before they are there.
    for (at, letter) in [(0, "a"), (1, "b"), (6, "A")] {
        author
            .insert_text(&ctx, Position::new(BODY, at), letter, FormatPolicy::Inherit)
            .unwrap();
    }
    let sent = sent.borrow();
    assert_eq!(sent.len(), 3);
    let want = author.story_segments(BODY).unwrap();
    for order in [
        &[0, 1, 2][..],
        &[2, 1, 0],
        &[1, 2, 0],
        &[2, 0, 1],
        &[1, 0, 2],
        &[0, 2, 1],
        &[2, 2, 1, 1, 0, 0],
    ] {
        let reader = EditingDoc::new(2);
        reader.apply_update_v1(&before).unwrap();
        for &change in order {
            reader.apply_update_v1(&sent[change]).unwrap();
        }
        assert_eq!(reader.story_segments(BODY).unwrap(), want, "{order:?}");
        assert!(!reader.holds_pending_update(), "{order:?}");
        assert_eq!(
            reader.encode_state_vector_v1(),
            author.encode_state_vector_v1(),
            "{order:?}"
        );
    }
}
