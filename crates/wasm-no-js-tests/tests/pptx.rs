use betteroffice_pptx::{EditCtx, Presentation};

const MOVED: (i64, i64) = (1_111_111, 2_222_222);
const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn move_and_save(presentation: Presentation) -> (usize, (i64, i64)) {
    let snapshot = presentation.snapshot().unwrap();
    let slide = snapshot.slides[0].id.clone();
    let shape = snapshot.slides[0].shapes[0].id.clone();
    presentation
        .move_shape(&EditCtx::local("agent"), &slide, &shape, MOVED.0, MOVED.1)
        .unwrap();
    let saved = presentation.save().unwrap();
    let reopened = Presentation::open(&saved).unwrap();
    let moved = &reopened.snapshot().unwrap().slides[0].shapes[0];
    assert_eq!(moved.id, shape);
    (reopened.slides().len(), (moved.x, moved.y))
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_presentation_opens_edits_and_saves() {
    assert_eq!(
        move_and_save(Presentation::open(FIXTURE).unwrap()),
        (3, MOVED)
    );
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_collaborative_presentation_opens_edits_and_saves() {
    assert_eq!(
        move_and_save(Presentation::open_collaborative(FIXTURE, 7).unwrap()),
        (3, MOVED)
    );
}
