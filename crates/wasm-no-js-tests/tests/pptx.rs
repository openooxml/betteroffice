use betteroffice_pptx::{EditCtx, Presentation};

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn move_and_save(presentation: Presentation) -> usize {
    let snapshot = presentation.snapshot().unwrap();
    let slide = snapshot.slides[0].id.clone();
    let shape = snapshot.slides[0].shapes[0].id.clone();
    presentation
        .move_shape(
            &EditCtx::local("agent"),
            &slide,
            &shape,
            1_111_111,
            2_222_222,
        )
        .unwrap();
    let saved = presentation.save().unwrap();
    Presentation::open(&saved).unwrap().slides().len()
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_presentation_opens_edits_and_saves() {
    assert_eq!(move_and_save(Presentation::open(FIXTURE).unwrap()), 3);
}

#[cfg_attr(target_arch = "wasm32", wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(target_arch = "wasm32"), test)]
fn a_collaborative_presentation_opens_edits_and_saves() {
    assert_eq!(
        move_and_save(Presentation::open_collaborative(FIXTURE, 7).unwrap()),
        3
    );
}
