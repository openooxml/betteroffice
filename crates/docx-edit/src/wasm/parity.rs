//! What the package tests compare the TypeScript projection and section plan with. Built only with
//! the `parity` feature, so the published engine does not carry it.

use wasm_bindgen::prelude::*;

use super::{EditSession, js_err, section_plan};
use crate::session::EngineError;

#[wasm_bindgen]
impl EditSession {
    #[doc(hidden)]
    #[wasm_bindgen(skip_typescript)]
    pub fn project_document_json(&self, input_json: &str) -> Result<String, JsValue> {
        self.core
            .engine
            .doc()
            .project_document_json(input_json)
            .map_err(js_err)
    }

    #[doc(hidden)]
    #[wasm_bindgen(skip_typescript)]
    pub fn project_story_json(&self, story_id: &str, input_json: &str) -> Result<String, JsValue> {
        self.core
            .engine
            .doc()
            .project_story_json(story_id, input_json)
            .map_err(js_err)
    }

    #[doc(hidden)]
    #[wasm_bindgen(skip_typescript)]
    pub fn section_save_plan_json(&self, input_json: &str) -> Result<String, JsValue> {
        section_plan::plan_json(input_json)
            .map_err(EngineError::message)
            .map_err(JsValue::from)
    }
}
