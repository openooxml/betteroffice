//! The renderer's answers as Hyperfly messages. `renderer_schemas_are_current` writes what
//! TypeScript loads.

use pptx_edit::DeckSession;
use pptx_edit::messages::Message;
use pptx_render::{HitTestResult, RequestedFontFace};

use crate::{EngineError, Renderer};

mod fingerprints {
    include!("messages/fingerprints.rs");
}

const FACES: Message<Vec<RequestedFontFace>> = Message::new("faces", fingerprints::FACES);
const HIT: Message<Option<HitTestResult>> = Message::new("hit", fingerprints::HIT);

impl Renderer {
    /// [`Renderer::requested_font_faces_json`] as a message: the faces alone.
    pub fn requested_font_faces_message(
        &self,
        session: &DeckSession,
        slide_id: Option<&str>,
    ) -> Result<Vec<u8>, EngineError> {
        FACES.write(&self.requested_font_faces(session, slide_id)?)
    }

    pub fn hit_test_message(&self, x: f32, y: f32) -> Result<Vec<u8>, EngineError> {
        HIT.write(&self.hit_test(x, y))
    }

    pub fn hit_test_slide_message(
        &mut self,
        session: &DeckSession,
        id: &str,
        x: f32,
        y: f32,
    ) -> Result<Vec<u8>, EngineError> {
        HIT.write(&self.hit_test_slide(session, id, x, y)?)
    }
}

#[cfg(test)]
mod tests {
    use super::{FACES, HIT};

    /// `WRITE_PPTX_MESSAGES=1` writes both files anew.
    #[test]
    fn renderer_schemas_are_current() {
        let (rust, json): (Vec<_>, Vec<_>) = [FACES.schema(), HIT.schema()].into_iter().unzip();
        let root = env!("CARGO_MANIFEST_DIR");
        for (path, text) in [
            (
                format!("{root}/src/messages/fingerprints.rs"),
                rust.concat(),
            ),
            (
                format!("{root}/../../packages/pptx/src/wasm/rendererMessages.json"),
                format!("{{{}}}\n", json.join(",")),
            ),
        ] {
            if std::env::var_os("WRITE_PPTX_MESSAGES").is_some() {
                std::fs::write(&path, &text).unwrap();
            }
            assert!(
                std::fs::read_to_string(&path).is_ok_and(|now| now == text),
                "{path} is stale"
            );
        }
    }
}
