//! The renderer's answers as Hyperfly messages. `renderer_schemas_are_current` writes what
//! TypeScript loads.

use std::collections::BTreeMap;

use hyperfly_core::typed::{Bytes, Encode};
use pptx_edit::engine::deck_message;
use pptx_edit::messages::Message;
use pptx_edit::{DeckSession, ShapeRect};
use pptx_render::{HitTestResult, RequestedFontFace, SurfaceDisplayList};

use crate::renderer::LayoutProfile;
use crate::{EngineError, Renderer};

mod fingerprints {
    include!("messages/fingerprints.rs");
}

const FACES: Message<Vec<RequestedFontFace>> = Message::new("faces", fingerprints::FACES);
const HIT: Message<Option<HitTestResult>> = Message::new("hit", fingerprints::HIT);
const SLIDE: Message<SurfaceDisplayList> = Message::new("slide", fingerprints::SLIDE);
const TIMED: Message<TimedSlide> = Message::new("timed", fingerprints::TIMED);
const KEYED: Message<KeyedDeck> = Message::new("keyed", fingerprints::KEYED);

/// A slide with the times of its making, one of which is that of writing the message `slide`.
#[derive(Encode)]
struct TimedSlide {
    slide: Bytes,
    profile: LayoutProfile,
}

/// The deck as a message `deck`, and the key of each slide's layout by the slide's id.
#[derive(Encode)]
struct KeyedDeck {
    snapshot: Bytes,
    keys: BTreeMap<String, String>,
}

/// A message refuses a number that is not finite. One in a path must not cost the whole slide, so
/// then the paths are written with 0 there; the short numbers see to it themselves.
fn slide_message(slide: &SurfaceDisplayList) -> Result<Vec<u8>, EngineError> {
    SLIDE
        .write(slide)
        .or_else(|_| SLIDE.write(&slide.with_finite_paths()))
}

impl Renderer {
    pub fn layout_slide_message(
        &mut self,
        session: &DeckSession,
        slide_index: u32,
    ) -> Result<Vec<u8>, EngineError> {
        let slide = self.layout_slide_timed(session, slide_index, &mut || 0.0, slide_message)?;
        Ok(slide.0)
    }

    /// [`Renderer::layout_slide_message`] for an export: hit testing keeps the slide it had.
    pub fn export_slide_message(
        &mut self,
        session: &DeckSession,
        slide_index: u32,
    ) -> Result<Vec<u8>, EngineError> {
        self.keeping_last_slide(|renderer| renderer.layout_slide_message(session, slide_index))
    }

    pub fn layout_slide_profiled_message(
        &mut self,
        session: &DeckSession,
        slide_index: u32,
        now: &mut impl FnMut() -> f64,
    ) -> Result<Vec<u8>, EngineError> {
        let (slide, profile) = self.layout_slide_timed(session, slide_index, now, slide_message)?;
        TIMED.write(&TimedSlide {
            slide: Bytes(slide),
            profile,
        })
    }

    pub fn layout_proposal_slide_message(
        &self,
        session: &DeckSession,
        id: &str,
        slide_index: u32,
    ) -> Result<Vec<u8>, EngineError> {
        slide_message(&self.proposal_slide(session, id, slide_index)?)
    }

    pub fn preview_shape_rect_message(
        &self,
        session: &DeckSession,
        slide_id: &str,
        shape_id: &str,
        rect: ShapeRect,
    ) -> Result<Vec<u8>, EngineError> {
        slide_message(&self.shape_rect_preview(session, slide_id, shape_id, rect)?)
    }

    pub fn snapshot_with_layout_keys_message(
        &mut self,
        session: &DeckSession,
    ) -> Result<Vec<u8>, EngineError> {
        let (snapshot, keys) = self.snapshot_with_layout_keys(session)?;
        KEYED.write(&KeyedDeck {
            snapshot: Bytes(deck_message(&snapshot)?),
            keys,
        })
    }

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
    use ooxml_drawingml::GeometryPathCommand;
    use pptx_render::{Primitive, Shadow, ShadowPath, SurfaceDisplayList};

    use super::{FACES, HIT, KEYED, SLIDE, TIMED, slide_message};

    /// A slide with `number` in every place a path may stand.
    fn slide_of(number: f64) -> SurfaceDisplayList {
        let n = number;
        let commands = || {
            vec![
                GeometryPathCommand::Move { x: n, y: n },
                GeometryPathCommand::Line { x: n, y: n },
                GeometryPathCommand::Quad {
                    cpx: n,
                    cpy: n,
                    x: n,
                    y: n,
                },
                GeometryPathCommand::Cubic {
                    cp1x: n,
                    cp1y: n,
                    cp2x: n,
                    cp2y: n,
                    x: n,
                    y: n,
                },
                GeometryPathCommand::Close,
            ]
        };
        let shade = || {
            let mut shadow: Shadow = serde_json::from_str(r##"{"color":"#000000"}"##).unwrap();
            shadow.paths = vec![ShadowPath {
                path: commands(),
                fill: true,
                stroke: None,
            }];
            Some(shadow)
        };
        let drawn = |kind: &str, more: &str| -> Primitive {
            let mut one = serde_json::from_str(&format!(
                r#"{{"kind":"{kind}","objectId":1,"name":"","x":0,"y":0,"w":1,"h":1{more}}}"#
            ))
            .unwrap();
            match &mut one {
                Primitive::Shape {
                    path, clip, shadow, ..
                } => (*path, *clip, *shadow) = (commands(), Some(commands()), shade()),
                Primitive::Image { path, shadow, .. } => {
                    (*path, *shadow) = (Some(commands()), shade());
                }
                Primitive::TextBox { text_shadow, .. } => *text_shadow = shade(),
                _ => {}
            }
            one
        };
        let leaves = || {
            vec![
                drawn("shape", r#","geometry":"rect","path":[]"#),
                drawn("image", ""),
                drawn("textBox", r#","anchor":"top","paragraphs":[]"#),
            ]
        };
        let mut all = leaves();
        for kind in ["chart", "table"] {
            let mut holder = drawn(kind, r#","label":"","primitives":[]"#);
            if let Primitive::Chart { primitives, .. } | Primitive::Table { primitives, .. } =
                &mut holder
            {
                *primitives = leaves();
            }
            all.push(holder);
        }
        let mut slide: SurfaceDisplayList = serde_json::from_str(
            r#"{"contractVersion":2,"width":960,"height":540,"primitives":[]}"#,
        )
        .unwrap();
        slide.primitives = all;
        slide
    }

    #[test]
    fn a_path_number_that_is_not_finite_is_zero_wherever_it_stands() {
        let expected = SLIDE.write(&slide_of(0.0)).unwrap();
        for number in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            let slide = slide_of(number);
            assert!(SLIDE.write(&slide).is_err());
            assert_eq!(slide_message(&slide).unwrap(), expected);
        }
    }

    /// `WRITE_PPTX_MESSAGES=1` writes both files anew.
    #[test]
    fn renderer_schemas_are_current() {
        let (rust, json): (Vec<_>, Vec<_>) = [
            FACES.schema(),
            HIT.schema(),
            SLIDE.schema(),
            TIMED.schema(),
            KEYED.schema(),
        ]
        .into_iter()
        .unzip();
        let anew = std::env::var_os("WRITE_PPTX_MESSAGES").is_some();
        for (name, current) in [
            ("FACES", FACES.is_current()),
            ("HIT", HIT.is_current()),
            ("SLIDE", SLIDE.is_current()),
            ("TIMED", TIMED.is_current()),
            ("KEYED", KEYED.is_current()),
        ] {
            assert!(
                anew || current,
                "{name} carries another message's fingerprint"
            );
        }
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
            if anew {
                std::fs::write(&path, &text).unwrap();
            }
            assert!(
                std::fs::read_to_string(&path).is_ok_and(|now| now == text),
                "{path} is stale"
            );
        }
    }
}
