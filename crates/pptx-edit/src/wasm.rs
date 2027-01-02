use wasm_bindgen::prelude::*;

use crate::DeckSession;
use crate::engine::{self, EngineError};

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_namespace = performance, js_name = now)]
    fn performance_now() -> f64;
}

#[wasm_bindgen]
pub struct PptxDocument {
    inner: engine::Document,
}

const HOST: engine::Host = engine::Host {
    entropy: js_entropy,
    timer_ms: performance_now,
};

#[wasm_bindgen]
impl PptxDocument {
    #[doc(hidden)]
    #[wasm_bindgen(js_name = openReplayBaseline)]
    pub fn open_replay_baseline(
        source: &[u8],
        client_id: Option<f64>,
        initial_update: Option<Vec<u8>>,
    ) -> Result<PptxDocument, JsValue> {
        engine::Document::open_replay_baseline(source, client_id, initial_update, HOST)
            .map(|inner| Self { inner })
            .map_err(to_js)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = peerHydrationJson)]
    pub fn peer_hydration_json(&self, fonts_json: &str) -> Result<String, JsValue> {
        self.inner.peer_hydration_json(fonts_json).map_err(to_js)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = openPeerDeckJson)]
    pub fn open_peer_deck_json(
        source: &[u8],
        identity_json: &str,
        initial_update: Option<Vec<u8>>,
    ) -> Result<PptxDocument, JsValue> {
        engine::Document::open_peer_deck_json(source, identity_json, initial_update, HOST)
            .map(|inner| Self { inner })
            .map_err(to_js)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = registerPeerFontsJson)]
    pub fn register_peer_fonts_json(&self, fonts_json: &str) -> Result<(), JsValue> {
        self.inner
            .register_peer_fonts_json(fonts_json)
            .map_err(to_js)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = adoptPeerIdentity)]
    pub fn adopt_peer_identity(&self) -> Result<(), JsValue> {
        self.inner.adopt_peer_identity().map_err(to_js)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = replayJson)]
    pub fn replay_json(&self, envelope: &str) -> Result<String, JsValue> {
        self.inner.replay_json(envelope).map_err(to_js)
    }

    #[wasm_bindgen(js_name = proposeJson)]
    pub fn propose_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.propose_json(args).map_err(to_js)
    }

    #[wasm_bindgen(js_name = validateProposalJson)]
    pub fn validate_proposal_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.validate_proposal_json(args).map_err(to_js)
    }

    #[wasm_bindgen(js_name = listProposalsJson)]
    pub fn list_proposals_json(&self) -> Result<String, JsValue> {
        self.inner.list_proposals_json().map_err(to_js)
    }

    #[wasm_bindgen(js_name = proposalSlideStripJson)]
    pub fn proposal_slide_strip_json(&self, id: &str) -> Result<String, JsValue> {
        self.inner.proposal_slide_strip_json(id).map_err(to_js)
    }

    #[wasm_bindgen(js_name = previewProposalJson)]
    pub fn preview_proposal_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.preview_proposal_json(args).map_err(to_js)
    }

    #[wasm_bindgen(js_name = acceptProposalJson)]
    pub fn accept_proposal_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.accept_proposal_json(args).map_err(to_js)
    }

    #[wasm_bindgen(js_name = rejectProposalJson)]
    pub fn reject_proposal_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.reject_proposal_json(args).map_err(to_js)
    }

    /// Opens a session that can exchange updates. It is not marked collaborative until
    /// `setCollaborative` is called.
    #[wasm_bindgen(js_name = openCollaborative)]
    pub fn open_collaborative(bytes: &[u8], client_id: f64) -> Result<PptxDocument, JsValue> {
        engine::Document::open_collaborative(bytes, client_id, HOST)
            .map(|inner| Self { inner })
            .map_err(to_js)
    }

    /// `source` is the file the update was seeded from; when it matches the
    /// recorded fingerprint the session keeps its part bytes and can save, and
    /// failing to reattach it throws.
    /// Any other bytes fall back to the bare update session, whose `saveBytes`
    /// fails — joining a room must not depend on carrying the right file.
    #[wasm_bindgen(js_name = openCollaborativeFromUpdate)]
    pub fn open_collaborative_from_update(
        update: &[u8],
        client_id: f64,
        source: Option<Vec<u8>>,
    ) -> Result<PptxDocument, JsValue> {
        engine::Document::open_collaborative_from_update(update, client_id, source, HOST)
            .map(|inner| Self { inner })
            .map_err(to_js)
    }

    #[wasm_bindgen(getter, js_name = clientId)]
    pub fn client_id(&self) -> f64 {
        self.inner.client_id()
    }

    /// The deck as a Hyperfly message.
    #[cfg(feature = "messages")]
    #[wasm_bindgen(js_name = snapshotMessage)]
    pub fn snapshot_message(&self) -> Result<Vec<u8>, JsValue> {
        self.inner.snapshot_message().map_err(to_js)
    }

    /// The deck with only this slide and without unsaved picture texts.
    #[cfg(feature = "messages")]
    #[doc(hidden)]
    #[wasm_bindgen(js_name = slideSnapshotMessage)]
    pub fn slide_snapshot_message(&self, slide_id: &str) -> Result<Vec<u8>, JsValue> {
        self.inner.slide_snapshot_message(slide_id).map_err(to_js)
    }

    /// The deck as a change to the one this was asked for last.
    #[cfg(feature = "messages")]
    #[doc(hidden)]
    #[wasm_bindgen(js_name = changeMessage)]
    pub fn change_message(&self) -> Result<Vec<u8>, JsValue> {
        self.inner.change_message().map_err(to_js)
    }

    #[cfg(feature = "messages")]
    #[wasm_bindgen(js_name = sessionMetadataMessage)]
    pub fn session_metadata_message(&self) -> Result<Vec<u8>, JsValue> {
        self.inner.session_metadata_message().map_err(to_js)
    }

    // Version-checked host edits. Requests and results are JSON; policy outcomes come back as
    // `{"ok":true,...}` or `{"ok":false,"version","failure":{"code","message","stepIndex"?,
    // "conflictingStepIndex"?,"target"?}}`, while malformed requests throw.

    /// The session-scoped version token of the committed deck state.
    #[wasm_bindgen(js_name = documentVersion)]
    pub fn document_version(&self) -> String {
        self.inner.document_version()
    }

    /// `{"slideIds"?}` -> `{"ok":true,"version","slides","stories"}`.
    #[wasm_bindgen(js_name = readContentJson)]
    pub fn read_content_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner.read_content_json(request).map_err(to_js)
    }

    #[wasm_bindgen(js_name = readCommandContentJson)]
    pub fn read_command_content_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner.read_command_content_json(request).map_err(to_js)
    }

    /// `{"text","within"?,"limit"?}` -> `{"ok":true,"version","matches","truncated"}`.
    #[wasm_bindgen(js_name = findTextJson)]
    pub fn find_text_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner.find_text_json(request).map_err(to_js)
    }

    /// Runs every check of `applyEditsJson`, staging included, without changing anything:
    /// `{"ok":true,"baseVersion","wouldApply","previews"}`.
    #[wasm_bindgen(js_name = validateEditsJson)]
    pub fn validate_edits_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner.validate_edits_json(request).map_err(to_js)
    }

    /// Applies a batch all-or-nothing: `{"ok":true,"baseVersion","version","applied","source",
    /// "changedSlides","changedStories","receipts"}`.
    #[wasm_bindgen(js_name = applyEditsJson)]
    pub fn apply_edits_json(&self, request: &str) -> Result<String, JsValue> {
        self.inner.apply_edits_json(request).map_err(to_js)
    }

    /// Structured export of the committed deck: `{"includeHiddenSlides"?,"includeHiddenShapes"?,
    /// "includeNotes"?,"includeComments"?,"includeFormatting"?,"maxBlocks"?,"maxBytes"?}` ->
    /// `{"ok":true,"version","content"}` or `{"ok":false,"version","failure"}`. Nothing changes.
    #[wasm_bindgen(js_name = exportStructuredJson)]
    pub fn export_structured_json(&self, options: &str) -> Result<String, JsValue> {
        self.inner.export_structured_json(options).map_err(to_js)
    }

    /// Markdown export of the committed deck with `maxBytes` applied to the Markdown text.
    /// `{"ok":true,"version","content":{"markdown","anchors","diagnostics","truncated"}}`.
    #[wasm_bindgen(js_name = exportMarkdownJson)]
    pub fn export_markdown_json_with_options(
        &self,
        options: &str,
        markdown_options: Option<String>,
    ) -> Result<String, JsValue> {
        let markdown_options = markdown_options.as_deref().unwrap_or("{}");
        self.inner
            .export_markdown_json_with_options(options, markdown_options)
            .map_err(to_js)
    }

    #[wasm_bindgen(js_name = searchTextJson)]
    pub fn search_text_json(&self, args: &str) -> Result<String, JsValue> {
        self.inner.search_text_json(args).map_err(to_js)
    }

    /// The position of a caret as text; later edits, undo and remote updates move it.
    #[wasm_bindgen(js_name = anchorCaret)]
    pub fn anchor_caret(&self, story_id: &str, index: u32) -> Result<String, JsValue> {
        self.inner.anchor_caret(story_id, index).map_err(to_js)
    }

    /// The offset of a position from `anchorCaret`, or nothing once its story is gone.
    #[wasm_bindgen(js_name = resolveCaret)]
    pub fn resolve_caret(&self, story_id: &str, position: &str) -> Result<Option<u32>, JsValue> {
        self.inner.resolve_caret(story_id, position).map_err(to_js)
    }

    /// The first and the last unit of a range and the state it was made in, or `seen` for a range
    /// that is anchored anew.
    #[wasm_bindgen(js_name = anchorRange)]
    pub fn anchor_range(
        &self,
        story_id: &str,
        from: u32,
        to: u32,
        seen: Option<String>,
    ) -> Result<Vec<String>, JsValue> {
        self.inner
            .anchor_range(story_id, from, to, seen)
            .map(Vec::from)
            .map_err(to_js)
    }

    /// Where a range from `anchorRange` stands. Its ends meet where nothing of it is left. `within`
    /// is the range between the two places it was made from, as they stand now.
    #[wasm_bindgen(js_name = resolveRange)]
    pub fn resolve_range(
        &self,
        story_id: &str,
        first: &str,
        last: &str,
        seen: &str,
        within: Option<Vec<u32>>,
    ) -> Result<Option<Vec<u32>>, JsValue> {
        let within = within.and_then(|ends| Some((*ends.first()?, *ends.get(1)?)));
        self.inner
            .resolve_range(story_id, [first, last], seen, within)
            .map(|range| range.map(|(from, to)| vec![from, to]))
            .map_err(to_js)
    }

    /// The units of a story by their ids, as client, clock and length of each run.
    #[wasm_bindgen(js_name = anchorUnits)]
    pub fn anchor_units(&self, story_id: &str) -> Result<Option<Vec<f64>>, JsValue> {
        let flat = |(client, clock, length)| [client as f64, f64::from(clock), f64::from(length)];
        self.inner
            .anchor_units(story_id, 0)
            .map(|runs| runs.map(|runs| runs.into_iter().flat_map(flat).collect()))
            .map_err(to_js)
    }

    /// The offset of each of these units, and -1 for one that is gone.
    #[wasm_bindgen(js_name = resolveUnits)]
    pub fn resolve_units(&self, story_id: &str, units: &[f64], places: &[f64]) -> Vec<f64> {
        let (runs, _) = units.as_chunks::<3>();
        let runs: Vec<_> = runs
            .iter()
            .map(|&[client, clock, length]| (client as u64, clock as u32, length as u32))
            .collect();
        let places = places
            .iter()
            .map(|place| (*place >= 0.0).then_some(*place as u32));
        let found = self.inner.resolve_units(story_id, &runs, places);
        found
            .into_iter()
            .map(|place| place.map_or(-1.0, f64::from))
            .collect()
    }

    #[wasm_bindgen(js_name = mediaBytes)]
    pub fn media_bytes(&self, part_path: &str) -> Result<Vec<u8>, JsValue> {
        self.inner.media_bytes(part_path).map_err(to_js)
    }

    #[wasm_bindgen(js_name = metafileSvg)]
    pub fn metafile_svg(&self, part_path: &str) -> Option<Vec<u8>> {
        self.session()
            .metafile_svg(part_path)
            .map(|svg| svg.to_vec())
    }

    /// Serializes the deck back to `.pptx` bytes, edits included.
    #[wasm_bindgen(js_name = saveBytes)]
    pub fn save_bytes(&self) -> Result<Vec<u8>, JsValue> {
        self.inner.save_bytes().map_err(to_js)
    }

    #[wasm_bindgen(js_name = encodeStateVector)]
    pub fn encode_state_vector(&self) -> Vec<u8> {
        self.inner.encode_state_vector()
    }

    #[wasm_bindgen(js_name = encodeStateAsUpdate)]
    pub fn encode_state_as_update(&self) -> Vec<u8> {
        self.inner.encode_state_as_update()
    }

    #[wasm_bindgen(js_name = encodeDiff)]
    pub fn encode_diff(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>, JsValue> {
        self.inner.encode_diff(remote_state_vector).map_err(to_js)
    }

    #[wasm_bindgen(js_name = setCollaborative)]
    pub fn set_collaborative(&self) -> Result<(), JsValue> {
        self.inner.set_collaborative().map_err(to_js)
    }

    /// Applies a colleague's update and answers with the deck after it as a Hyperfly message.
    #[cfg(feature = "messages")]
    #[wasm_bindgen(js_name = applyUpdateMessage)]
    pub fn apply_update_message(&self, update: &[u8]) -> Result<Vec<u8>, JsValue> {
        self.inner.apply_update_message(update).map_err(to_js)
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = applyUpdates, skip_typescript)]
    pub fn apply_updates(&self, updates: &[u8], lengths: &[u32]) -> Result<(), JsValue> {
        self.inner.apply_updates(updates, lengths).map_err(to_js)
    }

    #[wasm_bindgen(js_name = startUpdateObservation)]
    pub fn start_update_observation(&mut self) -> Result<(), JsValue> {
        self.inner.start_update_observation().map_err(to_js)
    }

    #[wasm_bindgen(js_name = clearUpdateObservation)]
    pub fn clear_update_observation(&mut self) {
        self.inner.clear_update_observation()
    }

    #[wasm_bindgen(js_name = drainUpdateEvent)]
    pub fn drain_update_event(&self) -> Vec<u8> {
        self.inner.drain_update_event()
    }

    /// Runs the command of a Hyperfly message and answers with its receipt as another.
    #[cfg(feature = "messages")]
    #[wasm_bindgen(js_name = commandMessage)]
    pub fn command_message(
        &self,
        message: &[u8],
        profiled: Option<bool>,
    ) -> Result<Vec<u8>, JsValue> {
        self.inner
            .command_message(message, profiled.unwrap_or_default())
            .map_err(to_js)
    }

    #[wasm_bindgen(js_name = undoCaptureMode)]
    pub fn undo_capture_mode(&self) -> String {
        self.inner.undo_capture_mode()
    }

    #[wasm_bindgen(js_name = setUndoCaptureMode)]
    pub fn set_undo_capture_mode(&self, mode: &str) -> Result<(), JsValue> {
        self.inner.set_undo_capture_mode(mode).map_err(to_js)
    }

    #[wasm_bindgen(js_name = addUndoBoundary)]
    pub fn add_undo_boundary(&self) {
        self.inner.add_undo_boundary()
    }

    #[wasm_bindgen(js_name = canUndo)]
    pub fn can_undo(&self) -> bool {
        self.inner.can_undo()
    }

    #[wasm_bindgen(js_name = canRedo)]
    pub fn can_redo(&self) -> bool {
        self.inner.can_redo()
    }

    pub fn version() -> String {
        engine::version().to_owned()
    }
}

impl PptxDocument {
    pub fn export_markdown_json(&self, options: &str) -> Result<String, JsValue> {
        self.inner.export_markdown_json(options).map_err(to_js)
    }

    pub fn session(&self) -> &DeckSession {
        self.inner.session()
    }
}

/// The JS value an engine error throws as, typed by its kind.
pub fn to_js(error: EngineError) -> JsValue {
    match error.kind {
        engine::ErrorKind::Message => JsValue::from_str(&error.message),
        engine::ErrorKind::Peer { code } => {
            let exception = js_sys::Error::new(&error.message);
            exception.set_name("PresentationPeerError");
            let _ = js_sys::Reflect::set(
                exception.as_ref(),
                &JsValue::from_str("code"),
                &JsValue::from_str(&code),
            );
            exception.into()
        }
        engine::ErrorKind::Decode => {
            let exception = js_sys::Error::new(&error.message);
            exception.set_name("PptxEditDecodeError");
            exception.into()
        }
        engine::ErrorKind::ResourceLimit => {
            let exception = js_sys::Error::new(&error.message);
            exception.set_name("PptxResourceLimitError");
            exception.into()
        }
    }
}

/// Host randomness for version nonces; the wasm target has no ambient entropy source.
fn js_entropy() -> u64 {
    #[cfg(target_arch = "wasm32")]
    {
        ((js_sys::Math::random() * 9_007_199_254_740_992.0) as u64)
            ^ (js_sys::Date::now() as u64).rotate_left(21)
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        0
    }
}
