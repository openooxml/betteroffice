use std::cell::RefCell;
use std::collections::{BTreeMap, VecDeque};
use std::rc::Rc;
use std::sync::Arc;

use ooxml_opc::PackageBytes;
use serde_json::{Value, json};

use super::{EditSessionCore, EngineError, EngineResult, UpdateEventObserver};
use crate::engine::RelayoutTrigger;
use crate::presence::apply_update_with_typing_inference;
use crate::{EditingDoc, SeedParagraph};

fn seed_paragraph(value: &Value) -> (String, String, String) {
    let text = value
        .get("text")
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_owned();
    let p_style = value
        .get("pStyle")
        .and_then(Value::as_str)
        .unwrap_or("Normal")
        .to_owned();
    let alignment = value
        .get("alignment")
        .and_then(Value::as_str)
        .unwrap_or("left")
        .to_owned();
    (text, p_style, alignment)
}

impl EditSessionCore {
    /// Hydrates from a yrs v1 update. The first load after an unseeded open retains prior
    /// comment writes and marks loaded fields differing from seed placeholders as authored.
    pub fn load(&self, update: &[u8]) -> EngineResult<()> {
        let session_id = self.engine.doc().session_id();
        let written = self.awaiting_comment_baseline.get().then(|| {
            self.engine
                .doc()
                .source_metadata()
                .map(|source| source.read().comment_writes.snapshot())
                .unwrap_or_default()
        });
        self.engine
            .doc()
            .load_state_v1(update)
            .map_err(EngineError::message)?;
        self.engine.doc().continue_ids_from_state();
        if self.engine.doc().session_id() != session_id {
            self.engine.set_relayout_trigger(RelayoutTrigger::Open);
        }
        if let Some(written) = written {
            self.engine.doc().rebase_loaded_comment_writes(written);
            self.engine.doc().note_headers_when_filled();
            self.awaiting_comment_baseline.set(false);
        }
        self.engine.doc().rotate_version(self.host.entropy());
        Ok(())
    }

    pub fn encode_peer_metadata(&self) -> EngineResult<Vec<u8>> {
        self.engine
            .doc()
            .encode_peer_metadata()
            .map_err(EngineError::from)
    }

    pub fn bootstrap_peer(
        &self,
        state: &[u8],
        metadata: &[u8],
        source: Option<Vec<u8>>,
    ) -> EngineResult<()> {
        self.bootstrap_peer_inner(state, metadata, source, None)
    }

    #[doc(hidden)]
    pub fn bootstrap_peer_with_provenance(
        &self,
        state: &[u8],
        metadata: &[u8],
        source: Option<Vec<u8>>,
        sidecar: &[u8],
    ) -> EngineResult<()> {
        self.bootstrap_peer_inner(state, metadata, source, Some(sidecar))
    }

    fn bootstrap_peer_inner(
        &self,
        state: &[u8],
        metadata: &[u8],
        source: Option<Vec<u8>>,
        sidecar: Option<&[u8]>,
    ) -> EngineResult<()> {
        self.on_stack(|| {
            let source = source.map(PackageBytes::from);
            let bootstrap = self
                .engine
                .doc()
                .prepare_peer_bootstrap(state, metadata, source)
                .map_err(EngineError::from)?;
            let retained = self
                .engine
                .doc()
                .install_peer_bootstrap(bootstrap, self.host.entropy())
                .map_err(EngineError::from)?;
            self.docx_source.replace(Some(retained.source));
            self.parse_limits
                .replace(docx_parse::ParseLimits::default());
            self.paragraph_styles.replace(None);
            self.docx_digest.replace(Some(retained.digest));
            self.awaiting_comment_baseline.set(true);
            self.engine.set_partial_document(false);
            self.engine.set_relayout_trigger(RelayoutTrigger::Open);
            self.engine.doc().rotate_version(self.host.entropy());
            if let Some(sidecar) = sidecar {
                let doc = self.engine.doc();
                doc.with_retained_deleted(|| self.load(state))?;
                doc.install_bootstrap_provenance(state, sidecar);
                Ok(())
            } else {
                self.load(state)
            }
        })
    }

    /// Starts a new opening of the document; see [`EditingDoc::begin_opening`].
    pub fn begin_opening(&self, generation: Option<String>) {
        self.engine.doc().begin_opening(generation.as_deref());
        self.engine.set_relayout_trigger(RelayoutTrigger::Open);
    }

    /// Declares header/footer alias groups before host-side seeding.
    pub fn set_header_footer_aliases(&self, json: &str) -> EngineResult<()> {
        self.engine
            .doc()
            .set_header_footer_aliases(json)
            .map_err(EngineError::message)
    }

    /// Returns active alias-to-canonical relationship ids as a JSON object.
    pub fn header_footer_aliases_json(&self) -> String {
        let aliases: BTreeMap<_, _> = self
            .engine
            .doc()
            .header_footer_aliases()
            .into_iter()
            .collect();
        serde_json::to_string(&aliases).expect("header/footer aliases serialize")
    }

    /// Seeds document-wide layout metadata.
    pub fn seed_opaque_sequences(&self, names_json: &str) -> EngineResult<()> {
        let invalid = || EngineError::message("invalid document seed metadata");
        let mut input: Value = serde_json::from_str(names_json).map_err(EngineError::message)?;
        let document_metadata = input.is_object();
        let (names, spacing, styles) = if let Some(fields) = input.as_object_mut() {
            let names = fields
                .remove(crate::seed::OPAQUE_SEQUENCES)
                .ok_or_else(invalid)?;
            let spacing = fields.remove(crate::seed::CELL_EDGE_CONTEXTUAL_SPACING);
            let styles = fields.remove(crate::shape_styles::SHAPE_STYLES);
            if !fields.is_empty() {
                return Err(invalid());
            }
            (names, spacing, styles)
        } else {
            (input, None, None)
        };
        let names: Vec<String> = serde_json::from_value(names).map_err(EngineError::message)?;
        let spacing = if let Some(value) = &spacing {
            let (Some(id), Some(inherited)) = (
                value.get("styleId").and_then(Value::as_str),
                value.get("inherited").and_then(Value::as_bool),
            ) else {
                return Err(invalid());
            };
            if id.is_empty() || value.as_object().is_none_or(|map| map.len() != 2) {
                return Err(invalid());
            }
            Some((id, inherited))
        } else {
            None
        };
        self.on_stack(|| {
            let doc = self.engine.doc();
            crate::seed::seed_opaque_sequences(doc, &names, None);
            if document_metadata {
                crate::seed::seed_cell_edge_spacing(doc, spacing);
                let styles = styles
                    .map(|styles| crate::StyleResolver::new(Some(&styles)).for_shape_styles());
                crate::shape_styles::seed(doc, styles.as_ref());
            }
        });
        Ok(())
    }

    /// Whether [`EditSessionCore::open_docx`] seeds images as `media:{n}` tokens,
    /// which only a replica opened from the same package resolves, instead of
    /// `data:` URLs. Off by default.
    pub fn set_media_tokens(&self, enabled: bool) {
        self.media_tokens.set(enabled);
    }

    /// The exact name of the localized Normal style whose font size this
    /// session's documents take over; an empty one turns that off. Set it
    /// before opening.
    pub fn set_localized_normal_name(&self, name: &str) {
        self.localized_normal.replace(Some(name.to_owned()));
    }

    /// The digests mapping the `data:` URLs this replica seeded to
    /// `media:{n}` tokens, for [`EditSessionCore::load_media_sources`]; empty
    /// when it seeded none.
    pub fn media_sources_json(&self) -> String {
        let sources = self.engine.doc().media_sources();
        if sources.is_empty() {
            String::new()
        } else {
            sources.to_json()
        }
    }

    /// Adds to this replica's media sources every part of its own media table
    /// they lack, so it resolves the `data:` URLs seeding wrote whether or not
    /// it was seeded itself; `false` when nothing was added or it has no table.
    pub fn rebuild_media_sources(&self) -> bool {
        let doc = self.engine.doc();
        let Some(table) = doc.media_table() else {
            return false;
        };
        let current = doc.media_sources();
        let rebuilt = crate::media::sources_from_table(&current, &table);
        if rebuilt == current {
            return false;
        }
        doc.set_media_sources(rebuilt);
        true
    }

    /// Lays this replica's `data:` image sources out as the `media:{n}` tokens
    /// another replica seeded them from.
    pub fn load_media_sources(&self, json: &str) -> EngineResult<()> {
        let sources = if json.is_empty() {
            crate::media::MediaSources::default()
        } else {
            crate::media::MediaSources::from_json(json)
                .map_err(|error| EngineError::message(&error))?
        };
        self.engine.doc().set_media_sources(sources);
        Ok(())
    }

    /// The separator notes for another replica; empty when the package has none.
    pub fn note_separators_state(&self) -> EngineResult<Vec<u8>> {
        self.engine
            .doc()
            .note_separator_state()
            .map(|state| state.map_or_else(Vec::new, |state| state.to_vec()))
            .map_err(|error| EngineError::message(&error))
    }

    /// Loads separator notes from a yrs v1 update; empty clears them.
    pub fn load_note_separators(&self, state: &[u8]) -> EngineResult<()> {
        if self.engine.doc().has_note_separator_state(state) {
            return Ok(());
        }
        let state = if state.is_empty() {
            None
        } else {
            EditingDoc::new(1)
                .load_state_v1(state)
                .map_err(|error| EngineError::message(error.to_string()))?;
            Some(Arc::from(state))
        };
        self.engine.doc().set_note_separator_state(state);
        Ok(())
    }

    /// Marks whether the session's document is part of a package, as a
    /// replica of a preview is: its layouts render NUMPAGES empty.
    pub fn set_partial_document(&self, partial: bool) {
        self.engine.set_partial_document(partial);
    }

    /// Re-parses the DOCX bytes retained by the last
    /// [`EditSessionCore::open_docx`] and returns the COMPLETE package envelope as
    /// JSON, or `None` when no DOCX has been opened. Unlike `open_docx` this
    /// keeps every part; it reflects the source file, not later edits.
    pub fn materialize_docx(&self) -> EngineResult<Option<String>> {
        self.on_stack(|| {
            let source = self.docx_source.borrow();
            let Some(source) = source.as_ref() else {
                return Ok(None);
            };
            let digest = self
                .docx_digest
                .borrow()
                .clone()
                .unwrap_or_else(|| crate::seed::package_digest(source));
            let read = || {
                crate::seed::parse_docx_package_with_digest_and_limits(
                    source,
                    digest,
                    &self.parse_limits.borrow(),
                )
            };
            let (envelope, _) = self.engine.doc().as_opened(read)?;
            let json = serde_json::to_string(&envelope).map_err(EngineError::message)?;
            Ok(Some(json))
        })
    }

    /// [`EditingDoc::save_docx_with_options`] for this session's document.
    pub fn save_docx(
        &self,
        options: &crate::save::session::SessionSaveOptions,
    ) -> Result<crate::save::session::SessionSave, crate::save::session::SessionSaveError> {
        self.on_stack(|| self.engine.doc().save_docx_with_options(options))
    }

    /// The bytes a `media:{n}` image source displays, as the part's
    /// [`EditSessionCore::media_type`]; `undefined` for any other source or a
    /// part that cannot be read.
    pub fn media_bytes(&self, token: &str) -> Option<Vec<u8>> {
        let media = self.engine.doc().media_table()?;
        let index = docx_parse::media::media_token_index(token)?;
        media.bytes(index).ok().map(std::borrow::Cow::into_owned)
    }

    /// The bytes a raster backend draws a `media:{n}` source from: an EMF or
    /// WMF part itself rather than its SVG display copy.
    #[doc(hidden)]
    #[cfg(not(target_arch = "wasm32"))]
    pub fn media_raster_bytes(&self, token: &str) -> Option<Vec<u8>> {
        let media = self.engine.doc().media_table()?;
        let index = docx_parse::media::media_token_index(token)?;
        media
            .raster_bytes(index)
            .ok()
            .map(std::borrow::Cow::into_owned)
    }

    /// The media type of [`EditSessionCore::media_bytes`].
    pub fn media_type(&self, token: &str) -> Option<String> {
        let media = self.engine.doc().media_table()?;
        media
            .mime_type(docx_parse::media::media_token_index(token)?)
            .map(str::to_owned)
    }

    /// The `data:` URL a `media:{n}` image source stands for.
    pub fn media_data_url(&self, token: &str) -> Option<String> {
        self.engine.doc().media_table()?.resolve(token)
    }

    /// Seeds stories from JSON:
    /// `[{"storyId","paragraphs":[{"text","pStyle"?,"alignment"?}, …]}, …]`.
    /// `pStyle` defaults to `"Normal"` and `alignment` to `"left"`; paragraph
    /// text must not contain paragraph breaks. Receipt:
    /// `{storyId: [paraId, …]}` with each story's paragraphs in document
    /// order. Errors when a story entry has no `storyId`, no `paragraphs`
    /// array, or an empty one, and when a story id already exists. Seeding a
    /// document that has no opening yet starts one; see
    /// [`EditingDoc::begin_opening`].
    pub fn load_json(&self, stories_json: &str) -> EngineResult<String> {
        self.on_stack(|| {
            let value: Value = serde_json::from_str(stories_json).map_err(EngineError::message)?;
            let entries = value
                .as_array()
                .ok_or_else(|| EngineError::message("load_json expects an array of stories"))?;
            for story_id in entries
                .iter()
                .filter_map(|entry| entry.get("storyId").and_then(Value::as_str))
            {
                self.engine.doc().refuse_cell_write(story_id)?;
            }
            let mut receipt = serde_json::Map::new();
            for entry in entries {
                let story_id = entry
                    .get("storyId")
                    .and_then(Value::as_str)
                    .ok_or_else(|| {
                        EngineError::message("a story entry requires a string \"storyId\"")
                    })?;
                let paragraphs = entry
                    .get("paragraphs")
                    .and_then(Value::as_array)
                    .ok_or_else(|| {
                        EngineError::message("a story entry requires a \"paragraphs\" array")
                    })?;
                if paragraphs.is_empty() {
                    return Err(EngineError::message(format!(
                        "story {story_id:?} requires at least one paragraph"
                    )));
                }

                let seed_paragraphs: Vec<SeedParagraph> = paragraphs
                    .iter()
                    .map(|paragraph| {
                        let (text, p_style, alignment) = seed_paragraph(paragraph);
                        SeedParagraph {
                            text,
                            p_style,
                            alignment,
                        }
                    })
                    .collect();
                let para_ids: Vec<Value> = self
                    .engine
                    .doc()
                    .seed_story(story_id, &seed_paragraphs)
                    .map_err(EngineError::message)?
                    .into_iter()
                    .map(Value::String)
                    .collect();
                receipt.insert(story_id.to_owned(), Value::Array(para_ids));
                self.awaiting_comment_baseline.set(false);
            }
            if !self.engine.doc().has_opening() {
                self.engine.doc().begin_opening(None);
            }
            self.engine.set_relayout_trigger(RelayoutTrigger::Open);
            serde_json::to_string(&Value::Object(receipt)).map_err(EngineError::message)
        })
    }

    /// The full document state as one yrs v1 update. Hand it to
    /// [`EditSessionCore::load`] on a fresh replica to reproduce this document.
    pub fn encode_state(&self) -> Vec<u8> {
        self.engine.doc().continue_ids_from_state();
        self.engine.doc().encode_state_as_update_v1()
    }

    #[doc(hidden)]
    pub fn encode_edit_provenance_for_transfer(
        &self,
        bytes: &[u8],
        base: Option<&[u8]>,
    ) -> Vec<u8> {
        self.engine
            .doc()
            .encode_edit_provenance_for_transfer(bytes, base)
    }

    /// This replica's yrs v1 state vector — what a peer sends so
    /// [`EditSessionCore::encode_diff`] can compute the update it is missing.
    pub fn encode_state_vector(&self) -> Vec<u8> {
        self.engine.doc().encode_state_vector_v1()
    }

    /// Whether a remote update is waiting on one that has not arrived yet.
    pub fn has_pending_update(&self) -> bool {
        self.engine.doc().holds_pending_update()
    }

    /// The yrs v1 update carrying everything this replica has that the peer
    /// described by `remote_state_vector` does not. Errors on a malformed
    /// state vector.
    pub fn encode_diff(&self, remote_state_vector: &[u8]) -> EngineResult<Vec<u8>> {
        self.engine
            .doc()
            .encode_diff_v1(remote_state_vector)
            .map_err(EngineError::message)
    }

    /// [`EditSessionCore::encode_diff`] as ordered updates for a sync that must
    /// travel in bounded frames: the whole diff when it fits
    /// `max_chunk_bytes`, otherwise causally ordered struct updates followed
    /// by the delete set alone. Each fits the limit except one that carries a
    /// single larger struct. Errors on a malformed state vector or a zero
    /// limit.
    pub fn encode_diff_chunks(
        &self,
        remote_state_vector: &[u8],
        max_chunk_bytes: u32,
    ) -> EngineResult<Vec<Vec<u8>>> {
        self.engine
            .doc()
            .encode_diff_chunks_v1(remote_state_vector, max_chunk_bytes as usize)
            .map_err(EngineError::message)
    }

    /// Applies a remote or incremental yrs v1 update. It commits without a
    /// local origin, so this replica's undo manager never claims it. Errors on
    /// a malformed update.
    pub fn apply_update(&self, update: &[u8]) -> EngineResult<()> {
        self.merge_remote(|| {
            self.engine
                .doc()
                .apply_update_v1(update)
                .map_err(EngineError::message)
        })
    }

    pub fn apply_update_chunks(&self, chunks: &[Vec<u8>]) -> EngineResult<()> {
        self.merge_remote(|| {
            self.engine
                .doc()
                .apply_update_chunks_v1(chunks)
                .map_err(EngineError::message)
        })
    }

    /// [`EditSessionCore::apply_update`] plus an inference about where the peer
    /// that authored it is typing, for caret presence. Returns
    /// `{"clientId","story","paraId","endOffset"}` for the end of that peer's
    /// last text insertion, or `"null"` when the update carries work from more
    /// than one client, ends in a non-text insertion, or inserts nothing.
    /// Errors on a malformed update.
    pub fn apply_update_with_inference(&self, update: &[u8]) -> EngineResult<String> {
        let inference = self.merge_remote(|| {
            apply_update_with_typing_inference(self.engine.doc(), update)
                .map_err(EngineError::message)
        })?;
        serde_json::to_string(&inference.map(|inference| {
            json!({
                "clientId": inference.client_id,
                "story": inference.story,
                "paraId": inference.para_id,
                "endOffset": inference.end_offset,
            })
        }))
        .map_err(EngineError::message)
    }

    /// Applies an update produced by this document's dedicated local worker.
    /// The local origin lets the main replica's UndoManager retain ownership of
    /// the edit; remote/collaboration updates must use `apply_update` instead.
    pub fn apply_local_update(&self, update: &[u8]) -> EngineResult<()> {
        self.forget_emptied();
        self.engine
            .doc()
            .apply_local_update_v1(update)
            .map_err(EngineError::message)
    }

    #[doc(hidden)]
    pub fn apply_local_update_with_provenance(
        &self,
        update: &[u8],
        sidecar: &[u8],
    ) -> EngineResult<()> {
        self.forget_emptied();
        self.engine
            .doc()
            .apply_local_update_with_provenance(update, sidecar)
            .map_err(EngineError::message)
    }

    /// Applies an update another replica of this document committed for a host batch.
    /// It commits outside undo history and notifies as a local change.
    pub fn apply_host_update(&self, update: &[u8]) -> EngineResult<()> {
        self.undo.add_undo_barrier();
        let result = self
            .engine
            .doc()
            .apply_host_update_v1(update)
            .map_err(EngineError::message);
        self.undo.add_undo_barrier();
        result
    }

    pub fn observe_updates(
        &self,
        callback: impl Fn(&[u8], bool) + 'static,
    ) -> EngineResult<super::UpdateSubscription> {
        self.engine
            .doc()
            .observe_update_v1(callback)
            .map(|subscription| super::UpdateSubscription {
                _subscription: subscription,
            })
            .map_err(EngineError::message)
    }

    /// Starts queueing committed transactions for
    /// [`EditSessionCore::drain_update_event`] instead of pushing them through a
    /// callback. Idempotent while observation is running.
    pub fn start_update_event_observation(&mut self) -> EngineResult<()> {
        if self.update_event_observer.is_some() {
            return Ok(());
        }
        let pending = Rc::new(RefCell::new(VecDeque::new()));
        let observed = Rc::clone(&pending);
        let subscription = self
            .engine
            .doc()
            .observe_update_v1(move |update, remote| {
                let mut encoded = Vec::with_capacity(update.len() + 1);
                encoded.push(u8::from(remote));
                encoded.extend_from_slice(update);
                observed.borrow_mut().push_back(encoded);
            })
            .map_err(EngineError::message)?;
        self.update_event_observer = Some(UpdateEventObserver {
            pending,
            _subscription: subscription,
        });
        Ok(())
    }

    /// Pops the oldest queued transaction, in arrival order. Byte 0 is `1`
    /// when the transaction had no local origin and `0` otherwise; the rest is
    /// the v1 update. Empty when the queue is drained or observation never
    /// started.
    pub fn drain_update_event(&self) -> Vec<u8> {
        self.update_event_observer
            .as_ref()
            .and_then(|observer| observer.pending.borrow_mut().pop_front())
            .unwrap_or_default()
    }

    /// Stops queueing and discards anything not yet drained.
    pub fn clear_update_event_observation(&mut self) {
        self.update_event_observer = None;
    }
}
