//! Collaborative yrs-backed PPTX deck model.

use std::cell::RefCell;
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};

use pptx_parse::PptxPackage;
use yrs::updates::decoder::{Decode, Decoder, DecoderV1};
use yrs::updates::encoder::Encode;
use yrs::{
    ClientID, Doc, IdSet, Map, MapRef, OffsetKind, Options, ReadTxn, StateVector, StickyIndex,
    Subscription, Transact, Update, WriteTxn,
};

mod batch;
mod broken_shapes;
mod comments;
mod deck;
mod effects;
mod group;
mod inherit;
#[doc(hidden)]
pub mod links;
#[cfg(feature = "messages")]
#[doc(hidden)]
pub mod messages;
mod metafile;
mod model;
mod outline_gradients;
#[cfg(test)]
mod owner_lookup_tests;
pub mod paragraph;
#[cfg(all(test, feature = "engine"))]
mod pasted_lines_tests;
mod peer;
mod proposal_diff;
mod proposals;
mod remote_cleanup;
#[cfg(test)]
mod remote_package_tests;
#[cfg(test)]
mod reopened_ids_tests;
mod replay;
mod save;
mod search;
mod sha256;
mod source_run_properties;
mod staging;
mod story;
mod story_owners;
pub mod structured;
mod table;
mod target;
#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub mod test_counters;
mod undo;

pub use batch::{
    BackgroundGuard, DocumentVersion, EditApplication, EditFailure, EditFailureCode, EditHistory,
    EditOutcome, EditPreview, EditReceipt, EditRefusal, EditRequest, EditSource, EditStep,
    EditTarget, EditValidation, FillGuard, MAX_REQUEST_BYTES, OutlineGuard, RectGuard, SlideTarget,
    TargetEdge, TextGuard, ValidationOutcome, outcome_json, oversized_request,
};
#[doc(hidden)]
pub use deck::baseline_snapshot;
#[doc(hidden)]
pub use metafile::MetafileSvgCache;
pub use model::*;
pub use ooxml_drawingml::{
    ColorValue, GradientFill, GradientStop, LineEnd, PatternFill, ShapeFill,
};
#[doc(hidden)]
pub use peer::{PeerError, PeerFont};
pub use proposal_diff::*;
pub use proposals::*;
pub use search::TextSearchMatch;
#[doc(hidden)]
pub use story::{baseline_story, style_from_run_properties};
pub use table::{TableColumnWidth, TableEdit, TableInsertPosition, TableReceipt};
#[cfg(any(feature = "engine", test))]
pub use target::{CommandParagraphSource, CommandReadResponse, CommandStorySource};
pub use target::{
    FindMatch, FindOutcome, FindRequest, FindResponse, FindScope, ParagraphText, ReadOutcome,
    ReadRequest, ReadResponse, ShapeTarget, StoryTarget, StoryText, TextField, TextRange,
    TextTarget,
};
#[cfg(any(feature = "engine", test))]
pub use undo::HistoryReceipt;
pub use undo::{DeckUndoManager, UndoCaptureMode};

#[cfg(feature = "engine")]
#[doc(hidden)]
pub mod engine;
#[cfg(feature = "wasm")]
pub mod wasm;

pub(crate) const META: &str = "pptx:meta";
pub(crate) const SLIDE_ORDER: &str = "pptx:slide-order";
pub(crate) const SLIDES: &str = "pptx:slides";
pub(crate) const SHAPES: &str = "pptx:shapes";
pub(crate) const STORIES: &str = "pptx:stories";
pub(crate) const COMMENTS: &str = "pptx:comments";
pub(crate) const REMOTE_ORIGIN: &str = "pptx:remote";
pub(crate) const HYDRATE_ORIGIN: &str = "pptx:hydrate";
pub(crate) const MIGRATE_ORIGIN: &str = "pptx:migrate";
pub(crate) const PILCROW_KIND: &str = "pilcrow";
pub(crate) const KIND: &str = "_kind";
pub(crate) const PARA_ID: &str = "paraId";
pub(crate) const BOOTSTRAP_CLIENT_ID: u64 = (1_u64 << 53) - 1;
pub const MAX_SAFE_CLIENT_ID: u64 = BOOTSTRAP_CLIENT_ID - 1;
pub const MAX_UPDATE_BYTES: usize = 64 * 1024 * 1024;
const MAX_STATE_VECTOR_ENTRIES: u32 = 65_536;

pub type UpdateSubscription = Subscription;

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CaretAnchor {
    story_id: String,
    position: StickyIndex,
}

pub struct DeckSession {
    pub(crate) doc: Doc,
    client_id: u64,
    id_counter: AtomicU64,
    package: Arc<PptxPackage>,
    undo: RefCell<DeckUndoManager>,
    typing_link: RefCell<Option<(String, u32, yrs::Any)>>,
    table_edits: RefCell<std::collections::HashMap<String, Vec<String>>>,
    discarded_tables: RefCell<Vec<String>>,
    collaborative: std::cell::Cell<bool>,
    /// Set once shapes were grouped or ungrouped here, which undo must not repeat once shared; in
    /// a stage with what that did.
    regrouped: RefCell<Option<undo::Regrouped>>,
    /// Whether an edit was made here that the previous release would not save.
    newer: std::cell::Cell<bool>,
    /// Whether this is a private replica whose changes another session adopts.
    staged: bool,
    proposals: RefCell<proposals::ProposalStore>,
    /// Bumped on every committed transaction via `_epoch_observer`, so a value
    /// uniquely identifies the doc's state for memoized computations.
    epoch: Arc<AtomicU64>,
    /// Scopes version tokens to this session object.
    version_nonce: AtomicU64,
    baseline_epoch: u64,
    replay_state: RefCell<replay::ReplayState>,
    _epoch_observer: UpdateSubscription,
    state_update: RefCell<Option<(u64, Arc<Vec<u8>>)>>,
    remote_deletions: remote_cleanup::RemoteDeletions,
    metafile_svgs: RefCell<MetafileSvgCache>,
    added_parts: RefCell<Vec<u8>>,
    /// The number of the last save and the slides it found as in the file, each with its part. One
    /// that nothing has touched since is not read again.
    #[cfg(any(feature = "engine", test))]
    kept_slides: RefCell<(u64, std::collections::HashMap<String, String>)>,
    story_owners: story_owners::StoryOwners,
    broken_shapes: broken_shapes::BrokenShapes,
    stored_package: deck::StoredPackage,
}

/// A copy of the deck that has taken a remote update in.
struct StagedUpdate {
    doc: Doc,
    /// The deletions the update brought.
    carried: IdSet,
    /// Whether the update left the stored package alone.
    keeps_package: bool,
}

fn watch_epoch(doc: &Doc) -> EditResult<(Arc<AtomicU64>, UpdateSubscription)> {
    let epoch = Arc::new(AtomicU64::new(0));
    let counter = Arc::clone(&epoch);
    // After-transaction callbacks run before any update observer, so a version read from inside
    // an update callback already reflects the transaction being published.
    let observer = doc
        .observe_after_transaction(move |txn| {
            if !txn.delete_set().is_empty() || txn.after_state() != txn.before_state() {
                counter.fetch_add(1, Ordering::Relaxed);
            }
        })
        .map_err(|error| EditError::Observer(error.to_string()))?;
    Ok((epoch, observer))
}

impl DeckSession {
    pub fn open(bytes: &[u8], client_id: u64) -> EditResult<Self> {
        let package =
            pptx_parse::parse_pptx(bytes).map_err(|error| EditError::Parse(error.to_string()))?;
        Self::from_package_with_source(package, bytes, client_id)
    }

    /// Opens an edit session from an already parsed package. The fingerprint
    /// is taken from a re-zip of the package; prefer
    /// [`Self::from_package_with_source`] when the file bytes are at hand, so
    /// peers can match them against the update.
    pub fn from_package(package: PptxPackage, client_id: u64) -> EditResult<Self> {
        let fingerprint = {
            let bytes = pptx_parse::write_pptx(&package)
                .map_err(|error| EditError::Parse(error.to_string()))?;
            format!("{:x}", sha256::digest(bytes))
        };
        Self::from_package_with_fingerprint(package, fingerprint, client_id)
    }

    /// Opens an edit session from a parsed package, fingerprinting the file
    /// bytes it was parsed from.
    pub fn from_package_with_source(
        package: PptxPackage,
        source: &[u8],
        client_id: u64,
    ) -> EditResult<Self> {
        let fingerprint = format!("{:x}", sha256::digest(source));
        Self::from_package_with_fingerprint(package, fingerprint, client_id)
    }

    fn from_package_with_fingerprint(
        package: PptxPackage,
        fingerprint: String,
        client_id: u64,
    ) -> EditResult<Self> {
        validate_client_id(client_id)?;
        let baseline = {
            let bootstrap = doc_with_client_id(BOOTSTRAP_CLIENT_ID);
            deck::seed_doc(&bootstrap, &package, &fingerprint)?;
            bootstrap
                .transact()
                .encode_state_as_update_v1(&StateVector::default())
        };
        let doc = session_doc(client_id);
        hydrate_doc_owned(&doc, baseline)?;
        deck::validated_snapshot(&doc, &package)?;
        Self::assemble(
            doc,
            client_id,
            0,
            Arc::new(package),
            batch::mint_nonce(client_id, 0),
        )
    }

    pub fn open_from_update(update: &[u8], client_id: u64) -> EditResult<Self> {
        validate_client_id(client_id)?;
        if update.len() > MAX_UPDATE_BYTES {
            return Err(EditError::InvalidUpdate(format!(
                "update exceeds {MAX_UPDATE_BYTES} bytes"
            )));
        }
        let mut doc = session_doc(client_id);
        hydrate_doc(&doc, update)?;
        let lost = broken_shapes::lacking(None, &doc);
        if !lost.is_empty() {
            let incoming = decode_update_v1(update).map_err(EditError::InvalidUpdate)?;
            let empty = Update::new().encode_v1();
            if let Some(rest) = broken_shapes::without(&empty, &incoming, lost) {
                doc = session_doc(client_id);
                hydrate_decoded(&doc, rest)?;
            }
        }
        let first_id = written_items(&doc, client_id);
        deck::migrate_doc(&doc)?;
        collect_garbage(&doc, None);
        let (package, _) = deck::validate_doc(&doc)?;
        Self::assemble(
            doc,
            client_id,
            first_id,
            Arc::new(package),
            batch::mint_nonce(client_id, 0),
        )
    }

    pub(crate) fn assemble(
        doc: Doc,
        client_id: u64,
        id_counter: u64,
        package: Arc<PptxPackage>,
        version_nonce: u64,
    ) -> EditResult<Self> {
        let undo = DeckUndoManager::new(&doc, client_id)?;
        let (epoch, _epoch_observer) = watch_epoch(&doc)?;
        let stored_package = deck::StoredPackage::new(&doc, Arc::clone(&package));
        Ok(Self {
            doc,
            client_id,
            id_counter: AtomicU64::new(id_counter),
            package,
            undo: RefCell::new(undo),
            typing_link: Default::default(),
            table_edits: Default::default(),
            discarded_tables: Default::default(),
            collaborative: Default::default(),
            regrouped: Default::default(),
            newer: Default::default(),
            staged: false,
            proposals: Default::default(),
            epoch,
            version_nonce: AtomicU64::new(version_nonce),
            baseline_epoch: 0,
            replay_state: Default::default(),
            _epoch_observer,
            state_update: RefCell::new(None),
            remote_deletions: Default::default(),
            metafile_svgs: Default::default(),
            added_parts: Default::default(),
            #[cfg(any(feature = "engine", test))]
            kept_slides: Default::default(),
            story_owners: Default::default(),
            broken_shapes: Default::default(),
            stored_package,
        })
    }

    /// Like [`Self::open_from_update`], but re-attaches the source file the
    /// update was seeded from, so the session can save. The bytes must hash to
    /// the fingerprint recorded in the update.
    pub fn open_from_update_with_source(
        update: &[u8],
        source: &[u8],
        client_id: u64,
    ) -> EditResult<Self> {
        let session = Self::open_from_update(update, client_id)?;
        if !session.seeded_from(source)? {
            return Err(EditError::Parse(
                "source bytes do not match the fingerprint recorded in the update".to_owned(),
            ));
        }
        session.attach_source(source)
    }

    /// Whether `source` hashes to the fingerprint recorded in the update.
    pub(crate) fn seeded_from(&self, source: &[u8]) -> EditResult<bool> {
        Ok(deck::fingerprint_from_doc(&self.doc)? == format!("{:x}", sha256::digest(source)))
    }

    /// Re-attaches the matching source, importing what the stored package lacks.
    pub(crate) fn attach_source(self, source: &[u8]) -> EditResult<Self> {
        let package = parse_source_package(self.package(), source)?;
        self.attach_source_package(package)
    }

    /// Attaches matching source bytes; a different fingerprint leaves the session unchanged.
    pub fn attach_source_if_matching(self, source: &[u8]) -> EditResult<Self> {
        if self.seeded_from(source)? {
            self.attach_source(source)
        } else {
            Ok(self)
        }
    }

    #[cfg(feature = "engine")]
    pub(crate) fn attach_source_owned(self, source: Vec<u8>) -> EditResult<Self> {
        let package = parse_source_package(self.package(), &source)?;
        drop(source);
        self.attach_source_package(package)
    }

    fn attach_source_package(mut self, mut package: PptxPackage) -> EditResult<Self> {
        let mut import = deck::SourceImport::new(self.package().clone(), &package);
        comments::import_source_comments(&self, &mut import)?;
        deck::import_source_render_data(&self.doc, &mut import)?;
        source_run_properties::import_source(
            &self,
            &mut import,
            source_run_properties::SourceProperty::Baseline,
        )?;
        deck::import_source_ole_pictures(&self.doc, import.source)?;
        effects::import_source(&mut import);
        for property in [
            source_run_properties::SourceProperty::Spacing,
            source_run_properties::SourceProperty::Kern,
            source_run_properties::SourceProperty::Caps,
            source_run_properties::SourceProperty::Strike,
            source_run_properties::SourceProperty::Color,
        ] {
            source_run_properties::import_source(&self, &mut import, property)?;
        }
        source_run_properties::import_links(&self, &mut import)?;
        story::import_source_numbering_restarts(&self.doc, import.source)?;
        outline_gradients::import_source(&self, &mut import)?;
        if let Some(stored) = import.sync_package_json(&self.doc, self.package())? {
            self.stored_package.set(Arc::new(stored));
        }
        effects::preserve_theme_styles(&mut package, self.package());
        self.package = Arc::new(package);
        self.stored_package.drop_media();
        collect_garbage(&self.doc, None);
        Ok(Self {
            baseline_epoch: self.epoch(),
            #[cfg(any(feature = "engine", test))]
            kept_slides: Default::default(),
            ..self
        })
    }

    pub fn client_id(&self) -> u64 {
        self.client_id
    }

    pub fn package(&self) -> &PptxPackage {
        &self.package
    }

    pub fn yrs_doc(&self) -> &Doc {
        &self.doc
    }

    pub fn encode_state_vector_v1(&self) -> Vec<u8> {
        self.doc.transact().state_vector().encode_v1()
    }

    pub fn encode_state_as_update_v1(&self) -> Vec<u8> {
        (*self.state_update_v1()).clone()
    }

    pub(crate) fn state_update_v1(&self) -> Arc<Vec<u8>> {
        let epoch = self.epoch();
        if let Some((cached_epoch, update)) = &*self.state_update.borrow()
            && *cached_epoch == epoch
        {
            return Arc::clone(update);
        }
        let update = Arc::new(
            self.doc
                .transact()
                .encode_state_as_update_v1(&StateVector::default()),
        );
        *self.state_update.borrow_mut() = Some((epoch, Arc::clone(&update)));
        update
    }

    pub(crate) fn epoch(&self) -> u64 {
        self.epoch.load(Ordering::Relaxed)
    }

    /// The optimistic-concurrency token of the committed deck state.
    ///
    /// It changes with every committed change, local or remote, undo and redo included. It is
    /// scoped to this session: a token from another session, even of the same file, never
    /// matches.
    pub fn version(&self) -> DocumentVersion {
        batch::version_token(self.version_nonce.load(Ordering::Relaxed), self.epoch())
    }

    /// Invalidates every version handed out so far; `entropy` is mixed into the new nonce.
    #[cfg(feature = "engine")]
    pub(crate) fn rotate_version(&self, entropy: u64) {
        self.version_nonce.store(
            batch::mint_nonce(self.client_id, entropy),
            Ordering::Relaxed,
        );
    }

    pub fn encode_diff_v1(&self, remote_state_vector: &[u8]) -> EditResult<Vec<u8>> {
        let state_vector =
            decode_state_vector_v1(remote_state_vector).map_err(EditError::InvalidStateVector)?;
        Ok(self.doc.transact().encode_diff_v1(&state_vector))
    }

    pub fn apply_update_v1(&self, bytes: &[u8]) -> EditResult<DeckSnapshot> {
        self.apply_update_with(bytes, Ok)
    }

    /// Applies an update and answers with what `answer` makes of the deck after it. Nothing
    /// changes when `answer` refuses.
    pub(crate) fn apply_update_with<T>(
        &self,
        bytes: &[u8],
        answer: impl FnOnce(DeckSnapshot) -> EditResult<T>,
    ) -> EditResult<T> {
        if bytes.len() > MAX_UPDATE_BYTES {
            return Err(EditError::InvalidUpdate(format!(
                "update exceeds {MAX_UPDATE_BYTES} bytes"
            )));
        }
        let incoming = decode_update_v1(bytes).map_err(EditError::InvalidUpdate)?;
        let deletes = !incoming.delete_set().is_empty();
        let mut staged = self.stage_update(incoming)?;
        let lost = if deletes {
            broken_shapes::lacking(Some(&self.doc), &staged.doc)
        } else {
            Vec::new()
        };
        if !lost.is_empty() {
            let incoming = decode_update_v1(bytes).map_err(EditError::InvalidUpdate)?;
            if let Some(rest) = broken_shapes::without(&self.state_update_v1(), &incoming, lost) {
                staged = self.stage_update(rest)?;
            }
        }
        let stored = self.stored_package.get().filter(|_| staged.keeps_package);
        let answer = answer(match stored {
            Some(package) => deck::validated_snapshot(&staged.doc, package)?,
            None => deck::validate_doc(&staged.doc)?.1,
        })?;
        let watched: std::collections::BTreeSet<String> = self
            .undo
            .borrow()
            .tracked_tables()
            .chain(self.table_edits.borrow().keys())
            .cloned()
            .collect();
        let logs: Vec<_> = watched
            .iter()
            .map(|id| (id, table::edit_log(&self.doc, id)))
            .collect();

        let diff = staged
            .doc
            .transact()
            .encode_state_as_update_v1(&self.doc.transact().state_vector());
        let diff = decode_update_v1(&diff).map_err(EditError::InvalidUpdate)?;
        let written = written_items(&self.doc, self.client_id);
        let mut integration = self
            .remote_deletions
            .integrate(self.doc.transact_mut_with(REMOTE_ORIGIN));
        integration.carry(&staged.carried);
        integration
            .apply_update(diff)
            .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        drop(integration);
        let now_written = written_items(&self.doc, self.client_id);
        if now_written > written {
            self.id_counter.fetch_max(now_written, Ordering::Relaxed);
        }
        for (id, before) in logs {
            let after = table::edit_log(&self.doc, id);
            if after != before {
                self.undo.borrow_mut().drop_table(&self.doc, id)?;
                self.settle_table_edits(id, &before, &after);
            }
        }
        if !self.undo.borrow().ever_kept() {
            collect_garbage(&self.doc, Some(&staged.carried));
        }
        Ok(answer)
    }

    fn stage_update(&self, incoming: Update) -> EditResult<StagedUpdate> {
        let doc = doc_with_client_id(self.client_id);
        hydrate_doc(&doc, &self.state_update_v1())?;
        let package = deck::StoredPackage::new(&doc, Arc::clone(&self.package));
        let carried = remote_cleanup::apply_staged_update(
            &mut doc.transact_mut_with(REMOTE_ORIGIN),
            incoming,
        )
        .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
        Ok(StagedUpdate {
            keeps_package: package.get().is_some(),
            doc,
            carried,
        })
    }

    /// A remote update whose integration also deleted formatting it did not carry is followed by
    /// a local delete-only update with those deletions, for peers.
    pub fn observe_update_v1<F>(&self, callback: F) -> EditResult<Subscription>
    where
        F: Fn(UpdateEvent) + 'static,
    {
        let remote_deletions = self.remote_deletions.clone();
        let broken_shapes = self.broken_shapes.clone();
        let held = RefCell::default();
        self.doc
            .observe_update_v1(move |txn, event| {
                let Some(update) = broken_shapes.publish(&event.update, &held) else {
                    return;
                };
                let remote = txn
                    .origin()
                    .is_some_and(|origin| origin.as_ref() == REMOTE_ORIGIN.as_bytes());
                let origin = if remote {
                    UpdateOrigin::Remote
                } else {
                    UpdateOrigin::Local
                };
                let update = UpdateEvent { update, origin };
                let _ = catch_unwind(AssertUnwindSafe(|| callback(update)));
                if !remote {
                    return;
                }
                if let Some(update) = remote_deletions.residual_update_v1(txn) {
                    let update = UpdateEvent {
                        update,
                        origin: UpdateOrigin::Local,
                    };
                    let _ = catch_unwind(AssertUnwindSafe(|| callback(update)));
                }
            })
            .map_err(|error| EditError::Observer(error.to_string()))
    }

    pub fn undo(&self) -> bool {
        self.step_history(false)
    }

    pub fn redo(&self) -> bool {
        self.step_history(true)
    }

    /// One undo or redo; `false` when it left the deck as it was.
    fn step_history(&self, redo: bool) -> bool {
        self.typing_link.take();
        let watch = self.broken_shapes.watch(&self.doc);
        let applied = self.undo.borrow_mut().step(redo);
        drop(watch);
        let taken_back = self.broken_shapes.repair(&self.doc);
        if taken_back {
            self.undo.borrow_mut().forget_step(&self.doc, redo);
        }
        applied && !taken_back
    }

    /// Clears local undo and redo history.
    pub fn clear_undo_history(&self) {
        self.undo.borrow_mut().clear();
    }

    /// Marks this session as part of a shared session: adding tables, hiding slides, grouping,
    /// ungrouping, changing the slide size or a transition, numbering or bulleting paragraphs and
    /// structural table operations are refused from now on. The local undo and redo items of hiding
    /// and of tables are dropped, or the whole local history where shapes were grouped or
    /// ungrouped, a table was added, a paragraph was numbered or bulleted or the slide size or a
    /// transition was changed.
    pub fn set_collaborative(&self) -> EditResult<()> {
        self.collaborative.set(true);
        self.proposals.borrow_mut().previews.clear();
        let mut undo = self.undo.borrow_mut();
        let tables: Vec<_> = undo.tracked_tables().cloned().collect();
        for id in &tables {
            undo.drop_table(&self.doc, id)?;
        }
        if self.regrouped.take().is_some() {
            undo.clear();
        }
        Ok(())
    }

    /// The local history holds what a shared deck refuses, so sharing the deck drops it whole.
    pub(crate) fn drop_history_when_shared(&self) {
        self.regrouped.borrow_mut().get_or_insert_default();
    }

    pub fn is_collaborative(&self) -> bool {
        self.collaborative.get()
    }

    /// Shape ids of tables whose local structural edit lost to a concurrent remote structural
    /// edit since the last call. The remote structure is kept and the local edit is discarded.
    pub fn take_discarded_table_edits(&self) -> Vec<String> {
        std::mem::take(&mut *self.discarded_tables.borrow_mut())
    }

    fn settle_table_edits(&self, shape_id: &str, before: &table::EditLog, after: &table::EditLog) {
        let mut edits = self.table_edits.borrow_mut();
        let Some(local) = edits.get_mut(shape_id) else {
            return;
        };
        let lineage = after.lineage();
        let count = local.len();
        local.retain(|generation| {
            !before.edits.contains_key(generation) || lineage.contains(generation.as_str())
        });
        if local.len() < count {
            let mut discarded = self.discarded_tables.borrow_mut();
            if !discarded.iter().any(|id| id == shape_id) {
                discarded.push(shape_id.to_owned());
            }
        }
    }

    pub fn can_undo(&self) -> bool {
        self.undo.borrow().can_undo()
    }

    pub fn can_redo(&self) -> bool {
        self.undo.borrow().can_redo()
    }

    pub fn undo_capture_mode(&self) -> UndoCaptureMode {
        self.undo.borrow().capture_mode()
    }

    pub fn set_undo_capture_mode(&self, mode: UndoCaptureMode) {
        self.undo.borrow_mut().set_capture_mode(mode);
    }

    pub(crate) fn automatic_undo_barrier(&self) {
        if self.undo_capture_mode() == UndoCaptureMode::Auto {
            self.add_undo_barrier();
        }
    }

    pub fn add_undo_barrier(&self) {
        self.undo.borrow_mut().add_undo_barrier();
    }

    pub(crate) fn transact_for(&self, context: &EditCtx) -> yrs::TransactionMut<'_> {
        match context.origin {
            EditOrigin::Local => self.doc.transact_mut_with(self.client_id),
            EditOrigin::Agent => self.doc.transact_mut_with("pptx:agent"),
            EditOrigin::Remote => self.doc.transact_mut_with(REMOTE_ORIGIN),
            EditOrigin::System => self.doc.transact_mut_with("pptx:system"),
        }
    }

    pub(crate) fn next_id(&self, prefix: &str) -> String {
        let counter = self.id_counter.fetch_add(1, Ordering::Relaxed);
        format!("{prefix}:{}:{counter}", self.client_id)
    }

    pub(crate) fn next_free_id<T: ReadTxn>(
        &self,
        prefix: &str,
        entries: &MapRef,
        txn: &T,
    ) -> String {
        loop {
            let id = self.next_id(prefix);
            if !entries.contains_key(txn, &id) {
                return id;
            }
        }
    }
}

/// How many items `client_id` ever wrote to `doc`, deleted ones included. Every id it gave out
/// took at least one item to write, so counting on from here gives out none of them again.
fn written_items(doc: &Doc, client_id: u64) -> u64 {
    doc.transact()
        .state_vector()
        .get(&ClientID::new(client_id))
        .into()
}

pub(crate) fn doc_with_client_id(client_id: u64) -> Doc {
    Doc::with_options(doc_options(client_id))
}

/// Defers Yrs GC while undo items or keep flags left by replay reference deleted parents.
pub(crate) fn session_doc(client_id: u64) -> Doc {
    let mut options = doc_options(client_id);
    options.skip_gc = true;
    Doc::with_options(options)
}

fn collect_garbage(doc: &Doc, scope: Option<&IdSet>) {
    doc.transact_mut_with(HYDRATE_ORIGIN).gc(scope);
}

fn doc_options(client_id: u64) -> Options {
    let mut options = Options::with_client_id(ClientID::new(client_id));
    options.offset_kind = OffsetKind::Utf16;
    options
}

fn validate_client_id(client_id: u64) -> EditResult<()> {
    if client_id == 0 || client_id > MAX_SAFE_CLIENT_ID {
        return Err(EditError::InvalidClientId(client_id));
    }
    Ok(())
}

fn parse_source_package(package: &PptxPackage, source: &[u8]) -> EditResult<PptxPackage> {
    if package.models_connectors() {
        pptx_parse::parse_pptx(source)
    } else {
        pptx_parse::parse_pptx_without_connectors(source)
    }
    .map_err(|error| EditError::Parse(error.to_string()))
}

fn hydrate_doc(doc: &Doc, bytes: &[u8]) -> EditResult<()> {
    let update = decode_update_v1(bytes).map_err(EditError::InvalidUpdate)?;
    hydrate_decoded(doc, update)
}

fn hydrate_doc_owned(doc: &Doc, bytes: Vec<u8>) -> EditResult<()> {
    let update = decode_update_v1(&bytes).map_err(EditError::InvalidUpdate)?;
    drop(bytes);
    hydrate_decoded(doc, update)
}

fn hydrate_decoded(doc: &Doc, update: Update) -> EditResult<()> {
    let mut txn = doc.transact_mut_with(HYDRATE_ORIGIN);
    txn.apply_update(update)
        .map_err(|error| EditError::InvalidUpdate(error.to_string()))?;
    // An empty container carries no items, so an update cannot carry it either.
    // Every peer registers the roots the same way, which stays convergent.
    txn.get_or_insert_array(SLIDE_ORDER);
    for root in [META, SLIDES, SHAPES, STORIES, COMMENTS] {
        txn.get_or_insert_map(root);
    }
    Ok(())
}

fn decode_update_v1(bytes: &[u8]) -> Result<Update, String> {
    let mut decoder = DecoderV1::from(bytes);
    let update = Update::decode(&mut decoder).map_err(|error| error.to_string())?;
    if !decoder
        .read_to_end()
        .map_err(|error| error.to_string())?
        .is_empty()
    {
        return Err("update contains trailing bytes".to_owned());
    }
    Ok(update)
}

fn decode_state_vector_v1(bytes: &[u8]) -> Result<StateVector, String> {
    validate_state_vector_entry_count(bytes)?;
    let mut decoder = DecoderV1::from(bytes);
    let state_vector = StateVector::decode(&mut decoder).map_err(|error| error.to_string())?;
    if !decoder
        .read_to_end()
        .map_err(|error| error.to_string())?
        .is_empty()
    {
        return Err("state vector contains trailing bytes".to_owned());
    }
    Ok(state_vector)
}

fn validate_state_vector_entry_count(bytes: &[u8]) -> Result<(), String> {
    let Some((&first, _)) = bytes.split_first() else {
        return Err("state vector is empty".to_owned());
    };
    let mut value = u32::from(first & 0x7f);
    let mut shift = 7;
    let mut used = 1;
    let mut byte = first;
    while byte & 0x80 != 0 {
        if used == 5 || used >= bytes.len() {
            return Err("invalid state vector entry count".to_owned());
        }
        byte = bytes[used];
        if used == 4 && byte > 0x0f {
            return Err("invalid state vector entry count".to_owned());
        }
        value |= u32::from(byte & 0x7f) << shift;
        shift += 7;
        used += 1;
    }
    if value > MAX_STATE_VECTOR_ENTRIES {
        return Err(format!(
            "state vector contains {value} entries, exceeds the {MAX_STATE_VECTOR_ENTRIES}-entry limit"
        ));
    }
    if value as usize > bytes.len().saturating_sub(used) / 2 {
        return Err("state vector entry count exceeds its payload".to_owned());
    }
    Ok(())
}
