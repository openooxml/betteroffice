use std::cell::{Cell, RefCell};
use std::collections::{HashMap, VecDeque};
use std::ops::Range;
use std::rc::Rc;
use std::sync::Arc;

use ooxml_opc::PackageBytes;
use yrs::{ClientID, StateVector, StickyIndex, Subscription};

use crate::compare::{CompareApplied, CompareLimits};
use crate::{EngineSession, TableLocator, UndoSession};

pub use self::error::{EngineError, EngineErrorKind, EngineResult};
pub use self::host::Host;

pub(crate) mod args;
mod controls;
mod crdt;
mod display;
mod error;
mod exports;
mod fonts;
mod frames;
pub mod free;
mod history;
mod host;
mod identity;
mod input;
mod json;
mod layout;
mod metadata;
mod open;
mod raw;
mod reads;
mod review;
mod selection;
mod tables;
mod text;

#[cfg(test)]
mod tests;

pub struct ParagraphIdentitiesCache {
    pub(crate) version: crate::DocumentVersion,
    pub(crate) source: Option<Arc<crate::identity::SourceIndex>>,
    pub(crate) json: String,
}

pub struct UpdateSubscription {
    _subscription: Subscription,
}

pub struct UpdateEventObserver {
    pub(crate) pending: Rc<RefCell<VecDeque<Vec<u8>>>>,
    pub(crate) _subscription: Subscription,
}

/// Per-peer selection state. These sticky positions are deliberately held
/// outside the yrs document: an awareness transport may publish them, but they
/// are never serialized as document content or included in save updates.
#[derive(Clone)]
pub struct LocalSelection {
    pub(crate) story: String,
    pub(crate) anchor: StickyIndex,
    pub(crate) head: StickyIndex,
    /// The head it was made with.
    pub(crate) origin: StickyIndex,
    /// Of a range. A caret has none.
    pub(crate) since: Option<Since>,
    /// It is a caret because another peer deleted all of the range that was chosen.
    pub(crate) emptied: bool,
}

/// What tells the units that came after a range was chosen.
#[derive(Clone, Copy)]
pub(crate) struct Since {
    /// The [`Arrivals`] it comes before.
    pub(crate) age: u32,
    /// The clock of this peer.
    pub(crate) clock: u32,
}

/// Where a range stands.
#[derive(Clone, Copy)]
pub(crate) struct RangeEnds {
    pub(crate) anchor: u32,
    pub(crate) head: u32,
    /// Nothing of it is left.
    pub(crate) emptied: bool,
    /// Its two positions stand for more, as others wrote at an edge.
    pub(crate) cut: bool,
}

/// The units that came with the updates of other peers. Each is as old as the
/// number of times a range had been chosen after an update.
#[derive(Default)]
pub(crate) struct Arrivals {
    age: u32,
    /// Whether an update came at this age, if only to delete.
    any: bool,
    /// Age and clock range by client, in clock order.
    clients: HashMap<ClientID, Vec<(u32, Range<u32>)>>,
}

impl Arrivals {
    /// The age of all that comes from now on.
    fn next(&mut self) -> u32 {
        self.age += u32::from(std::mem::take(&mut self.any));
        self.age
    }

    fn add(&mut self, before: &StateVector, after: &StateVector) {
        self.any = true;
        for (client, end) in after.iter() {
            let units = before.get(client)..*end;
            if units.is_empty() {
                continue;
            }
            let came = self.clients.entry(*client).or_default();
            match came.last_mut() {
                Some((age, last)) if *age == self.age && last.end == units.start => {
                    last.end = units.end;
                }
                _ => came.push((self.age, units)),
            }
        }
    }

    fn any_since(&self, age: u32) -> bool {
        self.any || self.age > age
    }

    /// The first clock of `client` that came at `age` or later. All behind it came later still.
    fn since(&self, age: u32, client: ClientID) -> Option<u32> {
        let came = self.clients.get(&client)?;
        let at = came.partition_point(|(came, _)| *came < age);
        Some(came.get(at)?.1.start)
    }
}

/// One endpoint of a local table selection. The cell story is the stable
/// identity; row/column are a fallback if that cell is removed locally.
pub struct LocalCellPoint {
    pub(crate) cell_story: String,
    pub(crate) row: u32,
    pub(crate) column: u32,
}

/// Per-peer cell selection, held outside the yrs document. The sticky table
/// position survives unrelated edits in the parent story; cell-story identity
/// lets each endpoint follow inserted/deleted rows and columns.
pub struct LocalCellSelection {
    pub(crate) parent_story: String,
    pub(crate) table: StickyIndex,
    pub(crate) anchor: LocalCellPoint,
    pub(crate) head: LocalCellPoint,
}

pub(crate) struct SessionEngine {
    inner: Option<Box<EngineSession>>,
    depth: Cell<usize>,
}

impl std::ops::Deref for SessionEngine {
    type Target = EngineSession;

    fn deref(&self) -> &EngineSession {
        self.inner.as_deref().unwrap()
    }
}

impl Drop for SessionEngine {
    fn drop(&mut self) {
        let engine = self.inner.take();
        docx_parse::nesting::with_nesting_stack(self.depth.get(), || drop(engine));
    }
}

pub struct EditSessionCore {
    host: Host,
    pub(crate) engine: SessionEngine,
    pub(crate) paragraph_identities_cache: RefCell<Option<ParagraphIdentitiesCache>>,
    /// This session's measurement fonts; see the module docs.
    pub(crate) fonts: docx_layout::MeasureFonts,
    pub(crate) docx_source: RefCell<Option<PackageBytes>>,
    paragraph_styles: RefCell<Option<crate::seed::StyleResolver>>,
    parse_limits: RefCell<docx_parse::ParseLimits>,
    /// The [`crate::seed::package_digest`] of `docx_source`, when known.
    pub(crate) docx_digest: RefCell<Option<String>>,
    awaiting_comment_baseline: Cell<bool>,
    update_event_observer: Option<UpdateEventObserver>,
    pub(crate) undo: UndoSession,
    pub(crate) selection: RefCell<Option<LocalSelection>>,
    pub(crate) arrivals: RefCell<Arrivals>,
    cell_selection: RefCell<Option<LocalCellSelection>>,
    /// The table whose fitted widths were read last, as asked for and by its first cell's story.
    fitted_table: RefCell<Option<(TableLocator, Option<String>)>>,
    last_apply_profile_json: RefCell<String>,
    resident_deleted_units: Cell<u32>,
    /// The story and resulting doc epoch of the last resident text edit, until a relayout takes it.
    pub(crate) resident_text_edit: RefCell<Option<(String, u64)>>,
    /// The comparison applied here, awaiting its saved bytes.
    compared: RefCell<Option<(Box<CompareApplied>, CompareLimits)>>,
    /// Seed images as `media:{n}` tokens rather than `data:` URLs.
    media_tokens: Cell<bool>,
    /// The localized Normal name of every parse here: the one set, else the first opening's.
    localized_normal: RefCell<Option<String>>,
    /// The last content-control targets answer, while it still holds.
    pub(crate) control_targets: RefCell<Option<controls::ControlTargets>>,
}

impl Drop for EditSessionCore {
    fn drop(&mut self) {
        let undo = std::mem::take(&mut self.undo);
        let compared = self.compared.get_mut().take();
        self.on_stack(|| drop((undo, compared)));
    }
}

impl EditSessionCore {
    pub fn new(client_id: u64, host: Host) -> Self {
        let clock_host = host.clone();
        let session = Self {
            host: host.clone(),
            engine: SessionEngine {
                inner: Some(Box::new(EngineSession::new(client_id))),
                depth: Cell::new(0),
            },
            paragraph_identities_cache: RefCell::new(None),
            fonts: docx_layout::MeasureFonts::default(),
            docx_source: RefCell::new(None),
            paragraph_styles: RefCell::new(None),
            parse_limits: RefCell::new(docx_parse::ParseLimits::default()),
            docx_digest: RefCell::new(None),
            awaiting_comment_baseline: Cell::new(false),
            update_event_observer: None,
            undo: UndoSession::with_clock(Arc::new(move || clock_host.clock_ms())),
            selection: RefCell::new(None),
            arrivals: RefCell::default(),
            cell_selection: RefCell::new(None),
            fitted_table: RefCell::new(None),
            last_apply_profile_json: RefCell::new("{}".to_owned()),
            resident_deleted_units: Cell::new(0),
            resident_text_edit: RefCell::new(None),
            compared: RefCell::new(None),
            media_tokens: Cell::new(false),
            localized_normal: RefCell::new(None),
            control_targets: RefCell::new(None),
        };
        session.engine.doc().rotate_version(host.entropy());
        session
    }

    fn on_stack<R>(&self, f: impl FnOnce() -> R) -> R {
        docx_parse::nesting::with_nesting_stack(self.engine.depth.get(), || {
            self.with_localized_normal(f)
        })
    }

    /// Parses a package being opened; later parses here use the same localized Normal name.
    fn parse_opening<R>(&self, parse: impl FnOnce() -> R) -> R {
        self.localized_normal
            .borrow_mut()
            .get_or_insert_with(docx_parse::styles::localized_normal_name);
        self.with_localized_normal(parse)
    }

    fn with_localized_normal<R>(&self, f: impl FnOnce() -> R) -> R {
        let name = self.localized_normal.borrow().clone();
        match name {
            Some(name) => docx_parse::styles::with_localized_normal_name(&name, f),
            None => f(),
        }
    }

    pub fn client_id(&self) -> f64 {
        self.engine.doc().client_id() as f64
    }
}
