//! Font registry over raw font bytes.

use std::cell::{Cell, RefCell};
use std::collections::hash_map::DefaultHasher;
use std::collections::{HashMap, HashSet};
use std::hash::{Hash, Hasher};
use std::ops::Deref;
use std::sync::Arc;
use std::sync::OnceLock;
use std::sync::atomic::{AtomicU64, Ordering};

use skrifa::raw::TableProvider;
use skrifa::raw::tables::head::MacStyle;
use skrifa::raw::tables::os2::SelectionFlags;
use skrifa::raw::types::Version16Dot16;
use skrifa::{FontRef, MetadataProvider};

use crate::family_metrics::{
    FamilyMetrics, family_advance, family_cluster_advance, family_metrics, runs_at_own_widths,
};
use crate::shape::{ShapeFeature, ShapedGlyph};

const MAX_SHAPE_CACHE_ENTRIES: usize = 4_096;
pub(crate) const MAX_CACHED_SHAPE_TEXT_BYTES: usize = 64 * 1024;
const MAX_CACHED_SHAPE_GLYPHS: usize = 64 * 1024;
const MAX_SHAPE_CACHE_TEXT_BYTES: usize = 8 * 1024 * 1024;
const MAX_SHAPE_CACHE_GLYPHS: usize = 1_000_000;
const MAX_CHAR_CACHE_ENTRIES: usize = 8_192;

const MAX_CACHED_SHAPE_FEATURES: usize = 64;
const BASE_LATIN_ID_START: u32 = u32::MAX - 4;
const MAX_BASE_LATIN_MISSES: usize = 4_096;
/// Bytes from each end of a font that key the identical-bytes lookup; the
/// table directory up front carries every table's checksum.
const FACE_KEY_SPAN: usize = 4 * 1024;

/// Most compiled shaping plans held per store before the plan cache starts
/// over. Plans are keyed by the segment properties and features they were
/// built for, so a handful covers a document; a clear is cheap to refill.
const MAX_SHAPE_PLAN_ENTRIES: usize = 64;

/// Properties a compiled [`harfrust::ShapePlan`] is built for. A plan is
/// reusable with the font (`font` is the byte owner, so aliases and views
/// share one) and any of these sets.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
struct ShapePlanCacheKey {
    font: FontId,
    direction: harfrust::Direction,
    script: Option<harfrust::Script>,
    language: Option<Vec<u8>>,
    features: Vec<([u8; 4], u32)>,
}

#[derive(Clone, Debug, Eq, PartialEq)]
pub(crate) struct ShapeCacheKey {
    pub font: FontId,
    pub text: String,
    pub size_bits: u32,
    pub features: Vec<ShapeFeature>,
    pub direction: u8,
    pub language: Option<String>,
    pub before: String,
    pub after: String,
}

/// Borrowed view of a [`ShapeCacheKey`]. Probes hash and compare through this
/// so a cache lookup never allocates the owned text, features, language or
/// context strings.
pub(crate) struct ShapeCacheKeyRef<'a> {
    pub font: FontId,
    pub text: &'a str,
    pub size_bits: u32,
    pub features: &'a [ShapeFeature],
    pub direction: u8,
    pub language: Option<&'a str>,
    pub before: &'a str,
    pub after: &'a str,
}

fn hash_features<H: Hasher>(state: &mut H, features: &[ShapeFeature]) {
    features.len().hash(state);
    for feature in features {
        feature.tag.hash(state);
        feature.value.hash(state);
    }
}

#[allow(clippy::too_many_arguments)]
fn hash_fields<H: Hasher>(
    state: &mut H,
    font: FontId,
    text: &str,
    size_bits: u32,
    features: &[ShapeFeature],
    direction: u8,
    language: Option<&str>,
    before: &str,
    after: &str,
) {
    font.hash(state);
    text.as_bytes().hash(state);
    size_bits.hash(state);
    hash_features(state, features);
    direction.hash(state);
    language.hash(state);
    before.as_bytes().hash(state);
    after.as_bytes().hash(state);
}

#[allow(clippy::too_many_arguments)]
fn shape_key_hash(
    font: FontId,
    text: &str,
    size_bits: u32,
    features: &[ShapeFeature],
    direction: u8,
    language: Option<&str>,
    before: &str,
    after: &str,
) -> u64 {
    let mut hasher = DefaultHasher::new();
    hash_fields(
        &mut hasher,
        font,
        text,
        size_bits,
        features,
        direction,
        language,
        before,
        after,
    );
    hasher.finish()
}

impl ShapeCacheKey {
    /// Retained bytes for cache accounting: the owned text plus the owned
    /// key fields callers control (features, language, context).
    fn weight(&self) -> usize {
        self.text.len()
            + self.language.as_ref().map_or(0, String::len)
            + self.before.len()
            + self.after.len()
            + self.features.len() * std::mem::size_of::<ShapeFeature>()
    }

    fn hash(&self) -> u64 {
        shape_key_hash(
            self.font,
            &self.text,
            self.size_bits,
            &self.features,
            self.direction,
            self.language.as_deref(),
            &self.before,
            &self.after,
        )
    }
}

impl ShapeCacheKeyRef<'_> {
    fn hash(&self) -> u64 {
        shape_key_hash(
            self.font,
            self.text,
            self.size_bits,
            self.features,
            self.direction,
            self.language,
            self.before,
            self.after,
        )
    }

    fn matches(&self, key: &ShapeCacheKey) -> bool {
        self.font == key.font
            && self.text.len() == key.text.len()
            && self.text == key.text
            && self.size_bits == key.size_bits
            && self.features.len() == key.features.len()
            && self
                .features
                .iter()
                .zip(&key.features)
                .all(|(a, b)| a.tag == b.tag && a.value == b.value)
            && self.direction == key.direction
            && self.language == key.language.as_deref()
            && self.before == key.before
            && self.after == key.after
    }
}

/// One generation of the segmented shape cache, with its size accounting.
/// Buckets key on the key hash so lookups can probe with a borrowed view; the
/// owned key sits beside its glyphs inside the bucket for equality and weight.
#[derive(Default)]
struct ShapeCacheGeneration {
    entries: HashMap<u64, Vec<(ShapeCacheKey, Vec<ShapedGlyph>)>>,
    entry_count: usize,
    text_bytes: usize,
    glyphs: usize,
}

impl ShapeCacheGeneration {
    fn would_overflow(&self, key: &ShapeCacheKey, glyphs: usize) -> bool {
        self.entry_count >= MAX_SHAPE_CACHE_ENTRIES
            || self.text_bytes.saturating_add(key.weight()) > MAX_SHAPE_CACHE_TEXT_BYTES
            || self.glyphs.saturating_add(glyphs) > MAX_SHAPE_CACHE_GLYPHS
    }

    fn insert(&mut self, key: ShapeCacheKey, glyphs: Vec<ShapedGlyph>) {
        let hash = key.hash();
        let weight = key.weight();
        let glyph_count = glyphs.len();
        let bucket = self
            .entries
            .entry(hash)
            .or_insert_with(|| Vec::with_capacity(1));
        if let Some((existing_key, existing_glyphs)) =
            bucket.iter_mut().find(|(existing, _)| *existing == key)
        {
            self.text_bytes = self.text_bytes.saturating_sub(existing_key.weight());
            self.glyphs = self.glyphs.saturating_sub(existing_glyphs.len());
            *existing_key = key;
            *existing_glyphs = glyphs;
        } else {
            bucket.push((key, glyphs));
            self.entry_count += 1;
        }
        self.text_bytes += weight;
        self.glyphs += glyph_count;
    }

    fn find(&self, key: &ShapeCacheKeyRef<'_>) -> Option<&Vec<ShapedGlyph>> {
        let bucket = self.entries.get(&key.hash())?;
        bucket
            .iter()
            .find(|(existing, _)| key.matches(existing))
            .map(|(_, glyphs)| glyphs)
    }

    fn remove(&mut self, key: &ShapeCacheKeyRef<'_>) -> Option<(ShapeCacheKey, Vec<ShapedGlyph>)> {
        let hash = key.hash();
        let bucket = self.entries.get_mut(&hash)?;
        let position = bucket
            .iter()
            .position(|(existing, _)| key.matches(existing))?;
        let (stored_key, glyphs) = bucket.remove(position);
        self.entry_count -= 1;
        if bucket.is_empty() {
            self.entries.remove(&hash);
        }
        self.text_bytes = self.text_bytes.saturating_sub(stored_key.weight());
        self.glyphs = self.glyphs.saturating_sub(glyphs.len());
        Some((stored_key, glyphs))
    }
}

/// Segmented (two-generation) shape cache: inserts and hits live in `hot`;
/// when `hot` reaches a cap it becomes `cold` and a fresh `hot` starts. A
/// `cold` hit promotes the entry back into `hot`. Entries not touched for a
/// full generation age out with `cold` — a gradual LRU approximation with
/// O(1) operations and no wholesale invalidation cliff.
#[derive(Default)]
struct ShapeCache {
    hot: ShapeCacheGeneration,
    cold: ShapeCacheGeneration,
}

impl ShapeCache {
    fn insert_hot(&mut self, key: ShapeCacheKey, glyphs: Vec<ShapedGlyph>) {
        if self.hot.would_overflow(&key, glyphs.len()) {
            self.cold = std::mem::take(&mut self.hot);
        }
        self.hot.insert(key, glyphs);
    }
}

/// Per-character cmap/advance lookup memo. `mapped` is the raw cmap result
/// (including glyph id 0); `advance` is the design-space advance for the
/// mapped glyph, when the font reports one.
#[derive(Clone, Copy, Debug)]
struct CharEntry {
    mapped: Option<u16>,
    advance: Option<f32>,
}

/// Opaque handle to a font registered in a [`FontStore`].
///
/// The display-list contract carries `font_id` (this type), never a font
/// name; hosts resolve names to bytes before registration.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct FontId(pub(crate) u32);

impl FontId {
    /// Reserved handle for an always-available backstop face.
    pub const fn base_latin(bold: bool, italic: bool) -> Self {
        Self(BASE_LATIN_ID_START + bold as u32 * 2 + italic as u32)
    }

    /// Style of a reserved backstop handle.
    pub fn base_latin_style(self) -> Option<(bool, bool)> {
        #[cfg(feature = "base-latin")]
        {
            self.0
                .checked_sub(BASE_LATIN_ID_START)
                .filter(|&style| style < 4)
                .map(|style| (style & 2 != 0, style & 1 != 0))
        }
        #[cfg(not(feature = "base-latin"))]
        None
    }

    /// Raw index value, for serialization into display-list primitives.
    pub fn to_u32(self) -> u32 {
        self.0
    }

    /// Reconstruct a handle from the raw value [`FontId::to_u32`] produced —
    /// the inverse the display-list builder (and the outline wasm export) need
    /// to turn `fontChains` u32 ids back into store handles. Validated against
    /// the store at query time, so an out-of-range id surfaces as
    /// [`FontError::UnknownFont`], never undefined behavior.
    pub fn from_u32(raw: u32) -> Self {
        FontId(raw)
    }
}

/// Why [`FontStore::update_outlines`] refused new bytes for a face.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum OutlineUpdateError {
    /// The [`FontId`] does not belong to this store.
    UnknownFont,
    /// The new bytes are not a parseable sfnt font.
    Parse(String),
    /// A table other than `CFF ` (or `head`'s checksum adjustment) differs,
    /// so shaping, metrics or layout could change.
    TablesDiffer,
}

impl std::fmt::Display for OutlineUpdateError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::UnknownFont => f.write_str("unknown font id"),
            Self::Parse(message) => write!(f, "font parse error: {message}"),
            Self::TablesDiffer => f.write_str("new outlines change a table other than CFF"),
        }
    }
}

impl std::error::Error for OutlineUpdateError {}

/// Errors produced when registering or querying fonts.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum FontError {
    /// The bytes are not a parseable sfnt font.
    Parse(String),
    /// A table this engine requires is missing (`hhea`, `OS/2`, ...).
    /// Word's line-height rules need `OS/2` winAscent/winDescent, so fonts
    /// without it are rejected at the registration boundary rather than
    /// producing wrong layout later.
    MissingTable(&'static str),
    /// The [`FontId`] does not belong to this store.
    UnknownFont,
    /// The font has no glyph with this id (id ≥ the font's glyph count).
    /// Raised by [`FontStore::outline_glyph`].
    GlyphOutOfRange(u16),
    /// The glyph outline draw failed (a malformed outline table on an
    /// attacker-controlled font). Raised by [`FontStore::outline_glyph`].
    Outline(String),
}

impl std::fmt::Display for FontError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            FontError::Parse(msg) => write!(f, "font parse error: {msg}"),
            FontError::MissingTable(t) => write!(f, "font is missing required table {t}"),
            FontError::UnknownFont => write!(f, "unknown FontId for this FontStore"),
            FontError::GlyphOutOfRange(g) => write!(f, "glyph id {g} out of range for this font"),
            FontError::Outline(msg) => write!(f, "glyph outline error: {msg}"),
        }
    }
}

impl std::error::Error for FontError {}

/// `head.unitsPerEm`, the `hhea` line metrics and the advance pitch of a face
/// a document asked for but the host could not supply, carried by the
/// substitute that stands in for it. See [`FontStore::register_substitute`].
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct RequestedLineMetrics {
    pub units_per_em: u16,
    pub hhea_ascender: i16,
    pub hhea_descender: i16,
    pub hhea_line_gap: i16,
    /// Whether Word measures the requested family with the East Asian pitch
    /// ([`crate::word_metrics::EAST_ASIAN_CODE_PAGES`]) rather than the Latin
    /// win-box rule. Decides which fields the view has to move.
    pub east_asian: bool,
    /// Fallback advance ratio when no named width table applies.
    /// `1.0` leaves the substitute's own pitch alone.
    pub advance_scale: f32,
}

/// Design-space metrics extracted at registration time, in font units.
///
/// Both the `hhea` and `OS/2` variants support the line-metric experiments in
/// [`crate::word_metrics`]. On an entry made by
/// [`FontStore::register_substitute`] the vertical fields describe the face the
/// document asked for rather than the bytes; `units_per_em` always describes
/// the bytes, so shaping and outlines are unaffected.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FontMetrics {
    pub units_per_em: u16,
    pub hhea_ascender: i16,
    pub hhea_descender: i16,
    pub hhea_line_gap: i16,
    pub os2_typo_ascender: i16,
    pub os2_typo_descender: i16,
    pub os2_typo_line_gap: i16,
    pub os2_win_ascent: u16,
    pub os2_win_descent: u16,
    /// `OS/2` fsSelection, defined bits only (the parser drops reserved bits).
    pub os2_fs_selection: u16,
    /// `OS/2` table version, which decides how much of the table is defined.
    pub os2_version: u16,
    /// `OS/2` ulCodePageRange1, or 0 before table version 1 defined it.
    pub os2_code_page_range1: u32,
}

impl FontMetrics {
    /// `OS/2` fsSelection bit 7 (USE_TYPO_METRICS): the font asks for its
    /// sTypo values to drive default line spacing.
    ///
    /// Only defined from table version 4. Versions 0-3 reserve the bit, so a
    /// set bit there is meaningless and must not select the typo family.
    pub fn use_typo_metrics(&self) -> bool {
        self.os2_version >= 4
            && self.os2_fs_selection & SelectionFlags::USE_TYPO_METRICS.bits() != 0
    }

    /// Whether Word measures this face with the East Asian line pitch — see
    /// [`crate::word_metrics::EAST_ASIAN_CODE_PAGES`].
    pub fn east_asian_line_metrics(&self) -> bool {
        self.os2_code_page_range1 & crate::word_metrics::EAST_ASIAN_CODE_PAGES != 0
    }
}

/// The bytes a [`FontEntry`] holds: static, an owned buffer, or a buffer
/// shared with the caller. None of them moves its heap bytes once stored.
enum FontBytes {
    Static(&'static [u8]),
    Owned(Vec<u8>),
    Shared(std::sync::Arc<[u8]>),
}

impl Deref for FontBytes {
    type Target = [u8];

    fn deref(&self) -> &[u8] {
        match self {
            FontBytes::Static(bytes) => bytes,
            FontBytes::Owned(bytes) => bytes,
            FontBytes::Shared(bytes) => bytes,
        }
    }
}

struct FontEntry {
    backstop_style: OnceLock<Option<(bool, bool)>>,
    /// The face declares italic or oblique styling (`OS/2` italic or oblique
    /// selection bit), so an italic request needs no synthetic shear. Views
    /// and aliases inherit their face's answer.
    declared_italic: bool,
    /// The face's own weight reaches bold (`OS/2` bold selection bit or a
    /// weight class of 600+), so a bold request needs no synthetic
    /// emboldening. Views and aliases inherit their face's answer.
    declared_bold: bool,
    /// Entry owning the bytes, for a metrics-only view of another face;
    /// `None` when this entry owns its own.
    bytes_of: Option<usize>,
    // Declared before `data` so the borrowing parser views drop first.
    //
    // SAFETY invariants for the `'static` lifetimes below: both views borrow
    // `data`'s allocation. `data` is static bytes, an owned Vec or a shared
    // buffer that is never mutated in place and dropped (for a shared one, this
    // entry's reference released) only when the whole entry drops (entries are
    // never removed individually — the store only grows or drops wholesale) or
    // when `FontStore::update_outlines` replaces it, which takes `&mut FontStore`
    // and drops `face` before `data`. Moving `FontEntry` (e.g. a `Vec` realloc)
    // moves the Vec or Arc pointer, not the heap bytes, so the views stay valid.
    /// Rustybuzz's view, still read by `echo.rs` until its table walk moves to
    /// `read-fonts` (B17d).
    face: Option<Box<rustybuzz::Face<'static>>>,
    /// Shaping font for [`crate::shape`], parsed once at registration.
    shape_face: Option<Box<harfrust::Font>>,
    data: FontBytes,
    metrics: FontMetrics,
    /// What Word's default line box is measured from: `metrics`, except that a view
    /// made for a requested face keeps that face's own em and unrounded `hhea`
    /// values; its other fields are those of `metrics`.
    line_metrics: FontMetrics,
    /// Horizontal multiplier for fallback advances, offsets and outlines.
    advance_scale: f32,
    widths: Option<&'static FamilyMetrics>,
}

struct RegisteredFontEntry {
    entry: FontEntry,
    char_cache: RefCell<HashMap<char, CharEntry>>,
}

impl Deref for RegisteredFontEntry {
    type Target = FontEntry;

    fn deref(&self) -> &Self::Target {
        &self.entry
    }
}

impl From<FontEntry> for RegisteredFontEntry {
    fn from(entry: FontEntry) -> Self {
        Self {
            entry,
            char_cache: RefCell::new(HashMap::new()),
        }
    }
}

#[cfg(feature = "base-latin")]
static BASE_LATIN_ENTRIES: [OnceLock<FontEntry>; 4] = [const { OnceLock::new() }; 4];

/// Registry of fonts, keyed by [`FontId`], parsed from raw bytes.
///
/// The store owns the byte buffers borrowed by shaping and outline extraction.
/// Registering bytes it already holds adds an alias sharing them.
pub struct FontStore {
    id: u64,
    outline_revision: u64,
    fonts: Vec<RegisteredFontEntry>,
    faces: HashMap<u64, Vec<usize>>,
    face_count: usize,
    shape_cache: RefCell<ShapeCache>,
    shape_plans: RefCell<HashMap<ShapePlanCacheKey, Arc<harfrust::ShapePlan>>>,
    missing_base_latin: RefCell<HashSet<u64>>,
    new_base_latin_miss: Cell<bool>,
    #[cfg(feature = "base-latin")]
    base_latin_char_cache: [RefCell<HashMap<char, CharEntry>>; 4],
}

static NEXT_FONT_STORE_ID: AtomicU64 = AtomicU64::new(0);

/// Covered glyph character, including nonbreaking-hyphen stand-ins.
pub fn covered_character(
    store: &FontStore,
    font: FontId,
    ch: char,
) -> Result<Option<char>, FontError> {
    if store.covers(font, ch)? {
        return Ok(Some(ch));
    }
    if ch == '\u{2011}' {
        for stand_in in ['\u{2010}', '-'] {
            if store.covers(font, stand_in)? {
                return Ok(Some(stand_in));
            }
        }
    }
    Ok(None)
}

pub fn base_latin_alias(ch: char) -> bool {
    matches!(
        ch,
        '\u{f0b7}' | '\u{f0a7}' | '\u{f06f}' | '\u{f0d8}' | '\u{f0fc}' | '\u{f076}' | '\u{f0a8}'
    )
}

pub const BASE_LATIN_RANGES: [(u32, u32); 7] = [
    (0x20, 0x24f),
    (0x370, 0x4ff),
    (0x2000, 0x206f),
    (0x20a0, 0x20cf),
    (0x2190, 0x22ff),
    (0x25a0, 0x27bf),
    (0xfb00, 0xfb06),
];
pub const BASE_LATIN_ALIASES: [char; 7] = [
    '\u{f06f}', '\u{f076}', '\u{f0a7}', '\u{f0a8}', '\u{f0b7}', '\u{f0d8}', '\u{f0fc}',
];

pub fn base_latin_character_index(ch: char) -> Option<usize> {
    let point = ch as u32;
    let mut offset = 0;
    for (start, end) in BASE_LATIN_RANGES {
        if (start..=end).contains(&point) {
            return Some((offset + point - start) as usize);
        }
        offset += end - start + 1;
    }
    BASE_LATIN_ALIASES
        .iter()
        .position(|&alias| alias == ch)
        .map(|index| offset as usize + index)
}

pub fn symbol_family(family: &str) -> bool {
    let family = family.trim();
    family.eq_ignore_ascii_case("Symbol")
        || family
            .get(..9)
            .is_some_and(|name| name.eq_ignore_ascii_case("Wingdings"))
            && matches!(&family[9..], "" | " 2" | " 3")
}

fn miss_key(chain: &[FontId], family: &str, bold: bool, italic: bool, ch: char) -> u64 {
    let mut hasher = std::hash::DefaultHasher::new();
    (chain, family, bold, italic, ch).hash(&mut hasher);
    hasher.finish()
}

impl Default for FontStore {
    fn default() -> Self {
        Self::new()
    }
}

impl FontStore {
    pub fn new() -> Self {
        Self {
            id: NEXT_FONT_STORE_ID.fetch_add(1, Ordering::Relaxed),
            outline_revision: 0,
            fonts: Vec::new(),
            faces: HashMap::new(),
            face_count: 0,
            shape_cache: RefCell::default(),
            shape_plans: RefCell::default(),
            missing_base_latin: RefCell::default(),
            new_base_latin_miss: Cell::new(false),
            #[cfg(feature = "base-latin")]
            base_latin_char_cache: std::array::from_fn(|_| RefCell::new(HashMap::new())),
        }
    }

    /// Identity unique to this store within the process. [`FontId`]s are
    /// store-local indexes, so anything keyed by them (glyph caches) binds to
    /// this value instead of silently reusing another store's outlines.
    pub fn id(&self) -> u64 {
        self.id
    }

    /// Advances on every [`FontStore::update_outlines`]: outline caches keyed by
    /// [`FontId`] drop what they hold when it changes. Metrics and shaping never
    /// change with it.
    pub fn outline_revision(&self) -> u64 {
        self.outline_revision
    }

    /// How many fonts the store holds. Fonts are only ever added, so a store with the same id
    /// and count holds the same fonts.
    pub fn font_count(&self) -> usize {
        self.fonts.len()
    }

    /// How many distinct font byte buffers the store holds. Aliases and
    /// substitute views share their owner's.
    pub fn face_count(&self) -> usize {
        self.face_count
    }

    /// The registered face holding exactly `bytes`, which a registration of
    /// the same bytes would alias rather than copy.
    pub fn find_face(&self, bytes: &[u8]) -> Option<FontId> {
        self.faces
            .get(&face_key(bytes))?
            .iter()
            .find(|&&index| *self.fonts[index].data == *bytes)
            .map(|&index| FontId(index as u32))
    }

    /// Parse and register a font from raw bytes, returning its handle.
    ///
    /// Metrics are extracted eagerly so later queries are infallible cheap
    /// lookups and malformed fonts are rejected at the trust boundary
    /// (embedded DOCX fonts are attacker-controlled). Bytes the store already
    /// holds register as a new id sharing them.
    pub fn register(&mut self, bytes: Vec<u8>) -> Result<FontId, FontError> {
        match self.find_face(&bytes) {
            Some(owner) => Ok(self.register_alias(owner)),
            None => self.register_face(bytes),
        }
    }

    /// [`FontStore::register`] for bytes held either way, copied only when
    /// borrowed and the store does not already hold them.
    pub fn register_cow(&mut self, bytes: std::borrow::Cow<'_, [u8]>) -> Result<FontId, FontError> {
        match bytes {
            std::borrow::Cow::Borrowed(bytes) => self.register_slice(bytes),
            std::borrow::Cow::Owned(bytes) => self.register(bytes),
        }
    }

    /// [`FontStore::register`] for borrowed bytes, copied only when the store
    /// does not already hold them.
    /// [`Self::register`] keeping `bytes` shared with the caller rather than
    /// copying them, for faces another owner already holds.
    pub fn register_shared(&mut self, bytes: std::sync::Arc<[u8]>) -> Result<FontId, FontError> {
        match self.find_face(&bytes) {
            Some(owner) => Ok(self.register_alias(owner)),
            None => self.register_face_bytes(FontBytes::Shared(bytes)),
        }
    }

    pub fn register_slice(&mut self, bytes: &[u8]) -> Result<FontId, FontError> {
        match self.find_face(bytes) {
            Some(owner) => Ok(self.register_alias(owner)),
            None => self.register_face(bytes.to_vec()),
        }
    }

    fn register_alias(&mut self, owner: FontId) -> FontId {
        let metrics = self.fonts[owner.0 as usize].metrics;
        let line_metrics = self.fonts[owner.0 as usize].line_metrics;
        let declared_italic = self.fonts[owner.0 as usize].declared_italic;
        let declared_bold = self.fonts[owner.0 as usize].declared_bold;
        let id = FontId(self.fonts.len() as u32);
        self.fonts.push(
            FontEntry {
                backstop_style: OnceLock::new(),
                declared_italic,
                declared_bold,
                bytes_of: Some(owner.0 as usize),
                face: None,
                shape_face: None,
                data: FontBytes::Static(&[]),
                metrics,
                line_metrics,
                advance_scale: 1.0,
                widths: None,
            }
            .into(),
        );
        id
    }

    fn register_face(&mut self, bytes: Vec<u8>) -> Result<FontId, FontError> {
        self.register_face_bytes(FontBytes::Owned(bytes))
    }

    fn register_face_bytes(&mut self, bytes: FontBytes) -> Result<FontId, FontError> {
        let entry = Self::parse_entry(bytes)?;
        let index = self.fonts.len();
        self.faces
            .entry(face_key(&entry.data))
            .or_default()
            .push(index);
        self.face_count += 1;
        self.fonts.push(entry.into());
        Ok(FontId(index as u32))
    }

    fn parse_entry(data: FontBytes) -> Result<FontEntry, FontError> {
        let font = FontRef::new(&data).map_err(|e| FontError::Parse(e.to_string()))?;

        let head = font.head().map_err(|_| FontError::MissingTable("head"))?;
        let hhea = font.hhea().map_err(|_| FontError::MissingTable("hhea"))?;
        let os2 = font.os2().map_err(|_| FontError::MissingTable("OS/2"))?;

        let metrics = FontMetrics {
            units_per_em: head.units_per_em(),
            hhea_ascender: hhea.ascender().to_i16(),
            hhea_descender: hhea.descender().to_i16(),
            hhea_line_gap: hhea.line_gap().to_i16(),
            os2_typo_ascender: os2.s_typo_ascender(),
            os2_typo_descender: os2.s_typo_descender(),
            os2_typo_line_gap: os2.s_typo_line_gap(),
            os2_win_ascent: os2.us_win_ascent(),
            os2_win_descent: os2.us_win_descent(),
            os2_fs_selection: os2.fs_selection().bits(),
            os2_version: os2.version(),
            os2_code_page_range1: os2.ul_code_page_range_1().unwrap_or(0),
        };
        let declared_italic = os2
            .fs_selection()
            .intersects(SelectionFlags::ITALIC | SelectionFlags::OBLIQUE)
            || head.mac_style().contains(MacStyle::ITALIC)
            || font
                .post()
                .is_ok_and(|post| post.italic_angle().to_bits() != 0);
        let declared_bold =
            os2.fs_selection().contains(SelectionFlags::BOLD) || os2.us_weight_class() >= 600;

        // SAFETY: see the `FontEntry` field invariants — the view borrows
        // `data`'s heap allocation, which outlives it and never moves.
        let pinned: &'static [u8] =
            unsafe { std::slice::from_raw_parts(data.as_ptr(), data.len()) };
        // A font either shaper rejects still registers (skrifa accepted it);
        // shaping then reports the parse failure per call, as before.
        let face = rustybuzz::Face::from_slice(pinned, 0).map(Box::new);
        let shape_face = shapeable(&font)
            .then(|| harfrust::Font::new(pinned, 0))
            .flatten()
            .map(Box::new);

        Ok(FontEntry {
            backstop_style: OnceLock::new(),
            declared_italic,
            declared_bold,
            bytes_of: None,
            face,
            shape_face,
            data,
            metrics,
            line_metrics: metrics,
            advance_scale: 1.0,
            widths: None,
        })
    }

    /// A measurement view of `base` carrying `requested`'s line metrics and
    /// advance pitch. Shares `base`'s bytes, so the glyph repertoire is
    /// unchanged; hosts put the returned id at the head of the fallback chain.
    /// A Latin entry mirrors the span into the win box and clears the East
    /// Asian code pages, so the view measures the same under either line rule
    /// whatever the substitute claims. A `requested.advance_scale` other than
    /// `1.0` widens every advance, offset and outline the view reports, so the
    /// same id measures and paints at the requested face's pitch.
    pub fn register_substitute(
        &mut self,
        base: FontId,
        requested: RequestedLineMetrics,
    ) -> Result<FontId, FontError> {
        self.register_substitute_view(base, Some(requested), None)
    }

    /// A substitute view with the named family's line metrics and glyph widths.
    /// Matching faces retain their own advances and kerning.
    pub fn register_named_substitute(
        &mut self,
        base: FontId,
        family: &str,
    ) -> Result<FontId, FontError> {
        let entry = self.entry(base)?;
        let owner = FontId(entry.bytes_of.unwrap_or(base.0 as usize) as u32);
        let selection = entry.metrics.os2_fs_selection;
        let family = family.trim().to_lowercase();
        let family = crate::word_fonts::requested_family_name(&family);
        let bold = selection & (1 << 5) != 0;
        let table = family_metrics(family, bold, selection & 1 != 0);
        let own_lines = table.filter(|_| family == "book antiqua").map(|metrics| {
            let (ascent, descent, line_gap) = (metrics.ascent, metrics.descent, metrics.line_gap);
            RequestedLineMetrics {
                units_per_em: 1000,
                hhea_ascender: ascent as i16,
                hhea_descender: descent as i16,
                hhea_line_gap: line_gap as i16,
                east_asian: false,
                advance_scale: 1.0,
            }
        });
        let requested = crate::word_fonts::requested_line_metrics_styled(family, bold)
            .or(own_lines)
            .map(|mut requested| {
                if table.is_some() {
                    requested.advance_scale = 1.0;
                }
                requested
            });
        let widths = table.filter(|metrics| !runs_at_own_widths(self, owner, metrics));
        if requested.is_none() && widths.is_none() {
            return Ok(base);
        }
        self.register_substitute_view(base, requested, widths)
    }

    fn register_substitute_view(
        &mut self,
        base: FontId,
        requested: Option<RequestedLineMetrics>,
        widths: Option<&'static FamilyMetrics>,
    ) -> Result<FontId, FontError> {
        let entry = self.entry(base)?;
        let owner = entry.bytes_of.unwrap_or(base.0 as usize);
        let declared_italic = entry.declared_italic;
        let declared_bold = entry.declared_bold;
        let mut metrics = entry.metrics;
        let mut line_metrics = entry.line_metrics;
        if metrics.units_per_em == 0 || requested.is_some_and(|metrics| metrics.units_per_em == 0) {
            return Ok(base);
        }
        let advance_scale = match widths {
            Some(_) if requested.is_some_and(|metrics| metrics.east_asian) => 1.0,
            Some(widths) => self.width_scale(FontId(owner as u32), widths)?,
            None => requested.map_or(1.0, |metrics| metrics.advance_scale),
        };
        let advance_scale = if advance_scale.is_finite() && advance_scale > 0.0 {
            advance_scale
        } else {
            1.0
        };
        if let Some(requested) = requested {
            let scale = f32::from(metrics.units_per_em) / f32::from(requested.units_per_em);
            let rescale = |design: i16| {
                (f32::from(design) * scale)
                    .round()
                    .clamp(f32::from(i16::MIN), f32::from(i16::MAX)) as i16
            };
            metrics.hhea_ascender = rescale(requested.hhea_ascender);
            metrics.hhea_descender = rescale(requested.hhea_descender);
            metrics.hhea_line_gap = rescale(requested.hhea_line_gap);
            if requested.east_asian {
                metrics.os2_code_page_range1 |= crate::word_metrics::EAST_ASIAN_CODE_PAGES;
            } else {
                metrics.os2_code_page_range1 &= !crate::word_metrics::EAST_ASIAN_CODE_PAGES;
                metrics.os2_win_ascent = metrics.hhea_ascender.max(0) as u16;
                metrics.os2_win_descent = metrics.hhea_descender.saturating_neg().max(0) as u16;
            }
            line_metrics = FontMetrics {
                units_per_em: requested.units_per_em,
                hhea_ascender: requested.hhea_ascender,
                hhea_descender: requested.hhea_descender,
                hhea_line_gap: requested.hhea_line_gap,
                ..metrics
            };
        }

        let id = FontId(self.fonts.len() as u32);
        self.fonts.push(
            FontEntry {
                backstop_style: OnceLock::new(),
                declared_italic,
                declared_bold,
                bytes_of: Some(owner),
                face: None,
                shape_face: None,
                data: FontBytes::Static(&[]),
                metrics,
                line_metrics,
                advance_scale,
                widths,
            }
            .into(),
        );
        Ok(id)
    }

    /// Horizontal multiplier for fallback advances, offsets and outlines.
    /// Width tables take precedence for covered characters.
    pub fn advance_scale(&self, id: FontId) -> Result<f32, FontError> {
        self.entry(id).map(|entry| entry.advance_scale)
    }

    /// The bytes, metrics and fallback advance scale of `id`.
    pub fn measured_face(&self, id: FontId) -> Result<(&[u8], &FontMetrics, f32), FontError> {
        let entry = self.entry(id)?;
        Ok((
            &self.byte_entry(id)?.data,
            &entry.metrics,
            entry.advance_scale,
        ))
    }

    /// Width table carried by a substitute view, if its base widths differ.
    pub fn family_widths(&self, id: FontId) -> Result<Option<&'static FamilyMetrics>, FontError> {
        self.entry(id).map(|entry| entry.widths)
    }

    fn width_scale(&self, base: FontId, widths: &FamilyMetrics) -> Result<f32, FontError> {
        const FREQUENCIES: [f32; 26] = [
            8.167, 1.492, 2.782, 4.253, 12.702, 2.228, 2.015, 6.094, 6.966, 0.153, 0.772, 4.025,
            2.406, 6.749, 7.507, 1.929, 0.095, 5.987, 6.327, 9.056, 2.758, 0.978, 2.360, 0.150,
            1.974, 0.074,
        ];
        let upem = f32::from(self.metrics(base)?.units_per_em);
        let sample = ('a'..='z').zip(FREQUENCIES).chain(std::iter::once((
            ' ',
            FREQUENCIES.iter().sum::<f32>() / 5.1,
        )));
        let mut wanted = 0.0;
        let mut own = 0.0;
        for (ch, frequency) in sample {
            if let Some(width) = family_advance(widths, ch)
                && let Some(advance) = self.char_entry(base, ch)?.advance
            {
                wanted += width * frequency;
                own += advance / upem * frequency;
            }
        }
        Ok(if own > 0.0 { wanted / own } else { 1.0 })
    }

    /// Per-font design-space metrics captured at registration.
    pub fn metrics(&self, id: FontId) -> Result<&FontMetrics, FontError> {
        self.entry(id).map(|e| &e.metrics)
    }

    /// Metrics for a Word line box: `hhea` values in the em they are given in.
    /// The opt-in experiments keep reading the metrics in the bytes' em.
    pub(crate) fn line_metrics(
        &self,
        id: FontId,
        compat: &crate::word_metrics::CompatFlags,
    ) -> Result<&FontMetrics, FontError> {
        self.entry(id).map(|e| {
            if compat.gdi_line_metrics || compat.typo_line_spacing {
                &e.metrics
            } else {
                &e.line_metrics
            }
        })
    }

    #[cfg(test)]
    pub(crate) fn replace_metrics_for_test(
        &mut self,
        id: FontId,
        metrics: FontMetrics,
    ) -> Result<(), FontError> {
        let entry = self
            .fonts
            .get_mut(id.0 as usize)
            .ok_or(FontError::UnknownFont)?;
        entry.entry.metrics = metrics;
        entry.entry.line_metrics = metrics;
        Ok(())
    }

    /// Raw bytes of a registered font (for shaping / outline extraction).
    pub fn font_bytes(&self, id: FontId) -> Result<&[u8], FontError> {
        self.byte_entry(id).map(|e| &*e.data)
    }

    /// Every family name the font's own name table declares, legacy and
    /// typographic, in every language, so a clone registered under another
    /// name reads as itself.
    pub fn declared_families(&self, id: FontId) -> Result<Vec<String>, FontError> {
        let font =
            FontRef::new(self.font_bytes(id)?).map_err(|e| FontError::Parse(e.to_string()))?;
        Ok([
            skrifa::string::StringId::FAMILY_NAME,
            skrifa::string::StringId::TYPOGRAPHIC_FAMILY_NAME,
        ]
        .into_iter()
        .flat_map(|name| font.localized_strings(name))
        .map(|name| name.to_string())
        .collect())
    }

    /// Replaces the outlines of the face holding `id`'s bytes with `bytes`,
    /// a face whose every table except `CFF ` is byte-identical (`head` may
    /// differ only in its checksum adjustment), such as a sliced face
    /// reassembled with more outline chunks. Every id sharing those bytes
    /// (aliases and measurement views) draws the new outlines; ids, metrics
    /// and cmap stay, since layout tables are unchanged. Shaped runs do not:
    /// without anchors in the font, a mark is placed by its base's outline.
    pub fn update_outlines(
        &mut self,
        id: FontId,
        bytes: Vec<u8>,
    ) -> Result<(), OutlineUpdateError> {
        let owner = self
            .fonts
            .get(id.0 as usize)
            .ok_or(OutlineUpdateError::UnknownFont)?
            .bytes_of
            .unwrap_or(id.0 as usize);
        let current = &self
            .fonts
            .get(owner)
            .ok_or(OutlineUpdateError::UnknownFont)?
            .data;
        if !same_layout_tables(current, &bytes)? {
            return Err(OutlineUpdateError::TablesDiffer);
        }
        let old_key = face_key(current);
        let new_key = face_key(&bytes);
        // SAFETY: see the `FontEntry` field invariants; the old face is
        // dropped before the bytes it borrows, and moving the Vec into the
        // entry keeps its heap allocation.
        let pinned: &'static [u8] =
            unsafe { std::slice::from_raw_parts(bytes.as_ptr(), bytes.len()) };
        let face = rustybuzz::Face::from_slice(pinned, 0).map(Box::new);
        let shape_face = FontRef::new(pinned)
            .is_ok_and(|font| shapeable(&font))
            .then(|| harfrust::Font::new(pinned, 0))
            .flatten()
            .map(Box::new);
        self.shape_cache.take();
        self.shape_plans.take();
        let entry = &mut self.fonts[owner].entry;
        entry.face = None;
        entry.shape_face = None;
        entry.data = FontBytes::Owned(bytes);
        entry.face = face;
        entry.shape_face = shape_face;
        if let Some(indices) = self.faces.get_mut(&old_key) {
            indices.retain(|&index| index != owner);
            if indices.is_empty() {
                self.faces.remove(&old_key);
            }
        }
        self.faces.entry(new_key).or_default().push(owner);
        self.outline_revision += 1;
        Ok(())
    }

    /// The registered face owning this id's unscaled font bytes.
    pub fn byte_owner(&self, id: FontId) -> Result<FontId, FontError> {
        let entry = self.entry(id)?;
        Ok(FontId(entry.bytes_of.unwrap_or(id.0 as usize) as u32))
    }

    /// The first registration that measures and paints exactly as `id` does:
    /// the same bytes, metrics and widths. Registering a font or its substitute
    /// view again yields a new id for one face, and this names that face
    /// whatever the host's registration history. Base Latin ids name themselves.
    pub fn canonical_face(&self, id: FontId) -> FontId {
        let Some(target) = self.fonts.get(id.0 as usize) else {
            return id;
        };
        let owner = target.bytes_of.unwrap_or(id.0 as usize);
        let widths = |entry: &FontEntry| entry.widths.map(std::ptr::from_ref);
        let mut fonts = self.fonts.iter().enumerate();
        let first = fonts.find(|(index, entry)| {
            entry.bytes_of.unwrap_or(*index) == owner
                && entry.metrics == target.metrics
                && entry.line_metrics == target.line_metrics
                && entry.advance_scale == target.advance_scale
                && widths(entry) == widths(target)
        });
        first.map_or(id, |(index, _)| FontId(index as u32))
    }

    /// Whether `a` and `b` shape `ch` alike: one font's bytes at one horizontal pitch,
    /// giving `ch` the same width from whichever named width table each carries. Views of one
    /// face that differ only in line metrics, such as a substitute for another family that
    /// measurement reaches through a second `w:rFonts` slot, shape and paint it the same.
    pub fn shapes_alike(&self, a: FontId, b: FontId, ch: char) -> bool {
        if a == b {
            return true;
        }
        let (Ok(first), Ok(second)) = (self.entry(a), self.entry(b)) else {
            return false;
        };
        let cluster = ch.to_string();
        let width = |entry: &FontEntry| {
            entry
                .widths
                .and_then(|widths| family_cluster_advance(widths, &cluster))
        };
        // a view keeps the em of the bytes it views
        self.byte_owner(a).ok() == self.byte_owner(b).ok()
            && first.advance_scale == second.advance_scale
            && width(first) == width(second)
    }

    /// Parsed rustybuzz face memoized at registration, read by `echo.rs` for
    /// its table walk. `None` when rustybuzz rejected bytes skrifa accepted.
    pub(crate) fn rustybuzz_face(
        &self,
        id: FontId,
    ) -> Result<Option<&rustybuzz::Face<'_>>, FontError> {
        self.byte_entry(id).map(|e| e.face.as_deref())
    }

    /// Parsed harfrust shaping font memoized at registration. `None` when
    /// harfrust rejected bytes skrifa accepted.
    pub(crate) fn harfrust_face(&self, id: FontId) -> Result<Option<&harfrust::Font>, FontError> {
        self.byte_entry(id).map(|e| e.shape_face.as_deref())
    }

    /// A compiled shaping plan for `id` and these segment properties, reusing
    /// the resident one when the same properties were planned before.
    ///
    /// `direction`, `script` and `language` must be the buffer's resolved
    /// properties: the plan records them and shaping rejects a mismatch.
    pub(crate) fn shape_plan(
        &self,
        id: FontId,
        direction: harfrust::Direction,
        script: Option<harfrust::Script>,
        language: Option<&harfrust::Language>,
        features: &[harfrust::Feature],
    ) -> Result<Arc<harfrust::ShapePlan>, FontError> {
        let key = ShapePlanCacheKey {
            font: self.byte_owner(id)?,
            direction,
            script,
            language: language.map(|tag| tag.as_bytes().to_vec()),
            features: features
                .iter()
                .map(|feature| (feature.tag.to_be_bytes(), feature.value))
                .collect(),
        };
        if let Some(plan) = self.shape_plans.borrow().get(&key) {
            return Ok(Arc::clone(plan));
        }
        let font = self
            .harfrust_face(id)?
            .ok_or_else(|| FontError::Parse("harfrust rejected font bytes".to_string()))?;
        let plan = Arc::new(harfrust::ShapePlan::new(
            font, direction, script, language, features,
        ));
        if key.features.len() <= MAX_CACHED_SHAPE_FEATURES {
            let mut plans = self.shape_plans.borrow_mut();
            if plans.len() >= MAX_SHAPE_PLAN_ENTRIES {
                plans.clear();
            }
            plans.insert(key, Arc::clone(&plan));
        }
        Ok(plan)
    }

    pub(crate) fn cached_shape(&self, key: &ShapeCacheKeyRef<'_>) -> Option<Vec<ShapedGlyph>> {
        let mut cache = self.shape_cache.borrow_mut();
        if let Some(glyphs) = cache.hot.find(key) {
            return Some(glyphs.clone());
        }
        let (stored_key, glyphs) = cache.cold.remove(key)?;
        let cloned = glyphs.clone();
        cache.insert_hot(stored_key, glyphs);
        Some(cloned)
    }

    pub(crate) fn cache_shape(&self, key: ShapeCacheKey, glyphs: &[ShapedGlyph]) {
        if key.text.len() > MAX_CACHED_SHAPE_TEXT_BYTES
            || key.features.len() > MAX_CACHED_SHAPE_FEATURES
            || glyphs.len() > MAX_CACHED_SHAPE_GLYPHS
        {
            return;
        }
        let mut cache = self.shape_cache.borrow_mut();
        let view = ShapeCacheKeyRef {
            font: key.font,
            text: &key.text,
            size_bits: key.size_bits,
            features: &key.features,
            direction: key.direction,
            language: key.language.as_deref(),
            before: &key.before,
            after: &key.after,
        };
        cache.cold.remove(&view);
        cache.insert_hot(key, glyphs.to_vec());
    }

    #[cfg(test)]
    pub(crate) fn shape_cache_len(&self) -> usize {
        let cache = self.shape_cache.borrow();
        cache.hot.entry_count + cache.cold.entry_count
    }

    #[cfg(test)]
    pub(crate) fn shape_plan_len(&self) -> usize {
        self.shape_plans.borrow().len()
    }

    /// Memoized cmap (+advance) lookup for one character of one font.
    fn char_entry(&self, id: FontId, ch: char) -> Result<CharEntry, FontError> {
        let id = self.byte_owner(id)?;
        let entry = self.byte_entry(id)?;
        #[cfg(feature = "base-latin")]
        let cache = if id.base_latin_style().is_some() {
            &self.base_latin_char_cache[(id.0 - BASE_LATIN_ID_START) as usize]
        } else {
            &self.fonts[id.0 as usize].char_cache
        };
        #[cfg(not(feature = "base-latin"))]
        let cache = &self.fonts[id.0 as usize].char_cache;
        if let Some(cached) = cache.borrow().get(&ch) {
            return Ok(*cached);
        }
        let font = Self::font_ref(entry);
        let mapped = font
            .charmap()
            .map(ch)
            .filter(|glyph| u16::try_from(glyph.to_u32()).is_ok());
        let advance = mapped.and_then(|gid| {
            font.glyph_metrics(
                skrifa::instance::Size::unscaled(),
                skrifa::instance::LocationRef::default(),
            )
            .advance_width(gid)
        });
        let computed = CharEntry {
            mapped: mapped.map(|g| g.to_u32() as u16),
            advance,
        };
        let mut cache = cache.borrow_mut();
        if cache.len() >= MAX_CHAR_CACHE_ENTRIES {
            cache.clear();
        }
        cache.insert(ch, computed);
        Ok(computed)
    }

    /// cmap lookup: glyph id for a character, `None` if the font does not
    /// cover it. Glyph id 0 (`.notdef`) counts as no coverage.
    pub fn glyph_id(&self, id: FontId, ch: char) -> Result<Option<u16>, FontError> {
        Ok(self.char_entry(id, ch)?.mapped.filter(|&g| g != 0))
    }

    /// Horizontal character advance in font units, using the view's widths.
    /// `None` if the character is not covered by this font's cmap.
    pub fn advance_width(&self, id: FontId, ch: char) -> Result<Option<f32>, FontError> {
        let entry = self.char_entry(id, ch)?;
        if entry.mapped.is_none() {
            return Ok(None);
        }
        let font = self.entry(id)?;
        if let Some(widths) = font.widths
            && let Some(advance) = family_advance(widths, ch)
        {
            return Ok(Some(advance * f32::from(font.metrics.units_per_em)));
        }
        Ok(entry.advance.map(|advance| advance * font.advance_scale))
    }

    /// Whether the font's cmap covers `ch`.
    pub fn covers(&self, id: FontId, ch: char) -> Result<bool, FontError> {
        Ok(self.glyph_id(id, ch)?.is_some())
    }

    /// Resolves the first covering font, skipping unknown IDs.
    pub fn resolve(&self, chain: &[FontId], ch: char) -> Option<FontId> {
        chain
            .iter()
            .copied()
            .find(|&id| covered_character(self, id, ch).ok().flatten().is_some())
    }

    /// Resolves a chain with the requested style for its implicit backstop.
    pub fn resolve_with_style(
        &self,
        chain: &[FontId],
        ch: char,
        bold: bool,
        italic: bool,
    ) -> Option<FontId> {
        self.resolve_with_family(chain, ch, bold, italic, "")
    }

    /// Whether the face behind `id` is itself italic or oblique, so an italic
    /// request can use its outlines instead of synthetic shear. Views and
    /// aliases answer for the face whose bytes they draw.
    pub fn face_is_italic(&self, id: FontId) -> Result<bool, FontError> {
        self.entry(id).map(|entry| entry.declared_italic)
    }

    /// Whether the face behind `id` is itself bold, so a bold request can use
    /// its outlines instead of synthesizing weight. Views and aliases answer
    /// for the face whose bytes they draw.
    pub fn face_is_bold(&self, id: FontId) -> Result<bool, FontError> {
        self.entry(id).map(|entry| entry.declared_bold)
    }

    pub fn backstop_style(&self, id: FontId) -> Option<(bool, bool)> {
        #[cfg(feature = "base-latin")]
        if let Some(style) = id.base_latin_style() {
            return Some(style);
        }
        let entry = self.byte_entry(id).ok()?;
        *entry.backstop_style.get_or_init(|| {
            Self::font_ref(entry)
                .localized_strings(skrifa::string::StringId::FAMILY_NAME)
                .any(|name| name.to_string() == crate::BASE_LATIN_FAMILY)
                .then_some((
                    entry.metrics.os2_fs_selection & (1 << 5) != 0,
                    entry.metrics.os2_fs_selection & 1 != 0,
                ))
        })
    }

    pub fn resolve_with_family(
        &self,
        chain: &[FontId],
        ch: char,
        bold: bool,
        italic: bool,
        family: &str,
    ) -> Option<FontId> {
        self.resolve_with_family_tracking(chain, ch, bold, italic, family, false)
    }

    pub fn take_base_latin_miss(&self) -> bool {
        self.new_base_latin_miss.replace(false)
    }

    pub fn resolve_with_family_tracking(
        &self,
        chain: &[FontId],
        ch: char,
        bold: bool,
        italic: bool,
        family: &str,
        track: bool,
    ) -> Option<FontId> {
        if chain.is_empty() {
            return None;
        }
        if base_latin_alias(ch) && !symbol_family(family) {
            let allowed = |id: FontId| self.backstop_style(id).is_none();
            return chain
                .iter()
                .copied()
                .find(|&id| allowed(id) && covered_character(self, id, ch).ok().flatten().is_some())
                .or_else(|| chain.iter().rev().copied().find(|&id| allowed(id)));
        }
        let resolved = self.resolve(chain, ch);
        #[cfg(feature = "base-latin")]
        let resolved = resolved.or_else(|| {
            [
                FontId::base_latin(bold, italic),
                FontId::base_latin(false, false),
            ]
            .into_iter()
            .find(|&id| covered_character(self, id, ch).ok().flatten().is_some())
        });
        #[cfg(not(feature = "base-latin"))]
        let _ = (bold, italic);
        if track && resolved.is_none() {
            self.record_base_latin_miss(chain, ch, bold, italic, family);
        }
        resolved.or_else(|| chain.last().copied())
    }

    #[cold]
    #[inline(never)]
    fn record_base_latin_miss(
        &self,
        chain: &[FontId],
        ch: char,
        bold: bool,
        italic: bool,
        family: &str,
    ) {
        if !(base_latin_character_index(ch).is_some() && crate::measure::needs_glyph(ch)) {
            return;
        }
        let mut missing = self.missing_base_latin.borrow_mut();
        if missing.len() >= MAX_BASE_LATIN_MISSES {
            missing.clear();
        }
        if missing.insert(miss_key(chain, family, bold, italic, ch)) {
            self.new_base_latin_miss.set(true);
        }
    }

    fn entry(&self, id: FontId) -> Result<&FontEntry, FontError> {
        #[cfg(feature = "base-latin")]
        if let Some((bold, italic)) = id.base_latin_style() {
            return Ok(
                BASE_LATIN_ENTRIES[(id.0 - BASE_LATIN_ID_START) as usize].get_or_init(|| {
                    Self::parse_entry(FontBytes::Static(base_latin::face(bold, italic)))
                        .expect("embedded backstop face is valid")
                }),
            );
        }
        self.fonts
            .get(id.0 as usize)
            .map(|entry| &entry.entry)
            .ok_or(FontError::UnknownFont)
    }

    /// Entry holding `id`'s bytes: itself, or the face a measurement view
    /// stands in for.
    fn byte_entry(&self, id: FontId) -> Result<&FontEntry, FontError> {
        match self.entry(id)?.bytes_of {
            Some(base) => self.entry(FontId(base as u32)),
            None => self.entry(id),
        }
    }

    // registration already proved the bytes parse, so this cannot fail
    fn font_ref(entry: &FontEntry) -> FontRef<'_> {
        FontRef::new(&entry.data).expect("bytes validated at register()")
    }
}

/// Whether `head` and `maxp` hold values a run can be scaled and mapped with:
/// an em of 16 to 16,384 units, a known `loca` format and at least one glyph.
fn shapeable(font: &FontRef<'_>) -> bool {
    font.head().is_ok_and(|head| {
        (16..=16_384).contains(&head.units_per_em()) && matches!(head.index_to_loc_format(), 0 | 1)
    }) && font.maxp().is_ok_and(|maxp| {
        matches!(
            maxp.version(),
            Version16Dot16::VERSION_0_5 | Version16Dot16::VERSION_1_0
        ) && maxp.num_glyphs() > 0
    })
}

fn sfnt_tables(
    bytes: &[u8],
) -> Result<std::collections::BTreeMap<[u8; 4], &[u8]>, OutlineUpdateError> {
    let parse = || OutlineUpdateError::Parse("truncated sfnt table directory".to_owned());
    let count = usize::from(u16::from_be_bytes(
        bytes
            .get(4..6)
            .ok_or_else(parse)?
            .try_into()
            .map_err(|_| parse())?,
    ));
    let mut tables = std::collections::BTreeMap::new();
    for index in 0..count {
        let record = bytes
            .get(12 + index * 16..28 + index * 16)
            .ok_or_else(parse)?;
        let offset = u32::from_be_bytes(record[8..12].try_into().map_err(|_| parse())?) as usize;
        let length = u32::from_be_bytes(record[12..16].try_into().map_err(|_| parse())?) as usize;
        let end = offset.checked_add(length).ok_or_else(parse)?;
        let tag: [u8; 4] = record[..4].try_into().map_err(|_| parse())?;
        tables.insert(tag, bytes.get(offset..end).ok_or_else(parse)?);
    }
    Ok(tables)
}

/// Whether two faces differ at most in `CFF ` and `head`'s checksum adjustment.
fn same_layout_tables(current: &[u8], next: &[u8]) -> Result<bool, OutlineUpdateError> {
    FontRef::new(next).map_err(|error| OutlineUpdateError::Parse(error.to_string()))?;
    let (current, next) = (sfnt_tables(current)?, sfnt_tables(next)?);
    if current.keys().ne(next.keys()) || !current.contains_key(b"CFF ") {
        return Ok(false);
    }
    Ok(current.iter().all(|(tag, table)| match tag {
        b"CFF " => true,
        b"head" => {
            let other = next[tag];
            table.len() == other.len()
                && table.len() >= 12
                && table[..8] == other[..8]
                && table[12..] == other[12..]
        }
        _ => *table == next[tag],
    }))
}

fn face_key(bytes: &[u8]) -> u64 {
    let mut hasher = std::hash::DefaultHasher::new();
    bytes.len().hash(&mut hasher);
    bytes[..bytes.len().min(FACE_KEY_SPAN)].hash(&mut hasher);
    bytes[bytes.len().saturating_sub(FACE_KEY_SPAN)..].hash(&mut hasher);
    hasher.finish()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::shape::ShapedGlyph;

    const LIBERATION_SANS: &[u8] = include_bytes!("../tests/fonts/LiberationSans-Regular.ttf");

    #[test]
    fn base_latin_miss_history_stays_bounded() {
        let store = FontStore::new();
        for index in 0..MAX_BASE_LATIN_MISSES * 2 {
            store.record_base_latin_miss(
                &[FontId(0)],
                'A',
                false,
                false,
                &format!("family {index}"),
            );
            assert!(store.missing_base_latin.borrow().len() <= MAX_BASE_LATIN_MISSES);
        }
        assert!(store.take_base_latin_miss());
        store.record_base_latin_miss(&[FontId(0)], 'A', false, false, "family 0");
        store.record_base_latin_miss(&[FontId(0)], 'A', false, false, "family 0");
        assert!(store.take_base_latin_miss());
        store.record_base_latin_miss(&[FontId(0)], 'A', false, false, "family 0");
        assert!(!store.take_base_latin_miss());
    }

    fn key(text: String) -> ShapeCacheKey {
        ShapeCacheKey {
            font: FontId(0),
            text,
            size_bits: 16f32.to_bits(),
            features: Vec::new(),
            direction: 1,
            language: None,
            before: String::new(),
            after: String::new(),
        }
    }

    impl ShapeCacheKey {
        fn view(&self) -> ShapeCacheKeyRef<'_> {
            ShapeCacheKeyRef {
                font: self.font,
                text: &self.text,
                size_bits: self.size_bits,
                features: &self.features,
                direction: self.direction,
                language: self.language.as_deref(),
                before: &self.before,
                after: &self.after,
            }
        }
    }

    const GLYPH: ShapedGlyph = ShapedGlyph {
        glyph_id: 1,
        cluster: 0,
        x_advance: 10.0,
        x_offset: 0.0,
        y_offset: 0.0,
    };

    #[test]
    fn shape_cache_counts_colliding_keys_against_the_entry_limit() {
        let mut generation = ShapeCacheGeneration::default();
        let first = key("first".to_owned());
        let second = key("second".to_owned());
        let first_hash = first.hash();
        generation.insert(first, vec![GLYPH]);
        let bucket = generation.entries.remove(&first_hash).unwrap();
        generation.entries.insert(second.hash(), bucket);

        for index in 0..MAX_SHAPE_CACHE_ENTRIES - 2 {
            generation.insert(key(index.to_string()), vec![GLYPH]);
        }
        assert!(!generation.would_overflow(&second, 1));
        generation.insert(second.clone(), vec![GLYPH]);
        let next = key("next".to_owned());
        assert!(generation.would_overflow(&next, 1));
        generation.insert(second.clone(), vec![GLYPH]);
        generation.remove(&second.view()).unwrap();
        assert!(!generation.would_overflow(&next, 1));
    }

    #[test]
    fn shape_cache_rotation_retains_recent_entries_instead_of_clearing() {
        let store = FontStore::new();
        store.cache_shape(key("survivor".to_owned()), &[GLYPH]);
        for wave in 0..2 {
            for index in 0..MAX_SHAPE_CACHE_ENTRIES {
                store.cache_shape(key(format!("filler {wave} {index}")), &[GLYPH]);
            }
            // touching the survivor after each wave promotes it back to hot
            assert!(
                store
                    .cached_shape(&key("survivor".to_owned()).view())
                    .is_some(),
                "a recently used entry survives generation rotation"
            );
        }
        assert!(
            store.shape_cache_len() <= 2 * MAX_SHAPE_CACHE_ENTRIES,
            "the segmented cache is bounded"
        );
        assert!(
            store
                .cached_shape(&key("filler 0 0".to_owned()).view())
                .is_none(),
            "entries untouched for a full generation age out"
        );
    }

    #[test]
    fn char_lookups_are_memoized_per_font() {
        let mut store = FontStore::new();
        let font = store.register(LIBERATION_SANS.to_vec()).unwrap();
        let gid = store.glyph_id(font, 'A').unwrap();
        let advance = store.advance_width(font, 'A').unwrap();
        assert!(gid.is_some());
        assert!(advance.is_some());
        assert_eq!(store.glyph_id(font, 'A').unwrap(), gid);
        assert_eq!(store.advance_width(font, 'A').unwrap(), advance);
        assert_eq!(
            store.fonts[font.0 as usize].char_cache.borrow().len(),
            1,
            "repeat lookups reuse the memo"
        );
        assert!(!store.covers(font, '\u{10FFFF}').unwrap());
    }

    #[test]
    fn identical_bytes_register_as_aliases_sharing_one_buffer() {
        let mut store = FontStore::new();
        let ids: Vec<_> = (0..300)
            .map(|_| store.register_slice(LIBERATION_SANS).unwrap())
            .collect();
        let owned = store.register(LIBERATION_SANS.to_vec()).unwrap();
        assert_eq!(store.face_count(), 1);
        assert_eq!(store.font_count(), 301);
        assert_eq!(store.find_face(LIBERATION_SANS), Some(ids[0]));
        let held: usize = store.fonts.iter().map(|entry| entry.data.len()).sum();
        assert_eq!(held, LIBERATION_SANS.len());
        let shared = store.font_bytes(ids[0]).unwrap().as_ptr();
        for &id in ids.iter().chain([&owned]) {
            assert_eq!(store.byte_owner(id).unwrap(), ids[0]);
            assert_eq!(store.font_bytes(id).unwrap().as_ptr(), shared);
            assert_eq!(
                store.glyph_id(id, 'A').unwrap(),
                store.glyph_id(ids[0], 'A').unwrap()
            );
            assert_eq!(
                store.advance_width(id, 'A').unwrap(),
                store.advance_width(ids[0], 'A').unwrap()
            );
            assert!(store.rustybuzz_face(id).unwrap().is_some());
        }
        let mut distinct = ids.clone();
        distinct.dedup();
        assert_eq!(distinct.len(), 300, "every registration keeps its own id");
    }

    #[test]
    fn owned_and_borrowed_bytes_share_one_face() {
        let mut store = FontStore::default();
        let owned = store
            .register_cow(std::borrow::Cow::Owned(LIBERATION_SANS.to_vec()))
            .unwrap();
        let borrowed = store
            .register_cow(std::borrow::Cow::Borrowed(LIBERATION_SANS))
            .unwrap();
        assert_ne!(owned, borrowed);
        assert_eq!(store.face_count(), 1);
    }

    /// A shared buffer is kept rather than copied, and still shares one
    /// face with the same bytes registered any other way.
    #[test]
    fn shared_bytes_are_kept_and_share_one_face() {
        let mut store = FontStore::new();
        let bytes: std::sync::Arc<[u8]> = LIBERATION_SANS.to_vec().into();
        let shared = store
            .register_shared(std::sync::Arc::clone(&bytes))
            .unwrap();
        assert_eq!(store.font_bytes(shared).unwrap().as_ptr(), bytes.as_ptr());
        assert_eq!(std::sync::Arc::strong_count(&bytes), 2);
        let copied = store.register_slice(LIBERATION_SANS).unwrap();
        assert_ne!(shared, copied);
        assert_eq!(store.face_count(), 1);
        assert!(store.metrics(shared).unwrap().units_per_em > 0);
        drop(store);
        assert_eq!(std::sync::Arc::strong_count(&bytes), 1);
    }

    #[test]
    fn different_bytes_register_as_their_own_faces() {
        let mut store = FontStore::new();
        let first = store.register_slice(LIBERATION_SANS).unwrap();
        let mut padded = LIBERATION_SANS.to_vec();
        padded.push(0);
        let second = store.register(padded.clone()).unwrap();
        assert_eq!(store.face_count(), 2);
        assert_eq!(store.byte_owner(second).unwrap(), second);
        assert_eq!(store.find_face(&padded), Some(second));
        assert_ne!(store.find_face(LIBERATION_SANS), Some(second));
        assert_eq!(store.find_face(LIBERATION_SANS), Some(first));
        assert!(store.register_slice(b"not a font").is_err());
        assert_eq!(store.face_count(), 2);
        assert_eq!(store.find_face(b"not a font"), None);
    }

    #[test]
    fn a_substitute_of_an_alias_shares_the_owner_bytes() {
        let mut store = FontStore::new();
        let owner = store.register_slice(LIBERATION_SANS).unwrap();
        let alias = store.register_slice(LIBERATION_SANS).unwrap();
        let view = store.register_named_substitute(alias, "Calibri").unwrap();
        assert_eq!(store.byte_owner(view).unwrap(), owner);
        assert_eq!(store.face_count(), 1);
    }

    #[test]
    fn repeated_registrations_name_their_first_and_distinct_views_stay_distinct() {
        let mut store = FontStore::new();
        let owner = store.register_slice(LIBERATION_SANS).unwrap();
        let view = store
            .register_named_substitute(owner, "Arial Narrow")
            .unwrap();
        let alias = store.register_slice(LIBERATION_SANS).unwrap();
        let repeat = store
            .register_named_substitute(alias, "Arial Narrow")
            .unwrap();
        let other = store.register_named_substitute(alias, "MS Mincho").unwrap();
        assert_eq!(store.font_count(), 5);
        assert_eq!(store.canonical_face(owner), owner);
        assert_eq!(store.canonical_face(alias), owner);
        assert_eq!(store.canonical_face(view), view);
        assert_eq!(store.canonical_face(repeat), view);
        assert_eq!(store.canonical_face(other), other);
        let unknown = FontId::from_u32(u32::MAX);
        assert_eq!(store.canonical_face(unknown), unknown);
    }

    #[test]
    fn views_of_one_face_shape_alike_where_only_line_metrics_differ() {
        let mut store = FontStore::new();
        let owner = store.register_slice(LIBERATION_SANS).unwrap();
        let units_per_em = store.metrics(owner).unwrap().units_per_em;
        let requested = |advance_scale| RequestedLineMetrics {
            units_per_em,
            hhea_ascender: 1900,
            hhea_descender: -600,
            hhea_line_gap: 0,
            east_asian: true,
            advance_scale,
        };
        let taller = store.register_substitute(owner, requested(1.0)).unwrap();
        let wider = store.register_substitute(owner, requested(1.1)).unwrap();
        assert!(store.metrics(taller).unwrap() != store.metrics(owner).unwrap());
        assert!(store.shapes_alike(owner, owner, 'a'));
        assert!(store.shapes_alike(owner, taller, 'a') && store.shapes_alike(taller, owner, 'a'));
        assert!(!store.shapes_alike(owner, wider, 'a'));
        // a named width table moves the characters it lists, and no others
        let mincho = store.register_named_substitute(owner, "MS Mincho").unwrap();
        let widths = store
            .family_widths(mincho)
            .unwrap()
            .expect("MS Mincho widths");
        assert!(family_cluster_advance(widths, "a").is_some());
        assert!(family_cluster_advance(widths, "가").is_none());
        assert_eq!(store.advance_scale(mincho).unwrap(), 1.0);
        assert!(!store.shapes_alike(owner, mincho, 'a'));
        assert!(store.shapes_alike(owner, mincho, '가'));
        // another font's bytes, or no font, never shape alike
        let mut padded = LIBERATION_SANS.to_vec();
        padded.push(0);
        let other = store.register(padded).unwrap();
        assert!(!store.shapes_alike(owner, other, 'a'));
        assert!(!store.shapes_alike(owner, FontId::from_u32(u32::MAX), 'a'));
    }

    #[test]
    fn shaping_face_is_memoized_at_registration() {
        let mut store = FontStore::new();
        let font = store.register(LIBERATION_SANS.to_vec()).unwrap();
        assert!(store.rustybuzz_face(font).unwrap().is_some());
    }

    #[test]
    fn declared_bold_follows_the_face_and_its_views() {
        let mut store = FontStore::new();
        let regular = store.register(LIBERATION_SANS.to_vec()).unwrap();
        let bold = store
            .register(
                include_bytes!("../../../packages/fonts/assets/LiberationSans-Bold.ttf").to_vec(),
            )
            .unwrap();
        assert!(!store.face_is_bold(regular).unwrap());
        assert!(store.face_is_bold(bold).unwrap());
        let alias = store.register_slice(LIBERATION_SANS).unwrap();
        assert!(!store.face_is_bold(alias).unwrap());
        let metrics = *store.metrics(regular).unwrap();
        let view = store
            .register_substitute(
                regular,
                RequestedLineMetrics {
                    units_per_em: metrics.units_per_em,
                    hhea_ascender: metrics.hhea_ascender,
                    hhea_descender: metrics.hhea_descender,
                    hhea_line_gap: metrics.hhea_line_gap,
                    east_asian: false,
                    advance_scale: 1.0,
                },
            )
            .unwrap();
        assert!(!store.face_is_bold(view).unwrap());
        assert_eq!(
            store.face_is_bold(FontId::from_u32(u32::MAX)),
            Err(FontError::UnknownFont)
        );
        #[cfg(feature = "base-latin")]
        {
            assert!(store.face_is_bold(FontId::base_latin(true, false)).unwrap());
            assert!(
                !store
                    .face_is_bold(FontId::base_latin(false, false))
                    .unwrap()
            );
        }
    }

    #[test]
    fn declared_italic_follows_the_face_and_its_views() {
        let mut store = FontStore::new();
        let regular = store.register(LIBERATION_SANS.to_vec()).unwrap();
        let italic = store
            .register(
                include_bytes!("../../../packages/fonts/assets/LiberationSans-Italic.ttf").to_vec(),
            )
            .unwrap();
        assert!(!store.face_is_italic(regular).unwrap());
        assert!(store.face_is_italic(italic).unwrap());
        let alias = store.register_slice(LIBERATION_SANS).unwrap();
        assert!(!store.face_is_italic(alias).unwrap());
        let italic_alias = store
            .register_slice(include_bytes!(
                "../../../packages/fonts/assets/LiberationSans-Italic.ttf"
            ))
            .unwrap();
        assert!(store.face_is_italic(italic_alias).unwrap());
        let metrics = *store.metrics(regular).unwrap();
        let view = store
            .register_substitute(
                regular,
                RequestedLineMetrics {
                    units_per_em: metrics.units_per_em,
                    hhea_ascender: metrics.hhea_ascender,
                    hhea_descender: metrics.hhea_descender,
                    hhea_line_gap: metrics.hhea_line_gap,
                    east_asian: false,
                    advance_scale: 1.0,
                },
            )
            .unwrap();
        assert!(!store.face_is_italic(view).unwrap());
        assert_eq!(
            store.face_is_italic(FontId::from_u32(u32::MAX)),
            Err(FontError::UnknownFont)
        );
        #[cfg(feature = "base-latin")]
        {
            assert!(
                store
                    .face_is_italic(FontId::base_latin(false, true))
                    .unwrap()
            );
            assert!(
                !store
                    .face_is_italic(FontId::base_latin(false, false))
                    .unwrap()
            );
        }
    }

    #[test]
    fn declared_italic_detects_oblique_mac_style_and_post_italic_angle() {
        fn table_offset(bytes: &[u8], tag: &[u8; 4]) -> usize {
            let num_tables = u16::from_be_bytes([bytes[4], bytes[5]]) as usize;
            for index in 0..num_tables {
                let entry = 12 + index * 16;
                if &bytes[entry..entry + 4] == tag {
                    return u32::from_be_bytes(bytes[entry + 8..entry + 12].try_into().unwrap())
                        as usize;
                }
            }
            panic!("missing table {:?}", std::str::from_utf8(tag));
        }

        let mut store = FontStore::new();
        let upright = store.register(LIBERATION_SANS.to_vec()).unwrap();
        assert!(!store.face_is_italic(upright).unwrap());

        // OS/2.fsSelection OBLIQUE bit (0x0200) at offset 62 in OS/2
        let mut oblique_bytes = LIBERATION_SANS.to_vec();
        let os2_off = table_offset(&oblique_bytes, b"OS/2");
        let fs = u16::from_be_bytes([oblique_bytes[os2_off + 62], oblique_bytes[os2_off + 63]]);
        oblique_bytes[os2_off + 62..os2_off + 64].copy_from_slice(&(fs | 0x0200).to_be_bytes());
        let oblique = store.register(oblique_bytes).unwrap();
        assert!(store.face_is_italic(oblique).unwrap());

        // head.macStyle ITALIC bit (0x0002) at offset 44 in head
        let mut mac_bytes = LIBERATION_SANS.to_vec();
        let head_off = table_offset(&mac_bytes, b"head");
        let mac = u16::from_be_bytes([mac_bytes[head_off + 44], mac_bytes[head_off + 45]]);
        mac_bytes[head_off + 44..head_off + 46].copy_from_slice(&(mac | 0x0002).to_be_bytes());
        let mac_italic = store.register(mac_bytes).unwrap();
        assert!(store.face_is_italic(mac_italic).unwrap());

        // post.italicAngle (Fixed 16.16) at offset 4 in post (-12.0 deg)
        let mut post_bytes = LIBERATION_SANS.to_vec();
        let post_off = table_offset(&post_bytes, b"post");
        post_bytes[post_off + 4..post_off + 8].copy_from_slice(&((-12i32) << 16).to_be_bytes());
        let post_italic = store.register(post_bytes).unwrap();
        assert!(store.face_is_italic(post_italic).unwrap());
    }
}
