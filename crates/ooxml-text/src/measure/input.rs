//! Serde input contract for [`super::measure_paragraph`].
//!
//! The envelope is camelCase JSON. Unknown fields are ignored, so a host can
//! pass a richer block through unmapped; only the subset that affects
//! measurement is captured. An unrecognized *run kind* likewise parses and is
//! then refused as `UNSUPPORTED`, rather than failing the whole request at
//! the parse step.
//!
//! ```json
//! {
//!   "block":      { "kind": "paragraph", "runs": [...], "attrs": {...} },
//!   "maxWidth":   624.0,
//!   "fontChains": { "calibri|0|0": [0, 2], "calibri|1|0": [1, 2] },
//!   "defaults":   { "fontSize": 11, "fontFamily": "Calibri" },
//!   "compat":     { "noLeading": false, "doNotExpandShiftReturn": false },
//!   "floatingZones":    [{ "leftMargin": 120.0, "rightMargin": 0.0,
//!                          "topY": 0.0, "bottomY": 96.0 }],
//!   "paragraphYOffset": 36.5
//! }
//! ```
//!
//! `fontChains` keys are `"<family lowercased>|<bold 0|1>|<italic 0|1>"`;
//! values are ordered fallback chains of ids from `FontStore::register`. The
//! host must supply a chain for every `(family, bold, italic)` combination
//! the block's text, tab and field runs use, plus the **regular** (`|0|0`)
//! chain of any family that can reach the empty-paragraph path and of the
//! resolved list-marker family when a paragraph shows a marker at zero
//! hanging indent. A missing or empty chain is `UNSUPPORTED`; this crate
//! never guesses a face.
//!
//! Units: `maxWidth`, indents, spacing before/after, image dimensions and all
//! float geometry are CSS pixels; font sizes are points; tab stop positions
//! are twips. Every file-derived number is range-checked before it reaches
//! layout arithmetic — see the validators at the foot of this module.
//!
//! `floatingZones` and `paragraphYOffset` are optional; absent means no float
//! context. See [`FloatZoneIn`] for their coordinate space.

use std::cell::RefCell;
use std::collections::{BTreeMap, HashMap};
use std::sync::Arc;

use serde::Deserialize;

use crate::font_store::{FontId, FontStore};

use super::MeasureError;

/// Full measurement request (see module docs for the JSON envelope).
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MeasureInput {
    pub block: BlockIn,
    /// Available width in pixels before subtracting indents.
    pub max_width: f32,
    /// `"<family lowercase>|<b 0|1>|<i 0|1>"` → ordered `FontStore` ids.
    #[serde(default)]
    pub font_chains: HashMap<String, Vec<u32>>,
    pub defaults: DefaultsIn,
    #[serde(default)]
    pub compat: CompatIn,
    /// Floating exclusion zones; absent or empty means no float context.
    #[serde(default)]
    pub floating_zones: Option<Vec<FloatZoneIn>>,
    /// Paragraph Y offset in the floating-zone coordinate space.
    #[serde(default)]
    pub paragraph_y_offset: Option<f32>,
    /// Opt in to the exact-advance output — `runAdvances`, `clusterAdvances`
    /// and `bidiSlices` on every line — and to Word-oriented small-caps
    /// metrics. Off, the line fields stay absent and callers keep a stable
    /// JSON shape.
    #[serde(default)]
    pub authoritative_shaping: bool,
}

impl MeasureInput {
    /// Borrowed view consumed by [`super::measure_paragraph_typed`].
    pub(super) fn as_request(&self) -> MeasureRequest<'_> {
        MeasureRequest {
            block: &self.block,
            max_width: self.max_width,
            font_chains: FontChains::Hash(&self.font_chains),
            defaults: &self.defaults,
            compat: self.compat,
            floating_zones: self.floating_zones.as_deref(),
            paragraph_y_offset: self.paragraph_y_offset,
            authoritative_shaping: self.authoritative_shaping,
            in_table_cell: false,
        }
    }
}

/// Borrowed measurement request, field-for-field equivalent to
/// [`MeasureInput`]. The JSON boundary borrows an owned [`MeasureInput`] via
/// [`MeasureInput::as_request`]; hosts with typed blocks (docx-layout)
/// construct it directly so nothing is serialized or cloned on the way in.
///
/// `font_chains` is a borrowed table rather than a `Cow` because the two
/// boundaries own different map types (`HashMap` parsed from JSON,
/// docx-layout's `BTreeMap` config) and both must stay zero-copy.
#[derive(Debug, Clone, Copy)]
pub struct MeasureRequest<'a> {
    pub block: &'a BlockIn,
    pub max_width: f32,
    pub font_chains: FontChains<'a>,
    pub defaults: &'a DefaultsIn,
    pub compat: CompatIn,
    pub floating_zones: Option<&'a [FloatZoneIn]>,
    pub paragraph_y_offset: Option<f32>,
    pub authoritative_shaping: bool,
    pub in_table_cell: bool,
}

/// Borrowed fallback-chain table for [`MeasureRequest`].
#[derive(Debug, Clone, Copy)]
pub enum FontChains<'a> {
    Hash(&'a HashMap<String, Vec<u32>>),
    BTree(&'a BTreeMap<String, Vec<u32>>),
}

#[derive(Debug, Clone, Default)]
pub struct FontChainDependencies {
    chains: Arc<BTreeMap<String, Option<Vec<u32>>>>,
    unknown: bool,
}

thread_local! {
    static FONT_CHAIN_READS: RefCell<Vec<FontChainDependencies>> = const { RefCell::new(Vec::new()) };
}

struct FontChainReadScope;

impl Drop for FontChainReadScope {
    fn drop(&mut self) {
        FONT_CHAIN_READS.with(|reads| {
            reads.borrow_mut().pop();
        });
    }
}

impl FontChainDependencies {
    pub fn unknown() -> Self {
        Self {
            unknown: true,
            ..Self::default()
        }
    }

    pub fn capture<T>(measure: impl FnOnce() -> T) -> (T, Self) {
        FONT_CHAIN_READS.with(|reads| reads.borrow_mut().push(Self::default()));
        let scope = FontChainReadScope;
        let measured = measure();
        let dependencies = FONT_CHAIN_READS
            .with(|reads| std::mem::take(reads.borrow_mut().last_mut().expect("font read scope")));
        drop(scope);
        dependencies.record();
        (measured, dependencies)
    }

    pub fn matches(&self, chains: FontChains<'_>) -> bool {
        !self.unknown
            && self
                .chains
                .iter()
                .all(|(key, ids)| chains.lookup(key) == ids.as_deref())
    }

    /// @internal
    #[doc(hidden)]
    pub fn matches_unchanged(&self) -> bool {
        !self.unknown
    }

    pub fn extend(&mut self, other: &Self) {
        self.unknown |= other.unknown;
        let chains = Arc::make_mut(&mut self.chains);
        for (key, ids) in other.chains.iter() {
            chains.entry(key.clone()).or_insert_with(|| ids.clone());
        }
    }

    pub fn record(&self) {
        FONT_CHAIN_READS.with(|reads| {
            if let Some(dependencies) = reads.borrow_mut().last_mut() {
                dependencies.extend(self);
            }
        });
    }

    pub fn retained_bytes(&self) -> usize {
        self.chains
            .iter()
            .map(|(key, ids)| {
                key.len()
                    + std::mem::size_of::<(String, Option<Vec<u32>>)>()
                    + ids
                        .as_ref()
                        .map_or(0, |ids| ids.len() * std::mem::size_of::<u32>())
            })
            .sum()
    }
}

/// `fontChains` key listing font ids the host explicitly registered or embedded
/// for their chain, rather than supplying as a fallback or backstop.
pub const REGISTERED_FACES: &str = "@betteroffice/fonts/registered";

impl FontChains<'_> {
    fn paragraph_mark_face(&self) -> Option<FontId> {
        let [id] = self.get("@betteroffice/fonts/paragraph-mark")? else {
            return None;
        };
        Some(FontId(*id))
    }

    pub fn is_registered_face(&self, id: u32) -> bool {
        self.get(REGISTERED_FACES)
            .is_some_and(|ids| ids.contains(&id))
    }

    pub(super) fn symbols_shape(&self) -> bool {
        self.get("@betteroffice/fonts/coverage-symbols").is_some()
    }

    pub(super) fn coverage_only(&self, chain: &[FontId]) -> bool {
        self.get("@betteroffice/fonts/coverage")
            .is_some_and(|ids| chain.last().is_some_and(|id| ids.contains(&id.to_u32())))
    }

    fn get(&self, key: &str) -> Option<&[u32]> {
        let ids = self.lookup(key);
        FONT_CHAIN_READS.with(|reads| {
            if let Some(dependencies) = reads.borrow_mut().last_mut()
                && !dependencies.chains.contains_key(key)
            {
                Arc::make_mut(&mut dependencies.chains)
                    .insert(key.to_owned(), ids.map(<[u32]>::to_vec));
            }
        });
        ids
    }

    fn lookup(&self, key: &str) -> Option<&[u32]> {
        match self {
            FontChains::Hash(map) => map.get(key).map(Vec::as_slice),
            FontChains::BTree(map) => map.get(key).map(Vec::as_slice),
        }
    }
}

impl MeasureRequest<'_> {
    pub(super) fn empty_run_fallback(&self, store: &FontStore) -> Option<FontId> {
        let registered = |id: &FontId| store.metrics(*id).is_ok();
        let head = |family: &str| {
            let key = format!("{}|0|0", family.to_lowercase());
            let id = self.font_chains.get(&key)?.first()?;
            Some(FontId(*id)).filter(registered)
        };
        self.block
            .attrs
            .as_ref()
            .and_then(|attrs| attrs.default_font_family.as_deref())
            .and_then(head)
            .or_else(|| self.font_chains.paragraph_mark_face().filter(registered))
            .or_else(|| head(&self.defaults.font_family))
    }

    /// Look up the fallback chain for a `(family, bold, italic)` combination.
    pub(super) fn chain_for(
        &self,
        store: &crate::FontStore,
        family: &str,
        bold: bool,
        italic: bool,
    ) -> Result<Vec<FontId>, MeasureError> {
        self.font_chains.chain_for(store, family, bold, italic)
    }
}

impl FontChains<'_> {
    /// Resolve a compatibility alias only for a missing face.
    pub fn word_substitute<'a>(
        &'a self,
        store: &crate::FontStore,
        key: &str,
        ids: &'a [u32],
    ) -> &'a [u32] {
        let Some((family, style)) = key.split_once('|') else {
            return ids;
        };
        let Some(alias) = crate::word_fonts::missing_face_alias(family) else {
            return ids;
        };
        if !matches!(style, "0|0" | "0|1" | "1|0" | "1|1") {
            return ids;
        }
        let Some(primary) = ids.first() else {
            return ids;
        };
        if self.is_registered_face(*primary) {
            return ids;
        }
        let backstop = |id: &u32| {
            !self.is_registered_face(*id) && store.backstop_style(FontId::from_u32(*id)).is_some()
        };
        let primary_backstop = backstop(primary);
        if !(primary_backstop
            || matches!(store.family_widths(FontId::from_u32(*primary)), Ok(Some(_))))
        {
            return ids;
        }
        let declares = |id: &u32, target: &str| {
            store
                .declared_families(FontId::from_u32(*id))
                .is_ok_and(|names| {
                    names
                        .iter()
                        .any(|family| family.trim().eq_ignore_ascii_case(target))
                })
        };
        if let Some(local) = self.get(&format!("{}|{style}", alias.to_ascii_lowercase()))
            && let Some(id) = local.first()
            && !backstop(id)
            && (primary_backstop || declares(id, alias))
            && store.metrics(FontId::from_u32(*id)).is_ok()
        {
            return local;
        }
        ids
    }

    /// The fallback chain for a `(family, bold, italic)` combination.
    pub(super) fn chain_for(
        &self,
        store: &crate::FontStore,
        family: &str,
        bold: bool,
        italic: bool,
    ) -> Result<Vec<FontId>, MeasureError> {
        let key = format!(
            "{}|{}|{}",
            family.to_lowercase(),
            u8::from(bold),
            u8::from(italic)
        );
        let ids = self
            .get(&key)
            .ok_or_else(|| MeasureError::Unsupported(format!("no font chain for key {key:?}")))?;
        if ids.is_empty() {
            return Err(MeasureError::Unsupported(format!(
                "empty font chain for key {key:?}"
            )));
        }
        Ok(self
            .word_substitute(store, &key, ids)
            .iter()
            .map(|&id| FontId(id))
            .collect())
    }
}

/// Paragraph block subset; extra fields are ignored.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BlockIn {
    pub kind: String,
    #[serde(default)]
    pub runs: Vec<RunIn>,
    #[serde(default)]
    pub attrs: Option<AttrsIn>,
}

/// Formatting fallbacks supplied by the host.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DefaultsIn {
    /// Points.
    pub font_size: f32,
    pub font_family: String,
}

/// Compat flags from `settings.xml` (`w:compat`), threaded into the metrics
/// layer. Defaults to all-off.
#[derive(Debug, Clone, Copy, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CompatIn {
    #[serde(default)]
    pub no_leading: bool,
    #[serde(default)]
    pub do_not_expand_shift_return: bool,
    #[serde(default)]
    pub space_shrink_limit: Option<f32>,
    #[cfg(test)]
    #[serde(skip)]
    pub(super) gdi_line_metrics: bool,
    #[cfg(test)]
    #[serde(skip)]
    pub(super) typo_line_spacing: bool,
}

/// One run. `kind` is an open string so unknown kinds parse and come back
/// as `UNSUPPORTED` (host fallback) instead of a hard parse error.
/// Measured kinds: `"text"`, `"lineBreak"`, `"tab"` (width from the tab-stop
/// grid — the run's font fields feed line metrics), `"field"` (measured at
/// its `fallback` text), `"image"` (inline, floating-skip, and
/// block/`topAndBottom` own-line). Anything else is UNSUPPORTED.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RunIn {
    pub kind: String,
    #[serde(default)]
    pub text: Option<String>,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub bold_cs: Option<bool>,
    #[serde(default)]
    pub italic_cs: Option<bool>,
    /// Points.
    #[serde(default)]
    pub font_size: Option<f32>,
    #[serde(default)]
    pub font_size_cs: Option<f32>,
    #[serde(default)]
    pub font_family: Option<String>,
    #[serde(default)]
    pub font_slots: Option<RunFontSlotsIn>,
    #[serde(default)]
    pub complex_script: bool,
    #[serde(default)]
    pub language: Option<RunLanguageSlotsIn>,
    /// Pixels added per gap between shaped clusters inside a word — never
    /// across a word boundary, and not multiplied by `horizontalScale`.
    #[serde(default)]
    pub letter_spacing: Option<f32>,
    /// Uppercase before shaping (w:caps).
    #[serde(default)]
    pub all_caps: bool,
    /// w:smallCaps. Lowercase characters render as small capitals: a real
    /// `smcp` glyph where the face has one, otherwise the uppercase glyph
    /// with its advance scaled (see the small-caps constants in
    /// `prepare.rs`). `allCaps` wins when both are set.
    #[serde(default)]
    pub small_caps: bool,
    /// Percent (100 = normal); multiplies glyph advances.
    #[serde(default)]
    pub horizontal_scale: Option<f32>,
    /// Minimum font size in points at which pair kerning is enabled.
    #[serde(default)]
    pub kerning_min_pt: Option<f32>,
    #[serde(default)]
    pub word_features: Vec<crate::shape::ShapeFeature>,
    /// Shapes at 0.75 of the run's size, raised by 0.4em.
    #[serde(default)]
    pub superscript: bool,
    /// Shapes at 0.75 of the run's size, lowered by 0.2em.
    #[serde(default)]
    pub subscript: bool,
    /// Hidden/view-suppressed runs retain logical positions but consume no
    /// advance and do not contribute line metrics.
    #[serde(default)]
    pub hidden: bool,
    /// Per-run RTL (w:rtl). Forces the UBA base direction to RTL for this
    /// run's text; widths are direction-independent (logical sums), so this
    /// only affects how neutrals segment.
    #[serde(default)]
    pub rtl: bool,
    /// Run-level `w:snapToGrid` opt-out. `None` is the OOXML default (on);
    /// `Some(false)` disables grid snapping for lines containing this run.
    #[serde(default)]
    pub snap_to_grid: Option<bool>,
    /// Cached field display text; missing or empty values measure as `"1"`.
    #[serde(default)]
    pub fallback: Option<String>,
    /// Declared image width in pixels; missing values are zero.
    #[serde(default)]
    pub width: Option<f32>,
    /// Image runs: declared height in px. Missing is treated as zero-size.
    #[serde(default)]
    pub height: Option<f32>,
    /// Post-rotation layout footprint. The original width/height remain the
    /// image content frame used by paint.
    #[serde(default)]
    pub rotation_bounds: Option<RotationBoundsIn>,
    /// Image wrap distances in px (`distT`/`distB`). Default 0 for inline
    /// images, 6 for block and `topAndBottom` own-line images.
    #[serde(default)]
    pub dist_top: Option<f32>,
    #[serde(default)]
    pub dist_bottom: Option<f32>,
    /// Image runs: DOCX wrap type (`inline`/`square`/`tight`/`through`/
    /// `topAndBottom`/`behind`/`inFront`).
    #[serde(default)]
    pub wrap_type: Option<String>,
    /// Image runs: painter display mode (`inline`/`block`/`float`).
    #[serde(default)]
    pub display_mode: Option<String>,
    /// Math runs: distance the box reaches below the baseline in px. The box
    /// grows the line above and below the baseline instead of sitting on it.
    #[serde(default)]
    pub baseline_depth: Option<f32>,
    /// Anchor placement; only presence affects floating detection.
    #[serde(default)]
    pub position: Option<serde::de::IgnoredAny>,
}

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RunFontSlotsIn {
    #[serde(default)]
    pub ascii: Option<String>,
    #[serde(default)]
    pub h_ansi: Option<String>,
    #[serde(default)]
    pub east_asia: Option<String>,
    #[serde(default)]
    pub cs: Option<String>,
    #[serde(default)]
    pub hint: Option<String>,
}

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RunLanguageSlotsIn {
    #[serde(default)]
    pub latin: Option<String>,
    #[serde(default)]
    pub east_asia: Option<String>,
    #[serde(default)]
    pub bidi: Option<String>,
}

#[derive(Debug, Clone, Copy, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RotationBoundsIn {
    #[serde(default)]
    pub width: Option<f32>,
    #[serde(default)]
    pub height: Option<f32>,
}

/// `ParagraphAttrs` subset. `alignment` is accepted but never affects
/// measurement (lines report natural widths; justification is paint-time).
///
/// `doc_grid_pitch_px` carries the section's `w:docGrid w:linePitch` in px,
/// already gated by the host to an activating grid type (`lines`,
/// `linesAndChars`, `snapToChars`); `None` (or a non-positive value) means
/// no snapping. `snap_to_grid` is the paragraph-level `w:snapToGrid`
/// opt-out (`None` is the default, on); a run-level `w:snapToGrid` opt-out
/// lives on each [`RunIn`]. A line snaps only when the pitch is set, the
/// paragraph allows it, and no contributing run opts out.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AttrsIn {
    #[serde(default)]
    pub justification_mode: Option<String>,
    #[serde(default)]
    pub alignment: Option<String>,
    #[serde(default)]
    pub spacing: Option<SpacingIn>,
    #[serde(default)]
    pub indent: Option<IndentIn>,
    /// Custom tab stops in twips.
    #[serde(default)]
    pub tabs: Option<Vec<TabStopIn>>,
    /// RTL paragraph direction (w:bidi). Forces the UBA base direction to
    /// RTL for every run; measurement itself is direction-independent.
    #[serde(default)]
    pub bidi: bool,
    /// Points.
    #[serde(default)]
    pub default_font_size: Option<f32>,
    #[serde(default)]
    pub default_font_family: Option<String>,
    /// The "trailing empty paragraph after a table" zero-height anchor.
    #[serde(default)]
    pub suppress_empty_paragraph_height: bool,
    /// Precomputed marker text (`"1."`, `"•"`, …). A visible marker narrows
    /// the first line by its footprint, but only when `indent.hanging` is
    /// exactly zero.
    #[serde(default)]
    pub list_marker: Option<String>,
    #[serde(default)]
    pub list_marker_hidden: bool,
    /// Marker face from the numbering level rPr; falls back to the first
    /// text run's font, then the paragraph/document defaults. The host must
    /// provide the resolved family's requested style chain.
    #[serde(default)]
    pub list_marker_font_family: Option<String>,
    /// Points.
    #[serde(default)]
    pub list_marker_font_size: Option<f32>,
    #[serde(default)]
    pub list_marker_bold: bool,
    #[serde(default)]
    pub list_marker_italic: bool,
    /// §17.9.25 `w:suff`: `"tab"` (default) / `"space"` / `"nothing"`.
    #[serde(default)]
    pub list_marker_suffix: Option<String>,
    /// §17.6.13 `w:defaultTabStop` in twips, default 720. Consumed by both
    /// list-marker tab advance and paragraph tab-run measurement.
    #[serde(default)]
    pub default_tab_stop_twips: Option<f32>,
    /// Section grid pitch in px (`w:docGrid w:linePitch`), host-gated to an
    /// activating grid type. `None` (or non-positive) disables snapping.
    #[serde(default)]
    pub doc_grid_pitch_px: Option<f32>,
    /// Paragraph-level `w:snapToGrid` opt-out. `None` is the OOXML default
    /// (on); `Some(false)` disables snapping for the whole paragraph.
    #[serde(default)]
    pub snap_to_grid: Option<bool>,
    /// `w:autoSpaceDE` opt-out — the space between East Asian and Latin
    /// letters. `None` is the OOXML default (on).
    #[serde(default, rename = "autoSpaceDE")]
    pub auto_space_de: Option<bool>,
    /// `w:autoSpaceDN` opt-out — the same between East Asian text and
    /// digits.
    #[serde(default, rename = "autoSpaceDN")]
    pub auto_space_dn: Option<bool>,
}

/// `ParagraphSpacing`: before/after in px; `line` in px or as a multiplier
/// per `lineUnit`; `lineRule` `auto`/`exact`/`atLeast`.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SpacingIn {
    #[serde(default)]
    pub before: Option<f32>,
    #[serde(default)]
    pub after: Option<f32>,
    #[serde(default)]
    pub line: Option<f32>,
    /// `"px"` or `"multiplier"`.
    #[serde(default)]
    pub line_unit: Option<String>,
    /// `"auto"`, `"exact"`, or `"atLeast"`.
    #[serde(default)]
    pub line_rule: Option<String>,
}

impl SpacingIn {
    /// Security clamp on file-derived values: everything finite and within
    /// sane px bounds (multipliers are validated on use in the line filler).
    pub(super) fn validate(&self) -> Result<(), MeasureError> {
        for (name, v) in [
            ("spacing.before", self.before),
            ("spacing.after", self.after),
            ("spacing.line", self.line),
        ] {
            if let Some(v) = v
                && !(v.is_finite() && (-100_000.0..=100_000.0).contains(&v))
            {
                return Err(MeasureError::Unsupported(format!("{name} out of range")));
            }
        }
        Ok(())
    }
}

/// One paragraph tab stop. `val` is the alignment mode —
/// `start`/`end`/`center`/`decimal`/`bar`/`clear`, with the authored
/// ST_TabJc spellings `left` and `right` accepted for `start` and `end`,
/// anything else behaving like `start` — and `pos` its position in
/// **twips** from the content-area left edge.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TabStopIn {
    #[serde(default)]
    pub val: String,
    pub pos: f32,
}

/// Security clamp on the file-derived stop list: bounded count, finite
/// in-range positions (twips).
pub(super) fn validate_tabs(tabs: &[TabStopIn]) -> Result<(), MeasureError> {
    if tabs.len() > super::MAX_TAB_STOPS {
        return Err(MeasureError::Unsupported(format!(
            "too many tab stops ({} > {})",
            tabs.len(),
            super::MAX_TAB_STOPS
        )));
    }
    for stop in tabs {
        if !(stop.pos.is_finite() && stop.pos.abs() <= 1_000_000.0) {
            return Err(MeasureError::Unsupported(
                "tab stop position out of range".to_string(),
            ));
        }
    }
    Ok(())
}

/// Paragraph indents in px. `left`/`right` shrink every line; the first line
/// is additionally offset by `firstLine − hanging`, so a hanging indent
/// widens it back out past the body edge.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct IndentIn {
    #[serde(default)]
    pub left: Option<f32>,
    #[serde(default)]
    pub right: Option<f32>,
    #[serde(default)]
    pub first_line: Option<f32>,
    #[serde(default)]
    pub hanging: Option<f32>,
}

impl IndentIn {
    pub(super) fn validate(&self) -> Result<(), MeasureError> {
        for (name, v) in [
            ("indent.left", self.left),
            ("indent.right", self.right),
            ("indent.firstLine", self.first_line),
            ("indent.hanging", self.hanging),
        ] {
            if let Some(v) = v
                && !(v.is_finite() && (-100_000.0..=100_000.0).contains(&v))
            {
                return Err(MeasureError::Unsupported(format!("{name} out of range")));
            }
        }
        Ok(())
    }
}

/// One floating exclusion zone.
///
/// Every field is CSS pixels. `topY`/`bottomY` live in the float group's
/// coordinate space — Y 0 is the top of the group's anchor block, the same
/// space [`MeasureInput::paragraph_y_offset`] is measured in — so a line at
/// paragraph-local `y` probes zones at `paragraphYOffset + y`. Wrap distances
/// are already folded into the margins and the Y range by whoever extracted
/// the zone; nothing is added here.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FloatZoneIn {
    /// Reserved pixels from the left edge for overlapping lines.
    pub left_margin: f32,
    /// Px reserved from the content-area RIGHT edge.
    pub right_margin: f32,
    /// Zone top in px (distTop already subtracted by the extraction).
    pub top_y: f32,
    /// Zone bottom in px (distBottom already added). The Y interval is
    /// half-open on both sides in practice: a line `[top, bottom)` misses
    /// the zone when `lineBottom <= topY` or `lineTop >= bottomY`.
    pub bottom_y: f32,
    /// Usable strips for centered-float line splitting. When present and
    /// non-empty they replace the zone's margins for intersecting lines and
    /// drive the available width themselves.
    #[serde(default)]
    pub segments: Option<Vec<FloatSegmentIn>>,
    /// OOXML `topAndBottom` wrap: a full-width band — no text beside it, any
    /// overlapping line is pushed below.
    #[serde(default)]
    pub full_width_block: bool,
}

/// Usable strip with a left offset and available width in pixels.
#[derive(Debug, Clone, Copy, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FloatSegmentIn {
    pub left_offset: f32,
    pub available_width: f32,
}

/// Zone Y coordinates and `paragraphYOffset` are flow offsets that grow with
/// document length (the pipeline's cumulative Y is unbounded below a float
/// anchor), so the generic ±100 000 px clamp is too tight; ~10⁷ px covers
/// thousands of pages while still refusing nonsense that would degrade f32
/// arithmetic.
const MAX_FLOAT_Y_PX: f32 = 10_000_000.0;

/// Security clamp on the file-derived float context: bounded zone/segment
/// counts, every number finite and in a sane px range. Anything outside is
/// `UNSUPPORTED` (host falls back to browser measurement for the block).
pub(super) fn validate_float_context(
    zones: &[FloatZoneIn],
    paragraph_y_offset: f32,
) -> Result<(), MeasureError> {
    if !(paragraph_y_offset.is_finite() && paragraph_y_offset.abs() <= MAX_FLOAT_Y_PX) {
        return Err(MeasureError::Unsupported(
            "paragraphYOffset out of range".to_string(),
        ));
    }
    if zones.len() > super::MAX_FLOAT_ZONES {
        return Err(MeasureError::Unsupported(format!(
            "too many float zones ({} > {})",
            zones.len(),
            super::MAX_FLOAT_ZONES
        )));
    }
    for zone in zones {
        for (name, v) in [
            ("zone.leftMargin", zone.left_margin),
            ("zone.rightMargin", zone.right_margin),
        ] {
            if !(v.is_finite() && (-100_000.0..=100_000.0).contains(&v)) {
                return Err(MeasureError::Unsupported(format!("{name} out of range")));
            }
        }
        for (name, v) in [("zone.topY", zone.top_y), ("zone.bottomY", zone.bottom_y)] {
            if !(v.is_finite() && v.abs() <= MAX_FLOAT_Y_PX) {
                return Err(MeasureError::Unsupported(format!("{name} out of range")));
            }
        }
        let segments = zone.segments.as_deref().unwrap_or(&[]);
        if segments.len() > super::MAX_ZONE_SEGMENTS {
            return Err(MeasureError::Unsupported(format!(
                "too many zone segments ({} > {})",
                segments.len(),
                super::MAX_ZONE_SEGMENTS
            )));
        }
        for seg in segments {
            for (name, v) in [
                ("segment.leftOffset", seg.left_offset),
                ("segment.availableWidth", seg.available_width),
            ] {
                if !(v.is_finite() && (-100_000.0..=100_000.0).contains(&v)) {
                    return Err(MeasureError::Unsupported(format!("{name} out of range")));
                }
            }
        }
    }
    Ok(())
}

/// Word's UI cap is 1638pt; anything outside (0, 1638] is refused rather
/// than fed into scaling math.
pub(super) fn validate_pt_size(size_pt: f32, name: &str) -> Result<(), MeasureError> {
    if size_pt.is_finite() && size_pt > 0.0 && size_pt <= 1638.0 {
        Ok(())
    } else {
        Err(MeasureError::Unsupported(format!("{name} out of range")))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rename_ttf_family(bytes: &[u8], family: &str) -> Vec<u8> {
        let mut data = bytes.to_vec();
        let num_tables = u16::from_be_bytes([data[4], data[5]]) as usize;
        for i in 0..num_tables {
            let off = 12 + i * 16;
            if &data[off..off + 4] != b"name" {
                continue;
            }
            let toff = u32::from_be_bytes(data[off + 8..off + 12].try_into().unwrap()) as usize;
            let count = u16::from_be_bytes([data[toff + 2], data[toff + 3]]) as usize;
            let str_off = u16::from_be_bytes([data[toff + 4], data[toff + 5]]) as usize;
            for j in 0..count {
                let roff = toff + 6 + j * 12;
                let pid = u16::from_be_bytes([data[roff], data[roff + 1]]);
                let nid = u16::from_be_bytes([data[roff + 6], data[roff + 7]]);
                if nid != 1 && nid != 16 {
                    continue;
                }
                let slen = u16::from_be_bytes([data[roff + 8], data[roff + 9]]) as usize;
                let soff = u16::from_be_bytes([data[roff + 10], data[roff + 11]]) as usize;
                let encoded: Vec<u8> = if pid == 3 {
                    family.encode_utf16().flat_map(u16::to_be_bytes).collect()
                } else {
                    family.as_bytes().to_vec()
                };
                assert!(encoded.len() <= slen);
                let start = toff + str_off + soff;
                data[start..start + encoded.len()].copy_from_slice(&encoded);
                data[roff + 8..roff + 10].copy_from_slice(&(encoded.len() as u16).to_be_bytes());
            }
            break;
        }
        data
    }

    #[test]
    fn narrow_family_prefers_a_real_local_face_to_the_backstop() {
        let mut store = crate::FontStore::new();
        let base = store
            .register(
                include_bytes!("../../../base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf")
                    .to_vec(),
            )
            .unwrap();
        let proxy = store
            .register_named_substitute(base, "Aptos Narrow")
            .unwrap()
            .to_u32();
        let liberation_bytes = include_bytes!("../../tests/fonts/LiberationSans-Regular.ttf");
        let local = store.register(liberation_bytes.to_vec()).unwrap().to_u32();
        let calibri = store
            .register(rename_ttf_family(liberation_bytes, "Calibri"))
            .unwrap()
            .to_u32();
        assert!(
            store
                .declared_families(FontId::from_u32(calibri))
                .unwrap()
                .iter()
                .any(|f| f.eq_ignore_ascii_case("Calibri"))
        );
        let simulated = store
            .register_named_substitute(FontId::from_u32(local), "Aptos Narrow")
            .unwrap()
            .to_u32();
        let mut map = BTreeMap::from([
            ("aptos narrow|0|0".to_owned(), vec![proxy]),
            ("aptos narrow|0|1".to_owned(), vec![proxy]),
            ("calibri|0|0".to_owned(), vec![local, base.to_u32()]),
        ]);
        let chain = |input: &BTreeMap<String, Vec<u32>>, italic: bool| {
            FontChains::BTree(input)
                .chain_for(&store, "Aptos Narrow", false, italic)
                .unwrap()
        };
        let (resolved, deps) = FontChainDependencies::capture(|| chain(&map, false));
        assert_eq!(resolved, [FontId::from_u32(local), base]);
        assert_eq!(chain(&map, true), [FontId::from_u32(proxy)]);
        map.insert("calibri|0|0".to_owned(), vec![base.to_u32()]);
        assert!(!deps.matches(FontChains::BTree(&map)));
        assert_eq!(chain(&map, false), [FontId::from_u32(proxy)]);
        // A width-table substitute keeps its requested family metrics when the
        // alias chain holds a non-declaring substitute (such as bundled Carlito).
        map.insert("calibri|0|0".to_owned(), vec![local, base.to_u32()]);
        map.insert("aptos narrow|0|0".to_owned(), vec![simulated]);
        assert_eq!(chain(&map, false), [FontId::from_u32(simulated)]);
        // A face that actually declares the alias family takes precedence over
        // the width-table substitute.
        map.insert("calibri|0|0".to_owned(), vec![calibri, base.to_u32()]);
        assert_eq!(chain(&map, false), [FontId::from_u32(calibri), base]);
        map.insert("aptos narrow|0|0".to_owned(), vec![local]);
        assert_eq!(chain(&map, false), [FontId::from_u32(local)]);
        map.insert("calibri|district|0|0".to_owned(), vec![local]);
        assert_eq!(
            FontChains::BTree(&map).word_substitute(&store, "aptos narrow|district|0|0", &[proxy]),
            [proxy]
        );
        // An explicitly registered face carrying the built-in Latin bytes is
        // preserved instead of being treated as a missing backstop.
        let mut explicit = BTreeMap::from([
            ("aptos narrow|0|0".to_owned(), vec![base.to_u32()]),
            ("calibri|0|0".to_owned(), vec![calibri]),
            (REGISTERED_FACES.to_owned(), vec![base.to_u32(), calibri]),
        ]);
        assert_eq!(chain(&explicit, false), [base]);
        explicit.remove(REGISTERED_FACES);
        assert_eq!(chain(&explicit, false), [FontId::from_u32(calibri)]);
    }

    #[test]
    fn captured_dependencies_share_chains_until_extended() {
        let map = BTreeMap::from([
            ("requested|0|0".to_owned(), vec![0, 1]),
            ("other|0|0".to_owned(), vec![2]),
        ]);
        let chains = FontChains::BTree(&map);
        let (_, original) = FontChainDependencies::capture(|| {
            chains.get("requested|0|0");
            chains.get("missing|0|0");
        });
        let mut retained = original.clone();
        assert!(Arc::ptr_eq(&original.chains, &retained.chains));
        assert_eq!(Arc::strong_count(&original.chains), 2);
        let reused = vec![original.clone(); 64];
        assert_eq!(Arc::strong_count(&original.chains), reused.len() + 2);
        assert!(
            reused
                .iter()
                .all(|record| Arc::ptr_eq(&original.chains, &record.chains))
        );
        let (_, added) = FontChainDependencies::capture(|| chains.get("other|0|0"));
        retained.extend(&added);
        assert!(!Arc::ptr_eq(&original.chains, &retained.chains));
        assert!(!original.chains.contains_key("other|0|0"));
        assert!(retained.chains.contains_key("other|0|0"));
        assert!(original.matches(chains));
        assert!(retained.matches(chains));

        let (_, recorded) = FontChainDependencies::capture(|| original.record());
        assert_eq!(recorded.chains, original.chains);
        assert!(recorded.matches(chains));
        let mut changed = map;
        changed.insert("missing|0|0".to_owned(), vec![3]);
        assert!(!original.matches(FontChains::BTree(&changed)));
        assert!(!retained.matches(FontChains::BTree(&changed)));
        assert!(!FontChainDependencies::unknown().matches_unchanged());
    }

    #[test]
    fn unchanged_dependency_decisions_match_the_lookup_oracle() {
        let captured = BTreeMap::from([
            ("requested|0|0".to_owned(), vec![0]),
            ("stable|0|0".to_owned(), vec![0, 1]),
        ]);
        let records: Vec<_> = ["requested|0|0", "stable|0|0", "missing|0|0"]
            .into_iter()
            .map(|key| {
                FontChainDependencies::capture(|| {
                    FontChains::BTree(&captured).get(key);
                })
                .1
            })
            .chain([
                FontChainDependencies::default(),
                FontChainDependencies::unknown(),
            ])
            .collect();
        let mut appended = captured.clone();
        appended.insert("missing|0|0".to_owned(), vec![2]);
        let mut replaced = captured.clone();
        replaced.insert("requested|0|0".to_owned(), vec![2]);
        let mut removed = captured.clone();
        removed.remove("requested|0|0");
        for map in [
            captured.clone(),
            appended,
            replaced,
            removed,
            BTreeMap::new(),
        ] {
            let expected: Vec<_> = records
                .iter()
                .enumerate()
                .filter_map(|(index, record)| {
                    record.matches(FontChains::BTree(&map)).then_some(index)
                })
                .collect();
            let actual: Vec<_> = records
                .iter()
                .enumerate()
                .filter_map(|(index, record)| {
                    let matches = if map == captured {
                        record.matches_unchanged()
                    } else {
                        record.matches(FontChains::BTree(&map))
                    };
                    matches.then_some(index)
                })
                .collect();
            assert_eq!(actual, expected);
        }
    }

    #[test]
    fn unknown_font_dependencies_remain_unknown_when_extended_and_recorded() {
        let map = BTreeMap::from([("requested|0|0".to_owned(), vec![0])]);
        let chains = FontChains::BTree(&map);
        let (_, known) = FontChainDependencies::capture(|| chains.get("requested|0|0"));
        assert!(known.matches(chains));
        assert!(FontChainDependencies::default().matches(chains));

        let mut unknown = FontChainDependencies::unknown();
        assert!(!unknown.matches(chains));
        assert!(!unknown.matches(FontChains::BTree(&BTreeMap::new())));
        unknown.extend(&known);
        assert!(!unknown.matches(chains));

        let mut merged = known;
        merged.extend(&unknown);
        assert!(!merged.matches(chains));
        let ((_, child), parent) = FontChainDependencies::capture(|| {
            FontChainDependencies::capture(|| {
                chains.get("requested|0|0");
                merged.record();
            })
        });
        assert!(!child.matches(chains));
        assert!(!parent.matches(chains));
    }
}
