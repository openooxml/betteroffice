use std::cell::RefCell;
use std::collections::btree_map::Entry;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use ooxml_text::measure::{FontChainDependencies, FontChains};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use unicode_segmentation::UnicodeSegmentation;

use crate::cell_layout::{nested_table_float_offset, nested_table_horizontal_offset};
use crate::display_list::{WatermarkIn, shape_text_insets};
use crate::floating_objects::{MIN_WRAP_SEGMENT_WIDTH, table_wrap_gaps};
use crate::paragraph_spacing::contextual_spacing_suppression;
use crate::table_grid::{
    ResolvedGridCell, content_only_column_widths, content_sized_columns, count_table_columns,
    fits_columns_to_words, grow_content_sized_columns, has_unknown_content_widths,
    legacy_preferred_width_px, preferred_width_px, resolve_cell_grid,
    resolve_content_fitted_column_widths_with_percentage_basis, table_percentage_basis,
    widen_columns_to_minimums,
};
use crate::types::{
    BlockExtent, BlockId, ChartExtent, ColumnLayout, FloatingTablePosition, ImageExtent,
    ImageRunPosition, LayoutBlock, MeasuredBlock, ParagraphBlock, ParagraphExtent,
    ParagraphSpacing, Run, SectionBreakType, ShapeBlock, ShapeExtent, TableBlock, TableCellExtent,
    TableExtent, TableRowExtent, TextBoxBlock, TextBoxExtent, TypesetBidiSlice,
    TypesetClusterAdvance, TypesetRow, TypesetRowSegment, TypesetRunAdvance,
};
use ooxml_text::{FontSlotUse, LineBox, LineSpacingRule, apply_spacing_rule};

const DEFAULT_CELL_PADDING_X: f64 = 7.0;
const DEFAULT_CELL_PADDING_Y: f64 = 0.0;
/// Zones one anchor frame may accumulate, matching the measurement layer's cap.
const MAX_ACTIVE_ZONES: usize = 200;

/// A shape the lowering placed by anchor rather than in the flow; an `inline`
/// wrap keeps it in the flow, as the bridge's `anchored_shape` decides.
fn anchored_shape(shape: &ShapeBlock) -> bool {
    shape.position.is_some()
        || shape
            .wrap_type
            .as_deref()
            .is_some_and(|wrap_type| wrap_type != "inline")
}

#[derive(Default)]
struct InlineShapeDependencies {
    entries: HashMap<Vec<u8>, FontChainDependencies, foldhash::fast::RandomState>,
    retained_bytes: usize,
}

impl InlineShapeDependencies {
    fn replay(&self, key: &[u8], chains: FontChains<'_>) -> bool {
        let Some(dependencies) = self.entries.get(key) else {
            return false;
        };
        if !dependencies.matches(chains) {
            return false;
        }
        dependencies.record();
        true
    }

    fn insert(&mut self, key: Vec<u8>, dependencies: FontChainDependencies) {
        if let Some(previous) = self.entries.remove(&key) {
            self.retained_bytes -= key.len() + previous.retained_bytes();
        }
        let weight = key.len() + dependencies.retained_bytes();
        if weight > MAX_EXTENT_CACHE_KEY_BYTES {
            return;
        }
        if self.entries.len() >= MAX_EXTENT_CACHE_ENTRIES
            || self.retained_bytes + weight > MAX_EXTENT_CACHE_KEY_BYTES
        {
            *self = Self::default();
        }
        self.retained_bytes += weight;
        self.entries.insert(key, dependencies);
    }
}

thread_local! {
    static INLINE_SHAPE_DEPENDENCIES: RefCell<InlineShapeDependencies> =
        RefCell::new(InlineShapeDependencies::default());
}

fn inline_shape_dependency_key(
    shape: &ShapeBlock,
    config: &MeasurementConfig,
    in_table_cell: bool,
) -> Option<Vec<u8>> {
    let mut key = Vec::new();
    crate::extent_key::encode(
        &mut key,
        &(
            shape,
            &config.defaults,
            &config.compat,
            config.authoritative_shaping,
            in_table_cell,
            crate::measure_font_cache_identity(&config.font_chains),
        ),
    )
    .ok()?;
    (key.len() <= MAX_EXTENT_KEY_BYTES).then_some(key)
}

fn measure_inline_shape_text(
    paragraph: &mut ParagraphBlock,
    config: &MeasurementConfig,
    in_table_cell: bool,
) -> Result<(), String> {
    for run in &mut paragraph.runs {
        let Run::Image(image) = run else {
            continue;
        };
        let Some(shape) = &mut image.inline_shape else {
            continue;
        };
        if shape.inner_text.as_ref().is_none_or(Vec::is_empty)
            && shape.nested_sequences.is_empty()
            && shape.children.is_empty()
        {
            shape.inner_measures = None;
            continue;
        }
        if let Some(key) = inline_shape_dependency_key(shape, config, in_table_cell)
            && INLINE_SHAPE_DEPENDENCIES.with(|cache| {
                cache
                    .borrow()
                    .replay(&key, FontChains::BTree(&config.font_chains))
            })
        {
            continue;
        }
        let (result, dependencies) =
            FontChainDependencies::capture(|| measure_shape(shape, config, in_table_cell));
        result?;
        if let Some(key) = inline_shape_dependency_key(shape, config, in_table_cell) {
            INLINE_SHAPE_DEPENDENCIES.with(|cache| cache.borrow_mut().insert(key, dependencies));
        }
    }
    Ok(())
}

/// An image run measurement skips as a float: it takes no room on the line.
fn floats_off_the_line(image: &crate::types::ImageRun) -> bool {
    image.position.is_some()
        && (image.display_mode.as_deref() == Some("float")
            || matches!(
                image.wrap_type.as_deref(),
                Some("square" | "tight" | "through")
            ))
}

#[derive(Clone, Copy, Debug)]
pub(crate) struct FloatStrip {
    pub(crate) left_offset: f64,
    pub(crate) available_width: f64,
}

#[derive(Clone, Debug)]
pub(crate) struct FloatingZone {
    pub(crate) left_margin: f64,
    pub(crate) right_margin: f64,
    pub(crate) top_y: f64,
    pub(crate) bottom_y: f64,
    /// Usable strips when the float sits inside the text column and text runs
    /// past it on both sides; empty means the side margins describe the zone.
    pub(crate) segments: Vec<FloatStrip>,
    pub(crate) full_width_block: bool,
}

#[derive(Clone, Debug)]
struct AnchoredFloatingZone {
    zone: FloatingZone,
    anchor_block_index: usize,
    margin_relative: bool,
}

#[derive(Clone, Debug)]
pub struct FloatPageGeometry {
    pub page_width: f64,
    pub margin_left: f64,
    pub page_height: f64,
    pub margin_top: f64,
    pub content_height: f64,
}

/// Float widths selected once for the complete document.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FloatWidthPolicy {
    FirstBlock,
    PerBlock,
}

impl FloatWidthPolicy {
    pub fn for_document<'a>(blocks: impl IntoIterator<Item = &'a LayoutBlock>) -> Self {
        if blocks.into_iter().any(|block| {
            matches!(block, LayoutBlock::SectionBreak(section) if section.is_self_describing())
        }) {
            Self::PerBlock
        } else {
            Self::FirstBlock
        }
    }

    fn resolve(self, default_width: f64, block_width: Option<f64>) -> f64 {
        match self {
            Self::FirstBlock => default_width,
            Self::PerBlock => block_width.unwrap_or(default_width),
        }
    }
}

const MAX_COLUMN_ZONE_Y: f64 = 10_000_000.0;

/// Paragraph-relative column slots selected by pagination.
#[derive(Clone, Debug, PartialEq)]
pub struct ColumnWidthBand {
    pub top: f64,
    pub bottom: f64,
    pub width: f64,
}

#[derive(Clone, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MeasurementConfig {
    #[serde(default)]
    pub font_chains: BTreeMap<String, Vec<u32>>,
    #[serde(default)]
    pub defaults: Value,
    #[serde(default)]
    pub compat: Value,
    #[serde(default = "default_true")]
    pub authoritative_shaping: bool,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FontRequirement {
    pub key: String,
    pub family: String,
    pub bold: bool,
    pub italic: bool,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub scripts: Vec<String>,
    #[serde(
        rename = "characterBits",
        skip_serializing_if = "FontCharacters::is_empty"
    )]
    pub characters: FontCharacters,
    /// Text runs that draw with this family and style.
    #[serde(skip_serializing_if = "is_zero_runs")]
    pub runs: u32,
    /// Families the host draws this one with, in order of preference, when it
    /// has no face of the family's own.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub alternates: Vec<String>,
    /// Whether only a face that really is the alternate may be used, not one
    /// that stands in for it: the usual stand-in already has the right widths.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub exact_alternates: bool,
}

fn is_zero_runs(runs: &u32) -> bool {
    *runs == 0
}

#[derive(Clone, Debug)]
pub struct FontCharacters([u32; 64]);

impl Default for FontCharacters {
    fn default() -> Self {
        Self([0; 64])
    }
}

impl FontCharacters {
    fn is_empty(&self) -> bool {
        self.0.iter().all(|&word| word == 0)
    }

    fn insert(&mut self, ch: char) {
        if let Some(index) = ooxml_text::font_store::base_latin_character_index(ch) {
            self.0[index / 32] |= 1 << (index % 32);
        }
    }

    fn extend(&mut self, other: &Self) {
        for (word, added) in self.0.iter_mut().zip(other.0) {
            *word |= added;
        }
    }

    pub fn iter(&self) -> impl Iterator<Item = char> + '_ {
        ooxml_text::font_store::BASE_LATIN_RANGES
            .into_iter()
            .flat_map(|(start, end)| (start..=end).filter_map(char::from_u32))
            .chain(ooxml_text::font_store::BASE_LATIN_ALIASES)
            .enumerate()
            .filter_map(|(index, ch)| (self.0[index / 32] & (1 << (index % 32)) != 0).then_some(ch))
    }
}

impl Serialize for FontCharacters {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        use std::fmt::Write;
        let length = self
            .0
            .iter()
            .rposition(|&word| word != 0)
            .map_or(0, |index| index + 1);
        let mut bits = String::with_capacity(length * 8);
        for word in &self.0[..length] {
            write!(bits, "{word:08x}").unwrap();
        }
        serializer.serialize_str(&bits)
    }
}

/// The fonts `blocks` need, text naming no family taking `default_family`, the family
/// measurement defaults to.
pub fn collect_font_requirements<'a>(
    blocks: impl IntoIterator<Item = &'a LayoutBlock>,
    default_family: &str,
) -> Vec<FontRequirement> {
    let mut collector = FontRequirementCollector::default();
    collector.collect(blocks, default_family);
    collector.finish().into_values().collect()
}

/// The fonts the text of `blocks` is measured with: [`collect_font_requirements`]
/// without the fonts only charts paint with, which no measurement depends on.
pub fn collect_measured_font_requirements<'a>(
    blocks: impl IntoIterator<Item = &'a LayoutBlock>,
    default_family: &str,
) -> Vec<FontRequirement> {
    let mut collector = FontRequirementCollector::default();
    collector.collect_measured(blocks, default_family);
    collector.finish_measured().into_values().collect()
}

/// The first family of a CSS family list, unquoted: the family a painter keys
/// a font shorthand by.
pub fn css_primary_family(families: &str) -> &str {
    let mut quote = None;
    let mut first = families;
    for (index, character) in families.char_indices() {
        match character {
            '\'' | '"' if quote == Some(character) => quote = None,
            '\'' | '"' if quote.is_none() => quote = Some(character),
            ',' if quote.is_none() => {
                first = &families[..index];
                break;
            }
            _ => {}
        }
    }
    first.trim().trim_matches(['\'', '"']).trim()
}

/// [`collect_font_requirements`] into `requirements`, keyed as it keys them,
/// for callers gathering several block runs without copying them. It keeps
/// every family the blocks name and the families those paint under, since a
/// later call may reach one; gather with a [`FontRequirementCollector`] to drop
/// the unused ones.
pub fn collect_font_requirements_into<'a>(
    blocks: impl IntoIterator<Item = &'a LayoutBlock>,
    default_family: &str,
    requirements: &mut BTreeMap<String, FontRequirement>,
) {
    let mut collector = FontRequirementCollector::default();
    collector.collect(blocks, default_family);
    collector.merge_named_into(requirements);
}

/// Fonts any revision preview may need. Returns false for script fallbacks or
/// numbered markers requiring exact collection. Keeps every named family.
pub fn collect_preview_font_requirements_into<'a>(
    blocks: impl IntoIterator<Item = &'a LayoutBlock>,
    default_family: &str,
    requirements: &mut BTreeMap<String, FontRequirement>,
) -> bool {
    let mut collector = FontRequirementCollector::default();
    let stable_markers = collector.collect_preview(blocks, default_family);
    collector.merge_named_into(requirements);
    stable_markers
        && requirements
            .values()
            .all(|requirement| requirement.scripts.is_empty())
}

/// Gathers the fonts of several block runs (a document's body, headers, footers
/// and notes) and keeps, once all are in, those measurement can reach, each with
/// the scripts of every run naming it in order, so dropping an unused slot keeps
/// fallback order.
#[derive(Default)]
pub struct FontRequirementCollector {
    named: BTreeMap<String, FontRequirement>,
    implicit: BTreeMap<String, FontRequirement>,
    used: HashSet<String>,
    preferred_cjk: Option<&'static str>,
    chart_families: HashSet<String>,
    runs: HashMap<String, u32>,
}

/// Distinct families charts may add to a document's requirements. Past it a page
/// painting another chart font fails alone when rasterized, where resolving
/// every font a hostile chart names could fail the whole document's layout.
const MAX_CHART_FONT_FAMILIES: usize = 64;

impl FontRequirementCollector {
    /// Puts the CJK script of the document's default East Asian language
    /// (`w:docDefaults` `w:lang/@w:eastAsia`) first among the CJK scripts a
    /// family gathers across paragraphs, so a stray paragraph of another CJK
    /// script does not give the document's own Han text its glyph forms. A
    /// document that names no CJK language prefers Simplified, the bucket Han
    /// without a language falls to.
    pub fn prefer_east_asian_language(&mut self, language: Option<&str>) {
        self.preferred_cjk = Some(
            language
                .and_then(ooxml_text::han_script_for_language)
                .unwrap_or("cjk-sc"),
        );
    }

    /// Adds the fonts `blocks` need, as [`collect_font_requirements`] does.
    pub fn collect<'a>(
        &mut self,
        blocks: impl IntoIterator<Item = &'a LayoutBlock>,
        default_family: &str,
    ) {
        for block in blocks {
            self.collect_measured([block], default_family);
            self.collect_charts(block);
        }
    }

    /// Adds the fonts `blocks` measure text with, as
    /// [`collect_measured_font_requirements`] does.
    pub fn collect_measured<'a>(
        &mut self,
        blocks: impl IntoIterator<Item = &'a LayoutBlock>,
        default_family: &str,
    ) {
        for block in blocks {
            walk_paragraphs(std::slice::from_ref(block), &mut |paragraph| {
                let scripts = paragraph_scripts(paragraph);
                collect_paragraph_font_requirements(paragraph, &scripts, default_family, self);
            });
        }
    }

    fn collect_charts(&mut self, block: &LayoutBlock) {
        walk_charts(std::slice::from_ref(block), &mut |chart| {
            self.collect_chart(chart);
        });
    }

    /// Every style chart text can resolve to: a chart's own and inherited
    /// `c:txPr` combine per field, and its default title is bold.
    fn collect_chart(&mut self, chart: &Value) {
        let mut text = ChartFontText::default();
        text.gather(chart, true);
        let scripts = ooxml_text::paragraph_scripts_with_languages(
            text.strings.iter().map(|string| (*string, None)),
            false,
        );
        let mut characters = FontCharacters::default();
        for ch in text.strings.iter().flat_map(|string| string.chars()) {
            characters.insert(ch);
        }
        let default = css_primary_family(ooxml_drawingml::chart::CHART_FONT_FAMILY);
        let italics: &[bool] = if text.italic {
            &[false, true]
        } else {
            &[false]
        };
        for family in std::iter::once(default).chain(text.fonts) {
            if !self.chart_families.contains(family) {
                if self.chart_families.len() >= MAX_CHART_FONT_FAMILIES {
                    continue;
                }
                self.chart_families.insert(family.to_owned());
            }
            for bold in [false, true] {
                for &italic in italics {
                    self.name(family, bold, italic, &scripts, true);
                    self.characters(family, bold, italic, characters.clone());
                }
            }
        }
    }

    /// Adds the face a text watermark stretched to its shape box paints with.
    pub fn collect_watermark(&mut self, watermark: &WatermarkIn) {
        let Some((text, family)) = watermark.boxed_text() else {
            return;
        };
        let scripts =
            ooxml_text::paragraph_scripts_with_languages(std::iter::once((text, None)), false);
        let mut characters = FontCharacters::default();
        for ch in text.chars() {
            characters.insert(ch);
        }
        self.name(family, false, false, &scripts, true);
        self.count_run(family, false, false);
        self.characters(family, false, false, characters);
    }

    /// Adds preview fonts and returns whether marker characters stay valid.
    pub fn collect_preview<'a>(
        &mut self,
        blocks: impl IntoIterator<Item = &'a LayoutBlock>,
        default_family: &str,
    ) -> bool {
        let blocks: Vec<&LayoutBlock> = blocks.into_iter().collect();
        let mut stable_markers = true;
        // A preview hiding the drawings that split a paragraph joins its segments.
        let mut segment_scripts = HashMap::<String, Vec<String>>::new();
        for block in &blocks {
            walk_paragraphs(std::slice::from_ref(*block), &mut |paragraph| {
                if let BlockId::Str(id) = &paragraph.id
                    && !id.is_empty()
                {
                    let scripts = segment_scripts.entry(id.clone()).or_default();
                    for script in paragraph_scripts_with_han_fallback(paragraph, true) {
                        if !scripts.contains(&script) {
                            scripts.push(script);
                        }
                    }
                }
            });
        }
        for block in blocks {
            self.collect_charts(block);
            walk_paragraphs(std::slice::from_ref(block), &mut |paragraph| {
                let scripts = match &paragraph.id {
                    BlockId::Str(id) if !id.is_empty() => segment_scripts[id].clone(),
                    _ => paragraph_scripts_with_han_fallback(paragraph, true),
                };
                collect_paragraph_font_requirements(paragraph, &scripts, default_family, self);
                let Some(attrs) = &paragraph.attrs else {
                    return;
                };
                stable_markers &= attrs.num_pr.is_none() || attrs.list_is_bullet == Some(true);
                if attrs.num_pr.is_none()
                    && attrs.list_marker.is_none()
                    && attrs.list_is_bullet.is_none()
                    && attrs.list_marker_hidden.is_none()
                    && attrs.list_marker_font_family.is_none()
                    && attrs.list_marker_font_size.is_none()
                    && attrs.list_marker_bold.is_none()
                    && attrs.list_marker_italic.is_none()
                    && attrs.list_marker_color.is_none()
                    && attrs.list_marker_suffix.is_none()
                    && attrs.list_marker_revision.is_none()
                {
                    return;
                }
                let default_family = attrs
                    .default_font_family
                    .as_deref()
                    .unwrap_or(default_family);
                let marker_style = (
                    attrs.list_marker_bold.unwrap_or(false),
                    attrs.list_marker_italic.unwrap_or(false),
                );
                let styles = if attrs.list_marker.is_none() {
                    &[(false, false), (true, false), (false, true), (true, true)][..]
                } else {
                    std::slice::from_ref(&marker_style)
                };
                let mut characters = FontCharacters::default();
                for ch in attrs.list_marker.as_deref().unwrap_or("").chars() {
                    characters.insert(ch);
                }
                for family in paragraph
                    .runs
                    .iter()
                    .filter_map(|run| {
                        let formatting = match run {
                            Run::Text(text) => &text.fmt,
                            Run::Tab(tab) => &tab.fmt,
                            Run::Field(field) => &field.fmt,
                            _ => return None,
                        };
                        formatting.font_family.as_deref()
                    })
                    .chain(std::iter::once(default_family))
                {
                    let family = attrs.list_marker_font_family.as_deref().unwrap_or(family);
                    for &(bold, italic) in styles {
                        self.name(family, bold, italic, &scripts, true);
                        self.characters(family, bold, italic, characters.clone());
                    }
                }
            });
        }
        stable_markers
    }

    /// The requirements measurement can reach, keyed as
    /// [`collect_font_requirements`] keys them, and the family a compound or
    /// quoted name paints under, which only the rasterizer looks up.
    pub fn finish(self) -> BTreeMap<String, FontRequirement> {
        self.finish_with(|_, _| {})
    }

    /// [`Self::finish`], and names the families that may draw each requirement whose own face is
    /// missing: those the document gives in `alternates`, by lowercase family.
    #[doc(hidden)]
    pub fn finish_with_alternates(
        self,
        alternates: Option<&BTreeMap<String, Vec<String>>>,
    ) -> BTreeMap<String, FontRequirement> {
        self.finish_with(|requirements, painted| {
            name_font_alternates(requirements, alternates, painted);
        })
    }

    fn finish_with(
        mut self,
        name: impl FnOnce(&mut BTreeMap<String, FontRequirement>, &BTreeSet<String>),
    ) -> BTreeMap<String, FontRequirement> {
        let preferred = self.preferred_cjk;
        let runs = std::mem::take(&mut self.runs);
        let mut requirements = BTreeMap::new();
        self.merge_into(&mut requirements);
        let painted = add_painted_aliases(&mut requirements);
        name(&mut requirements, &painted);
        prefer_cjk_script(&mut requirements, preferred);
        count_runs(&mut requirements, &runs);
        requirements
    }

    fn finish_measured(mut self) -> BTreeMap<String, FontRequirement> {
        let preferred = self.preferred_cjk;
        let runs = std::mem::take(&mut self.runs);
        let mut requirements = BTreeMap::new();
        self.merge_into(&mut requirements);
        prefer_cjk_script(&mut requirements, preferred);
        count_runs(&mut requirements, &runs);
        requirements
    }

    /// Merges every named requirement, with the families those paint under, and
    /// nothing else, as main collects them: an implicit entry kept here would
    /// lead the scripts a later call names.
    fn merge_named_into(mut self, requirements: &mut BTreeMap<String, FontRequirement>) {
        for (key, requirement) in &self.implicit {
            if let Some(named) = self.named.get_mut(key) {
                named.characters.extend(&requirement.characters);
            }
        }
        add_painted_aliases(&mut self.named);
        self.used.extend(self.named.keys().cloned());
        self.implicit.clear();
        self.merge_into(requirements);
    }

    fn merge_into(self, requirements: &mut BTreeMap<String, FontRequirement>) {
        let Self {
            mut named,
            implicit,
            used,
            preferred_cjk: _,
            chart_families: _,
            runs: _,
        } = self;
        for (key, requirement) in implicit {
            if let Some(named) = named.get_mut(&key) {
                named.characters.extend(&requirement.characters);
            } else {
                requirements
                    .entry(key)
                    .and_modify(|kept| kept.characters.extend(&requirement.characters))
                    .or_insert(requirement);
            }
        }
        for (key, requirement) in named {
            match requirements.entry(key) {
                Entry::Occupied(mut kept) => {
                    kept.get_mut().characters.extend(&requirement.characters);
                    let scripts = &mut kept.get_mut().scripts;
                    for script in requirement.scripts {
                        if !scripts.contains(&script) {
                            scripts.push(script);
                        }
                    }
                }
                Entry::Vacant(slot) if used.contains(slot.key()) => {
                    slot.insert(requirement);
                }
                Entry::Vacant(_) => {}
            }
        }
    }

    /// A family and style the text names, which measurement reaches when `reached`.
    fn name(&mut self, family: &str, bold: bool, italic: bool, scripts: &[String], reached: bool) {
        let key = add_font_requirement(family, bold, italic, scripts, &mut self.named);
        if reached {
            self.used.insert(key);
        }
    }

    /// A family and style measurement resolves a slot the text leaves unnamed to.
    fn count_run(&mut self, family: &str, bold: bool, italic: bool) {
        let key = format!(
            "{}|{}|{}",
            family.to_lowercase(),
            u8::from(bold),
            u8::from(italic)
        );
        *self.runs.entry(key).or_insert(0) += 1;
    }

    fn reach(&mut self, family: &str, bold: bool, italic: bool, scripts: &[String]) {
        let key = add_font_requirement(family, bold, italic, scripts, &mut self.implicit);
        self.used.insert(key);
    }

    fn characters(&mut self, family: &str, bold: bool, italic: bool, characters: FontCharacters) {
        let key = add_font_requirement(family, bold, italic, &[], &mut self.implicit);
        self.implicit
            .get_mut(&key)
            .unwrap()
            .characters
            .extend(&characters);
    }
}

/// The family measurement gives text naming none: `defaults.fontFamily`, else Calibri.
pub fn default_font_family(defaults: &Value) -> &str {
    defaults
        .get("fontFamily")
        .and_then(Value::as_str)
        .unwrap_or("Calibri")
}

/// Whether any line of `extents` carries synthetic metrics because measuring it failed.
pub fn measured_synthetically<'a>(extents: impl IntoIterator<Item = &'a BlockExtent>) -> bool {
    fn synthetic(lines: &[crate::types::TypesetRow]) -> bool {
        lines
            .iter()
            .any(|line| line.synthetic_fallback == Some(true))
    }
    fn block(extent: &BlockExtent) -> bool {
        match extent {
            BlockExtent::Paragraph(paragraph) => synthetic(&paragraph.lines),
            BlockExtent::Table(table) => table
                .rows
                .iter()
                .flat_map(|row| &row.cells)
                .flat_map(|cell| &cell.blocks)
                .any(block),
            BlockExtent::TextBox(text_box) => text_box
                .inner_measures
                .iter()
                .any(|paragraph| synthetic(&paragraph.lines)),
            _ => false,
        }
    }
    extents.into_iter().any(block)
}

/// What chart text paints with, read off a chart's JSON whatever part of the
/// chart carries it.
#[derive(Default)]
struct ChartFontText<'a> {
    fonts: BTreeSet<&'a str>,
    italic: bool,
    strings: Vec<&'a str>,
}

impl<'a> ChartFontText<'a> {
    /// Styles under `points` are kept in the part but never painted: labels
    /// style per series, so they add text and no fonts.
    fn gather(&mut self, value: &'a Value, painted: bool) {
        match value {
            Value::String(string) => self.strings.push(string),
            Value::Array(items) => items.iter().for_each(|item| self.gather(item, painted)),
            Value::Object(fields) => {
                for (key, field) in fields {
                    match (key.as_str(), field) {
                        ("font", Value::String(font)) if painted => {
                            let font = css_primary_family(font);
                            if !font.is_empty() {
                                self.fonts.insert(font);
                            }
                        }
                        ("italic", Value::Bool(true)) if painted => self.italic = true,
                        ("points", _) => self.gather(field, false),
                        _ => self.gather(field, painted),
                    }
                }
            }
            _ => {}
        }
    }
}

/// The charts of `blocks`, whether blocks of their own or inline in a paragraph.
fn walk_charts(blocks: &[LayoutBlock], visit: &mut impl FnMut(&Value)) {
    fn chart_blocks(blocks: &[LayoutBlock], visit: &mut impl FnMut(&Value)) {
        for block in blocks {
            match block {
                LayoutBlock::Chart(chart) => visit(&chart.chart),
                LayoutBlock::Table(table) => {
                    for row in &table.rows {
                        for cell in &row.cells {
                            chart_blocks(&cell.blocks, visit);
                        }
                    }
                }
                _ => {}
            }
        }
    }
    chart_blocks(blocks, visit);
    walk_paragraphs(blocks, &mut |paragraph| {
        for run in &paragraph.runs {
            if let Run::Image(image) = run
                && let Some(chart) = &image.inline_chart
            {
                visit(&chart.chart);
            }
        }
    });
}

fn walk_paragraphs(blocks: &[LayoutBlock], visit: &mut impl FnMut(&ParagraphBlock)) {
    for block in blocks {
        match block {
            LayoutBlock::Paragraph(paragraph) => walk_paragraph_contents(paragraph, visit),
            LayoutBlock::Table(table) => {
                for row in &table.rows {
                    for cell in &row.cells {
                        walk_paragraphs(&cell.blocks, visit);
                    }
                }
            }
            LayoutBlock::TextBox(text_box) => {
                for paragraph in &text_box.content {
                    walk_paragraph_contents(paragraph, visit);
                }
            }
            LayoutBlock::Shape(shape) => walk_shape_paragraphs(shape, visit),
            _ => {}
        }
    }
}

fn walk_paragraph_contents(paragraph: &ParagraphBlock, visit: &mut impl FnMut(&ParagraphBlock)) {
    visit(paragraph);
    for run in &paragraph.runs {
        if let Run::Image(image) = run
            && let Some(shape) = &image.inline_shape
        {
            walk_shape_paragraphs(shape, visit);
        }
    }
}

fn walk_shape_paragraphs(shape: &ShapeBlock, visit: &mut impl FnMut(&ParagraphBlock)) {
    if let Some(paragraphs) = &shape.inner_text {
        for paragraph in paragraphs {
            walk_paragraph_contents(paragraph, visit);
        }
    }
    for child in &shape.children {
        walk_shape_paragraphs(child, visit);
    }
}

fn count_runs(requirements: &mut BTreeMap<String, FontRequirement>, runs: &HashMap<String, u32>) {
    for (key, requirement) in requirements {
        requirement.runs = runs.get(key).copied().unwrap_or(0);
    }
}

fn font_requirement_key(family: &str, bold: bool, italic: bool) -> String {
    format!(
        "{}|{}|{}",
        family.to_lowercase(),
        u8::from(bold),
        u8::from(italic)
    )
}

fn add_font_requirement(
    family: &str,
    bold: bool,
    italic: bool,
    scripts: &[String],
    requirements: &mut BTreeMap<String, FontRequirement>,
) -> String {
    let key = font_requirement_key(family, bold, italic);
    let requirement = requirements
        .entry(key.clone())
        .or_insert_with(|| FontRequirement {
            key: key.clone(),
            family: family.to_owned(),
            bold,
            italic,
            scripts: Vec::new(),
            characters: FontCharacters::default(),
            runs: 0,
            alternates: Vec::new(),
            exact_alternates: false,
        });
    for script in scripts {
        if !requirement.scripts.contains(script) {
            requirement.scripts.push(script.clone());
        }
    }
    key
}

/// Names every family and style `paragraph` names and reaches those measurement
/// takes an unnamed slot from.
fn collect_paragraph_font_requirements(
    paragraph: &ParagraphBlock,
    scripts: &[String],
    fallback_family: &str,
    collector: &mut FontRequirementCollector,
) {
    use ooxml_text::math::MathItem;

    let default_family = paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.default_font_family.as_deref())
        .unwrap_or(fallback_family);
    collector.name(default_family, false, false, scripts, true);
    for run in &paragraph.runs {
        let (formatting, text) = match run {
            Run::Text(text) => (&text.fmt, Some(text)),
            Run::Tab(tab) => (&tab.fmt, None),
            Run::Field(field) => (&field.fmt, None),
            Run::Image(image) => {
                let Some(math) = &image.inline_math else {
                    continue;
                };
                for item in &math.items {
                    if let MathItem::Glyph {
                        text, bold, italic, ..
                    } = item
                    {
                        let scripts =
                            ooxml_text::paragraph_scripts_with_han_fallback([text.as_str()], false);
                        collector.name("Cambria Math", *bold, *italic, &scripts, true);
                    }
                }
                continue;
            }
            _ => continue,
        };
        let include_regular = text.is_some();
        let bold = formatting.bold.unwrap_or(false);
        let italic = formatting.italic.unwrap_or(false);
        let slots = formatting.font_slots.as_ref();
        let complex_script = formatting.complex_script.unwrap_or(false);
        let content = match run {
            Run::Text(text) => text.text.as_str(),
            Run::Field(field) => field
                .fallback
                .as_deref()
                .filter(|text| !text.is_empty())
                .unwrap_or("1"),
            _ => "",
        };
        let hint = slots.and_then(|slots| slots.hint.as_deref()) == Some("eastAsia");
        let mut characters: [FontCharacters; 4] =
            std::array::from_fn(|_| FontCharacters::default());
        let mut slot_use = FontSlotUse::default();
        let mut slot_seen = [false; 4];
        for (ch, slot) in
            ooxml_text::font_slot_characters(content, complex_script && text.is_some(), hint)
        {
            slot_seen[slot] = true;
            if text.is_some() {
                slot_use.east_asia |= slot == 2;
                slot_use.complex_script |= slot == 3;
            }
            if formatting.all_caps != Some(true) || text.is_none() {
                characters[slot].insert(ch);
            }
            if text.is_some()
                && (formatting.all_caps == Some(true) || formatting.small_caps == Some(true))
            {
                let language = formatting
                    .language
                    .as_ref()
                    .and_then(|language| match slot {
                        2 => language.east_asia.as_deref().or(language.latin.as_deref()),
                        3 => language.bidi.as_deref().or(language.latin.as_deref()),
                        _ => language.latin.as_deref(),
                    });
                for upper in ooxml_text::uppercase_for_language(ch, language) {
                    characters[slot].insert(upper);
                }
            }
        }
        // Text typed into a complex-script run measures with its cs slot too.
        slot_use.complex_script |= complex_script;
        let cs_bold = formatting.bold_cs.unwrap_or(bold);
        let cs_italic = formatting.italic_cs.unwrap_or(italic);
        let mut name = |family: &str, bold: bool, italic: bool, reached: bool| {
            collector.name(family, bold, italic, scripts, reached);
            if include_regular {
                collector.name(family, false, false, scripts, reached);
            }
        };
        name(
            formatting.font_family.as_deref().unwrap_or(default_family),
            bold,
            italic,
            true,
        );
        if let Some(slots) = slots {
            for (family, bold, italic, reached) in [
                (slots.ascii.as_deref(), bold, italic, true),
                (slots.h_ansi.as_deref(), bold, italic, true),
                (slots.east_asia.as_deref(), bold, italic, slot_use.east_asia),
                (
                    slots.cs.as_deref(),
                    cs_bold,
                    cs_italic,
                    slot_use.complex_script,
                ),
            ] {
                if let Some(family) = family {
                    name(family, bold, italic, reached);
                }
            }
        }
        // What measurement takes a slot the run leaves unnamed from
        // (`family_for_slot` in ooxml-text).
        let run_family = formatting.font_family.as_deref().unwrap_or(fallback_family);
        let text_unnamed = slots
            .and_then(|slots| slots.h_ansi.as_deref().or(slots.ascii.as_deref()))
            .unwrap_or(run_family);
        let unnamed = if text.is_some() {
            text_unnamed
        } else {
            run_family
        };
        collector.reach(unnamed, bold, italic, scripts);
        // An empty text run takes its metrics from the run's family alone.
        collector.reach(run_family, bold, italic, scripts);
        if slot_use.east_asia {
            collector.reach(
                slots
                    .and_then(|slots| slots.east_asia.as_deref())
                    .unwrap_or(unnamed),
                bold,
                italic,
                scripts,
            );
        }
        // Text typed into a tab's or field's complex-script run resolves as text does.
        if slot_use.complex_script {
            collector.reach(
                slots
                    .and_then(|slots| slots.cs.as_deref())
                    .unwrap_or(text_unnamed),
                cs_bold,
                cs_italic,
                scripts,
            );
        }
        for (slot, characters) in characters.into_iter().enumerate() {
            if characters.is_empty() {
                continue;
            }
            let selected = slots.and_then(|slots| match slot {
                0 => slots.ascii.as_deref(),
                1 => slots.h_ansi.as_deref(),
                2 => slots.east_asia.as_deref(),
                _ => slots.cs.as_deref(),
            });
            let family = if text.is_some() {
                selected.unwrap_or(text_unnamed)
            } else {
                run_family
            };
            let (bold, italic) = if text.is_some() && slot == 3 {
                (cs_bold, cs_italic)
            } else {
                (bold, italic)
            };
            collector.characters(family, bold, italic, characters);
        }
        if text.is_some() {
            let mut drawn: Vec<(String, bool, bool)> = Vec::new();
            for slot in (0..4).filter(|slot| slot_seen[*slot]) {
                let selected = slots.and_then(|slots| match slot {
                    0 => slots.ascii.as_deref(),
                    1 => slots.h_ansi.as_deref(),
                    2 => slots.east_asia.as_deref(),
                    _ => slots.cs.as_deref(),
                });
                let family = selected.unwrap_or(text_unnamed);
                let (bold, italic) = if slot == 3 {
                    (cs_bold, cs_italic)
                } else {
                    (bold, italic)
                };
                let key = (family.to_lowercase(), bold, italic);
                if !drawn.contains(&key) {
                    collector.count_run(family, bold, italic);
                    drawn.push(key);
                }
            }
        }
    }
    if let Some(attrs) = &paragraph.attrs
        && attrs
            .list_marker
            .as_deref()
            .is_some_and(|marker| !marker.is_empty())
        && attrs.list_marker_hidden != Some(true)
    {
        let first_run_family = paragraph.runs.iter().find_map(|run| match run {
            Run::Text(text) => text.fmt.font_family.as_deref(),
            _ => None,
        });
        collector.name(
            attrs
                .list_marker_font_family
                .as_deref()
                .or(first_run_family)
                .unwrap_or(default_family),
            attrs.list_marker_bold.unwrap_or(false),
            attrs.list_marker_italic.unwrap_or(false),
            scripts,
            false,
        );
        let first_text_run = paragraph.runs.iter().find_map(|run| match run {
            Run::Text(text) => Some(text),
            _ => None,
        });
        collector.reach(
            attrs
                .list_marker_font_family
                .as_deref()
                .or_else(|| first_text_run.and_then(|text| text.fmt.font_family.as_deref()))
                .unwrap_or(default_family),
            attrs.list_marker_bold.unwrap_or(false),
            attrs.list_marker_italic.unwrap_or(false),
            scripts,
        );
        let family = attrs
            .list_marker_font_family
            .as_deref()
            .or_else(|| first_text_run.and_then(|text| text.fmt.font_family.as_deref()))
            .unwrap_or(default_family);
        let mut characters = FontCharacters::default();
        for ch in attrs.list_marker.as_deref().unwrap_or("").chars() {
            characters.insert(ch);
        }
        let bold = attrs.list_marker_bold.unwrap_or(false);
        let italic = attrs.list_marker_italic.unwrap_or(false);
        if attrs.list_marker_font_family.is_none()
            && let Some(painted) = attrs.default_font_family.as_deref()
            && painted != family
        {
            collector.name(painted, bold, italic, scripts, false);
            collector.reach(painted, bold, italic, scripts);
            collector.characters(painted, bold, italic, characters.clone());
        }
        collector.characters(family, bold, italic, characters);
    }
}

/// Names the families that may draw each requirement whose own face is missing:
/// those the document gives in `alternates`, by lowercase family. A compound
/// name and the one it is painted under, whose key is in `painted`, have none:
/// measured and painted by their own names, they could take different faces.
fn name_font_alternates(
    requirements: &mut BTreeMap<String, FontRequirement>,
    alternates: Option<&BTreeMap<String, Vec<String>>>,
    painted: &BTreeSet<String>,
) {
    for (key, requirement) in requirements {
        if painted.contains(key) || css_primary_family(&requirement.family) != requirement.family {
            continue;
        }
        let family = requirement.family.trim().to_lowercase();
        if family == "aptos narrow" {
            requirement.alternates = vec!["Calibri".to_owned()];
            requirement.exact_alternates = true;
        } else if let Some(names) = alternates.and_then(|known| known.get(&family)) {
            requirement.alternates.clone_from(names);
        }
    }
}

/// Adds the family each compound or quoted name paints under, which only the
/// rasterizer looks up. Returns the keys of those families.
fn add_painted_aliases(requirements: &mut BTreeMap<String, FontRequirement>) -> BTreeSet<String> {
    let mut keys = BTreeSet::new();
    let painted: Vec<FontRequirement> = requirements
        .values()
        .filter(|requirement| {
            let family = css_primary_family(&requirement.family);
            family != requirement.family && !family.is_empty()
        })
        .cloned()
        .collect();
    for requirement in painted {
        let key = add_font_requirement(
            css_primary_family(&requirement.family),
            requirement.bold,
            requirement.italic,
            &requirement.scripts,
            requirements,
        );
        requirements
            .get_mut(&key)
            .unwrap()
            .characters
            .extend(&requirement.characters);
        keys.insert(key);
    }
    keys
}

fn prefer_cjk_script(
    requirements: &mut BTreeMap<String, FontRequirement>,
    preferred: Option<&str>,
) {
    if let Some(preferred) = preferred {
        for requirement in requirements.values_mut() {
            prefer_script(&mut requirement.scripts, preferred);
        }
    }
}

/// Moves `preferred` ahead of the other CJK scripts in `scripts`, keeping every
/// other script where it was.
fn prefer_script(scripts: &mut Vec<String>, preferred: &str) {
    let Some(at) = scripts.iter().position(|script| script == preferred) else {
        return;
    };
    let Some(first_cjk) = scripts.iter().position(|script| script.starts_with("cjk-")) else {
        return;
    };
    if first_cjk < at {
        let script = scripts.remove(at);
        scripts.insert(first_cjk, script);
    }
}

fn paragraph_scripts(paragraph: &ParagraphBlock) -> Vec<String> {
    paragraph_scripts_with_han_fallback(paragraph, false)
}

fn paragraph_scripts_with_han_fallback(
    paragraph: &ParagraphBlock,
    include_han_fallback: bool,
) -> Vec<String> {
    ooxml_text::paragraph_scripts_with_languages(
        paragraph.runs.iter().filter_map(|run| match run {
            Run::Text(text) => Some((
                text.text.as_str(),
                text.fmt
                    .language
                    .as_ref()
                    .and_then(|language| language.east_asia.as_deref()),
            )),
            _ => None,
        }),
        include_han_fallback,
    )
}

fn default_true() -> bool {
    true
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct TableMeasurementFrame {
    pub horizontal_frame: Option<crate::types::HorizontalFrame>,
    /// Width of the page `horizontal_frame` was placed on; page-relative
    /// floats resolve against it, not against the first section's page.
    pub page_width: Option<f64>,
    pub section_width_known: bool,
    pub allow_side_switch: bool,
}

impl From<bool> for TableMeasurementFrame {
    fn from(frame: bool) -> Self {
        Self {
            horizontal_frame: None,
            page_width: None,
            section_width_known: frame,
            allow_side_switch: frame,
        }
    }
}

pub fn measure_blocks(
    blocks: &mut [LayoutBlock],
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<Vec<BlockExtent>, String> {
    blocks
        .iter_mut()
        .map(|block| measure_block(block, content_width, config))
        .collect()
}

pub fn measure_blocks_without_table_compat_shift(
    blocks: &mut [LayoutBlock],
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<Vec<BlockExtent>, String> {
    let measurement = TableCellMeasurement {
        config,
        suppress_contextual_spacing: false,
        cell_margin_right: None,
    };
    blocks
        .iter_mut()
        .map(|block| measurement.measure_block(block, content_width, false, Default::default()))
        .collect()
}

/// Whether any block anchors a floating zone (wrapped image, floating table,
/// or text box). Callers use this to gate float-free fast paths; extraction is
/// a read-only scan of the same zones `measure_blocks_with_floats` consumes.
pub fn has_floating_zones(
    blocks: &[LayoutBlock],
    content_width: f64,
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
) -> Result<bool, String> {
    Ok(!extract_floating_zones(
        blocks,
        content_width,
        &[],
        &[],
        config,
        page_geometry,
        &BTreeMap::new(),
    )?
    .is_empty())
}

pub fn measure_blocks_with_floats(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
) -> Result<Vec<BlockExtent>, String> {
    measure_blocks_with_shape_offsets(blocks, widths, config, page_geometry, &BTreeMap::new())
}

pub fn measure_blocks_with_shape_offsets(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    shape_offsets: &BTreeMap<usize, f64>,
) -> Result<Vec<BlockExtent>, String> {
    measure_blocks_with_table_wrap_frames(blocks, widths, &[], config, page_geometry, shape_offsets)
}

/// Float measurement with known single-column table frames.
pub fn measure_blocks_with_table_wrap_frames(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    table_wrap_frames: &[bool],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    shape_offsets: &BTreeMap<usize, f64>,
) -> Result<Vec<BlockExtent>, String> {
    measure_blocks_with_table_frames(
        blocks,
        widths,
        table_wrap_frames,
        config,
        page_geometry,
        shape_offsets,
    )
}

pub fn measure_blocks_with_table_frames(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    table_frames: &[impl Copy + Into<TableMeasurementFrame>],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    shape_offsets: &BTreeMap<usize, f64>,
) -> Result<Vec<BlockExtent>, String> {
    measure_blocks_with_column_frames(
        blocks,
        widths,
        table_frames,
        config,
        page_geometry,
        shape_offsets,
        &BTreeMap::new(),
    )
}

/// Measures flow in pagination's column slots.
pub fn measure_blocks_with_column_frames(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    table_frames: &[impl Copy + Into<TableMeasurementFrame>],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    shape_offsets: &BTreeMap<usize, f64>,
    column_bands: &BTreeMap<usize, Vec<ColumnWidthBand>>,
) -> Result<Vec<BlockExtent>, String> {
    let default_width = widths.first().copied().unwrap_or(0.0);
    let (extracted, _) = extract_floating_zones_recorded(
        blocks,
        default_width,
        widths,
        FloatWidthPolicy::for_document(blocks.iter()),
        table_frames,
        config,
        page_geometry,
        shape_offsets,
        false,
    )?;
    let (paragraph_zones, zones_by_anchor) = group_floating_zones(extracted);
    let marks = section_break_marks(blocks);
    if column_bands.is_empty() {
        return measure_float_flow(
            blocks,
            widths,
            default_width,
            config,
            &paragraph_zones,
            &zones_by_anchor,
            &marks,
        );
    }
    let mut flow = FlowState::default();
    blocks
        .iter_mut()
        .enumerate()
        .map(|(index, block)| {
            crate::progress::tick();
            flow.measure(
                index,
                block,
                widths,
                default_width,
                config,
                &paragraph_zones,
                &zones_by_anchor,
                &marks,
                column_bands.get(&index).map(Vec::as_slice),
            )
        })
        .collect()
}

/// Whether float measurement clears its floating zones at `block`: page,
/// column and section breaks and a paragraph that breaks the page before it.
pub fn resets_float_flow(block: &LayoutBlock) -> bool {
    matches!(
        block,
        LayoutBlock::PageBreak(_) | LayoutBlock::ColumnBreak(_) | LayoutBlock::SectionBreak(_)
    ) || crate::keep_together::paragraph_breaks_before(block)
}

/// `(anchors a floating zone, anchors a margin-relative one)` for `blocks`.
/// Margin-relative zones are shared across the document; paragraph-relative
/// ones never reach past the next [`resets_float_flow`] block.
pub fn floating_zone_kinds(
    blocks: &[LayoutBlock],
    content_width: f64,
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
) -> Result<(bool, bool), String> {
    floating_zone_kinds_with_width_policy(
        blocks,
        content_width,
        &[],
        FloatWidthPolicy::for_document(blocks.iter()),
        config,
        page_geometry,
    )
}

pub fn floating_zone_kinds_with_width_policy(
    blocks: &[LayoutBlock],
    content_width: f64,
    widths: &[f64],
    width_policy: FloatWidthPolicy,
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
) -> Result<(bool, bool), String> {
    floating_zone_kinds_with_column_frames(
        blocks,
        content_width,
        widths,
        width_policy,
        &[],
        config,
        page_geometry,
    )
}

#[doc(hidden)]
pub fn floating_zone_kinds_with_column_frames(
    blocks: &[LayoutBlock],
    content_width: f64,
    widths: &[f64],
    width_policy: FloatWidthPolicy,
    frames: &[TableMeasurementFrame],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
) -> Result<(bool, bool), String> {
    let (zones, _) = extract_floating_zones_recorded(
        blocks,
        content_width,
        widths,
        width_policy,
        frames,
        config,
        page_geometry,
        &BTreeMap::new(),
        false,
    )?;
    Ok((
        !zones.is_empty(),
        zones.iter().any(|zone| zone.margin_relative),
    ))
}

/// Float-aware extents for one flow segment, equal to what
/// [`measure_blocks_with_floats`] gives those blocks within their document
/// when it has no margin-relative zones. The segment starts at the document
/// start or a [`resets_float_flow`] block and stops before the next one;
/// `default_width` and `section_break_marks` come from the whole document.
/// `Ok(None)` when the segment anchors a margin-relative zone.
pub fn measure_float_segment(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    default_width: f64,
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    section_break_marks: &[bool],
) -> Result<Option<Vec<BlockExtent>>, String> {
    measure_float_segment_with_table_wrap_frames(
        blocks,
        widths,
        default_width,
        &[],
        config,
        page_geometry,
        section_break_marks,
    )
}

/// Segment measurement with known single-column table frames.
pub fn measure_float_segment_with_table_wrap_frames(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    default_width: f64,
    table_wrap_frames: &[bool],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    section_break_marks: &[bool],
) -> Result<Option<Vec<BlockExtent>>, String> {
    measure_float_segment_with_font_dependencies(
        blocks,
        widths,
        default_width,
        table_wrap_frames,
        config,
        page_geometry,
        section_break_marks,
    )
    .map(|measured| measured.map(|(extents, _)| extents))
}

pub fn measure_float_segment_with_font_dependencies(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    default_width: f64,
    table_wrap_frames: &[bool],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    section_break_marks: &[bool],
) -> Result<Option<(Vec<BlockExtent>, Vec<FontChainDependencies>)>, String> {
    measure_float_segment_with_table_frames(
        blocks,
        widths,
        default_width,
        table_wrap_frames,
        config,
        page_geometry,
        section_break_marks,
    )
}

pub fn measure_float_segment_with_table_frames(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    default_width: f64,
    table_frames: &[impl Copy + Into<TableMeasurementFrame>],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    section_break_marks: &[bool],
) -> Result<Option<(Vec<BlockExtent>, Vec<FontChainDependencies>)>, String> {
    let width_policy = FloatWidthPolicy::for_document(blocks.iter());
    measure_float_segment_with_width_policy(
        blocks,
        widths,
        default_width,
        width_policy,
        table_frames,
        config,
        page_geometry,
        section_break_marks,
    )
}

/// Measures a segment using its complete document's float width policy.
#[allow(clippy::too_many_arguments)]
pub fn measure_float_segment_with_width_policy(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    default_width: f64,
    width_policy: FloatWidthPolicy,
    table_frames: &[impl Copy + Into<TableMeasurementFrame>],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    section_break_marks: &[bool],
) -> Result<Option<(Vec<BlockExtent>, Vec<FontChainDependencies>)>, String> {
    let (extracted, zone_dependencies) = extract_floating_zones_recorded(
        blocks,
        default_width,
        widths,
        width_policy,
        table_frames,
        config,
        page_geometry,
        &BTreeMap::new(),
        true,
    )?;
    if extracted.iter().any(|zone| zone.margin_relative) {
        return Ok(None);
    }
    let (paragraph_zones, zones_by_anchor) = group_floating_zones(extracted);
    measure_float_flow_recorded(
        blocks,
        widths,
        default_width,
        config,
        &paragraph_zones,
        &zones_by_anchor,
        section_break_marks,
        &zone_dependencies,
    )
    .map(Some)
}

type ParagraphZones = BTreeMap<usize, Vec<FloatingZone>>;
type AnchorZones = HashMap<usize, Vec<FloatingZone>>;

fn group_floating_zones(extracted: Vec<AnchoredFloatingZone>) -> (ParagraphZones, AnchorZones) {
    let mut margin_groups = BTreeMap::<u64, Vec<AnchoredFloatingZone>>::new();
    let mut paragraph_zones = ParagraphZones::new();
    for anchored in extracted {
        if anchored.margin_relative {
            margin_groups
                .entry(anchored.zone.top_y.to_bits())
                .or_default()
                .push(anchored);
        } else {
            paragraph_zones
                .entry(anchored.anchor_block_index)
                .or_default()
                .push(anchored.zone);
        }
    }
    let mut zones_by_anchor = AnchorZones::new();
    for group in margin_groups.into_values() {
        let earliest = group
            .iter()
            .map(|anchored| anchored.anchor_block_index)
            .min()
            .unwrap_or(0);
        for anchored in group {
            let anchor = if anchored.zone.full_width_block {
                0
            } else {
                earliest
            };
            zones_by_anchor
                .entry(anchor)
                .or_default()
                .push(anchored.zone);
        }
    }
    (paragraph_zones, zones_by_anchor)
}

/// Bare paragraph marks that carry a section break and print no line.
pub fn section_break_marks(blocks: &[LayoutBlock]) -> Vec<bool> {
    blocks
        .iter()
        .enumerate()
        .map(|(index, block)| {
            is_section_break_mark(
                block,
                index
                    .checked_sub(1)
                    .and_then(|previous| blocks.get(previous)),
                blocks.get(index + 1),
            )
        })
        .collect()
}

pub fn is_section_break_mark(
    block: &LayoutBlock,
    previous: Option<&LayoutBlock>,
    next: Option<&LayoutBlock>,
) -> bool {
    matches!(block, LayoutBlock::Paragraph(paragraph) if paragraph.runs.is_empty())
        && matches!(next, Some(LayoutBlock::SectionBreak(_)))
        && previous.is_some_and(|block| !matches!(block, LayoutBlock::SectionBreak(_)))
}

pub(crate) fn is_collapsible_section_mark(
    block: &LayoutBlock,
    previous: Option<&LayoutBlock>,
    next: Option<&LayoutBlock>,
    incoming_type: Option<SectionBreakType>,
    incoming_columns: Option<&ColumnLayout>,
) -> bool {
    if !is_section_break_mark(block, previous, next)
        || crate::break_policy::breaks_before_block(block).is_some()
        || incoming_columns.is_some_and(|columns| columns.count > 1.0)
        || !matches!(
            incoming_type.unwrap_or(SectionBreakType::NextPage),
            SectionBreakType::NextPage | SectionBreakType::OddPage | SectionBreakType::EvenPage
        )
    {
        return false;
    }
    let LayoutBlock::Paragraph(paragraph) = block else {
        return false;
    };
    let Some(LayoutBlock::SectionBreak(ending)) = next else {
        return false;
    };
    if paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.has_source_content)
        == Some(true)
        || ending
            .columns
            .as_ref()
            .is_some_and(|columns| columns.count > 1.0)
    {
        return false;
    }
    if let Some(LayoutBlock::PageBreak(page_break)) = previous {
        return page_break.section_mark_ineligible != Some(true);
    }
    !matches!(previous, Some(LayoutBlock::ColumnBreak(_)))
        && ending.break_type.unwrap_or(SectionBreakType::NextPage) == SectionBreakType::NextPage
        && match incoming_type.unwrap_or(SectionBreakType::NextPage) {
            SectionBreakType::NextPage => true,
            SectionBreakType::OddPage => paragraph
                .attrs
                .as_ref()
                .is_none_or(|attrs| attrs.borders.is_none()),
            _ => false,
        }
}

pub(crate) fn measured_section_break_mark(
    measured: &[MeasuredBlock],
    index: usize,
    incoming_type: Option<SectionBreakType>,
    incoming_columns: Option<&ColumnLayout>,
) -> bool {
    matches!(&measured[index].measure, BlockExtent::Paragraph(measure) if measure.lines.is_empty())
        && is_collapsible_section_mark(
            &measured[index].block,
            index
                .checked_sub(1)
                .and_then(|previous| measured.get(previous))
                .map(|mb| &mb.block),
            measured.get(index + 1).map(|mb| &mb.block),
            incoming_type,
            incoming_columns,
        )
}

pub(crate) fn measured_section_break_marks(
    measured: &[MeasuredBlock],
    final_type: Option<SectionBreakType>,
    final_columns: Option<&ColumnLayout>,
) -> Vec<bool> {
    let mut next_section: Option<&crate::types::SectionBreakBlock> = None;
    let mut incoming_type = final_type;
    let mut incoming_columns = final_columns;
    let mut marks = vec![false; measured.len()];
    for index in (0..measured.len()).rev() {
        if let LayoutBlock::SectionBreak(section) = &measured[index].block {
            incoming_type = next_section.map_or(final_type, |section| section.break_type);
            incoming_columns =
                next_section.map_or(final_columns, |section| section.columns.as_ref());
            next_section = Some(section);
        }
        marks[index] =
            measured_section_break_mark(measured, index, incoming_type, incoming_columns);
    }
    marks
}

fn measure_float_flow(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    default_width: f64,
    config: &MeasurementConfig,
    paragraph_zones: &ParagraphZones,
    zones_by_anchor: &AnchorZones,
    section_break_marks: &[bool],
) -> Result<Vec<BlockExtent>, String> {
    let mut flow = FlowState::default();
    let mut measured = Vec::with_capacity(blocks.len());
    for (index, block) in blocks.iter_mut().enumerate() {
        measured.push(flow.measure(
            index,
            block,
            widths,
            default_width,
            config,
            paragraph_zones,
            zones_by_anchor,
            section_break_marks,
            None,
        )?);
    }
    Ok(measured)
}

#[allow(clippy::too_many_arguments)]
fn measure_float_flow_recorded(
    blocks: &mut [LayoutBlock],
    widths: &[f64],
    default_width: f64,
    config: &MeasurementConfig,
    paragraph_zones: &ParagraphZones,
    zones_by_anchor: &AnchorZones,
    section_break_marks: &[bool],
    zone_dependencies: &[FontChainDependencies],
) -> Result<(Vec<BlockExtent>, Vec<FontChainDependencies>), String> {
    let mut flow = FlowState::default();
    let mut measured = Vec::with_capacity(blocks.len());
    let mut dependencies = Vec::with_capacity(blocks.len());
    for (index, block) in blocks.iter_mut().enumerate() {
        let (extent, mut reads) = FontChainDependencies::capture(|| {
            flow.measure(
                index,
                block,
                widths,
                default_width,
                config,
                paragraph_zones,
                zones_by_anchor,
                section_break_marks,
                None,
            )
        });
        let unknown = FontChainDependencies::unknown();
        let zones = zone_dependencies.get(index).unwrap_or(&unknown);
        reads.extend(zones);
        zones.record();
        measured.push(extent?);
        dependencies.push(reads);
    }
    Ok((measured, dependencies))
}

/// Where the float flow stands between two blocks.
#[derive(Clone, Debug, Default)]
struct FlowState {
    cumulative_y: f64,
    active_zones: Vec<FloatingZone>,
}

impl FlowState {
    #[allow(clippy::too_many_arguments)]
    fn measure(
        &mut self,
        index: usize,
        block: &mut LayoutBlock,
        widths: &[f64],
        default_width: f64,
        config: &MeasurementConfig,
        paragraph_zones: &ParagraphZones,
        zones_by_anchor: &AnchorZones,
        section_break_marks: &[bool],
        column_bands: Option<&[ColumnWidthBand]>,
    ) -> Result<BlockExtent, String> {
        self.enter(
            resets_float_flow(block),
            paragraph_zones.get(&index).map(Vec::as_slice),
            zones_by_anchor.get(&index).map(Vec::as_slice),
        );
        self.measure_entered(
            block,
            widths.get(index).copied().unwrap_or(default_width),
            config,
            section_break_marks.get(index).copied().unwrap_or(false),
            column_bands,
        )
    }

    fn enter(
        &mut self,
        resets: bool,
        paragraph_zones: Option<&[FloatingZone]>,
        margin_zones: Option<&[FloatingZone]>,
    ) {
        let Self {
            cumulative_y,
            active_zones,
        } = self;
        if resets {
            active_zones.clear();
            *cumulative_y = 0.0;
        }
        if let Some(zones) = paragraph_zones {
            // A paragraph-anchored band hangs off its own anchor, which sits at
            // `cumulative_y` in the frame the earlier bands were measured in.
            if active_zones.len() + zones.len() <= MAX_ACTIVE_ZONES {
                active_zones.extend(zones.iter().map(|zone| FloatingZone {
                    top_y: zone.top_y + *cumulative_y,
                    bottom_y: zone.bottom_y + *cumulative_y,
                    ..zone.clone()
                }));
            } else {
                *cumulative_y = 0.0;
                active_zones.clear();
                active_zones.extend_from_slice(zones);
            }
        }
        if let Some(zones) = margin_zones {
            // Anchors the flow has not advanced past share one origin.
            if *cumulative_y == 0.0 && active_zones.len() + zones.len() <= MAX_ACTIVE_ZONES {
                active_zones.extend(zones.iter().cloned());
            } else {
                *cumulative_y = 0.0;
                active_zones.clear();
                active_zones.extend_from_slice(zones);
            }
        }
    }

    fn measure_entered(
        &mut self,
        block: &mut LayoutBlock,
        width: f64,
        config: &MeasurementConfig,
        section_break_mark: bool,
        column_bands: Option<&[ColumnWidthBand]>,
    ) -> Result<BlockExtent, String> {
        let Self {
            cumulative_y,
            active_zones,
        } = self;
        let mut width = width;
        let column_bands = match column_bands {
            Some(bands)
                if active_zones.len() + bands.iter().filter(|band| band.width < width).count()
                    > MAX_ACTIVE_ZONES =>
            {
                width = bands.iter().map(|band| band.width).fold(width, f64::min);
                None
            }
            bands => bands,
        };
        // A bare paragraph mark carrying section properties is the section
        // break itself and prints no line, unless it is everything its section
        // holds: Word lays such a section out one line tall.
        let mut local_zones = Vec::new();
        let zones = if let Some(bands) = column_bands {
            local_zones.clone_from(active_zones);
            local_zones.extend(bands.iter().filter(|band| band.width < width).map(|band| {
                FloatingZone {
                    left_margin: 0.0,
                    right_margin: width - band.width,
                    top_y: band.top + *cumulative_y,
                    bottom_y: (band.bottom + *cumulative_y).min(MAX_COLUMN_ZONE_Y),
                    segments: Vec::new(),
                    full_width_block: false,
                }
            }));
            local_zones.as_slice()
        } else {
            active_zones.as_slice()
        };
        let mut extent = if section_break_mark {
            BlockExtent::Paragraph(ParagraphExtent {
                lines: Vec::new(),
                total_height: 0.0,
            })
        } else {
            measure_block_with_context(
                block,
                width,
                config,
                ParagraphMeasureContext {
                    floating_zones: (!zones.is_empty()).then_some(zones),
                    cumulative_y: *cumulative_y,
                    in_table_cell: false,
                },
            )?
        };
        if let (Some(bands), BlockExtent::Paragraph(paragraph)) = (column_bands, &mut extent) {
            // Fragment widths already include the column inset used while shaping.
            let mut y = match block {
                LayoutBlock::Paragraph(block) => {
                    crate::paragraph_spacing::get_spacing_before(block)
                }
                _ => 0.0,
            };
            for line in &mut paragraph.lines {
                y += line.float_skip_before.unwrap_or(0.0);
                if let Some(band) = bands.iter().find(|band| band.top <= y && y < band.bottom) {
                    let column_inset = width - band.width;
                    line.right_offset = line
                        .right_offset
                        .map(|offset| (offset - column_inset).max(0.0));
                }
                y += line.line_height;
            }
        }
        if !matches!(block, LayoutBlock::Table(table) if table.floating.is_some())
            && !matches!(block, LayoutBlock::Shape(shape) if anchored_shape(shape))
        {
            *cumulative_y += extent_height(&extent);
        }
        Ok(extent)
    }

    fn same_as(&self, other: &Self) -> bool {
        self.cumulative_y.to_bits() == other.cumulative_y.to_bits()
            && self.active_zones.len() == other.active_zones.len()
            && self
                .active_zones
                .iter()
                .zip(&other.active_zones)
                .all(|(left, right)| left.same_as(right))
    }
}

impl FloatingZone {
    fn same_as(&self, other: &Self) -> bool {
        self.left_margin.to_bits() == other.left_margin.to_bits()
            && self.right_margin.to_bits() == other.right_margin.to_bits()
            && self.top_y.to_bits() == other.top_y.to_bits()
            && self.bottom_y.to_bits() == other.bottom_y.to_bits()
            && self.full_width_block == other.full_width_block
            && self.segments.len() == other.segments.len()
            && self
                .segments
                .iter()
                .zip(&other.segments)
                .all(|(left, right)| {
                    left.left_offset.to_bits() == right.left_offset.to_bits()
                        && left.available_width.to_bits() == right.available_width.to_bits()
                })
    }
}

/// A block's replay record for [`FloatFlowReplay`].
#[doc(hidden)]
#[derive(Clone, Debug)]
pub struct FloatFlowStep {
    starts: bool,
    zones: Vec<FloatingZone>,
    cumulative_y: f64,
}

impl FloatFlowStep {
    /// Whether this block starts a float flow segment.
    pub fn starts(&self) -> bool {
        self.starts
    }
}

/// The state of an earlier float flow, rebuilt one [`FloatFlowStep`] at a time.
#[doc(hidden)]
#[derive(Clone, Debug, Default)]
pub struct FloatFlowReplay {
    state: FlowState,
    started: bool,
}

impl FloatFlowReplay {
    /// Moves past the block `step` was taken at.
    pub fn advance(&mut self, step: &FloatFlowStep) {
        self.state.enter(
            step.starts,
            (!step.zones.is_empty()).then_some(step.zones.as_slice()),
            None,
        );
        self.state.cumulative_y = step.cumulative_y;
        self.started = true;
    }
}

/// Incremental measurement of a float flow segment.
#[doc(hidden)]
#[derive(Debug, Default)]
pub struct FloatSegmentFlow {
    state: FlowState,
    started: bool,
}

impl FloatSegmentFlow {
    /// A flow at the segment's first block.
    pub fn new() -> Self {
        Self::default()
    }

    /// Resumes measurement from the replayed float state.
    pub fn resume(replay: &FloatFlowReplay) -> Self {
        Self {
            state: replay.state.clone(),
            started: replay.started,
        }
    }

    /// Measures the next block, returning `Ok(None)` for margin-relative zones.
    #[allow(clippy::too_many_arguments)]
    pub fn measure(
        &mut self,
        block: &mut LayoutBlock,
        width: f64,
        default_width: f64,
        width_policy: FloatWidthPolicy,
        table_frame: impl Copy + Into<TableMeasurementFrame>,
        config: &MeasurementConfig,
        page_geometry: Option<&FloatPageGeometry>,
        section_break_mark: bool,
    ) -> Result<Option<(BlockExtent, FontChainDependencies, FloatFlowStep)>, String> {
        let (extracted, zone_dependencies) = extract_floating_zones_recorded(
            std::slice::from_ref(block),
            default_width,
            &[width],
            width_policy,
            &[table_frame],
            config,
            page_geometry,
            &BTreeMap::new(),
            true,
        )?;
        if extracted.iter().any(|zone| zone.margin_relative) {
            return Ok(None);
        }
        let zones = extracted
            .into_iter()
            .map(|anchored| anchored.zone)
            .collect::<Vec<_>>();
        let resets = resets_float_flow(block);
        let starts = resets || !self.started;
        self.started = true;
        let state = &mut self.state;
        let (extent, mut reads) = FontChainDependencies::capture(|| {
            state.enter(
                resets,
                (!zones.is_empty()).then_some(zones.as_slice()),
                None,
            );
            state.measure_entered(block, width, config, section_break_mark, None)
        });
        let zone_reads = zone_dependencies
            .into_iter()
            .next()
            .unwrap_or_else(FontChainDependencies::unknown);
        reads.extend(&zone_reads);
        zone_reads.record();
        let step = FloatFlowStep {
            starts,
            zones,
            cumulative_y: self.state.cumulative_y,
        };
        Ok(Some((extent?, reads, step)))
    }

    /// Whether the current and replayed float states match bit for bit.
    pub fn matches(&self, replay: &FloatFlowReplay) -> bool {
        self.state.same_as(&replay.state)
    }
}

/// [`measure_blocks_with_floats`] a few blocks at a time. The floating zones
/// are found once up front; [`Self::measure_until`] then measures the blocks in
/// order and can stop after any of them, and the extents equal one call's.
pub struct FloatFlow {
    default_width: f64,
    paragraph_zones: ParagraphZones,
    zones_by_anchor: AnchorZones,
    marks: Vec<bool>,
    state: FlowState,
    measured: Vec<BlockExtent>,
    font_dependencies: Vec<FontChainDependencies>,
    zone_dependencies: Vec<FontChainDependencies>,
    steps: Option<Vec<FloatFlowStep>>,
}

impl FloatFlow {
    pub fn new(
        blocks: &[LayoutBlock],
        widths: &[f64],
        config: &MeasurementConfig,
        page_geometry: Option<&FloatPageGeometry>,
    ) -> Result<Self, String> {
        Self::with_table_wrap_frames(blocks, widths, &[], config, page_geometry)
    }

    pub fn with_table_wrap_frames(
        blocks: &[LayoutBlock],
        widths: &[f64],
        table_wrap_frames: &[bool],
        config: &MeasurementConfig,
        page_geometry: Option<&FloatPageGeometry>,
    ) -> Result<Self, String> {
        Self::with_table_frames(blocks, widths, table_wrap_frames, config, page_geometry)
    }

    pub fn with_table_frames(
        blocks: &[LayoutBlock],
        widths: &[f64],
        table_frames: &[impl Copy + Into<TableMeasurementFrame>],
        config: &MeasurementConfig,
        page_geometry: Option<&FloatPageGeometry>,
    ) -> Result<Self, String> {
        Self::with_width_policy(
            blocks,
            widths,
            FloatWidthPolicy::for_document(blocks.iter()),
            table_frames,
            config,
            page_geometry,
        )
    }

    pub fn with_width_policy(
        blocks: &[LayoutBlock],
        widths: &[f64],
        width_policy: FloatWidthPolicy,
        table_frames: &[impl Copy + Into<TableMeasurementFrame>],
        config: &MeasurementConfig,
        page_geometry: Option<&FloatPageGeometry>,
    ) -> Result<Self, String> {
        let default_width = widths.first().copied().unwrap_or(0.0);
        let (extracted, zone_dependencies) = extract_floating_zones_recorded(
            blocks,
            default_width,
            widths,
            width_policy,
            table_frames,
            config,
            page_geometry,
            &BTreeMap::new(),
            true,
        )?;
        let (paragraph_zones, zones_by_anchor) = group_floating_zones(extracted);
        Ok(Self {
            default_width,
            paragraph_zones,
            zones_by_anchor,
            marks: section_break_marks(blocks),
            state: FlowState::default(),
            measured: Vec::with_capacity(blocks.len()),
            font_dependencies: Vec::with_capacity(blocks.len()),
            zone_dependencies,
            steps: None,
        })
    }

    /// Enables replay recording before measurement, except for margin-relative zones.
    #[doc(hidden)]
    pub fn record_steps(mut self) -> Self {
        assert!(self.measured.is_empty(), "enable replay before measuring");
        if self.zones_by_anchor.is_empty() {
            self.steps = Some(Vec::with_capacity(self.measured.capacity()));
        }
        self
    }

    /// Blocks measured so far.
    pub fn measured(&self) -> usize {
        self.measured.len()
    }

    /// The extents of the blocks measured so far.
    pub fn extents(&self) -> &[BlockExtent] {
        &self.measured
    }

    pub fn font_dependencies(&self) -> &[FontChainDependencies] {
        &self.font_dependencies
    }

    /// Replay records for measured blocks, if recording is enabled.
    #[doc(hidden)]
    pub fn steps(&self) -> Option<&[FloatFlowStep]> {
        self.steps.as_deref()
    }

    /// Takes the replay records and stops recording.
    #[doc(hidden)]
    pub fn take_steps(&mut self) -> Option<Vec<FloatFlowStep>> {
        self.steps.take()
    }

    /// Measures the next blocks up to `end`, exclusive. `blocks` and `widths`
    /// are the ones the flow was created for.
    pub fn measure_until(
        &mut self,
        blocks: &mut [LayoutBlock],
        widths: &[f64],
        config: &MeasurementConfig,
        end: usize,
    ) -> Result<(), String> {
        for index in self.measured.len()..end.min(blocks.len()) {
            let starts = self.steps.is_some() && (index == 0 || resets_float_flow(&blocks[index]));
            let (extent, mut dependencies) = FontChainDependencies::capture(|| {
                self.state.measure(
                    index,
                    &mut blocks[index],
                    widths,
                    self.default_width,
                    config,
                    &self.paragraph_zones,
                    &self.zones_by_anchor,
                    &self.marks,
                    None,
                )
            });
            dependencies.extend(&self.zone_dependencies[index]);
            dependencies.record();
            self.measured.push(extent?);
            self.font_dependencies.push(dependencies);
            if let Some(steps) = self.steps.as_mut() {
                steps.push(FloatFlowStep {
                    starts,
                    zones: self
                        .paragraph_zones
                        .get(&index)
                        .cloned()
                        .unwrap_or_default(),
                    cumulative_y: self.state.cumulative_y,
                });
            }
        }
        Ok(())
    }

    pub fn into_extents(self) -> Vec<BlockExtent> {
        self.measured
    }
}

#[derive(Clone, Copy, Default)]
pub(crate) struct ParagraphMeasureContext<'a> {
    pub(crate) floating_zones: Option<&'a [FloatingZone]>,
    pub(crate) cumulative_y: f64,
    pub(crate) in_table_cell: bool,
}

impl ParagraphMeasureContext<'_> {
    const TABLE_CELL: Self = Self {
        floating_zones: None,
        cumulative_y: 0.0,
        in_table_cell: true,
    };
}

pub fn measure_block(
    block: &mut LayoutBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<BlockExtent, String> {
    measure_block_with_context(block, content_width, config, Default::default())
}

fn measure_block_with_context(
    block: &mut LayoutBlock,
    content_width: f64,
    config: &MeasurementConfig,
    context: ParagraphMeasureContext<'_>,
) -> Result<BlockExtent, String> {
    match block {
        LayoutBlock::Paragraph(paragraph) => {
            measure_inline_shape_text(paragraph, config, context.in_table_cell)?;
            measure_paragraph_with_context(paragraph, content_width, config, context)
                .map(BlockExtent::Paragraph)
        }
        LayoutBlock::Table(table) => {
            measure_table(table, content_width, config).map(BlockExtent::Table)
        }
        LayoutBlock::Image(image) => Ok(BlockExtent::Image(ImageExtent {
            width: image
                .rotation_bounds
                .as_ref()
                .and_then(|b| b.width)
                .unwrap_or(image.width),
            height: image
                .rotation_bounds
                .as_ref()
                .and_then(|b| b.height)
                .unwrap_or(image.height),
        })),
        LayoutBlock::Shape(shape) => {
            measure_shape(shape, config, context.in_table_cell).map(BlockExtent::Shape)
        }
        LayoutBlock::Chart(chart) => Ok(BlockExtent::Chart(ChartExtent {
            width: chart.width,
            height: chart.height,
        })),
        LayoutBlock::TextBox(text_box) => {
            let margins = text_box.margins.as_ref();
            let left = margins.map_or(7.0, |value| value.left);
            let right = margins.map_or(7.0, |value| value.right);
            let top = margins.map_or(4.0, |value| value.top);
            let bottom = margins.map_or(4.0, |value| value.bottom);
            let inner_width = (text_box.width - left - right).max(1.0);
            let inner_context = ParagraphMeasureContext {
                in_table_cell: context.in_table_cell,
                ..Default::default()
            };
            let inner_measures = text_box
                .content
                .iter()
                .map(|paragraph| {
                    measure_paragraph_with_context(paragraph, inner_width, config, inner_context)
                })
                .collect::<Result<Vec<_>, _>>()?;
            let content_height = inner_measures
                .iter()
                .map(|measure| measure.total_height)
                .sum::<f64>();
            Ok(BlockExtent::TextBox(TextBoxExtent {
                width: text_box.width,
                height: text_box.height.unwrap_or(content_height + top + bottom),
                inner_measures,
            }))
        }
        LayoutBlock::Reserved(reserved) => Ok(BlockExtent::Image(ImageExtent {
            width: reserved
                .width
                .unwrap_or(content_width)
                .min(content_width.max(0.0))
                .max(0.0),
            height: reserved.height,
        })),
        LayoutBlock::SectionBreak(_) => Ok(BlockExtent::SectionBreak),
        LayoutBlock::PageBreak(_) => Ok(BlockExtent::PageBreak),
        LayoutBlock::ColumnBreak(_) => Ok(BlockExtent::ColumnBreak),
        LayoutBlock::Unsupported => Ok(BlockExtent::Unsupported),
    }
}

pub(crate) fn measure_paragraph(
    paragraph: &ParagraphBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<ParagraphExtent, String> {
    measure_paragraph_with_context(paragraph, content_width, config, Default::default())
}

fn measure_paragraph_with_context(
    paragraph: &ParagraphBlock,
    content_width: f64,
    config: &MeasurementConfig,
    context: ParagraphMeasureContext<'_>,
) -> Result<ParagraphExtent, String> {
    let lookup = extent_cache_lookup(paragraph, content_width, config, context);
    if let ExtentLookup::Hit(extent) = lookup {
        return Ok(extent);
    }
    #[cfg(test)]
    EXTENT_MEASURE_CALLS.with(|calls| calls.set(calls.get() + 1));
    let (extent, dependencies) = FontChainDependencies::capture(|| {
        let measured = crate::leading_inline_box::measurement_paragraph(paragraph);
        let paragraph = measured.as_ref();
        let measure = |paragraph: &ParagraphBlock| {
            if !content_width.is_finite() || content_width <= 0.0 {
                synthetic_paragraph_extent(paragraph, content_width)
            } else {
                crate::typed_measure::measure_paragraph(paragraph, content_width, config, context)
                    .unwrap_or_else(|| {
                        if config.font_chains.values().all(Vec::is_empty)
                            || config
                                .font_chains
                                .contains_key("@betteroffice/fonts/coverage")
                        {
                            wrapped_synthetic_paragraph_extent(paragraph, content_width)
                        } else {
                            synthetic_paragraph_extent(paragraph, content_width)
                        }
                    })
            }
        };
        let mut extent = measure(paragraph);
        if extent.lines.len() == 1
            && let Some(attrs) = &paragraph.attrs
            && let Some(size) = attrs.default_font_size.filter(|size| *size > 0.0)
            && attrs.horizontal_rules.is_empty()
            && attrs.list_marker.as_deref().is_none_or(str::is_empty)
            && paragraph.runs.iter().any(|run| matches!(run, Run::Text(_)))
            && paragraph.runs.iter().all(|run| match run {
                Run::Text(text) => {
                    text.fmt.font_size.is_some_and(|run_size| run_size > size)
                        && (attrs.doc_grid_pitch_px.is_none()
                            || text.fmt.snap_to_grid != Some(false))
                        && text.text.chars().all(|ch| matches!(ch, ' ' | '\u{3000}'))
                }
                Run::Image(image) => floats_off_the_line(image),
                _ => false,
            })
        {
            // A blank run in the mark's own format keeps the empty-line floor.
            let mark_runs = if attrs.suppress_empty_paragraph_height == Some(true) {
                Vec::new()
            } else {
                vec![Run::Text(crate::types::TextRun {
                    fmt: crate::types::RunFormatting::default(),
                    text: " ".to_owned(),
                    pm_start: None,
                    pm_end: None,
                    inline_sdt_widget: None,
                })]
            };
            let mark_extent = measure(&ParagraphBlock {
                runs: mark_runs,
                ..paragraph.clone()
            });
            let line = &mut extent.lines[0];
            if let [mark_line] = mark_extent.lines.as_slice()
                && mark_line.line_height < line.line_height
                && mark_extent.total_height < extent.total_height
                && mark_line.float_skip_before == line.float_skip_before
            {
                line.line_height = mark_line.line_height;
                line.ascent = mark_line.ascent;
                line.descent = mark_line.descent;
                extent.total_height = mark_extent.total_height;
            }
        }
        extent
    });
    let mut extent = extent;
    crate::leading_inline_box::restore_extent(paragraph, &mut extent);
    measure_horizontal_rules(paragraph, &mut extent);
    measure_rule_pictures(paragraph, &mut extent);
    if let ExtentLookup::Miss(Some(key)) = lookup {
        let weight = extent_weight(&extent) + dependencies.retained_bytes();
        EXTENT_CACHE.with(|cache| {
            cache
                .borrow_mut()
                .insert_hot(key, extent.clone(), dependencies, weight)
        });
    }
    Ok(extent)
}

const MAX_EXTENT_CACHE_ENTRIES: usize = 4_096;
const MAX_EXTENT_CACHE_KEY_BYTES: usize = 8 * 1024 * 1024;
/// Estimated retained bytes of cached extents per generation.
const MAX_EXTENT_CACHE_VALUE_BYTES: usize = 32 * 1024 * 1024;

fn extent_weight(extent: &ParagraphExtent) -> usize {
    use std::mem::size_of;
    size_of::<ParagraphExtent>()
        + extent.lines.capacity() * size_of::<TypesetRow>()
        + extent
            .lines
            .iter()
            .map(|row| {
                row.segments
                    .as_ref()
                    .map_or(0, |v| v.capacity() * size_of::<TypesetRowSegment>())
                    + row
                        .run_advances
                        .as_ref()
                        .map_or(0, |v| v.capacity() * size_of::<TypesetRunAdvance>())
                    + row
                        .cluster_advances
                        .as_ref()
                        .map_or(0, |v| v.capacity() * size_of::<TypesetClusterAdvance>())
                    + row
                        .bidi_slices
                        .as_ref()
                        .map_or(0, |v| v.capacity() * size_of::<TypesetBidiSlice>())
                    + row.glyph_runs.as_ref().map_or(0, String::capacity)
                    + row
                        .inline_list_marker
                        .as_ref()
                        .and_then(|marker| marker.shape.as_deref())
                        .map_or(0, |shape| {
                            std::mem::size_of_val(shape)
                                + shape.family.capacity()
                                + shape.runs.capacity()
                                    * size_of::<ooxml_text::measure::InlineListMarkerRun>()
                                + shape
                                    .runs
                                    .iter()
                                    .map(|run| {
                                        run.text.capacity()
                                            + run.glyphs.capacity()
                                                * size_of::<ooxml_text::ShapedGlyph>()
                                    })
                                    .sum::<usize>()
                        })
            })
            .sum::<usize>()
}
/// Serialized paragraph inputs past this size are measured uncached.
const MAX_EXTENT_KEY_BYTES: usize = 256 * 1024;

#[derive(Default)]
struct ExtentCacheGeneration {
    entries: HashMap<
        Vec<u8>,
        (ParagraphExtent, FontChainDependencies, usize),
        foldhash::fast::RandomState,
    >,
    key_bytes: usize,
    value_bytes: usize,
}

impl ExtentCacheGeneration {
    fn would_overflow(&self, key: &[u8], weight: usize) -> bool {
        self.entries.len() >= MAX_EXTENT_CACHE_ENTRIES
            || self.key_bytes.saturating_add(key.len()) > MAX_EXTENT_CACHE_KEY_BYTES
            || self.value_bytes.saturating_add(weight) > MAX_EXTENT_CACHE_VALUE_BYTES
    }

    fn insert(
        &mut self,
        key: Vec<u8>,
        extent: ParagraphExtent,
        dependencies: FontChainDependencies,
        weight: usize,
    ) {
        self.remove(&key);
        self.key_bytes += key.len();
        self.value_bytes += weight;
        self.entries.insert(key, (extent, dependencies, weight));
    }

    fn remove(&mut self, key: &[u8]) -> Option<(ParagraphExtent, FontChainDependencies, usize)> {
        let (extent, dependencies, weight) = self.entries.remove(key)?;
        self.key_bytes = self.key_bytes.saturating_sub(key.len());
        self.value_bytes = self.value_bytes.saturating_sub(weight);
        Some((extent, dependencies, weight))
    }
}

/// Measured paragraph extents reused across pagination passes; same
/// two-generation aging as `ooxml_text`'s shape cache.
#[derive(Default)]
struct ExtentCache {
    hot: ExtentCacheGeneration,
    cold: ExtentCacheGeneration,
}

impl ExtentCache {
    fn get(&mut self, key: &[u8], chains: FontChains<'_>) -> Option<ParagraphExtent> {
        if let Some((extent, dependencies, _)) = self.hot.entries.get(key) {
            if dependencies.matches(chains) {
                dependencies.record();
                return Some(extent.clone());
            }
            self.hot.remove(key);
        }
        let (extent, dependencies, weight) = self.cold.remove(key)?;
        if !dependencies.matches(chains) {
            return None;
        }
        dependencies.record();
        self.insert_hot(key.to_vec(), extent.clone(), dependencies, weight);
        Some(extent)
    }

    fn insert_hot(
        &mut self,
        key: Vec<u8>,
        extent: ParagraphExtent,
        dependencies: FontChainDependencies,
        weight: usize,
    ) {
        if self.hot.would_overflow(&key, weight) {
            self.cold = std::mem::take(&mut self.hot);
        }
        self.hot.insert(key, extent, dependencies, weight);
    }
}

thread_local! {
    static EXTENT_CACHE: RefCell<ExtentCache> = RefCell::new(ExtentCache::default());
    #[cfg(test)]
    static EXTENT_MEASURE_CALLS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    #[cfg(test)]
    static TABLE_MEASURE_CALLS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    /// Key scratch reused per lookup so a hit allocates nothing.
    static EXTENT_KEY_BUF: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
}

pub(crate) fn clear_extent_cache() {
    let _ = EXTENT_CACHE.try_with(|cache| *cache.borrow_mut() = ExtentCache::default());
    let _ = EXTENT_KEY_BUF.try_with(|scratch| *scratch.borrow_mut() = Vec::new());
    let _ = INLINE_SHAPE_DEPENDENCIES
        .try_with(|cache| *cache.borrow_mut() = InlineShapeDependencies::default());
}

#[cfg(test)]
fn extent_cache_stats() -> (usize, usize) {
    let entries = EXTENT_CACHE.with(|cache| {
        let cache = cache.borrow();
        cache.hot.entries.len() + cache.cold.entries.len()
    });
    let scratch_capacity = EXTENT_KEY_BUF.with(|scratch| scratch.borrow().capacity());
    (entries, scratch_capacity)
}

enum ExtentLookup {
    Hit(ParagraphExtent),
    /// The built key to insert under, or `None` for uncached inputs.
    Miss(Option<Vec<u8>>),
}

/// Key over every input a measure reads; oversized inputs run uncached.
fn extent_cache_lookup(
    paragraph: &ParagraphBlock,
    content_width: f64,
    config: &MeasurementConfig,
    context: ParagraphMeasureContext<'_>,
) -> ExtentLookup {
    EXTENT_KEY_BUF.with(|scratch| {
        let key = &mut *scratch.borrow_mut();
        key.clear();
        if crate::extent_key::encode(key, paragraph).is_err() {
            return ExtentLookup::Miss(None);
        }
        if key.len() > MAX_EXTENT_KEY_BYTES {
            return ExtentLookup::Miss(None);
        }
        key.extend_from_slice(&content_width.to_bits().to_le_bytes());
        key.extend_from_slice(&context.cumulative_y.to_bits().to_le_bytes());
        key.push(u8::from(context.in_table_cell));
        match context.floating_zones {
            None => key.push(0),
            Some(zones) => {
                key.push(1);
                key.extend_from_slice(&(zones.len() as u64).to_le_bytes());
                for zone in zones {
                    for value in [
                        zone.left_margin,
                        zone.right_margin,
                        zone.top_y,
                        zone.bottom_y,
                    ] {
                        key.extend_from_slice(&value.to_bits().to_le_bytes());
                    }
                    key.push(zone.full_width_block as u8);
                    key.extend_from_slice(&(zone.segments.len() as u64).to_le_bytes());
                    for strip in &zone.segments {
                        key.extend_from_slice(&strip.left_offset.to_bits().to_le_bytes());
                        key.extend_from_slice(&strip.available_width.to_bits().to_le_bytes());
                    }
                }
            }
        }
        key.extend_from_slice(&config_fingerprint(config).to_le_bytes());
        let (store, availability) = crate::measure_font_cache_identity(&config.font_chains);
        key.extend_from_slice(&store.to_le_bytes());
        key.extend_from_slice(&availability.to_le_bytes());
        match EXTENT_CACHE.with(|cache| {
            cache
                .borrow_mut()
                .get(key, FontChains::BTree(&config.font_chains))
        }) {
            Some(extent) => ExtentLookup::Hit(extent),
            None => ExtentLookup::Miss(Some(key.clone())),
        }
    })
}

fn fnv1a(mut hash: u64, bytes: &[u8]) -> u64 {
    for byte in bytes {
        hash ^= u64::from(*byte);
        hash = hash.wrapping_mul(0x00000100000001b3);
    }
    hash
}

fn config_fingerprint(config: &MeasurementConfig) -> u64 {
    let mut hash = fnv1a(0xcbf29ce484222325, &[config.authoritative_shaping as u8]);
    hash = fnv1a(hash, config.defaults.to_string().as_bytes());
    fnv1a(hash, config.compat.to_string().as_bytes())
}

/// Word lays a single-spaced line holding nothing but inline VML `o:hr`
/// pictures at the tallest picture's height; the paragraph mark's font adds
/// no room.
fn measure_rule_pictures(paragraph: &ParagraphBlock, extent: &mut ParagraphExtent) {
    if paragraph
        .attrs
        .as_ref()
        .is_some_and(|attrs| attrs.leading_inline_box.is_some())
    {
        return;
    }
    let rule_picture = |run: &crate::types::Run| match run {
        crate::types::Run::Image(image) if image.horizontal_rule == Some(true) => {
            (image.position.is_none()
                && !crate::cell_layout::is_floating_image(
                    image.wrap_type.as_deref(),
                    image.display_mode.as_deref(),
                )
                && image.display_mode.as_deref() != Some("block")
                && image.wrap_type.as_deref() != Some("topAndBottom")
                && image.rotation_deg.is_none_or(|deg| deg == 0.0))
            .then_some(image.height)
        }
        _ => None,
    };
    let single_spaced = paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.spacing.as_ref())
        .is_none_or(|spacing| {
            spacing
                .line_rule
                .as_deref()
                .is_none_or(|rule| rule == "auto")
                && spacing.line.is_none_or(|line| (line - 1.0).abs() < 1e-6)
        });
    if !single_spaced || !paragraph.runs.iter().any(|run| rule_picture(run).is_some()) {
        return;
    }
    for line in &mut extent.lines {
        let mut rule_height = None;
        let mut standalone = true;
        for (index, run) in paragraph
            .runs
            .iter()
            .enumerate()
            .take(line.tail_run + 1)
            .skip(line.head_run)
        {
            if index == line.tail_run && line.tail_char == 0 {
                continue;
            }
            match run {
                crate::types::Run::Text(text)
                    if text.text.is_empty() || text.fmt.hidden == Some(true) => {}
                _ => match rule_picture(run) {
                    Some(height) => {
                        rule_height = Some(rule_height.unwrap_or(0.0_f64).max(height));
                    }
                    None => standalone = false,
                },
            }
        }
        let Some(height) = rule_height.filter(|height| *height > 0.0 && standalone) else {
            continue;
        };
        extent.total_height += height - line.line_height;
        line.line_height = height;
        line.ascent = height;
        line.descent = 0.0;
    }
}

fn measure_horizontal_rules(paragraph: &ParagraphBlock, extent: &mut ParagraphExtent) {
    let Some(attrs) = paragraph
        .attrs
        .as_ref()
        .filter(|attrs| !attrs.horizontal_rules.is_empty())
    else {
        return;
    };
    if attrs
        .spacing
        .as_ref()
        .and_then(|spacing| spacing.line_rule.as_deref())
        == Some("exact")
    {
        return;
    }
    for line in &mut extent.lines {
        let mut height = 0.0_f64;
        let mut standalone = true;
        let mut rule_count = 0;
        for (index, run) in paragraph
            .runs
            .iter()
            .enumerate()
            .take(line.tail_run + 1)
            .skip(line.head_run)
        {
            if index == line.tail_run && line.tail_char == 0 {
                continue;
            }
            if matches!(run, crate::types::Run::Text(text) if text.fmt.hidden == Some(true)) {
                continue;
            }
            if let Some(rule) = attrs
                .horizontal_rules
                .iter()
                .find(|rule| run.pm_start() == Some(rule.pm_start))
            {
                height = height.max(rule.height + 1.0);
                rule_count += 1;
            } else if !matches!(run, crate::types::Run::Text(text) if text.text.is_empty()) {
                standalone = false;
            }
        }
        if height <= 0.0 {
            continue;
        }
        let original_height = line.line_height;
        if standalone && rule_count == 1 {
            line.line_height = line.line_height.max(height);
            line.ascent = line.line_height;
            line.descent = 0.0;
        } else if height > line.ascent {
            let extra = height - line.ascent;
            line.ascent += extra;
            line.line_height += extra;
        }
        extent.total_height += line.line_height - original_height;
    }
}

const SYNTHETIC_ADVANCE_EM: f64 = 1.0;

fn valid_font_size(size: Option<f64>, fallback: f64) -> f64 {
    size.filter(|size| size.is_finite() && *size > 0.0)
        .unwrap_or(fallback)
}

fn synthetic_font_px(run: &crate::types::RunFormatting, default_font_size: f64) -> f64 {
    let size = valid_font_size(run.font_size, default_font_size);
    let script_scale = if run.superscript == Some(true) || run.subscript == Some(true) {
        0.75
    } else {
        1.0
    };
    size * 96.0 / 72.0 * script_scale
}

fn synthetic_scalar_count(text: &str, all_caps: Option<bool>) -> usize {
    if all_caps == Some(true) {
        text.chars().flat_map(char::to_uppercase).count()
    } else {
        text.chars().count()
    }
}

fn synthetic_text_width(
    text: &str,
    run: &crate::types::RunFormatting,
    default_font_size: f64,
) -> f64 {
    let scalars = synthetic_scalar_count(text, run.all_caps) as f64;
    let letter_spacing = run
        .letter_spacing
        .filter(|spacing| spacing.is_finite() && *spacing > 0.0 && *spacing <= 1_000.0)
        .unwrap_or(0.0);
    let horizontal_scale = run
        .horizontal_scale
        .filter(|scale| scale.is_finite() && *scale > 0.0 && *scale <= 600.0)
        .map(|scale| scale / 100.0)
        .unwrap_or(1.0);
    scalars
        * (synthetic_font_px(run, default_font_size) * SYNTHETIC_ADVANCE_EM + letter_spacing)
        * horizontal_scale
}

fn synthetic_inline_marker(
    paragraph: &ParagraphBlock,
    default_font_size: f64,
    content_width: f64,
) -> Option<ooxml_text::measure::InlineListMarker<f64>> {
    let attrs = paragraph.attrs.as_ref()?;
    let marker = attrs
        .list_marker
        .as_deref()
        .filter(|marker| !marker.is_empty())?;
    let hanging = attrs.indent.as_ref().and_then(|indent| indent.hanging);
    if attrs.list_marker_hidden == Some(true) || hanging.unwrap_or(0.0) != 0.0 {
        return None;
    }
    let first_text = paragraph.runs.iter().find_map(|run| match run {
        Run::Text(text) => Some(&text.fmt),
        _ => None,
    });
    let size_pt = valid_font_size(
        attrs
            .list_marker_font_size
            .or_else(|| first_text.and_then(|fmt| fmt.font_size)),
        default_font_size,
    );
    let size_px = (size_pt * 96.0 / 72.0) as f32;
    let space = size_px * SYNTHETIC_ADVANCE_EM as f32;
    let attrs = crate::typed_measure::attrs_in(attrs)?;
    let marker = ooxml_text::measure::inline_list_marker(
        &attrs,
        marker.chars().count() as f32 * space,
        space,
        size_px,
        content_width as f32,
    )
    .ok()?;
    Some(ooxml_text::measure::InlineListMarker {
        width: f64::from(marker.width),
        advance: f64::from(marker.advance),
        shape: None,
    })
}

pub(crate) fn synthetic_inline_image_width(image: &crate::types::ImageRun) -> f64 {
    let floating = matches!(
        image.wrap_type.as_deref(),
        Some("square" | "tight" | "through" | "behind" | "inFront")
    ) || image.display_mode.as_deref() == Some("float");
    if floating {
        return 0.0;
    }
    image
        .rotation_bounds
        .as_ref()
        .and_then(|b| b.width)
        .unwrap_or(image.width)
        .max(0.0)
}

/// `w:spacing` mapped onto a line rule, in the same precedence order the
/// measured path uses. `None` is single spacing, which leaves the box alone.
fn synthetic_line_rule(spacing: Option<&ParagraphSpacing>) -> Option<LineSpacingRule> {
    let spacing = spacing?;
    match (
        spacing.line_rule.as_deref(),
        spacing.line,
        spacing.line_unit.as_deref(),
    ) {
        (Some("exact"), Some(line), _) => Some(LineSpacingRule::Exact {
            px: line.max(0.0) as f32,
        }),
        (Some("atLeast"), Some(line), _) => Some(LineSpacingRule::AtLeast {
            px: line.max(0.0) as f32,
        }),
        (_, Some(line), Some("multiplier")) => Some(LineSpacingRule::Auto {
            line_240ths: (line * 240.0).round().clamp(0.0, 24_000_000.0) as u32,
        }),
        (_, Some(line), Some("px")) => Some(LineSpacingRule::Exact {
            px: line.max(0.0) as f32,
        }),
        _ => None,
    }
}

fn synthetic_row(
    head_run: usize,
    head_char: usize,
    tail_run: usize,
    tail_char: usize,
    width: f64,
    font_px: f64,
    rule: Option<&LineSpacingRule>,
) -> TypesetRow {
    let (ascent, descent, line_height) = match rule {
        // single spacing is the identity, so skip the f32 box round-trip
        None | Some(LineSpacingRule::Auto { line_240ths: 240 }) => {
            (font_px * 0.8, font_px * 0.2, font_px * 1.15)
        }
        Some(rule) => {
            let ruled = apply_spacing_rule(
                LineBox {
                    ascent: (font_px * 0.8) as f32,
                    descent: (font_px * 0.2) as f32,
                    leading: (font_px * 0.15) as f32,
                },
                rule,
            );
            (
                f64::from(ruled.ascent),
                f64::from(ruled.descent),
                f64::from(ruled.height()),
            )
        }
    };
    TypesetRow {
        head_run,
        head_char,
        tail_run,
        tail_char,
        width,
        ascent,
        descent,
        line_height,
        synthetic_fallback: Some(true),
        marker_tab_offset: None,
        ..TypesetRow::default()
    }
}

struct SyntheticRows<'a> {
    lines: Vec<TypesetRow>,
    head_run: usize,
    head_char: usize,
    tail_run: usize,
    tail_char: usize,
    width: f64,
    font_px: f64,
    default_font_px: f64,
    content_width: Option<f64>,
    first_line_indent: f64,
    body_line_indent: f64,
    rule: Option<&'a LineSpacingRule>,
}

impl SyntheticRows<'_> {
    fn finish(&mut self, tail_run: usize, tail_char: usize) {
        self.lines.push(synthetic_row(
            self.head_run,
            self.head_char,
            tail_run,
            tail_char,
            if self.content_width.is_some() {
                self.width
            } else {
                0.0
            },
            self.font_px,
            self.rule,
        ));
        self.head_run = tail_run;
        self.head_char = tail_char;
        self.width = 0.0;
        self.font_px = self.default_font_px;
    }

    fn push(&mut self, run: usize, start: usize, end: usize, width: f64, font_px: f64) {
        if self.width > 0.0
            && self.content_width.is_some_and(|limit| {
                let indent = if self.lines.is_empty() {
                    self.first_line_indent
                } else {
                    self.body_line_indent
                };
                self.width + width > (limit - indent).max(0.0)
            })
        {
            self.finish(self.tail_run, self.tail_char);
            self.head_run = run;
            self.head_char = start;
        }
        self.tail_run = run;
        self.tail_char = end;
        self.width += width;
        self.font_px = self.font_px.max(font_px);
    }
}

fn synthetic_paragraph_extent(paragraph: &ParagraphBlock, content_width: f64) -> ParagraphExtent {
    let default_font_size = valid_font_size(
        paragraph
            .attrs
            .as_ref()
            .and_then(|attrs| attrs.default_font_size),
        11.0,
    );
    let default_font_px = default_font_size * 96.0 / 72.0;
    let spacing = paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.spacing.as_ref());
    let rule = synthetic_line_rule(spacing);
    let measurable = content_width.is_finite() && content_width > 0.0;
    let slot = |width: f64| if measurable { width } else { 0.0 };

    let mut lines = Vec::new();
    let mut head_run = 0usize;
    let mut font_px = default_font_px;
    let mut line_width = 0.0f64;
    for (index, run) in paragraph.runs.iter().enumerate() {
        match run {
            Run::Text(text) => {
                font_px = font_px.max(synthetic_font_px(&text.fmt, default_font_size));
                if text.text != "\u{200b}" {
                    line_width += synthetic_text_width(&text.text, &text.fmt, default_font_size);
                }
            }
            Run::Tab(tab) => {
                font_px = font_px.max(synthetic_font_px(&tab.fmt, default_font_size));
                line_width += tab.width.unwrap_or(48.0).max(0.0);
            }
            Run::Image(image) => line_width += synthetic_inline_image_width(image),
            Run::Reserved(reserved) => line_width += reserved.width,
            Run::Field(field) => {
                font_px = font_px.max(synthetic_font_px(&field.fmt, default_font_size));
                let fallback = field
                    .fallback
                    .as_deref()
                    .filter(|text| !text.is_empty())
                    .unwrap_or("1");
                line_width += synthetic_text_width(fallback, &field.fmt, default_font_size);
            }
            Run::LineBreak(_) => {
                lines.push(synthetic_row(
                    head_run,
                    0,
                    index,
                    0,
                    slot(line_width),
                    font_px,
                    rule.as_ref(),
                ));
                head_run = index + 1;
                font_px = default_font_px;
                line_width = 0.0;
            }
            Run::Unsupported => {}
        }
    }
    let tail_run = paragraph.runs.len().saturating_sub(1).max(head_run);
    let tail_char = paragraph.runs.get(tail_run).map_or(0, |run| match run {
        Run::Text(text) => text.text.encode_utf16().count(),
        _ => 0,
    });
    lines.push(synthetic_row(
        head_run,
        0,
        tail_run,
        tail_char,
        slot(line_width),
        font_px,
        rule.as_ref(),
    ));
    lines[0].inline_list_marker =
        synthetic_inline_marker(paragraph, default_font_size, content_width);

    ParagraphExtent {
        total_height: spacing.and_then(|value| value.before).unwrap_or(0.0)
            + lines.iter().map(|line| line.line_height).sum::<f64>()
            + spacing.and_then(|value| value.after).unwrap_or(0.0),
        lines,
    }
}

fn wrapped_synthetic_paragraph_extent(
    paragraph: &ParagraphBlock,
    content_width: f64,
) -> ParagraphExtent {
    let default_font_size = valid_font_size(
        paragraph
            .attrs
            .as_ref()
            .and_then(|attrs| attrs.default_font_size),
        11.0,
    );
    let default_font_px = default_font_size * 96.0 / 72.0;
    let spacing = paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.spacing.as_ref());
    let rule = synthetic_line_rule(spacing);
    let measurable = content_width.is_finite() && content_width > 0.0;

    let indent = paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.indent.as_ref());
    let has_list_marker = paragraph.attrs.as_ref().is_some_and(|attrs| {
        attrs.list_marker_hidden != Some(true)
            && attrs
                .list_marker
                .as_ref()
                .is_some_and(|marker| !marker.is_empty())
    });
    let left = indent.and_then(|indent| indent.left).unwrap_or(0.0);
    let hanging = indent.and_then(|indent| indent.hanging).unwrap_or(0.0);
    let first_line = indent.and_then(|indent| indent.first_line).unwrap_or(0.0);
    let inline_marker = synthetic_inline_marker(paragraph, default_font_size, content_width);
    let marker_inset = |is_first_line| {
        let (inset_left, inset_first) = if inline_marker.is_some() {
            (left, first_line)
        } else {
            (left.max(0.0), first_line.max(0.0))
        };
        let (padding, shift) = crate::display_list::line_text_insets(
            inset_left,
            hanging.max(0.0),
            inset_first,
            is_first_line,
            true,
            inline_marker.as_ref().map_or(0.0, |marker| marker.advance),
        );
        padding + shift - left
    };
    let line_width = content_width
        - indent.and_then(|indent| indent.left).unwrap_or(0.0)
        - indent.and_then(|indent| indent.right).unwrap_or(0.0);
    let mut rows = SyntheticRows {
        lines: Vec::new(),
        head_run: 0,
        head_char: 0,
        tail_run: 0,
        tail_char: 0,
        width: 0.0,
        font_px: default_font_px,
        default_font_px,
        content_width: measurable.then_some(line_width.max(0.0)),
        first_line_indent: if has_list_marker {
            marker_inset(true)
        } else {
            first_line - hanging
        },
        body_line_indent: if has_list_marker {
            marker_inset(false)
        } else {
            0.0
        },
        rule: rule.as_ref(),
    };
    for (index, run) in paragraph.runs.iter().enumerate() {
        match run {
            Run::Text(text) => {
                let font_px = synthetic_font_px(&text.fmt, default_font_size);
                if text.text.is_empty() || text.text == "\u{200b}" {
                    rows.font_px = rows.font_px.max(font_px);
                }
                if text.text != "\u{200b}" {
                    let mut offset = 0;
                    for cluster in text.text.graphemes(true) {
                        let width = synthetic_text_width(cluster, &text.fmt, default_font_size);
                        let end = offset + cluster.encode_utf16().count();
                        rows.push(index, offset, end, width, font_px);
                        offset = end;
                    }
                }
            }
            Run::Tab(tab) => rows.push(
                index,
                0,
                1,
                tab.width.unwrap_or(48.0).max(0.0),
                synthetic_font_px(&tab.fmt, default_font_size),
            ),
            Run::Image(image) => rows.push(
                index,
                0,
                1,
                synthetic_inline_image_width(image),
                default_font_px,
            ),
            Run::Reserved(reserved) => rows.push(index, 0, 1, reserved.width, default_font_px),
            Run::Field(field) => {
                let fallback = field
                    .fallback
                    .as_deref()
                    .filter(|text| !text.is_empty())
                    .unwrap_or("1");
                rows.push(
                    index,
                    0,
                    1,
                    synthetic_text_width(fallback, &field.fmt, default_font_size),
                    synthetic_font_px(&field.fmt, default_font_size),
                );
            }
            Run::LineBreak(_) => {
                rows.finish(index, 0);
                rows.head_run = index + 1;
                rows.head_char = 0;
            }
            Run::Unsupported => {}
        }
    }
    let tail_run = paragraph.runs.len().saturating_sub(1).max(rows.head_run);
    let tail_char = paragraph.runs.get(tail_run).map_or(0, |run| match run {
        Run::Text(text) => text.text.encode_utf16().count(),
        Run::LineBreak(_) => 0,
        _ => 1,
    });
    rows.finish(tail_run, tail_char);
    let mut lines = rows.lines;
    lines[0].inline_list_marker = inline_marker;

    ParagraphExtent {
        total_height: spacing.and_then(|value| value.before).unwrap_or(0.0)
            + lines.iter().map(|line| line.line_height).sum::<f64>()
            + spacing.and_then(|value| value.after).unwrap_or(0.0),
        lines,
    }
}

fn extract_floating_zones(
    blocks: &[LayoutBlock],
    content_width: f64,
    widths: &[f64],
    table_wrap_frames: &[bool],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    shape_offsets: &BTreeMap<usize, f64>,
) -> Result<Vec<AnchoredFloatingZone>, String> {
    extract_floating_zones_recorded(
        blocks,
        content_width,
        widths,
        FloatWidthPolicy::for_document(blocks.iter()),
        table_wrap_frames,
        config,
        page_geometry,
        shape_offsets,
        false,
    )
    .map(|(zones, _)| zones)
}

#[allow(clippy::too_many_arguments)]
fn extract_floating_zones_recorded(
    blocks: &[LayoutBlock],
    content_width: f64,
    widths: &[f64],
    width_policy: FloatWidthPolicy,
    table_wrap_frames: &[impl Copy + Into<TableMeasurementFrame>],
    config: &MeasurementConfig,
    page_geometry: Option<&FloatPageGeometry>,
    shape_offsets: &BTreeMap<usize, f64>,
    record_dependencies: bool,
) -> Result<(Vec<AnchoredFloatingZone>, Vec<FontChainDependencies>), String> {
    let mut zones = Vec::new();
    let mut dependencies = if record_dependencies {
        Vec::with_capacity(blocks.len())
    } else {
        Vec::new()
    };
    for (block_index, block) in blocks.iter().enumerate() {
        let content_width = width_policy.resolve(content_width, widths.get(block_index).copied());
        let mut extract = || -> Result<(), String> {
            match block {
                LayoutBlock::Paragraph(paragraph) => {
                    let frame: TableMeasurementFrame = table_wrap_frames
                        .get(block_index)
                        .copied()
                        .map(Into::into)
                        .unwrap_or(false.into());
                    extract_image_zones(
                        paragraph,
                        block_index,
                        if frame.horizontal_frame.is_some() {
                            widths.get(block_index).copied().unwrap_or(content_width)
                        } else {
                            content_width
                        },
                        frame.horizontal_frame,
                        frame.page_width,
                        page_geometry,
                        &mut zones,
                    );
                }
                LayoutBlock::Table(table) => {
                    let frame: TableMeasurementFrame = table_wrap_frames
                        .get(block_index)
                        .copied()
                        .map(Into::into)
                        .unwrap_or(false.into());
                    extract_table_zone(
                        table,
                        block_index,
                        content_width,
                        widths
                            .get(block_index)
                            .copied()
                            .filter(|_| frame.section_width_known),
                        frame.horizontal_frame,
                        frame.allow_side_switch,
                        config,
                        &mut zones,
                    )?;
                }
                LayoutBlock::TextBox(text_box) => extract_text_box_zone(
                    text_box,
                    block_index,
                    content_width,
                    page_geometry,
                    &mut zones,
                ),
                LayoutBlock::Shape(shape) => extract_shape_zone(
                    shape,
                    block_index,
                    content_width,
                    page_geometry,
                    shape_offsets.get(&block_index).copied(),
                    &mut zones,
                ),
                _ => {}
            }
            Ok(())
        };
        if record_dependencies {
            let (result, reads) = FontChainDependencies::capture(extract);
            result?;
            dependencies.push(reads);
        } else {
            extract()?;
        }
    }
    Ok((zones, dependencies))
}

/// Whether a line runs past a float rather than stopping at its wider side.
fn flows_past(strip_left: f64, strip_right: f64, band: f64) -> bool {
    strip_left >= MIN_WRAP_SEGMENT_WIDTH
        && strip_right >= MIN_WRAP_SEGMENT_WIDTH
        && band < strip_left.min(strip_right)
}

fn extract_shape_zone(
    shape: &ShapeBlock,
    block_index: usize,
    content_width: f64,
    geometry: Option<&FloatPageGeometry>,
    resolved_x: Option<f64>,
    zones: &mut Vec<AnchoredFloatingZone>,
) {
    let Some(position) = shape.position.as_ref() else {
        return;
    };
    if !matches!(
        shape.wrap_type.as_deref(),
        Some("square" | "tight" | "through" | "topAndBottom")
    ) || shape.width <= 0.0
        || shape.height <= 0.0
    {
        return;
    }
    let margin_left = geometry.map_or(0.0, |g| g.margin_left);
    let page_width = geometry.map_or(content_width, |g| g.page_width);
    let horizontal = position.horizontal.as_ref();
    let page_relative = horizontal.and_then(|axis| axis.relative_to.as_deref()) == Some("page");
    let base_x = if page_relative { -margin_left } else { 0.0 };
    let frame_width = if page_relative {
        page_width
    } else {
        content_width
    };
    let x = resolved_x.unwrap_or_else(|| {
        base_x
            + match horizontal.and_then(|axis| axis.align.as_deref()) {
                Some("right" | "outside") => frame_width - shape.width,
                Some("center") => (frame_width - shape.width) / 2.0,
                Some("left" | "inside") => 0.0,
                _ => horizontal.and_then(|axis| axis.pos_offset).unwrap_or(0.0),
            }
    });
    let vertical = position.vertical.as_ref();
    let margin_top = geometry.map_or(0.0, |g| g.margin_top);
    let content_height = geometry.map_or(0.0, |g| g.content_height);
    let (base_y, frame_height) = match vertical.and_then(|axis| axis.relative_to.as_deref()) {
        Some("page") => (
            -margin_top,
            geometry.map_or(content_height, |g| g.page_height),
        ),
        Some("paragraph" | "line") => (0.0, 0.0),
        _ => (0.0, content_height),
    };
    let y = base_y
        + match vertical.and_then(|axis| axis.align.as_deref()) {
            Some("bottom") => frame_height - shape.height,
            Some("center") => (frame_height - shape.height) / 2.0,
            Some("top") => 0.0,
            _ => vertical.and_then(|axis| axis.pos_offset).unwrap_or(0.0),
        };
    let distances = shape.wrap_distances.as_ref();
    let left = x - distances.map_or(0.0, |d| d.left);
    let right = x + shape.width + distances.map_or(0.0, |d| d.right);
    let top_y = y - distances.map_or(0.0, |d| d.top);
    let bottom_y = y + shape.height + distances.map_or(0.0, |d| d.bottom);
    if right <= 0.0 || left >= content_width || bottom_y <= 0.0 {
        return;
    }
    let full_width_block = shape.wrap_type.as_deref() == Some("topAndBottom")
        || (left <= 0.0 && right >= content_width);
    let mut segments = Vec::new();
    let (left_margin, right_margin) = if full_width_block {
        (0.0, 0.0)
    } else {
        let strip_left = left.max(0.0);
        let strip_right = (content_width - right).max(0.0);
        let text_on_left = match shape.wrap_text.as_deref() {
            Some("left") => true,
            Some("right") => false,
            // `bothSides` is the schema default and the only value that puts
            // text past an interior float; `largest` keeps one side.
            None | Some("bothSides")
                if flows_past(strip_left, strip_right, (right - left).max(0.0)) =>
            {
                segments = vec![
                    FloatStrip {
                        left_offset: 0.0,
                        available_width: strip_left,
                    },
                    FloatStrip {
                        left_offset: right.max(0.0),
                        available_width: strip_right,
                    },
                ];
                false
            }
            _ => strip_left > strip_right,
        };
        if !segments.is_empty() {
            (0.0, 0.0)
        } else if text_on_left {
            (0.0, (content_width - left).max(0.0))
        } else {
            (right.max(0.0), 0.0)
        }
    };
    zones.push(AnchoredFloatingZone {
        zone: FloatingZone {
            left_margin,
            right_margin,
            top_y,
            bottom_y,
            segments,
            full_width_block,
        },
        anchor_block_index: block_index,
        margin_relative: is_margin_relative(Some(position)),
    });
}

fn extract_image_zones(
    paragraph: &ParagraphBlock,
    block_index: usize,
    content_width: f64,
    horizontal_frame: Option<crate::types::HorizontalFrame>,
    frame_page_width: Option<f64>,
    page_geometry: Option<&FloatPageGeometry>,
    zones: &mut Vec<AnchoredFloatingZone>,
) {
    for run in &paragraph.runs {
        let Run::Image(image) = run else {
            continue;
        };
        let wraps = matches!(
            image.wrap_type.as_deref(),
            Some("square" | "tight" | "through")
        ) || (image.display_mode.as_deref() == Some("float")
            && image.css_float.as_deref() != Some("none"));
        if !wraps || image.wrap_type.as_deref() == Some("topAndBottom") {
            continue;
        }
        let vertical = image
            .position
            .as_ref()
            .and_then(|value| value.vertical.as_ref());
        let top_y = if vertical.is_some_and(|value| {
            value.align.as_deref() == Some("top") && value.relative_to.as_deref() == Some("margin")
        }) {
            0.0
        } else {
            vertical
                .and_then(|value| value.pos_offset)
                .map_or(0.0, emu_to_pixels)
        };
        let (left_margin, right_margin) =
            if let (Some(frame), Some(page)) = (horizontal_frame, page_geometry) {
                let geom = crate::display_list::PageFloatGeom {
                    page_width: frame_page_width.unwrap_or(page.page_width),
                    page_height: page.page_height,
                    margin_left: frame.margin_left,
                    margin_top: page.margin_top,
                    content_width: frame.content_width,
                    content_height: page.content_height,
                    horizontal_frame: Some(frame),
                };
                let (x, _) = crate::display_list::resolve_anchored_position(
                    image.position.as_ref(),
                    image.css_float.as_deref(),
                    image.width,
                    image.height,
                    0.0,
                    &geom,
                );
                let x = frame.margin_left + x - frame.column_x;
                let (left, right) = if x + image.width / 2.0 < content_width / 2.0 {
                    (x + image.width + image.dist_right.unwrap_or(12.0), 0.0)
                } else {
                    (0.0, content_width - x + image.dist_left.unwrap_or(12.0))
                };
                clamp_margins(left, right, content_width)
            } else {
                anchored_margins(
                    image.position.as_ref(),
                    image.css_float.as_deref(),
                    image.width,
                    image.dist_left.unwrap_or(12.0),
                    image.dist_right.unwrap_or(12.0),
                    content_width,
                )
            };
        if left_margin <= 0.0 && right_margin <= 0.0 {
            continue;
        }
        zones.push(AnchoredFloatingZone {
            zone: FloatingZone {
                left_margin,
                right_margin,
                top_y: top_y - image.dist_top.unwrap_or(0.0),
                bottom_y: top_y + image.height + image.dist_bottom.unwrap_or(0.0),
                segments: Vec::new(),
                full_width_block: false,
            },
            anchor_block_index: block_index,
            margin_relative: is_margin_relative(image.position.as_ref()),
        });
    }
}

/// Per block, whether its float flow (up to the next [`resets_float_flow`]
/// block) holds a paragraph with a negative indent. Painting lets such a line
/// run past a wrap margin, so its tables keep main's wrap side: a frame flag
/// passed to [`measure_blocks_with_table_wrap_frames`] must be false there.
pub fn negative_indent_float_flows(blocks: &[&LayoutBlock]) -> Vec<bool> {
    let mut flows = vec![false; blocks.len()];
    let mut start = 0;
    for index in 1..=blocks.len() {
        if index == blocks.len() || resets_float_flow(blocks[index]) {
            let negative = blocks[start..index]
                .iter()
                .any(|block| has_negative_side_indent(block));
            flows[start..index].fill(negative);
            start = index;
        }
    }
    flows
}

fn has_negative_side_indent(block: &LayoutBlock) -> bool {
    let LayoutBlock::Paragraph(paragraph) = block else {
        return false;
    };
    let Some(indent) = paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.indent.as_ref())
    else {
        return false;
    };
    let left = indent.left.unwrap_or(0.0);
    let first = left + indent.first_line.unwrap_or(0.0) - indent.hanging.unwrap_or(0.0);
    left < 0.0 || first < 0.0 || indent.right.unwrap_or(0.0) < 0.0
}

fn extract_table_zone(
    table: &TableBlock,
    block_index: usize,
    content_width: f64,
    column_width: Option<f64>,
    horizontal_frame: Option<crate::types::HorizontalFrame>,
    allow_side_switch: bool,
    config: &MeasurementConfig,
    zones: &mut Vec<AnchoredFloatingZone>,
) -> Result<(), String> {
    if table.floating.is_none() {
        return Ok(());
    }
    let body_width = horizontal_frame
        .map(|frame| frame.content_width)
        .unwrap_or(content_width);
    let content_width = column_width.unwrap_or(content_width);
    let mut measured_table = table.clone();
    let measure = measure_table(&mut measured_table, content_width, config)?;
    if let (Some(frame), Some(floating)) = (horizontal_frame, table.floating.as_ref())
        && !matches!(floating.horz_anchor.as_deref(), Some("text" | "page"))
        && frame.column_width < frame.content_width
        && let Some(page_x) =
            crate::cell_layout::right_aligned_float_offset(table, body_width, measure.total_width)
    {
        let band_left = page_x - floating.left_from_text.unwrap_or(12.0);
        let band_right = page_x + measure.total_width + floating.right_from_text.unwrap_or(12.0);
        let col_left = frame.column_x - frame.margin_left;
        let col_right = col_left + frame.column_width;
        if band_right <= col_left || band_left >= col_right {
            return Ok(());
        }
        let top_y = floating.tblp_y.unwrap_or(0.0);
        let (_, right_margin) = clamp_margins(0.0, col_right - band_left, frame.column_width);
        zones.push(AnchoredFloatingZone {
            zone: FloatingZone {
                left_margin: 0.0,
                right_margin,
                top_y: top_y - floating.top_from_text.unwrap_or(0.0),
                bottom_y: top_y + measure.total_height + floating.bottom_from_text.unwrap_or(0.0),
                segments: Vec::new(),
                full_width_block: false,
            },
            anchor_block_index: block_index,
            margin_relative: false,
        });
        return Ok(());
    }
    if let Some(mut zone) = table_floating_zone(
        table,
        &measure,
        content_width,
        column_width.filter(|_| allow_side_switch),
    ) {
        (zone.left_margin, zone.right_margin) =
            clamp_margins(zone.left_margin, zone.right_margin, content_width);
        zones.push(AnchoredFloatingZone {
            zone,
            anchor_block_index: block_index,
            margin_relative: false,
        });
    }
    Ok(())
}

fn table_floating_zone(
    table: &TableBlock,
    measure: &TableExtent,
    content_width: f64,
    column_width: Option<f64>,
) -> Option<FloatingZone> {
    let floating = table.floating.as_ref()?;
    let right_aligned =
        crate::cell_layout::right_aligned_float_offset(table, content_width, measure.total_width);
    let x = if let Some(value) = right_aligned.or(floating.tblp_x) {
        value
    } else {
        match floating.tblp_x_spec.as_deref() {
            Some("right" | "outside") => content_width - measure.total_width,
            Some("center") => (content_width - measure.total_width) / 2.0,
            Some("left" | "inside") => 0.0,
            _ if table.justification.as_deref() == Some("center") => {
                (content_width - measure.total_width) / 2.0
            }
            _ if table.justification.as_deref() == Some("right") => {
                content_width - measure.total_width
            }
            _ => 0.0,
        }
    };
    Some(table_floating_zone_at_x(
        floating,
        measure,
        content_width,
        x,
        column_width,
        right_aligned.is_some(),
    ))
}

fn table_floating_zone_at_x(
    floating: &FloatingTablePosition,
    measure: &TableExtent,
    content_width: f64,
    x: f64,
    column_width: Option<f64>,
    right_aligned: bool,
) -> FloatingZone {
    let margin_right_of_table = x + measure.total_width + floating.right_from_text.unwrap_or(12.0);
    let margin_left_of_table = content_width - x + floating.left_from_text.unwrap_or(12.0);
    let main_text_on_right = !right_aligned && x < content_width / 2.0;
    let text_on_right = column_width
        .filter(|width| width.is_finite() && *width > 0.0 && *width == content_width)
        .filter(|_| {
            matches!(
                floating.horz_anchor.as_deref(),
                None | Some("text" | "margin")
            ) && !matches!(floating.tblp_x_spec.as_deref(), Some("inside" | "outside"))
                && match floating.tblp_x {
                    Some(offset) => offset.is_finite(),
                    None => matches!(
                        floating.tblp_x_spec.as_deref(),
                        Some("left" | "right" | "center")
                    ),
                }
        })
        .filter(|width| measure.total_width > *width / 2.0)
        // Only where the side main picks leaves no room at all, so its text
        // runs full width under the table.
        .filter(|width| {
            let main_margin = if main_text_on_right {
                margin_right_of_table
            } else {
                margin_left_of_table
            };
            main_margin >= width.max(1.0)
        })
        .and_then(|width| {
            let (left_space, right_space) =
                table_wrap_gaps(floating, measure.total_width, width, x);
            (left_space >= MIN_WRAP_SEGMENT_WIDTH || right_space >= MIN_WRAP_SEGMENT_WIDTH)
                .then_some(right_space >= left_space)
        })
        .unwrap_or(main_text_on_right);
    let (left_margin, right_margin) = if text_on_right {
        (margin_right_of_table, 0.0)
    } else {
        (0.0, margin_left_of_table)
    };
    let top_y = floating.tblp_y.unwrap_or(0.0);
    FloatingZone {
        left_margin,
        right_margin,
        top_y: top_y - floating.top_from_text.unwrap_or(0.0),
        bottom_y: top_y + measure.total_height + floating.bottom_from_text.unwrap_or(0.0),
        segments: Vec::new(),
        full_width_block: false,
    }
}

fn extract_text_box_zone(
    text_box: &TextBoxBlock,
    block_index: usize,
    content_width: f64,
    page_geometry: Option<&FloatPageGeometry>,
    zones: &mut Vec<AnchoredFloatingZone>,
) {
    if text_box.display_mode.as_deref() != Some("float")
        && !matches!(
            text_box.wrap_type.as_deref(),
            Some("square" | "tight" | "through" | "behind" | "inFront" | "topAndBottom")
        )
    {
        return;
    }
    if matches!(text_box.wrap_type.as_deref(), Some("behind" | "inFront")) {
        return;
    }
    let height = text_box.height.unwrap_or(0.0);
    if text_box.width <= 0.0 || height <= 0.0 {
        return;
    }
    let margin_relative = is_margin_relative(text_box.position.as_ref());
    if text_box.wrap_type.as_deref() == Some("topAndBottom") {
        let raw_top = anchored_vertical_top(text_box.position.as_ref(), height, page_geometry);
        let bottom_y = raw_top + height + text_box.dist_bottom.unwrap_or(0.0);
        if bottom_y <= 0.0 {
            return;
        }
        zones.push(AnchoredFloatingZone {
            zone: FloatingZone {
                left_margin: 0.0,
                right_margin: 0.0,
                top_y: (raw_top - text_box.dist_top.unwrap_or(0.0)).max(0.0),
                bottom_y,
                segments: Vec::new(),
                full_width_block: true,
            },
            anchor_block_index: block_index,
            margin_relative,
        });
        return;
    }
    let top_y = text_box
        .position
        .as_ref()
        .and_then(|value| value.vertical.as_ref())
        .and_then(|value| value.pos_offset)
        .map_or(0.0, emu_to_pixels);
    let (left_margin, right_margin) = anchored_margins(
        text_box.position.as_ref(),
        text_box.css_float.as_deref(),
        text_box.width,
        text_box.dist_left.unwrap_or(12.0),
        text_box.dist_right.unwrap_or(12.0),
        content_width,
    );
    if left_margin <= 0.0 && right_margin <= 0.0 {
        return;
    }
    zones.push(AnchoredFloatingZone {
        zone: FloatingZone {
            left_margin,
            right_margin,
            top_y: top_y - text_box.dist_top.unwrap_or(0.0),
            bottom_y: top_y + height + text_box.dist_bottom.unwrap_or(0.0),
            segments: Vec::new(),
            full_width_block: false,
        },
        anchor_block_index: block_index,
        margin_relative,
    });
}

fn anchored_margins(
    position: Option<&ImageRunPosition>,
    css_float: Option<&str>,
    width: f64,
    dist_left: f64,
    dist_right: f64,
    content_width: f64,
) -> (f64, f64) {
    let horizontal = position.and_then(|value| value.horizontal.as_ref());
    let (left, right) = if horizontal.and_then(|value| value.align.as_deref()) == Some("left") {
        (width + dist_right, 0.0)
    } else if horizontal.and_then(|value| value.align.as_deref()) == Some("right") {
        (0.0, width + dist_left)
    } else if let Some(offset) = horizontal.and_then(|value| value.pos_offset) {
        let x = emu_to_pixels(offset);
        if x < content_width / 2.0 {
            (x + width + dist_right, 0.0)
        } else {
            (0.0, content_width - x + dist_left)
        }
    } else if css_float == Some("left") {
        (width + dist_right, 0.0)
    } else if css_float == Some("right") {
        (0.0, width + dist_left)
    } else {
        (0.0, 0.0)
    };
    clamp_margins(left, right, content_width)
}

fn clamp_margins(left: f64, right: f64, content_width: f64) -> (f64, f64) {
    let width = content_width.max(1.0);
    let left = left.max(0.0);
    let right = right.max(0.0);
    if left >= width || right >= width || left + right >= width {
        (0.0, 0.0)
    } else {
        (left, right)
    }
}

fn is_margin_relative(position: Option<&ImageRunPosition>) -> bool {
    matches!(
        position
            .and_then(|value| value.vertical.as_ref())
            .and_then(|value| value.relative_to.as_deref()),
        Some("margin" | "page")
    )
}

fn anchored_vertical_top(
    position: Option<&ImageRunPosition>,
    height: f64,
    geometry: Option<&FloatPageGeometry>,
) -> f64 {
    let Some(vertical) = position.and_then(|value| value.vertical.as_ref()) else {
        return 0.0;
    };
    let page_height = geometry.map_or(0.0, |value| value.page_height);
    let margin_top = geometry.map_or(0.0, |value| value.margin_top);
    let content_height = geometry.map_or(0.0, |value| value.content_height);
    let (base, size) = match vertical.relative_to.as_deref() {
        Some("paragraph" | "line") => (0.0, 0.0),
        Some("page") => (-margin_top, page_height),
        Some("topMargin") => (-margin_top, margin_top),
        Some("bottomMargin") => (content_height, margin_top),
        _ => (0.0, content_height),
    };
    match vertical.align.as_deref() {
        Some("top") => base,
        Some("center") if size != 0.0 => base + (size - height) / 2.0,
        Some("bottom") if size != 0.0 => base + size - height,
        _ if vertical.pos_offset.is_some() => {
            base + emu_to_pixels(vertical.pos_offset.unwrap_or(0.0))
        }
        _ if matches!(vertical.relative_to.as_deref(), Some("paragraph" | "line")) => 0.0,
        _ => base,
    }
}

fn emu_to_pixels(value: f64) -> f64 {
    value / 9_525.0
}

fn measure_shape(
    shape: &mut ShapeBlock,
    config: &MeasurementConfig,
    in_table_cell: bool,
) -> Result<ShapeExtent, String> {
    let properties = shape.text_body_properties.as_deref();
    let [left, right, top, bottom] = shape_text_insets(properties, shape.stroke.as_deref());
    let vertical = properties.and_then(|p| p.direction());
    let inner_width = if matches!(vertical, Some("vertical" | "vertical270")) {
        shape.height - top - bottom
    } else {
        shape.width - left - right
    }
    .max(1.0);
    let inner_width = if properties.and_then(|p| p.wrap.as_ref()?.as_deref()) == Some("none") {
        1_000_000.0
    } else {
        inner_width
    };
    let context = ParagraphMeasureContext {
        in_table_cell,
        ..Default::default()
    };
    let inner_measures = shape
        .inner_text
        .as_mut()
        .map(|paragraphs| {
            paragraphs
                .iter_mut()
                .map(|paragraph| {
                    measure_inline_shape_text(paragraph, config, in_table_cell)?;
                    measure_paragraph_with_context(paragraph, inner_width, config, context)
                })
                .collect::<Result<Vec<_>, _>>()
        })
        .transpose()?
        .unwrap_or_default();
    shape.inner_measures = Some(inner_measures.clone());
    for child in &mut shape.children {
        measure_shape(child, config, in_table_cell)?;
    }
    Ok(ShapeExtent {
        width: shape.width,
        height: shape.height,
        inner_measures: Some(inner_measures),
    })
}

fn measure_cell_blocks_with_table_floats(
    blocks: &mut [LayoutBlock],
    content_width: f64,
    measurement: TableCellMeasurement<'_>,
) -> Result<Vec<BlockExtent>, String> {
    let config = measurement.config;
    let mut measured = Vec::with_capacity(blocks.len());
    let mut zones = Vec::new();
    let mut y = 0.0_f64;
    let mut previous_after = 0.0_f64;
    for block in blocks {
        let spacing = match &*block {
            LayoutBlock::Paragraph(paragraph) => paragraph
                .attrs
                .as_ref()
                .and_then(|attrs| attrs.spacing.as_ref()),
            _ => None,
        };
        let before = spacing.and_then(|spacing| spacing.before).unwrap_or(0.0);
        let after = spacing.and_then(|spacing| spacing.after).unwrap_or(0.0);
        // `y` tracks the paragraph's top, space-before included, which is the
        // origin the measurer probes float zones from.
        y += (previous_after - before).max(0.0);
        let extent = match &mut *block {
            LayoutBlock::Paragraph(paragraph) => {
                let context = ParagraphMeasureContext {
                    floating_zones: (!zones.is_empty()).then_some(zones.as_slice()),
                    cumulative_y: y,
                    ..ParagraphMeasureContext::TABLE_CELL
                };
                measure_inline_shape_text(paragraph, config, context.in_table_cell)?;
                BlockExtent::Paragraph(measure_paragraph_with_context(
                    paragraph,
                    content_width,
                    config,
                    context,
                )?)
            }
            _ => measurement.measure_block(
                block,
                content_width,
                true,
                ParagraphMeasureContext::TABLE_CELL,
            )?,
        };
        if let (LayoutBlock::Table(table), BlockExtent::Table(measure)) = (&*block, &extent)
            && let Some(floating) = table.floating.as_ref()
            && nested_table_float_offset(table.floating.as_ref()).is_some()
        {
            let x = nested_table_horizontal_offset(
                Some(floating),
                table.justification.as_deref(),
                table.indent,
                table.compatibility_mode,
                table.cell_margin_left,
                measure.total_width,
                content_width,
            );
            let mut zone =
                table_floating_zone_at_x(floating, measure, content_width, x, None, false);
            zone.top_y += y;
            zone.bottom_y += y;
            zones.push(zone);
        } else {
            y += extent_height(&extent) - after;
        }
        previous_after = after;
        measured.push(extent);
    }
    Ok(measured)
}

/// The width a paragraph wants when nothing forces it to wrap: its widest
/// typeset line plus the indents that sit beside it.
fn paragraph_content_width(
    paragraph: &crate::types::ParagraphBlock,
    budget: f64,
    config: &MeasurementConfig,
) -> Result<f64, String> {
    let indent = paragraph
        .attrs
        .as_ref()
        .and_then(|attrs| attrs.indent.as_ref());
    let extent = measure_paragraph_with_context(
        paragraph,
        budget,
        config,
        ParagraphMeasureContext::TABLE_CELL,
    )?;
    if let Some(marker) = extent
        .lines
        .first()
        .and_then(|line| line.inline_list_marker.as_ref())
    {
        let edge = |value: Option<f64>| value.unwrap_or(0.0);
        let first_line = indent.map_or(0.0, |indent| edge(indent.first_line));
        let sides = indent.map_or(0.0, |indent| edge(indent.left) + edge(indent.right));
        let first_line_advance = first_line + marker.advance;
        return Ok(extent
            .lines
            .iter()
            .enumerate()
            .map(|(index, line)| {
                sides + line.width + if index == 0 { first_line_advance } else { 0.0 }
            })
            .fold(0.0_f64, f64::max));
    }

    let edge = |value: Option<f64>| value.unwrap_or(0.0).max(0.0);
    let first_line = indent.map_or(0.0, |indent| edge(indent.first_line));
    let widest = extent
        .lines
        .iter()
        .enumerate()
        .map(|(index, line)| line.width + if index == 0 { first_line } else { 0.0 })
        .fold(0.0_f64, f64::max);
    Ok(widest + indent.map_or(0.0, |indent| edge(indent.left) + edge(indent.right)))
}

/// Per-column widest unwrapped content, for `columns` only; every other entry
/// stays zero so [`grow_content_sized_columns`] leaves it alone. The lines of a
/// rotated cell count with their heights.
fn column_content_maximums(
    table: &TableBlock,
    columns: &[usize],
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<Vec<f64>, String> {
    let mut maximums = vec![0.0_f64; count_table_columns(table)];
    for entry in resolve_cell_grid(table) {
        if entry.col_span != 1 || !columns.contains(&entry.column_index) {
            continue;
        }
        let Some(cell) = table
            .rows
            .get(entry.row_index)
            .and_then(|row| row.cells.get(entry.cell_index))
        else {
            continue;
        };
        let left = cell
            .padding
            .as_ref()
            .map_or(DEFAULT_CELL_PADDING_X, |padding| padding.left);
        let right = cell
            .padding
            .as_ref()
            .map_or(DEFAULT_CELL_PADDING_X, |padding| padding.right);
        let turned = is_rotated(cell);
        let budget =
            cell_blocks_width(table, entry.row_index, cell, content_width, content_width).max(1.0);
        let mut widest = 0.0_f64;
        for block in &cell.blocks {
            if let LayoutBlock::Paragraph(paragraph) = block {
                if turned {
                    let context = ParagraphMeasureContext::TABLE_CELL;
                    let mut block = block.clone();
                    widest += extent_height(&measure_block_with_context(
                        &mut block, budget, config, context,
                    )?);
                } else {
                    widest = widest.max(paragraph_content_width(paragraph, budget, config)?);
                }
            }
        }
        if widest > 0.0
            && let Some(slot) = maximums.get_mut(entry.column_index)
        {
            *slot = slot.max(widest + left + right);
        }
    }
    Ok(maximums)
}

fn cell_content_widths(
    cell: &crate::types::TableCell,
    content_width: f64,
    config: &MeasurementConfig,
) -> Option<crate::table_grid::CellWidths> {
    cell_widths(cell, content_width, None, config)
}

/// [`cell_content_widths`], where content of unknown width counts with an estimate of at most
/// `room` when that is given.
fn cell_widths(
    cell: &crate::types::TableCell,
    content_width: f64,
    room: Option<f64>,
    config: &MeasurementConfig,
) -> Option<crate::table_grid::CellWidths> {
    if matches!(cell.text_direction.as_deref(), Some("btLr" | "tbRl")) {
        return None;
    }
    let padding = cell
        .padding
        .as_ref()
        .map_or(2.0 * DEFAULT_CELL_PADDING_X, |padding| {
            padding.left + padding.right
        });
    let padding_right = cell
        .padding
        .as_ref()
        .map_or(DEFAULT_CELL_PADDING_X, |padding| padding.right);
    let content_width = (content_width - padding).max(1.0);
    let estimate = |width: Option<f64>| {
        room.map(|room| {
            let width = width.map_or(room, |width| width.min(room));
            (width, width)
        })
    };
    let mut minimum = 0.0_f64;
    let mut maximum = 0.0_f64;
    let mut kept = [0.0_f64; 2];
    for block in &cell.blocks {
        let widths = match block {
            LayoutBlock::Paragraph(paragraph) => {
                let known = painted_indent_matches(paragraph)
                    && !paragraph.runs.iter().any(
                        |run| matches!(run, crate::types::Run::Image(image) if floating_image_run(image)),
                    );
                match known
                    .then(|| {
                        crate::typed_measure::intrinsic_widths(paragraph, content_width, config)
                    })
                    .flatten()
                {
                    Some(widths) => widths,
                    None => {
                        let width = paragraph_minimum(paragraph, content_width, room?, config);
                        (width, width)
                    }
                }
            }
            LayoutBlock::Table(table) if crate::table_grid::nested_table_width(table).is_none() => {
                room?;
                estimate(unsized_table_minimum(table, content_width, config))?
            }
            LayoutBlock::Table(table) => {
                let overhang = crate::table_grid::nested_table_overhang(table, padding_right);
                let stated = crate::table_grid::nested_table_width(table)?;
                let words = if is_autofit(table) {
                    nested_words_width(table, content_width, config)
                } else {
                    0.0
                };
                // A table that grows for its words does not hang into the margins.
                let width = if words > stated {
                    words
                } else {
                    stated - overhang
                };
                if crate::table_grid::shrinkable_text_grid(table) {
                    kept[0] = kept[0].max(width.min(words));
                    minimum = minimum.max(width);
                    maximum = maximum.max(width);
                    continue;
                }
                (width, width)
            }
            LayoutBlock::Image(image) if image.anchor.is_none() => (image.width, image.width),
            LayoutBlock::Shape(shape) if !anchored_shape(shape) => (shape.width, shape.width),
            LayoutBlock::Image(image) => estimate(Some(
                image
                    .rotation_bounds
                    .as_ref()
                    .and_then(|b| b.width)
                    .unwrap_or(image.width),
            ))?,
            LayoutBlock::Shape(shape) => estimate(Some(shape.width))?,
            LayoutBlock::Chart(chart) => (chart.width, chart.width),
            LayoutBlock::TextBox(text_box) => (text_box.width, text_box.width),
            LayoutBlock::Reserved(reserved) => {
                let width = reserved.width.unwrap_or_default();
                (width, width)
            }
            _ => continue,
        };
        minimum = minimum.max(widths.0);
        maximum = maximum.max(widths.1);
        kept = kept.map(|kept| kept.max(widths.0));
    }
    Some((
        minimum + padding,
        maximum + padding,
        kept.map(|kept| kept + padding),
    ))
}

/// The width of the paragraph's longest word, or of a floating picture in at most `room`. An indent
/// into the margin is left out and a hanging one counts in full.
fn paragraph_minimum(
    paragraph: &ParagraphBlock,
    content_width: f64,
    room: f64,
    config: &MeasurementConfig,
) -> f64 {
    let mut text = paragraph.clone();
    let mut widest = 0.0_f64;
    text.runs.retain(|run| match run {
        crate::types::Run::Image(image) if floating_image_run(image) => {
            let width = image
                .rotation_bounds
                .as_ref()
                .and_then(|b| b.width)
                .unwrap_or(image.width);
            widest = widest.max(width.min(room));
            false
        }
        _ => true,
    });
    let mut hanging = 0.0;
    if !painted_indent_matches(paragraph)
        && let Some(indent) = text.attrs.as_mut().and_then(|attrs| attrs.indent.as_mut())
    {
        hanging = indent.hanging.unwrap_or_default().max(0.0);
        for side in [&mut indent.left, &mut indent.right, &mut indent.first_line] {
            *side = side.map(|value| value.max(0.0));
        }
    }
    crate::typed_measure::min_content_width(&text, content_width, config)
        .map_or(room, |width| (width + hanging).max(widest))
}

/// The width that a nested table without a usable stated width needs to keep its words as they are.
fn unsized_table_minimum(
    table: &TableBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Option<f64> {
    let words = nested_words_width(table, content_width, config);
    if words <= 0.0 {
        return None;
    }
    let stated = |parent| {
        crate::table_grid::resolve_table_width_px(table.width, table.width_type.as_deref(), parent)
    };
    let width = match table.width_type.as_deref() {
        Some("pct") if is_autofit(table) => words / stated(1.0)?.min(1.0),
        Some("pct") => return None,
        Some("dxa") => words.max(stated(0.0)?),
        _ => table
            .grid_widths
            .as_ref()
            .or(table.column_widths.as_ref())?
            .iter()
            .sum::<f64>()
            .max(words),
    };
    Some(width + table.indent.unwrap_or_default().max(0.0))
}

fn is_autofit(table: &TableBlock) -> bool {
    table
        .width_algorithm
        .as_deref()
        .or(table.layout_mode.as_deref())
        .or(table.table_layout.as_deref())
        == Some("autofit")
}

/// Gives the cells of unknown content width in an autofit table an estimate from the columns it
/// has, so that they can spare what they do not need.
fn estimate_unknown_cells(
    table: &mut TableBlock,
    content_widths: &mut [Vec<Option<crate::table_grid::CellWidths>>],
    columns: &[f64],
    content_width: f64,
    measurement: TableCellMeasurement<'_>,
) -> Result<(), String> {
    if !is_autofit(table) {
        return Ok(());
    }
    let grid = resolve_cell_grid(table);
    let turned = |cell: &crate::types::TableCell| {
        is_rotated(cell)
            && !cell
                .blocks
                .iter()
                .any(|block| matches!(block, LayoutBlock::Table(_)))
    };
    // This pass is read for the turned cells alone. Measuring the others too would double the work
    // with every level of nesting.
    let mut aside = Vec::new();
    let mut measures = false;
    for (row_index, row) in table.rows.iter_mut().enumerate() {
        for (cell_index, cell) in row.cells.iter_mut().enumerate() {
            if content_widths[row_index][cell_index].is_none() && turned(cell) {
                measures = true;
            } else {
                aside.push((row_index, cell_index, std::mem::take(&mut cell.blocks)));
            }
        }
    }
    let rows = if measures {
        measure_table_cells(
            table,
            &grid,
            columns,
            content_width,
            columns.iter().sum(),
            true,
            measurement,
        )
    } else {
        Ok(Vec::new())
    };
    for (row_index, cell_index, blocks) in aside {
        table.rows[row_index].cells[cell_index].blocks = blocks;
    }
    let rows = rows?;
    for entry in &grid {
        let widths = &mut content_widths[entry.row_index][entry.cell_index];
        if widths.is_some() {
            continue;
        }
        let cell = &table.rows[entry.row_index].cells[entry.cell_index];
        let current: f64 = columns
            .iter()
            .skip(entry.column_index)
            .take(entry.col_span)
            .sum();
        // At the table's outer edge a border wider than the left margin moves the content by its
        // width.
        let row = &table.rows[entry.row_index];
        let outer = if table.bidi == Some(true) {
            entry.column_index + entry.col_span + row.grid_after.unwrap_or(0).min(16_384) as usize
                >= columns.len()
        } else {
            entry.column_index == row.grid_before.unwrap_or(0).min(16_384) as usize
        };
        let inset = left_border_inset(cell);
        let moved = outer && cell.padding.as_ref().is_none_or(|p| p.left < inset);
        let inset = if moved { inset } else { 0.0 };
        let room = (current - cell_horizontal_padding(cell) - inset).max(0.0);
        *widths = if turned(cell) {
            cell_content_minimum(table, entry, &rows, content_width, measurement.config)
                .flatten()
                .map(|width| (width, width, [width; 2]))
        } else if is_rotated(cell) {
            None
        } else {
            cell_widths(cell, content_width, Some(room), measurement.config)
        }
        .map(|(minimum, maximum, kept)| {
            (
                minimum + inset,
                maximum.max(current),
                kept.map(|kept| kept + inset),
            )
        });
    }
    Ok(())
}

/// The narrowest a nested text table gets with every word whole, or zero when that is unknown.
fn nested_words_width(table: &TableBlock, content_width: f64, config: &MeasurementConfig) -> f64 {
    let Some(widths) = table_content_widths(table, content_width, config, true) else {
        return 0.0;
    };
    let mut grid = resolve_cell_grid(table);
    grid.sort_unstable_by_key(|cell| cell.column_index);
    let stored = table
        .grid_widths
        .as_deref()
        .or(table.column_widths.as_deref())
        .unwrap_or_default();
    // Each cell constrains the distance between two grid lines, including across merged columns.
    let mut columns = 0;
    let mut lines = vec![0.0_f64];
    let mut settled = 0;
    for cell in grid {
        let Some((minimum, ..)) = widths[cell.row_index][cell.cell_index] else {
            return 0.0;
        };
        let start = cell.column_index;
        let end = start + cell.col_span;
        if end > 16_384 {
            return 0.0;
        }
        columns = columns.max(end + table.rows[cell.row_index].grid_after.unwrap_or(0) as usize);
        // Starts are sorted. A gap beyond all previous spans is skipped in every row.
        let covered = lines.len() - 1;
        if end > covered {
            lines.resize(end + 1, 0.0);
        }
        while settled < start {
            let gap = if settled >= covered {
                stored.get(settled).copied().unwrap_or_default()
            } else {
                0.0
            };
            lines[settled + 1] = lines[settled + 1].max(lines[settled] + gap);
            settled += 1;
        }
        lines[end] = lines[end].max(lines[start] + minimum);
    }
    let trailing: f64 = stored.iter().take(columns).skip(lines.len() - 1).sum();
    lines.into_iter().fold(0.0, f64::max) + trailing
}

/// The narrowest and the widest width of a nested table that keeps its own widths. Neither depends
/// on the column it is in now, so fitting that column twice gives the same width.
fn nested_table_widths(
    table: &TableBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<(f64, f64), String> {
    if table.width_type.as_deref() == Some("pct")
        && let Some(columns) = content_fitted_column_widths(table, content_width, config)?
    {
        let width: f64 = columns.iter().sum();
        // It fills this share of the cell, which is as much wider than the content where there is room.
        let share = crate::table_grid::resolve_table_width_px(table.width, Some("pct"), 1.0)
            .map_or(1.0, |share| share.min(1.0));
        let widest = (width / share).min(content_width).max(width);
        // Its lines may break where another column needs the room, its words may not.
        let narrowest = match is_autofit(table) {
            true => measure_table(&mut table.clone(), 1.0, config)?.total_width / share,
            false => width,
        };
        return Ok((narrowest.min(widest), widest));
    }
    let mut table = table.clone();
    let widest = measure_table(&mut table, content_width, config)?.total_width;
    let narrowest = measure_table(&mut table, 1.0, config)?.total_width;
    Ok((narrowest.min(widest), widest))
}

/// The width the blocks of a cell get in a table measured at `content_width`. The lines of a
/// rotated cell run along the stated height of its rows.
pub fn cell_blocks_width(
    table: &TableBlock,
    row_index: usize,
    cell: &crate::types::TableCell,
    cell_width: f64,
    content_width: f64,
) -> f64 {
    if !is_rotated(cell) {
        return cell_width - cell_horizontal_padding(cell);
    }
    let rows = &table.rows[row_index..];
    let height = rows[0].height.map(|_| {
        rows.iter()
            .take(cell.row_span.unwrap_or(1.0).max(1.0) as usize)
            .filter_map(|row| row.height)
            .sum::<f64>()
    });
    let margins = cell
        .padding
        .as_ref()
        .map_or(0.0, |padding| padding.top + padding.bottom);
    height.unwrap_or(content_width) - margins
}

/// The narrowest and the widest useful width of a cell whose content intrinsic sizing can't tell.
/// `room` is what [`cell_blocks_width`] gives a cell as wide as the text area.
fn measured_cell_widths(
    cell: &crate::types::TableCell,
    room: f64,
    config: &MeasurementConfig,
) -> Result<(f64, f64), String> {
    let padding = cell_horizontal_padding(cell);
    if is_rotated(cell) {
        let mut lines = 0.0;
        for block in &mut cell.blocks.clone() {
            let context = ParagraphMeasureContext::TABLE_CELL;
            lines += extent_height(&measure_block_with_context(block, room, config, context)?);
        }
        return Ok((lines + padding, lines + padding));
    }
    let mut minimum = 0.0_f64;
    let mut maximum = 0.0_f64;
    for block in &cell.blocks {
        let (narrowest, widest) = match block {
            LayoutBlock::Paragraph(paragraph) => {
                let text = paragraph_content_width(paragraph, room, config)?;
                let word = crate::typed_measure::min_content_width(paragraph, room, config);
                let floating = paragraph
                    .runs
                    .iter()
                    .filter_map(|run| match run {
                        Run::Image(image) if floating_image_run(image) => Some(image.width),
                        _ => None,
                    })
                    .fold(0.0, f64::max);
                (word.unwrap_or(text).max(floating), text.max(floating))
            }
            LayoutBlock::Table(table) => {
                let (narrowest, widest) = nested_table_widths(table, room, config)?;
                let indent = table.indent.unwrap_or(0.0).max(0.0);
                (narrowest + indent, widest + indent)
            }
            LayoutBlock::Image(image) => (image.width, image.width),
            LayoutBlock::Shape(shape) if !anchored_shape(shape) => (shape.width, shape.width),
            LayoutBlock::Chart(chart) => (chart.width, chart.width),
            LayoutBlock::TextBox(text_box) => (text_box.width, text_box.width),
            _ => continue,
        };
        minimum = minimum.max(narrowest);
        maximum = maximum.max(widest);
    }
    Ok((minimum + padding, maximum + padding))
}

/// The widths that fit the columns of a table to their content within `content_width`, whatever
/// widths the table, its cells and its grid state. `None` when its indent leaves them no room.
pub fn content_fitted_column_widths(
    table: &TableBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<Option<Vec<f64>>, String> {
    let mut fitted = table.clone();
    fitted.width = None;
    fitted.width_type = None;
    fitted.preferred_width = None;
    for (row_index, row) in fitted.rows.iter_mut().enumerate() {
        for (index, cell) in row.cells.iter_mut().enumerate() {
            let (minimum, maximum) = match cell_content_widths(cell, content_width, config) {
                Some((minimum, maximum, _)) => (minimum, maximum),
                None => {
                    let room =
                        cell_blocks_width(table, row_index, cell, content_width, content_width);
                    measured_cell_widths(cell, room.max(1.0), config)?
                }
            };
            // An empty cell without margins has no width, so its column gets the empty one.
            let inset = if maximum > 0.0 && (index == 0 || table.bidi == Some(true)) {
                left_border_inset(cell)
            } else {
                0.0
            };
            cell.min_content_width = Some(minimum + inset);
            cell.max_content_width = Some(maximum + inset);
            cell.width = None;
            cell.width_value = None;
            cell.width_type = None;
            cell.preferred_width = None;
        }
    }
    Ok(content_only_column_widths(fitted, content_width))
}

/// Whether painting and intrinsic sizing agree for the paragraph's indents.
fn painted_indent_matches(paragraph: &crate::types::ParagraphBlock) -> bool {
    let Some(attrs) = paragraph.attrs.as_ref() else {
        return true;
    };
    let Some(indent) = attrs.indent.as_ref() else {
        return true;
    };
    let left = indent.left.unwrap_or(0.0);
    let right = indent.right.unwrap_or(0.0);
    let hanging = indent.hanging.unwrap_or(0.0);
    if [left, right, indent.first_line.unwrap_or(0.0), hanging]
        .iter()
        .any(|value| *value < 0.0)
    {
        return false;
    }
    if hanging == 0.0 {
        return true;
    }
    let marker = attrs.list_marker_hidden != Some(true)
        && attrs
            .list_marker
            .as_ref()
            .is_some_and(|marker| !marker.is_empty());
    let covers = |leading: f64| leading > 0.0 && !(marker && hanging > leading);
    let may_be_rtl = attrs.bidi == Some(true)
        || paragraph
            .runs
            .iter()
            .any(|run| matches!(run, crate::types::Run::Text(text) if text.fmt.rtl == Some(true)));
    covers(left) && (!may_be_rtl || covers(right))
}

/// Floating drawings paint at their own width, which intrinsic sizing doesn't see.
fn floating_image_run(image: &crate::types::ImageRun) -> bool {
    image.display_mode.as_deref() == Some("float")
        || matches!(
            image.wrap_type.as_deref(),
            Some("square" | "tight" | "through" | "behind" | "inFront")
        )
}

/// The drawn left border that painting insets a first-column cell's content by
/// without narrowing it, so intrinsic widths can't size that cell.
fn left_border_inset(cell: &crate::types::TableCell) -> f64 {
    cell.borders
        .as_ref()
        .and_then(|borders| borders.left.as_ref())
        .filter(|border| {
            !matches!(border.style.as_deref(), Some("none" | "nil")) && border.width != Some(0.0)
        })
        .map_or(0.0, |border| border.width.unwrap_or(1.0))
        .max(0.0)
}

fn table_content_widths(
    table: &TableBlock,
    content_width: f64,
    config: &MeasurementConfig,
    inner: bool,
) -> Option<Vec<Vec<Option<crate::table_grid::CellWidths>>>> {
    if !matches!(
        table
            .width_algorithm
            .as_deref()
            .or(table.layout_mode.as_deref())
            .or(table.table_layout.as_deref()),
        Some("fixed" | "autofit")
    ) {
        return None;
    }
    if table
        .rows
        .iter()
        .any(|row| row.cells.iter().any(|cell| cell.grid_start.is_some()))
    {
        return None;
    }
    let fixed = table
        .width_algorithm
        .as_deref()
        .or(table.layout_mode.as_deref())
        .or(table.table_layout.as_deref())
        == Some("fixed");
    // Of the tables that hold no other one, only an inner one that has to narrow is read beside a
    // left border.
    let explicit_grid = inner
        && table.width_type.as_deref() == Some("dxa")
        && table.width.is_some_and(|v| v > 0.0)
        && table.bidi != Some(true)
        && table
            .layout_mode
            .as_deref()
            .or(table.table_layout.as_deref())
            == Some("autofit")
        && table
            .grid_widths
            .as_ref()
            .or(table.column_widths.as_ref())
            .is_some_and(|v| !v.is_empty())
        && table.rows.iter().flat_map(|row| &row.cells).all(|cell| {
            cell.width_type.as_deref() == Some("dxa") && cell.width_value.is_some_and(|v| v > 0.0)
        });
    let nested = crate::table_grid::has_absolute_nested_table(table);
    Some(
        table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .enumerate()
                    .map(|(cell_index, cell)| {
                        if fixed
                            && cell
                                .blocks
                                .iter()
                                .any(|block| matches!(block, LayoutBlock::Table(_)))
                        {
                            return None;
                        }
                        let inset = left_border_inset(cell);
                        if (cell_index == 0 || table.bidi == Some(true))
                            && inset > 0.0
                            && (!(explicit_grid || nested)
                                || cell.padding.as_ref().is_none_or(|p| p.left < inset))
                        {
                            return None;
                        }
                        cell_content_widths(cell, content_width, config).map(
                            |(minimum, maximum, kept)| {
                                (
                                    cell.min_content_width.unwrap_or(minimum),
                                    cell.max_content_width.unwrap_or(maximum),
                                    kept.map(|kept| {
                                        cell.min_content_width
                                            .filter(|_| kept == minimum)
                                            .unwrap_or(kept)
                                    }),
                                )
                            },
                        )
                    })
                    .collect()
            })
            .collect(),
    )
}

#[cfg(test)]
fn measure_table_column_widths(
    table: &TableBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Vec<f64> {
    fitted_table_column_widths(table, content_width, config).0
}

#[cfg(test)]
fn fitted_table_column_widths(
    table: &TableBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> (Vec<f64>, bool) {
    let content_widths = table_content_widths(table, content_width, config, false);
    resolve_content_fitted_column_widths_with_percentage_basis(
        table,
        content_width,
        table_percentage_basis(table, content_width),
        content_widths.as_deref(),
    )
}

/// Measures every cell's blocks at its columns' width, a rotated cell at its
/// row's height; heights stay zero for the caller to settle.
fn measure_table_cells(
    table: &mut TableBlock,
    grid: &[ResolvedGridCell],
    column_widths: &[f64],
    content_width: f64,
    target_width: f64,
    unknown: bool,
    measurement: TableCellMeasurement<'_>,
) -> Result<Vec<TableRowExtent>, String> {
    let config = measurement.config;
    let mut rows = Vec::with_capacity(table.rows.len());

    for (row_index, row) in table.rows.iter_mut().enumerate() {
        let mut cells = Vec::with_capacity(row.cells.len());
        for (cell_index, cell) in row.cells.iter_mut().enumerate() {
            let resolved = grid
                .iter()
                .find(|entry| entry.row_index == row_index && entry.cell_index == cell_index);
            let column_index = resolved.map_or(0, |entry| entry.column_index);
            let col_span = cell.col_span.unwrap_or(1.0).max(1.0) as usize;
            let mut cell_width = column_widths
                .iter()
                .skip(column_index)
                .take(col_span)
                .sum::<f64>();
            if cell_width == 0.0 {
                cell_width = if unknown {
                    cell.width.filter(|width| *width > 0.0).or_else(|| {
                        legacy_preferred_width_px(
                            None,
                            cell.width_value,
                            cell.width_type.as_deref(),
                            target_width,
                            None,
                        )
                    })
                } else {
                    preferred_width_px(
                        cell.preferred_width.as_ref(),
                        cell.width_value,
                        cell.width_type.as_deref(),
                        target_width,
                        cell.width,
                    )
                }
                .unwrap_or(100.0);
            }
            let left = cell
                .padding
                .as_ref()
                .map_or(DEFAULT_CELL_PADDING_X, |padding| padding.left);
            let right = cell
                .padding
                .as_ref()
                .map_or(DEFAULT_CELL_PADDING_X, |padding| padding.right);
            let rotated = is_rotated(cell);
            let measure_width = if rotated {
                let padding = cell
                    .padding
                    .as_ref()
                    .map_or(0.0, |padding| padding.top + padding.bottom);
                row.height.unwrap_or(content_width) - padding
            } else {
                cell_width - left - right
            };
            let mut measures = TableCellMeasurement {
                cell_margin_right: Some(if rotated { 0.0 } else { right }),
                ..measurement
            }
            .measure_cell(&mut cell.blocks, measure_width.max(1.0))?;
            if rotated
                && (config.font_chains.values().all(Vec::is_empty)
                    || config
                        .font_chains
                        .contains_key("@betteroffice/fonts/coverage"))
            {
                for (block, measure) in cell.blocks.iter().zip(&mut measures) {
                    if let (LayoutBlock::Paragraph(paragraph), BlockExtent::Paragraph(extent)) =
                        (block, measure)
                        && extent
                            .lines
                            .iter()
                            .any(|line| line.synthetic_fallback == Some(true))
                    {
                        *extent = synthetic_paragraph_extent(paragraph, measure_width.max(1.0));
                    }
                }
            }
            cells.push(TableCellExtent {
                blocks: measures,
                width: cell_width,
                height: 0.0,
                col_span: cell.col_span,
                row_span: cell.row_span,
            });
        }
        rows.push(TableRowExtent { cells, height: 0.0 });
    }
    Ok(rows)
}

/// Whether a line of some measured cell paragraph starts inside a word.
fn table_breaks_inside_a_word(table: &TableBlock, rows: &[TableRowExtent]) -> bool {
    table.rows.iter().zip(rows).any(|(row, measured)| {
        row.cells
            .iter()
            .zip(&measured.cells)
            .any(|(cell, extent)| cell_breaks_inside_a_word(cell, extent))
    })
}

fn cell_breaks_inside_a_word(cell: &crate::types::TableCell, extent: &TableCellExtent) -> bool {
    !is_rotated(cell)
        && cell
            .blocks
            .iter()
            .zip(&extent.blocks)
            .any(|pair| match pair {
                (LayoutBlock::Paragraph(paragraph), BlockExtent::Paragraph(extent)) => {
                    starts_a_line_inside_a_word(paragraph, extent)
                }
                _ => false,
            })
}

/// Whether a line of `extent` starts where the paragraph's text offers no
/// line break: inside a word too wide for the line, or at the seam of two
/// runs that split one word.
fn starts_a_line_inside_a_word(paragraph: &ParagraphBlock, extent: &ParagraphExtent) -> bool {
    let text = |index: usize| match paragraph.runs.get(index) {
        Some(Run::Text(run)) if !run.text.is_empty() => Some(run.text.as_str()),
        _ => None,
    };
    let mut cursor = (usize::MAX, 0usize, 0usize);
    let mut opportunities: (usize, Vec<usize>) = (usize::MAX, Vec::new());
    extent.lines.iter().skip(1).any(|line| {
        let Some(current) = text(line.head_run) else {
            return false;
        };
        if cursor.0 != line.head_run || cursor.2 > line.head_char {
            cursor = (line.head_run, 0, 0);
        }
        let (_, mut byte, mut units) = cursor;
        while units < line.head_char {
            let Some(character) = current[byte..].chars().next() else {
                break;
            };
            units += character.len_utf16();
            byte += character.len_utf8();
        }
        cursor = (line.head_run, byte, units);
        let Some(character) = current[byte..]
            .chars()
            .next()
            .filter(|_| units == line.head_char)
        else {
            return false;
        };
        let Some(before) = current[..byte].chars().next_back() else {
            let previous = paragraph.runs[..line.head_run]
                .iter()
                .rev()
                .find(|candidate| !matches!(candidate, Run::Text(run) if run.text.is_empty()));
            return matches!(previous, Some(Run::Text(previous)) if previous
                .text
                .chars()
                .next_back()
                .is_some_and(|last| !ooxml_text::break_allowed_between(last, character)));
        };
        if breaking_space(before)
            || breaking_space(character)
            || word_hyphen_break(&current[..byte], character)
        {
            return false;
        }
        if opportunities.0 != line.head_run {
            opportunities = (
                line.head_run,
                ooxml_text::break_opportunities(current)
                    .iter()
                    .map(|opportunity| opportunity.byte_index)
                    .collect(),
            );
        }
        opportunities.1.binary_search(&byte).is_err()
    })
}

fn word_hyphen_break(prefix: &str, next: char) -> bool {
    next.is_ascii_digit()
        && prefix
            .strip_suffix('-')
            .and_then(|text| text.chars().next_back())
            .is_some_and(|c| !c.is_whitespace())
}

/// Whitespace a line may break at; no-break spaces keep their word together.
fn breaking_space(character: char) -> bool {
    character.is_whitespace() && !matches!(character, '\u{00A0}' | '\u{2007}' | '\u{202F}')
}

/// The narrowest width that holds the widest word of the cell at `entry`,
/// margins included: `Some(None)` when the cell holds anything but
/// paragraphs, `None` when the entry names no cell. A rotated cell's lines
/// wrap along its row, so it asks for no room: it holds its stacked lines up
/// to its current width.
fn cell_content_minimum(
    table: &TableBlock,
    entry: &ResolvedGridCell,
    rows: &[TableRowExtent],
    content_width: f64,
    config: &MeasurementConfig,
) -> Option<Option<f64>> {
    let cell = table
        .rows
        .get(entry.row_index)
        .and_then(|row| row.cells.get(entry.cell_index))?;
    let padding = cell_horizontal_padding(cell);
    if is_rotated(cell) {
        return Some(
            rows.get(entry.row_index)
                .and_then(|row| row.cells.get(entry.cell_index))
                .map(|measured| {
                    (measured.blocks.iter().map(extent_height).sum::<f64>() + padding)
                        .min(measured.width)
                }),
        );
    }
    let content = cell
        .blocks
        .iter()
        .try_fold(0.0_f64, |widest, block| match block {
            LayoutBlock::Paragraph(paragraph) => {
                crate::typed_measure::min_content_width(paragraph, content_width, config)
                    .map(|width| widest.max(width))
            }
            _ => None,
        });
    Some(content.map(|content| content + padding))
}

/// Whether a cell spanning several columns breaks a line inside a word in
/// `after` where it did not in `before`, or, rotated, no longer holds its
/// stacked lines.
fn spanning_cell_newly_breaks_a_word(
    table: &TableBlock,
    grid: &[ResolvedGridCell],
    before: (&[f64], &[TableRowExtent]),
    after: (&[f64], &[TableRowExtent]),
) -> bool {
    fn measured<'a>(
        rows: &'a [TableRowExtent],
        entry: &ResolvedGridCell,
    ) -> Option<&'a TableCellExtent> {
        rows.get(entry.row_index)
            .and_then(|row| row.cells.get(entry.cell_index))
    }
    grid.iter().filter(|entry| entry.col_span > 1).any(|entry| {
        let Some(cell) = table
            .rows
            .get(entry.row_index)
            .and_then(|row| row.cells.get(entry.cell_index))
        else {
            return false;
        };
        if is_rotated(cell) {
            let overflows = |(widths, rows): (&[f64], &[TableRowExtent])| {
                let span: f64 = widths
                    .iter()
                    .skip(entry.column_index)
                    .take(entry.col_span)
                    .sum();
                measured(rows, entry).is_some_and(|extent| {
                    extent.blocks.iter().map(extent_height).sum::<f64>()
                        + cell_horizontal_padding(cell)
                        > span
                })
            };
            return overflows(after) && !overflows(before);
        }
        cell.blocks.iter().enumerate().any(|(index, block)| {
            let LayoutBlock::Paragraph(paragraph) = block else {
                return false;
            };
            let breaks = |rows: &[TableRowExtent]| {
                matches!(
                    measured(rows, entry).and_then(|extent| extent.blocks.get(index)),
                    Some(BlockExtent::Paragraph(extent))
                        if starts_a_line_inside_a_word(paragraph, extent)
                )
            };
            breaks(after.1) && !breaks(before.1)
        })
    })
}

pub(crate) fn cell_horizontal_padding(cell: &crate::types::TableCell) -> f64 {
    cell.padding
        .as_ref()
        .map_or(2.0 * DEFAULT_CELL_PADDING_X, |padding| {
            padding.left + padding.right
        })
}

/// Per column, the narrowest width that holds the widest word of every cell
/// sitting in that column alone, margins included; a rotated cell holds its
/// stacked lines up to its current width. A column that holds anything but paragraphs, or that only
/// spanning cells cover, is pinned with NaN.
fn column_content_minimums(
    table: &TableBlock,
    grid: &[ResolvedGridCell],
    rows: &[TableRowExtent],
    content_width: f64,
    config: &MeasurementConfig,
) -> Vec<f64> {
    let count = count_table_columns(table);
    let mut minimums = vec![f64::NAN; count];
    let mut pinned = vec![false; count];
    for entry in grid {
        if entry.col_span != 1 || entry.column_index >= count {
            continue;
        }
        let column = entry.column_index;
        match cell_content_minimum(table, entry, rows, content_width, config) {
            Some(Some(width)) => {
                minimums[column] = if minimums[column].is_nan() {
                    width
                } else {
                    minimums[column].max(width)
                };
            }
            Some(None) => pinned[column] = true,
            None => {}
        }
    }
    for (minimum, pinned) in minimums.iter_mut().zip(pinned) {
        if pinned {
            *minimum = f64::NAN;
        }
    }
    minimums
}

#[derive(Clone, Copy)]
struct TableCellMeasurement<'a> {
    config: &'a MeasurementConfig,
    suppress_contextual_spacing: bool,
    /// The right margin of the cell being measured, `None` outside a table.
    cell_margin_right: Option<f64>,
}

impl TableCellMeasurement<'_> {
    fn measure_block(
        self,
        block: &mut LayoutBlock,
        width: f64,
        apply_compat_shift: bool,
        context: ParagraphMeasureContext<'_>,
    ) -> Result<BlockExtent, String> {
        match block {
            LayoutBlock::Table(table) => {
                measure_table_with_compat_shift(table, width, self, apply_compat_shift)
                    .map(BlockExtent::Table)
            }
            _ => measure_block_with_context(block, width, self.config, context),
        }
    }

    fn for_cell(self, blocks: &[LayoutBlock]) -> Self {
        Self {
            suppress_contextual_spacing: self.suppress_contextual_spacing
                && !blocks.iter().any(
                    |block| matches!(block, LayoutBlock::Table(table) if table.floating.is_some()),
                ),
            ..self
        }
    }

    fn measure_cell(
        self,
        blocks: &mut [LayoutBlock],
        width: f64,
    ) -> Result<Vec<BlockExtent>, String> {
        let measurement = self.for_cell(blocks);
        if cell_wraps_nested_table(blocks) {
            measure_cell_blocks_with_table_floats(blocks, width, measurement)
        } else {
            blocks
                .iter_mut()
                .map(|block| {
                    measurement.measure_block(
                        block,
                        width,
                        true,
                        ParagraphMeasureContext::TABLE_CELL,
                    )
                })
                .collect()
        }
    }
}

fn cell_wraps_nested_table(blocks: &[LayoutBlock]) -> bool {
    blocks.iter().any(|block| {
        matches!(block, LayoutBlock::Table(table)
            if nested_table_float_offset(table.floating.as_ref()).is_some())
    })
}

fn measure_table(
    table: &mut TableBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Result<TableExtent, String> {
    let measurement = TableCellMeasurement {
        config,
        suppress_contextual_spacing: true,
        cell_margin_right: None,
    };
    measure_table_with_compat_shift(table, content_width, measurement, true)
}

fn holds_table(table: &TableBlock) -> bool {
    table
        .rows
        .iter()
        .flat_map(|row| &row.cells)
        .flat_map(|cell| &cell.blocks)
        .any(|block| matches!(block, LayoutBlock::Table(_)))
}

/// Whether every nested table with a stated width fits its cell at these column widths.
fn nested_tables_fit(table: &TableBlock, widths: &[f64]) -> bool {
    resolve_cell_grid(table).iter().all(|entry| {
        let cell = &table.rows[entry.row_index].cells[entry.cell_index];
        let span: f64 = widths
            .iter()
            .skip(entry.column_index)
            .take(entry.col_span)
            .sum();
        let room = span - cell_horizontal_padding(cell) + crate::table_grid::WIDEN_TOLERANCE_PX;
        let margin_right = cell
            .padding
            .as_ref()
            .map_or(DEFAULT_CELL_PADDING_X, |padding| padding.right);
        cell.blocks.iter().all(|block| {
            let LayoutBlock::Table(inner) = block else {
                return true;
            };
            crate::table_grid::nested_table_width(inner).is_none_or(|width| {
                width <= room + crate::table_grid::nested_table_overhang(inner, margin_right)
            })
        })
    })
}

/// Column widths before any word widens them, and whether the content sized them.
fn base_column_widths(
    table: &TableBlock,
    content_width: f64,
    percentage_basis: f64,
    content_widths: Option<&[Vec<Option<crate::table_grid::CellWidths>>]>,
    config: &MeasurementConfig,
) -> Result<(Vec<f64>, bool), String> {
    let (mut widths, content_fitted) = resolve_content_fitted_column_widths_with_percentage_basis(
        table,
        content_width,
        percentage_basis,
        content_widths,
    );
    if !content_fitted {
        let content_sized = content_sized_columns(table, content_width, &widths);
        if !content_sized.is_empty() {
            let maximums = column_content_maximums(table, &content_sized, content_width, config)?;
            grow_content_sized_columns(table, content_width, &maximums, &mut widths);
        }
    }
    Ok((widths, content_fitted))
}

fn measure_table_with_compat_shift(
    table: &mut TableBlock,
    content_width: f64,
    measurement: TableCellMeasurement<'_>,
    apply_compat_shift: bool,
) -> Result<TableExtent, String> {
    #[cfg(test)]
    TABLE_MEASURE_CALLS.with(|calls| calls.set(calls.get() + 1));
    let config = measurement.config;
    for row in &mut table.rows {
        for cell in &mut row.cells {
            crate::paragraph_spacing::apply_list_auto_spacing_blocks(&mut cell.blocks);
        }
    }
    let percentage_basis = if apply_compat_shift {
        table_percentage_basis(table, content_width)
    } else {
        content_width
    };
    let stored = holds_table(table)
        .then(|| base_column_widths(table, content_width, percentage_basis, None, config))
        .transpose()?;
    let fits = stored
        .as_ref()
        .is_some_and(|(widths, _)| nested_tables_fit(table, widths));
    let mut content_widths = if fits {
        None
    } else {
        table_content_widths(table, content_width, config, false)
    };
    if let (Some(rows), Some((columns, _))) = (&mut content_widths, &stored) {
        estimate_unknown_cells(table, rows, columns, content_width, measurement)?;
    }
    let mut unknown = has_unknown_content_widths(table, content_widths.as_deref());
    let explicit_width = if unknown {
        legacy_preferred_width_px(
            None,
            table.width,
            table.width_type.as_deref(),
            percentage_basis,
            None,
        )
    } else {
        preferred_width_px(
            table.preferred_width.as_ref(),
            table.width,
            table.width_type.as_deref(),
            percentage_basis,
            None,
        )
    };
    let (mut column_widths, content_fitted) = match stored.filter(|_| fits) {
        Some(stored) => stored,
        None => base_column_widths(
            table,
            content_width,
            percentage_basis,
            content_widths.as_deref(),
            config,
        )?,
    };
    let mut resolved_total: f64 = column_widths.iter().sum();
    if let Some(margin_right) = measurement.cell_margin_right {
        let limit = content_width + crate::table_grid::nested_table_overhang(table, margin_right);
        if resolved_total > limit + crate::table_grid::WIDEN_TOLERANCE_PX {
            // Beside a thin left border its content is read only now that it has to narrow.
            let own = (unknown && crate::table_grid::shrinkable_text_grid(table))
                .then(|| table_content_widths(table, content_width, config, true))
                .flatten();
            let content_widths = own.as_deref().or(content_widths.as_deref());
            let still_unknown = has_unknown_content_widths(table, content_widths);
            if let Some(narrowed) = crate::table_grid::narrow_nested_columns(
                table,
                &column_widths,
                limit,
                content_widths,
            ) {
                let breaks_words = still_unknown && {
                    let grid = resolve_cell_grid(table);
                    let rows = measure_table_cells(
                        table,
                        &grid,
                        &narrowed,
                        content_width,
                        limit,
                        still_unknown,
                        measurement,
                    )?;
                    table_breaks_inside_a_word(table, &rows)
                };
                if !breaks_words {
                    resolved_total = narrowed.iter().sum();
                    column_widths = narrowed;
                    unknown = still_unknown;
                }
            }
        }
    }
    let target_width = if unknown {
        explicit_width.unwrap_or(content_width)
    } else if resolved_total > 0.0 {
        resolved_total
    } else {
        explicit_width.unwrap_or(content_width)
    };
    let grid = resolve_cell_grid(table);
    let mut rows = measure_table_cells(
        table,
        &grid,
        &column_widths,
        content_width,
        target_width,
        unknown,
        measurement,
    )?;
    if !content_fitted && fits_columns_to_words(table) && table_breaks_inside_a_word(table, &rows) {
        let before = column_widths.clone();
        if widen_columns_to_minimums(
            &mut column_widths,
            &column_content_minimums(table, &grid, &rows, content_width, config),
        ) {
            let widened = measure_table_cells(
                table,
                &grid,
                &column_widths,
                content_width,
                target_width,
                unknown,
                measurement,
            )?;
            if spanning_cell_newly_breaks_a_word(
                table,
                &grid,
                (&before, &rows),
                (&column_widths, &widened),
            ) {
                column_widths = before;
            } else {
                rows = widened;
            }
        }
    }

    let mut exact = vec![false; rows.len()];
    for (row_index, measured_row) in rows.iter_mut().enumerate() {
        let source_row = &table.rows[row_index];
        let mut max_height = 0.0_f64;
        let mut max_padding_height = 0.0_f64;
        let mut max_border_height = 0.0_f64;
        for (cell_index, measured_cell) in measured_row.cells.iter_mut().enumerate() {
            let source_cell = &source_row.cells[cell_index];
            let has_table_floats = cell_wraps_nested_table(&source_cell.blocks);
            let blocks = source_cell.blocks.iter().zip(&measured_cell.blocks);
            let suppress_contextual_spacing = measurement
                .for_cell(&source_cell.blocks)
                .suppress_contextual_spacing
                && blocks.clone().all(|(block, measure)| {
                    let (LayoutBlock::Paragraph(paragraph), BlockExtent::Paragraph(extent)) =
                        (block, measure)
                    else {
                        return true;
                    };
                    cell_paragraph_covers_placement(
                        paragraph,
                        extent,
                        table_cell_block_height(block, measure),
                    )
                });
            let mut content_height = 0.0_f64;
            let mut previous_after = 0.0_f64;
            let mut previous_paragraph = None;
            let mut float_bottom = 0.0_f64;
            for (block, measure) in blocks {
                let preceding = previous_paragraph.take();
                if let (LayoutBlock::Table(table), BlockExtent::Table(extent)) = (block, measure)
                    && let Some(offset) = nested_table_float_offset(table.floating.as_ref())
                {
                    content_height += previous_after;
                    float_bottom = float_bottom.max(content_height + offset + extent.total_height);
                    previous_after = 0.0;
                    continue;
                }
                if let LayoutBlock::Shape(shape) = block
                    && crate::cell_layout::cell_overlay_drawing(
                        shape.position.is_some(),
                        shape.wrap_type.as_deref(),
                    )
                {
                    continue;
                }
                let visual = if has_table_floats {
                    extent_height(measure)
                } else {
                    table_cell_block_height(block, measure)
                };
                let spacing = match block {
                    LayoutBlock::Paragraph(paragraph) => paragraph
                        .attrs
                        .as_ref()
                        .and_then(|attrs| attrs.spacing.as_ref()),
                    _ => None,
                };
                let before = spacing.and_then(|value| value.before).unwrap_or(0.0);
                let after = spacing.and_then(|value| value.after).unwrap_or(0.0);
                let mut gap_before = before;
                if suppress_contextual_spacing
                    && let (LayoutBlock::Paragraph(current), BlockExtent::Paragraph(_)) =
                        (block, measure)
                {
                    if let Some(previous) = preceding {
                        let (suppress_after, suppress_before) =
                            contextual_spacing_suppression(previous, current);
                        if suppress_after {
                            previous_after = 0.0;
                        }
                        if suppress_before {
                            gap_before = 0.0;
                        }
                    }
                    previous_paragraph = Some(current);
                }
                content_height += previous_after.max(gap_before) + visual - before - after;
                previous_after = after;
            }
            if is_rotated(source_cell) {
                content_height = longest_line_width(&measured_cell.blocks);
                previous_after = 0.0;
            }
            let padding_height = cell_padding_height(source_cell);
            measured_cell.height =
                (content_height + previous_after).max(float_bottom) + padding_height;
            if source_cell.row_span.unwrap_or(1.0) <= 1.0 {
                max_height = max_height.max(measured_cell.height);
                max_padding_height = max_padding_height.max(padding_height);
            }
            max_border_height = max_border_height.max(cell_border_height(source_cell));
        }
        exact[row_index] = source_row.is_exact_height();
        measured_row.height = match (source_row.height, source_row.height_rule.as_deref()) {
            (Some(height), Some("exact")) => height,
            (Some(height), _) => max_height.max(height + max_padding_height) + max_border_height,
            (None, _) => max_height + max_border_height,
        };
    }

    let mut spanning_cells = Vec::new();
    for row_index in 0..rows.len() {
        for cell_index in 0..table.rows[row_index].cells.len() {
            let source_cell = &table.rows[row_index].cells[cell_index];
            let row_span = source_cell.row_span.unwrap_or(1.0).max(1.0) as usize;
            if row_span <= 1 {
                continue;
            }
            let last = (row_index + row_span - 1).min(rows.len() - 1);
            let needed = rows[row_index].cells[cell_index].height + cell_border_height(source_cell);
            spanning_cells.push((row_index, last, needed));
        }
    }
    spanning_cells.sort_unstable_by_key(|&(row_index, last, _)| (last, row_index));
    for (row_index, last, needed) in spanning_cells {
        let spanned = rows[row_index..=last]
            .iter()
            .map(|row| row.height)
            .sum::<f64>();
        let deficit = needed - spanned;
        if deficit <= 0.0 {
            continue;
        }
        let mut target = last;
        while target > row_index && exact[target] {
            target -= 1;
        }
        if !exact[target] {
            rows[target].height += deficit;
        }
    }

    for row_index in 0..rows.len() {
        if table.rows[row_index].height.is_none() {
            continue;
        }
        for cell_index in 0..table.rows[row_index].cells.len() {
            let cell = &mut table.rows[row_index].cells[cell_index];
            let row_span = cell.row_span.unwrap_or(1.0).max(1.0) as usize;
            if !is_rotated(cell) || row_span <= 1 {
                continue;
            }
            let last = (row_index + row_span - 1).min(rows.len() - 1);
            let spanned = rows[row_index..=last]
                .iter()
                .map(|row| row.height)
                .sum::<f64>();
            let padding = cell
                .padding
                .as_ref()
                .map_or(0.0, |padding| padding.top + padding.bottom);
            let length = (spanned - padding).max(1.0);
            let measured = &mut rows[row_index].cells[cell_index];
            measured.blocks = TableCellMeasurement {
                cell_margin_right: Some(0.0),
                ..measurement
            }
            .measure_cell(&mut cell.blocks, length)?;
            measured.height = longest_line_width(&measured.blocks) + padding;
            let deficit = measured.height + cell_border_height(cell) - spanned;
            let mut target = last;
            while target > row_index && exact[target] {
                target -= 1;
            }
            if deficit > 0.0 && !exact[target] {
                rows[target].height += deficit;
            }
        }
    }

    let (top_border, bottom_border) = outer_border_heights(table, &grid);
    if let Some(row) = rows.first_mut().filter(|_| !exact[0]) {
        row.height += top_border / 2.0;
    }
    if let Some(row) = rows.last_mut() {
        row.height += if exact[exact.len() - 1] {
            bottom_border
        } else {
            bottom_border / 2.0
        };
    }

    let total_height = rows.iter().map(|row| row.height).sum();
    Ok(TableExtent {
        rows,
        column_widths,
        total_width: if resolved_total != 0.0 {
            resolved_total
        } else {
            explicit_width.unwrap_or(content_width)
        },
        total_height,
    })
}

/// The longest line or widest table of a turned cell, which runs along the height of its row.
fn longest_line_width(blocks: &[BlockExtent]) -> f64 {
    blocks
        .iter()
        .filter_map(|measure| match measure {
            BlockExtent::Paragraph(paragraph) => Some(
                paragraph
                    .lines
                    .iter()
                    .map(|line| line.width)
                    .fold(0.0, f64::max),
            ),
            BlockExtent::Table(table) => Some(table.total_width),
            _ => None,
        })
        .fold(0.0, f64::max)
}

fn is_rotated(cell: &crate::types::TableCell) -> bool {
    matches!(cell.text_direction.as_deref(), Some("btLr" | "tbRl"))
}

fn cell_paragraph_covers_placement(
    paragraph: &ParagraphBlock,
    extent: &ParagraphExtent,
    measured_height: f64,
) -> bool {
    let attrs = paragraph.attrs.as_ref();
    if extent.total_height == 0.0
        && attrs.is_some_and(|attrs| attrs.suppress_empty_paragraph_height == Some(true))
    {
        return false;
    }
    let spacing = attrs.and_then(|attrs| attrs.spacing.as_ref());
    let spacing_height = spacing.and_then(|value| value.before).unwrap_or(0.0)
        + spacing.and_then(|value| value.after).unwrap_or(0.0);
    let placed_height: f64 = extent
        .lines
        .iter()
        .map(|line| line.line_height + line.float_skip_before.unwrap_or(0.0))
        .sum();
    measured_height + 1e-4 >= spacing_height + placed_height
}

fn table_cell_block_height(block: &LayoutBlock, measure: &BlockExtent) -> f64 {
    let (LayoutBlock::Paragraph(paragraph), BlockExtent::Paragraph(extent)) = (block, measure)
    else {
        return extent_height(measure);
    };
    let attrs = paragraph.attrs.as_ref();
    if attrs.is_some_and(|attrs| attrs.leading_inline_box.is_some()) {
        return extent.total_height;
    }
    let [line] = extent.lines.as_slice() else {
        return extent.total_height;
    };
    let non_empty: Vec<_> = paragraph
        .runs
        .iter()
        .filter(|run| !matches!(run, Run::Text(text) if text.text.is_empty()))
        .collect();
    let image_only = !non_empty.is_empty()
        && non_empty.iter().all(|run| match run {
            Run::Image(image) => image.inline_math.is_none(),
            Run::Reserved(_) => true,
            _ => false,
        });
    if !image_only {
        return extent.total_height;
    }
    let image_height = non_empty
        .iter()
        .filter_map(|run| match run {
            Run::Image(image) => Some(
                image
                    .rotation_bounds
                    .as_ref()
                    .and_then(|b| b.height)
                    .unwrap_or(image.height),
            ),
            Run::Reserved(reserved) => Some(reserved.height),
            _ => None,
        })
        .fold(0.0_f64, f64::max);
    let spacing = attrs.and_then(|attrs| attrs.spacing.as_ref());
    let rule = synthetic_line_rule(spacing);
    let grid_active = attrs.is_some_and(|attrs| {
        attrs.snap_to_grid != Some(false)
            && attrs
                .doc_grid_pitch_px
                .is_some_and(|pitch| pitch > 0.0 && pitch <= 100_000.0)
    }) && matches!(rule, None | Some(LineSpacingRule::Auto { .. }));
    let content_height = if grid_active && line.synthetic_fallback != Some(true) {
        line.line_height.max(image_height) + line.float_skip_before.unwrap_or(0.0)
    } else if matches!(rule, Some(LineSpacingRule::Auto { line_240ths }) if line_240ths > 240) {
        image_height + (line.line_height - line.ascent - line.descent).max(0.0)
    } else {
        image_height
    };
    spacing.and_then(|value| value.before).unwrap_or(0.0)
        + content_height
        + spacing.and_then(|value| value.after).unwrap_or(0.0)
}

pub fn extent_height(measure: &BlockExtent) -> f64 {
    match measure {
        BlockExtent::Paragraph(value) => value.total_height,
        BlockExtent::Table(value) => value.total_height,
        BlockExtent::Image(value) => value.height,
        BlockExtent::Shape(value) => value.height,
        BlockExtent::Chart(value) => value.height,
        BlockExtent::TextBox(value) => value.height,
        _ => 0.0,
    }
}

/// The height that paints one row as high as others, from [`equal_row_heights`].
pub struct EqualRowHeight {
    pub source_row: usize,
    /// Whether the row has an exact height, which holds its padding and borders too.
    pub exact: bool,
    /// The row's own height in px; `None` when its padding and borders fill it.
    pub height: Option<f64>,
    /// The exact height that paints the row the same.
    pub exact_height: f64,
}

/// Heights that paint the source rows `first..=last` of a measured table as high as the tallest
/// of them. A minimum height excludes the cell padding and borders of its row, so rows that
/// differ in those get different heights. `nested` is whether the table is in a cell.
pub fn equal_row_heights(
    table: &TableBlock,
    extent: &TableExtent,
    first: usize,
    last: usize,
    nested: bool,
) -> Vec<EqualRowHeight> {
    let count = table.rows.len().min(extent.rows.len());
    let source = |index: usize| {
        table.rows[index]
            .source_row
            .map_or(index, |row| row as usize)
    };
    let chosen: Vec<usize> = (0..count)
        .filter(|&index| (first..=last).contains(&source(index)))
        .collect();
    let grid = crate::table_grid::resolve_cell_grid(table);
    let (top_border, bottom_border) = outer_border_heights(table, &grid);
    // Both the grid and the selected indices are in row order. A merge can start above
    // the selection, and overlapping spans can end in a different order than they start.
    let mut spans = grid.iter().filter(|cell| cell.row_span > 1).peekable();
    let mut merged_until = 0;
    let shared: Vec<Option<(f64, f64)>> = chosen
        .iter()
        .map(|&index| {
            let row = &table.rows[index];
            if nested || row.height_rule.as_deref() != Some("auto") || row.height.is_none() {
                return None;
            }
            while let Some(cell) = spans.next_if(|cell| cell.row_index <= index) {
                merged_until = merged_until.max(cell.row_index + cell.row_span);
            }
            // Cells that all go on in the next row span one row each.
            let goes_on = table.rows.get(index + 1).is_some_and(|next| {
                next.cells
                    .iter()
                    .any(|cell| cell.merge_continuation == Some(true))
            });
            if index < merged_until || goes_on {
                return None;
            }
            padding_shared_by_a_minimum(table, extent, index)
        })
        .collect();
    let around = |index: usize, padding: f64| {
        let cells = &table.rows[index].cells;
        let borders = cells.iter().map(cell_border_height).fold(0.0, f64::max);
        let top = if index == 0 { top_border / 2.0 } else { 0.0 };
        let bottom = if index + 1 == count {
            bottom_border / 2.0
        } else {
            0.0
        };
        padding + borders + top + bottom
    };
    let tallest = chosen
        .iter()
        .zip(&shared)
        .map(|(&index, shared)| {
            let needed = shared.map_or(0.0, |(padding, content)| content + around(index, padding));
            extent.rows[index].height.max(needed)
        })
        .fold(0.0, f64::max);
    chosen
        .into_iter()
        .zip(shared)
        .map(|(index, shared)| {
            let row = &table.rows[index];
            let exact_height = tallest
                - if index + 1 == count {
                    bottom_border
                } else {
                    0.0
                };
            let height = if row.is_exact_height() {
                exact_height
            } else {
                let padding = shared.map_or_else(
                    || {
                        row.cells
                            .iter()
                            .filter(|cell| cell.row_span.unwrap_or(1.0) <= 1.0)
                            .map(cell_padding_height)
                            .fold(0.0, f64::max)
                    },
                    |(padding, _)| padding,
                );
                tallest - around(index, padding)
            };
            EqualRowHeight {
                source_row: source(index),
                exact: row.is_exact_height(),
                height: (height > 0.0).then_some(height),
                exact_height,
            }
        })
        .collect()
}

/// The cells of a row with a minimum height share their widest top and bottom padding, those of a
/// row with `w:hRule="auto"` and a height do not. For such a row, the padding a minimum would give
/// it and the highest content of its cells.
fn padding_shared_by_a_minimum(
    table: &TableBlock,
    extent: &TableExtent,
    index: usize,
) -> Option<(f64, f64)> {
    let row = &table.rows[index];
    if row.cells.iter().any(|cell| {
        cell.merge_continuation == Some(true)
            || !matches!(cell.text_direction.as_deref(), None | Some("lr" | "lrTb"))
    }) {
        return None;
    }
    let (top, bottom) = row
        .cells
        .iter()
        .filter_map(|cell| cell.padding.as_ref())
        .fold((0.0_f64, 0.0_f64), |(top, bottom), padding| {
            (top.max(padding.top), bottom.max(padding.bottom))
        });
    let content = row
        .cells
        .iter()
        .zip(&extent.rows[index].cells)
        .map(|(cell, measured)| measured.height - cell_padding_height(cell))
        .fold(0.0, f64::max);
    Some((top + bottom, content))
}

/// The widest top border of the first row and bottom border of the last one.
fn outer_border_heights(
    table: &TableBlock,
    grid: &[crate::table_grid::ResolvedGridCell],
) -> (f64, f64) {
    let outer_width = |border: &crate::types::CellBorderSpec| {
        if matches!(border.style.as_deref(), Some("none" | "nil")) {
            0.0
        } else {
            border.width.unwrap_or(0.0)
        }
    };
    let mut top_border = 0.0_f64;
    let mut bottom_border = 0.0_f64;
    for cell in grid {
        let Some(borders) = &table.rows[cell.row_index].cells[cell.cell_index].borders else {
            continue;
        };
        if cell.row_index == 0 {
            top_border = top_border.max(borders.top.as_ref().map_or(0.0, outer_width));
        }
        if cell.row_index + cell.row_span >= table.rows.len() {
            bottom_border = bottom_border.max(borders.bottom.as_ref().map_or(0.0, outer_width));
        }
    }
    (top_border, bottom_border)
}

fn cell_padding_height(cell: &crate::types::TableCell) -> f64 {
    cell.padding
        .as_ref()
        .map_or(DEFAULT_CELL_PADDING_Y, |padding| padding.top)
        + cell
            .padding
            .as_ref()
            .map_or(DEFAULT_CELL_PADDING_Y, |padding| padding.bottom)
}

fn cell_border_height(cell: &crate::types::TableCell) -> f64 {
    cell.borders.as_ref().map_or(0.0, |borders| {
        borders
            .top
            .as_ref()
            .and_then(|border| border.width)
            .unwrap_or(0.0)
            + borders
                .bottom
                .as_ref()
                .and_then(|border| border.width)
                .unwrap_or(0.0)
    }) / 2.0
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::typed_measure::measure_paragraph as measure_typed_paragraph;
    use serde_json::json;

    fn cache_measurement_config() -> MeasurementConfig {
        let font = crate::register_measure_font_bytes(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily": "Liberation Sans", "fontSize": 12}),
            ..Default::default()
        }
    }

    #[test]
    fn a_marked_label_without_fonts_leaves_its_line_the_room_it_had() {
        let lines = |label: &str| {
            let mut paragraph: ParagraphBlock = serde_json::from_value(json!({
                "id": "label",
                "runs": [{"kind": "text", "text": "ab", "fontSize": 12}],
                "attrs": {
                    "listMarker": label, "listMarkerFontSize": 12,
                    "listMarkerSuffix": "nothing", "defaultFontSize": 12
                }
            }))
            .unwrap();
            crate::label_mark::mark_label(&mut paragraph);
            let marked = paragraph
                .attrs
                .as_ref()
                .unwrap()
                .list_marker_drawn
                .is_some();
            let extent = wrapped_synthetic_paragraph_extent(&paragraph, 72.0);
            (marked, extent.lines.len())
        };
        assert_eq!(lines("א1"), (true, 1));
        assert_eq!(lines("א1."), (true, 2));
    }

    #[test]
    fn nonbreaking_hyphen_keeps_native_paragraph_measurement() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let paragraph = |text| {
            serde_json::from_value::<ParagraphBlock>(json!({
                "id": "nonbreaking-hyphen",
                "runs": [{"kind": "text", "text": text}]
            }))
            .unwrap()
        };
        let expected = measure_paragraph(&paragraph("co\u{2010}operate"), 300.0, &config).unwrap();
        let actual = measure_paragraph(&paragraph("co\u{2011}operate"), 300.0, &config).unwrap();
        assert!(
            actual
                .lines
                .iter()
                .all(|line| line.synthetic_fallback != Some(true))
        );
        assert_eq!(actual.lines[0].width, expected.lines[0].width);
        assert_eq!(actual.lines[0].tail_char, 10);
    }

    #[test]
    fn column_bands_past_the_zone_limit_measure_at_the_narrowest_slot() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {"kind":"paragraph","id":"long","runs":[{"kind":"text","text":"word ".repeat(2000)}]}
        ]))
        .unwrap();
        let mut bands: Vec<_> = (0..450)
            .map(|slot| ColumnWidthBand {
                top: slot as f64 * 14.0,
                bottom: (slot + 1) as f64 * 14.0,
                width: if slot % 2 == 0 { 300.0 } else { 200.0 },
            })
            .collect();
        bands.last_mut().unwrap().bottom = f64::INFINITY;
        let measures = measure_blocks_with_column_frames(
            &mut blocks,
            &[300.0],
            &[] as &[bool],
            &config,
            None,
            &BTreeMap::new(),
            &BTreeMap::from([(0, bands)]),
        )
        .unwrap();
        let BlockExtent::Paragraph(paragraph) = &measures[0] else {
            panic!()
        };
        assert!(paragraph.lines.len() > 200);
        assert!(
            paragraph
                .lines
                .iter()
                .all(|line| line.synthetic_fallback != Some(true) && line.width <= 210.0)
        );
    }

    #[test]
    fn grid_spacers_with_run_opt_out_keep_original_height_between_mark_and_run() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        for run_snaps in [[false, false], [false, true], [true, false]] {
            let paragraph: ParagraphBlock = serde_json::from_value(json!({
                "id": "grid-spacer",
                "attrs": {"defaultFontSize": 9, "docGridPitchPx": 20},
                "runs": [
                    {"kind": "text", "text": " ", "fontSize": 18, "snapToGrid": run_snaps[0]},
                    {"kind": "text", "text": " ", "fontSize": 18, "snapToGrid": run_snaps[1]}
                ]
            }))
            .unwrap();
            let original =
                measure_typed_paragraph(&paragraph, 300.0, &config, Default::default()).unwrap();
            let mut ungridded = paragraph.clone();
            ungridded.attrs.as_mut().unwrap().doc_grid_pitch_px = None;
            assert_eq!(
                original,
                measure_typed_paragraph(&ungridded, 300.0, &config, Default::default()).unwrap()
            );
            ungridded.runs.clear();
            let mark =
                measure_typed_paragraph(&ungridded, 300.0, &config, Default::default()).unwrap();
            assert!(mark.total_height < 20.0 && 20.0 < original.total_height);
            let actual = measure_paragraph(&paragraph, 300.0, &config).unwrap();
            assert_eq!(actual.total_height, original.total_height);
            assert_eq!(actual.lines, original.lines);
        }
    }

    #[test]
    fn spacers_carrying_their_own_floats_use_the_mark_line_height() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "float-spacer",
            "attrs": {"defaultFontSize": 6},
            "runs": [
                {"kind": "image", "src": "behind", "width": 100, "height": 120,
                 "position": {}, "wrapType": "behind", "displayMode": "float"},
                {"kind": "image", "src": "through", "width": 100, "height": 120,
                 "position": {}, "wrapType": "through", "displayMode": "block"},
                {"kind": "text", "text": " ", "fontSize": 10}
            ]
        }))
        .unwrap();
        let measure = |paragraph: &ParagraphBlock| {
            measure_typed_paragraph(paragraph, 300.0, &config, Default::default()).unwrap()
        };
        let original = measure(&paragraph);
        let mut mark = paragraph.clone();
        mark.runs.clear();
        let mark = measure(&mark);
        assert!(mark.total_height < original.total_height);
        let actual = measure_paragraph(&paragraph, 300.0, &config).unwrap();
        assert_eq!(actual.total_height, mark.total_height);
        assert_eq!(actual.lines[0].line_height, mark.lines[0].line_height);
    }

    #[test]
    fn a_vijaya_spacer_keeps_the_empty_line_floor() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let mut config = cache_measurement_config();
        let base = config.font_chains["liberation sans|0|0"][0];
        let vijaya = crate::register_substitute_measure_font_id(base, "Vijaya").unwrap();
        config
            .font_chains
            .insert("vijaya|0|0".to_owned(), vec![vijaya]);
        let height = |runs: &Value, suppressed: bool| {
            let paragraph: ParagraphBlock = serde_json::from_value(json!({
                "id": "vijaya", "runs": runs,
                "attrs": {"defaultFontSize": 18, "defaultFontFamily": "Vijaya",
                    "suppressEmptyParagraphHeight": suppressed}
            }))
            .unwrap();
            measure_paragraph(&paragraph, 300.0, &config).unwrap().lines[0].line_height
        };
        let blank = json!([{"kind": "text", "text": " ", "fontSize": 30, "fontFamily": "Vijaya"}]);
        assert!((height(&blank, false) - 1.15 * 24.0).abs() < 1e-3);
        assert_eq!(height(&blank, true), 0.0);
        assert!((height(&json!([]), false) - 2062.0 / 2048.0 * 24.0).abs() < 1e-3);
    }

    fn cache_paragraph(fonts: &crate::MeasureFonts) {
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let paragraph = serde_json::from_value(json!({
            "id": "cached", "runs": [{"kind": "text", "text": "Cached paragraph"}]
        }))
        .unwrap();
        let extent = measure_paragraph(&paragraph, 300.0, &config).unwrap();
        assert!(!extent.lines.is_empty());
        assert_ne!(extent.lines[0].synthetic_fallback, Some(true));
    }

    #[test]
    fn distinct_paragraphs_reuse_cached_extents() {
        clear_extent_cache();
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let paragraphs: Vec<ParagraphBlock> = serde_json::from_value(json!([
            {"id": "cached", "runs": [{"kind": "text", "text": "Cached paragraph"}]},
            {"id": "cached", "runs": [{"kind": "text", "text": "Changed paragraph"}]},
            {
                "id": "cached",
                "runs": [{"kind": "text", "text": "Cached paragraph", "fontSize": 18}]
            },
            {
                "id": "cached", "runs": [{"kind": "text", "text": "Cached paragraph"}],
                "attrs": {"pPrIns": {"revisionId": 1, "author": "Ann", "date": null}}
            },
            {
                "id": "cached", "runs": [{"kind": "text", "text": "Cached paragraph"}],
                "attrs": {"pPrIns": {"revisionId": 2, "author": "Ann", "date": null}}
            },
            {
                "id": "cached", "runs": [{"kind": "text", "text": "Cached paragraph"}],
                "pmStart": 0.0
            },
            {
                "id": "cached", "runs": [{"kind": "text", "text": "Cached paragraph"}],
                "pmStart": -0.0
            }
        ]))
        .unwrap();
        let first: Vec<_> = paragraphs
            .iter()
            .map(|paragraph| measure_paragraph(paragraph, 300.0, &config).unwrap())
            .collect();
        assert_eq!(extent_cache_stats().0, paragraphs.len());

        for (paragraph, expected) in paragraphs.iter().zip(&first) {
            assert!(!expected.lines.is_empty());
            assert_ne!(expected.lines[0].synthetic_fallback, Some(true));
            let ExtentLookup::Hit(cached) =
                extent_cache_lookup(paragraph, 300.0, &config, Default::default())
            else {
                panic!("expected a cached paragraph extent");
            };
            assert_eq!(&cached, expected);
            assert_eq!(
                &measure_paragraph(paragraph, 300.0, &config).unwrap(),
                expected
            );
        }
        assert_eq!(extent_cache_stats().0, paragraphs.len());
    }

    #[test]
    fn appended_fonts_only_invalidate_dependent_extents() {
        let regular = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        let appended = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
        for (label, run, initial, final_chain, expected_calls) in [
            (
                "unused",
                json!({"kind": "text", "text": "Latin", "fontFamily": "Requested"}),
                json!({"requested|0|0": [0]}),
                json!({"unrelated|0|0": [1]}),
                0,
            ),
            (
                "completed chain",
                json!({"kind": "text", "text": "Latin", "fontFamily": "Requested"}),
                json!({"requested|0|0": [0]}),
                json!({"requested|0|0": [0, 1]}),
                1,
            ),
            (
                "changed chain",
                json!({"kind": "text", "text": "Latin", "fontFamily": "Requested"}),
                json!({"requested|0|0": [0]}),
                json!({"requested|0|0": [1]}),
                1,
            ),
            (
                "script slot",
                json!({"kind": "text", "text": "العربية", "fontFamily": "Requested",
                "fontSlots": {"hAnsi": "Requested", "cs": "Script"}}),
                json!({"requested|0|0": [0]}),
                json!({"script|0|0": [1]}),
                1,
            ),
            (
                "missing alternative",
                json!({"kind": "text", "text": "العربية", "fontFamily": "Requested",
                "boldCs": true, "fontSlots": {"hAnsi": "Requested", "cs": "Script"}}),
                json!({"requested|0|0": [0]}),
                json!({"requested|1|0": [1]}),
                1,
            ),
            (
                "missing primary",
                json!({"kind": "text", "text": "Latin", "fontFamily": "Requested"}),
                json!({}),
                json!({"requested|0|0": [1]}),
                1,
            ),
        ] {
            let fonts = crate::MeasureFonts::default();
            let _scope = fonts.enter();
            assert_eq!(crate::register_measure_font_bytes(regular).unwrap(), 0);
            let mut config = MeasurementConfig {
                font_chains: serde_json::from_value(initial).unwrap(),
                defaults: json!({"fontFamily": "Stable", "fontSize": 12}),
                ..Default::default()
            };
            config.font_chains.insert("stable|0|0".to_owned(), vec![0]);
            let paragraphs: Vec<ParagraphBlock> = serde_json::from_value(json!([
                {"id": "dependent", "runs": [run]},
                {"id": "stable", "runs": [{"kind": "text", "text": "Unchanged", "fontFamily": "Stable"}]}
            ])).unwrap();
            for paragraph in &paragraphs {
                measure_paragraph(paragraph, 300.0, &config).unwrap();
            }
            assert_eq!(crate::register_measure_font_bytes(appended).unwrap(), 1);
            config
                .font_chains
                .extend(serde_json::from_value::<BTreeMap<String, Vec<u32>>>(final_chain).unwrap());
            let before = EXTENT_MEASURE_CALLS.with(|calls| calls.get());
            let warm: Vec<_> = paragraphs
                .iter()
                .map(|paragraph| measure_paragraph(paragraph, 300.0, &config).unwrap())
                .collect();
            assert_eq!(
                EXTENT_MEASURE_CALLS.with(|calls| calls.get()) - before,
                expected_calls,
                "{label}"
            );
            let cold = crate::with_private_measure_fonts(|| {
                assert_eq!(crate::register_measure_font_bytes(regular).unwrap(), 0);
                assert_eq!(crate::register_measure_font_bytes(appended).unwrap(), 1);
                paragraphs
                    .iter()
                    .map(|paragraph| measure_paragraph(paragraph, 300.0, &config).unwrap())
                    .collect::<Vec<_>>()
            });
            assert_eq!(
                serde_json::to_vec(&warm).unwrap(),
                serde_json::to_vec(&cold).unwrap(),
                "{label}"
            );
        }
    }

    #[test]
    #[cfg(feature = "base-latin")]
    fn first_font_invalidates_backstop_only_extents() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let mut config = MeasurementConfig {
            font_chains: BTreeMap::from([(
                "requested|0|0".to_owned(),
                vec![ooxml_text::FontId::base_latin(false, false).to_u32()],
            )]),
            defaults: json!({"fontFamily": "Requested", "fontSize": 12}),
            ..Default::default()
        };
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "backstop-run", "runs": [
                {"kind": "text", "text": "Latin", "fontFamily": "Requested"}
            ]
        }))
        .unwrap();
        let identity = crate::measure_font_cache_identity(&config.font_chains);
        assert_eq!(
            identity,
            crate::measure_font_cache_identity(&BTreeMap::new())
        );
        let backstop = measure_paragraph(&paragraph, 300.0, &config).unwrap();
        assert_ne!(backstop.lines[0].synthetic_fallback, Some(true));
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Hit(_)
        ));
        let font = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
        assert_eq!(crate::register_measure_font_bytes(font).unwrap(), 0);
        assert_ne!(
            identity,
            crate::measure_font_cache_identity(&config.font_chains)
        );
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Miss(_)
        ));
        let before = EXTENT_MEASURE_CALLS.with(|calls| calls.get());
        measure_paragraph(&paragraph, 300.0, &config).unwrap();
        assert_eq!(EXTENT_MEASURE_CALLS.with(|calls| calls.get()) - before, 1);
        config
            .font_chains
            .insert("requested|0|0".to_owned(), vec![0]);
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Miss(_)
        ));
        let real = measure_paragraph(&paragraph, 300.0, &config).unwrap();
        assert_ne!(
            serde_json::to_vec(&backstop).unwrap(),
            serde_json::to_vec(&real).unwrap()
        );
    }

    #[test]
    fn first_font_invalidates_extents_without_a_matching_chain() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let mut config = MeasurementConfig {
            defaults: json!({"fontFamily": "Requested", "fontSize": 12}),
            ..Default::default()
        };
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "empty-run", "runs": [
                {"kind": "text", "text": "", "fontFamily": "Requested"},
                {"kind": "lineBreak"}
            ]
        }))
        .unwrap();
        let (empty, dependencies) = FontChainDependencies::capture(|| {
            measure_paragraph(&paragraph, 300.0, &config).unwrap()
        });
        assert_eq!(empty.lines.len(), 2);
        assert_ne!(empty.lines[0].synthetic_fallback, Some(true));
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Hit(_)
        ));
        let font = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        assert_eq!(crate::register_measure_font_bytes(font).unwrap(), 0);
        config
            .font_chains
            .insert("unrelated|0|0".to_owned(), vec![0]);
        assert!(dependencies.matches(FontChains::BTree(&config.font_chains)));
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Miss(_)
        ));
        let before = EXTENT_MEASURE_CALLS.with(|calls| calls.get());
        let warm = measure_paragraph(&paragraph, 300.0, &config).unwrap();
        assert_eq!(EXTENT_MEASURE_CALLS.with(|calls| calls.get()) - before, 1);
        assert_ne!(
            serde_json::to_vec(&empty).unwrap(),
            serde_json::to_vec(&warm).unwrap()
        );
        let cold = crate::with_private_measure_fonts(|| {
            assert_eq!(crate::register_measure_font_bytes(font).unwrap(), 0);
            measure_paragraph(&paragraph, 300.0, &config).unwrap()
        });
        assert_eq!(
            serde_json::to_vec(&warm).unwrap(),
            serde_json::to_vec(&cold).unwrap()
        );
    }

    #[test]
    fn registered_chain_font_invalidates_synthetic_extents() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let regular = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        let appended = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
        assert_eq!(crate::register_measure_font_bytes(regular).unwrap(), 0);
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("requested|0|0".to_owned(), vec![1])]),
            defaults: json!({"fontFamily": "Requested", "fontSize": 12}),
            ..Default::default()
        };
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "pending-font", "runs": [
                {"kind": "text", "text": "Latin", "fontFamily": "Requested"}
            ]
        }))
        .unwrap();
        let (synthetic, dependencies) = FontChainDependencies::capture(|| {
            measure_paragraph(&paragraph, 300.0, &config).unwrap()
        });
        assert_eq!(synthetic.lines[0].synthetic_fallback, Some(true));
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Hit(_)
        ));
        assert_eq!(crate::register_measure_font_bytes(appended).unwrap(), 1);
        assert!(dependencies.matches(FontChains::BTree(&config.font_chains)));
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Miss(_)
        ));
        let before = EXTENT_MEASURE_CALLS.with(|calls| calls.get());
        let warm = measure_paragraph(&paragraph, 300.0, &config).unwrap();
        assert_eq!(EXTENT_MEASURE_CALLS.with(|calls| calls.get()) - before, 1);
        assert_ne!(warm.lines[0].synthetic_fallback, Some(true));
        assert_ne!(
            serde_json::to_vec(&synthetic).unwrap(),
            serde_json::to_vec(&warm).unwrap()
        );
        let cold = crate::with_private_measure_fonts(|| {
            assert_eq!(crate::register_measure_font_bytes(regular).unwrap(), 0);
            assert_eq!(crate::register_measure_font_bytes(appended).unwrap(), 1);
            measure_paragraph(&paragraph, 300.0, &config).unwrap()
        });
        assert_eq!(
            serde_json::to_vec(&warm).unwrap(),
            serde_json::to_vec(&cold).unwrap()
        );
        assert_eq!(crate::register_measure_font_bytes(regular).unwrap(), 2);
        let before = EXTENT_MEASURE_CALLS.with(|calls| calls.get());
        assert_eq!(measure_paragraph(&paragraph, 300.0, &config).unwrap(), warm);
        assert_eq!(EXTENT_MEASURE_CALLS.with(|calls| calls.get()), before);
    }

    #[test]
    fn extent_dependencies_cover_marks_markers_tabs_fields_and_caps() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let mut config = cache_measurement_config();
        config
            .font_chains
            .insert("requested|0|0".to_owned(), vec![0]);
        let appended = crate::register_measure_font_bytes(include_bytes!(
            "../../docx-raster/tests/assets/Carlito-Regular.ttf"
        ))
        .unwrap();
        for (label, runs, attrs) in [
            (
                "paragraph mark",
                json!([]),
                json!({"defaultFontFamily": "Requested"}),
            ),
            (
                "marker",
                json!([{"kind": "text", "text": "Body"}]),
                json!({"listMarker": "1.", "listMarkerFontFamily": "Requested"}),
            ),
            (
                "tab",
                json!([{"kind": "tab", "fontFamily": "Requested"}]),
                json!(null),
            ),
            (
                "field",
                json!([{"kind": "field", "fieldType": "PAGE", "fallback": "1", "fontFamily": "Requested"}]),
                json!(null),
            ),
            (
                "caps",
                json!([{"kind": "text", "text": "ßabc", "allCaps": true, "fontFamily": "Requested"}]),
                json!(null),
            ),
            (
                "small caps",
                json!([{"kind": "text", "text": "abc", "smallCaps": true, "fontFamily": "Requested"}]),
                json!(null),
            ),
        ] {
            config
                .font_chains
                .insert("requested|0|0".to_owned(), vec![0]);
            let paragraph: ParagraphBlock = serde_json::from_value(json!({
                "id": label, "runs": runs, "attrs": attrs
            }))
            .unwrap();
            let (extent, dependencies) = FontChainDependencies::capture(|| {
                measure_paragraph(&paragraph, 300.0, &config).unwrap()
            });
            assert_ne!(extent.lines[0].synthetic_fallback, Some(true), "{label}");
            config
                .font_chains
                .insert("requested|0|0".to_owned(), vec![appended]);
            assert!(
                !dependencies.matches(FontChains::BTree(&config.font_chains)),
                "{label}"
            );
            assert!(
                matches!(
                    extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
                    ExtentLookup::Miss(_)
                ),
                "{label}"
            );
        }
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "minimum", "runs": [{"kind": "text", "text": "unbreakableword", "fontFamily": "Requested"}]
        })).unwrap();
        let (width, dependencies) = FontChainDependencies::capture(|| {
            crate::typed_measure::min_content_width(&paragraph, 300.0, &config)
        });
        assert!(width.is_some());
        config.font_chains.remove("requested|0|0");
        assert!(!dependencies.matches(FontChains::BTree(&config.font_chains)));
    }

    #[test]
    fn extent_dependencies_survive_cache_hits_and_store_changes() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let mut config = cache_measurement_config();
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "cached", "runs": [{"kind": "text", "text": "Cached paragraph"}]
        }))
        .unwrap();
        measure_paragraph(&paragraph, 300.0, &config).unwrap();
        let (_, dependencies) = FontChainDependencies::capture(|| {
            measure_paragraph(&paragraph, 300.0, &config).unwrap()
        });
        config.font_chains.remove("liberation sans|0|0");
        assert!(!dependencies.matches(FontChains::BTree(&config.font_chains)));
        config = cache_measurement_config();
        assert!(matches!(
            extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
            ExtentLookup::Miss(_)
        ));
        measure_paragraph(&paragraph, 300.0, &config).unwrap();
        crate::with_private_measure_fonts(|| {
            crate::register_measure_font_bytes(include_bytes!(
                "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
            ))
            .unwrap();
            crate::register_measure_font_bytes(include_bytes!(
                "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
            ))
            .unwrap();
            assert!(matches!(
                extent_cache_lookup(&paragraph, 300.0, &config, Default::default()),
                ExtentLookup::Miss(_)
            ));
        });
    }

    #[test]
    fn dropping_last_measure_fonts_releases_extent_cache_and_scratch() {
        clear_extent_cache();
        let fonts = crate::MeasureFonts::default();
        cache_paragraph(&fonts);
        let (entries, scratch_capacity) = extent_cache_stats();
        assert_eq!(entries, 1);
        assert!(scratch_capacity > 0);

        drop(fonts);
        assert_eq!(extent_cache_stats(), (0, 0));
    }

    #[test]
    fn dropping_measure_fonts_keeps_extent_cache_while_another_is_alive() {
        clear_extent_cache();
        let (a, b) = (
            crate::MeasureFonts::default(),
            crate::MeasureFonts::default(),
        );
        cache_paragraph(&a);
        cache_paragraph(&b);
        let populated = extent_cache_stats();
        assert_eq!(populated.0, 2);
        assert!(populated.1 > 0);

        drop(a);
        assert_eq!(extent_cache_stats(), populated);

        drop(b);
        assert_eq!(extent_cache_stats(), (0, 0));
    }

    #[test]
    fn right_aligned_tables_wrap_on_the_left_despite_a_stored_offset() {
        let measure = TableExtent {
            rows: Vec::new(),
            column_widths: vec![320.0],
            total_width: 320.0,
            total_height: 96.0,
        };
        for (mode, margin) in [(12, 325.0), (15, 330.0)] {
            for x in [256.0, 296.0] {
                let table = serde_json::from_value(json!({
                    "id":"float","rows":[],"justification":"right","compatibilityMode":mode,
                    "cellMarginRight":5.0,
                    "floating":{"vertAnchor":"text","tblpX":x,"leftFromText":10.0}
                }))
                .unwrap();
                let zone = table_floating_zone(&table, &measure, 632.0, None).unwrap();
                assert_eq!((zone.left_margin, zone.right_margin), (0.0, margin));
            }
        }
    }

    #[test]
    fn right_aligned_margin_table_wraps_only_overlapping_columns() {
        let table: TableBlock = serde_json::from_value(json!({
            "id":"float",
            "rows":[],
            "width":1500.0,
            "widthType":"dxa",
            "columnWidths":[100.0],
            "justification":"right",
            "floating":{"horzAnchor":"margin","vertAnchor":"text","tblpX":10.0,"leftFromText":12.0,"rightFromText":12.0}
        }))
        .unwrap();
        let config = MeasurementConfig::default();
        let col1 = crate::types::HorizontalFrame {
            margin_left: 72.0,
            content_width: 600.0,
            column_x: 72.0,
            column_width: 280.0,
        };
        let col2 = crate::types::HorizontalFrame {
            column_x: 392.0,
            ..col1
        };
        let mut zones_col1 = Vec::new();
        extract_table_zone(
            &table,
            0,
            600.0,
            Some(280.0),
            Some(col1),
            false,
            &config,
            &mut zones_col1,
        )
        .unwrap();
        assert!(zones_col1.is_empty());

        let mut zones_col2 = Vec::new();
        extract_table_zone(
            &table,
            0,
            600.0,
            Some(280.0),
            Some(col2),
            false,
            &config,
            &mut zones_col2,
        )
        .unwrap();
        assert_eq!(zones_col2.len(), 1);
        assert_eq!(
            (
                zones_col2[0].zone.left_margin,
                zones_col2[0].zone.right_margin
            ),
            (0.0, 112.0)
        );
    }

    #[test]
    fn wide_floating_tables_with_no_room_on_their_side_wrap_in_the_larger_gap() {
        let measure = TableExtent {
            rows: Vec::new(),
            column_widths: vec![360.0],
            total_width: 360.0,
            total_height: 160.0,
        };
        for (x, left_distance, right_distance, expected) in [
            (0.0, 9.0, 13.0, (373.0, 0.0)),
            (240.0, 9.0, 13.0, (0.0, 369.0)),
            (100.0, 9.0, 13.0, (473.0, 0.0)),
            (140.0, 9.0, 13.0, (513.0, 0.0)),
            (120.0, 9.0, 13.0, (493.0, 0.0)),
            (120.0, 9.0, 9.0, (489.0, 0.0)),
            (230.0, 9.0, 13.0, (0.0, 379.0)),
        ] {
            let table = serde_json::from_value(json!({
                "id": "float", "rows": [],
                "floating": {
                    "horzAnchor": "text", "tblpX": x,
                    "leftFromText": left_distance, "rightFromText": right_distance
                }
            }))
            .unwrap();
            let zone = table_floating_zone(&table, &measure, 600.0, Some(600.0)).unwrap();
            assert_eq!((zone.left_margin, zone.right_margin), expected, "x={x}");
        }
        for (spec, expected) in [
            ("left", (373.0, 0.0)),
            ("right", (0.0, 369.0)),
            ("center", (493.0, 0.0)),
        ] {
            let table = serde_json::from_value(json!({
                "id": "float", "rows": [],
                "floating": {
                    "horzAnchor": "text", "tblpXSpec": spec,
                    "leftFromText": 9, "rightFromText": 13
                }
            }))
            .unwrap();
            let zone = table_floating_zone(&table, &measure, 600.0, Some(600.0)).unwrap();
            assert_eq!((zone.left_margin, zone.right_margin), expected, "{spec}");
        }
    }

    #[test]
    fn narrow_floating_tables_keep_their_existing_margins() {
        for width in [80.0, 299.0, 300.0] {
            let measure = TableExtent {
                rows: Vec::new(),
                column_widths: vec![width],
                total_width: width,
                total_height: 160.0,
            };
            for x in [0.0, 120.0, 299.0, 300.0, 600.0 - width] {
                let table = serde_json::from_value(json!({
                    "id": "float", "rows": [],
                    "floating": {
                        "horzAnchor": "text", "tblpX": x,
                        "leftFromText": 9.4, "rightFromText": 13.2
                    }
                }))
                .unwrap();
                let zone = table_floating_zone(&table, &measure, 600.0, Some(600.0)).unwrap();
                let expected: (f64, f64) = if x < 300.0 {
                    (x + width + 13.2, 0.0)
                } else {
                    (0.0, 600.0 - x + 9.4)
                };
                assert_eq!(zone.left_margin.to_bits(), expected.0.to_bits());
                assert_eq!(zone.right_margin.to_bits(), expected.1.to_bits());
            }
        }
    }

    #[test]
    fn floating_tables_with_two_small_gaps_keep_their_margins() {
        let measure = TableExtent {
            rows: Vec::new(),
            column_widths: vec![540.0],
            total_width: 540.0,
            total_height: 160.0,
        };
        for (floating, expected) in [
            (
                json!({"horzAnchor": "text", "tblpXSpec": "center"}),
                (582.0, 0.0),
            ),
            (
                json!({"horzAnchor": "text", "tblpXSpec": "center", "leftFromText": 7, "rightFromText": 7}),
                (577.0, 0.0),
            ),
        ] {
            let table = serde_json::from_value(json!({
                "id": "float", "rows": [], "floating": floating
            }))
            .unwrap();
            let zone = table_floating_zone(&table, &measure, 600.0, Some(600.0)).unwrap();
            assert_eq!((zone.left_margin, zone.right_margin), expected);
        }
    }

    #[test]
    fn wide_floating_tables_outside_the_column_frame_keep_their_margins() {
        let measure = TableExtent {
            rows: Vec::new(),
            column_widths: vec![360.0],
            total_width: 360.0,
            total_height: 160.0,
        };
        for (anchor, column_width, expected) in [
            (Some("page"), Some(600.0), (522.0, 0.0)),
            (None, Some(600.0), (522.0, 0.0)),
            (Some("margin"), Some(600.0), (522.0, 0.0)),
            (Some("margin"), None, (522.0, 0.0)),
            (Some("text"), Some(600.0), (522.0, 0.0)),
            (Some("column"), Some(600.0), (522.0, 0.0)),
            (Some("text"), Some(800.0), (522.0, 0.0)),
            (Some("text"), None, (522.0, 0.0)),
        ] {
            let table = serde_json::from_value(json!({
                "id": "float", "rows": [],
                "floating": {
                    "horzAnchor": anchor, "tblpX": 150, "leftFromText": 12, "rightFromText": 12
                }
            }))
            .unwrap();
            let zone = table_floating_zone(&table, &measure, 600.0, column_width).unwrap();
            assert_eq!(
                (zone.left_margin, zone.right_margin),
                expected,
                "{anchor:?} {column_width:?}"
            );
        }
    }

    #[test]
    fn wide_floating_tables_with_unknown_section_frames_keep_main_margins() {
        let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([{
            "kind": "table", "id": "float", "columnWidths": [360], "layoutMode": "fixed",
            "rows": [{"id": "row", "height": 100, "heightRule": "exact", "cells": []}],
            "floating": {
                "horzAnchor": "text", "tblpXSpec": "center", "leftFromText": 9, "rightFromText": 13
            }
        }]))
        .unwrap();
        let flow = FloatFlow::new(&blocks, &[600.0], &MeasurementConfig::default(), None).unwrap();
        let zone = &flow.paragraph_zones[&0][0];
        assert_eq!((zone.left_margin, zone.right_margin), (493.0, 0.0));
    }

    #[test]
    fn wide_floating_tables_beside_negative_indents_keep_main_margins() {
        for (indent, expected) in [
            (json!({}), (0.0, 369.0)),
            (json!({"right": -100}), (0.0, 0.0)),
            (json!({"left": 20, "hanging": 40}), (0.0, 0.0)),
        ] {
            let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {
                    "kind": "table", "id": "float", "columnWidths": [360], "layoutMode": "fixed",
                    "rows": [{"id": "row", "height": 100, "heightRule": "exact", "cells": []}],
                    "floating": {
                        "horzAnchor": "text", "tblpX": 240, "leftFromText": 9, "rightFromText": 13
                    }
                },
                {"kind": "paragraph", "id": "text", "attrs": {"indent": indent}, "runs": []},
                {"kind": "pageBreak", "id": "break"},
                {"kind": "paragraph", "id": "later", "attrs": {"indent": {"right": -100}}, "runs": []}
            ]))
            .unwrap();
            let frames: Vec<bool> = negative_indent_float_flows(&blocks.iter().collect::<Vec<_>>())
                .into_iter()
                .map(|negative| !negative)
                .collect();
            assert_eq!(frames[2..], [false, false]);
            let flow = FloatFlow::with_table_wrap_frames(
                &blocks,
                &[600.0; 4],
                &frames,
                &MeasurementConfig::default(),
                None,
            )
            .unwrap();
            let zone = &flow.paragraph_zones[&0][0];
            assert_eq!((zone.left_margin, zone.right_margin), expected);
        }
    }

    #[test]
    fn float_flow_does_not_record_replay_steps_by_default() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let config = cache_measurement_config();
        let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([{
            "kind": "paragraph", "id": "p", "runs": [{"kind": "text", "text": "Plain text"}]
        }]))
        .unwrap();
        let widths = [400.0];
        let mut flow = FloatFlow::new(&blocks, &widths, &config, None).unwrap();
        flow.measure_until(&mut blocks, &widths, &config, 1)
            .unwrap();
        assert_eq!(flow.measured(), 1);
        assert!(flow.steps().is_none());
    }

    #[test]
    fn float_segment_flow_resumed_from_empty_replay_starts_a_segment() {
        let mut block = serde_json::from_value(json!({
            "kind": "paragraph", "id": "mark", "runs": []
        }))
        .unwrap();
        let config = MeasurementConfig::default();
        let mut measure = |replay: &FloatFlowReplay| {
            let (_, _, step) = FloatSegmentFlow::resume(replay)
                .measure(
                    &mut block,
                    400.0,
                    400.0,
                    FloatWidthPolicy::FirstBlock,
                    false,
                    &config,
                    None,
                    true,
                )
                .unwrap()
                .unwrap();
            step
        };
        let mut replay = FloatFlowReplay::default();
        let first = measure(&replay);
        assert!(first.starts());
        replay.advance(&first);
        assert!(!measure(&replay).starts());
    }

    #[test]
    fn margin_relative_float_disables_replay_and_leaves_segment_unchanged() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let config = cache_measurement_config();
        let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([{
            "kind": "paragraph", "id": "p",
            "runs": [{"kind": "image", "src": "image", "width": 120, "height": 60,
                      "wrapType": "square",
                      "position": {"horizontal": {"relativeTo": "column", "align": "left"},
                                   "vertical": {"relativeTo": "margin", "posOffset": 0}}}]
        }]))
        .unwrap();
        let width = 400.0;
        let mut flow = FloatFlow::new(&blocks, &[width], &config, None)
            .unwrap()
            .record_steps();
        let mut segment = FloatSegmentFlow::new();
        let original = blocks[0].clone();
        assert!(
            segment
                .measure(
                    &mut blocks[0],
                    width,
                    width,
                    FloatWidthPolicy::FirstBlock,
                    false,
                    &config,
                    None,
                    false,
                )
                .unwrap()
                .is_none()
        );
        assert_eq!(blocks[0], original);
        assert!(segment.matches(&FloatFlowReplay::default()));
        assert!(!segment.started);
        flow.measure_until(&mut blocks, &[width], &config, 1)
            .unwrap();
        assert_eq!(flow.measured(), 1);
        assert!(flow.steps().is_none());
    }

    #[test]
    fn a_float_segment_flow_resumed_from_earlier_steps_measures_as_the_whole_segment() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let config = cache_measurement_config();
        // A wrapped image in every paragraph: the 201st zone re-seats the flow.
        let blocks: Vec<LayoutBlock> = (0..260)
            .map(|index| {
                serde_json::from_value(json!({
                    "kind": "paragraph", "id": format!("p{index}"),
                    "runs": [
                        {"kind": "text", "text": format!("Paragraph {index} wraps beside its image.")},
                        {"kind": "image", "src": "image", "width": 120,
                         "height": if index % 7 == 0 { 60 } else { 8 },
                         "wrapType": "square", "distLeft": 12, "distRight": 12,
                         "position": {"horizontal": {"relativeTo": "column", "align": "left"},
                                      "vertical": {"relativeTo": "paragraph", "posOffset": 0}}}
                    ]
                }))
                .unwrap()
            })
            .collect();
        let widths = vec![400.0; blocks.len()];
        let marks = section_break_marks(&blocks);
        let policy = FloatWidthPolicy::for_document(blocks.iter());
        let extent_json = |extent: &BlockExtent| serde_json::to_string(extent).unwrap();
        let mut whole = blocks.clone();
        let mut flow =
            FloatFlow::with_width_policy(&whole, &widths, policy, &[] as &[bool], &config, None)
                .unwrap()
                .record_steps();
        flow.measure_until(&mut whole, &widths, &config, blocks.len())
            .unwrap();
        let steps = flow.take_steps().unwrap();
        let extents = flow.into_extents();
        let (segment, _) = measure_float_segment_with_width_policy(
            &mut blocks.clone(),
            &widths,
            400.0,
            policy,
            &[] as &[bool],
            &config,
            None,
            &marks,
        )
        .unwrap()
        .unwrap();
        assert_eq!(
            segment.iter().map(extent_json).collect::<Vec<_>>(),
            extents.iter().map(extent_json).collect::<Vec<_>>()
        );
        for start in [0, 1, 150, 199, 200, 201, 259] {
            let mut replay = FloatFlowReplay::default();
            for step in &steps[..start] {
                replay.advance(step);
            }
            if start > 200 {
                assert_eq!(replay.state.active_zones.len(), start - 200);
            }
            let mut resumed = FloatSegmentFlow::resume(&replay);
            for (index, expected) in extents.iter().enumerate().skip(start) {
                let mut block = blocks[index].clone();
                let (extent, _, step) = resumed
                    .measure(
                        &mut block,
                        widths[index],
                        400.0,
                        policy,
                        false,
                        &config,
                        None,
                        marks[index],
                    )
                    .unwrap()
                    .unwrap();
                assert_eq!(
                    extent_json(&extent),
                    extent_json(expected),
                    "{start} {index}"
                );
                assert_eq!(step.starts, steps[index].starts);
                assert_eq!(
                    step.cumulative_y.to_bits(),
                    steps[index].cumulative_y.to_bits()
                );
                replay.advance(&steps[index]);
                assert!(resumed.matches(&replay), "{start} {index}");
            }
        }
        // A flow a block taller stands elsewhere.
        let mut replay = FloatFlowReplay::default();
        replay.advance(&steps[0]);
        let mut taller = steps[1].clone();
        taller.cumulative_y += 1.0;
        let mut moved = replay.clone();
        moved.advance(&taller);
        replay.advance(&steps[1]);
        assert!(!FloatSegmentFlow::resume(&moved).matches(&replay));
    }

    #[test]
    fn wrapped_sections_extract_image_zones_at_the_current_section_width() {
        let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {"kind": "paragraph", "id": "cover", "runs": []},
            {"kind": "sectionBreak", "id": "cover-break", "type": "nextPage",
             "sdtGroups": [{"id": "cover-sdt", "sdtType": "richText"}]},
            {"kind": "paragraph", "id": "contents", "runs": []},
            {"kind": "sectionBreak", "id": "contents-break", "type": "nextPage",
             "sdtGroups": [{"id": "contents-sdt", "sdtType": "richText"}]},
            {"kind": "paragraph", "id": "body-image",
             "attrs": {"spacing": {"line": 20, "lineRule": "exact"}},
             "runs": [{"kind": "image", "src": "image", "width": 614.4, "height": 512,
                       "wrapType": "square", "distLeft": 12, "distRight": 12,
                       "position": {"horizontal": {"relativeTo": "margin", "align": "left"},
                                    "vertical": {"relativeTo": "margin", "align": "top"}}}]}
        ]))
        .unwrap();
        let widths = [690.0, 690.0, 624.0, 624.0, 624.0];
        let config = MeasurementConfig::default();
        let mut flow = FloatFlow::new(&blocks, &widths, &config, None).unwrap();
        assert!(!flow.zones_by_anchor.contains_key(&4));
        flow.measure_until(&mut blocks, &widths, &config, 5)
            .unwrap();
        let BlockExtent::Paragraph(image) = &flow.extents()[4] else {
            panic!("paragraph extent expected");
        };
        assert_eq!(image.total_height, 20.0);
        assert_eq!(image.lines[0].float_skip_before.unwrap_or(0.0), 0.0);
    }

    fn wrapped_section_float_blocks(relative_to: &str) -> Vec<LayoutBlock> {
        serde_json::from_value(json!([
            {"kind": "paragraph", "id": "cover", "runs": []},
            {"kind": "sectionBreak", "id": "cover-break", "type": "nextPage",
             "sdtGroups": [{"id": "cover-sdt", "sdtType": "richText"}]},
            {"kind": "paragraph", "id": "body-start", "runs": []},
            {"kind": "pageBreak", "id": "body-page"},
            {"kind": "paragraph", "id": "body-image",
             "attrs": {"spacing": {"line": 20, "lineRule": "exact"}},
             "runs": [{"kind": "image", "src": "image", "width": 614.4, "height": 512,
                       "wrapType": "square", "distLeft": 12, "distRight": 12,
                       "position": {"horizontal": {"relativeTo": "margin", "align": "left"},
                                    "vertical": {"relativeTo": relative_to, "posOffset": 0}}}]},
            {"kind": "paragraph", "id": "body-text",
             "attrs": {"spacing": {"line": 20, "lineRule": "exact"}},
             "runs": [{"kind": "text", "text": "Body text beside the floating image. ".repeat(20)}]}
        ]))
        .unwrap()
    }

    #[test]
    fn wrapped_section_float_segments_keep_width_policy_after_a_text_edit() {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily": "Liberation Sans", "fontSize": 12}),
            ..Default::default()
        };
        for (cover_width, body_width) in [(690.0, 624.0), (624.0, 690.0)] {
            let mut blocks = wrapped_section_float_blocks("paragraph");
            let widths = [
                cover_width,
                cover_width,
                body_width,
                body_width,
                body_width,
                body_width,
            ];
            let policy = FloatWidthPolicy::for_document(blocks.iter());
            let mut flow = FloatFlow::new(&blocks, &widths, &config, None).unwrap();
            flow.measure_until(&mut blocks, &widths, &config, 6)
                .unwrap();
            let LayoutBlock::Paragraph(paragraph) = &mut blocks[5] else {
                panic!("paragraph expected");
            };
            let Run::Text(text) = &mut paragraph.runs[0] else {
                panic!("text expected");
            };
            text.text.push_str("Edited text.");
            let mut segment = blocks[3..].to_vec();
            assert_eq!(
                FloatWidthPolicy::for_document(segment.iter()),
                FloatWidthPolicy::FirstBlock
            );
            let marks = section_break_marks(&blocks);
            let (incremental, _) = measure_float_segment_with_width_policy(
                &mut segment,
                &widths[3..],
                cover_width,
                policy,
                &[] as &[bool],
                &config,
                None,
                &marks[3..],
            )
            .unwrap()
            .unwrap();
            let fresh = measure_blocks_with_floats(&mut blocks, &widths, &config, None).unwrap();
            assert_eq!(
                serde_json::to_value(&incremental).unwrap(),
                serde_json::to_value(&fresh[3..]).unwrap(),
                "cover {cover_width}, body {body_width}"
            );
            let BlockExtent::Paragraph(text) = &incremental[2] else {
                panic!("paragraph extent expected");
            };
            let offset = text.lines[0].left_offset.unwrap_or(0.0);
            assert_eq!(offset > 600.0, body_width == 690.0);
            assert_eq!(text.lines[0].float_skip_before.unwrap_or(0.0), 0.0);
        }
    }

    #[test]
    fn wrapped_section_float_classification_uses_body_width_and_detects_margin_coupling() {
        let config = MeasurementConfig::default();
        for relative_to in ["paragraph", "margin", "page"] {
            for (cover_width, body_width) in [(690.0, 624.0), (624.0, 690.0)] {
                let mut blocks = wrapped_section_float_blocks(relative_to);
                let policy = FloatWidthPolicy::for_document(blocks.iter());
                let kinds = floating_zone_kinds_with_width_policy(
                    &blocks[4..5],
                    cover_width,
                    &[body_width],
                    policy,
                    &config,
                    None,
                )
                .unwrap();
                let has_float = body_width == 690.0;
                assert_eq!(kinds, (has_float, has_float && relative_to != "paragraph"));
                let LayoutBlock::SectionBreak(section) = &mut blocks[1] else {
                    panic!("section break expected");
                };
                section.sdt_groups = None;
                let policy = FloatWidthPolicy::for_document(blocks.iter());
                assert_eq!(policy, FloatWidthPolicy::FirstBlock);
                assert_eq!(
                    floating_zone_kinds_with_width_policy(
                        &blocks[4..5],
                        cover_width,
                        &[body_width],
                        policy,
                        &config,
                        None,
                    )
                    .unwrap(),
                    floating_zone_kinds(&blocks[4..5], cover_width, &config, None).unwrap()
                );
            }
        }
    }

    #[test]
    fn negative_indents_preserve_known_section_table_geometry() {
        for (width, table_width, position, expected, switched) in [
            (
                380.0,
                100.0,
                json!({"tblpXSpec": "right"}),
                (0.0, 110.0),
                (0.0, 110.0),
            ),
            (
                600.0,
                360.0,
                json!({"tblpX": 240}),
                (0.0, 0.0),
                (0.0, 370.0),
            ),
        ] {
            let mut floating = position;
            floating["horzAnchor"] = json!("text");
            floating["leftFromText"] = json!(10);
            floating["rightFromText"] = json!(10);
            let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {"kind": "paragraph", "id": "first", "runs": []},
                {"kind": "sectionBreak", "id": "break", "type": "nextPage"},
                {
                    "kind": "table", "id": "float", "columnWidths": [table_width],
                    "layoutMode": "fixed", "floating": floating,
                    "rows": [{"id": "row", "height": 100, "heightRule": "exact", "cells": []}]
                },
                {"kind": "paragraph", "id": "text", "runs": []},
                {"kind": "paragraph", "id": "later", "runs": [],
                 "attrs": {"indent": {"right": -1}}}
            ]))
            .unwrap();
            let mut frames: Vec<_> =
                negative_indent_float_flows(&blocks.iter().collect::<Vec<_>>())
                    .into_iter()
                    .map(|negative| TableMeasurementFrame {
                        horizontal_frame: None,
                        page_width: None,
                        section_width_known: true,
                        allow_side_switch: !negative,
                    })
                    .collect();
            assert!(frames[2..].iter().all(|frame| !frame.allow_side_switch));
            let widths = [180.0, 180.0, width, width, width];
            let config = MeasurementConfig::default();
            let flow =
                FloatFlow::with_table_frames(&blocks, &widths, &frames, &config, None).unwrap();
            let zone = &flow.paragraph_zones[&2][0];
            assert_eq!((zone.left_margin, zone.right_margin), expected);
            assert_eq!((zone.top_y, zone.bottom_y), (0.0, 100.0));
            frames[2].allow_side_switch = true;
            let flow =
                FloatFlow::with_table_frames(&blocks, &widths, &frames, &config, None).unwrap();
            let zone = &flow.paragraph_zones[&2][0];
            assert_eq!((zone.left_margin, zone.right_margin), switched);
        }
    }

    #[test]
    fn cell_table_floats_keep_main_wrap_sides() {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily": "Liberation Sans", "fontSize": 12}),
            ..Default::default()
        };
        for (anchor, expected) in [("text", (493.0, 0.0)), ("margin", (493.0, 0.0))] {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {
                    "kind": "table", "id": "float", "columnWidths": [360], "layoutMode": "fixed",
                    "rows": [{"id": "row", "height": 100, "heightRule": "exact", "cells": []}],
                    "floating": {
                        "horzAnchor": anchor, "tblpXSpec": "center", "vertAnchor": "text", "tblpY": 1,
                        "leftFromText": 9, "rightFromText": 13
                    }
                },
                {"kind": "paragraph", "id": "text", "runs": [{"kind": "text", "text": "short line"}]}
            ]))
            .unwrap();
            let measurement = TableCellMeasurement {
                config: &config,
                suppress_contextual_spacing: false,
                cell_margin_right: Some(0.0),
            };
            let measures = measurement.measure_cell(&mut blocks, 600.0).unwrap();
            let BlockExtent::Paragraph(paragraph) = &measures[1] else {
                panic!()
            };
            let line = &paragraph.lines[0];
            assert_ne!(line.synthetic_fallback, Some(true));
            assert_eq!(
                (
                    line.left_offset.unwrap_or(0.0),
                    line.right_offset.unwrap_or(0.0)
                ),
                expected,
                "{anchor}"
            );
        }
    }

    #[test]
    fn wide_floating_tables_with_unstable_positions_keep_their_margins() {
        let measure = TableExtent {
            rows: Vec::new(),
            column_widths: vec![360.0],
            total_width: 360.0,
            total_height: 100.0,
        };
        for (position, expected) in [
            (json!({"tblpXSpec": "outside"}), (613.0_f64, 0.0_f64)),
            (json!({"tblpXSpec": "inside"}), (373.0, 0.0)),
            (json!({"tblpXSpec": "outside", "tblpX": 150}), (523.0, 0.0)),
            (json!({"tblpXSpec": "inside", "tblpX": 150}), (523.0, 0.0)),
            (json!({}), (493.0, 0.0)),
            (json!({"tblpXSpec": "unknown"}), (493.0, 0.0)),
        ] {
            let mut floating = json!({
                "horzAnchor": "text", "leftFromText": 9, "rightFromText": 13
            });
            floating
                .as_object_mut()
                .unwrap()
                .extend(position.as_object().unwrap().clone());
            let table = serde_json::from_value(json!({
                "id": "float", "rows": [], "justification": "center", "floating": floating
            }))
            .unwrap();
            let zone = table_floating_zone(&table, &measure, 600.0, Some(600.0)).unwrap();
            assert_eq!(
                zone.left_margin.to_bits(),
                expected.0.to_bits(),
                "{position}"
            );
            assert_eq!(
                zone.right_margin.to_bits(),
                expected.1.to_bits(),
                "{position}"
            );
        }
    }

    #[test]
    fn margin_anchored_tables_in_unequal_columns_keep_their_margins_without_geometry_too() {
        let geometry = FloatPageGeometry {
            page_width: 800.0,
            margin_left: 100.0,
            page_height: 800.0,
            margin_top: 100.0,
            content_height: 600.0,
        };
        for (column_width, table_width, expected) in [
            (360.0, 200.0, (293.0_f64, 0.0_f64)),
            (280.0, 180.0, (243.0, 0.0)),
        ] {
            let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {"kind": "columnBreak", "id": "break"},
                {
                    "kind": "table", "id": "float", "columnWidths": [table_width], "layoutMode": "fixed",
                    "rows": [{"id": "row", "height": 100, "heightRule": "exact", "cells": []}],
                    "floating": {
                        "horzAnchor": "margin", "tblpXSpec": "center",
                        "vertAnchor": "text", "tblpY": 1,
                        "leftFromText": 9, "rightFromText": 13
                    }
                },
                {"kind": "paragraph", "id": "text", "runs": [{"kind": "text", "text": "test"}]}
            ]))
            .unwrap();
            for page_geometry in [Some(&geometry), None] {
                let flow = FloatFlow::new(
                    &blocks,
                    &[column_width; 3],
                    &MeasurementConfig::default(),
                    page_geometry,
                )
                .unwrap();
                let zone = &flow.paragraph_zones[&1][0];
                assert_eq!(zone.left_margin.to_bits(), expected.0.to_bits());
                assert_eq!(zone.right_margin.to_bits(), expected.1.to_bits());
            }
        }
    }

    #[test]
    fn outside_anchored_tables_on_even_pages_keep_their_margins() {
        let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {"kind": "pageBreak", "id": "page-two"},
            {
                "kind": "table", "id": "float", "columnWidths": [360], "layoutMode": "fixed",
                "rows": [{"id": "row", "height": 100, "heightRule": "exact", "cells": []}],
                "floating": {
                    "horzAnchor": "text", "tblpXSpec": "outside",
                    "vertAnchor": "text", "tblpY": 1,
                    "leftFromText": 9, "rightFromText": 13
                }
            },
            {
                "kind": "paragraph", "id": "text", "attrs": {"alignment": "right"},
                "runs": [{"kind": "text", "text": "test"}]
            }
        ]))
        .unwrap();
        let geometry = FloatPageGeometry {
            page_width: 800.0,
            margin_left: 100.0,
            page_height: 800.0,
            margin_top: 100.0,
            content_height: 600.0,
        };
        let flow = FloatFlow::new(
            &blocks,
            &[600.0; 3],
            &MeasurementConfig::default(),
            Some(&geometry),
        )
        .unwrap();
        let zone = &flow.paragraph_zones[&1][0];
        assert_eq!(zone.left_margin.to_bits(), 0.0_f64.to_bits());
        assert_eq!(zone.right_margin.to_bits(), 0.0_f64.to_bits());
    }

    #[test]
    fn later_section_tables_with_a_different_column_width_keep_their_margins() {
        let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {"kind": "paragraph", "id": "first-section", "runs": []},
            {
                "kind": "sectionBreak", "id": "second-section", "type": "nextPage",
                "pageSize": {"w": 1000, "h": 800},
                "margins": {"top": 100, "right": 100, "bottom": 100, "left": 100}
            },
            {
                "kind": "table", "id": "float", "columnWidths": [300], "layoutMode": "fixed",
                "rows": [{"id": "row", "height": 100, "heightRule": "exact", "cells": []}],
                "floating": {
                    "horzAnchor": "text", "tblpXSpec": "center",
                    "vertAnchor": "text", "tblpY": 1,
                    "leftFromText": 9, "rightFromText": 13
                }
            },
            {
                "kind": "paragraph", "id": "text", "attrs": {"alignment": "right"},
                "runs": [{"kind": "text", "text": "test"}]
            }
        ]))
        .unwrap();
        let widths = [400.0, 400.0, 800.0, 800.0];
        let geometry = FloatPageGeometry {
            page_width: 600.0,
            margin_left: 100.0,
            page_height: 800.0,
            margin_top: 100.0,
            content_height: 600.0,
        };
        let config = MeasurementConfig::default();
        let flow = FloatFlow::new(&blocks, &widths, &config, Some(&geometry)).unwrap();
        let zone = &flow.paragraph_zones[&2][0];
        assert_eq!(zone.left_margin.to_bits(), 363.0_f64.to_bits());
        assert_eq!(zone.right_margin.to_bits(), 0.0_f64.to_bits());
        let segment = extract_floating_zones(
            &blocks[1..],
            400.0,
            &widths[1..],
            &[],
            &config,
            Some(&geometry),
            &BTreeMap::new(),
        )
        .unwrap();
        assert_eq!(
            segment[0].zone.left_margin.to_bits(),
            zone.left_margin.to_bits()
        );
        assert_eq!(
            segment[0].zone.right_margin.to_bits(),
            zone.right_margin.to_bits()
        );
    }

    #[test]
    fn a_paragraph_anchored_band_hangs_off_its_own_anchor_not_an_earlier_one() {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..MeasurementConfig::default()
        };
        let shape = |id: &str, offset: f64| {
            json!({"kind":"shape","id":id,"shapeType":"rect","geometryPath":[],"children":[],
                "width":40,"height":40,"wrapType":"square",
                "wrapDistances":{"left":0,"right":10,"top":0,"bottom":0},
                "position":{"horizontal":{"relativeTo":"column","posOffset":0},
                    "vertical":{"relativeTo":"paragraph","posOffset":offset}}})
        };
        let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            shape("far", 30.0),
            {"kind":"paragraph","id":"first","runs":[{"kind":"text","text":"words"}]},
            shape("near", 0.0),
            {"kind":"paragraph","id":"second","runs":[{"kind":"text","text":"words"}]}
        ]))
        .unwrap();
        let measures = measure_blocks_with_floats(&mut blocks, &[200.0; 4], &config, None).unwrap();
        let offset = |measure: &BlockExtent| {
            let BlockExtent::Paragraph(paragraph) = measure else {
                panic!()
            };
            paragraph.lines[0].left_offset.unwrap_or(0.0)
        };
        // `near` starts at the second paragraph, below the first one's line.
        assert_eq!(offset(&measures[1]), 0.0);
        assert_eq!(offset(&measures[3]), 50.0);
    }

    /// Measured at 25px on `oxi-en-correspondence-03` at 150dpi: Word gives a
    /// section holding only its break mark one line.
    #[test]
    fn a_section_break_mark_keeps_its_line_when_it_is_all_the_section_holds() {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..MeasurementConfig::default()
        };
        let measure = |blocks: serde_json::Value| {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(blocks).unwrap();
            measure_blocks_with_floats(&mut blocks, &[200.0; 6], &config, None).unwrap()
        };
        let empty = json!({"kind":"paragraph","id":"mark","runs":[]});
        let spaced = json!({"kind":"paragraph","id":"mark","runs":[{"kind":"text","text":" "}]});
        let section = json!({"kind":"sectionBreak","id":"sect:mark"});
        let lead = json!({"kind":"paragraph","id":"lead","runs":[{"kind":"text","text":"words"}]});
        let tail = json!({"kind":"paragraph","id":"tail","runs":[{"kind":"text","text":"words"}]});
        let mark_of = |measures: &[BlockExtent], index: usize| {
            let BlockExtent::Paragraph(mark) = &measures[index] else {
                panic!()
            };
            (mark.lines.len(), mark.total_height)
        };

        let marked = measure(json!([lead, empty, section, tail]));
        assert_eq!(mark_of(&marked, 1), (0, 0.0));

        for (measures, index) in [
            (measure(json!([empty, section, tail])), 0),
            (measure(json!([lead, section, empty, section, tail])), 2),
            (measure(json!([empty, tail])), 0),
            (measure(json!([lead, spaced, section, tail])), 1),
        ] {
            let (lines, height) = mark_of(&measures, index);
            assert_eq!(lines, 1);
            assert!(height > 0.0);
        }
    }

    #[test]
    fn nested_text_anchored_tables_share_measure_paint_and_break_positions() {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..Default::default()
        };
        let paragraph = |text: &str, before: f64, after: f64| {
            json!({"kind":"paragraph","id":text,
                "attrs":{"spacing":{"before":before,"after":after,"line":16,"lineRule":"exact"}},
                "runs":[{"kind":"text","text":text}]})
        };
        let padding = json!({"top":0,"bottom":0,"left":0,"right":0});
        let mut cases = Vec::new();
        for (anchor, offset, width, before, table_top, after_top) in [
            ("text", 0.0, 220.0, 6.0, 24.0, 70.0),
            ("text", 20.0, 220.0, 6.0, 44.0, 90.0),
            ("text", 40.0, 220.0, 6.0, 64.0, 30.0),
            ("text", 20.0, 220.0, 40.0, 44.0, 124.0),
            ("text", 20.0, 80.0, 6.0, 44.0, 30.0),
            ("margin", 20.0, 220.0, 6.0, 24.0, 70.0),
        ] {
            cases.push((
                json!({"vertAnchor":anchor,"horzAnchor":"margin","tblpX":0,"tblpY":offset}),
                width,
                before,
                table_top,
                after_top,
                None,
                None,
                0.0,
                None,
            ));
        }
        for (horizontal, indent, justification, table_x, text_x) in [
            (json!({}), None, None, 0.0, 92.0),
            (json!({}), Some(30.0), None, 30.0, 122.0),
            (json!({}), None, Some("center"), 70.0, 162.0),
            (json!({}), None, Some("right"), 140.0, 0.0),
            (json!({"tblpXSpec":"left"}), None, None, 0.0, 92.0),
            (json!({"tblpXSpec":"center"}), None, None, 70.0, 162.0),
            (json!({"tblpXSpec":"right"}), None, None, 140.0, 0.0),
            (
                json!({"tblpX":140,"tblpXSpec":"left"}),
                None,
                None,
                0.0,
                92.0,
            ),
            (
                json!({"tblpX":140,"tblpXSpec":"center"}),
                None,
                None,
                70.0,
                162.0,
            ),
            (
                json!({"tblpX":0,"tblpXSpec":"right"}),
                None,
                None,
                140.0,
                0.0,
            ),
        ] {
            let mut floating = json!({"vertAnchor":"text","horzAnchor":"margin","tblpY":20});
            floating
                .as_object_mut()
                .unwrap()
                .extend(horizontal.as_object().unwrap().clone());
            cases.push((
                floating,
                80.0,
                6.0,
                44.0,
                30.0,
                indent,
                justification,
                table_x,
                Some(text_x),
            ));
        }
        for (
            floating,
            width,
            before,
            table_top,
            after_top,
            indent,
            justification,
            table_x,
            text_x,
        ) in cases
        {
            let mut block: LayoutBlock = serde_json::from_value(json!({
                "kind":"table","id":"outer","columnWidths":[220],
                "rows":[{"id":"outer-row","cells":[{"id":"outer-cell","padding":padding,"blocks":[
                    paragraph("Before",0.0,8.0),
                    {"kind":"table","id":"nested",
                     "columnWidths":[width],"floating":floating,"indent":indent,"justification":justification,
                     "rows":[{"id":"nested-row","height":40,"heightRule":"exact","cells":[{"id":"nested-cell","padding":padding,"blocks":[paragraph("Table",0.0,0.0)]}]}]},
                    paragraph("After",before,0.0),
                    paragraph("Tail",0.0,0.0)
                ]}]}]
            }))
            .unwrap();
            let measure = measure_block(&mut block, 220.0, &config).unwrap();
            let (LayoutBlock::Table(table), BlockExtent::Table(extent)) = (&block, &measure) else {
                panic!()
            };
            let cell = &table.rows[0].cells[0];
            let measured_cell = &extent.rows[0].cells[0];
            let layout = crate::cell_layout::layout_cell_content(
                Some(&cell.blocks),
                Some(&measured_cell.blocks),
                0.0,
            );
            assert_eq!(layout.line_tops[2], vec![after_top], "{floating} {width}");
            assert_eq!(layout.line_tops[3], vec![after_top + 16.0]);
            let expected_height = (after_top + 32.0).max(table_top + 40.0);
            assert_eq!(extent.total_height, expected_height);
            assert_eq!(layout.content_height, expected_height);
            let breaks = crate::table_row_break::build_table_row_break_info(table, extent);
            assert!(
                breaks.break_offsets[0]
                    .iter()
                    .all(|offset| { *offset <= table_top || *offset >= table_top + 40.0 })
            );
            let mut input = crate::types::Input {
                measured: vec![crate::types::MeasuredBlock { block, measure }],
                options: serde_json::from_value(json!({"pageSize":{"w":400,"h":300},
                    "margins":{"top":0,"bottom":0,"left":0,"right":0}}))
                .unwrap(),
            };
            let pages = crate::compute_layout_input(&mut input).unwrap();
            let display = crate::build_display_list(&input, &pages).unwrap();
            let baselines: BTreeMap<String, f64> = display.pages[0]
                .primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    crate::display_list::Primitive::Text(text) => {
                        Some((text.text.clone(), text.baseline_y.as_f64().unwrap()))
                    }
                    crate::display_list::Primitive::GlyphRun(text) => {
                        Some((text.text.clone(), text.glyphs[0].y))
                    }
                    _ => None,
                })
                .collect();
            assert!((baselines["After"] - baselines["Before"] - after_top).abs() < 0.01);
            assert!((baselines["Table"] - baselines["Before"] - table_top).abs() < 0.01);
            let positions: BTreeMap<String, f64> = display.pages[0]
                .primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    crate::display_list::Primitive::Text(text) => {
                        Some((text.text.clone(), text.x.as_f64().unwrap()))
                    }
                    crate::display_list::Primitive::GlyphRun(text) => {
                        Some((text.text.clone(), text.glyphs[0].x))
                    }
                    _ => None,
                })
                .collect();
            assert!(
                (positions["Table"] - positions["Before"] - table_x).abs() < 0.01,
                "{floating}"
            );
            if let Some(text_x) = text_x {
                assert!(
                    (positions["After"] - positions["Before"] - text_x).abs() < 0.01,
                    "{floating}"
                );
            }

            input.options.page_size.as_mut().unwrap().h = 80.0;
            let split_pages = crate::compute_layout_input(&mut input).unwrap();
            assert!(split_pages.pages.len() > 1);
            let split_display = crate::build_display_list(&input, &split_pages).unwrap();
            let mut painted = BTreeMap::<String, usize>::new();
            for (page, display) in split_pages.pages.iter().zip(&split_display.pages) {
                let crate::types::Fragment::Table(fragment) = &page.fragments[0] else {
                    panic!()
                };
                let start = fragment.clip_top.unwrap_or(0.0);
                let end = start + fragment.height;
                assert!(start <= table_top || start >= table_top + 40.0);
                assert!(end <= table_top || end >= table_top + 40.0);
                for primitive in &display.primitives {
                    let (text, baseline) = match primitive {
                        crate::display_list::Primitive::Text(text) => {
                            (&text.text, text.baseline_y.as_f64().unwrap())
                        }
                        crate::display_list::Primitive::GlyphRun(text) => {
                            (&text.text, text.glyphs[0].y)
                        }
                        _ => continue,
                    };
                    assert!((baseline + start - baselines[text]).abs() < 0.01);
                    if baseline >= fragment.y && baseline < fragment.y + fragment.height {
                        *painted.entry(text.clone()).or_default() += 1;
                    }
                }
            }
            assert_eq!(painted.len(), 4);
            assert!(
                painted.values().all(|count| *count == 1),
                "{floating} {width}: {painted:?}"
            );
        }
    }

    #[test]
    fn consecutive_nested_floats_keep_anchor_spacing_and_atomic_row_splits() {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..Default::default()
        };
        let paragraph = |text: &str, before: f64, after: f64| {
            json!({"kind":"paragraph","id":text,
                "attrs":{"spacing":{"before":before,"after":after,"line":16,"lineRule":"exact"}},
                "runs":[{"kind":"text","text":text}]})
        };
        let padding = json!({"top":0,"bottom":0,"left":0,"right":0});
        let nested = |offset: f64| {
            json!({"kind":"table","id":offset,"columnWidths":[220],
                "floating":{"vertAnchor":"text","horzAnchor":"margin","tblpX":0,"tblpY":offset},
                "rows":[{"id":offset,"height":40,"heightRule":"exact","cells":[
                    {"id":offset,"padding":padding,"blocks":[paragraph("Table",0.0,0.0)]}]}]})
        };
        for offsets in [[20.0, 80.0], [80.0, 20.0]] {
            let mut block: LayoutBlock = serde_json::from_value(json!({
                "kind":"table","id":"outer","columnWidths":[220],
                "rows":[{"id":"row","cells":[{"id":"cell","padding":padding,"blocks":[
                    paragraph("Before",0.0,8.0), nested(offsets[0]), nested(offsets[1]),
                    paragraph("After",6.0,0.0), paragraph("Tail",0.0,0.0)
                ]}]}]
            }))
            .unwrap();
            let measure = measure_block(&mut block, 220.0, &config).unwrap();
            let (LayoutBlock::Table(table), BlockExtent::Table(extent)) = (&block, &measure) else {
                panic!()
            };
            let layout = crate::cell_layout::layout_cell_content(
                Some(&table.rows[0].cells[0].blocks),
                Some(&extent.rows[0].cells[0].blocks),
                0.0,
            );
            assert_eq!(layout.line_tops[3], vec![150.0]);
            assert_eq!(layout.line_tops[4], vec![166.0]);
            assert_eq!(layout.content_height, 182.0);
            assert_eq!(extent.total_height, 182.0);
            let info = crate::table_row_break::build_table_row_break_info(table, extent);
            assert_eq!(info.break_offsets[0], vec![16.0, 84.0, 144.0, 166.0, 182.0]);
            assert_eq!(
                crate::table_row_break::snap_row_break(&info, 0, 0.0, 80.0),
                16.0
            );
            assert_eq!(
                crate::table_row_break::snap_row_break(&info, 0, 16.0, 80.0),
                68.0
            );
            assert_eq!(
                crate::table_row_break::snap_row_break(&info, 0, 84.0, 80.0),
                60.0
            );
        }

        let mut image_block: LayoutBlock = serde_json::from_value(json!({
            "kind":"table","id":"outer","columnWidths":[220],
            "rows":[{"id":"row","cells":[{"id":"cell","padding":padding,"blocks":[
                paragraph("Before",0.0,8.0), nested(20.0),
                {"kind":"paragraph","id":"image","attrs":{"spacing":{"before":6}},
                 "runs":[{"kind":"image","src":"logo","width":20,"height":20}]},
                paragraph("Tail",0.0,0.0)
            ]}]}]
        }))
        .unwrap();
        let image_measure = measure_block(&mut image_block, 220.0, &config).unwrap();
        let (LayoutBlock::Table(table), BlockExtent::Table(extent)) =
            (&image_block, &image_measure)
        else {
            panic!()
        };
        let layout = crate::cell_layout::layout_cell_content(
            Some(&table.rows[0].cells[0].blocks),
            Some(&extent.rows[0].cells[0].blocks),
            0.0,
        );
        assert_eq!(layout.line_tops[2], vec![90.0]);
        assert!((layout.content_height - extent.total_height).abs() < 0.01);
        assert!((layout.line_tops[3][0] + 16.0 - extent.total_height).abs() < 0.01);
    }

    #[test]
    fn anchored_shapes_exclude_body_text_without_advancing_the_cursor() {
        let font_id = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font_id])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..MeasurementConfig::default()
        };
        for (wrap, expected_offset, expected_skip) in [
            ("square", 50.0, 0.0),
            ("inFront", 0.0, 0.0),
            ("topAndBottom", 0.0, 40.0),
        ] {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {"kind":"shape","id":"shape","shapeType":"rect","geometryPath":[],"children":[],
                 "width":40,"height":40,"wrapType":wrap,"wrapDistances":{"left":0,"right":10,"top":0,"bottom":0},
                 "position":{"horizontal":{"relativeTo":"column","posOffset":0},"vertical":{"relativeTo":"paragraph","posOffset":0}}},
                {"kind":"paragraph","id":"body","runs":[{"kind":"text","text":"words words words words words words words words"}]}
            ])).unwrap();
            let measures =
                measure_blocks_with_floats(&mut blocks, &[200.0, 200.0], &config, None).unwrap();
            let BlockExtent::Paragraph(paragraph) = &measures[1] else {
                panic!()
            };
            assert_eq!(
                paragraph.lines[0].left_offset.unwrap_or(0.0),
                expected_offset
            );
            assert_eq!(
                paragraph.lines[0].float_skip_before.unwrap_or(0.0),
                expected_skip
            );

            blocks.insert(
                1,
                serde_json::from_value(json!({"kind":"pageBreak","id":"break"})).unwrap(),
            );
            let measures =
                measure_blocks_with_floats(&mut blocks, &[200.0; 3], &config, None).unwrap();
            let BlockExtent::Paragraph(paragraph) = &measures[2] else {
                panic!()
            };
            assert_eq!(paragraph.lines[0].left_offset.unwrap_or(0.0), 0.0);
            assert_eq!(paragraph.lines[0].float_skip_before.unwrap_or(0.0), 0.0);
        }
    }

    #[test]
    fn anchored_charts_match_main_block_measurement() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        for (wrap, behind_doc) in [
            ("none", false),
            ("topAndBottom", false),
            ("square", false),
            ("tight", false),
            ("through", false),
            ("none", true),
        ] {
            let source: Vec<LayoutBlock> = serde_json::from_value(json!([
                {"kind":"shape","id":"previous-float","shapeType":"rect",
                 "geometryPath":[],"children":[],"width":80,"height":40,
                 "wrapType":"square","position":{
                     "horizontal":{"relativeTo":"column","posOffset":0},
                     "vertical":{"relativeTo":"paragraph","posOffset":0}}},
                {"kind":"chart","id":"chart","chart":{},"width":40,"height":40,
                 "wrapType":wrap,"behindDoc":behind_doc,"position":{
                     "horizontal":{"relativeTo":"column","posOffset":0},
                     "vertical":{"relativeTo":"paragraph","posOffset":0}}},
                {"kind":"paragraph","id":"body",
                 "runs":[{"kind":"text","text":"Body words words words words"}]}
            ]))
            .unwrap();
            let mut main = source.clone();
            let LayoutBlock::Chart(chart) = &mut main[1] else {
                panic!()
            };
            chart.position = None;
            chart.wrap_type = None;
            chart.behind_doc = None;
            let expected =
                measure_blocks_with_floats(&mut main, &[200.0; 3], &config, None).unwrap();
            let BlockExtent::Paragraph(body) = &expected[2] else {
                panic!()
            };
            assert_eq!(body.lines[0].left_offset.unwrap_or(0.0), 0.0);
            assert_eq!(body.lines[0].float_skip_before.unwrap_or(0.0), 0.0);

            let mut blocks = source.clone();
            let measures =
                measure_blocks_with_floats(&mut blocks, &[200.0; 3], &config, None).unwrap();
            assert_eq!(
                serde_json::to_value(&measures).unwrap(),
                serde_json::to_value(&expected).unwrap(),
                "{wrap}, behindDoc={behind_doc}"
            );

            let mut chunks = source.clone();
            let mut flow = FloatFlow::new(&chunks, &[200.0; 3], &config, None).unwrap();
            for end in 1..=chunks.len() {
                flow.measure_until(&mut chunks, &[200.0; 3], &config, end)
                    .unwrap();
            }
            assert_eq!(
                serde_json::to_value(flow.into_extents()).unwrap(),
                serde_json::to_value(&expected).unwrap()
            );

            let mut columns = source.clone();
            let column_measures = measure_blocks_with_column_frames(
                &mut columns,
                &[200.0; 3],
                &[] as &[bool],
                &config,
                None,
                &BTreeMap::new(),
                &BTreeMap::from([(
                    2,
                    vec![ColumnWidthBand {
                        top: 0.0,
                        bottom: 1000.0,
                        width: 200.0,
                    }],
                )]),
            )
            .unwrap();
            assert_eq!(
                serde_json::to_value(&column_measures).unwrap(),
                serde_json::to_value(&expected).unwrap()
            );

            let mut segment = source;
            let segment_measures =
                measure_float_segment(&mut segment, &[200.0; 3], 200.0, &config, None, &[false; 3])
                    .unwrap()
                    .unwrap();
            assert_eq!(
                serde_json::to_value(&segment_measures).unwrap(),
                serde_json::to_value(&expected).unwrap()
            );
        }
    }

    /// Word 16.113, probed at twip resolution: the box a paragraph's first
    /// line is tested against runs from the paragraph top through the line's
    /// bottom, so it covers space-before. A `topAndBottom` band reaching into
    /// that box — including the band the paragraph anchors itself — moves the
    /// line below the band and spends space-before again underneath it, at
    /// every band height probed from 0.5pt to 200pt. A band starting exactly
    /// at the line's bottom leaves it alone.
    #[test]
    fn a_full_width_band_reaching_a_paragraph_moves_its_first_line_below() {
        let font_id = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font_id])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..MeasurementConfig::default()
        };
        let measure = |offset: f64, height: f64, before: f64| {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {"kind":"shape","id":"band","shapeType":"rect","geometryPath":[],"children":[],
                 "width":200,"height":height,"wrapType":"topAndBottom",
                 "position":{"horizontal":{"relativeTo":"column","posOffset":0},
                             "vertical":{"relativeTo":"paragraph","posOffset":offset}}},
                {"kind":"paragraph","id":"anchor","attrs":{"spacing":{"before":before}},
                 "runs":[{"kind":"text","text":"anchor"}]},
                {"kind":"paragraph","id":"tail","attrs":{"spacing":{"before":before}},
                 "runs":[{"kind":"text","text":"tail"}]}
            ]))
            .unwrap();
            let measures =
                measure_blocks_with_floats(&mut blocks, &[200.0; 3], &config, None).unwrap();
            let skips: Vec<f64> = measures[1..]
                .iter()
                .map(|measure| {
                    let BlockExtent::Paragraph(paragraph) = measure else {
                        panic!()
                    };
                    paragraph.lines[0].float_skip_before.unwrap_or(0.0)
                })
                .collect();
            (skips[0], skips[1])
        };
        let close = |actual: f64, expected: f64, label: &str| {
            assert!(
                (actual - expected).abs() < 1e-3,
                "{label}: {actual} vs {expected}"
            );
        };
        let before = 4.5;
        let line = {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {"kind":"paragraph","id":"anchor","runs":[{"kind":"text","text":"anchor"}]}
            ]))
            .unwrap();
            let BlockExtent::Paragraph(paragraph) =
                &measure_blocks_with_floats(&mut blocks, &[200.0], &config, None).unwrap()[0]
            else {
                panic!()
            };
            paragraph.lines[0].line_height
        };
        let twip = 0.05 * 96.0 / 72.0;

        // A band starting at the line's bottom clears it; one twip higher does not.
        close(measure(before + line, 1.0, before).0, 0.0, "at the bottom");
        let overlapping = before + line - twip;
        close(
            measure(overlapping, 1.0, before).0,
            overlapping + 1.0,
            "one twip into the line",
        );
        // The push clears the whole band, whatever its height.
        for height in [0.5, 8.0, 96.0, 266.0] {
            close(
                measure(before, height, before).0,
                before + height,
                "band height",
            );
        }
        // Space-before alone reaching a band moves the line that follows it.
        let (anchor_skip, tail_skip) = measure(1.0, 1.0, before);
        close(anchor_skip, 2.0, "space-before overlap");
        close(tail_skip, 0.0, "tail clear of the band");
        // A band clear of the paragraph top and of the line leaves both alone.
        let above = measure(-4.0, 1.0, before);
        close(above.0, 0.0, "band above the paragraph");
        close(above.1, 0.0, "tail below a band above the paragraph");

        // A band reaching only the second line moves that line to the band
        // bottom, with no space-before spent under it.
        let wrapped = |offset: f64| {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
                {"kind":"shape","id":"band","shapeType":"rect","geometryPath":[],"children":[],
                 "width":200,"height":2,"wrapType":"topAndBottom",
                 "position":{"horizontal":{"relativeTo":"column","posOffset":0},
                             "vertical":{"relativeTo":"paragraph","posOffset":offset}}},
                {"kind":"paragraph","id":"anchor","attrs":{"spacing":{"before":before}},
                 "runs":[{"kind":"text","text":"alpha beta gamma delta epsilon zeta eta theta"}]}
            ]))
            .unwrap();
            let BlockExtent::Paragraph(paragraph) =
                &measure_blocks_with_floats(&mut blocks, &[200.0; 2], &config, None).unwrap()[1]
            else {
                panic!()
            };
            (
                paragraph.lines[0].float_skip_before.unwrap_or(0.0),
                paragraph.lines[1].float_skip_before.unwrap_or(0.0),
            )
        };
        let second_bottom = before + 2.0 * line;
        close(wrapped(second_bottom).1, 0.0, "at the second line's bottom");
        let reaching = second_bottom - twip;
        close(
            wrapped(reaching).1,
            reaching + 2.0 - before - line,
            "one twip into the second line",
        );
    }

    /// Word 16.113 paints a `wrapNone` anchor over its cell and leaves the row
    /// alone: probing a two-cell table with and without the anchor kept the row
    /// at the same bottom and the flow below it unmoved, while the same probe
    /// with `wrapSquare` grew the row to the float's bottom.
    #[test]
    fn a_wrap_none_cell_anchor_leaves_the_row_height_alone() {
        let font_id = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font_id])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..MeasurementConfig::default()
        };
        let cell_blocks = |anchor: Option<Value>| {
            let mut blocks = Vec::new();
            if let Some(anchor) = anchor {
                blocks.push(anchor);
            }
            blocks.push(
                json!({"kind":"paragraph","id":"body","runs":[{"kind":"text","text":"cell"}]}),
            );
            json!({"kind":"table","id":"outer","columnWidths":[220],
                   "rows":[{"id":"row","cells":[{"id":"cell","blocks":blocks}]}]})
        };
        let height = |value: Value| {
            let mut block: LayoutBlock = serde_json::from_value(value).unwrap();
            let measure = measure_block(&mut block, 220.0, &config).unwrap();
            let (LayoutBlock::Table(table), BlockExtent::Table(extent)) = (&block, &measure) else {
                panic!()
            };
            let layout = crate::cell_layout::layout_cell_content(
                Some(&table.rows[0].cells[0].blocks),
                Some(&extent.rows[0].cells[0].blocks),
                0.0,
            );
            assert!((layout.content_height - extent.total_height).abs() < 0.01);
            extent.total_height
        };
        let plain = height(cell_blocks(None));
        let anchor = |wrap: &str| {
            json!({"kind":"shape","id":"ellipse","shapeType":"ellipse","geometryPath":[],
                   "children":[],"width":80,"height":40,"wrapType":wrap,
                   "position":{"horizontal":{"relativeTo":"column","posOffset":0},
                               "vertical":{"relativeTo":"paragraph","posOffset":36}}})
        };
        assert_eq!(height(cell_blocks(Some(anchor("inFront")))), plain);
        assert_eq!(height(cell_blocks(Some(anchor("behind")))), plain);
        assert_eq!(height(cell_blocks(Some(anchor("square")))), plain + 40.0);
    }

    /// A wrap-only anchor must not slide the frame out from under a band
    /// anchored beside it.
    #[test]
    fn a_wrap_only_anchor_does_not_advance_the_anchor_frame() {
        let font_id = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font_id])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..MeasurementConfig::default()
        };
        let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {"kind":"shape","id":"band","shapeType":"rect","geometryPath":[],"children":[],
             "width":40,"height":40,"wrapType":"topAndBottom",
             "position":{"horizontal":{"relativeTo":"column","posOffset":0},"vertical":{"relativeTo":"paragraph","posOffset":0}}},
            {"kind":"shape","id":"wrapOnly","shapeType":"rect","geometryPath":[],"children":[],
             "width":40,"height":40,"wrapType":"topAndBottom"},
            {"kind":"paragraph","id":"body","runs":[{"kind":"text","text":"words words words"}]}
        ]))
        .unwrap();
        let measures = measure_blocks_with_floats(&mut blocks, &[200.0; 3], &config, None).unwrap();
        let BlockExtent::Paragraph(paragraph) = &measures[2] else {
            panic!()
        };
        assert_eq!(paragraph.lines[0].float_skip_before.unwrap_or(0.0), 40.0);
    }

    #[test]
    fn measured_autofit_content_respects_grid_fallback_and_preferred_widths() {
        crate::with_private_measure_fonts(|| {
            let font = crate::register_measure_font(include_bytes!(
                "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
            ))
            .unwrap();
            let config = MeasurementConfig {
                font_chains: BTreeMap::from([("arial|0|0".to_owned(), vec![font])]),
                defaults: json!({"fontFamily": "Arial", "fontSize": 12}),
                authoritative_shaping: true,
                ..MeasurementConfig::default()
            };
            for (text, preferred, expected, grows) in [
                ("W".repeat(100), None, 100.0, true),
                ("hello world ".repeat(3), Some(1500), 100.0, false),
            ] {
                let mut table: TableBlock = serde_json::from_value(json!({
                    "id": "table", "layoutMode": "autofit", "gridWidths": [100],
                    "rows": [{"id": "row", "cells": [
                        {"id": "cell", "widthValue": preferred, "widthType": "dxa",
                         "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0},
                         "blocks": [{"kind": "paragraph", "id": "paragraph", "runs": [
                             {"kind": "text", "text": text}
                         ]}]}
                    ]}]
                }))
                .unwrap();
                let (minimum, maximum, _) =
                    cell_content_widths(&table.rows[0].cells[0], 600.0, &config).unwrap();
                if preferred.is_none() {
                    assert!((minimum - 1510.16).abs() < 0.01);
                    assert_eq!(minimum, maximum);
                } else {
                    assert!(minimum < 100.0);
                    assert!((maximum - 238.34).abs() < 0.01);
                }
                assert_eq!(
                    measure_table_column_widths(&table, 600.0, &config),
                    vec![expected]
                );
                let mut legacy = vec![expected];
                if grows {
                    let maximums = column_content_maximums(&table, &[0], 600.0, &config).unwrap();
                    grow_content_sized_columns(&table, 600.0, &maximums, &mut legacy);
                    assert!(legacy[0] > expected && legacy[0] <= 600.0);
                }
                let measured = measure_table(&mut table, 600.0, &config).unwrap();
                assert!((measured.rows[0].cells[0].width - legacy[0]).abs() < 1e-9);
                let BlockExtent::Paragraph(paragraph) = &measured.rows[0].cells[0].blocks[0] else {
                    panic!()
                };
                assert!(paragraph.lines.len() > 1);
                assert!(
                    paragraph
                        .lines
                        .iter()
                        .all(|line| line.synthetic_fallback != Some(true))
                );
            }
        });
    }

    #[test]
    fn autofit_keeps_the_grid_where_painting_places_content_differently() {
        crate::with_private_measure_fonts(|| {
            let font = crate::register_measure_font(include_bytes!(
                "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
            ))
            .unwrap();
            let config = MeasurementConfig {
                font_chains: BTreeMap::from([("arial|0|0".to_owned(), vec![font])]),
                defaults: json!({"fontFamily": "Arial", "fontSize": 12}),
                authoritative_shaping: true,
                ..MeasurementConfig::default()
            };
            let table = |grid: f64, borders: serde_json::Value, runs: serde_json::Value| {
                serde_json::from_value::<TableBlock>(json!({
                    "id": "table", "layoutMode": "autofit", "gridWidths": [grid],
                    "rows": [{"id": "row", "cells": [
                        {"id": "cell", "borders": borders,
                         "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0},
                         "blocks": [{"kind": "paragraph", "id": "paragraph", "runs": runs}]}
                    ]}]
                }))
                .unwrap()
            };
            let floating = table(
                300.0,
                json!(null),
                json!([
                    {"kind": "image", "src": "inline", "width": 20, "height": 10},
                    {"kind": "image", "src": "float", "width": 200, "height": 10,
                     "wrapType": "square", "displayMode": "float"}
                ]),
            );
            assert_eq!(
                cell_content_widths(&floating.rows[0].cells[0], 600.0, &config),
                None
            );
            assert_eq!(
                measure_table_column_widths(&floating, 600.0, &config),
                vec![300.0]
            );
            let image = json!([{"kind": "image", "src": "inline", "width": 80, "height": 10}]);
            let bordered = table(100.0, json!({"left": {"width": 8}}), image.clone());
            assert_eq!(
                measure_table_column_widths(&bordered, 600.0, &config),
                vec![100.0]
            );
            let hidden = table(
                100.0,
                json!({"left": {"width": 8, "style": "nil"}}),
                image.clone(),
            );
            assert_eq!(
                measure_table_column_widths(&hidden, 600.0, &config),
                vec![80.0]
            );
            let mut sparse = table(100.0, json!(null), image);
            sparse.rows[0].cells[0].grid_start = Some(0);
            assert_eq!(
                measure_table_column_widths(&sparse, 600.0, &config),
                vec![100.0]
            );
            let mut hanging = table(
                100.0,
                json!(null),
                json!([{"kind": "text", "text": "WWWW"}]),
            );
            assert!(cell_content_widths(&hanging.rows[0].cells[0], 600.0, &config).is_some());
            let LayoutBlock::Paragraph(paragraph) = &mut hanging.rows[0].cells[0].blocks[0] else {
                panic!()
            };
            paragraph.attrs = Some(
                serde_json::from_value(json!({"indent": {"left": 0, "hanging": 20}})).unwrap(),
            );
            assert_eq!(
                cell_content_widths(&hanging.rows[0].cells[0], 600.0, &config),
                None
            );
        });
    }

    fn autofit_repro_config() -> MeasurementConfig {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        MeasurementConfig {
            font_chains: BTreeMap::from([("arial|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily": "Arial", "fontSize": 12}),
            authoritative_shaping: true,
            ..MeasurementConfig::default()
        }
    }

    fn autofit_repro_table(grid: f64, paragraphs: &[Value]) -> TableBlock {
        let rows: Vec<Value> = paragraphs
            .iter()
            .enumerate()
            .map(|(index, paragraph)| {
                json!({"id": index, "cells": [
                    {"id": index, "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0},
                     "blocks": [paragraph]}
                ]})
            })
            .collect();
        serde_json::from_value(json!({
            "id": "table", "layoutMode": "autofit", "gridWidths": [grid], "rows": rows
        }))
        .unwrap()
    }

    #[test]
    fn narrow_left_border_within_padding_allows_autofit_of_an_explicit_grid_in_a_cell() {
        crate::with_private_measure_fonts(|| {
            let config = autofit_repro_config();
            let mut table = autofit_repro_table(
                100.0,
                &[json!({"kind":"paragraph","id":0,"runs":[{"kind":"text","text":"Garden"}]})],
            );
            table.width_type = Some("dxa".to_owned());
            table.width = Some(1200.);
            let cell = &mut table.rows[0].cells[0];
            cell.width_type = Some("dxa".to_owned());
            cell.width_value = Some(1200.);
            cell.padding.as_mut().unwrap().left = 4.0;
            cell.borders = Some(serde_json::from_value(json!({"left":{"width":1}})).unwrap());
            let measured = |table: &TableBlock, inner| {
                table_content_widths(table, 600., &config, inner).unwrap()[0][0].is_some()
            };
            assert!(measured(&table, true));
            assert!(!measured(&table, false));
            table.rows[0].cells[0].padding.as_mut().unwrap().left = 0.;
            assert!(!measured(&table, true));
        });
    }

    #[test]
    fn autofit_unknown_text_keeps_main_width_across_rows() {
        crate::with_private_measure_fonts(|| {
            let config = autofit_repro_config();
            for (text, attrs, bordered, sibling) in [
                (
                    "WWWW",
                    json!({"indent": {"left": 0, "hanging": 20}}),
                    false,
                    "W",
                ),
                ("WWWW", json!({"alignment": "center"}), true, "W"),
                ("W", json!(null), true, "i"),
            ] {
                let mut table = autofit_repro_table(
                    100.0,
                    &[
                        json!({"kind": "paragraph", "id": "unknown", "attrs": attrs,
                               "runs": [{"kind": "text", "text": text}]}),
                        json!({"kind": "paragraph", "id": "known",
                               "runs": [{"kind": "text", "text": sibling}]}),
                    ],
                );
                if bordered {
                    table.rows[0].cells[0].borders =
                        Some(serde_json::from_value(json!({"left": {"width": 8}})).unwrap());
                }
                let widths = table_content_widths(&table, 600.0, &config, false).unwrap();
                assert_eq!(widths[0][0], None);
                assert!(widths[1][0].is_some());
                assert_eq!(
                    fitted_table_column_widths(&table, 600.0, &config),
                    (vec![100.0], false)
                );
                let measured = measure_table(&mut table, 600.0, &config).unwrap();
                assert_eq!(measured.column_widths, vec![100.0]);
                for row in &measured.rows {
                    assert_eq!(row.cells[0].width, 100.0);
                }
            }
        });
    }

    #[test]
    fn autofit_unknown_widths_apply_main_legacy_growth() {
        crate::with_private_measure_fonts(|| {
            let config = autofit_repro_config();
            for (attrs, grid_before, grid_start) in [
                (json!({"indent": {"left": 0, "hanging": 20}}), None, None),
                (json!(null), None, Some(0)),
                (json!({"indent": {"left": 0, "hanging": 20}}), Some(1), None),
            ] {
                let mut table = autofit_repro_table(
                    50.0,
                    &[
                        json!({"kind": "paragraph", "id": "paragraph", "attrs": attrs,
                               "runs": [{"kind": "text", "text": "WWWW"}]}),
                    ],
                );
                table.rows[0].grid_before = grid_before;
                table.rows[0].cells[0].grid_start = grid_start;
                let mut legacy = vec![50.0; count_table_columns(&table)];
                assert_eq!(
                    fitted_table_column_widths(&table, 600.0, &config),
                    (legacy.clone(), false)
                );
                let columns = content_sized_columns(&table, 600.0, &legacy);
                let maximums = column_content_maximums(&table, &columns, 600.0, &config).unwrap();
                grow_content_sized_columns(&table, 600.0, &maximums, &mut legacy);
                let column = grid_before.unwrap_or(0) as usize;
                assert!((legacy[column] - 60.41).abs() < 0.01);
                let measured = measure_table(&mut table, 600.0, &config).unwrap();
                assert_eq!(measured.column_widths, legacy);
                assert_eq!(measured.rows[0].cells[0].width, legacy[column]);
            }
        });
    }

    #[test]
    fn autofit_negative_tracking_and_condensed_runs_keep_main_width() {
        crate::with_private_measure_fonts(|| {
            let config = autofit_repro_config();
            for formatting in [
                json!({"letterSpacing": -10}),
                json!({"letterSpacing": -0.01}),
                json!({"horizontalScale": 50}),
                json!({"horizontalScale": 99}),
            ] {
                let mut run = json!({"kind": "text", "text": "Wi"});
                run.as_object_mut()
                    .unwrap()
                    .extend(formatting.as_object().unwrap().clone());
                let mut table = autofit_repro_table(
                    100.0,
                    &[json!({"kind": "paragraph", "id": "paragraph", "runs": [run]})],
                );
                assert_eq!(
                    cell_content_widths(&table.rows[0].cells[0], 600.0, &config),
                    None
                );
                assert_eq!(
                    fitted_table_column_widths(&table, 600.0, &config),
                    (vec![100.0], false)
                );
                assert_eq!(
                    measure_table(&mut table, 600.0, &config)
                        .unwrap()
                        .column_widths,
                    vec![100.0]
                );
            }
            let table = autofit_repro_table(
                100.0,
                &[json!({"kind": "paragraph", "id": "paragraph", "runs": [
                    {"kind": "text", "text": "Wi", "letterSpacing": 1, "horizontalScale": 100}
                ]})],
            );
            let (widths, fitted) = fitted_table_column_widths(&table, 600.0, &config);
            assert!(fitted);
            assert!(widths[0] < 100.0);
        });
    }

    #[test]
    fn known_docx_layout_sizes_images_without_legacy_growth() {
        for (layout, expected) in [("fixed", 100.0), ("autofit", 200.0)] {
            let mut table: TableBlock = serde_json::from_value(json!({
                "id": "table", "tableLayout": layout, "columnWidths": [100],
                "rows": [{"id": "row", "cells": [
                    {"id": "cell", "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0},
                     "blocks": [{"kind": "paragraph", "id": "paragraph", "runs": [
                         {"kind": "image", "src": "image", "width": 200, "height": 40}
                     ]}]}
                ]}]
            }))
            .unwrap();
            let config = MeasurementConfig {
                defaults: json!({"fontFamily": "Arial", "fontSize": 12}),
                ..MeasurementConfig::default()
            };
            assert_eq!(
                fitted_table_column_widths(&table, 600.0, &config),
                (vec![expected], true)
            );
            let measured = measure_table(&mut table, 600.0, &config).unwrap();
            assert_eq!(measured.column_widths, vec![expected]);
            assert_eq!(measured.rows[0].cells[0].width, expected);
        }
    }

    #[test]
    fn fixed_table_with_unknown_nested_content_keeps_main_column_and_cell_widths() {
        let mut table: TableBlock = serde_json::from_value(json!({
            "id": "outer", "layoutMode": "fixed", "columnWidths": [300],
            "rows": [{"id": "row", "cells": [
                {"id": "cell", "widthValue": 1500, "widthType": "dxa",
                 "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0},
                 "blocks": [{
                     "kind": "table", "id": "nested", "layoutMode": "fixed",
                     "columnWidths": [200], "rows": [{"id": "nested-row", "cells": [
                         {"id": "nested-cell", "blocks": [],
                          "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0}}
                     ]}]
                 }]}
            ]}]
        }))
        .unwrap();
        let config = MeasurementConfig::default();
        assert_eq!(
            fitted_table_column_widths(&table, 600.0, &config),
            (vec![300.0], false)
        );
        let measured = measure_table(&mut table, 600.0, &config).unwrap();
        assert_eq!(measured.column_widths, vec![300.0]);
        assert_eq!(measured.total_width, 300.0);
        assert_eq!(measured.rows[0].cells[0].width, 300.0);
        let BlockExtent::Table(nested) = &measured.rows[0].cells[0].blocks[0] else {
            panic!()
        };
        assert_eq!(nested.total_width, 200.0);
    }

    #[test]
    fn nested_autofit_table_stays_inside_the_cell_after_the_parent_shrinks() {
        let config = MeasurementConfig::default();
        let mut table: TableBlock = serde_json::from_value(json!({
            "id": "outer", "layoutMode": "fixed", "columnWidths": [140, 124],
            "rows": [{"id": "row", "cells": [
                {"id": "parent", "padding": {"left": 8, "right": 8, "top": 0, "bottom": 0},
                 "blocks": [{
                     "kind": "table", "id": "child", "tableLayout": "autofit",
                     "widthType": "dxa", "width": 2640, "columnWidths": [110, 66],
                     "rows": [{"id": "child-row", "cells": [
                         {"id": "first", "widthType": "dxa", "widthValue": 1650, "blocks": []},
                         {"id": "second", "widthType": "dxa", "widthValue": 990, "blocks": []}
                     ]}]
                 }]},
                {"id": "neighbour", "blocks": []}
            ]}]
        }))
        .unwrap();
        let outer = measure_table(&mut table, 264.0, &config).unwrap();
        let parent = &outer.rows[0].cells[0];
        let BlockExtent::Table(child) = &parent.blocks[0] else {
            panic!()
        };
        assert_eq!(child.total_width, parent.width - 16.0);
        assert_widths(&child.column_widths, &[76.27, 47.73]);
        for (cell, width) in child.rows[0].cells.iter().zip(&child.column_widths) {
            assert_eq!(cell.width, *width);
        }
        let LayoutBlock::Table(inner) = &mut table.rows[0].cells[0].blocks[0] else {
            panic!()
        };
        assert_eq!(inner.width, Some(2640.0));
        assert_eq!(
            measure_table(inner, 124.0, &config).unwrap().total_width,
            176.0
        );
    }

    #[test]
    fn nested_preferences_do_not_inflate_image_floors_in_other_rows() {
        let padding = json!({"left":10,"right":10,"top":0,"bottom":0});
        let image = |id: &str| {
            json!({"id":id,"padding":padding,"blocks":[
                {"kind":"image","id":format!("{id}-image"),"src":"img","width":80,"height":40}
            ]})
        };
        let nested = |id: &str| {
            json!({"id":id,"padding":padding,"blocks":[
                {"kind":"table","id":format!("{id}-table"),"width":2700,"widthType":"dxa","tableLayout":"autofit",
                 "rows":[{"id":format!("{id}-row"),"cells":[{"id":format!("{id}-cell"),"blocks":[]}]}]}
            ]})
        };
        let table: TableBlock = serde_json::from_value(json!({
            "id":0,"tableLayout":"autofit","widthType":"dxa","width":4500,"columnWidths":[80,220],
            "rows":[{"id":0,"cells":[nested("a"),image("b")]},
                    {"id":1,"cells":[image("c"),nested("d")]}]
        }))
        .unwrap();
        let config = MeasurementConfig::default();
        assert_eq!(
            fitted_table_column_widths(&table, 300.0, &config),
            (vec![150.0, 150.0], true)
        );
        let mut tight = table;
        tight.width = Some(3000.0);
        assert_eq!(
            fitted_table_column_widths(&tight, 200.0, &config),
            (vec![100.0, 100.0], true)
        );
    }

    #[test]
    fn fitting_a_nested_table_does_not_shrink_an_image_in_its_neighbour() {
        let table: TableBlock=serde_json::from_value(json!({
            "id":0,"tableLayout":"autofit","widthType":"dxa","width":3750,"columnWidths":[150,100],
            "rows":[{"id":0,"cells":[
                {"id":0,"padding":{"left":10,"right":10,"top":0,"bottom":0},
                 "blocks":[{"kind":"table","id":"child","width":2700,"widthType":"dxa","tableLayout":"autofit",
                    "rows":[{"id":1,"cells":[{"id":1,"blocks":[]}]}]}]},
                {"id":1,"padding":{"left":10,"right":10,"top":0,"bottom":0},"blocks":[
                    {"kind":"image","src":"image","id":"img","width":80,"height":40}
                ]}
            ]}]
        })).unwrap();
        let (widths, fitted) =
            fitted_table_column_widths(&table, 250.0, &MeasurementConfig::default());
        assert!(fitted);
        assert!(widths[1] >= 100.0, "image and padding must fit: {widths:?}");
        assert!(widths.iter().sum::<f64>() <= 250.0);
    }

    #[test]
    fn text_beside_a_nested_table_keeps_its_longest_word() {
        crate::with_private_measure_fonts(|| {
            let config = autofit_repro_config();
            let padding = json!({"left":0,"right":0,"top":0,"bottom":0});
            let nested = |id: &str| {
                json!({"kind":"table","id":id,"width":3000,"widthType":"dxa","tableLayout":"autofit",
                    "rows":[{"id":0,"cells":[{"id":0,"padding":padding,"blocks":[]}]}]})
            };
            let word = json!({"kind":"paragraph","id":"word","runs":[{"kind":"text","text":"Acknowledgement"}]});
            let mut table: TableBlock = serde_json::from_value(json!({
                "id":0,"tableLayout":"autofit","widthType":"dxa","width":2700,"columnWidths":[90,90],
                "rows":[{"id":0,"cells":[
                    {"id":0,"padding":padding,"blocks":[word, nested("a")]},
                    {"id":1,"padding":padding,"blocks":[nested("b")]}
                ]}]
            }))
            .unwrap();
            let only_word: crate::types::TableCell =
                serde_json::from_value(json!({"id":0,"padding":padding,"blocks":[word]})).unwrap();
            let longest = cell_content_widths(&only_word, 600.0, &config).unwrap().0;
            table.width = Some((longest + 20.0) * 15.0);
            let (widths, fitted) = fitted_table_column_widths(&table, longest + 20.0, &config);
            assert!(fitted);
            assert!(widths[0] >= longest - 0.01, "{widths:?} for {longest}");
        });
    }

    #[test]
    fn nested_words_share_the_columns_of_spanning_cells() {
        let cell = |width: f64, span: usize| json!({"id":0, "colSpan":span, "minContentWidth":width, "blocks":[]});
        let merged = json!({"id":0, "cells":[cell(180.0, 2)]});
        let separate = json!({"id":1, "cells":[cell(10.0, 1), cell(100.0, 1)]});
        for (rows, expected) in [
            (json!([merged, separate]), 180.0),
            (json!([separate, merged]), 180.0),
            (
                json!([separate, {"id":2,"gridBefore":1,"cells":[cell(110.0, 1)]}]),
                120.0,
            ),
            (
                json!([{"id":0,"cells":[cell(180.0, 2), cell(10.0, 1)]},
                    {"id":1,"cells":[cell(10.0, 1), cell(180.0, 2)]}]),
                190.0,
            ),
        ] {
            let table: TableBlock = serde_json::from_value(json!({
                "id":0,"tableLayout":"autofit","widthType":"dxa","width":3000,"rows":rows
            }))
            .unwrap();
            assert_eq!(
                nested_words_width(&table, 400.0, &MeasurementConfig::default()),
                expected
            );
        }
    }

    #[test]
    fn nested_absolute_widths_share_the_available_content_area() {
        let mut table:TableBlock=serde_json::from_value(json!({
            "id":0,"tableLayout":"autofit","widthType":"dxa","width":3000,"columnWidths":[100,100],
            "rows":[{"id":0,"cells":[
                {"id":0,"padding":{"left":10,"right":10,"top":0,"bottom":0},"borders":{"left":{"width":1}},
                 "blocks":[{"kind":"table","id":"child","width":2700,"widthType":"dxa","tableLayout":"autofit",
                    "rows":[{"id":1,"cells":[{"id":1,"blocks":[]}]}]}]},
                {"id":1,"padding":{"left":10,"right":10,"top":0,"bottom":0},"blocks":[],"minContentWidth":120,"maxContentWidth":120}
            ]}]
        })).unwrap();
        let config = MeasurementConfig::default();
        assert_eq!(
            fitted_table_column_widths(&table, 250.0, &config),
            (vec![130.0, 120.0], true)
        );
        assert_eq!(
            measure_table_column_widths(&table, 400.0, &config),
            vec![200.0, 120.0]
        );
        let LayoutBlock::Table(child) = &mut table.rows[0].cells[0].blocks[0] else {
            panic!()
        };
        child.width_type = Some("pct".to_owned());
        assert_eq!(
            measure_table_column_widths(&table, 250.0, &config),
            vec![100.0, 100.0]
        );
    }

    fn stated_table(layout: &str, mode: u8, width: f64, cells: &[(f64, Value)]) -> Value {
        json!({
            "kind":"table","id":"table","tableLayout":layout,"widthType":"dxa","width":width,
            "compatibilityMode":mode,"cellMarginLeft":7.2,"cellMarginRight":7.2,
            "columnWidths":cells.iter().map(|(width, _)| width / 15.0).collect::<Vec<_>>(),
            "rows":[{"id":0,"cells":cells.iter().enumerate().map(|(id, (width, block))| json!({
                "id":id,"widthType":"dxa","widthValue":width,"blocks":[block],
                "padding":{"left":7.2,"right":7.2,"top":0,"bottom":0}
            })).collect::<Vec<_>>()}]
        })
    }

    fn stated_text(text: &str) -> Value {
        json!({"kind":"paragraph","id":text,"runs":[{"kind":"text","text":text}]})
    }

    fn measured_columns(table: &Value, content_width: f64) -> (Vec<f64>, TableExtent) {
        let mut table: TableBlock = serde_json::from_value(table.clone()).unwrap();
        let outer = measure_table(&mut table, content_width, &autofit_repro_config()).unwrap();
        let BlockExtent::Table(inner) = &outer.rows[0].cells[0].blocks[0] else {
            panic!()
        };
        (outer.column_widths.clone(), inner.clone())
    }

    fn assert_widths(actual: &[f64], expected: &[f64]) {
        assert!(
            actual.len() == expected.len()
                && actual
                    .iter()
                    .zip(expected)
                    .all(|(a, b)| (a - b).abs() < 0.01),
            "{actual:?}, expected {expected:?}"
        );
    }

    #[test]
    fn a_nested_table_that_fills_its_cell_leaves_the_outer_columns_alone() {
        crate::with_private_measure_fonts(|| {
            for (mode, width) in [(15, 4572.0), (14, 4572.0), (14, 4788.0)] {
                let half = width / 2.0;
                let inner = stated_table(
                    "autofit",
                    mode,
                    width,
                    &[(half, stated_text("one")), (half, stated_text("two"))],
                );
                let outer = stated_table(
                    "autofit",
                    mode,
                    9576.0,
                    &[(4788.0, inner), (4788.0, stated_text("neighbour"))],
                );
                let (columns, inner) = measured_columns(&outer, 638.4);
                assert_widths(&columns, &[319.2, 319.2]);
                assert_widths(&inner.column_widths, &[half / 15.0; 2]);
            }
        });
    }

    #[test]
    fn a_nested_table_that_fits_does_not_size_columns_without_stated_widths() {
        crate::with_private_measure_fonts(|| {
            for kind in ["dxa", "pct", "auto"] {
                let inner = stated_table("autofit", 15, 3000.0, &[(3000.0, stated_text("x"))]);
                let mut outer = stated_table(
                    "autofit",
                    15,
                    if kind == "pct" { 5000.0 } else { 9360.0 },
                    &[(4680.0, inner), (4680.0, stated_text("neighbour"))],
                );
                outer["widthType"] = json!(kind);
                for cell in outer["rows"][0]["cells"].as_array_mut().unwrap() {
                    let cell = cell.as_object_mut().unwrap();
                    cell.remove("widthType");
                    cell.remove("widthValue");
                }
                assert_widths(&measured_columns(&outer, 624.0).0, &[312.0, 312.0]);
            }
        });
    }

    #[test]
    fn a_nested_table_reaches_no_further_than_the_margin_of_its_cell() {
        crate::with_private_measure_fonts(|| {
            let inner = stated_table("autofit", 14, 4788.0, &[(4788.0, stated_text("one"))]);
            let mut outer = stated_table(
                "autofit",
                14,
                9576.0,
                &[(4788.0, inner), (4788.0, stated_text("neighbour"))],
            );
            outer["rows"][0]["cells"][0]["padding"]["right"] = json!(0);
            let (columns, inner) = measured_columns(&outer, 638.4);
            assert_widths(&columns, &[319.2, 319.2]);
            assert_widths(&inner.column_widths, &[319.2]);
            outer["tableLayout"] = json!("fixed");
            outer["rows"][0]["cells"][0]["padding"]["left"] = json!(14.4);
            let (columns, inner) = measured_columns(&outer, 638.4);
            assert_widths(&columns, &[319.2, 319.2]);
            assert_widths(&inner.column_widths, &[312.0]);
        });
    }

    #[test]
    fn a_narrowed_nested_table_keeps_its_longest_word() {
        crate::with_private_measure_fonts(|| {
            let cells = [
                (1500.0, stated_text("Acknowledgement")),
                (2500.0, stated_text("ok")),
            ];
            let inner = stated_table("autofit", 15, 4000.0, &cells);
            let outer = stated_table(
                "fixed",
                15,
                6000.0,
                &[(3000.0, inner), (3000.0, stated_text("neighbour"))],
            );
            let (_, inner) = measured_columns(&outer, 638.4);
            assert_widths(&inner.column_widths, &[145.14, 40.46]);
            let BlockExtent::Paragraph(word) = &inner.rows[0].cells[0].blocks[0] else {
                panic!()
            };
            assert_eq!(word.lines.len(), 1);
            let mut alone: TableBlock =
                serde_json::from_value(stated_table("autofit", 15, 2784.0, &cells)).unwrap();
            let alone = measure_table(&mut alone, 185.6, &autofit_repro_config()).unwrap();
            assert_widths(&inner.column_widths, &alone.column_widths);
        });
    }

    fn two_long_words(mode: u8) -> Value {
        stated_table(
            "autofit",
            mode,
            4200.0,
            &[
                (2100.0, stated_text("Responsibilities")),
                (2100.0, stated_text("Acknowledgement")),
            ],
        )
    }

    fn assert_single_lines(table: &TableExtent) {
        for cell in table.rows.iter().flat_map(|row| &row.cells) {
            let BlockExtent::Paragraph(text) = &cell.blocks[0] else {
                panic!()
            };
            assert_eq!(text.lines.len(), 1, "{:?}", table.column_widths);
        }
    }

    #[test]
    fn a_cell_of_unknown_content_width_gives_its_spare_room_to_a_nested_table() {
        crate::with_private_measure_fonts(|| {
            let small = stated_table("autofit", 15, 1500.0, &[(1500.0, stated_text("x"))]);
            let image = json!({"kind":"image","id":"image","src":"x","width":40,"height":40,
                "anchor":{"offsetH":0,"offsetV":0}});
            for (mode, expected) in [(14, [280.0, 344.0]), (15, [294.4, 329.6])] {
                for neighbour in ["auto", "pct", "indent", "image", "vertical"] {
                    let mut block = match neighbour {
                        "image" => image.clone(),
                        "vertical" => stated_text("neighbour"),
                        _ => small.clone(),
                    };
                    match neighbour {
                        "auto" => block["widthType"] = json!("auto"),
                        "pct" => {
                            block["widthType"] = json!("pct");
                            block["width"] = json!(2500);
                        }
                        "indent" => block["indent"] = json!(5),
                        _ => (),
                    }
                    let mut outer = stated_table(
                        "autofit",
                        mode,
                        9360.0,
                        &[(2280.0, two_long_words(mode)), (7080.0, block)],
                    );
                    if neighbour == "vertical" {
                        outer["rows"][0]["cells"][1]["textDirection"] = json!("btLr");
                    }
                    let (columns, inner) = measured_columns(&outer, 624.0);
                    assert_widths(&columns, &expected);
                    assert_widths(&[inner.total_width], &[280.0]);
                    assert_single_lines(&inner);
                }
            }
        });
    }

    #[test]
    fn a_nested_table_keeps_the_room_its_words_need_beyond_its_stated_width() {
        crate::with_private_measure_fonts(|| {
            let inner = stated_table(
                "autofit",
                15,
                900.0,
                &[(900.0, stated_text("Acknowledgement"))],
            );
            let wide = stated_table("autofit", 15, 6000.0, &[(6000.0, stated_text("x"))]);
            let outer = stated_table("autofit", 15, 7500.0, &[(3000.0, inner), (4500.0, wide)]);
            let (columns, inner) = measured_columns(&outer, 500.0);
            assert_widths(&[columns.iter().sum()], &[500.0]);
            assert_single_lines(&inner);
            assert!(inner.total_width <= columns[0] - 14.4 + 0.01, "{columns:?}");
        });
    }

    #[test]
    fn the_words_of_a_nested_table_count_in_the_columns_their_cells_span() {
        crate::with_private_measure_fonts(|| {
            let config = autofit_repro_config();
            let cell = |id: &str, span: u32, minimum: f64| {
                json!({"id":id,"colSpan":span,"blocks":[],
                    "minContentWidth":minimum,"maxContentWidth":minimum})
            };
            let nested = |rows: Value| {
                json!({"kind":"table","id":"nested","tableLayout":"autofit","widthType":"dxa",
                    "width":3000,"compatibilityMode":15,"columnWidths":[100,100],"rows":rows})
            };
            let words = |table: &Value| {
                let table: TableBlock = serde_json::from_value(table.clone()).unwrap();
                nested_words_width(&table, 600.0, &config)
            };
            let merged = nested(json!([
                {"id":0,"cells":[cell("a", 2, 180.0)]},
                {"id":1,"cells":[cell("b", 1, 10.0), cell("c", 1, 100.0)]}
            ]));
            assert_widths(&[words(&merged)], &[180.0]);
            let indented = nested(json!([
                {"id":0,"gridBefore":1,"cells":[cell("a", 1, 100.0)]},
                {"id":1,"cells":[cell("b", 1, 60.0), cell("c", 1, 10.0)]}
            ]));
            assert_widths(&[words(&indented)], &[160.0]);
            let skipped = nested(json!([{"id":0,"gridBefore":1,"cells":[cell("a", 1, 60.0)]}]));
            assert_widths(&[words(&skipped)], &[160.0]);
            let trailing = nested(json!([{"id":0,"gridAfter":1,"cells":[cell("a", 1, 60.0)]}]));
            assert_widths(&[words(&trailing)], &[160.0]);

            let mut percentage = merged.clone();
            percentage["widthType"] = json!("pct");
            percentage["width"] = json!(5000);
            let percentage: TableBlock = serde_json::from_value(percentage).unwrap();
            let minimum = unsized_table_minimum(&percentage, 600.0, &config).unwrap();
            assert_widths(&[minimum], &[180.0]);

            let outer = stated_table(
                "autofit",
                15,
                6000.0,
                &[(2250.0, merged), (3750.0, stated_text("neighbour"))],
            );
            let (columns, _) = measured_columns(&outer, 400.0);
            assert_widths(&columns, &[214.4, 185.6]);
        });
    }

    #[test]
    fn a_nested_table_is_not_narrowed_below_its_words() {
        crate::with_private_measure_fonts(|| {
            for negative_indent in [false, true] {
                let mut inner = two_long_words(15);
                if negative_indent {
                    inner["rows"][0]["cells"][0]["blocks"][0]["attrs"] =
                        json!({"indent":{"left":-1}});
                }
                let outer = stated_table(
                    "fixed",
                    15,
                    9360.0,
                    &[(2280.0, inner), (7080.0, stated_text("neighbour"))],
                );
                let (columns, inner) = measured_columns(&outer, 624.0);
                assert_widths(&columns, &[152.0, 472.0]);
                assert_single_lines(&inner);
            }
        });
    }

    #[test]
    fn a_wide_nested_table_leaves_room_for_the_words_of_a_narrow_one() {
        crate::with_private_measure_fonts(|| {
            let narrow = stated_table(
                "autofit",
                15,
                2250.0,
                &[(2250.0, stated_text("Acknowledgement"))],
            );
            let wide = stated_table("autofit", 15, 9000.0, &[(9000.0, stated_text("ok"))]);
            let outer = stated_table("autofit", 15, 6000.0, &[(3000.0, narrow), (3000.0, wide)]);
            let (columns, inner) = measured_columns(&outer, 400.0);
            assert_widths(&[columns.iter().sum()], &[400.0]);
            let BlockExtent::Paragraph(word) = &inner.rows[0].cells[0].blocks[0] else {
                panic!()
            };
            assert_eq!(word.lines.len(), 1, "{columns:?}");
        });
    }

    /// `table` without cell margins.
    fn bare(mut table: Value) -> Value {
        table["cellMarginLeft"] = json!(0);
        table["cellMarginRight"] = json!(0);
        for row in table["rows"].as_array_mut().unwrap() {
            for cell in row["cells"].as_array_mut().unwrap() {
                cell["padding"] = json!({"left":0,"right":0,"top":0,"bottom":0});
            }
        }
        table
    }

    #[test]
    fn a_turned_label_beside_nested_tables_does_not_measure_them_twice() {
        crate::with_private_measure_fonts(|| {
            let mut table = stated_table("autofit", 15, 3000.0, &[(3000.0, stated_text("x"))]);
            for _ in 0..6 {
                let cells = [(1500.0, table), (1500.0, stated_text("label"))];
                table = stated_table("autofit", 15, 3000.0, &cells);
                table["rows"][0]["cells"][1]["textDirection"] = json!("btLr");
            }
            let mut table: TableBlock = serde_json::from_value(table).unwrap();
            let before = TABLE_MEASURE_CALLS.with(|calls| calls.get());
            measure_table(&mut table, 600.0, &autofit_repro_config()).unwrap();
            assert_eq!(TABLE_MEASURE_CALLS.with(|calls| calls.get()) - before, 7);
        });
    }

    #[test]
    fn a_nested_table_that_fits_keeps_its_columns_beside_a_left_border() {
        crate::with_private_measure_fonts(|| {
            let cells = [(900.0, stated_text("x")), (2100.0, stated_text("y"))];
            let mut inner = stated_table("autofit", 15, 3000.0, &cells);
            inner["columnWidths"] = json!([100, 100]);
            inner["rows"][0]["cells"][0]["borders"] = json!({"left":{"width":2}});
            let cells = [(3600.0, inner), (3600.0, stated_text("neighbour"))];
            let outer = stated_table("fixed", 15, 7200.0, &cells);
            let (_, inner) = measured_columns(&outer, 480.0);
            assert_widths(&inner.column_widths, &[100.0, 100.0]);
        });
    }

    #[test]
    fn a_turned_floating_picture_keeps_the_width_it_is_painted_with() {
        crate::with_private_measure_fonts(|| {
            let picture = json!({"kind":"paragraph","id":"picture","runs":[{
                "kind":"image","src":"x","width":40,"height":160,"wrapType":"square",
                "displayMode":"float","rotationBounds":{"width":160,"height":40}
            }]});
            let inner = stated_table("autofit", 15, 2700.0, &[(2700.0, stated_text("x"))]);
            let cells = [(1500.0, inner), (3000.0, picture)];
            let outer = stated_table("autofit", 15, 4500.0, &cells);
            let (columns, _) = measured_columns(&outer, 300.0);
            assert!(columns[1] > 174.3, "{columns:?}");
        });
    }

    #[test]
    fn a_nested_table_with_uneven_rows_does_not_give_room_it_cannot_do_without() {
        crate::with_private_measure_fonts(|| {
            let two = |width: f64| {
                let cells = [
                    (width / 2.0, stated_text("x")),
                    (width / 2.0, stated_text("y")),
                ];
                bare(stated_table("autofit", 15, width, &cells))
            };
            let mut uneven = two(2400.0);
            let mut short = uneven["rows"][0].clone();
            short["cells"].as_array_mut().unwrap().pop();
            short["gridAfter"] = json!(1);
            uneven["rows"].as_array_mut().unwrap().push(short);
            let picture = json!({"kind":"image","id":"image","src":"x","width":100,"height":10});
            let cells = [(2550.0, uneven), (1500.0, picture), (450.0, two(1800.0))];
            let outer = bare(stated_table("autofit", 15, 4500.0, &cells));
            let (columns, _) = measured_columns(&outer, 300.0);
            assert!(columns[0] > 159.9 && columns[1] > 99.9, "{columns:?}");
        });
    }

    #[test]
    fn a_picture_as_wide_as_the_table_leaves_no_column_without_a_width() {
        crate::with_private_measure_fonts(|| {
            let inner = bare(stated_table(
                "autofit",
                15,
                1800.0,
                &[(1800.0, stated_text("x"))],
            ));
            let picture = json!({"kind":"image","id":"image","src":"x","width":200,"height":10});
            let cells = [(1500.0, inner), (1500.0, picture)];
            let outer = bare(stated_table("autofit", 15, 3000.0, &cells));
            let (columns, _) = measured_columns(&outer, 200.0);
            assert!(columns.iter().all(|width| *width > 0.0), "{columns:?}");
        });
    }

    #[test]
    fn a_picture_behind_a_wide_left_border_keeps_the_room_it_is_painted_in() {
        crate::with_private_measure_fonts(|| {
            let picture = json!({"kind":"image","id":"image","src":"x","width":60,"height":10});
            let inner = bare(stated_table(
                "autofit",
                15,
                3600.0,
                &[(3600.0, stated_text("x"))],
            ));
            let mut outer = bare(stated_table(
                "autofit",
                15,
                4500.0,
                &[(1500.0, picture), (3000.0, inner)],
            ));
            outer["rows"][0]["cells"][0]["borders"] = json!({"left":{"width":8}});
            let mut table: TableBlock = serde_json::from_value(outer).unwrap();
            let measured = measure_table(&mut table, 300.0, &autofit_repro_config()).unwrap();
            assert!(
                measured.column_widths[0] > 67.9,
                "{:?}",
                measured.column_widths
            );
        });
    }

    #[test]
    fn only_the_outer_border_of_a_right_to_left_table_moves_content() {
        crate::with_private_measure_fonts(|| {
            let inner = bare(stated_table(
                "autofit",
                15,
                3000.0,
                &[(3000.0, stated_text("x"))],
            ));
            let cells = [(2850.0, inner), (1650.0, stated_text("neighbour"))];
            let mut outer = bare(stated_table("autofit", 15, 4500.0, &cells));
            outer["bidi"] = json!(true);
            outer["rows"][0]["cells"][0]["borders"] = json!({"left":{"width":8}});
            let (columns, _) = measured_columns(&outer, 300.0);
            assert_widths(&columns, &[200.0, 100.0]);
        });
    }

    #[test]
    fn a_nested_table_with_too_few_grid_columns_narrows_to_its_cell() {
        crate::with_private_measure_fonts(|| {
            let cells = [(1500.0, stated_text("x")), (1500.0, stated_text("y"))];
            let mut inner = bare(stated_table("autofit", 15, 3000.0, &cells));
            inner["columnWidths"] = json!([100]);
            let cells = [(2250.0, inner), (2250.0, stated_text("neighbour"))];
            let outer = bare(stated_table("fixed", 15, 4500.0, &cells));
            let (_, inner) = measured_columns(&outer, 300.0);
            assert_widths(&[inner.total_width], &[150.0]);
        });
    }

    #[test]
    fn only_autofit_outer_tables_size_their_columns_for_a_nested_table() {
        crate::with_private_measure_fonts(|| {
            let inner = |width| stated_table("autofit", 15, width, &[(width, stated_text("x"))]);
            let mut fixed = stated_table(
                "fixed",
                15,
                6000.0,
                &[(3000.0, inner(2000.0)), (3000.0, stated_text("neighbour"))],
            );
            fixed["columnWidths"] = json!([2000.0 / 15.0, 4000.0 / 15.0]);
            assert_widths(&measured_columns(&fixed, 638.4).0, &[133.33, 266.67]);
            let mut percentage = stated_table(
                "autofit",
                15,
                5000.0,
                &[(4680.0, inner(5400.0)), (4680.0, stated_text("neighbour"))],
            );
            percentage["widthType"] = json!("pct");
            assert_widths(&measured_columns(&percentage, 624.0).0, &[374.4, 249.6]);
        });
    }

    #[test]
    fn nested_autofit_tables_keep_unknown_content_widths_and_the_outer_grid() {
        let child = json!({
            "kind": "table", "id": "child", "layoutMode": "autofit", "gridWidths": [600],
            "preferredWidth": {"value": 9000, "type": "dxa"},
            "rows": [{"id": "child-row", "cells": [
                {"id": "child-cell", "blocks": [], "minContentWidth": 20, "maxContentWidth": 600}
            ]}]
        });
        let mut outer: TableBlock = serde_json::from_value(json!({
            "id": "outer", "layoutMode": "autofit", "gridWidths": [600, 100],
            "rows": [{"id": "outer-row", "cells": [
                {"id": "nested", "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0},
                 "blocks": [child]},
                {"id": "sibling", "blocks": [], "minContentWidth": 100, "maxContentWidth": 100}
            ]}]
        }))
        .unwrap();
        let config = MeasurementConfig::default();
        assert_eq!(
            cell_content_widths(&outer.rows[0].cells[0], 600.0, &config),
            None
        );
        assert_eq!(
            measure_table_column_widths(&outer, 600.0, &config),
            vec![600.0, 100.0]
        );
        outer.rows[0].cells[0].padding = Some(crate::types::BoxEdges {
            left: 5.0,
            right: 5.0,
            top: 0.0,
            bottom: 0.0,
        });
        let LayoutBlock::Table(child) = &mut outer.rows[0].cells[0].blocks[0] else {
            panic!()
        };
        child.indent = Some(10.0);
        assert_eq!(
            cell_content_widths(&outer.rows[0].cells[0], 600.0, &config),
            None
        );
        assert_eq!(
            measure_table_column_widths(&outer, 600.0, &config),
            vec![600.0, 100.0]
        );
        let cell: crate::types::TableCell = serde_json::from_value(json!({
            "id": "grandparent-cell", "blocks": [LayoutBlock::Table(outer)],
            "padding": {"left": 0, "right": 0, "top": 0, "bottom": 0}
        }))
        .unwrap();
        assert_eq!(cell_content_widths(&cell, 600.0, &config), None);
    }

    #[test]
    fn vertical_table_labels_keep_a_single_rotated_line() {
        for (direction, rotation) in [("btLr", -90.0), ("tbRl", 90.0)] {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([{
                "kind":"table","id":"table","columnWidths":[30],"rows":[{
                    "id":"row","height":150,"heightRule":"exact","cells":[{
                        "id":"cell","textDirection":direction,"padding":{"left":0,"right":0,"top":0,"bottom":0},
                        "blocks":[{"kind":"paragraph","id":"label","runs":[{"kind":"text","text":"Vertical label","fontSize":12}]}]
                    }]
                }]
            }])).unwrap();
            let measured =
                measure_blocks(&mut blocks, 200.0, &MeasurementConfig::default()).unwrap();
            let BlockExtent::Table(table) = &measured[0] else {
                panic!()
            };
            let BlockExtent::Paragraph(label) = &table.rows[0].cells[0].blocks[0] else {
                panic!()
            };
            assert_eq!(label.lines.len(), 1);
            assert_eq!(table.total_height, 150.0);
            let mut input = crate::types::Input {
                measured: blocks
                    .into_iter()
                    .zip(measured)
                    .map(|(block, measure)| crate::types::MeasuredBlock { block, measure })
                    .collect(),
                options: crate::types::LayoutOptions::default(),
            };
            let layout = crate::compute_layout_input(&mut input).unwrap();
            let display = crate::build_display_list(&input, &layout).unwrap();
            let text = display.pages[0]
                .primitives
                .iter()
                .find_map(|primitive| match primitive {
                    crate::display_list::Primitive::Text(text) if text.text == "Vertical label" => {
                        Some(text)
                    }
                    _ => None,
                })
                .unwrap();
            assert_eq!(
                text.rotation_deg
                    .as_ref()
                    .and_then(serde_json::Number::as_f64),
                Some(rotation)
            );
        }
    }

    #[test]
    fn a_turned_cell_is_as_high_as_the_table_in_it_is_wide() {
        for direction in ["btLr", "tbRl"] {
            let pad = json!({"left":0,"right":0,"top":4,"bottom":4});
            let inner = json!({"kind":"table","id":"inner","columnWidths":[70,50],"rows":[{"id":"r","cells":[
                {"id":"a","padding":pad,"blocks":[{"kind":"paragraph","id":"pa","runs":[]}]},
                {"id":"b","padding":pad,"blocks":[{"kind":"paragraph","id":"pb","runs":[]}]}
            ]}]});
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([{
                "kind":"table","id":"table","columnWidths":[90],"rows":[{"id":"row","cells":[{
                    "id":"cell","textDirection":direction,"padding":pad,
                    "blocks":[inner, {"kind":"paragraph","id":"last","runs":[]}]
                }]}]
            }]))
            .unwrap();
            let measured =
                measure_blocks(&mut blocks, 400.0, &MeasurementConfig::default()).unwrap();
            let BlockExtent::Table(table) = &measured[0] else {
                panic!()
            };
            let BlockExtent::Table(nested) = &table.rows[0].cells[0].blocks[0] else {
                panic!()
            };
            assert!(nested.total_width >= 120.0);
            assert_eq!(table.rows[0].height, nested.total_width + 8.0);
        }
    }

    #[test]
    fn vertical_labels_wrap_at_the_height_of_the_rows_they_span() {
        let font_id = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font_id])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..MeasurementConfig::default()
        };
        let pad = json!({"left":0,"right":0,"top":4,"bottom":4});
        let label = |text: &str, span: u32| {
            json!({"id":"label","textDirection":"btLr","rowSpan":span,"padding":pad,
            "blocks":[{"kind":"paragraph","id":"l","runs":[{"kind":"text","text":text,"fontSize":12}]}]})
        };
        let text = |id: &str, lines: usize| {
            json!({"id":id,"padding":pad,"blocks":(0..lines)
            .map(|line| json!({"kind":"paragraph","id":format!("{id}{line}"),"runs":[{"kind":"text","text":"Row","fontSize":12}]}))
            .collect::<Vec<_>>()})
        };
        let measure = |rows: serde_json::Value| {
            let mut blocks: Vec<LayoutBlock> = serde_json::from_value(
                json!([{"kind":"table","id":"table","columnWidths":[30, 100],"rows":rows}]),
            )
            .unwrap();
            let BlockExtent::Table(table) = measure_blocks(&mut blocks, 200.0, &config)
                .unwrap()
                .remove(0)
            else {
                panic!()
            };
            table
        };
        let lines = |table: &TableExtent| {
            let BlockExtent::Paragraph(label) = &table.rows[0].cells[0].blocks[0] else {
                panic!()
            };
            label.lines.clone()
        };

        let single = measure(json!([{"id":"r0","height":40,"heightRule":"atLeast",
            "cells":[label("Vertical label", 1), text("a", 1)]}]));
        let longest = lines(&single)
            .iter()
            .map(|line| line.width)
            .fold(0.0, f64::max);
        assert!(lines(&single).len() > 1);
        assert_eq!(single.rows[0].height, (longest + 8.0).max(48.0));

        let spanned = measure(json!([
            {"id":"r0","height":20,"heightRule":"atLeast","cells":[label("Vertical label", 2), text("a", 5)]},
            {"id":"r1","height":20,"heightRule":"atLeast","cells":[text("b", 1)]}
        ]));
        let rows_height = spanned.rows[0].height + spanned.rows[1].height;
        assert_eq!(lines(&spanned).len(), 1);
        assert!(lines(&spanned)[0].width <= rows_height - 8.0);
        assert_eq!(spanned.rows[1].height, 28.0);

        let tall = measure(json!([{"id":"r0","height":500,"heightRule":"atLeast",
            "cells":[label("A vertical label longer than the table is wide", 1), text("a", 1)]}]));
        assert_eq!(lines(&tall).len(), 1);
        assert!(lines(&tall)[0].width > 200.0);
        assert_eq!(tall.rows[0].height, 508.0);
    }

    #[test]
    fn percentage_width_nested_keeps_compat_basis_in_unshifted_story() {
        for measure in [measure_blocks, measure_blocks_without_table_compat_shift] {
            for algorithm in [None, Some("autofit"), Some("fixed")] {
                let nested = json!({
                    "kind": "table", "id": "nested", "compatibilityMode": 14,
                    "cellMarginLeft": 7.2, "cellMarginRight": 7.2,
                    "width": 5000, "widthType": "pct", "widthAlgorithm": algorithm,
                    "columnWidths": [100, 100], "rows": [{"id": "nested-row", "cells": [
                        {"id": "left", "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                         "padding": {"top": 0, "bottom": 0, "left": 7.2, "right": 0}},
                        {"id": "right", "blocks": [], "minContentWidth": 20, "maxContentWidth": 400,
                         "padding": {"top": 0, "bottom": 0, "left": 0, "right": 7.2}}
                    ]}]
                });
                let mut blocks = serde_json::from_value::<Vec<LayoutBlock>>(json!([{
                    "kind": "table", "id": "outer", "width": 8313, "widthType": "dxa",
                    "columnWidths": [554.2], "rows": [{"id": "outer-row", "cells": [{
                        "id": "outer-cell", "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                        "blocks": [nested]
                    }]}]
                }]))
                .unwrap();
                let measured = measure(&mut blocks, 554.2, &MeasurementConfig::default()).unwrap();
                let BlockExtent::Table(outer) = &measured[0] else {
                    panic!("outer table expected");
                };
                let BlockExtent::Table(nested) = &outer.rows[0].cells[0].blocks[0] else {
                    panic!("nested table expected");
                };
                assert!((outer.total_width - 554.2).abs() < 1e-6);
                assert!(
                    (nested.total_width - 568.6).abs() < 1e-6,
                    "{algorithm:?}: nested width {}, expected 568.6",
                    nested.total_width
                );
            }
        }
    }

    #[test]
    fn collapsed_borders_expand_minimum_and_auto_rows_but_not_exact_rows() {
        for (height, rule, expected) in [
            (Some(40.0), "atLeast", 42.0),
            (Some(40.0), "exact", 41.0),
            (None, "auto", 18.0),
        ] {
            let mut table: TableBlock = serde_json::from_value(json!({
                "kind":"table", "id":"table", "columnWidths":[100],
                "rows":[{"id":"row", "height":height, "heightRule":rule, "cells":[{
                    "id":"cell", "padding":{"top":0,"bottom":0,"left":0,"right":0},
                    "borders":{"top":{"width":1},"bottom":{"width":1}},
                    "blocks":[{"kind":"image","id":"image","src":"","width":10,"height":16}]
                }]}]
            }))
            .unwrap();
            let measured = measure_table(&mut table, 100.0, &MeasurementConfig::default()).unwrap();
            assert_eq!(measured.rows[0].height, expected);
            assert_eq!(measured.total_height, expected);
        }
    }

    #[test]
    fn outer_borders_expand_only_the_real_non_exact_outer_rows() {
        for (exact_rows, expected) in [
            ([false, false, false], [19.0, 18.0, 19.0]),
            ([true, false, false], [40.0, 18.0, 19.0]),
            ([false, true, false], [19.0, 40.0, 19.0]),
            ([false, false, true], [19.0, 18.0, 42.0]),
        ] {
            let rows: Vec<_> = exact_rows
                .into_iter()
                .enumerate()
                .map(|(index, exact)| {
                    json!({
                        "id": index, "height": if exact { Some(40) } else { None },
                        "heightRule": if exact { "exact" } else { "auto" },
                        "cells": [{
                            "id": index + 3,
                            "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                            "borders": {"top": {"width": 2}, "bottom": {"width": 2}},
                            "blocks": [{"kind": "image", "id": index + 6,
                                "src": "", "width": 10, "height": 16}]
                        }]
                    })
                })
                .collect();
            let mut table: TableBlock = serde_json::from_value(json!({
                "id": "table", "columnWidths": [100], "rows": rows
            }))
            .unwrap();
            let measured = measure_table(&mut table, 100.0, &MeasurementConfig::default()).unwrap();
            let heights: Vec<_> = measured.rows.iter().map(|row| row.height).collect();
            assert_eq!(heights, expected);
            assert_eq!(measured.total_height, expected.iter().sum::<f64>());
            let breaks = crate::table_row_break::build_table_row_break_info(&table, &measured);
            assert_eq!(
                breaks.row_tops,
                vec![
                    0.0,
                    expected[0],
                    expected[0] + expected[1],
                    measured.total_height
                ]
            );
            assert_eq!(
                crate::table_row_break::first_table_fragment_height(&table, &measured, &breaks),
                expected[0]
            );
        }
    }

    #[test]
    fn invisible_outer_borders_reserve_no_band() {
        let mut table: TableBlock = serde_json::from_value(json!({
            "id":"table", "columnWidths":[100],
            "rows":[{"id":"row", "height":40, "heightRule":"exact", "cells":[{
                "id":"cell", "padding":{"top":0,"bottom":0,"left":0,"right":0},
                "borders":{"top":{"width":6,"style":"nil"},"bottom":{"width":6,"style":"none"}},
                "blocks":[{"kind":"image","id":"image","src":"","width":10,"height":16}]
            }]}]
        }))
        .unwrap();
        let measured = measure_table(&mut table, 100.0, &MeasurementConfig::default()).unwrap();
        assert_eq!(measured.total_height, 40.0);
    }

    #[test]
    fn merged_cells_share_row_growth_without_changing_exact_rows() {
        for (heights, exact, expected) in [
            ([128.0, 160.0], [false, false, false], [16.0, 16.0, 128.0]),
            ([160.0, 128.0], [false, false, false], [16.0, 16.0, 128.0]),
            ([160.0, 160.0], [false, false, false], [16.0, 16.0, 128.0]),
            ([16.0, 32.0], [false, false, false], [16.0, 16.0, 16.0]),
            ([128.0, 160.0], [false, false, true], [16.0, 128.0, 16.0]),
            ([160.0, 128.0], [true, false, true], [16.0, 128.0, 16.0]),
            ([128.0, 160.0], [false, true, true], [128.0, 16.0, 16.0]),
            ([128.0, 160.0], [true, true, true], [16.0, 16.0, 16.0]),
        ] {
            let cell = |id: &str, height: f64, row_span: usize| {
                json!({
                    "id":id, "rowSpan":row_span,
                    "padding":{"top":0,"bottom":0,"left":0,"right":0},
                    "blocks":[{"kind":"image","id":id,"src":"","width":10,"height":height}]
                })
            };
            let rows: Vec<_> = exact
                .iter()
                .enumerate()
                .map(|(index, exact)| {
                    let mut cells = Vec::new();
                    if index == 0 {
                        cells.push(cell("left", heights[0], 3));
                        cells.push(cell("right", heights[1], 3));
                    }
                    cells.push(cell(&format!("marker{index}"), 16.0, 1));
                    json!({
                        "id":format!("row{index}"), "height":16,
                        "heightRule":if *exact { "exact" } else { "atLeast" }, "cells":cells
                    })
                })
                .collect();
            let mut table: TableBlock = serde_json::from_value(json!({
                "id":"table", "columnWidths":[100,100,100], "rows":rows
            }))
            .unwrap();
            let measured = measure_table(&mut table, 300.0, &MeasurementConfig::default()).unwrap();
            let actual: Vec<_> = measured.rows.iter().map(|row| row.height).collect();
            assert_eq!(actual, expected, "heights {heights:?}, exact {exact:?}");
            assert_eq!(measured.total_height, expected.iter().sum::<f64>());
        }
    }

    #[test]
    fn overlapping_merged_cells_use_growth_in_their_shared_rows() {
        let cell = |id: &str, height: f64, row_span: usize, column: usize| {
            json!({
                "id":id, "rowSpan":row_span, "gridStart":column,
                "padding":{"top":0,"bottom":0,"left":0,"right":0},
                "blocks":[{"kind":"image","id":id,"src":"","width":10,"height":height}]
            })
        };
        let mut table: TableBlock = serde_json::from_value(json!({
            "id":"table", "columnWidths":[100,100,100], "rows":[
                {"id":"row0", "cells":[cell("left", 80.0, 3, 0), cell("marker0", 16.0, 1, 2)]},
                {"id":"row1", "cells":[cell("right", 96.0, 3, 1), cell("marker1", 16.0, 1, 2)]},
                {"id":"row2", "cells":[cell("marker2", 16.0, 1, 2)]},
                {"id":"row3", "cells":[cell("marker3", 16.0, 1, 2)]}
            ]
        }))
        .unwrap();
        let measured = measure_table(&mut table, 300.0, &MeasurementConfig::default()).unwrap();
        let actual: Vec<_> = measured.rows.iter().map(|row| row.height).collect();
        assert_eq!(actual, [16.0, 16.0, 48.0, 32.0]);
        assert_eq!(measured.total_height, 112.0);
    }

    #[test]
    fn unequal_merged_spans_share_growth_in_either_column_order() {
        let cell = |id: &str, height: f64, row_span: usize, column: usize| {
            json!({
                "id":id, "rowSpan":row_span, "gridStart":column,
                "padding":{"top":0,"bottom":0,"left":0,"right":0},
                "blocks":[{"kind":"image","id":id,"src":"","width":10,"height":height}]
            })
        };
        for spans in [[(96.0, 3), (80.0, 2)], [(80.0, 2), (96.0, 3)]] {
            let mut table: TableBlock = serde_json::from_value(json!({
                "id":"table", "columnWidths":[100,100,100], "rows":[
                    {"id":"row0", "cantSplit":true, "cells":[
                        cell("left", spans[0].0, spans[0].1, 0),
                        cell("right", spans[1].0, spans[1].1, 1),
                        cell("marker0", 16.0, 1, 2)
                    ]},
                    {"id":"row1", "cantSplit":true, "cells":[cell("marker1", 16.0, 1, 2)]},
                    {"id":"row2", "cantSplit":true, "cells":[cell("marker2", 16.0, 1, 2)]}
                ]
            }))
            .unwrap();
            let measured = measure_table(&mut table, 300.0, &MeasurementConfig::default()).unwrap();
            let actual: Vec<_> = measured.rows.iter().map(|row| row.height).collect();
            assert_eq!(actual, [16.0, 64.0, 16.0], "spans {spans:?}");
            assert_eq!(measured.total_height, 96.0);
            let mut input = crate::types::Input {
                measured: vec![crate::types::MeasuredBlock {
                    block: LayoutBlock::Table(table),
                    measure: BlockExtent::Table(measured),
                }],
                options: serde_json::from_value(json!({"pageSize":{"w":300,"h":120},
                    "margins":{"top":0,"bottom":0,"left":0,"right":0}}))
                .unwrap(),
            };
            let layout = crate::compute_layout_input(&mut input).unwrap();
            assert_eq!(layout.pages.len(), 1, "spans {spans:?}");
        }
    }

    #[test]
    fn equal_rows_account_for_merges_starting_above_the_selection() {
        let padded = |id: &str, top: usize, bottom: usize| {
            json!({
                "id":id, "padding":{"top":top,"bottom":bottom,"left":0,"right":0},"blocks":[]
            })
        };
        let mut table: TableBlock = serde_json::from_value(json!({
            "id":"table", "columnWidths":[100,100,100],
            "rows":[
                {"id":0,"cells":[{"id":"merge","rowSpan":2,"blocks":[]}]},
                {"id":1,"heightRule":"auto","height":40,"cells":[padded("a",10,0),padded("b",0,10)]},
                {"id":2,"heightRule":"auto","height":40,"cells":[padded("c",10,0),padded("d",0,10)]}
            ]
        })).unwrap();
        let mut extent = measure_table(&mut table, 300.0, &MeasurementConfig::default()).unwrap();
        extent.rows[1].height = 100.0;
        let equal = equal_row_heights(&table, &extent, 1, 2, false);
        assert_eq!(equal[0].height, Some(90.0));
        assert_eq!(equal[1].height, Some(80.0));
    }

    #[test]
    fn minimum_row_height_reserves_cell_margins_outside_the_content_minimum() {
        for (minimum, content, expected) in [(40, 16, 57.0), (80, 16, 97.0), (40, 60, 77.0)] {
            let mut table: TableBlock = serde_json::from_value(json!({
                "id":"table", "columnWidths":[100],
                "rows":[{"id":"row", "height":minimum, "heightRule":"atLeast", "cells":[{
                    "id":"cell", "padding":{"top":5,"bottom":10,"left":0,"right":0},
                    "borders":{"top":{"width":1},"bottom":{"width":1}},
                    "blocks":[{"kind":"image","id":"image","src":"","width":10,"height":content}]
                }]}]
            }))
            .unwrap();
            let measured = measure_table(&mut table, 100.0, &MeasurementConfig::default()).unwrap();
            assert_eq!(measured.rows[0].height, expected);
            assert_eq!(measured.rows[0].cells[0].height, content as f64 + 15.0);
        }
    }

    const CELL_PARAGRAPH_SPACE: f64 = 2.4 * 4.0 / 3.0;

    fn cell_spacing_table(
        styles: &[&str],
        contextual_spacing: bool,
        allow_space_of_same_style_in_table: bool,
        before: f64,
        after: f64,
    ) -> TableBlock {
        let blocks: Vec<_> = styles
            .iter()
            .enumerate()
            .map(|(index, &style)| {
                json!({
                    "kind": "paragraph", "id": index,
                    "runs": [{"kind": "text", "text": "Cell text"}],
                    "attrs": {
                        "styleId": (index != 0).then_some(style),
                        "effectiveStyleId": style,
                        "contextualSpacing": contextual_spacing && !allow_space_of_same_style_in_table,
                        "spacing": {"before": before, "after": after}
                    }
                })
            })
            .collect();
        serde_json::from_value(json!({
            "id": "table", "columnWidths": [200],
            "rows": [{"id": "row", "cells": [{
                "id": "cell", "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                "blocks": blocks
            }]}]
        }))
        .unwrap()
    }

    fn assert_cell_row_spacing(row: &TableRowExtent, spacing: f64) {
        let cell = &row.cells[0];
        let line_height: f64 = cell
            .blocks
            .iter()
            .map(|block| {
                let BlockExtent::Paragraph(paragraph) = block else {
                    panic!("expected a cell paragraph");
                };
                assert_eq!(paragraph.lines.len(), 1);
                paragraph.lines[0].line_height
            })
            .sum();
        let expected = line_height + spacing;
        assert!(
            (cell.height - expected).abs() < 1e-4,
            "{} != {expected}",
            cell.height
        );
        assert_eq!(row.height, cell.height);
    }

    fn measure_contextual_cell(
        styles: &[&str],
        allow_space_of_same_style_in_table: bool,
    ) -> TableExtent {
        let mut table = cell_spacing_table(
            styles,
            true,
            allow_space_of_same_style_in_table,
            CELL_PARAGRAPH_SPACE,
            CELL_PARAGRAPH_SPACE,
        );
        measure_table(&mut table, 200.0, &MeasurementConfig::default()).unwrap()
    }

    #[test]
    fn same_effective_style_collapses_cell_paragraph_gaps() {
        let measured = measure_contextual_cell(&["Normal"; 3], false);
        assert_cell_row_spacing(&measured.rows[0], 2.0 * CELL_PARAGRAPH_SPACE);
    }

    #[test]
    fn allow_space_of_same_style_in_table_keeps_cell_paragraph_gaps() {
        let styles = ["Normal"; 3];
        let enabled = measure_contextual_cell(&styles, true);
        assert_cell_row_spacing(&enabled.rows[0], 4.0 * CELL_PARAGRAPH_SPACE);
        let default = measure_contextual_cell(&styles, false);
        let added = enabled.rows[0].height - default.rows[0].height;
        assert!((added - 2.0 * CELL_PARAGRAPH_SPACE).abs() < 1e-4);
    }

    #[test]
    fn mixed_styles_keep_cell_paragraph_gaps() {
        let mixed = measure_contextual_cell(&["Normal", "Other", "Normal"], false);
        assert_cell_row_spacing(&mixed.rows[0], 4.0 * CELL_PARAGRAPH_SPACE);
        let same = measure_contextual_cell(&["Normal"; 3], false);
        let added = mixed.rows[0].height - same.rows[0].height;
        assert!((added - 2.0 * CELL_PARAGRAPH_SPACE).abs() < 1e-4);
    }

    #[test]
    fn single_cell_paragraph_keeps_spacing_at_both_edges() {
        let single = measure_contextual_cell(&["Normal"], false);
        assert_cell_row_spacing(&single.rows[0], 2.0 * CELL_PARAGRAPH_SPACE);
        let pair = measure_contextual_cell(&["Normal"; 2], false);
        let BlockExtent::Paragraph(added) = &pair.rows[0].cells[0].blocks[1] else {
            panic!("expected a cell paragraph");
        };
        let added_height = pair.rows[0].height - single.rows[0].height;
        assert!((added_height - added.lines[0].line_height).abs() < 1e-4);
    }

    fn exact_line_cell(styles: &[&str], before: f64, after: f64) -> TableBlock {
        let mut table = cell_spacing_table(styles, true, false, before, after);
        for block in &mut table.rows[0].cells[0].blocks {
            let LayoutBlock::Paragraph(paragraph) = block else {
                panic!("expected a cell paragraph");
            };
            let spacing = paragraph.attrs.as_mut().unwrap().spacing.as_mut().unwrap();
            spacing.line = Some(16.0);
            spacing.line_rule = Some("exact".to_owned());
        }
        table
    }

    #[test]
    fn zero_height_cell_paragraph_keeps_adjacent_gaps_in_measurement() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let mut table = exact_line_cell(&["Normal"; 3], 12.0, 12.0);
        let LayoutBlock::Paragraph(empty) = &mut table.rows[0].cells[0].blocks[1] else {
            panic!("expected a cell paragraph");
        };
        empty.runs.clear();
        empty
            .attrs
            .as_mut()
            .unwrap()
            .suppress_empty_paragraph_height = Some(true);

        let measure = measure_table(&mut table, 200.0, &cache_measurement_config()).unwrap();
        let row = &measure.rows[0];
        let BlockExtent::Paragraph(empty) = &row.cells[0].blocks[1] else {
            panic!("expected a cell paragraph extent");
        };
        assert_eq!(empty.total_height, 0.0);
        assert_cell_row_spacing(row, 24.0);
    }

    #[test]
    fn short_image_measurement_keeps_adjacent_gaps_in_measurement() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let mut table = exact_line_cell(&["Normal"; 3], 16.0, 16.0);
        let blocks = &mut table.rows[0].cells[0].blocks;
        let LayoutBlock::Paragraph(picture) = &mut blocks[1] else {
            panic!("expected a cell paragraph");
        };
        picture.runs = serde_json::from_value(json!([
            {"kind": "image", "src": "", "width": 1, "height": 1}
        ]))
        .unwrap();

        let measure = measure_table(&mut table, 200.0, &cache_measurement_config()).unwrap();
        let blocks = &mut table.rows[0].cells[0].blocks;
        let row = &measure.rows[0];
        let cell = &row.cells[0];
        let BlockExtent::Paragraph(picture) = &cell.blocks[1] else {
            panic!("expected a cell paragraph extent");
        };
        assert_eq!(picture.lines[0].line_height, 16.0);
        crate::paragraph_spacing::apply_contextual_spacing_blocks(blocks);
        let placed = crate::cell_layout::layout_cell_content(Some(blocks), Some(&cell.blocks), 0.0);
        assert_eq!(placed.content_height, 80.0);
        assert_eq!(row.height, 97.0);
    }

    fn assert_cell_keeps_all_paragraph_gaps(
        paragraphs: &[(serde_json::Value, f64, f64)],
        measured_height: f64,
        placed_height: f64,
    ) {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let mut table = exact_line_cell(&vec!["Normal"; paragraphs.len()], 0.0, 0.0);
        let blocks = &mut table.rows[0].cells[0].blocks;
        for (block, (runs, before, after)) in blocks.iter_mut().zip(paragraphs) {
            let LayoutBlock::Paragraph(paragraph) = block else {
                panic!("expected a cell paragraph");
            };
            paragraph.runs = serde_json::from_value(runs.clone()).unwrap();
            let attrs = paragraph.attrs.as_mut().unwrap();
            attrs.suppress_empty_paragraph_height = paragraph.runs.is_empty().then_some(true);
            let spacing = attrs.spacing.as_mut().unwrap();
            spacing.before = Some(*before);
            spacing.after = Some(*after);
        }

        let measured = measure_table(&mut table, 200.0, &cache_measurement_config()).unwrap();
        let cell = &measured.rows[0].cells[0];
        let blocks = &mut table.rows[0].cells[0].blocks;
        crate::paragraph_spacing::apply_contextual_spacing_blocks(blocks);
        let placed = crate::cell_layout::layout_cell_content(Some(blocks), Some(&cell.blocks), 0.0);
        assert_eq!(cell.height, measured_height);
        assert_eq!(placed.content_height, placed_height);
        assert!(cell.height >= placed.content_height);
    }

    #[test]
    fn cell_with_leading_zero_height_paragraph_keeps_all_gaps() {
        assert_cell_keeps_all_paragraph_gaps(
            &[
                (json!([]), 12.0, 12.0),
                (json!([{"kind": "text", "text": "A"}]), 12.0, 12.0),
                (json!([{"kind": "text", "text": "B"}]), 12.0, 0.0),
            ],
            44.0,
            44.0,
        );
    }

    #[test]
    fn cell_with_consecutive_zero_height_paragraphs_keeps_all_gaps() {
        let text = json!([{"kind": "text", "text": "A"}]);
        assert_cell_keeps_all_paragraph_gaps(
            &[
                (text.clone(), 0.0, 5.0),
                (json!([]), 5.0, 5.0),
                (json!([]), 5.0, 5.0),
                (text.clone(), 5.0, 5.0),
                (text, 5.0, 0.0),
            ],
            48.0,
            48.0,
        );
    }

    #[test]
    fn cell_with_leading_short_inline_image_keeps_all_gaps() {
        let text = json!([{"kind": "text", "text": "A"}]);
        let image = json!([{"kind": "image", "src": "", "width": 1, "height": 1}]);
        assert_cell_keeps_all_paragraph_gaps(
            &[
                (image, 0.0, 10.0),
                (text.clone(), 10.0, 10.0),
                (text, 10.0, 0.0),
            ],
            53.0,
            48.0,
        );
    }

    #[test]
    fn cell_with_interior_short_inline_image_keeps_all_gaps() {
        let text = json!([{"kind": "text", "text": "A"}]);
        let image = json!([{"kind": "image", "src": "", "width": 1, "height": 1}]);
        assert_cell_keeps_all_paragraph_gaps(
            &[
                (text.clone(), 0.0, 5.0),
                (image, 5.0, 5.0),
                (text.clone(), 5.0, 5.0),
                (text, 5.0, 0.0),
            ],
            64.0,
            64.0,
        );
    }

    #[test]
    fn empty_paragraph_before_inline_table_keeps_measured_after_spacing() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let mut table = exact_line_cell(&["Normal"], 0.0, 12.0);
        let blocks = &mut table.rows[0].cells[0].blocks;
        let LayoutBlock::Paragraph(empty) = &mut blocks[0] else {
            panic!("expected a cell paragraph");
        };
        empty.runs.clear();
        blocks.push(LayoutBlock::Table(exact_line_cell(&["Normal"], 0.0, 0.0)));

        let measure = measure_table(&mut table, 200.0, &cache_measurement_config()).unwrap();
        let blocks = &mut table.rows[0].cells[0].blocks;
        let cell = &measure.rows[0].cells[0];
        crate::paragraph_spacing::apply_contextual_spacing_blocks(blocks);
        let placed = crate::cell_layout::layout_cell_content(Some(blocks), Some(&cell.blocks), 0.0);
        assert_eq!(placed.content_height, 32.0);
        assert_eq!(cell.height, 44.0);
    }

    fn contextual_cell_with_floating_table() -> TableBlock {
        let mut table = exact_line_cell(&["Normal"; 2], 0.0, 0.0);
        let blocks = &mut table.rows[0].cells[0].blocks;
        let LayoutBlock::Paragraph(first) = &mut blocks[0] else {
            panic!("expected a cell paragraph");
        };
        first
            .attrs
            .as_mut()
            .unwrap()
            .spacing
            .as_mut()
            .unwrap()
            .after = Some(16.0);
        let floating: LayoutBlock = serde_json::from_value(json!({
            "kind": "table", "id": "float", "columnWidths": [200], "layoutMode": "fixed",
            "floating": {"horzAnchor": "text", "vertAnchor": "text", "tblpX": 0, "tblpY": 20},
            "rows": [{"id": "float-row", "height": 40, "heightRule": "exact", "cells": []}]
        }))
        .unwrap();
        blocks.insert(0, floating);
        table
    }

    #[test]
    fn cells_with_floating_tables_keep_the_gap_used_for_float_probes() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let mut table = contextual_cell_with_floating_table();
        let measure = measure_table(&mut table, 200.0, &config).unwrap();
        assert_eq!(measure.rows[0].height, 76.0);
    }

    #[test]
    fn contextual_placement_moves_a_line_above_its_float_clearance() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let mut table = contextual_cell_with_floating_table();
        let measure = measure_table(&mut table, 200.0, &config).unwrap();
        let blocks = &mut table.rows[0].cells[0].blocks;
        let measures = &measure.rows[0].cells[0].blocks;
        let uncollapsed =
            crate::cell_layout::layout_cell_content(Some(blocks), Some(measures), 0.0);
        crate::paragraph_spacing::apply_contextual_spacing_blocks(blocks);
        let placed = crate::cell_layout::layout_cell_content(Some(blocks), Some(measures), 0.0);
        assert_eq!(uncollapsed.flat_bottoms[0], 60.0);
        assert_eq!(uncollapsed.line_tops[2], [60.0]);
        assert_eq!(placed.line_tops[2], [44.0]);
    }

    #[test]
    fn contextual_bulleted_list_collapses_cell_paragraph_gaps() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let mut table = cell_spacing_table(
            &["ListParagraph"; 3],
            true,
            false,
            CELL_PARAGRAPH_SPACE,
            CELL_PARAGRAPH_SPACE,
        );
        for block in &mut table.rows[0].cells[0].blocks {
            let LayoutBlock::Paragraph(paragraph) = block else {
                panic!("expected a cell paragraph");
            };
            let attrs = paragraph.attrs.as_mut().unwrap();
            attrs.num_pr = Some(crate::types::ListNumPr {
                num_id: Some(1.0),
                ilvl: Some(0.0),
            });
            attrs.list_marker = Some("•".to_owned());
            attrs.list_is_bullet = Some(true);
        }
        let measured = measure_table(&mut table, 200.0, &config).unwrap();
        assert_cell_row_spacing(&measured.rows[0], 2.0 * CELL_PARAGRAPH_SPACE);
    }

    #[test]
    fn measured_cell_height_matches_placed_paragraph_extent() {
        for contextual in [false, true] {
            for middle_style in ["Normal", "Other"] {
                for before in [0.0, CELL_PARAGRAPH_SPACE] {
                    for after in [0.0, CELL_PARAGRAPH_SPACE] {
                        for allow in [false, true] {
                            let mut table = cell_spacing_table(
                                &["Normal", middle_style, "Normal"],
                                contextual,
                                allow,
                                before,
                                after,
                            );
                            let measured =
                                measure_table(&mut table, 200.0, &MeasurementConfig::default())
                                    .unwrap();
                            let blocks = &mut table.rows[0].cells[0].blocks;
                            let cell = &measured.rows[0].cells[0];
                            crate::paragraph_spacing::apply_contextual_spacing_blocks(blocks);
                            let placed = crate::cell_layout::layout_cell_content(
                                Some(blocks),
                                Some(&cell.blocks),
                                0.0,
                            );
                            assert!(
                                (cell.height - placed.content_height).abs() < 1e-4,
                                "contextual={contextual}, middle style={middle_style}, \
                                 before={before}, after={after}, allow={allow}: {} != {}",
                                cell.height,
                                placed.content_height
                            );
                        }
                    }
                }
            }
        }
    }

    #[test]
    fn rotated_image_only_cells_use_the_visual_height() {
        for (rotation, expected) in [(None, 102.0), (Some(90), 52.0), (Some(270), 52.0)] {
            let bounds = rotation.map(|_| json!({"width":80,"height":30}));
            let mut table: TableBlock = serde_json::from_value(json!({
                "id":"table", "columnWidths":[100],
                "rows":[{"id":"row", "cells":[{
                    "id":"cell", "padding":{"top":5,"bottom":7,"left":0,"right":0},
                    "blocks":[{"kind":"paragraph","id":"paragraph",
                        "attrs":{"spacing":{"before":4,"after":6}},
                        "runs":[{"kind":"image","src":"","width":30,"height":80,
                            "rotationDeg":rotation,"rotationBounds":bounds}]}]
                }]}]
            }))
            .unwrap();
            let measured = measure_table(&mut table, 100.0, &MeasurementConfig::default()).unwrap();
            assert_eq!(measured.rows[0].height, expected);
            assert_eq!(measured.rows[0].cells[0].height, expected);
        }
    }

    #[test]
    fn tall_plain_spaces_in_table_cells_keep_the_tall_line_box() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let attrs = json!({"spacing":{"line":1.5,"lineUnit":"multiplier","lineRule":"auto"}});
        let mut table: TableBlock = serde_json::from_value(json!({
            "id":"table", "columnWidths":[100],
            "rows":[{"id":"row", "cells":[{
                "id":"cell", "padding":{"top":0,"bottom":0,"left":0,"right":0},
                "blocks":[
                    {"kind":"paragraph","id":"tall-text","attrs":attrs,
                        "runs":[{"kind":"text","text":"00","fontSize":20}]},
                    {"kind":"paragraph","id":"with-space","attrs":attrs,
                        "runs":[{"kind":"text","text":"0"},
                            {"kind":"text","text":" ","fontSize":20},
                            {"kind":"text","text":"0"}]}
                ]
            }]}]
        }))
        .unwrap();
        let body = &table.rows[0].cells[0].blocks[1];
        let LayoutBlock::Paragraph(paragraph) = body else {
            panic!("expected a paragraph");
        };
        let body_extent = measure_paragraph(paragraph, 100.0, &config).unwrap();
        let mut no_shift = [body.clone()];
        let no_shift_extents =
            measure_blocks_without_table_compat_shift(&mut no_shift, 100.0, &config).unwrap();
        let [BlockExtent::Paragraph(no_shift_extent)] = no_shift_extents.as_slice() else {
            panic!("expected a paragraph extent");
        };
        assert_eq!(no_shift_extent, &body_extent);
        let measured = measure_table(&mut table, 100.0, &config).unwrap();
        let row = &measured.rows[0];
        let [
            BlockExtent::Paragraph(tall_text),
            BlockExtent::Paragraph(with_space),
        ] = row.cells[0].blocks.as_slice()
        else {
            panic!("expected two paragraph extents");
        };
        assert_eq!(tall_text.lines.len(), 1);
        assert_eq!(with_space.lines.len(), 1);
        let tall = &tall_text.lines[0];
        let space = &with_space.lines[0];
        assert_eq!(space.line_height, tall.line_height);
        assert_eq!(space.ascent, tall.ascent);
        assert_eq!(space.descent, tall.descent);
        assert_eq!(row.height, tall.line_height * 2.0);
        assert!(body_extent.lines[0].line_height < space.line_height);
    }

    fn paragraph_with_tall_plain_space() -> Value {
        json!({
            "kind": "paragraph", "id": "with-space",
            "attrs": {"spacing": {"line": 1.5, "lineUnit": "multiplier", "lineRule": "auto"}},
            "runs": [
                {"kind": "text", "text": "0", "fontSize": 11},
                {"kind": "text", "text": " ", "fontSize": 20},
                {"kind": "text", "text": "0", "fontSize": 11}
            ]
        })
    }

    #[test]
    fn table_cell_text_boxes_and_shapes_keep_the_tall_space_line_box() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let paragraph = paragraph_with_tall_plain_space();
        let mut table: TableBlock = serde_json::from_value(json!({
            "id": "table", "columnWidths": [100],
            "rows": [{"id": "row", "cells": [{
                "id": "cell", "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                "blocks": [
                    paragraph,
                    {"kind": "textBox", "id": "box", "width": 100,
                        "margins": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                        "content": [paragraph]},
                    {"kind": "shape", "id": "shape", "shapeType": "rect",
                        "width": 100, "height": 60, "geometryPath": [], "children": [],
                        "innerText": [paragraph]}
                ]
            }]}]
        }))
        .unwrap();
        let measured = measure_table(&mut table, 100.0, &config).unwrap();
        let [
            BlockExtent::Paragraph(reference),
            BlockExtent::TextBox(text_box),
            BlockExtent::Shape(shape),
        ] = measured.rows[0].cells[0].blocks.as_slice()
        else {
            panic!("expected paragraph, text box, and shape extents");
        };
        let shape_text = &shape.inner_measures.as_ref().unwrap()[0];
        assert_eq!(text_box.height, reference.total_height);
        assert_eq!(shape_text.total_height, reference.total_height);
    }

    #[test]
    fn table_cell_inline_shapes_keep_the_tall_space_line_box_after_body_measurement() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let paragraph = paragraph_with_tall_plain_space();
        let mut body: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "outer",
            "runs": [{
                "kind": "image", "src": "", "width": 100, "height": 60,
                "inlineShape": {
                    "id": "shape", "shapeType": "rect", "width": 100, "height": 60,
                    "geometryPath": [], "children": [], "innerText": [paragraph]
                }
            }]
        }))
        .unwrap();
        let inline_text_height = |block: &LayoutBlock| {
            let LayoutBlock::Paragraph(paragraph) = block else {
                panic!("expected a paragraph");
            };
            let [Run::Image(image)] = paragraph.runs.as_slice() else {
                panic!("expected an inline shape");
            };
            let shape = image.inline_shape.as_ref().unwrap();
            shape.inner_measures.as_ref().unwrap()[0].total_height
        };
        measure_block(&mut body, 100.0, &config).unwrap();
        let body_height = inline_text_height(&body);
        let mut table: TableBlock = serde_json::from_value(json!({
            "id": "table", "columnWidths": [100],
            "rows": [{"id": "row", "cells": [{
                "id": "cell", "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                "blocks": [paragraph]
            }]}]
        }))
        .unwrap();
        table.rows[0].cells[0].blocks.push(body);
        let measured = measure_table(&mut table, 100.0, &config).unwrap();
        let BlockExtent::Paragraph(reference) = &measured.rows[0].cells[0].blocks[0] else {
            panic!("expected a paragraph extent");
        };
        let inline_shape = &mut table.rows[0].cells[0].blocks[1];
        assert_eq!(inline_text_height(inline_shape), reference.total_height);
        assert!(body_height < reference.total_height);
        measure_block(inline_shape, 100.0, &config).unwrap();
        assert_eq!(inline_text_height(inline_shape), body_height);
    }

    #[test]
    fn inline_math_only_cells_keep_the_measured_paragraph_height() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        for (pitch, multiplier, height, depth) in
            [(Some(24.0), 0.5, 32.0, 10.0), (None, 1.0, 8.0, 2.0)]
        {
            let mut table: TableBlock = serde_json::from_value(json!({
                "id":"table", "columnWidths":[100],
                "rows":[{"id":"row", "cells":[{
                    "id":"cell", "padding":{"top":0,"bottom":0,"left":0,"right":0},
                    "blocks":[{"kind":"paragraph","id":"equation",
                        "attrs":{"docGridPitchPx":pitch,
                            "spacing":{"line":multiplier,"lineUnit":"multiplier","lineRule":"auto"}},
                        "runs":[{"kind":"image","src":"","width":30,"height":height,
                            "baselineDepth":depth,"inlineMath":{
                                "width":30,"ascent":height - depth,"depth":depth,"items":[]
                            }}]}]
                }]}]
            }))
            .unwrap();
            let measured = measure_table(&mut table, 100.0, &config).unwrap();
            let row = &measured.rows[0];
            let [BlockExtent::Paragraph(paragraph)] = row.cells[0].blocks.as_slice() else {
                panic!("expected one paragraph extent");
            };
            assert_eq!(paragraph.lines.len(), 1);
            if pitch.is_some() {
                assert_eq!(paragraph.total_height, 24.0);
            } else {
                assert!(paragraph.total_height > height);
            }
            assert_eq!(row.height, paragraph.total_height, "pitch {pitch:?}");
        }
    }

    #[test]
    fn grid_snapped_image_paragraph_reserves_room_for_the_following_cell_block() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let mut block: LayoutBlock = serde_json::from_value(json!({
            "kind":"table", "id":"table", "columnWidths":[100],
            "rows":[{"id":"row", "cells":[{
                "id":"cell", "padding":{"top":0,"bottom":0,"left":0,"right":0},
                "blocks":[
                    {"kind":"paragraph","id":"picture",
                        "attrs":{"spacing":{"line":1.5,"lineUnit":"multiplier"}},
                        "runs":[{"kind":"image","src":"","width":10,"height":20}]},
                    {"kind":"paragraph","id":"caption","runs":[{"kind":"text","text":"Caption"}]}
                ]
            }]}]
        }))
        .unwrap();
        crate::paragraph_spacing::resolve_doc_grid_pitch(&mut block, Some(24.0));
        let BlockExtent::Table(table) = measure_block(&mut block, 100.0, &config).unwrap() else {
            panic!("expected a table extent");
        };
        let row = &table.rows[0];
        let [
            BlockExtent::Paragraph(picture),
            BlockExtent::Paragraph(caption),
        ] = row.cells[0].blocks.as_slice()
        else {
            panic!("expected two paragraph extents");
        };
        assert_eq!(picture.lines[0].line_height, 36.0);
        assert_eq!(caption.lines[0].line_height, 24.0);
        let lines_height = picture
            .lines
            .iter()
            .chain(&caption.lines)
            .map(|line| line.line_height)
            .sum::<f64>();
        assert!(
            row.height >= lines_height,
            "{} < {lines_height}",
            row.height
        );
    }

    #[test]
    fn rotated_images_mixed_with_text_keep_the_measured_line_height() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind":"paragraph","id":"paragraph","runs":[
                {"kind":"text","text":"label"},
                {"kind":"image","src":"","width":30,"height":80,
                    "rotationDeg":270,"rotationBounds":{"width":80,"height":30}}
            ]
        }))
        .unwrap();
        let measure: BlockExtent = serde_json::from_value(json!({
            "kind":"paragraph","totalHeight":44,"lines":[{
                "headRun":0,"headChar":0,"tailRun":1,"tailChar":1,
                "width":90,"ascent":30,"descent":4,"lineHeight":44
            }]
        }))
        .unwrap();
        assert_eq!(table_cell_block_height(&block, &measure), 44.0);
    }

    #[test]
    fn measures_non_text_blocks_without_host_callbacks() {
        let mut blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {"kind": "image", "id": "i", "src": "x", "width": 10, "height": 20},
            {"kind": "chart", "id": "c", "chart": {}, "width": 30, "height": 40},
            {"kind": "pageBreak", "id": "b"}
        ]))
        .unwrap();

        let measured = measure_blocks(&mut blocks, 100.0, &MeasurementConfig::default()).unwrap();
        assert!(matches!(
            measured[0],
            BlockExtent::Image(ImageExtent {
                width: 10.0,
                height: 20.0
            })
        ));
        assert!(matches!(
            measured[1],
            BlockExtent::Chart(ChartExtent {
                width: 30.0,
                height: 40.0
            })
        ));
        assert!(matches!(measured[2], BlockExtent::PageBreak));
    }

    #[test]
    fn collects_nested_font_styles_and_script_fallbacks() {
        let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([{
            "kind": "table",
            "id": "t",
            "rows": [{
                "id": "r",
                "cells": [{
                    "id": "c",
                    "blocks": [{
                        "kind": "paragraph",
                        "id": "p",
                        "runs": [{
                            "kind": "text",
                            "text": "Latin 日本語かな",
                            "fontFamily": "Aptos",
                            "bold": true,
                            "fontSlots": {"eastAsia": "Yu Mincho"}
                        }]
                    }]
                }]
            }]
        }]))
        .unwrap();

        let requirements = collect_font_requirements(&blocks, "Calibri");
        let value = serde_json::to_value(requirements).unwrap();

        assert!(value.as_array().unwrap().iter().any(|requirement| {
            requirement["key"] == "aptos|1|0"
                && requirement["scripts"] == serde_json::json!(["cjk-jp"])
        }));
        assert!(value.as_array().unwrap().iter().any(|requirement| {
            requirement["key"] == "yu mincho|0|0"
                && requirement["scripts"] == serde_json::json!(["cjk-jp"])
        }));
    }

    #[test]
    fn inline_shape_measurements_invalidate_when_inputs_change() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let config = cache_measurement_config();
        let mut block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "outer", "runs": [{
                "kind": "image", "src": "", "width": 80, "height": 60,
                "inlineShape": {
                    "id": "box", "shapeType": "rect", "width": 80, "height": 60,
                    "geometryPath": [], "children": [], "innerText": [{
                        "id": "box-text", "runs": [{
                            "kind": "text", "text": "Words to wrap inside the text box. ".repeat(4)
                        }]
                    }]
                }
            }]
        }))
        .unwrap();
        measure_block(&mut block, 300.0, &config).unwrap();
        let measured = serde_json::to_value(&block).unwrap();
        let original = &measured["runs"][0]["inlineShape"]["innerMeasures"];
        assert!(
            original
                .as_array()
                .is_some_and(|measures| !measures.is_empty())
        );
        for change in [
            "width",
            "padding",
            "text",
            "spacing",
            "defaults",
            "remove text",
        ] {
            let mut warm = measured.clone();
            let shape = &mut warm["runs"][0]["inlineShape"];
            let mut config = config.clone();
            match change {
                "width" => shape["width"] = json!(40),
                "padding" => shape["textBodyProperties"] = json!({"margins": {"left": 30}}),
                "text" => shape["innerText"][0]["runs"][0]["text"] = json!("Short"),
                "spacing" => {
                    shape["innerText"][0]["attrs"] =
                        json!({"spacing": {"line": 40, "lineRule": "exact"}});
                }
                "defaults" => config.defaults["fontSize"] = json!(24),
                "remove text" => shape["innerText"] = json!([]),
                _ => unreachable!(),
            }
            let mut cold = warm.clone();
            cold["runs"][0]["inlineShape"]
                .as_object_mut()
                .unwrap()
                .remove("innerMeasures");
            let mut warm: LayoutBlock = serde_json::from_value(warm).unwrap();
            let mut cold: LayoutBlock = serde_json::from_value(cold).unwrap();
            let actual = measure_block(&mut warm, 300.0, &config).unwrap();
            let expected = measure_block(&mut cold, 300.0, &config).unwrap();
            assert_eq!(
                serde_json::to_value(&actual).unwrap(),
                serde_json::to_value(&expected).unwrap(),
                "{change}"
            );
            assert_eq!(warm, cold, "{change}");
            let updated = serde_json::to_value(&warm).unwrap();
            assert_ne!(
                &updated["runs"][0]["inlineShape"]["innerMeasures"], original,
                "{change}"
            );
        }
    }

    #[test]
    fn inline_shape_measurements_refresh_when_a_pending_font_arrives() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let mut config = cache_measurement_config();
        config
            .font_chains
            .insert("box font|0|0".to_owned(), vec![1]);
        let source: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "outer", "runs": [{
                "kind": "image", "src": "", "width": 80, "height": 60,
                "inlineShape": {
                    "id": "box", "shapeType": "rect", "width": 80, "height": 60,
                    "geometryPath": [], "children": [], "innerText": [{
                        "id": "box-text", "runs": [{
                            "kind": "text", "text": "Text inside the box",
                            "fontFamily": "Box Font"
                        }]
                    }]
                }
            }]
        }))
        .unwrap();
        let mut warm = source.clone();
        measure_block(&mut warm, 300.0, &config).unwrap();
        let original = serde_json::to_value(&warm).unwrap();
        assert_eq!(
            crate::register_measure_font_bytes(include_bytes!(
                "../../docx-raster/tests/assets/Carlito-Regular.ttf"
            ))
            .unwrap(),
            1
        );
        measure_block(&mut warm, 300.0, &config).unwrap();
        let mut cold = source;
        measure_block(&mut cold, 300.0, &config).unwrap();
        assert_eq!(warm, cold);
        let updated = serde_json::to_value(&warm).unwrap();
        assert_ne!(
            updated["runs"][0]["inlineShape"]["innerMeasures"],
            original["runs"][0]["inlineShape"]["innerMeasures"]
        );
    }

    #[test]
    fn anchored_charts_keep_main_table_cell_geometry() {
        for (wrap_type, behind_doc) in [
            ("none", false),
            ("none", true),
            ("topAndBottom", false),
            ("square", false),
            ("tight", false),
            ("through", false),
        ] {
            let mut cell_blocks = vec![json!({
                "kind": "chart", "id": "chart", "chart": {}, "width": 50, "height": 101,
                "position": {}, "wrapType": wrap_type, "behindDoc": behind_doc
            })];
            cell_blocks.extend((0..6).map(|index| {
                json!({
                    "kind": "paragraph", "id": index, "runs": [],
                    "attrs": {"spacing": {"line": 20, "lineRule": "exact"}}
                })
            }));
            let mut block: LayoutBlock = serde_json::from_value(json!({
                "kind": "table", "id": "table", "columnWidths": [200],
                "rows": [{"id": "row", "cells": [{
                    "id": "cell", "padding": {"top": 0, "bottom": 0, "left": 0, "right": 0},
                    "blocks": cell_blocks
                }]}]
            }))
            .unwrap();
            let extent = measure_block(&mut block, 200.0, &MeasurementConfig::default()).unwrap();
            let (LayoutBlock::Table(table), BlockExtent::Table(extent)) = (&block, &extent) else {
                panic!("table measure");
            };
            assert_eq!(extent.rows[0].height, 221.0, "{wrap_type}, {behind_doc}");
            assert_eq!(extent.rows[0].cells[0].height, 221.0);
            let breaks = crate::table_row_break::build_table_row_break_info(table, extent);
            assert_eq!(
                breaks.break_offsets[0].as_slice(),
                &[101.0, 121.0, 141.0, 161.0, 181.0, 201.0, 221.0],
                "{wrap_type}, behindDoc={behind_doc}"
            );
        }
    }

    #[test]
    fn collects_international_script_fallbacks() {
        for (script, text) in [
            ("thai", "ก"),
            ("lao", "ກ"),
            ("khmer", "ក"),
            ("myanmar", "က"),
            ("devanagari", "क"),
            ("bengali", "ক"),
            ("gurmukhi", "ਕ"),
            ("gujarati", "ક"),
            ("oriya", "କ"),
            ("tamil", "க"),
            ("telugu", "క"),
            ("kannada", "ಕ"),
            ("malayalam", "ക"),
            ("sinhala", "ක"),
            ("armenian", "Ա"),
            ("georgian", "ა"),
            ("ethiopic", "ሀ"),
            ("tibetan", "ཀ"),
            ("mongolian", "ᠠ"),
            ("syriac", "ܐ"),
            ("thaana", "ހ"),
            ("cherokee", "Ꭰ"),
            ("tifinagh", "ⴰ"),
        ] {
            let block: LayoutBlock = serde_json::from_value(json!({
                "kind": "paragraph", "id": "intl", "runs": [{
                    "kind": "text", "text": text, "fontFamily": "Arial"
                }]
            }))
            .unwrap();
            let LayoutBlock::Paragraph(paragraph) = block else {
                panic!("paragraph");
            };
            assert_eq!(paragraph_scripts(&paragraph), [script], "{text}");
        }
    }

    #[test]
    fn keeps_nearby_scripts_out_of_international_fallbacks() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "latin", "runs": [{
                "kind": "text", "text": "Latin Ελληνικά Кириллица", "fontFamily": "Arial"
            }]
        }))
        .unwrap();
        let LayoutBlock::Paragraph(paragraph) = block else {
            panic!("paragraph");
        };
        assert!(paragraph_scripts(&paragraph).is_empty());
    }

    #[test]
    fn collects_fonts_from_inline_shape_children_and_nested_carriers() {
        let nested = json!({
            "kind": "image", "src": "", "width": 100, "height": 40,
            "inlineShape": {
                "id": "nested", "shapeType": "rect", "width": 100, "height": 40,
                "geometryPath": [], "children": [],
                "innerText": [{"id": "nested-text", "runs": [{
                    "kind": "text", "text": "日本語かな", "fontFamily": "Nested Font",
                    "bold": true, "italic": true
                }]}]
            }
        });
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "outer", "runs": [{
                "kind": "image", "src": "", "width": 200, "height": 100,
                "inlineShape": {
                    "id": "box", "shapeType": "rect", "width": 200, "height": 100,
                    "geometryPath": [],
                    "innerText": [{"id": "box-text", "runs": [{
                        "kind": "text", "text": "Only in box", "fontFamily": "Box Font"
                    }]}],
                    "children": [{
                        "id": "child", "shapeType": "rect", "width": 100, "height": 40,
                        "geometryPath": [], "children": [],
                        "innerText": [{"id": "child-text", "runs": [nested]}]
                    }]
                }
            }]
        }))
        .unwrap();
        let mut ordinary = FontRequirementCollector::default();
        ordinary.collect([&block], "Calibri");
        let ordinary = ordinary.finish();
        assert!(ordinary.contains_key("box font|0|0"));
        let mut preview = FontRequirementCollector::default();
        preview.collect_preview([&block], "Calibri");
        let preview = preview.finish();
        for key in ["calibri|0|0", "nested font|0|0", "nested font|1|1"] {
            assert_eq!(ordinary[key].scripts, ["cjk-jp"]);
            assert_eq!(preview[key].scripts, ["cjk-jp", "cjk-sc"]);
        }
        let LayoutBlock::Paragraph(paragraph) = &block else {
            panic!("paragraph");
        };
        let Run::Image(image) = &paragraph.runs[0] else {
            panic!("inline shape");
        };
        let mut shape = image.inline_shape.as_deref().unwrap().clone();
        let child = &mut shape.children[0];
        let Run::Image(mut nested) = child.inner_text.as_mut().unwrap()[0].runs.remove(0) else {
            panic!("nested inline shape");
        };
        child.children.push(*nested.inline_shape.take().unwrap());
        let standalone = LayoutBlock::Shape(shape);
        let mut standalone_ordinary = FontRequirementCollector::default();
        standalone_ordinary.collect([&standalone], "Calibri");
        let mut standalone_preview = FontRequirementCollector::default();
        standalone_preview.collect_preview([&standalone], "Calibri");
        assert_eq!(
            serde_json::to_value(ordinary).unwrap(),
            serde_json::to_value(standalone_ordinary.finish()).unwrap()
        );
        assert_eq!(
            serde_json::to_value(preview).unwrap(),
            serde_json::to_value(standalone_preview.finish()).unwrap()
        );
    }

    #[test]
    fn collects_the_styles_chart_text_can_paint_with() {
        let chart = json!({
            "chartType": "column",
            "title": "سلام",
            "text": {"font": "Georgia"},
            "legend": {"text": {"font": "\"Segoe UI\", sans-serif", "italic": true}},
            "series": [{"name": "North"}]
        });
        let inline = json!({
            "kind": "image", "src": "", "width": 100, "height": 40,
            "inlineChart": {
                "kind": "chart", "id": "c", "width": 100, "height": 40,
                "chart": {"text": {"font": "Inline Font"}}
            }
        });
        let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {"kind": "chart", "id": "b", "width": 100, "height": 40, "chart": chart},
            {"kind": "paragraph", "id": "p", "runs": [inline]}
        ]))
        .unwrap();
        for preview in [false, true] {
            let mut collector = FontRequirementCollector::default();
            if preview {
                collector.collect_preview(&blocks, "Calibri");
            } else {
                collector.collect(&blocks, "Calibri");
            }
            let requirements = collector.finish();
            for key in [
                "calibri|0|0",
                "calibri|1|0",
                "calibri|1|1",
                "georgia|1|0",
                "segoe ui|0|1",
                "inline font|1|0",
            ] {
                assert!(requirements.contains_key(key), "{key}");
            }
            assert!(
                requirements["georgia|0|0"]
                    .scripts
                    .contains(&"arabic".to_owned())
            );
        }
        let measured = collect_measured_font_requirements(&blocks, "Calibri");
        assert!(measured.iter().all(|r| r.key.starts_with("calibri|0|0")));
    }

    #[test]
    fn collects_the_family_a_compound_name_paints_under() {
        let keys = font_requirement_keys(
            json!({"kind": "text", "text": "A", "fontFamily": "Book,Italic", "bold": true}),
        );
        assert!(keys.contains(&"book,italic|1|0".to_owned()));
        assert!(keys.contains(&"book|1|0".to_owned()));
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "runs": [
                {"kind": "text", "text": "A", "fontFamily": "Book,Italic"}
            ]
        }))
        .unwrap();
        let measured = collect_measured_font_requirements([&block], "Calibri");
        assert!(measured.iter().any(|r| r.key == "book,italic|0|0"));
        assert!(measured.iter().all(|r| r.key != "book|0|0"));
    }

    #[test]
    fn chart_fonts_stop_at_the_family_limit_and_skip_unpainted_points() {
        let fonts: Vec<Value> = (0..1_100)
            .map(|index| json!({"text": {"font": format!("Font {index}")}}))
            .collect();
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "chart", "id": "b", "width": 100, "height": 40,
            "chart": {
                "axisList": fonts,
                "series": [{"dataLabels": {"points": [{
                    "labels": {"text": {"font": "Point Font", "italic": true}}
                }]}}]
            }
        }))
        .unwrap();
        let requirements = collect_font_requirements([&block], "Calibri");
        assert_eq!(requirements.len(), MAX_CHART_FONT_FAMILIES * 2);
        assert!(requirements.iter().all(|r| !r.italic));
        assert!(requirements.iter().any(|r| r.key == "calibri|1|0"));
    }

    #[test]
    fn gathering_into_a_map_adds_the_family_a_compound_name_paints_under() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "runs": [{
                "kind": "text", "text": "A", "fontFamily": "Book,Italic"
            }]
        }))
        .unwrap();
        let mut gathered = BTreeMap::new();
        collect_font_requirements_into([&block], "Calibri", &mut gathered);
        assert!(gathered.contains_key("book,italic|0|0"));
        assert!(gathered["book|0|0"].characters.iter().any(|ch| ch == 'A'));
        let mut preview = BTreeMap::new();
        collect_preview_font_requirements_into([&block], "Calibri", &mut preview);
        assert!(preview.contains_key("book|0|0"));
    }

    #[test]
    fn a_compound_name_and_the_one_it_is_painted_under_have_no_alternates() {
        let alternates = |families: &[&str], table: &[(&str, &str)]| {
            let runs: Vec<_> = families
                .iter()
                .map(|family| json!({"kind": "text", "text": "Silver", "fontFamily": family}))
                .collect();
            let block: LayoutBlock =
                serde_json::from_value(json!({"kind": "paragraph", "id": "p", "runs": runs}))
                    .unwrap();
            let table: BTreeMap<String, Vec<String>> = table
                .iter()
                .map(|(family, names)| (family.to_lowercase(), vec![(*names).to_owned()]))
                .collect();
            let mut collector = FontRequirementCollector::default();
            collector.collect([&block], "Calibri");
            collector
                .finish_with_alternates(Some(&table))
                .into_iter()
                .filter(|(_, requirement)| !requirement.alternates.is_empty())
                .map(|(key, requirement)| format!("{key} {}", requirement.alternates.join(",")))
                .collect::<Vec<_>>()
        };
        let none: [&str; 0] = [];
        let table = [
            ("Garden,Bold", "Orchard"),
            ("Garden", "Willow"),
            ("ABCDEE+Garden", "Orchard"),
        ];
        assert_eq!(alternates(&["Garden,Bold"], &table), none);
        assert_eq!(alternates(&["Garden,Bold", "Garden,Italic"], &table), none);
        assert_eq!(alternates(&["Garden,Bold", "Garden"], &table), none);
        assert_eq!(alternates(&["\"Garden\"", "Garden"], &table), none);
        assert_eq!(
            alternates(&["Aptos Narrow,Bold", "Aptos Narrow"], &table),
            none
        );
        assert_eq!(
            alternates(&["ABCDEE+Garden,Bold", "Garden", "Aptos Narrow"], &table),
            ["aptos narrow|0|0 Calibri", "garden|0|0 Willow"]
        );
    }

    #[test]
    fn repeated_gathering_does_not_alias_a_painted_family_again() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "runs": [{
                "kind": "text", "text": "A", "fontFamily": "\"Last, First\", serif"
            }]
        }))
        .unwrap();
        let mut gathered = BTreeMap::new();
        for _ in 0..2 {
            collect_font_requirements_into([&block], "Calibri", &mut gathered);
        }
        assert!(gathered.contains_key("last, first|0|0"));
        assert!(!gathered.contains_key("last|0|0"));
    }

    #[test]
    fn a_compound_name_merged_into_its_painted_family_keeps_the_documents_script_first() {
        let paragraph = |id: &str, family: &str, text: &str, language: &str| -> LayoutBlock {
            serde_json::from_value(json!({"kind": "paragraph", "id": id, "runs": [{
                "kind": "text", "text": text, "fontFamily": family,
                "language": {"eastAsia": language}
            }]}))
            .unwrap()
        };
        let japanese = paragraph("jp", "Book", "漢字", "ja-JP");
        let chinese = paragraph("zh", "Book,Italic", "汉字", "zh-CN");
        for order in [[&japanese, &chinese], [&chinese, &japanese]] {
            let mut collector = FontRequirementCollector::default();
            collector.prefer_east_asian_language(Some("zh-CN"));
            collector.collect(order, "Calibri");
            assert_eq!(collector.finish()["book|0|0"].scripts, ["cjk-sc", "cjk-jp"]);
        }
    }

    #[test]
    fn css_primary_family_matches_the_font_shorthand_rules() {
        assert_eq!(css_primary_family("Calibri, sans-serif"), "Calibri");
        assert_eq!(css_primary_family("\"Last, First\", serif"), "Last, First");
        assert_eq!(css_primary_family(" 'Aptos Display' "), "Aptos Display");
        assert_eq!(css_primary_family("Book,Italic"), "Book");
    }

    fn font_requirement_keys(run: Value) -> Vec<String> {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "runs": [run]
        }))
        .unwrap();
        collect_font_requirements([&block], "Calibri")
            .into_iter()
            .map(|requirement| requirement.key)
            .collect()
    }

    #[test]
    fn collects_list_marker_face_from_the_first_unnamed_text_run() {
        let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {
                "kind": "paragraph", "id": "list", "attrs": {
                    "listMarker": "1.", "listMarkerBold": true, "indent": {"hanging": 0}
                },
                "runs": [
                    {"kind": "text", "text": "First"},
                    {"kind": "text", "text": "Later", "fontFamily": "Aptos"}
                ]
            },
            {
                "kind": "paragraph", "id": "unused", "runs": [{
                    "kind": "text", "text": "Latin", "fontFamily": "Arial",
                    "boldCs": true, "fontSlots": {"cs": "Calibri"}
                }]
            }
        ]))
        .unwrap();
        let requirements = collect_font_requirements(&blocks, "Calibri");

        assert!(
            requirements
                .iter()
                .any(|requirement| requirement.key == "calibri|1|0")
        );
        let mut named = BTreeMap::new();
        collect_font_requirements_into(&blocks, "Calibri", &mut named);
        assert!(named.contains_key("aptos|1|0"));
    }

    #[test]
    fn preview_collects_hidden_literal_marker_characters_for_surviving_families() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "hidden-marker", "attrs": {
                "listMarker": "Ω", "listMarkerHidden": true, "listMarkerBold": true
            }, "runs": [
                {"kind": "text", "text": "First", "fontFamily": "First"},
                {"kind": "text", "text": "Second", "fontFamily": "Second"}
            ]
        }))
        .unwrap();
        let mut collector = FontRequirementCollector::default();
        assert!(collector.collect_preview([&block], "Default"));
        let requirements = collector.finish();
        for key in ["first|1|0", "second|1|0", "default|1|0"] {
            assert_eq!(requirements[key].characters.iter().collect::<String>(), "Ω");
        }
    }

    #[test]
    fn a_marker_requires_the_family_it_paints_with() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "attrs": {
                "listMarker": "7", "listMarkerItalic": true, "defaultFontFamily": "Aptos"
            }, "runs": [{"kind": "text", "text": "Body", "fontFamily": "Segoe UI"}]
        }))
        .unwrap();
        let mut collector = FontRequirementCollector::default();
        collector.collect([&block], "Default");
        let requirements = collector.finish();
        assert_eq!(
            requirements["aptos|0|1"]
                .characters
                .iter()
                .collect::<String>(),
            "7"
        );
    }

    #[test]
    fn preserves_script_order_from_unused_font_slots() {
        let blocks: Vec<LayoutBlock> = serde_json::from_value(json!([
            {
                "kind": "paragraph", "id": "jp", "runs": [{
                    "kind": "text", "text": "かな", "fontFamily": "Aptos",
                    "boldCs": true, "fontSlots": {"cs": "Arial"}
                }]
            },
            {
                "kind": "paragraph", "id": "sc", "runs": [{
                    "kind": "text", "text": "漢字", "fontFamily": "Arial"
                }]
            }
        ]))
        .unwrap();
        let mut split = FontRequirementCollector::default();
        for block in &blocks {
            split.collect([block], "Calibri");
        }
        for requirements in [
            collect_font_requirements(&blocks, "Calibri"),
            split.finish().into_values().collect(),
        ] {
            let keys: Vec<_> = requirements
                .iter()
                .map(|requirement| requirement.key.as_str())
                .collect();

            assert_eq!(keys, ["aptos|0|0", "arial|0|0", "calibri|0|0"]);
            assert_eq!(requirements[0].scripts, ["cjk-jp"]);
            assert_eq!(requirements[1].scripts, ["cjk-jp", "cjk-sc"]);
            assert_eq!(requirements[2].scripts, ["cjk-jp", "cjk-sc"]);
        }
    }

    #[test]
    fn east_asian_run_language_selects_han_faces() {
        let cases: [(&str, Option<&str>, &str, &[&str], &[&str]); 7] = [
            ("漢字", Some("ja-JP"), "Ja Font", &["cjk-jp"], &["cjk-jp"]),
            (
                "日本語かな",
                Some("ja-JP"),
                "Kana Font",
                &["cjk-jp"],
                &["cjk-jp"],
            ),
            (
                "日本語かな",
                None,
                "Plain Font",
                &["cjk-jp"],
                &["cjk-jp", "cjk-sc"],
            ),
            ("漢字", None, "Han Font", &["cjk-sc"], &["cjk-sc"]),
            ("繁體", Some("zh-TW"), "Tc Font", &["cjk-tc"], &["cjk-tc"]),
            ("漢字", Some("ko-KR"), "Kr Font", &["cjk-kr"], &["cjk-kr"]),
            ("漢字", Some("en-US"), "En Font", &["cjk-sc"], &["cjk-sc"]),
        ];
        let blocks: Vec<LayoutBlock> = cases
            .iter()
            .enumerate()
            .map(|(index, (text, language, family, _, _))| {
                let mut run = json!({"kind": "text", "text": text, "fontFamily": family});
                if let Some(language) = language {
                    run["language"] = json!({"latin": "en-US", "eastAsia": language});
                }
                serde_json::from_value(json!({
                    "kind": "paragraph", "id": format!("p{index}"), "runs": [run]
                }))
                .unwrap()
            })
            .collect();
        let mut ordinary = FontRequirementCollector::default();
        ordinary.collect(&blocks, "Calibri");
        let ordinary = ordinary.finish();
        let mut preview = FontRequirementCollector::default();
        preview.collect_preview(&blocks, "Calibri");
        let preview = preview.finish();
        for (_, _, family, expected, expected_preview) in cases {
            let key = format!("{}|0|0", family.to_lowercase());
            assert_eq!(ordinary[&key].scripts, expected, "{family}");
            assert_eq!(preview[&key].scripts, expected_preview, "{family} preview");
        }
    }

    #[test]
    fn keeps_named_script_order_for_a_face_an_unnamed_slot_reaches() {
        let blocks: Vec<LayoutBlock> = [
            ("かな", json!({"hAnsi": "Arial"})),
            ("漢字", json!({"cs": "Arial"})),
            ("かな", json!({"cs": "Arial"})),
        ]
        .into_iter()
        .enumerate()
        .map(|(index, (text, slots))| {
            serde_json::from_value(json!({
                "kind": "paragraph", "id": format!("p{index}"), "runs": [{
                    "kind": "text", "text": text, "complexScript": true,
                    "boldCs": true, "fontSlots": slots
                }]
            }))
            .unwrap()
        })
        .collect();
        let requirements = collect_font_requirements(&blocks, "Calibri");
        let arial_bold = requirements
            .iter()
            .find(|requirement| requirement.key == "arial|1|0")
            .unwrap();
        let mut split = BTreeMap::new();
        for block in &blocks {
            collect_font_requirements_into([block], "Calibri", &mut split);
        }

        assert_eq!(arial_bold.scripts, ["cjk-sc", "cjk-jp"]);
        assert_eq!(split["arial|1|0"].scripts, ["cjk-sc", "cjk-jp"]);
    }

    #[test]
    fn collects_east_asian_font_slots_only_for_east_asian_text() {
        for (text, expected) in [
            (
                "Latin",
                vec![
                    "aptos|0|0",
                    "arial|0|0",
                    "calibri|0|0",
                    "times new roman|0|0",
                ],
            ),
            (
                "漢字",
                vec![
                    "aptos|0|0",
                    "arial|0|0",
                    "calibri|0|0",
                    "simsun|0|0",
                    "times new roman|0|0",
                ],
            ),
        ] {
            let keys = font_requirement_keys(json!({
                "kind": "text", "text": text, "fontFamily": "Aptos",
                "fontSlots": {
                    "ascii": "Arial", "hAnsi": "Times New Roman",
                    "eastAsia": "SimSun", "cs": "Traditional Arabic"
                }
            }));
            assert_eq!(keys, expected, "{text}");
        }
    }

    #[test]
    fn collects_east_asian_font_slots_for_hinted_text() {
        for (hint, expected) in [
            (None, vec!["calibri|0|0"]),
            (Some("eastAsia"), vec!["calibri|0|0", "simsun|0|0"]),
        ] {
            let keys = font_requirement_keys(json!({
                "kind": "text", "text": "Latin \u{201c}",
                "fontSlots": {"eastAsia": "SimSun", "hint": hint}
            }));
            assert_eq!(keys, expected, "{hint:?}");
        }
    }

    #[test]
    fn collects_complex_script_font_slots_only_when_used() {
        for (complex_script, expected) in [
            (None, vec!["calibri|0|0", "calibri|1|0"]),
            (Some(false), vec!["calibri|0|0", "calibri|1|0"]),
            (
                Some(true),
                vec![
                    "calibri|0|0",
                    "calibri|1|0",
                    "traditional arabic|0|0",
                    "traditional arabic|0|1",
                ],
            ),
        ] {
            let keys = font_requirement_keys(json!({
                "kind": "text", "text": "Latin", "bold": true,
                "boldCs": false, "italicCs": true, "complexScript": complex_script,
                "fontSlots": {"eastAsia": "SimSun", "cs": "Traditional Arabic"}
            }));
            assert_eq!(keys, expected, "{complex_script:?}");
        }
    }

    #[test]
    fn collects_complex_script_face_without_a_cs_font_slot() {
        for (slots, default_family) in [
            (json!({"ascii": "Arial", "hAnsi": "Arial"}), "Calibri"),
            (Value::Null, "Arial"),
        ] {
            let block: LayoutBlock = serde_json::from_value(json!({
                "kind": "paragraph", "id": "p", "runs": [
                    {
                        "kind": "text", "text": "Latin", "boldCs": true,
                        "fontSlots": {"cs": "Arial", "ascii": "Arial", "hAnsi": "Arial"}
                    },
                    {
                        "kind": "text", "text": "Latin", "complexScript": true, "boldCs": true,
                        "fontSlots": slots
                    }
                ]
            }))
            .unwrap();
            let keys: Vec<_> = collect_font_requirements([&block], default_family)
                .into_iter()
                .map(|requirement| requirement.key)
                .filter(|key| key.starts_with("arial"))
                .collect();

            assert_eq!(keys, ["arial|0|0", "arial|1|0"], "{default_family}");
        }
    }

    #[test]
    fn collects_document_default_for_an_unnamed_text_slot() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "attrs": {"defaultFontFamily": "Arial"},
            "runs": [{
                "kind": "text", "text": "Latin", "fontSlots": {"cs": "Calibri"}
            }]
        }))
        .unwrap();
        let keys: Vec<_> = collect_font_requirements([&block], "Calibri")
            .into_iter()
            .map(|requirement| requirement.key)
            .collect();

        assert_eq!(keys, ["arial|0|0", "calibri|0|0"]);
    }

    #[test]
    fn a_tracked_paragraph_mark_leaves_the_font_requirements_alone() {
        let paragraphs = [
            json!({"runs": [{"kind": "text", "text": "Latin"}]}),
            json!({"runs": [{
                "kind": "text", "text": "日本語の文章",
                "fontSlots": {"eastAsia": "MS Mincho", "hint": "eastAsia"}
            }]}),
            json!({
                "attrs": {"defaultFontFamily": "Courier New"},
                "runs": [{"kind": "text", "text": "Latin"}]
            }),
        ];
        for (case, paragraph) in paragraphs.iter().enumerate() {
            let requirements = |mark: Option<&str>| {
                let mut value = paragraph.clone();
                value["kind"] = json!("paragraph");
                value["id"] = json!("p");
                if let Some(mark) = mark {
                    value["attrs"][mark] = json!({"revisionId": 1, "author": "Ada"});
                }
                let block: LayoutBlock = serde_json::from_value(value).unwrap();
                let all = collect_font_requirements([&block], "Arial");
                let measured = collect_measured_font_requirements([&block], "Arial");
                serde_json::to_value((all, measured)).unwrap()
            };
            let plain = requirements(None);

            for mark in ["pPrIns", "pPrDel"] {
                assert_eq!(requirements(Some(mark)), plain, "{case} {mark}");
            }
        }
    }

    #[test]
    fn tab_font_requirements_skip_script_slots() {
        for complex_script in [false, true] {
            let keys = font_requirement_keys(json!({
                "kind": "tab", "fontFamily": "Aptos", "bold": true,
                "complexScript": complex_script,
                "fontSlots": {
                    "ascii": "Arial", "hAnsi": "Times New Roman",
                    "eastAsia": "SimSun", "cs": "Traditional Arabic", "hint": "eastAsia"
                }
            }));
            let mut expected = vec![
                "aptos|1|0",
                "arial|1|0",
                "calibri|0|0",
                "times new roman|1|0",
            ];
            // Text typed after the tab inherits the run and measures with its cs slot.
            if complex_script {
                expected.push("traditional arabic|1|0");
            }
            assert_eq!(keys, expected, "{complex_script}");
        }
    }

    #[test]
    fn complex_script_tab_reaches_the_text_face_for_an_unnamed_cs_slot() {
        let keys = font_requirement_keys(json!({
            "kind": "tab", "boldCs": true, "complexScript": true,
            "fontSlots": {"ascii": "Arial", "hAnsi": "Courier New"}
        }));
        assert!(keys.contains(&"courier new|1|0".to_owned()), "{keys:?}");
    }

    #[test]
    fn collects_the_run_family_of_an_empty_text_run() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "attrs": {"defaultFontFamily": "Arial"},
            "runs": [
                {
                    "kind": "text", "text": "", "bold": true,
                    "fontSlots": {"hAnsi": "Aptos", "cs": "Calibri"}
                },
                {"kind": "text", "text": "Latin", "fontFamily": "Arial"}
            ]
        }))
        .unwrap();
        let keys: Vec<_> = collect_font_requirements([&block], "Calibri")
            .into_iter()
            .map(|requirement| requirement.key)
            .collect();

        assert!(keys.contains(&"calibri|1|0".to_owned()), "{keys:?}");
    }

    #[test]
    fn a_family_gathering_several_cjk_scripts_puts_the_documents_own_first() {
        let paragraph = |id: &str, text: &str, language: &str| -> LayoutBlock {
            serde_json::from_value(json!({"kind": "paragraph", "id": id, "runs": [{
                "kind": "text", "text": text, "fontFamily": "MS Mincho",
                "language": {"eastAsia": language}
            }]}))
            .unwrap()
        };
        let japanese = paragraph("jp", "漢字", "ja-JP");
        let chinese = paragraph("zh", "汉字", "zh-CN");
        for (document, expected) in [
            (Some("ja-JP"), ["cjk-jp", "cjk-sc"]),
            (Some("zh-CN"), ["cjk-sc", "cjk-jp"]),
            (Some("zh-Hans"), ["cjk-sc", "cjk-jp"]),
            (Some("en-US"), ["cjk-sc", "cjk-jp"]),
            (None, ["cjk-sc", "cjk-jp"]),
        ] {
            for order in [[&japanese, &chinese], [&chinese, &japanese]] {
                let mut collector = FontRequirementCollector::default();
                collector.prefer_east_asian_language(document);
                collector.collect(order, "Calibri");
                assert_eq!(
                    collector.finish()["ms mincho|0|0"].scripts,
                    expected,
                    "{document:?}"
                );
            }
        }
        let traditional = paragraph("tc", "漢字", "zh-TW");
        let korean = paragraph("kr", "漢字", "ko-KR");
        for (document, expected) in [
            ("zh-HK", ["cjk-tc", "cjk-jp", "cjk-kr"]),
            ("ko-KR", ["cjk-kr", "cjk-jp", "cjk-tc"]),
        ] {
            let mut collector = FontRequirementCollector::default();
            collector.prefer_east_asian_language(Some(document));
            collector.collect([&japanese, &korean, &traditional], "Calibri");
            assert_eq!(
                collector.finish()["ms mincho|0|0"].scripts,
                expected,
                "{document}"
            );
        }
    }

    #[test]
    fn collecting_into_a_map_keeps_scripts_of_an_existing_requirement() {
        let paragraph = |id: &str, text: &str, mut run: Value| -> LayoutBlock {
            run["kind"] = json!("text");
            run["text"] = json!(text);
            serde_json::from_value(json!({"kind": "paragraph", "id": id, "runs": [run]})).unwrap()
        };
        let han = paragraph("sc", "漢字", json!({"fontFamily": "Arial"}));
        let kana = paragraph(
            "jp",
            "かな",
            json!({"fontFamily": "Aptos", "fontSlots": {"cs": "Arial"}}),
        );
        for (order, expected) in [
            ([&han, &kana], ["cjk-sc", "cjk-jp"]),
            ([&kana, &han], ["cjk-jp", "cjk-sc"]),
        ] {
            let mut requirements = BTreeMap::new();
            for block in order {
                collect_font_requirements_into([block], "Calibri", &mut requirements);
            }
            assert_eq!(requirements["arial|0|0"].scripts, expected);
        }
    }

    #[test]
    fn collects_document_default_for_tab_runs_with_font_slots() {
        let block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "p", "attrs": {"defaultFontFamily": "Arial"},
            "runs": [{"kind": "tab", "fontSlots": {"cs": "Calibri"}}]
        }))
        .unwrap();
        let keys: Vec<_> = collect_font_requirements([&block], "Calibri")
            .into_iter()
            .map(|requirement| requirement.key)
            .collect();

        assert_eq!(keys, ["arial|0|0", "calibri|0|0"]);
    }

    #[test]
    fn field_font_requirements_skip_script_slots() {
        for fallback in [
            None,
            Some(""),
            Some("Latin"),
            Some("漢字"),
            Some("\u{201c}"),
        ] {
            let keys = font_requirement_keys(json!({
                "kind": "field", "fieldType": "PAGE", "fallback": fallback,
                "fontFamily": "Aptos", "italic": true, "complexScript": true,
                "fontSlots": {"eastAsia": "SimSun", "cs": "Traditional Arabic", "hint": "eastAsia"}
            }));
            // A complex-script run keeps its cs slot for text typed into it.
            assert_eq!(
                keys,
                ["aptos|0|1", "calibri|0|0", "traditional arabic|0|1"],
                "{fallback:?}"
            );
        }
    }

    #[test]
    fn implicit_uncovered_text_matches_no_provider_extents() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let font = crate::register_measure_font_bytes(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let mut config = MeasurementConfig {
            defaults: json!({"fontFamily": "Calibri", "fontSize": 12}),
            ..Default::default()
        };
        for family in ["Noto Sans Devanagari", "Calibri"] {
            let paragraph: ParagraphBlock = serde_json::from_value(json!({
                "id": "coverage",
                "runs": [{"kind": "text", "text": "हहहहहहहहहह", "fontFamily": family}]
            }))
            .unwrap();
            config.font_chains.clear();
            let main = measure_paragraph(&paragraph, 32.0, &config).unwrap();
            config
                .font_chains
                .insert(format!("{}|0|0", family.to_lowercase()), vec![font]);
            config
                .font_chains
                .insert("@betteroffice/fonts/coverage".to_owned(), vec![font]);
            let implicit = measure_paragraph(&paragraph, 32.0, &config).unwrap();
            assert_eq!(
                serde_json::to_value(implicit).unwrap(),
                serde_json::to_value(main).unwrap()
            );
        }
    }

    #[test]
    fn implicit_mixed_runs_paint_with_the_measured_letter_spacing() {
        let fonts = crate::MeasureFonts::default();
        let _scope = fonts.enter();
        let font = crate::register_measure_font_bytes(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let block = json!({
            "kind": "paragraph", "id": "tracked",
            "runs": [
                {"kind": "text", "text": "ABC", "fontFamily": "Calibri", "fontSize": 12, "letterSpacing": 3},
                {"kind": "text", "text": "हिन्दी", "fontFamily": "Calibri", "fontSize": 12}
            ]
        });
        let paragraph: ParagraphBlock = serde_json::from_value(block.clone()).unwrap();
        let mut config = MeasurementConfig {
            defaults: json!({"fontFamily": "Calibri", "fontSize": 12}),
            ..Default::default()
        };
        let main = measure_paragraph(&paragraph, 400.0, &config).unwrap();
        config
            .font_chains
            .insert("calibri|0|0".to_owned(), vec![font]);
        config
            .font_chains
            .insert("@betteroffice/fonts/coverage".to_owned(), vec![font]);
        let extent = measure_paragraph(&paragraph, 400.0, &config).unwrap();
        assert_eq!(
            serde_json::to_value(&extent).unwrap(),
            serde_json::to_value(&main).unwrap()
        );
        let paint = |chains| {
            let input = json!({
                "measured": [{"block": block, "measure": {"kind": "paragraph", "totalHeight": extent.total_height, "lines": extent.lines}}],
                "fontChains": chains,
                "options": {},
                "layout": {"pages": [{
                    "size": {"w": 600, "h": 800},
                    "margins": {"top": 50, "right": 50, "bottom": 50, "left": 50},
                    "number": 1,
                    "fragments": [{"kind": "paragraph", "blockId": "tracked", "x": 50, "y": 50,
                        "width": 400, "height": extent.total_height, "fromLine": 0, "toLine": extent.lines.len()}]
                }]}
            });
            serde_json::to_value(crate::build_display_list_value(&input.to_string()).unwrap())
                .unwrap()["pages"][0]["primitives"]
                .as_array()
                .unwrap()
                .iter()
                .filter(|primitive| matches!(primitive["kind"].as_str(), Some("text" | "glyphRun")))
                .cloned()
                .collect::<Vec<_>>()
        };
        let browser = paint(json!({}));
        let implicit = paint(serde_json::to_value(&config.font_chains).unwrap());
        assert_eq!(implicit, browser);
        assert_eq!(implicit.len(), 2);
        assert_eq!(implicit[0]["kind"], "text");
        assert_eq!(implicit[0]["letterSpacing"], 3);
        let latin_width = implicit[0]["width"].as_f64().unwrap();
        assert_eq!(latin_width, 57.0);
        assert_eq!(implicit[1]["x"].as_f64().unwrap(), 50.0 + latin_width);
        assert_eq!(
            latin_width + implicit[1]["width"].as_f64().unwrap(),
            extent.lines[0].width
        );
    }

    #[test]
    fn missing_font_chain_uses_synthetic_extent() {
        crate::clear_measure_fonts();
        let mut block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph",
            "id": "p",
            "runs": [{"kind": "text", "text": "abcd", "fontSize": 12}],
            "attrs": {"spacing": {"before": 2, "after": 3}}
        }))
        .unwrap();

        let BlockExtent::Paragraph(extent) =
            measure_block(&mut block, 100.0, &MeasurementConfig::default()).unwrap()
        else {
            panic!("paragraph expected");
        };

        assert_eq!(extent.lines[0].width, 64.0);
        assert_eq!(extent.lines[0].ascent, 12.8);
        assert_eq!(extent.lines[0].descent, 3.2);
        assert_eq!(extent.total_height, 23.4);
    }

    #[test]
    fn missing_fonts_wrap_every_scalar_with_utf16_ranges() {
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "p",
            "runs": [
                {"kind": "text", "text": "ab😀cd", "fontSize": 12},
                {"kind": "text", "text": "ef", "fontSize": 12},
                {"kind": "lineBreak"},
                {"kind": "text", "text": "gh", "fontSize": 12}
            ]
        }))
        .unwrap();
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        for font_chains in [
            BTreeMap::new(),
            BTreeMap::from([("unavailable|0|0".to_owned(), Vec::new())]),
        ] {
            let config = MeasurementConfig {
                font_chains,
                defaults: json!({"fontFamily": "unavailable", "fontSize": 12}),
                ..Default::default()
            };
            assert!(
                measure_typed_paragraph(&paragraph, 32.0, &config, Default::default()).is_none()
            );
            let extent = measure_paragraph(&paragraph, 32.0, &config).unwrap();
            let ranges: Vec<_> = extent
                .lines
                .iter()
                .map(|line| (line.head_run, line.head_char, line.tail_run, line.tail_char))
                .collect();
            assert_eq!(
                ranges,
                vec![
                    (0, 0, 0, 2),
                    (0, 2, 0, 5),
                    (0, 5, 1, 1),
                    (1, 1, 2, 0),
                    (3, 0, 3, 2),
                ]
            );
            assert!(extent.lines.iter().all(|line| line.width <= 32.0));
            assert!((extent.total_height - 92.0).abs() < 1e-9);
        }
    }

    #[test]
    fn fontless_wrapped_extents_cache_until_a_chain_is_populated() {
        for font_chains in [
            BTreeMap::new(),
            BTreeMap::from([("requested|0|0".to_owned(), Vec::new())]),
        ] {
            let fonts = crate::MeasureFonts::default();
            let _fonts = fonts.enter();
            let font = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
            assert_eq!(crate::register_measure_font_bytes(font).unwrap(), 0);
            let mut config = MeasurementConfig {
                font_chains,
                defaults: json!({"fontFamily": "Requested", "fontSize": 12}),
                ..Default::default()
            };
            let paragraph: ParagraphBlock = serde_json::from_value(json!({
                "id": "cached-fontless", "runs": [
                    {"kind": "text", "text": "abcd", "fontFamily": "Requested", "fontSize": 12}
                ]
            }))
            .unwrap();
            let (wrapped, dependencies) = FontChainDependencies::capture(|| {
                measure_paragraph(&paragraph, 32.0, &config).unwrap()
            });
            assert_eq!(wrapped.lines.len(), 2);
            assert!(dependencies.matches(FontChains::BTree(&config.font_chains)));
            assert!(matches!(
                extent_cache_lookup(&paragraph, 32.0, &config, Default::default()),
                ExtentLookup::Hit(_)
            ));
            let before = EXTENT_MEASURE_CALLS.with(|calls| calls.get());
            let repeat = measure_paragraph(&paragraph, 32.0, &config).unwrap();
            assert_eq!(EXTENT_MEASURE_CALLS.with(|calls| calls.get()), before);
            assert_eq!(
                serde_json::to_vec(&wrapped).unwrap(),
                serde_json::to_vec(&repeat).unwrap()
            );
            let identity = crate::measure_font_cache_identity(&config.font_chains);
            config
                .font_chains
                .insert("unrelated|0|0".to_owned(), vec![0]);
            assert!(dependencies.matches(FontChains::BTree(&config.font_chains)));
            assert_ne!(
                identity,
                crate::measure_font_cache_identity(&config.font_chains)
            );
            assert!(matches!(
                extent_cache_lookup(&paragraph, 32.0, &config, Default::default()),
                ExtentLookup::Miss(_)
            ));
            let configured = measure_paragraph(&paragraph, 32.0, &config).unwrap();
            assert_eq!(EXTENT_MEASURE_CALLS.with(|calls| calls.get()), before + 1);
            assert_eq!(configured.lines.len(), 1);
            assert_eq!(configured.lines[0].synthetic_fallback, Some(true));
            assert!(matches!(
                extent_cache_lookup(&paragraph, 32.0, &config, Default::default()),
                ExtentLookup::Hit(_)
            ));
            config.font_chains.insert("another|0|0".to_owned(), vec![0]);
            assert!(matches!(
                extent_cache_lookup(&paragraph, 32.0, &config, Default::default()),
                ExtentLookup::Hit(_)
            ));
        }
    }

    #[test]
    fn configured_fonts_keep_rejected_scale_extent_byte_identical() {
        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let config = cache_measurement_config();
        let paragraph: ParagraphBlock = serde_json::from_value(json!({
            "id": "rejected-scale",
            "runs": [{
                "kind": "text", "text": "abcd", "fontSize": 12, "horizontalScale": 0
            }],
            "attrs": {"spacing": {"before": 2, "after": 3}}
        }))
        .unwrap();
        assert!(measure_typed_paragraph(&paragraph, 32.0, &config, Default::default()).is_none());
        let expected = ParagraphExtent {
            lines: vec![TypesetRow {
                head_run: 0,
                head_char: 0,
                tail_run: 0,
                tail_char: 4,
                width: 64.0,
                ascent: 12.8,
                descent: 3.2,
                line_height: 18.4,
                synthetic_fallback: Some(true),
                ..TypesetRow::default()
            }],
            total_height: 23.4,
        };
        let fontless = MeasurementConfig {
            font_chains: BTreeMap::new(),
            ..config.clone()
        };
        for _ in 0..2 {
            let wrapped = measure_paragraph(&paragraph, 32.0, &fontless).unwrap();
            assert_eq!(wrapped.lines.len(), 2);
            let extent = measure_paragraph(&paragraph, 32.0, &config).unwrap();
            assert_eq!(
                serde_json::to_vec(&extent).unwrap(),
                serde_json::to_vec(&expected).unwrap()
            );
        }
    }

    fn wrapped_shape(wrap_text: Option<&str>, x: f64, width: f64) -> ShapeBlock {
        serde_json::from_value(json!({
            "id": "s",
            "shapeType": "rect",
            "geometryPath": [],
            "width": width,
            "height": 40.0,
            "children": [],
            "wrapType": "square",
            "wrapText": wrap_text,
            "wrapDistances": {"top": 0, "bottom": 0, "left": 12, "right": 12},
            "position": {
                "horizontal": {"relativeTo": "column", "posOffset": x},
                "vertical": {"relativeTo": "paragraph", "posOffset": 0}
            }
        }))
        .unwrap()
    }

    fn shape_zone(wrap_text: Option<&str>, x: f64, width: f64) -> FloatingZone {
        let mut zones = Vec::new();
        extract_shape_zone(
            &wrapped_shape(wrap_text, x, width),
            0,
            600.0,
            None,
            None,
            &mut zones,
        );
        zones.pop().expect("zone").zone
    }

    #[test]
    fn a_narrow_interior_both_sides_float_keeps_a_strip_on_each_side() {
        let zone = shape_zone(None, 300.0, 6.0);
        assert_eq!(
            zone.segments
                .iter()
                .map(|strip| (strip.left_offset, strip.available_width))
                .collect::<Vec<_>>(),
            vec![(0.0, 288.0), (318.0, 282.0)]
        );
        assert_eq!((zone.left_margin, zone.right_margin), (0.0, 0.0));
    }

    #[test]
    fn a_float_wider_than_the_side_it_would_cost_keeps_one_side() {
        let zone = shape_zone(None, 200.0, 220.0);
        assert!(zone.segments.is_empty());
        assert_eq!((zone.left_margin, zone.right_margin), (0.0, 412.0));
    }

    #[test]
    fn largest_and_one_sided_wraps_never_split_the_line() {
        for wrap_text in ["largest", "left", "right"] {
            assert!(
                shape_zone(Some(wrap_text), 300.0, 6.0).segments.is_empty(),
                "{wrap_text} must keep a single side"
            );
        }
    }
    /// A stale `w:gridCol` must not force a wrap: the heading in
    /// `oxi-en-administrative-04` fits one line in Word only because Word
    /// re-measures the `auto` column the declared grid left 5.84px short.
    #[test]
    fn a_stale_grid_column_widens_to_keep_its_heading_on_one_line() {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..Default::default()
        };
        let padding = json!({"top":0,"bottom":0,"left":1,"right":1});
        let cell = |text: &str, width: Value| {
            json!({"id":text,"padding":padding,"widthValue":width,"widthType":"dxa","blocks":[
                {"kind":"paragraph","id":text,"runs":[{"kind":"text","text":text}]}]})
        };
        let mut block: LayoutBlock = serde_json::from_value(json!({
            "kind":"table","id":"stale","columnWidths":[60,100],
            "rows":[{"id":"row","cells":[
                cell("Content sized column", json!(0)),
                cell("Priced", json!(1500)),
            ]}]
        }))
        .unwrap();
        let measure = measure_block(&mut block, 300.0, &config).unwrap();
        let BlockExtent::Table(extent) = &measure else {
            panic!()
        };
        let heading = &extent.rows[0].cells[0];
        let BlockExtent::Paragraph(paragraph) = &heading.blocks[0] else {
            panic!()
        };
        assert_eq!(paragraph.lines.len(), 1);
        assert!(heading.width > 60.0 && heading.width < 300.0);
        assert!((heading.width - (paragraph.lines[0].width + 2.0)).abs() < 0.01);
        assert_eq!(extent.rows[0].cells[1].width, 100.0);
    }

    fn word_cell(text: &str, span: usize) -> serde_json::Value {
        word_cell_paragraphs(&[text], span)
    }

    fn word_cell_paragraphs(texts: &[&str], span: usize) -> serde_json::Value {
        let blocks: Vec<_> = texts
            .iter()
            .map(|text| json!({"kind":"paragraph","id":text,"runs":[{"kind":"text","text":text}]}))
            .collect();
        json!({"id":texts.join("|"),"colSpan":span,"padding":{"top":0,"bottom":0,"left":1,"right":1},"blocks":blocks})
    }

    fn word_table_rows(
        layout: Option<&str>,
        rows: Vec<Vec<serde_json::Value>>,
    ) -> (TableExtent, ParagraphExtent) {
        word_table_row_objects(
            layout,
            rows.into_iter()
                .map(|cells| json!({"cells":cells}))
                .collect(),
        )
    }

    fn word_table_row_objects(
        layout: Option<&str>,
        rows: Vec<serde_json::Value>,
    ) -> (TableExtent, ParagraphExtent) {
        let font = crate::register_measure_font(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily":"Liberation Sans","fontSize":12}),
            ..Default::default()
        };
        let rows: Vec<_> = rows
            .into_iter()
            .enumerate()
            .map(|(index, mut row)| {
                row["id"] = json!(format!("row{index}"));
                row
            })
            .collect();
        let mut table = json!({
            "kind":"table","id":"words","columnWidths":[60,100,100],"width":3900,"widthType":"dxa",
            "rows":rows
        });
        if let Some(layout) = layout {
            table["layoutMode"] = json!(layout);
            table["widthAlgorithm"] = json!("legacy");
        }
        let mut block: LayoutBlock = serde_json::from_value(table).unwrap();
        let BlockExtent::Table(extent) = measure_block(&mut block, 300.0, &config).unwrap() else {
            panic!()
        };
        let BlockExtent::Paragraph(paragraph) = extent.rows[0].cells[0].blocks[0].clone() else {
            panic!()
        };
        (extent, paragraph)
    }

    fn word_table(layout: Option<&str>) -> (TableExtent, ParagraphExtent) {
        word_table_rows(
            layout,
            vec![vec![
                word_cell("0000000000", 1),
                word_cell("00 00", 1),
                word_cell("0 0", 1),
            ]],
        )
    }

    #[test]
    fn an_autofit_column_widens_to_its_longest_word_and_the_others_give_equal_shares() {
        let word = 10.0 * 1139.0 / 128.0 + 2.0;
        for layout in [None, Some("autofit")] {
            let (extent, paragraph) = word_table(layout);
            assert_eq!(paragraph.lines.len(), 1);
            assert!((extent.column_widths[0] - word).abs() < 1e-3);
            let share = (word - 60.0) / 2.0;
            assert!((extent.column_widths[1] - (100.0 - share)).abs() < 1e-3);
            assert!((extent.column_widths[2] - (100.0 - share)).abs() < 1e-3);
            assert!((extent.total_width - 260.0).abs() < 1e-6);
        }
    }

    #[test]
    fn a_fixed_layout_column_keeps_its_width_and_wraps_the_word() {
        let (extent, paragraph) = word_table(Some("fixed"));
        assert_eq!(extent.column_widths, vec![60.0, 100.0, 100.0]);
        assert_eq!(paragraph.lines.len(), 2);
    }

    #[test]
    fn a_table_line_after_a_date_hyphen_starts_at_a_word_break() {
        let cell = word_cell("1998-09-26", 1);
        let (extent, paragraph) = word_table_rows(
            Some("fixed"),
            vec![vec![cell.clone(), word_cell("a", 1), word_cell("b", 1)]],
        );
        assert_eq!(paragraph.lines.len(), 2);
        assert_eq!(paragraph.lines[1].head_char, "1998-".len());
        let cell = serde_json::from_value(cell).unwrap();
        assert!(!cell_breaks_inside_a_word(&cell, &extent.rows[0].cells[0]));
    }

    #[test]
    fn a_no_break_space_keeps_its_word_together_when_the_column_widens() {
        let word = 9.0 * 1139.0 / 128.0 + 569.0 / 128.0 + 2.0;
        let (extent, paragraph) = word_table_rows(
            None,
            vec![vec![
                word_cell("000000\u{00A0}000", 1),
                word_cell("00 00", 1),
                word_cell("0 0", 1),
            ]],
        );
        assert_eq!(paragraph.lines.len(), 1);
        assert!((extent.column_widths[0] - word).abs() < 1e-3);
    }

    #[test]
    fn columns_keep_their_widths_when_widening_would_break_a_word_in_a_spanning_cell() {
        let (extent, paragraph) = word_table_rows(
            None,
            vec![
                vec![
                    word_cell("0000000000", 1),
                    word_cell("00 00", 1),
                    word_cell("0 0", 1),
                ],
                vec![
                    word_cell("0", 1),
                    word_cell_paragraphs(
                        &["000000000000000000000000000000", "00000000000000000000"],
                        2,
                    ),
                ],
            ],
        );
        assert_eq!(extent.column_widths, vec![60.0, 100.0, 100.0]);
        assert_eq!(paragraph.lines.len(), 2);
        let BlockExtent::Paragraph(spanning) = &extent.rows[1].cells[1].blocks[1] else {
            panic!()
        };
        assert_eq!(spanning.lines.len(), 1);
    }

    #[test]
    fn a_rotated_cell_keeps_its_column_while_another_widens_to_its_longest_word() {
        let word = 10.0 * 1139.0 / 128.0 + 2.0;
        let mut rotated = word_cell("0000 0000 0000 0000 0000 0000", 1);
        rotated["textDirection"] = json!("btLr");
        rotated["rowSpan"] = json!(2);
        let first = [word_cell("0000000000", 1), word_cell("00 00", 1), rotated];
        let second = [word_cell("0", 1), word_cell("0", 1)];
        let (extent, paragraph) = word_table_row_objects(
            None,
            vec![
                json!({"height":20,"cells":first}),
                json!({"height":20,"cells":second}),
            ],
        );
        assert_eq!(paragraph.lines.len(), 1);
        assert!((extent.column_widths[0] - word).abs() < 1e-3);
        assert!((extent.column_widths[1] - (160.0 - word)).abs() < 1e-3);
        assert_eq!(extent.column_widths[2], 100.0);
    }
}
