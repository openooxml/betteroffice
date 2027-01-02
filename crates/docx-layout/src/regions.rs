use std::borrow::Cow;
use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::display_list::{PageBordersIn, WatermarkIn, optional_field};
use crate::footnotes::NoteLayoutInput;
use crate::measure_blocks::MeasurementConfig;
use crate::types::{
    ColumnLayout, HeaderFooterRefs, Input, Layout, LayoutBlock, LayoutNumber, NoteAreaContract,
    PageMargins, Size,
};

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DocumentRegions {
    #[serde(default)]
    pub sections: Vec<RegionSection>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub headers_footers: Option<Value>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub note_areas: Option<Vec<NoteAreaContract>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub watermark: Option<WatermarkIn>,
    /// Each header part's own watermark, by relationship id.
    #[serde(
        default,
        skip_serializing_if = "BTreeMap::is_empty",
        deserialize_with = "header_watermarks"
    )]
    pub header_watermarks: BTreeMap<String, WatermarkIn>,
    #[serde(default)]
    pub note_settings: NoteSettings,
    #[serde(default)]
    pub even_and_odd_headers: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub settings: Option<AuthoredRegionSettings>,
}

fn header_watermarks<'de, D: serde::Deserializer<'de>>(
    reader: D,
) -> Result<BTreeMap<String, WatermarkIn>, D::Error> {
    #[derive(Deserialize)]
    struct Mark(
        #[serde(deserialize_with = "crate::display_list::optional_object")] Option<WatermarkIn>,
    );

    let marks: Option<BTreeMap<String, Mark>> = crate::display_list::optional_object(reader)?;
    Ok(marks
        .unwrap_or_default()
        .into_iter()
        .filter_map(|(id, Mark(mark))| mark.map(|mark| (id, mark)))
        .collect())
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RegionSection {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub section_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_size: Option<Size>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub margins: Option<PageMargins>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub columns: Option<ColumnLayout>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_footer_refs: Option<HeaderFooterRefs>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_numbering: Option<PageNumbering>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_distance: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub footer_distance: Option<f64>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub page_borders: Option<Box<PageBordersIn>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub watermark: Option<WatermarkIn>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub vertical_align: Option<String>,
    #[serde(default)]
    pub note_settings: NoteSettings,
    #[serde(default)]
    pub title_pg: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub even_and_odd_headers: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub properties: Option<AuthoredSectionProperties>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub section_start: Option<crate::types::SectionBreakType>,
}

#[doc(hidden)]
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct AuthoredCompatibilityFlags {
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub adjust_line_height_in_table: Option<Option<bool>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub allow_space_of_same_style_in_table: Option<Option<bool>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub balance_single_byte_double_byte_width: Option<Option<bool>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub compatibility_mode: Option<Option<LayoutNumber>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub do_not_expand_shift_return: Option<Option<bool>>,
    #[serde(rename = "doNotUseHTMLParagraphAutoSpacing")]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub do_not_use_html_paragraph_auto_spacing: Option<Option<bool>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub no_leading: Option<Option<bool>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub suppress_sp_bf_after_pg_brk: Option<Option<bool>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub use_word97_line_break_rules: Option<Option<bool>>,
}

#[doc(hidden)]
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase")]
pub struct DocumentGrid {
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub char_space: Option<Option<LayoutNumber>>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub line_pitch: Option<Option<LayoutNumber>>,
    #[serde(rename = "type")]
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "optional_field"
    )]
    pub grid_type: Option<Option<String>>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuthoredRegionSettings {
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub compatibility_flags: Option<AuthoredCompatibilityFlags>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub footnote_pr: Option<NoteProperties>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub endnote_pr: Option<NoteProperties>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub even_and_odd_headers: Option<bool>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuthoredSectionProperties {
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub doc_grid: Option<DocumentGrid>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_width: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_height: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub margin_top: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub margin_right: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub margin_bottom: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub margin_left: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_distance: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub footer_distance: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub gutter: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub column_count: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub column_space: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub equal_width: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub separator: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub columns: Option<Vec<AuthoredColumn>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::footnote_columns"
    )]
    pub footnote_columns: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub section_start: Option<crate::types::SectionBreakType>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub vertical_align: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub header_references: Option<Vec<AuthoredHeaderFooterReference>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub footer_references: Option<Vec<AuthoredHeaderFooterReference>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub title_pg: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub even_and_odd_headers: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub page_numbering: Option<PageNumbering>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub page_borders: Option<Box<PageBordersIn>>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::display_list::optional_object"
    )]
    pub watermark: Option<WatermarkIn>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub footnote_pr: Option<NoteProperties>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub endnote_pr: Option<NoteProperties>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuthoredColumn {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub space: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AuthoredHeaderFooterReference {
    pub r#type: String,
    #[serde(rename = "rId")]
    pub r_id: String,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteSettings {
    #[serde(default)]
    pub footnote: NoteProperties,
    #[serde(default)]
    pub endnote: NoteProperties,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::footnote_columns"
    )]
    pub footnote_columns: Option<u64>,
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NoteProperties {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub position: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub num_fmt: Option<String>,
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::note_num_start"
    )]
    pub num_start: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub num_restart: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub custom_number_format: Option<String>,
}

impl NoteProperties {
    pub fn overlay(&mut self, authored: &Self) {
        if authored.position.is_some() {
            self.position.clone_from(&authored.position);
        }
        if authored.num_fmt.is_some() {
            self.num_fmt.clone_from(&authored.num_fmt);
        }
        if authored.num_start.is_some() {
            self.num_start = authored.num_start;
        }
        if authored.num_restart.is_some() {
            self.num_restart.clone_from(&authored.num_restart);
        }
        if authored.custom_number_format.is_some() {
            self.custom_number_format
                .clone_from(&authored.custom_number_format);
        }
    }
}

impl DocumentRegions {
    pub fn normalize_authored(&mut self) {
        if let Some(settings) = &self.settings {
            if let Some(footnote) = &settings.footnote_pr {
                self.note_settings.footnote.overlay(footnote);
            }
            if let Some(endnote) = &settings.endnote_pr {
                self.note_settings.endnote.overlay(endnote);
            }
            if let Some(even_and_odd_headers) = settings.even_and_odd_headers {
                self.even_and_odd_headers = even_and_odd_headers;
            }
        }
        for section in &mut self.sections {
            section.normalize_authored();
        }
    }

    pub fn note_properties(&self, section_index: usize, kind: &str) -> NoteProperties {
        let mut properties = if kind == "endnote" {
            self.note_settings.endnote.clone()
        } else {
            self.note_settings.footnote.clone()
        };
        if let Some(section) = self
            .sections
            .get(section_index)
            .or_else(|| self.sections.last())
        {
            let authored = if kind == "endnote" {
                &section.note_settings.endnote
            } else {
                &section.note_settings.footnote
            };
            properties.overlay(authored);
        }
        properties
    }

    /// One paragraph-spacing line, in pixels.
    pub fn paragraph_spacing_line_px(&self, section_index: usize) -> f64 {
        self.doc_grid_snap_pitch_px(section_index).unwrap_or(16.0)
    }

    /// Document-grid snap pitch in pixels for line-height snapping
    /// (`w:docGrid`, §17.6.5), or `None` when the grid is inactive.
    ///
    /// Activation is narrow: only grid types `lines`, `linesAndChars` and
    /// `snapToChars` with a finite positive `linePitch` snap. `default` (or
    /// a bare `linePitch` with no type, as many English corpus documents
    /// carry) yields `None`, leaving those files completely unaffected.
    pub fn doc_grid_snap_pitch_px(&self, section_index: usize) -> Option<f64> {
        self.sections
            .get(section_index)
            .or_else(|| self.sections.last())
            .and_then(|section| section.properties.as_ref())
            .and_then(|properties| properties.doc_grid.as_ref())
            .filter(|grid| {
                matches!(
                    grid.grid_type.as_ref().and_then(Option::as_deref),
                    Some("lines" | "linesAndChars" | "snapToChars")
                )
            })
            .and_then(|grid| grid.line_pitch.flatten().map(LayoutNumber::as_f64))
            .filter(|pitch| pitch.is_finite() && *pitch > 0.0)
            .map(twips_to_pixels)
    }

    pub fn footnote_columns(&self, section_index: usize) -> u64 {
        self.sections
            .get(section_index)
            .or_else(|| self.sections.last())
            .and_then(|section| section.note_settings.footnote_columns)
            .or(self.note_settings.footnote_columns)
            .unwrap_or(1)
            .max(1)
    }
}

impl RegionSection {
    pub fn page_number_start(&self) -> Option<u64> {
        let start = self.page_numbering.as_ref()?.start?;
        let odd = match self.section_start {
            Some(crate::types::SectionBreakType::OddPage) => true,
            Some(crate::types::SectionBreakType::EvenPage) => false,
            _ => return Some(start),
        };
        Some(if (start % 2 != 0) == odd {
            start
        } else {
            start.checked_add(1).unwrap_or_else(|| start - 1)
        })
    }

    fn normalize_authored(&mut self) {
        let Some(properties) = self.properties.as_ref() else {
            return;
        };
        let page_width = properties.page_width.filter(|value| *value != 0.0);
        let page_height = properties.page_height.filter(|value| *value != 0.0);
        self.page_size = Some(Size {
            w: page_width.map_or(816.0, twips_to_pixels),
            h: page_height.map_or(1056.0, twips_to_pixels),
        });
        let gutter = properties.gutter.map_or(0.0, twips_to_pixels);
        self.margins = Some(PageMargins {
            top: properties.margin_top.map_or(96.0, twips_to_pixels),
            right: properties.margin_right.map_or(96.0, twips_to_pixels),
            bottom: properties.margin_bottom.map_or(96.0, twips_to_pixels),
            left: properties.margin_left.map_or(96.0, twips_to_pixels) + gutter,
            header: Some(properties.header_distance.map_or(48.0, twips_to_pixels)),
            footer: Some(properties.footer_distance.map_or(48.0, twips_to_pixels)),
        });
        let count = properties.column_count.unwrap_or_else(|| {
            properties
                .columns
                .as_ref()
                .map_or(1.0, |columns| columns.len() as f64)
        });
        self.columns = (count > 1.0).then(|| ColumnLayout {
            count,
            gap: twips_to_pixels(properties.column_space.unwrap_or(720.0)),
            equal_width: Some(properties.equal_width.unwrap_or(true)),
            separator: properties.separator,
            columns: properties.columns.as_ref().map(|columns| {
                columns
                    .iter()
                    .take(count as usize)
                    .map(|column| crate::types::ColumnDefinition {
                        width: column.width.map(twips_to_pixels),
                        space: column.space.map(twips_to_pixels),
                    })
                    .collect()
            }),
        });
        self.header_distance = properties.header_distance.map(twips_to_pixels);
        self.footer_distance = properties.footer_distance.map(twips_to_pixels);
        self.page_borders.clone_from(&properties.page_borders);
        self.watermark.clone_from(&properties.watermark);
        self.vertical_align.clone_from(&properties.vertical_align);
        self.page_numbering.clone_from(&properties.page_numbering);
        self.title_pg = properties.title_pg.unwrap_or(false);
        self.even_and_odd_headers = properties.even_and_odd_headers;
        self.section_start = properties.section_start;
        self.note_settings.footnote_columns = properties.footnote_columns;
        if let Some(footnote) = &properties.footnote_pr {
            self.note_settings.footnote.overlay(footnote);
        }
        if let Some(endnote) = &properties.endnote_pr {
            self.note_settings.endnote.overlay(endnote);
        }
        self.header_footer_refs = authored_header_footer_refs(properties);
    }
}

fn authored_header_footer_refs(properties: &AuthoredSectionProperties) -> Option<HeaderFooterRefs> {
    let mut refs = HeaderFooterRefs {
        header_default: None,
        header_first: None,
        header_even: None,
        footer_default: None,
        footer_first: None,
        footer_even: None,
    };
    for reference in properties.header_references.iter().flatten() {
        match reference.r#type.as_str() {
            "default" => refs.header_default = Some(reference.r_id.clone()),
            "first" => refs.header_first = Some(reference.r_id.clone()),
            "even" => refs.header_even = Some(reference.r_id.clone()),
            _ => {}
        }
    }
    for reference in properties.footer_references.iter().flatten() {
        match reference.r#type.as_str() {
            "default" => refs.footer_default = Some(reference.r_id.clone()),
            "first" => refs.footer_first = Some(reference.r_id.clone()),
            "even" => refs.footer_even = Some(reference.r_id.clone()),
            _ => {}
        }
    }
    (refs.header_default.is_some()
        || refs.header_first.is_some()
        || refs.header_even.is_some()
        || refs.footer_default.is_some()
        || refs.footer_first.is_some()
        || refs.footer_even.is_some())
    .then_some(refs)
}

fn twips_to_pixels(twips: f64) -> f64 {
    twips / 15.0
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct PageNumbering {
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        deserialize_with = "crate::whole_number::page_start"
    )]
    pub start: Option<u64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub format: Option<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RegionLayoutInput {
    #[serde(default)]
    pub cached_page_totals: bool,
    #[serde(default)]
    pub measured: Vec<crate::types::MeasuredBlock>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub body_story: Option<String>,
    #[serde(default)]
    pub options: crate::types::LayoutOptions,
    #[serde(default)]
    pub regions: DocumentRegions,
    #[serde(default)]
    pub notes: NoteLayoutInput,
    #[serde(default, deserialize_with = "region_measurement")]
    pub measurement: MeasurementConfig,
    #[serde(default)]
    pub render_env: Value,
}

fn region_measurement<'de, D: serde::Deserializer<'de>>(
    reader: D,
) -> Result<MeasurementConfig, D::Error> {
    let mut measurement = MeasurementConfig::deserialize(reader)?;
    if let Some(compat) = measurement.compat.as_object_mut() {
        for key in ["noLeading", "doNotExpandShiftReturn"] {
            if compat.get(key).is_some_and(|flag| !flag.is_boolean()) {
                compat.remove(key);
            }
        }
    }
    Ok(measurement)
}

impl RegionLayoutInput {
    pub fn split(
        mut self,
    ) -> (
        Input,
        DocumentRegions,
        NoteLayoutInput,
        MeasurementConfig,
        Value,
        Option<String>,
    ) {
        self.regions.normalize_authored();
        let flags = self
            .regions
            .settings
            .as_ref()
            .and_then(|settings| settings.compatibility_flags.as_ref());
        if !self.measurement.compat.is_object() {
            self.measurement.compat = serde_json::json!({});
        }
        let mode = flags
            .and_then(|flags| flags.compatibility_mode)
            .map(|mode| serde_json::json!(mode))
            .or_else(|| self.measurement.compat.get("compatibilityMode").cloned())
            .unwrap_or(Value::from(12));
        self.measurement.compat["compatibilityMode"] = mode;
        if let Some(flags) = flags
            && let Some(env) = self.render_env.as_object_mut()
        {
            env.entry("compatibilityFlags")
                .or_insert_with(|| serde_json::json!(flags));
        }
        (
            Input {
                measured: self.measured,
                options: self.options,
            },
            self.regions,
            self.notes,
            self.measurement,
            self.render_env,
            self.body_story,
        )
    }
}

pub fn apply_section_geometry(input: &mut Input, regions: &DocumentRegions) {
    apply_section_geometry_to_blocks(&mut input.measured, &mut input.options, regions);
}

/// Maps physical sections to caller entries only when block SDTs add sections.
pub fn section_region_indices<'a>(
    blocks: impl IntoIterator<Item = &'a LayoutBlock>,
) -> Option<Vec<usize>> {
    let mut indices: Option<Vec<usize>> = None;
    let mut region_index = 0;
    for block in blocks {
        let LayoutBlock::SectionBreak(section_break) = block else {
            continue;
        };
        if let Some(indices) = &mut indices {
            indices.push(region_index);
        }
        if section_break.is_self_describing() {
            indices.get_or_insert_with(|| (0..=region_index).collect());
        } else {
            region_index += 1;
        }
    }
    if let Some(indices) = &mut indices {
        indices.push(region_index);
    }
    indices
}

/// Whether a block closes an entry supplied by the caller.
pub fn advances_region_section(block: &LayoutBlock) -> bool {
    matches!(block, LayoutBlock::SectionBreak(section) if !section.is_self_describing())
}

pub fn apply_section_geometry_to_blocks<T>(
    blocks: &mut [T],
    options: &mut crate::types::LayoutOptions,
    regions: &DocumentRegions,
) where
    T: RegionBlock,
{
    let Some(first) = regions.sections.first() else {
        return;
    };
    let restarts: Vec<_> = regions
        .sections
        .iter()
        .map(|section| {
            Some(crate::types::SectionPageRestart {
                start: section.page_number_start()?,
                align_parity: section
                    .even_and_odd_headers
                    .unwrap_or(regions.even_and_odd_headers),
            })
        })
        .collect();
    options.section_page_restarts = restarts.iter().any(Option::is_some).then_some(restarts);
    if first.page_size.is_some() {
        options.page_size.clone_from(&first.page_size);
    }
    if first.margins.is_some() {
        options.margins.clone_from(&first.margins);
    }
    if first.columns.is_some() {
        options.columns.clone_from(&first.columns);
    }
    if let Some(last) = regions.sections.last() {
        if last.page_size.is_some() {
            options.final_page_size.clone_from(&last.page_size);
        }
        if last.margins.is_some() {
            options.final_margins.clone_from(&last.margins);
        }
        options.columns.clone_from(&last.columns);
        options.body_break_type = last.section_start;
    }
    let mut section_index = 0;
    let mut first_break = true;
    for item in blocks {
        let LayoutBlock::SectionBreak(section_break) = item.block_mut() else {
            continue;
        };
        let ends_first_section = first_break;
        first_break = false;
        if section_break.is_self_describing() {
            if ends_first_section {
                if section_break.page_size.is_some() {
                    options.page_size.clone_from(&section_break.page_size);
                }
                if section_break.margins.is_some() {
                    options.margins.clone_from(&section_break.margins);
                }
            }
            continue;
        }
        let Some(section) = regions.sections.get(section_index) else {
            break;
        };
        if section.page_size.is_some() {
            section_break.page_size.clone_from(&section.page_size);
        }
        if section.margins.is_some() {
            section_break.margins.clone_from(&section.margins);
        }
        if section.columns.is_some() {
            section_break.columns.clone_from(&section.columns);
        }
        section_index += 1;
    }
}

pub trait RegionBlock {
    fn block_mut(&mut self) -> &mut LayoutBlock;
}

impl RegionBlock for crate::types::MeasuredBlock {
    fn block_mut(&mut self) -> &mut LayoutBlock {
        &mut self.block
    }
}

impl RegionBlock for LayoutBlock {
    fn block_mut(&mut self) -> &mut LayoutBlock {
        self
    }
}

/// Stamps each page with its section's regions and numbering. A section's page numbers restart at
/// its `w:pgNumType w:start` and otherwise continue from the previous page, whatever the format;
/// a page whose number is not its physical one always carries a label.
pub fn apply_document_regions(layout: &mut Layout, regions: &DocumentRegions) {
    apply_document_regions_with(layout, regions, |_| {});
}

/// Stamps page regions and appends indices whose section or numbering changed.
pub fn apply_document_regions_tracked(
    layout: &mut Layout,
    regions: &DocumentRegions,
    changed: &mut Vec<usize>,
) {
    apply_document_regions_with(layout, regions, |index| changed.push(index));
}

/// Stamps page regions and reports changed section and numbering stamps.
fn apply_document_regions_with(
    layout: &mut Layout,
    regions: &DocumentRegions,
    mut changed: impl FnMut(usize),
) {
    let mut page_counts = BTreeMap::<usize, u64>::new();
    let mut previous_number = 0_u64;
    for (page_index, page) in layout.pages.iter_mut().enumerate() {
        let section_id = std::mem::take(&mut page.section_id);
        let section_index_before = page.section_index;
        let section_page_index_before = page.section_page_index;
        let section_page_number = page.section_page_number;
        let page_label = std::mem::take(&mut page.page_label);
        let section_index = page.region_section_index;
        page.section_index = Some(section_index as u64);
        let section = regions
            .sections
            .get(section_index)
            .or_else(|| regions.sections.last());
        let section_page_index = page_counts.entry(section_index).or_default();
        page.section_page_index = Some(*section_page_index);
        page.section_page_number = None;
        page.page_label = None;
        page.page_numbering = None;
        *section_page_index += 1;

        if let Some(section) = section {
            page.section_id = section
                .section_id
                .clone()
                .or_else(|| Some(section_index.to_string()));
            page.header_footer_refs = effective_header_footer_refs(regions, section_index);
            page.header_distance = section.header_distance;
            page.footer_distance = section.footer_distance;
            page.page_borders = section.page_borders.clone();
            page.watermark = section
                .watermark
                .clone()
                .or_else(|| regions.watermark.clone());
            page.vertical_align = section.vertical_align.clone();
            let restart = section
                .page_number_start()
                .filter(|_| page.section_page_index == Some(0));
            let number = restart.unwrap_or(previous_number + 1);
            if let Some(numbering) = &section.page_numbering {
                page.section_page_number = Some(number);
                page.page_label = Some(format_number(
                    number as i64,
                    numbering.format.as_deref().unwrap_or("decimal"),
                ));
                page.page_numbering = Some(numbering.clone());
            } else if number != u64::from(page.number) {
                page.section_page_number = Some(number);
                page.page_label = Some(number.to_string());
            }
            previous_number = number;
        } else {
            page.section_id = Some(section_index.to_string());
            page.watermark = regions.watermark.clone();
            previous_number += 1;
        }

        if let Some(areas) = &regions.note_areas {
            let selected: Vec<_> = areas
                .iter()
                .filter(|area| area.page_index == Some(page_index as u64))
                .cloned()
                .collect();
            if !selected.is_empty() {
                page.note_areas = Some(selected);
            }
        }
        if section_id.as_deref() != page.section_id.as_deref()
            || section_index_before != page.section_index
            || section_page_index_before != page.section_page_index
            || section_page_number != page.section_page_number
            || page_label.as_deref() != page.page_label.as_deref()
        {
            changed(page_index);
        }
    }
}

pub fn effective_header_footer_refs(
    regions: &DocumentRegions,
    section_index: usize,
) -> Option<HeaderFooterRefs> {
    let mut effective = HeaderFooterRefs::default();
    for section in regions.sections.iter().take(section_index + 1) {
        if let Some(authored) = &section.header_footer_refs {
            effective.inherit(authored);
        }
    }
    (effective != HeaderFooterRefs::default()).then_some(effective)
}

/// Resolved PAGE field text for one page.
pub(crate) fn page_field_text(page_label: Option<&str>, page_number: u64) -> Cow<'_, str> {
    match page_label {
        Some(label) => Cow::Borrowed(label),
        None => Cow::Owned(page_number.to_string()),
    }
}

/// Whether [`format_number`] writes `number` in `format` rather than falling back to decimal.
pub fn number_format_resolves(number: i64, format: &str) -> bool {
    match format {
        "upperRoman" | "lowerRoman" => (1..=3999).contains(&number),
        "upperLetter" | "lowerLetter" => number > 0,
        "decimal"
        | "decimalZero"
        | "decimalZero3"
        | "decimalZero4"
        | "decimalZero5"
        | "ordinal"
        | "bullet"
        | "none"
        | "decimalEnclosedParen"
        | "numberInDash" => true,
        _ => false,
    }
}

pub(crate) fn format_number(number: i64, format: &str) -> String {
    match format {
        "decimalZero" => format!("{number:02}"),
        "decimalZero3" => format!("{number:03}"),
        "decimalZero4" => format!("{number:04}"),
        "decimalZero5" => format!("{number:05}"),
        "upperRoman" => roman(number).to_uppercase(),
        "lowerRoman" => roman(number),
        "upperLetter" => letters(number).to_uppercase(),
        "lowerLetter" => letters(number),
        "ordinal" => ordinal(number),
        "bullet" => "•".to_owned(),
        "none" => String::new(),
        "decimalEnclosedParen" => format!("({number})"),
        "numberInDash" => format!("-{number}-"),
        _ => number.to_string(),
    }
}

fn roman(number: i64) -> String {
    if !(1..=3999).contains(&number) {
        return number.to_string();
    }
    let mut remaining = number;
    let mut output = String::new();
    for (value, numeral) in [
        (1000, "m"),
        (900, "cm"),
        (500, "d"),
        (400, "cd"),
        (100, "c"),
        (90, "xc"),
        (50, "l"),
        (40, "xl"),
        (10, "x"),
        (9, "ix"),
        (5, "v"),
        (4, "iv"),
        (1, "i"),
    ] {
        while remaining >= value {
            output.push_str(numeral);
            remaining -= value;
        }
    }
    output
}

fn letters(mut number: i64) -> String {
    if number == 0 {
        return String::new();
    }
    let mut output = Vec::new();
    while number > 0 {
        output.push((b'a' + ((number - 1) % 26) as u8) as char);
        number = (number - 1) / 26;
    }
    output.into_iter().rev().collect()
}

fn ordinal(number: i64) -> String {
    let suffix = if (11..=13).contains(&(number % 100)) {
        "th"
    } else {
        match number % 10 {
            1 => "st",
            2 => "nd",
            3 => "rd",
            _ => "th",
        }
    };
    format!("{number}{suffix}")
}

#[cfg(test)]
mod tests {
    #[test]
    fn page_numbering_accepts_integral_native_json_numbers() {
        for source in [r#"{"start":1.0}"#, r#"{"start":1}"#] {
            let numbering: super::PageNumbering = serde_json::from_str(source).unwrap();
            assert_eq!(numbering.start, Some(1));
        }
        for source in [
            r#"{"start":1.5}"#,
            r#"{"start":-1}"#,
            r#"{"start":18446744073709551616.0}"#,
        ] {
            assert!(serde_json::from_str::<super::PageNumbering>(source).is_err());
        }
        assert_eq!(
            serde_json::from_str::<super::PageNumbering>(r#"{"start":null}"#)
                .unwrap()
                .start,
            None
        );
    }

    use serde_json::json;

    use super::*;
    use crate::types::{Layout, Page, PageMargins, Size};

    fn page(number: u32, section_index: usize) -> Page {
        Page {
            number,
            fragments: Vec::new(),
            body_margins: None,
            body_anchor_margins: None,
            margins: PageMargins {
                top: 96.0,
                right: 96.0,
                bottom: 96.0,
                left: 96.0,
                header: Some(48.0),
                footer: Some(48.0),
            },
            size: Size {
                w: 816.0,
                h: 1056.0,
            },
            orientation: None,
            section_index: Some(section_index as u64),
            region_section_index: section_index,
            header_footer_refs: None,
            footnote_ids: None,
            footnote_reserved_height: None,
            float_bands: Vec::new(),
            unobstructed_lines: Default::default(),
            opening_fragment_geometry: None,
            footnote_columns: None,
            columns: None,
            section_id: None,
            section_page_index: None,
            section_page_number: None,
            page_label: None,
            page_numbering: None,
            header_distance: None,
            footer_distance: None,
            page_borders: None,
            watermark: None,
            vertical_align: None,
            note_areas: None,
            parity_filler: None,
        }
    }

    #[test]
    fn stamps_section_furniture_and_restart_labels() {
        let mut layout = Layout {
            page_size: Size {
                w: 816.0,
                h: 1056.0,
            },
            pages: vec![page(1, 0), page(2, 0), page(3, 1), page(4, 2)],
            columns: None,
            headers: None,
            footers: None,
            page_gap: Some(20.0),
            partial: false,
            cached_page_totals: false,
        };
        let regions = DocumentRegions {
            sections: vec![
                RegionSection {
                    section_id: Some("a".to_owned()),
                    page_numbering: Some(PageNumbering {
                        start: Some(3),
                        format: Some("upperRoman".to_owned()),
                    }),
                    header_distance: Some(24.0),
                    ..RegionSection::default()
                },
                RegionSection {
                    section_id: Some("b".to_owned()),
                    page_numbering: Some(PageNumbering {
                        start: Some(1),
                        format: Some("lowerLetter".to_owned()),
                    }),
                    footer_distance: Some(18.0),
                    ..RegionSection::default()
                },
                RegionSection {
                    section_id: Some("c".to_owned()),
                    ..RegionSection::default()
                },
            ],
            ..DocumentRegions::default()
        };

        apply_document_regions(&mut layout, &regions);

        assert_eq!(layout.pages[0].section_page_index, Some(0));
        assert_eq!(layout.pages[0].section_page_number, Some(3));
        assert_eq!(layout.pages[0].page_label.as_deref(), Some("III"));
        assert_eq!(layout.pages[1].page_label.as_deref(), Some("IV"));
        assert_eq!(layout.pages[2].section_page_index, Some(0));
        assert_eq!(layout.pages[2].page_label.as_deref(), Some("a"));
        assert_eq!(layout.pages[2].footer_distance, Some(18.0));
        assert_eq!(layout.pages[3].section_page_index, Some(0));
        assert_eq!(layout.pages[3].section_page_number, Some(2));
        assert_eq!(
            page_field_text(
                layout.pages[3].page_label.as_deref(),
                layout.pages[3].number as u64
            )
            .as_ref(),
            "2"
        );
    }

    #[test]
    fn pages_without_a_restart_continue_the_previous_number() {
        let mut layout = Layout {
            page_size: Size {
                w: 816.0,
                h: 1056.0,
            },
            pages: vec![page(1, 0), page(2, 1), page(3, 1)],
            columns: None,
            headers: None,
            footers: None,
            page_gap: None,
            partial: false,
            cached_page_totals: false,
        };
        let regions = DocumentRegions {
            sections: vec![RegionSection::default(), RegionSection::default()],
            ..DocumentRegions::default()
        };
        apply_document_regions(&mut layout, &regions);
        for page in &layout.pages {
            assert_eq!(page.section_page_number, None);
            assert_eq!(page.page_label, None);
        }
    }

    #[test]
    fn restamping_a_page_back_on_its_physical_number_drops_its_label() {
        let mut layout = Layout {
            page_size: Size {
                w: 816.0,
                h: 1056.0,
            },
            pages: vec![page(1, 0), page(2, 1)],
            columns: None,
            headers: None,
            footers: None,
            page_gap: None,
            partial: false,
            cached_page_totals: false,
        };
        let restarted = DocumentRegions {
            sections: vec![
                RegionSection::default(),
                RegionSection {
                    page_numbering: Some(PageNumbering {
                        start: Some(5),
                        format: None,
                    }),
                    ..RegionSection::default()
                },
            ],
            ..DocumentRegions::default()
        };
        apply_document_regions(&mut layout, &restarted);
        assert_eq!(layout.pages[1].page_label.as_deref(), Some("5"));
        let plain = DocumentRegions {
            sections: vec![RegionSection::default(), RegionSection::default()],
            ..DocumentRegions::default()
        };
        apply_document_regions(&mut layout, &plain);
        let mut fresh = layout.clone();
        fresh.pages = vec![page(1, 0), page(2, 1)];
        apply_document_regions(&mut fresh, &plain);
        assert_eq!(
            serde_json::to_value(&layout).unwrap(),
            serde_json::to_value(&fresh).unwrap()
        );
    }

    /// Tracking appends only pages whose five display stamps changed.
    #[test]
    fn tracked_regions_report_only_changed_stamps() {
        let mut layout = Layout {
            page_size: Size {
                w: 816.0,
                h: 1056.0,
            },
            pages: (1..=6).map(|number| page(number, 0)).collect(),
            columns: None,
            headers: None,
            footers: None,
            page_gap: None,
            partial: false,
            cached_page_totals: false,
        };
        let regions = DocumentRegions {
            sections: vec![RegionSection::default()],
            ..DocumentRegions::default()
        };
        apply_document_regions(&mut layout, &regions);
        let expected = layout.clone();
        layout.pages[0].section_id = Some("other".to_owned());
        layout.pages[1].section_index = None;
        layout.pages[2].section_page_index = None;
        layout.pages[3].section_page_number = Some(50);
        layout.pages[4].page_label = Some("i".to_owned());
        layout.pages[5].header_distance = Some(18.0);
        let mut changed = vec![usize::MAX];
        apply_document_regions_tracked(&mut layout, &regions, &mut changed);
        assert_eq!(changed, [usize::MAX, 0, 1, 2, 3, 4]);
        assert_eq!(
            serde_json::to_value(&layout).unwrap(),
            serde_json::to_value(&expected).unwrap(),
        );
        apply_document_regions_tracked(&mut layout, &regions, &mut changed);
        assert_eq!(changed, [usize::MAX, 0, 1, 2, 3, 4]);
    }

    #[test]
    fn restart_and_continued_roman_labels_match_pg_num_type() {
        let mut layout = Layout {
            page_size: Size {
                w: 816.0,
                h: 1056.0,
            },
            pages: vec![page(1, 0), page(2, 0), page(3, 1), page(4, 1)],
            columns: None,
            headers: None,
            footers: None,
            page_gap: Some(20.0),
            partial: false,
            cached_page_totals: false,
        };
        let regions = DocumentRegions {
            sections: vec![
                RegionSection {
                    section_id: Some("a".to_owned()),
                    page_numbering: Some(PageNumbering {
                        start: Some(5),
                        format: Some("decimal".to_owned()),
                    }),
                    ..RegionSection::default()
                },
                RegionSection {
                    section_id: Some("b".to_owned()),
                    page_numbering: Some(PageNumbering {
                        start: None,
                        format: Some("lowerRoman".to_owned()),
                    }),
                    ..RegionSection::default()
                },
            ],
            ..DocumentRegions::default()
        };

        apply_document_regions(&mut layout, &regions);

        assert_eq!(layout.pages[0].section_page_number, Some(5));
        assert_eq!(layout.pages[0].page_label.as_deref(), Some("5"));
        assert_eq!(layout.pages[1].page_label.as_deref(), Some("6"));
        assert_eq!(layout.pages[2].section_page_number, Some(7));
        assert_eq!(layout.pages[2].page_label.as_deref(), Some("vii"));
        assert_eq!(layout.pages[3].page_label.as_deref(), Some("viii"));
    }

    #[test]
    fn split_keeps_a_supplied_compatibility_mode_when_regions_carry_none() {
        let mode = |value: serde_json::Value| {
            let request: RegionLayoutInput = serde_json::from_value(value).unwrap();
            request.split().3.compat["compatibilityMode"].clone()
        };
        let measured = json!({"compat": {"compatibilityMode": 15}});
        assert_eq!(
            mode(json!({"measured": [], "options": {}, "measurement": measured.clone()})),
            json!(15)
        );
        assert_eq!(
            mode(json!({
                "measured": [], "options": {}, "measurement": measured,
                "regions": {"settings": {"compatibilityFlags": {"compatibilityMode": 14}}}
            })),
            json!(14)
        );
        assert_eq!(mode(json!({"measured": [], "options": {}})), json!(12));
    }

    #[test]
    fn null_mode_blocks_measurement_fallback_and_preserves_render_overrides() {
        let split = |flags: Value, env: Value| {
            let input: RegionLayoutInput = serde_json::from_value(json!({
                "regions": {"settings": {"compatibilityFlags": flags}},
                "measurement": {"compat": {"compatibilityMode": 15}},
                "renderEnv": env
            }))
            .unwrap();
            let (_, _, _, measurement, env, _) = input.split();
            (measurement.compat["compatibilityMode"].clone(), env)
        };
        let flags = json!({
            "adjustLineHeightInTable": false, "allowSpaceOfSameStyleInTable": true,
            "balanceSingleByteDoubleByteWidth": true, "doNotExpandShiftReturn": false,
            "doNotUseHTMLParagraphAutoSpacing": true, "noLeading": null,
            "suppressSpBfAfterPgBrk": false, "useWord97LineBreakRules": true
        });
        assert_eq!(
            split(flags.clone(), json!({})),
            (json!(15), json!({"compatibilityFlags": flags}))
        );
        let flags = json!({"compatibilityMode": null});
        assert_eq!(
            split(flags.clone(), json!({})),
            (Value::Null, json!({"compatibilityFlags": flags}))
        );
        for env in [
            json!({"compatibilityFlags": null}),
            json!({"compatibilityFlags": {"compatibilityMode": 14}}),
        ] {
            assert_eq!(split(flags.clone(), env.clone()), (Value::Null, env));
        }
    }

    #[test]
    fn grid_pitch_drives_spacing_and_snapping_together() {
        for (grid, expected) in [
            (
                json!({"type": "lines", "linePitch": 360, "charSpace": -1}),
                Some(24.0),
            ),
            (
                json!({"type": "linesAndChars", "linePitch": 450.0}),
                Some(30.0),
            ),
            (json!({"type": "snapToChars", "linePitch": 300}), Some(20.0)),
            (json!({"type": "default", "linePitch": 360}), None),
            (json!({"linePitch": 360}), None),
            (json!({"type": "lines", "linePitch": -0.0}), None),
            (json!({"type": "lines", "linePitch": -1}), None),
            (json!({"type": "lines", "linePitch": null}), None),
        ] {
            let regions: DocumentRegions = serde_json::from_value(json!({
                "sections": [{"properties": {"docGrid": grid}}]
            }))
            .unwrap();
            assert_eq!(regions.doc_grid_snap_pitch_px(3), expected);
            assert_eq!(
                regions.paragraph_spacing_line_px(3),
                expected.unwrap_or(16.0)
            );
            assert_eq!(json!(regions)["sections"][0]["properties"]["docGrid"], grid);
        }
    }

    #[test]
    fn one_unreadable_value_leaves_those_beside_it() {
        let regions: DocumentRegions = serde_json::from_value(json!({
            "sections": [{"properties": {"docGrid": {"type": "lines", "linePitch": 360, "charSpace": "0"}}}],
            "settings": {"compatibilityFlags": {"compatibilityMode": 15, "noLeading": "yes"}}
        }))
        .unwrap();
        assert_eq!(regions.doc_grid_snap_pitch_px(0), Some(24.0));
        assert_eq!(
            json!(regions)["settings"]["compatibilityFlags"],
            json!({"compatibilityMode": 15})
        );
    }

    #[test]
    fn page_furniture_keeps_order_nulls_and_number_spelling() {
        let borders = json!({
            "display": "allPages", "offsetFrom": "page", "zOrder": "back", "left": null,
            "top": {"style": "double", "size": 6, "space": -0.0, "shadow": true, "frame": false,
                "color": {"rgb": "112233", "auto": false, "themeTint": "11", "themeShade": "22",
                    "themeColor": "accent2", "transforms": [{"kind": "lumMod", "value": 1.0}]}}
        });
        for mark in [
            json!({"kind": "text", "text": "אב", "color": null, "decorative": false, "fontSize": 36,
                "heightEmu": 457200, "widthEmu": 1828800,
                "box": {"widthPt": 180, "heightPt": 40.0, "horizontal": "left", "vertical": null}}),
            json!({"kind": "picture", "dataUrl": "data:image/png;base64,AA==", "relId": "rId3",
                "contentType": "image/png", "data": {"0": 0}, "mediaPath": "word/media/img.png",
                "widthEmu": 180000, "heightEmu": 90000.0, "scale": 1.0, "washout": true}),
        ] {
            let mut regions: DocumentRegions = serde_json::from_value(json!({
                "sections": [{"properties": {"watermark": mark, "pageBorders": borders,
                    "pageNumbering": {"format": "lowerRoman", "start": 4.0,
                        "chapterStyle": 1, "chapterSeparator": "period"}}}],
                "watermark": {"kind": "text", "text": "fallback"},
                "headerWatermarks": {"r1": mark}
            }))
            .unwrap();
            regions.normalize_authored();
            let mut layout = Layout {
                page_size: Size {
                    w: 816.0,
                    h: 1056.0,
                },
                pages: vec![page(1, 0)],
                columns: None,
                headers: None,
                footers: None,
                page_gap: None,
                partial: false,
                cached_page_totals: false,
            };
            apply_document_regions(&mut layout, &regions);
            let written = serde_json::to_string(&layout.pages[0]).unwrap();
            assert!(
                written.contains(&format!(r#""pageBorders":{borders}"#)),
                "{written}"
            );
            assert!(
                written.contains(&format!(r#""watermark":{mark}"#)),
                "{written}"
            );
            assert!(written.contains(r#""pageNumbering":{"format":"lowerRoman","start":4}"#));
            assert_eq!(layout.pages[0].page_label.as_deref(), Some("iv"));
            assert_eq!(
                serde_json::to_string(&regions.header_watermarks["r1"]).unwrap(),
                mark.to_string()
            );
        }
    }

    #[test]
    fn malformed_region_fields_leave_their_neighbors_intact() {
        let regions: DocumentRegions = serde_json::from_value(json!({
            "settings": {"compatibilityFlags": [], "evenAndOddHeaders": true},
            "sections": [{"pageBorders": false, "properties": {"docGrid": 1, "pageWidth": 9000}}],
            "watermark": {"kind": "other"},
            "headerWatermarks": {
                "r1": null, "r2": {"kind": "text", "text": null},
                "r3": {"kind": "text", "box": {"widthPt": 10}},
                "r4": {"kind": "text", "text": "Draft"}
            }
        }))
        .unwrap();
        let settings = regions.settings.unwrap();
        assert!(settings.compatibility_flags.is_none());
        assert_eq!(settings.even_and_odd_headers, Some(true));
        assert!(regions.sections[0].page_borders.is_none());
        let properties = regions.sections[0].properties.as_ref().unwrap();
        assert!(properties.doc_grid.is_none());
        assert_eq!(properties.page_width, Some(9000.0));
        assert!(regions.watermark.is_none());
        assert_eq!(regions.header_watermarks.len(), 1);
        assert!(regions.header_watermarks["r4"].is_text());
    }

    #[test]
    fn section_geometry_populates_options_and_breaks() {
        let request: RegionLayoutInput = serde_json::from_value(json!({
            "measured": [{
                "block": {"kind": "sectionBreak", "id": "break", "type": "nextPage"},
                "measure": {"kind": "sectionBreak"}
            }],
            "options": {},
            "regions": {
                "sections": [
                    {
                        "pageSize": {"w": 300, "h": 400},
                        "margins": {"top": 10, "right": 20, "bottom": 30, "left": 40},
                        "columns": {"count": 2, "gap": 12}
                    },
                    {
                        "pageSize": {"w": 500, "h": 600},
                        "margins": {"top": 50, "right": 60, "bottom": 70, "left": 80}
                    }
                ]
            }
        }))
        .unwrap();
        let (mut input, regions, _, _, _, _) = request.split();

        apply_section_geometry(&mut input, &regions);

        assert_eq!(input.options.page_size.as_ref().unwrap().w, 300.0);
        assert_eq!(input.options.final_page_size.as_ref().unwrap().w, 500.0);
        let LayoutBlock::SectionBreak(section_break) = &input.measured[0].block else {
            panic!("section break expected");
        };
        assert_eq!(section_break.columns.as_ref().unwrap().count, 2.0);
        assert_eq!(section_break.margins.as_ref().unwrap().top, 10.0);
    }

    fn sdt_section_input(wrapped: Option<usize>) -> (Input, DocumentRegions) {
        let mut measured = Vec::new();
        let mut sections = Vec::new();
        for index in 0..4 {
            let (width, height) = if index % 2 == 0 {
                (300 + index * 20, 500 + index * 20)
            } else {
                (500 + index * 20, 300 + index * 20)
            };
            let geometry = json!({
                "pageSize": {"w": width, "h": height},
                "margins": {"top": 20 + index * 5, "right": 21 + index * 5,
                    "bottom": 22 + index * 5, "left": 23 + index * 5},
                "columns": {"count": if index == 1 { 2 } else { 1 }, "gap": 10}
            });
            measured.push(json!({
                "block": {"kind": "paragraph", "id": format!("section-{index}"),
                    "runs": [{"kind": "text", "text": "Content"}], "attrs": {}},
                "measure": {"kind": "paragraph", "totalHeight": 24,
                    "lines": [{"headRun": 0, "headChar": 0, "tailRun": 0,
                        "tailChar": 7, "width": 60, "ascent": 18,
                        "descent": 6, "lineHeight": 24}]}
            }));
            if index < 3 {
                let mut block = geometry.clone();
                block["kind"] = json!("sectionBreak");
                block["id"] = json!(format!("break-{index}"));
                block["type"] = json!("nextPage");
                if wrapped == Some(index) {
                    block["sdtGroups"] = json!([{"id": "sdt@0", "sdtType": "richText"}]);
                }
                measured.push(json!({"block": block, "measure": {"kind": "sectionBreak"}}));
            }
            if wrapped != Some(index) {
                let mut section = geometry;
                section["sectionStart"] = json!("nextPage");
                sections.push(section);
            }
        }
        let request: RegionLayoutInput = serde_json::from_value(json!({
            "measured": measured, "regions": {"sections": sections}
        }))
        .unwrap();
        let (input, regions, _, _, _, _) = request.split();
        (input, regions)
    }

    fn assert_sdt_section_geometry(wrapped: usize) {
        let (mut input, regions) = sdt_section_input(Some(wrapped));
        let expected: Vec<_> = input
            .measured
            .iter()
            .filter_map(|measured| match &measured.block {
                LayoutBlock::SectionBreak(section) => Some((
                    section.page_size.clone().unwrap(),
                    section.margins.clone().unwrap(),
                    section.columns.clone().unwrap(),
                )),
                _ => None,
            })
            .chain(regions.sections.last().map(|section| {
                (
                    section.page_size.clone().unwrap(),
                    section.margins.clone().unwrap(),
                    section.columns.clone().unwrap(),
                )
            }))
            .collect();
        apply_section_geometry(&mut input, &regions);
        assert_eq!(input.options.page_size.as_ref(), Some(&expected[0].0));
        assert_eq!(input.options.margins.as_ref(), Some(&expected[0].1));
        assert_eq!(input.options.final_page_size.as_ref(), Some(&expected[3].0));
        assert_eq!(input.options.final_margins.as_ref(), Some(&expected[3].1));
        let mut layout = crate::compute_layout_input(&mut input).unwrap();
        apply_document_regions(&mut layout, &regions);
        assert_eq!(layout.pages.len(), 4);
        for (index, (page, (size, margins, columns))) in
            layout.pages.iter().zip(expected).enumerate()
        {
            assert_eq!(page.size, size, "section {index}");
            assert_eq!(page.margins, margins, "section {index}");
            assert_eq!(
                page.columns.as_ref().map_or(1.0, |columns| columns.count),
                columns.count,
                "section {index}"
            );
            assert_eq!(page.fragments.len(), 1, "section {index}");
            assert_eq!(
                page.region_section_index,
                index - usize::from(index > wrapped),
                "section {index}"
            );
        }
    }

    #[test]
    fn top_level_section_geometry_matches_direct_layout() {
        for empty_groups in [false, true] {
            let (mut input, regions) = sdt_section_input(None);
            let mut direct = input.clone();
            let first = &regions.sections[0];
            let last = &regions.sections[3];
            direct.options.page_size.clone_from(&first.page_size);
            direct.options.margins.clone_from(&first.margins);
            direct.options.final_page_size.clone_from(&last.page_size);
            direct.options.final_margins.clone_from(&last.margins);
            direct.options.columns.clone_from(&last.columns);
            direct.options.body_break_type = last.section_start;
            for measured in &mut input.measured {
                if let LayoutBlock::SectionBreak(section) = &mut measured.block {
                    section.page_size = Some(Size { w: 200.0, h: 250.0 });
                    section.margins = None;
                    section.columns = None;
                    if empty_groups {
                        section.sdt_groups = Some(Vec::new());
                    }
                }
            }
            apply_section_geometry(&mut input, &regions);
            let mut layout = crate::compute_layout_input(&mut input).unwrap();
            let mut expected = crate::compute_layout_input(&mut direct).unwrap();
            apply_document_regions(&mut layout, &regions);
            apply_document_regions(&mut expected, &regions);
            assert_eq!(
                serde_json::to_vec(&layout).unwrap(),
                serde_json::to_vec(&expected).unwrap()
            );
        }
    }

    #[test]
    fn wrapped_cover_section_keeps_its_own_page_geometry() {
        assert_sdt_section_geometry(0);
    }

    #[test]
    fn wrapped_middle_section_preserves_later_portrait_and_landscape_geometry() {
        assert_sdt_section_geometry(1);
    }

    #[test]
    fn wrapped_last_break_preserves_body_section_geometry() {
        assert_sdt_section_geometry(2);
    }

    #[test]
    fn wrapped_section_does_not_advance_caller_note_grid_or_numbering_lookups() {
        let (mut input, mut regions) = sdt_section_input(Some(0));
        for (index, section) in regions.sections.iter_mut().enumerate() {
            section.note_settings.footnote_columns = Some(index as u64 + 2);
            let grid_type = ["lines", "linesAndChars", "snapToChars"][index];
            section.properties = Some(AuthoredSectionProperties {
                doc_grid: Some(DocumentGrid {
                    grid_type: Some(Some(grid_type.into())),
                    line_pitch: Some(Some(LayoutNumber::Unsigned((300 + index * 150) as u64))),
                    ..Default::default()
                }),
                ..AuthoredSectionProperties::default()
            });
            section.page_numbering = Some(PageNumbering {
                start: Some(7 + index as u64 * 10),
                format: Some("decimal".into()),
            });
            section.header_footer_refs = Some(HeaderFooterRefs {
                header_default: Some(format!("header-{index}")),
                ..HeaderFooterRefs::default()
            });
        }
        apply_section_geometry(&mut input, &regions);
        let mut layout = crate::compute_layout_input(&mut input).unwrap();
        apply_document_regions(&mut layout, &regions);
        let columns = crate::footnotes::footnote_columns_by_page(&layout.pages, &regions);
        for (index, page) in layout.pages.iter().enumerate() {
            let caller = index.saturating_sub(1);
            assert_eq!(page.region_section_index, caller);
            assert_eq!(columns.get(&page.number), Some(&(caller as u64 + 2)));
            assert_eq!(
                regions.paragraph_spacing_line_px(page.region_section_index),
                20.0 + caller as f64 * 10.0
            );
            assert_eq!(
                regions.doc_grid_snap_pitch_px(page.region_section_index),
                Some(20.0 + caller as f64 * 10.0)
            );
            assert_eq!(page.section_page_number, Some([7, 8, 17, 27][index]));
            assert_eq!(
                page.header_footer_refs.as_ref().unwrap().header_default,
                Some(format!("header-{caller}"))
            );
        }
    }

    /// A body line taller than one row is centered in its two snapped rows.
    #[test]
    fn body_line_baseline_is_centered_in_two_grid_rows() {
        use crate::display_list::Primitive;
        use crate::measure_blocks::measure_block;
        use crate::paragraph_spacing::resolve_doc_grid_pitch;
        use crate::types::{BlockExtent, Fragment, MeasuredBlock};

        let fonts = crate::MeasureFonts::default();
        let _fonts = fonts.enter();
        let font = crate::register_measure_font_bytes(include_bytes!(
            "../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily": "Liberation Sans", "fontSize": 24}),
            ..Default::default()
        };
        let regions = DocumentRegions {
            sections: vec![RegionSection {
                properties: Some(AuthoredSectionProperties {
                    doc_grid: Some(DocumentGrid {
                        grid_type: Some(Some("lines".into())),
                        line_pitch: Some(Some(LayoutNumber::Unsigned(360))),
                        ..Default::default()
                    }),
                    ..Default::default()
                }),
                ..Default::default()
            }],
            ..Default::default()
        };
        let mut block: LayoutBlock = serde_json::from_value(json!({
            "kind": "paragraph", "id": "grid-body", "pmStart": 0, "pmEnd": 6,
            "runs": [{"kind": "text", "text": "Grid", "fontSize": 24, "pmStart": 1, "pmEnd": 5}]
        }))
        .unwrap();
        let BlockExtent::Paragraph(content) = measure_block(&mut block, 624.0, &config).unwrap()
        else {
            panic!("expected a paragraph extent");
        };
        let [content_line] = content.lines.as_slice() else {
            panic!("expected one content line");
        };
        let pitch = regions.doc_grid_snap_pitch_px(0).unwrap();
        let snapped_height = 2.0 * pitch;
        assert!(pitch < content_line.line_height && content_line.line_height < snapped_height);

        resolve_doc_grid_pitch(&mut block, Some(pitch));
        let measure = measure_block(&mut block, 624.0, &config).unwrap();
        let mut input = Input {
            measured: vec![MeasuredBlock { block, measure }],
            options: Default::default(),
        };
        apply_section_geometry(&mut input, &regions);
        let mut layout = crate::compute_layout_input(&mut input).unwrap();
        apply_document_regions(&mut layout, &regions);
        let [Fragment::Paragraph(fragment)] = layout.pages[0].fragments.as_slice() else {
            panic!("expected one body paragraph fragment");
        };
        assert_eq!((fragment.from_line, fragment.to_line), (0, 1));
        assert!((fragment.height - snapped_height).abs() < 0.001);

        let display = crate::build_display_list(&input, &layout).unwrap();
        let baseline = display.pages[0]
            .primitives
            .iter()
            .find_map(|primitive| match primitive {
                Primitive::Text(run) if run.text == "Grid" => run.baseline_y.as_f64(),
                _ => None,
            })
            .expect("expected body text baseline");
        let expected = content_line.ascent + (snapped_height - content_line.line_height) / 2.0;
        let offset = baseline - fragment.y;
        assert!((offset - expected).abs() < 0.001, "{offset} != {expected}");
    }

    fn restart_parity_input(
        headers: bool,
        restart: Option<u64>,
        preceding_pages: usize,
        section_type: Option<&str>,
        first_start: u64,
    ) -> (Input, DocumentRegions) {
        let paragraph = |id: &str| {
            json!({
                "block": {"kind": "paragraph", "id": id,
                    "runs": [{"kind": "text", "text": "Content"}], "attrs": {}},
                "measure": {"kind": "paragraph", "totalHeight": 24,
                    "lines": [{"headRun": 0, "headChar": 0, "tailRun": 0,
                        "tailChar": 7, "width": 100, "ascent": 18,
                        "descent": 6, "lineHeight": 24}]}
            })
        };
        let mut measured = Vec::new();
        for index in 0..preceding_pages {
            if index > 0 {
                measured.push(json!({
                    "block": {"kind": "pageBreak", "id": "page-break"},
                    "measure": {"kind": "pageBreak"}
                }));
            }
            measured.push(paragraph(&format!("preceding-{index}")));
        }
        let mut sections = Vec::new();
        if preceding_pages > 0 {
            measured.push(json!({
                "block": {"kind": "sectionBreak", "id": "section-break"},
                "measure": {"kind": "sectionBreak"}
            }));
            sections.push(json!({"properties": {"pageNumbering": {"start": first_start}}}));
        }
        measured.push(paragraph("following"));
        sections.push(json!({"properties": {
            "pageNumbering": {"start": restart, "format": "decimal"},
            "sectionStart": section_type
        }}));
        let request: RegionLayoutInput = serde_json::from_value(json!({
            "measured": measured,
            "regions": {"settings": {"evenAndOddHeaders": headers}, "sections": sections}
        }))
        .unwrap();
        let (mut input, regions, _, _, _, _) = request.split();
        apply_section_geometry(&mut input, &regions);
        (input, regions)
    }

    fn restart_parity_layout(
        headers: bool,
        restart: Option<u64>,
        preceding_pages: usize,
        section_type: Option<&str>,
    ) -> Layout {
        let (mut input, regions) =
            restart_parity_input(headers, restart, preceding_pages, section_type, 1);
        let mut layout = crate::compute_layout_input(&mut input).unwrap();
        apply_document_regions(&mut layout, &regions);
        layout
    }

    #[test]
    fn authored_odd_page_uses_the_incoming_restart() {
        for headers in [false, true] {
            let layout = restart_parity_layout(headers, Some(1), 1, Some("oddPage"));
            assert_eq!(layout.pages.len(), 2, "headers={headers}");
            assert_eq!(layout.pages[1].section_page_number, Some(1));
            assert_eq!(layout.pages[1].parity_filler, None);
            assert!(!layout.pages[1].fragments.is_empty());
        }
    }

    #[test]
    fn authored_even_page_restart_at_two_after_one_page_needs_no_filler() {
        for headers in [false, true] {
            let layout = restart_parity_layout(headers, Some(2), 1, Some("evenPage"));
            assert_eq!(layout.pages.len(), 2, "headers={headers}");
            assert_eq!(layout.pages[1].section_page_number, Some(2));
            assert_eq!(layout.pages[1].parity_filler, None);
            assert!(!layout.pages[1].fragments.is_empty());
        }
    }

    #[test]
    fn authored_even_page_uses_restart_instead_of_physical_parity() {
        for headers in [false, true] {
            let layout = restart_parity_layout(headers, Some(2), 2, Some("evenPage"));
            assert_eq!(layout.pages.len(), 3, "headers={headers}");
            assert_eq!(layout.pages[2].section_page_number, Some(2));
            assert_eq!(layout.pages[2].parity_filler, None);
            assert!(!layout.pages[2].fragments.is_empty());
        }
    }

    #[test]
    fn authored_even_page_rounds_an_odd_restart_without_a_filler() {
        for headers in [false, true] {
            for preceding in [1, 2] {
                let (mut input, mut regions) =
                    restart_parity_input(headers, Some(1), preceding, Some("evenPage"), 1);
                for title_pg in [false, true] {
                    regions.sections[1].title_pg = title_pg;
                    let mut layout = crate::compute_layout_input(&mut input).unwrap();
                    apply_document_regions(&mut layout, &regions);
                    assert_eq!(layout.pages.len(), preceding + 1);
                    let first = &layout.pages[preceding];
                    assert_eq!(first.number as usize, preceding + 1);
                    assert_eq!(first.section_page_number, Some(2));
                    assert_eq!(first.page_label.as_deref(), Some("2"));
                    assert_eq!(first.section_page_index, Some(0));
                    assert_eq!(first.parity_filler, None);
                    assert!(!first.fragments.is_empty());
                    assert_eq!(
                        regions.sections[1].page_numbering.as_ref().unwrap().start,
                        Some(1)
                    );
                }
            }
        }
    }

    #[test]
    fn even_page_restart_keeps_the_authored_blank_first_page() {
        for headers in [false, true] {
            let (mut input, regions) =
                restart_parity_input(headers, Some(1), 3, Some("evenPage"), 1);
            let mut blank = input.measured.last().unwrap().clone();
            let LayoutBlock::Paragraph(paragraph) = &mut blank.block else {
                panic!("paragraph expected");
            };
            paragraph.id = crate::types::BlockId::Str("blank-first".into());
            paragraph.runs.clear();
            let index = input.measured.len() - 1;
            input.measured.insert(index, blank);
            input.measured.insert(
                index + 1,
                serde_json::from_value(json!({
                    "block": {"kind": "pageBreak", "id": "authored-blank"},
                    "measure": {"kind": "pageBreak"}
                }))
                .unwrap(),
            );
            let mut layout = crate::compute_layout_input(&mut input).unwrap();
            apply_document_regions(&mut layout, &regions);
            assert_eq!(layout.pages.len(), 5);
            assert_eq!(layout.pages[3].number, 4);
            assert_eq!(layout.pages[3].region_section_index, 1);
            assert_eq!(layout.pages[3].section_page_number, Some(2));
            assert_eq!(layout.pages[3].section_page_index, Some(0));
            assert_eq!(layout.pages[4].section_page_number, Some(3));
            assert_eq!(layout.pages[4].section_page_index, Some(1));
            assert!(layout.pages.iter().all(|page| page.parity_filler.is_none()));
        }
    }

    #[test]
    fn authored_parity_rounds_mismatched_restart_numbers() {
        for (section_type, start, expected) in
            [("evenPage", 3, 4), ("oddPage", 2, 3), ("oddPage", 0, 1)]
        {
            let layout = restart_parity_layout(false, Some(start), 1, Some(section_type));
            assert_eq!(layout.pages.len(), 2);
            assert_eq!(layout.pages[1].section_page_number, Some(expected));
            assert_eq!(layout.pages[1].parity_filler, None);
            assert!(!layout.pages[1].fragments.is_empty());
        }
    }

    #[test]
    fn authored_odd_page_without_restart_keeps_physical_parity() {
        for headers in [false, true] {
            for first_start in [1, 2] {
                let (mut input, regions) =
                    restart_parity_input(headers, None, 1, Some("oddPage"), first_start);
                let mut layout = crate::compute_layout_input(&mut input).unwrap();
                apply_document_regions(&mut layout, &regions);
                assert_eq!(
                    layout.pages.len(),
                    3,
                    "headers={headers}, start={first_start}"
                );
                assert_eq!(layout.pages[1].parity_filler, Some(true));
                assert!(layout.pages[1].fragments.is_empty());
                assert!(!layout.pages[2].fragments.is_empty());
            }
        }
    }

    #[test]
    fn restarts_reach_placement_without_header_parity_alignment() {
        let (input, _) = restart_parity_input(false, Some(1), 1, Some("oddPage"), 2);
        let restarts = input.options.section_page_restarts.as_ref().unwrap();
        assert_eq!(restarts[0].unwrap().start, 2);
        assert_eq!(restarts[1].unwrap().start, 1);
        assert!(
            restarts
                .iter()
                .flatten()
                .all(|restart| !restart.align_parity)
        );
    }

    #[test]
    fn section_restart_parity_matches_word_facing_page_matrix() {
        for (headers, restart, preceding, section_type, expected_page) in [
            (false, None, 1, None, 2),
            (false, None, 2, None, 3),
            (false, Some(1), 1, None, 2),
            (false, Some(1), 2, None, 3),
            (false, Some(2), 1, None, 2),
            (false, Some(2), 2, None, 3),
            (true, None, 1, None, 2),
            (true, None, 2, None, 3),
            (true, Some(1), 1, None, 3),
            (true, Some(1), 2, None, 3),
            (true, Some(2), 1, None, 2),
            (true, Some(2), 2, None, 4),
            (true, Some(1), 1, Some("nextPage"), 3),
            (true, Some(1), 2, Some("nextPage"), 3),
            (false, None, 1, Some("oddPage"), 3),
            (false, None, 2, Some("oddPage"), 3),
            (false, None, 1, Some("evenPage"), 2),
            (false, None, 2, Some("evenPage"), 4),
        ] {
            let layout = restart_parity_layout(headers, restart, preceding, section_type);
            let following = layout
                .pages
                .iter()
                .find(|page| {
                    page.fragments.iter().any(|fragment| {
                        matches!(fragment,
                    crate::types::Fragment::Paragraph(paragraph)
                        if paragraph.block_id == crate::types::BlockId::Str("following".into()))
                    })
                })
                .unwrap();
            assert_eq!(
                following.number, expected_page,
                "headers={headers}, restart={restart:?}, preceding={preceding}, type={section_type:?}"
            );
            assert_eq!(layout.pages.len(), expected_page as usize);
            if let Some(restart) = restart {
                assert_eq!(following.section_page_number, Some(restart));
                assert_eq!(following.section_page_index, Some(0));
            }
            if expected_page as usize > preceding + 1 {
                let filler = &layout.pages[preceding];
                assert!(filler.fragments.is_empty());
                assert_eq!(filler.region_section_index, 0);
                assert_eq!(following.region_section_index, 1);
            }
        }
    }

    #[test]
    fn parity_filler_marks_only_the_mismatch_sheet() {
        for (headers, restart, preceding, section_type, filler) in [
            (true, Some(1), 1, None, Some(1)),
            (true, Some(2), 2, None, Some(2)),
            (false, None, 1, Some("oddPage"), Some(1)),
            (false, None, 2, Some("evenPage"), Some(2)),
            (true, Some(2), 1, None, None),
            (true, None, 1, None, None),
        ] {
            let layout = restart_parity_layout(headers, restart, preceding, section_type);
            let context = format!(
                "headers={headers}, restart={restart:?}, preceding={preceding}, type={section_type:?}"
            );
            assert_eq!(
                layout.pages.len(),
                preceding + 1 + usize::from(filler.is_some()),
                "{context}"
            );
            let following = layout
                .pages
                .iter()
                .find(|page| {
                    page.fragments.iter().any(|fragment| {
                        matches!(fragment,
                    crate::types::Fragment::Paragraph(paragraph)
                        if paragraph.block_id == crate::types::BlockId::Str("following".into()))
                    })
                })
                .expect("following content page");
            assert_ne!(following.parity_filler, Some(true), "{context}");
            assert_eq!(following.region_section_index, 1, "{context}");
            if let Some(index) = filler {
                let filler = &layout.pages[index];
                assert!(filler.fragments.is_empty(), "{context}");
                assert_eq!(filler.parity_filler, Some(true), "{context}");
                assert_eq!(filler.region_section_index, 0, "{context}");
                let wire = serde_json::to_value(&layout).expect("layout serializes");
                assert_eq!(
                    wire["pages"][index]["parityFiller"],
                    serde_json::json!(true),
                    "{context}"
                );
                assert!(
                    wire["pages"][index + 1]["parityFiller"].is_null(),
                    "{context}"
                );
            } else {
                for (index, page) in layout.pages.iter().enumerate() {
                    assert_ne!(page.parity_filler, Some(true), "{context} page {index}");
                }
            }
            if let Some(restart) = restart {
                assert_eq!(following.section_page_number, Some(restart), "{context}");
            }
        }
    }

    #[test]
    fn section_restart_parity_does_not_insert_a_leading_or_continuous_page() {
        let first = restart_parity_layout(true, Some(2), 0, None);
        assert_eq!(first.pages.len(), 1);
        assert_eq!(first.pages[0].section_page_number, Some(2));
        let continuous = restart_parity_layout(true, Some(1), 1, Some("continuous"));
        assert_eq!(continuous.pages.len(), 1);
        assert_eq!(continuous.pages[0].fragments.len(), 2);
    }

    #[test]
    fn section_restart_parity_uses_the_preceding_numbering_offset() {
        for (restart, expected_pages) in [(1, 2), (2, 3)] {
            let (mut input, regions) = restart_parity_input(true, Some(restart), 1, None, 2);
            let mut layout = crate::compute_layout_input(&mut input).unwrap();
            apply_document_regions(&mut layout, &regions);
            assert_eq!(layout.pages.len(), expected_pages);
            assert_eq!(layout.pages[0].section_page_number, Some(2));
            assert_eq!(
                layout.pages.last().unwrap().section_page_number,
                Some(restart)
            );
        }
    }

    #[test]
    fn section_restart_parity_survives_incremental_page_resume() {
        let (mut input, _) = restart_parity_input(true, Some(1), 2, None, 2);
        let mut previous = crate::place::layout_document_checkpointed(&mut input).unwrap();
        assert_eq!(previous.layout.pages.len(), 4);
        let before = vec![0; input.measured.len()];
        let mut after = before.clone();
        after[2] = 1;
        let crate::types::BlockExtent::Paragraph(paragraph) = &mut input.measured[2].measure else {
            panic!("paragraph expected");
        };
        paragraph.lines[0].line_height = 30.0;
        paragraph.total_height = 30.0;
        let incremental = crate::place::layout_document_incremental(
            &mut input,
            &mut previous.layout,
            &previous.checkpoints,
            &before,
            &after,
            2,
        )
        .unwrap();
        let full = crate::place::layout_document_checkpointed(&mut input).unwrap();
        // the changed paragraph opens page 1, so placement resumes a page earlier
        assert_eq!(incremental.rebuilt_page_start, 0);
        assert_eq!(
            serde_json::to_value(&incremental.layout).unwrap(),
            serde_json::to_value(&full.layout).unwrap()
        );
        for layout in [&incremental.layout, &full.layout] {
            assert_eq!(layout.pages.len(), 4);
            assert_eq!(layout.pages[2].parity_filler, Some(true));
            assert!(layout.pages[2].fragments.is_empty());
            assert_ne!(layout.pages[3].parity_filler, Some(true));
        }
    }

    #[test]
    fn section_restart_parity_matches_word_across_three_sections() {
        for (first_start, second_start, third_start, continuous, spill, expected_pages) in [
            (1, 1, 1, true, false, 3),
            (1, 1, 2, true, false, 2),
            (1, 2, 1, true, false, 3),
            (1, 2, 2, true, false, 2),
            (1, 1, 1, true, true, 3),
            (1, 1, 2, true, true, 4),
            (1, 2, 1, true, true, 3),
            (1, 2, 2, true, true, 4),
            (1, 2, 1, false, false, 3),
            (2, 2, 1, false, false, 4),
            (1, 1, 1, false, false, 5),
        ] {
            let section_type = if continuous { "continuous" } else { "nextPage" };
            let (mut input, mut regions) =
                restart_parity_input(true, Some(second_start), 1, Some(section_type), first_start);
            let mut paragraph = input.measured.last().unwrap().clone();
            let LayoutBlock::Paragraph(block) = &mut paragraph.block else {
                panic!("paragraph expected");
            };
            block.id = crate::types::BlockId::Str("third".into());
            if spill {
                input.measured.push(
                    serde_json::from_value(json!({
                        "block": {"kind": "pageBreak", "id": "second-section-page"},
                        "measure": {"kind": "pageBreak"}
                    }))
                    .unwrap(),
                );
                let mut continued = paragraph.clone();
                let LayoutBlock::Paragraph(block) = &mut continued.block else {
                    panic!("paragraph expected");
                };
                block.id = crate::types::BlockId::Str("second-continued".into());
                input.measured.push(continued);
            }
            input.measured.push(
                serde_json::from_value(json!({
                    "block": {"kind": "sectionBreak", "id": "second-break", "type": section_type},
                    "measure": {"kind": "sectionBreak"}
                }))
                .unwrap(),
            );
            input.measured.push(paragraph);
            regions.sections.push(RegionSection {
                page_numbering: Some(PageNumbering {
                    start: Some(third_start),
                    format: None,
                }),
                section_start: Some(crate::types::SectionBreakType::NextPage),
                ..RegionSection::default()
            });
            apply_section_geometry(&mut input, &regions);
            let mut layout = crate::compute_layout_input(&mut input).unwrap();
            apply_document_regions(&mut layout, &regions);
            assert_eq!(
                layout.pages.len(),
                expected_pages,
                "first={first_start}, second={second_start}, third={third_start}, continuous={continuous}, spill={spill}"
            );
            assert_eq!(
                layout.pages.last().unwrap().section_page_number,
                Some(third_start)
            );
        }
    }

    #[test]
    fn header_footer_relationships_inherit_per_type() {
        let regions = DocumentRegions {
            sections: vec![
                RegionSection {
                    header_footer_refs: Some(HeaderFooterRefs {
                        header_default: Some("header-a".to_owned()),
                        header_first: None,
                        header_even: None,
                        footer_default: Some("footer-a".to_owned()),
                        footer_first: None,
                        footer_even: None,
                    }),
                    ..RegionSection::default()
                },
                RegionSection {
                    header_footer_refs: Some(HeaderFooterRefs {
                        header_default: None,
                        header_first: None,
                        header_even: Some("header-even-b".to_owned()),
                        footer_default: None,
                        footer_first: None,
                        footer_even: None,
                    }),
                    ..RegionSection::default()
                },
            ],
            ..DocumentRegions::default()
        };

        let effective = effective_header_footer_refs(&regions, 1).unwrap();
        assert_eq!(effective.header_default.as_deref(), Some("header-a"));
        assert_eq!(effective.header_even.as_deref(), Some("header-even-b"));
        assert_eq!(effective.footer_default.as_deref(), Some("footer-a"));
    }

    #[test]
    fn section_geometry_retains_subpixel_page_and_margin_sizes() {
        let request: RegionLayoutInput = serde_json::from_value(json!({
            "bodyStory":"body","regions":{"sections":[{"sectionId":"main","properties":{
                "pageWidth":11900,"pageHeight":16840,"marginTop":1871,"headerDistance":709
            }}]},"renderEnv":{}
        }))
        .unwrap();
        let (_, regions, _, _, _, _) = request.split();
        let section = &regions.sections[0];
        assert_eq!(section.page_size.as_ref().unwrap().w, 11900.0 / 15.0);
        assert_eq!(section.page_size.as_ref().unwrap().h, 16840.0 / 15.0);
        assert_eq!(section.margins.as_ref().unwrap().top, 1871.0 / 15.0);
        assert_eq!(section.header_distance, Some(709.0 / 15.0));
    }

    #[test]
    fn authored_section_properties_normalize_to_engine_geometry() {
        let request: RegionLayoutInput = serde_json::from_value(json!({
            "bodyStory": "body",
            "regions": {
                "settings": {
                    "evenAndOddHeaders": true,
                    "footnotePr": {"numFmt": "upperRoman", "numStart": 3}
                },
                "sections": [{
                    "sectionId": "main",
                    "properties": {
                        "pageWidth": 12240,
                        "pageHeight": 15840,
                        "marginTop": 0,
                        "marginRight": 1440,
                        "marginBottom": 1440,
                        "marginLeft": 720,
                        "gutter": 360,
                        "headerDistance": 0,
                        "columnCount": 2,
                        "columnSpace": 360,
                        "equalWidth": false,
                        "columns": [{"width": 3600, "space": 360}, {"width": 7200}],
                        "headerReferences": [{"type": "default", "rId": "rId1"}],
                        "footnoteColumns": 2,
                        "sectionStart": "oddPage"
                    }
                }]
            },
            "renderEnv": {}
        }))
        .unwrap();

        let (_, regions, _, _, _, _) = request.split();
        let section = &regions.sections[0];

        assert_eq!(section.page_size.as_ref().unwrap().w, 816.0);
        assert_eq!(section.margins.as_ref().unwrap().top, 0.0);
        assert_eq!(section.margins.as_ref().unwrap().left, 72.0);
        assert_eq!(section.margins.as_ref().unwrap().header, Some(0.0));
        assert_eq!(section.columns.as_ref().unwrap().gap, 24.0);
        assert_eq!(
            section.columns.as_ref().unwrap().columns.as_ref().unwrap()[0].width,
            Some(240.0)
        );
        assert_eq!(
            section
                .header_footer_refs
                .as_ref()
                .unwrap()
                .header_default
                .as_deref(),
            Some("rId1")
        );
        assert_eq!(section.note_settings.footnote_columns, Some(2));
        assert_eq!(
            section.section_start,
            Some(crate::types::SectionBreakType::OddPage)
        );
        assert!(regions.even_and_odd_headers);
        assert_eq!(regions.note_settings.footnote.num_start, Some(3));
    }

    #[test]
    fn authored_negative_margins_preserve_sign_for_overlap() {
        let request: RegionLayoutInput = serde_json::from_value(json!({
            "bodyStory": "body",
            "regions": {"sections": [{
                "sectionId": "main",
                "properties": {
                    "pageWidth": 12240,
                    "pageHeight": 15840,
                    "marginTop": -1438,
                    "marginBottom": 1440,
                    "marginLeft": 1797,
                    "marginRight": 1797,
                    "headerDistance": 709,
                    "footerDistance": 709
                }
            }]},
            "renderEnv": {}
        }))
        .unwrap();

        let (mut input, regions, _, _, _, _) = request.split();
        let section = &regions.sections[0];
        assert_eq!(section.margins.as_ref().unwrap().top, -1438.0 / 15.0);
        assert_eq!(section.margins.as_ref().unwrap().bottom, 1440.0 / 15.0);
        assert_eq!(section.header_distance, Some(709.0 / 15.0));

        apply_section_geometry(&mut input, &regions);
        assert_eq!(input.options.margins.as_ref().unwrap().top, -1438.0 / 15.0);
        let resolved = crate::section_breaks::resolve_page_margins(input.options.margins.as_ref());
        assert_eq!(resolved.top, 1438.0 / 15.0);
        assert_eq!(resolved.bottom, 1440.0 / 15.0);
    }
}
