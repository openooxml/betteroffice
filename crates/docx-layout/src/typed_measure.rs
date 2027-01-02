//! Typed bridge between layout blocks and `ooxml-text` measurement.
//!
//! Field-for-field equivalent of the JSON envelope this used to serialize:
//! every mapping here mirrors what serde did at that boundary, including its
//! strictness — a value the JSON parse would have rejected makes
//! [`measure_paragraph`] return `None` so the caller falls back to the
//! synthetic extent, exactly as an `"invalid: "` error used to.

use ooxml_text::measure::{
    AttrsIn, BlockIn, CompatIn, DefaultsIn, FloatSegmentIn, FloatZoneIn, FontChains, IndentIn,
    InlineListMarker, MeasureRequest, RotationBoundsIn, RunFontSlotsIn, RunIn, RunLanguageSlotsIn,
    SpacingIn, TabStopIn,
};
use serde::Deserialize;
use serde_json::Value;

use crate::measure_blocks::{FloatingZone, MeasurementConfig, ParagraphMeasureContext};
use crate::types::{
    ImageRun, ParagraphAttrs, ParagraphBlock, Run, RunFormatting, TabStop, TypesetBidiSlice,
    TypesetClusterAdvance, TypesetRow, TypesetRowSegment, TypesetRunAdvance,
};

/// Measure one paragraph through the typed path; `None` mirrors the old
/// fallbacks (unparseable envelope, `UNSUPPORTED`, or a measurement error).
pub(crate) fn measure_paragraph(
    paragraph: &ParagraphBlock,
    content_width: f64,
    config: &MeasurementConfig,
    context: ParagraphMeasureContext<'_>,
) -> Option<crate::types::ParagraphExtent> {
    let block = block_in(paragraph, content_width)?;
    let defaults = defaults_in(&config.defaults)?;
    let compat = compat_in(&config.compat, &block)?;
    let zones = match context.floating_zones {
        None => None,
        Some(zones) => Some(
            zones
                .iter()
                .map(zone_in)
                .collect::<Option<Vec<FloatZoneIn>>>()?,
        ),
    };
    let request = MeasureRequest {
        block: &block,
        max_width: content_width as f32,
        font_chains: FontChains::BTree(&config.font_chains),
        defaults: &defaults,
        compat,
        floating_zones: zones.as_deref(),
        paragraph_y_offset: context
            .floating_zones
            .is_some()
            .then_some(context.cumulative_y)
            .and_then(finite),
        authoritative_shaping: config.authoritative_shaping,
        in_table_cell: context.in_table_cell,
    };
    let extent = crate::measure_paragraph_typed_resident(&request).ok()?;
    let mut extent = extent_from_out(extent);
    crate::leading_inline_box::restore_extent(paragraph, &mut extent);
    Some(extent)
}

pub(crate) fn intrinsic_widths(
    paragraph: &ParagraphBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Option<(f64, f64)> {
    if paragraph.runs.iter().any(|run| {
        let fmt = match run {
            Run::Text(text) => &text.fmt,
            Run::Tab(tab) => &tab.fmt,
            Run::Field(field) => &field.fmt,
            _ => return false,
        };
        fmt.letter_spacing.is_some_and(|spacing| spacing < 0.0)
            || fmt.horizontal_scale.is_some_and(|scale| scale < 100.0)
    }) {
        return None;
    }
    let block = block_in(paragraph, content_width)?;
    let defaults = defaults_in(&config.defaults)?;
    let request = MeasureRequest {
        block: &block,
        max_width: content_width as f32,
        font_chains: FontChains::BTree(&config.font_chains),
        defaults: &defaults,
        compat: compat_in(&config.compat, &block)?,
        floating_zones: None,
        paragraph_y_offset: None,
        authoritative_shaping: config.authoritative_shaping,
        in_table_cell: false,
    };
    crate::with_measure_fonts(|store| {
        ooxml_text::measure::measure_intrinsic_widths(&store.borrow(), &request)
            .ok()
            .map(|(minimum, maximum)| (f64::from(minimum), f64::from(maximum)))
    })
}

/// The paragraph's narrowest width without a line breaking inside a word,
/// per [`ooxml_text::min_content_width_typed`]; `None` when the typed path
/// cannot measure it.
pub(crate) fn min_content_width(
    paragraph: &ParagraphBlock,
    content_width: f64,
    config: &MeasurementConfig,
) -> Option<f64> {
    let block = block_in(paragraph, content_width)?;
    let defaults = defaults_in(&config.defaults)?;
    let request = MeasureRequest {
        block: &block,
        max_width: content_width as f32,
        font_chains: FontChains::BTree(&config.font_chains),
        defaults: &defaults,
        compat: compat_in(&config.compat, &block)?,
        floating_zones: None,
        paragraph_y_offset: None,
        authoritative_shaping: config.authoritative_shaping,
        in_table_cell: false,
    };
    crate::min_content_width_typed_resident(&request)
        .ok()
        .map(f64::from)
}

fn block_in(paragraph: &ParagraphBlock, content_width: f64) -> Option<BlockIn> {
    let measured = crate::leading_inline_box::measurement_paragraph(paragraph);
    let paragraph = measured.as_ref();
    let attrs = paragraph.attrs.as_ref();
    let indent = attrs.and_then(|attrs| attrs.indent.as_ref());
    let rule_width = (content_width
        - indent.and_then(|indent| indent.left).unwrap_or(0.0)
        - indent.and_then(|indent| indent.right).unwrap_or(0.0))
    .max(0.0);
    Some(BlockIn {
        kind: "paragraph".to_owned(),
        runs: paragraph
            .runs
            .iter()
            .map(|run| {
                let mut mapped = run_in(run)?;
                if let Some(rule) = attrs.and_then(|attrs| {
                    attrs
                        .horizontal_rules
                        .iter()
                        .find(|rule| run.pm_start() == Some(rule.pm_start))
                }) {
                    mapped.kind = "horizontalRule".to_owned();
                    mapped.fallback = Some("\u{200b}".to_owned());
                    mapped.width = finite(rule.advance_width(rule_width));
                }
                Some(mapped)
            })
            .collect::<Option<Vec<_>>>()?,
        attrs: match paragraph.attrs.as_ref() {
            None => None,
            Some(attrs) => Some(attrs_in(attrs)?),
        },
    })
}

/// A non-finite float serialized as `null`, which the JSON boundary read back
/// as absent; the typed path drops it the same way.
fn finite(value: f64) -> Option<f32> {
    value.is_finite().then_some(value as f32)
}

pub(crate) fn defaults_in(defaults: &Value) -> Option<DefaultsIn> {
    DefaultsIn::deserialize(defaults).ok()
}

fn compat_in(compat: &Value, block: &BlockIn) -> Option<CompatIn> {
    let mut parsed = if compat.is_null() {
        CompatIn::default()
    } else {
        CompatIn::deserialize(compat).ok()?
    };
    parsed.space_shrink_limit = Some(crate::docx_space_shrink_limit(compat, block));
    Some(parsed)
}

fn zone_in(zone: &FloatingZone) -> Option<FloatZoneIn> {
    Some(FloatZoneIn {
        left_margin: finite(zone.left_margin)?,
        right_margin: finite(zone.right_margin)?,
        top_y: finite(zone.top_y)?,
        bottom_y: finite(zone.bottom_y)?,
        segments: match zone.segments.as_slice() {
            [] => None,
            strips => Some(
                strips
                    .iter()
                    .map(|strip| {
                        Some(FloatSegmentIn {
                            left_offset: finite(strip.left_offset)?,
                            available_width: finite(strip.available_width)?,
                        })
                    })
                    .collect::<Option<Vec<_>>>()?,
            ),
        },
        full_width_block: zone.full_width_block,
    })
}

pub(crate) fn attrs_in(attrs: &ParagraphAttrs) -> Option<AttrsIn> {
    Some(AttrsIn {
        justification_mode: attrs.justification_mode.clone(),
        alignment: attrs.alignment.clone(),
        spacing: attrs.spacing.as_ref().map(|spacing| SpacingIn {
            before: spacing.before.and_then(finite),
            after: spacing.after.and_then(finite),
            line: spacing.line.and_then(finite),
            line_unit: spacing.line_unit.clone(),
            line_rule: spacing.line_rule.clone(),
        }),
        indent: attrs.indent.as_ref().map(|indent| IndentIn {
            left: indent.left.and_then(finite),
            right: indent.right.and_then(finite),
            first_line: indent.first_line.and_then(finite),
            hanging: indent.hanging.and_then(finite),
        }),
        tabs: match attrs.tabs.as_ref() {
            None => None,
            Some(stops) => Some(stops.iter().map(tab_stop_in).collect::<Option<Vec<_>>>()?),
        },
        bidi: attrs.bidi.unwrap_or(false),
        default_font_size: attrs.default_font_size.and_then(finite),
        default_font_family: attrs.default_font_family.clone(),
        suppress_empty_paragraph_height: attrs.suppress_empty_paragraph_height.unwrap_or(false),
        list_marker: attrs.list_marker.clone(),
        list_marker_drawn: attrs.list_marker_drawn.clone(),
        list_marker_hidden: attrs.list_marker_hidden.unwrap_or(false),
        list_marker_font_family: attrs.list_marker_font_family.clone(),
        list_marker_font_size: attrs.list_marker_font_size.and_then(finite),
        list_marker_bold: attrs.list_marker_bold.unwrap_or(false),
        list_marker_italic: attrs.list_marker_italic.unwrap_or(false),
        list_marker_suffix: attrs.list_marker_suffix.clone(),
        default_tab_stop_twips: attrs.default_tab_stop_twips.and_then(finite),
        doc_grid_pitch_px: attrs.doc_grid_pitch_px.and_then(finite),
        snap_to_grid: attrs.snap_to_grid,
        auto_space_de: attrs.auto_space_de,
        auto_space_dn: attrs.auto_space_dn,
    })
}

fn tab_stop_in(stop: &TabStop) -> Option<TabStopIn> {
    Some(TabStopIn {
        val: stop.val.clone(),
        pos: finite(stop.pos)?,
    })
}

fn run_in(run: &Run) -> Option<RunIn> {
    match run {
        Run::Text(text) => {
            let mut out = formatted_run("text", &text.fmt);
            out.text = Some(text.text.clone());
            Some(out)
        }
        Run::Tab(tab) => Some(formatted_run("tab", &tab.fmt)),
        Run::LineBreak(_) => Some(bare_run("lineBreak")),
        Run::Field(field) => {
            let mut out = formatted_run("field", &field.fmt);
            out.fallback = field.fallback.clone();
            Some(out)
        }
        Run::Image(image) => image_run(image),
        Run::Reserved(reserved) => {
            let mut out = bare_run("image");
            out.width = finite(reserved.width);
            out.height = finite(reserved.height);
            Some(out)
        }
        Run::Unsupported => Some(bare_run("unsupported")),
    }
}

/// A text run of formatting `fmt` as measurement reads it.
pub(crate) fn measured_text_run(fmt: &RunFormatting) -> RunIn {
    formatted_run("text", fmt)
}

fn formatted_run(kind: &str, fmt: &RunFormatting) -> RunIn {
    let mut out = bare_run(kind);
    out.bold = fmt.bold.unwrap_or(false);
    out.italic = fmt.italic.unwrap_or(false);
    out.bold_cs = fmt.bold_cs;
    out.italic_cs = fmt.italic_cs;
    out.font_size = fmt.font_size.and_then(finite);
    out.font_size_cs = fmt.font_size_cs.and_then(finite);
    out.font_family = fmt.font_family.clone();
    out.font_slots = fmt.font_slots.as_ref().map(|slots| RunFontSlotsIn {
        ascii: slots.ascii.clone(),
        h_ansi: slots.h_ansi.clone(),
        east_asia: slots.east_asia.clone(),
        cs: slots.cs.clone(),
        hint: slots.hint.clone(),
    });
    out.complex_script = fmt.complex_script.unwrap_or(false);
    out.language = fmt.language.as_ref().map(|slots| RunLanguageSlotsIn {
        latin: slots.latin.clone(),
        east_asia: slots.east_asia.clone(),
        bidi: slots.bidi.clone(),
    });
    out.letter_spacing = fmt.letter_spacing.and_then(finite);
    out.all_caps = fmt.all_caps.unwrap_or(false);
    out.small_caps = fmt.small_caps.unwrap_or(false);
    out.horizontal_scale = fmt.horizontal_scale.and_then(finite);
    out.kerning_min_pt = fmt.kerning_min_pt.and_then(finite);
    out.word_features =
        ooxml_text::ligature_features(fmt.ligatures.as_deref(), fmt.contextual_alternates);
    out.superscript = fmt.superscript.unwrap_or(false);
    out.subscript = fmt.subscript.unwrap_or(false);
    out.hidden = fmt.hidden.unwrap_or(false);
    out.rtl = fmt.rtl.unwrap_or(false);
    out.snap_to_grid = fmt.snap_to_grid;
    out
}

fn bare_run(kind: &str) -> RunIn {
    RunIn {
        kind: kind.to_owned(),
        text: None,
        bold: false,
        italic: false,
        bold_cs: None,
        italic_cs: None,
        font_size: None,
        font_size_cs: None,
        font_family: None,
        font_slots: None,
        complex_script: false,
        language: None,
        letter_spacing: None,
        all_caps: false,
        small_caps: false,
        horizontal_scale: None,
        kerning_min_pt: None,
        word_features: Vec::new(),
        superscript: false,
        subscript: false,
        hidden: false,
        rtl: false,
        snap_to_grid: None,
        fallback: None,
        width: None,
        height: None,
        rotation_bounds: None,
        dist_top: None,
        dist_bottom: None,
        wrap_type: None,
        display_mode: None,
        position: None,
        baseline_depth: None,
    }
}

/// Word's line box around an inline picture includes its effect extent above and below.
fn inline_effect_extent(image: &ImageRun) -> f64 {
    if image.position.is_some() {
        return 0.0;
    }
    let side = |key: &str| {
        image
            .effect_extent
            .as_ref()
            .and_then(|extent| extent.get(key))
            .and_then(Value::as_f64)
            .filter(|value| value.is_finite() && *value > 0.0)
            .unwrap_or(0.0)
    };
    side("top") + side("bottom")
}

fn image_run(image: &ImageRun) -> Option<RunIn> {
    let mut out = bare_run("image");
    out.width = finite(image.width);
    out.height = finite(image.height).map(|height| height + inline_effect_extent(image) as f32);
    out.rotation_bounds = rotation_bounds_in(image.rotation_bounds.as_ref())?;
    out.dist_top = image.dist_top.and_then(finite);
    out.dist_bottom = image.dist_bottom.and_then(finite);
    out.wrap_type = image.wrap_type.clone();
    out.display_mode = image.display_mode.clone();
    out.position = image.position.as_ref().map(|_| serde::de::IgnoredAny);
    out.baseline_depth = image.baseline_depth.and_then(finite);
    Some(out)
}

/// Defers to the same derived `Deserialize` the envelope parse used, so
/// object, positional-sequence and rejected forms all behave as before.
fn rotation_bounds_in(bounds: Option<&Value>) -> Option<Option<RotationBoundsIn>> {
    match bounds {
        None => Some(None),
        Some(value) => Option::<RotationBoundsIn>::deserialize(value).ok(),
    }
}

const WIDENED_SLOTS: usize = 4096;

thread_local! {
    /// [`normalize_output`] results by `f32` bits, one per slot; an empty slot
    /// holds NaN bits, which are never looked up.
    static WIDENED: std::cell::RefCell<Box<[(u32, f64)]>> =
        std::cell::RefCell::new(vec![(u32::MAX, 0.0); WIDENED_SLOTS].into_boxed_slice());
}

fn normalize_output(value: f32) -> f64 {
    if !value.is_finite() {
        return f64::from(value);
    }
    let bits = value.to_bits();
    let slot = (bits.wrapping_mul(0x9e37_79b1) >> 20) as usize;
    WIDENED.with(|cache| {
        let mut cache = cache.borrow_mut();
        let entry = &mut cache[slot];
        if entry.0 != bits {
            let mut buffer = zmij::Buffer::new();
            let widened = serde_json::from_str(buffer.format_finite(value))
                .unwrap_or_else(|_| f64::from(value));
            *entry = (bits, widened);
        }
        entry.1
    })
}

fn extent_from_out(extent: ooxml_text::ParagraphExtentOut) -> crate::types::ParagraphExtent {
    crate::types::ParagraphExtent {
        lines: extent.lines.into_iter().map(row_from_out).collect(),
        total_height: normalize_output(extent.total_height),
    }
}

fn row_from_out(row: ooxml_text::TypesetRowOut) -> TypesetRow {
    TypesetRow {
        head_run: row.head_run as usize,
        head_char: row.head_char as usize,
        tail_run: row.tail_run as usize,
        tail_char: row.tail_char as usize,
        width: normalize_output(row.width),
        ascent: normalize_output(row.ascent),
        descent: normalize_output(row.descent),
        line_height: normalize_output(row.line_height),
        synthetic_fallback: None,
        left_offset: row.left_offset.map(normalize_output),
        right_offset: row.right_offset.map(normalize_output),
        segments: row.segments.map(|segments| {
            segments
                .into_iter()
                .map(|segment| TypesetRowSegment {
                    head_run: segment.head_run as usize,
                    head_char: segment.head_char as usize,
                    tail_run: segment.tail_run as usize,
                    tail_char: segment.tail_char as usize,
                    left_offset: normalize_output(segment.left_offset),
                    available_width: normalize_output(segment.available_width),
                    width: normalize_output(segment.width),
                })
                .collect()
        }),
        float_skip_before: row.float_skip_before.map(normalize_output),
        marker_tab_offset: row.marker_tab_offset.map(normalize_output),
        inline_list_marker: row.inline_list_marker.map(|marker| InlineListMarker {
            width: normalize_output(marker.width),
            advance: normalize_output(marker.advance),
            shape: marker.shape,
        }),
        run_advances: row.run_advances.map(|advances| {
            advances
                .into_iter()
                .map(|advance| TypesetRunAdvance {
                    run_index: Some(u64::from(advance.run_index)),
                    start_char: Some(u64::from(advance.start_char)),
                    end_char: Some(u64::from(advance.end_char)),
                    advance: Some(normalize_output(advance.advance)),
                    logical_order: Some(u64::from(advance.logical_order)),
                })
                .collect()
        }),
        cluster_advances: row.cluster_advances.map(|clusters| {
            clusters
                .into_iter()
                .map(|cluster| TypesetClusterAdvance {
                    run_index: Some(u64::from(cluster.run_index)),
                    start_char: Some(u64::from(cluster.start_char)),
                    end_char: Some(u64::from(cluster.end_char)),
                    advance: Some(normalize_output(cluster.advance)),
                    x_offset: Some(normalize_output(cluster.x_offset)),
                    bidi_level: Some(cluster.bidi_level),
                    logical_order: Some(u64::from(cluster.logical_order)),
                })
                .collect()
        }),
        bidi_slices: row.bidi_slices.map(|slices| {
            slices
                .into_iter()
                .map(|slice| TypesetBidiSlice {
                    run_index: Some(u64::from(slice.run_index)),
                    start_char: Some(u64::from(slice.start_char)),
                    end_char: Some(u64::from(slice.end_char)),
                    advance: Some(normalize_output(slice.advance)),
                    bidi_level: Some(slice.bidi_level),
                    visual_order: Some(u64::from(slice.visual_order)),
                    logical_order: Some(u64::from(slice.logical_order)),
                })
                .collect()
        }),
        glyph_runs: row.glyph_runs,
    }
}

#[cfg(test)]
mod parity_tests {
    use super::*;
    use crate::measure_blocks::measure_paragraph as measure_paragraph_entry;
    use crate::types::{BlockId, FieldRun, LayoutBlock, ParagraphExtent, TabRun, TextRun};
    use serde_json::json;
    use std::collections::BTreeMap;

    const FIXTURE: &[u8] =
        include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

    struct Fixture {
        config: MeasurementConfig,
    }

    fn fixture() -> Fixture {
        crate::clear_measure_fonts();
        let id = crate::register_measure_font(FIXTURE).expect("register fixture font");
        let mut font_chains = BTreeMap::new();
        for bold in 0..2 {
            for italic in 0..2 {
                font_chains.insert(format!("liberation sans|{bold}|{italic}"), vec![id]);
            }
        }
        Fixture {
            config: MeasurementConfig {
                font_chains,
                defaults: json!({ "fontSize": 12.0, "fontFamily": "Liberation Sans" }),
                compat: json!({}),
                authoritative_shaping: true,
            },
        }
    }

    #[test]
    fn docx_defaults_and_requested_ligatures_match_the_json_bridge() {
        crate::clear_measure_fonts();
        let font = crate::register_measure_font(include_bytes!(
            "../../../packages/fonts/assets/Carlito-Regular.ttf"
        ))
        .unwrap();
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("calibri|0|0".to_owned(), vec![font])]),
            defaults: json!({"fontFamily": "Calibri", "fontSize": 12}),
            compat: json!({}),
            authoritative_shaping: true,
        };
        let mut counts = Vec::new();
        for setting in [None, Some("none"), Some("standardContextual")] {
            let mut run = text_run("fi ti");
            if let Run::Text(run) = &mut run {
                run.fmt.ligatures = setting.map(str::to_owned);
            }
            let paragraph = paragraph(vec![run], None);
            let typed = measure_paragraph(&paragraph, 624.0, &config, Default::default()).unwrap();
            let json = legacy_measure(&paragraph, 624.0, &config, None, 0.0).unwrap();
            assert_eq!(typed, json);
            let runs = ooxml_text::unpack_glyph_runs(typed.lines[0].glyph_runs.as_deref().unwrap())
                .unwrap();
            counts.push(runs.iter().map(|run| run.glyphs.len()).sum::<usize>());
        }
        assert_eq!(counts[0], 5);
        assert_eq!(counts[1], counts[0]);
        assert!(counts[2] < counts[0]);
    }

    #[test]
    fn compatibility_mode_controls_justified_latin_space_shrink() {
        let fixture = fixture();
        let natural = 12.0 * (1139.0 / 128.0) + 3.0 * (569.0 / 128.0);
        for (mode, ratio, expected) in [
            (None, 0.15, 2),
            (Some(11), 0.15, 2),
            (Some(12), 0.15, 2),
            (Some(14), 0.15, 2),
            (Some(15), 0.15, 1),
            (Some(15), 0.22, 1),
            (Some(15), 0.26, 2),
            (Some(16), 0.15, 1),
        ] {
            let paragraph = paragraph(
                vec![text_run("000 000 000 000")],
                Some(crate::types::ParagraphAttrs {
                    alignment: Some("justify".to_owned()),
                    justification_mode: Some("both".to_owned()),
                    ..Default::default()
                }),
            );
            let config = MeasurementConfig {
                compat: json!({"compatibilityMode": mode}),
                ..fixture.config.clone()
            };
            let width = natural - ratio * 3.0 * (569.0 / 128.0);
            let typed = measure_paragraph(&paragraph, width, &config, Default::default()).unwrap();
            let json = legacy_measure(&paragraph, width, &config, None, 0.0).unwrap();
            assert_eq!(typed, json);
            assert_eq!(typed.lines.len(), expected, "mode {mode:?}, ratio {ratio}");
            if expected == 1 {
                assert!((typed.lines[0].width - width).abs() < 0.001);
            }
        }
    }

    #[test]
    fn justified_short_word_acceptance_matches_on_both_measure_paths() {
        let fixture = fixture();
        let (w0, sp) = (1139.0 / 128.0, 569.0 / 128.0);
        let paragraph = paragraph(
            vec![text_run("000 000 000 000 000 000 0")],
            Some(crate::types::ParagraphAttrs {
                alignment: Some("justify".to_owned()),
                justification_mode: Some("both".to_owned()),
                ..Default::default()
            }),
        );
        let config = MeasurementConfig {
            compat: json!({"compatibilityMode": 15}),
            ..fixture.config.clone()
        };
        for (overflow, expected) in [(0.5, 1), (0.85, 1), (1.25, 2)] {
            let width = 19.0 * w0 + 6.0 * sp - overflow * sp;
            let typed = measure_paragraph(&paragraph, width, &config, Default::default()).unwrap();
            assert_eq!(
                typed,
                legacy_measure(&paragraph, width, &config, None, 0.0).unwrap()
            );
            assert_eq!(typed.lines.len(), expected, "overflow {overflow}");
        }
    }

    #[test]
    fn compatibility_mode_controls_latin_soft_break_space_shrink() {
        let fixture = fixture();
        let paragraph = paragraph(
            vec![
                text_run("000 000 000 000"),
                Run::LineBreak(crate::types::LineBreakRun {
                    is_deletion: false,
                    pm_start: None,
                    pm_end: None,
                }),
                text_run("000"),
            ],
            Some(crate::types::ParagraphAttrs {
                alignment: Some("justify".to_owned()),
                justification_mode: Some("both".to_owned()),
                ..Default::default()
            }),
        );
        let width = 12.0 * (1139.0 / 128.0) + 0.85 * 3.0 * (569.0 / 128.0);
        for (mode, expected, limit) in [(14, 3, 0.0), (15, 2, 0.25)] {
            let config = MeasurementConfig {
                compat: json!({"compatibilityMode": mode}),
                ..fixture.config.clone()
            };
            let block = block_in(&paragraph, width).unwrap();
            assert_eq!(
                compat_in(&config.compat, &block)
                    .unwrap()
                    .space_shrink_limit,
                Some(limit)
            );
            let typed = measure_paragraph(&paragraph, width, &config, Default::default()).unwrap();
            assert_eq!(typed.lines.len(), expected, "mode {mode}");
            assert_eq!(typed.lines.last().unwrap().head_run, 2);
            assert_eq!(
                typed,
                legacy_measure(&paragraph, width, &config, None, 0.0).unwrap()
            );
            if mode == 15 {
                assert!((typed.lines[0].width - width).abs() < 0.001);
            }
        }
    }

    #[test]
    fn compatibility_mode_controls_decomposed_latin_space_shrink() {
        let fixture = fixture();
        for (name, runs, old_lines, old_limit) in [
            (
                "decomposed",
                vec![text_run("e\u{0301}00 000 000 000")],
                2,
                0.0,
            ),
            (
                "split accent",
                vec![text_run("e"), text_run("\u{0301}00 000 000 000")],
                2,
                0.0,
            ),
            (
                "non Latin run",
                vec![text_run("000 000 000 "), text_run("\u{03b1}00")],
                1,
                0.25,
            ),
        ] {
            let paragraph = paragraph(
                runs,
                Some(crate::types::ParagraphAttrs {
                    alignment: Some("justify".to_owned()),
                    justification_mode: Some("both".to_owned()),
                    ..Default::default()
                }),
            );
            let natural =
                measure_paragraph(&paragraph, 1000.0, &fixture.config, Default::default()).unwrap();
            assert_eq!(natural.lines.len(), 1);
            let width = natural.lines[0].width - 0.15 * 3.0 * (569.0 / 128.0);
            for (mode, expected, limit) in [(14, old_lines, old_limit), (15, 1, 0.25)] {
                let config = MeasurementConfig {
                    compat: json!({"compatibilityMode": mode}),
                    ..fixture.config.clone()
                };
                let block = block_in(&paragraph, width).unwrap();
                assert_eq!(
                    compat_in(&config.compat, &block)
                        .unwrap()
                        .space_shrink_limit,
                    Some(limit),
                    "{name}, mode {mode}"
                );
                let typed =
                    measure_paragraph(&paragraph, width, &config, Default::default()).unwrap();
                assert_eq!(typed.lines.len(), expected, "{name}, mode {mode}");
                assert_eq!(
                    typed,
                    legacy_measure(&paragraph, width, &config, None, 0.0).unwrap()
                );
                if expected == 1 {
                    assert!((typed.lines[0].width - width).abs() < 0.001);
                }
            }
        }
    }

    #[test]
    fn compatibility_mode_controls_currency_symbol_latin_space_shrink() {
        let fixture = fixture();
        let currency = "\u{20ac}00 \u{20b9}00 000 000";
        for (text, justification_mode, bidi, mode, expected, limit) in [
            (currency, "both", false, Some(14), 2, 0.0),
            (currency, "both", false, None, 2, 0.0),
            (currency, "both", false, Some(15), 1, 0.25),
            (
                "\u{20ac}00 \u{20b9}00 000 000\u{03b1}",
                "both",
                false,
                Some(14),
                1,
                0.25,
            ),
            (currency, "both", true, Some(14), 1, 0.25),
            (currency, "distribute", false, Some(14), 1, 0.25),
            ("\u{20cf}00 000 000 000", "both", false, Some(14), 2, 0.0),
            ("\u{2100}00 000 000 000", "both", false, Some(14), 1, 0.25),
        ] {
            let paragraph = paragraph(
                vec![text_run(text)],
                Some(crate::types::ParagraphAttrs {
                    alignment: Some("justify".to_owned()),
                    justification_mode: Some(justification_mode.to_owned()),
                    bidi: Some(bidi),
                    ..Default::default()
                }),
            );
            let natural =
                measure_paragraph(&paragraph, 1000.0, &fixture.config, Default::default()).unwrap();
            assert_eq!(natural.lines.len(), 1);
            let width = natural.lines[0].width - 0.15 * 3.0 * (569.0 / 128.0);
            let config = MeasurementConfig {
                compat: match mode {
                    Some(mode) => json!({"compatibilityMode": mode}),
                    None => json!({}),
                },
                ..fixture.config.clone()
            };
            let block = block_in(&paragraph, width).unwrap();
            assert_eq!(
                compat_in(&config.compat, &block)
                    .unwrap()
                    .space_shrink_limit,
                Some(limit),
                "{text:?}, {justification_mode}, bidi {bidi}, mode {mode:?}"
            );
            let typed = measure_paragraph(&paragraph, width, &config, Default::default()).unwrap();
            assert_eq!(
                typed.lines.len(),
                expected,
                "{text:?}, {justification_mode}, bidi {bidi}, mode {mode:?}"
            );
            assert_eq!(
                typed,
                legacy_measure(&paragraph, width, &config, None, 0.0).unwrap()
            );
            if expected == 1 {
                assert!((typed.lines[0].width - width).abs() < 0.001);
            }
        }
    }

    #[test]
    fn latin_space_shrink_accepts_combining_mark_ranges() {
        for (start, end) in [
            ('\u{0300}', '\u{036f}'),
            ('\u{1ab0}', '\u{1aff}'),
            ('\u{1dc0}', '\u{1dff}'),
            ('\u{20d0}', '\u{20ff}'),
            ('\u{fe20}', '\u{fe2f}'),
        ] {
            for mark in [start, end] {
                let paragraph = paragraph(vec![text_run(&format!("e{mark}"))], None);
                let block = block_in(&paragraph, 1000.0).unwrap();
                assert_eq!(
                    crate::docx_space_shrink_limit(&json!({"compatibilityMode": 14}), &block),
                    0.0,
                    "{mark:?}"
                );
            }
        }
    }

    #[test]
    fn latin_space_shrink_skips_textless_runs_only_when_text_is_present() {
        let compat = json!({"compatibilityMode": 14});
        for kind in ["lineBreak", "tab", "fieldBegin", "fieldEnd", "text"] {
            for rtl in [false, true] {
                let mut run = bare_run(kind);
                run.rtl = rtl;
                let mut block = BlockIn {
                    kind: "paragraph".to_owned(),
                    runs: vec![run],
                    attrs: None,
                };
                assert_eq!(
                    crate::docx_space_shrink_limit(&compat, &block),
                    if kind == "lineBreak" || rtl {
                        0.25
                    } else {
                        0.0
                    },
                    "textless {kind}, rtl {rtl}"
                );
                block.runs.push(run_in(&text_run("Latin")).unwrap());
                assert_eq!(
                    crate::docx_space_shrink_limit(&compat, &block),
                    0.0,
                    "Latin with {kind}, rtl {rtl}"
                );
                block.runs.last_mut().unwrap().rtl = true;
                assert_eq!(crate::docx_space_shrink_limit(&compat, &block), 0.25);
            }
        }
    }

    #[test]
    fn mode_14_scout_wraps_before_scenario() {
        crate::clear_measure_fonts();
        let id = crate::register_measure_font(include_bytes!(
            "../../../packages/fonts/assets/LiberationSerif-Regular.ttf"
        ))
        .unwrap();
        let text = concat!(
            "As there are no fixed effects, we add a constant, which measures the value ",
            "for the baseline scenario, while the condition fixed effects"
        );
        let paragraph = paragraph(
            vec![text_run(text)],
            Some(crate::types::ParagraphAttrs {
                alignment: Some("justify".to_owned()),
                justification_mode: Some("both".to_owned()),
                ..Default::default()
            }),
        );
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("times new roman|0|0".to_owned(), vec![id])]),
            defaults: json!({"fontFamily": "Times New Roman", "fontSize": 12}),
            compat: json!({"compatibilityMode": 14}),
            authoritative_shaping: true,
        };
        let typed = measure_paragraph(&paragraph, 624.0, &config, Default::default()).unwrap();
        let json = legacy_measure(&paragraph, 624.0, &config, None, 0.0).unwrap();
        assert_eq!(typed, json);
        let start = typed.lines[1].head_char;
        assert!(text[start..].starts_with("scenario,"));
        assert!(typed.lines[0].width <= 624.0);
    }

    #[test]
    fn measured_glyph_runs_match_the_json_path() {
        crate::clear_measure_fonts();
        let latin = crate::register_measure_font(FIXTURE).unwrap();
        let naskh = crate::register_measure_font(include_bytes!(
            "../../../packages/fonts/assets/NotoNaskhArabic-Regular.ttf"
        ))
        .unwrap();
        let chain = vec![latin, naskh];
        let config = MeasurementConfig {
            font_chains: BTreeMap::from([("liberation sans|0|0".to_owned(), chain)]),
            defaults: json!({"fontFamily": "Liberation Sans", "fontSize": 12}),
            compat: json!({}),
            authoritative_shaping: true,
        };
        let paragraph = paragraph(vec![text_run("abc سلام def مرحبا بالعالم")], None);
        for width in [1000.0, 60.0] {
            let typed = measure_paragraph(&paragraph, width, &config, Default::default()).unwrap();
            let json = legacy_measure(&paragraph, width, &config, None, 0.0).unwrap();
            assert_eq!(
                serde_json::to_string(&typed).unwrap(),
                serde_json::to_string(&json).unwrap()
            );
            let value = serde_json::to_value(&typed).unwrap();
            for line in value["lines"].as_array().unwrap() {
                let runs = line["glyphRuns"].as_str();
                assert!(runs.is_some_and(|runs| !runs.is_empty()), "{line}");
            }
        }
    }

    #[test]
    fn unmeasured_justification_modes_keep_space_shrink() {
        let fixture = fixture();
        for (justification_mode, bidi, text) in [
            ("distribute", false, "000 000 000 000"),
            ("thaiDistribute", false, "000 000 000 000"),
            ("both", true, "000 000 000 000"),
        ] {
            let paragraph = paragraph(
                vec![text_run(text)],
                Some(crate::types::ParagraphAttrs {
                    alignment: Some("justify".to_owned()),
                    justification_mode: Some(justification_mode.to_owned()),
                    bidi: Some(bidi),
                    ..Default::default()
                }),
            );
            let config = MeasurementConfig {
                compat: json!({"compatibilityMode": 14}),
                ..fixture.config.clone()
            };
            let width = 12.0 * (1139.0 / 128.0) + 0.8 * 3.0 * (569.0 / 128.0);
            let typed = measure_paragraph(&paragraph, width, &config, Default::default()).unwrap();
            assert_eq!(typed.lines.len(), 1);
            assert_eq!(
                typed,
                legacy_measure(&paragraph, width, &config, None, 0.0).unwrap()
            );
        }
    }

    fn text_run(text: &str) -> Run {
        Run::Text(TextRun {
            fmt: RunFormatting::default(),
            text: text.to_owned(),
            pm_start: None,
            pm_end: None,
            inline_sdt_widget: None,
        })
    }

    fn paragraph(runs: Vec<Run>, attrs: Option<crate::types::ParagraphAttrs>) -> ParagraphBlock {
        ParagraphBlock {
            sdt_groups: None,
            id: BlockId::Num(0.0),
            para_id: None,
            runs,
            attrs,
            pm_start: None,
            pm_end: None,
        }
    }

    fn legacy_envelope(
        paragraph: &ParagraphBlock,
        content_width: f64,
        config: &MeasurementConfig,
        floating_zones: Option<&[FloatingZone]>,
        cumulative_y: f64,
    ) -> String {
        let mut envelope = json!({
            "block": LayoutBlock::Paragraph(paragraph.clone()),
            "maxWidth": content_width,
            "fontChains": config.font_chains,
            "authoritativeShaping": config.authoritative_shaping,
        });
        let fields = envelope.as_object_mut().unwrap();
        if !config.defaults.is_null() {
            fields.insert("defaults".to_owned(), config.defaults.clone());
        }
        if !config.compat.is_null() {
            fields.insert("compat".to_owned(), config.compat.clone());
        }
        if let Some(zones) = floating_zones {
            fields.insert(
                "floatingZones".to_owned(),
                json!(
                    zones
                        .iter()
                        .map(|zone| {
                            json!({
                                "leftMargin": zone.left_margin,
                                "rightMargin": zone.right_margin,
                                "topY": zone.top_y,
                                "bottomY": zone.bottom_y,
                                "fullWidthBlock": zone.full_width_block,
                            })
                        })
                        .collect::<Vec<_>>()
                ),
            );
            fields.insert("paragraphYOffset".to_owned(), json!(cumulative_y));
        }
        envelope.to_string()
    }

    fn assert_parity(
        name: &str,
        block: &ParagraphBlock,
        content_width: f64,
        config: &MeasurementConfig,
        floating_zones: Option<&[FloatingZone]>,
        cumulative_y: f64,
    ) {
        let legacy = crate::measure_paragraph_json_resident(&legacy_envelope(
            block,
            content_width,
            config,
            floating_zones,
            cumulative_y,
        ))
        .ok()
        .and_then(|out| serde_json::from_str::<ParagraphExtent>(&out).ok());
        let typed = measure_paragraph(
            block,
            content_width,
            config,
            ParagraphMeasureContext {
                floating_zones,
                cumulative_y,
                in_table_cell: false,
            },
        );
        match (legacy, typed) {
            (Some(legacy), Some(typed)) => assert_eq!(
                serde_json::to_string(&legacy).unwrap(),
                serde_json::to_string(&typed).unwrap(),
                "{name}: extent differs"
            ),
            (None, None) => {}
            (legacy, typed) => {
                panic!("{name}: fallback divergence — legacy {legacy:?}, typed {typed:?}")
            }
        }
    }

    #[test]
    fn output_numbers_match_the_json_round_trip_exactly() {
        let mut corpus = vec![
            0.0,
            -0.0,
            f32::from_bits(1),
            f32::from_bits(0x8000_0001),
            f32::from_bits(0x007f_ffff),
            f32::from_bits(0x807f_ffff),
            f32::MIN_POSITIVE,
            -f32::MIN_POSITIVE,
            16.865234,
            -16.865234,
            3.9881866e36,
            -3.9881866e36,
            f32::MAX,
            f32::MIN,
        ];
        for base in [
            0x007f_ffff_u32,
            0x0080_0000,
            0x3f7f_ffff,
            0x3f80_0000,
            16.865234_f32.to_bits(),
            3.9881866e36_f32.to_bits(),
            0x7f7f_ffff,
        ] {
            for bits in base.saturating_sub(8)..=base.saturating_add(8) {
                corpus.push(f32::from_bits(bits));
                corpus.push(f32::from_bits(bits | 0x8000_0000));
            }
        }
        let mut bits = 0x8ad9_31e7_u32;
        for _ in 0..65_536 {
            bits = bits.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            corpus.push(f32::from_bits(bits));
        }
        let finite: Vec<f32> = corpus
            .into_iter()
            .filter(|value| value.is_finite())
            .collect();
        // The second pass reads the values the first one cached.
        for value in finite.iter().chain(finite.iter().rev()).copied() {
            let encoded = serde_json::to_string(&value).unwrap();
            let expected: f64 = serde_json::from_str(&encoded).unwrap();
            assert_eq!(
                normalize_output(value).to_bits(),
                expected.to_bits(),
                "{value:?} encoded as {encoded}"
            );
        }
        for value in [f32::NAN, f32::INFINITY, f32::NEG_INFINITY] {
            assert_eq!(
                normalize_output(value).to_bits(),
                f64::from(value).to_bits()
            );
        }
    }

    #[test]
    fn normalized_heights_keep_threshold_paragraphs_on_one_page() {
        let mut fixture = fixture();
        fixture.config.defaults = json!({ "fontSize": 11.0, "fontFamily": "Liberation Sans" });
        let first = paragraph(vec![text_run("Hello world")], None);
        let mut second = paragraph(vec![text_run("Hello world")], None);
        second.id = BlockId::Num(1.0);
        let mut blocks = vec![
            LayoutBlock::Paragraph(first),
            LayoutBlock::Paragraph(second),
        ];
        let measures =
            crate::measure_blocks::measure_blocks(&mut blocks, 624.0, &fixture.config).unwrap();
        let heights: Vec<f64> = measures
            .iter()
            .map(crate::measure_blocks::extent_height)
            .collect();
        let measured = blocks
            .into_iter()
            .zip(measures)
            .map(|(block, measure)| crate::types::MeasuredBlock { block, measure })
            .collect();
        let options = serde_json::from_value(json!({
            "pageSize": { "w": 624.0, "h": 33.730468375 },
            "margins": { "top": 0.0, "right": 0.0, "bottom": 0.0, "left": 0.0 }
        }))
        .unwrap();
        let mut input = crate::types::Input { measured, options };
        let layout = crate::compute_layout_input(&mut input).unwrap();
        assert_eq!(layout.pages.len(), 1);
        assert_eq!(heights, vec![16.865234, 16.865234]);
    }

    #[test]
    fn plain_wrapping_text_matches_the_json_path() {
        let fixture = fixture();
        let block = paragraph(
            vec![text_run("The quick brown fox jumps over the lazy dog")],
            None,
        );
        assert_parity("plain", &block, 200.0, &fixture.config, None, 0.0);
        let via_entry = measure_paragraph_entry(&block, 200.0, &fixture.config).unwrap();
        let via_typed =
            measure_paragraph(&block, 200.0, &fixture.config, Default::default()).unwrap();
        assert_eq!(
            serde_json::to_value(&via_entry).unwrap(),
            serde_json::to_value(&via_typed).unwrap(),
            "the production entry point must delegate to the typed core"
        );
    }

    #[test]
    fn cjk_and_bidi_runs_match_the_json_path() {
        let fixture = fixture();
        let attrs = crate::types::ParagraphAttrs {
            bidi: Some(true),
            ..Default::default()
        };
        let mut rtl = RunFormatting::default();
        rtl.rtl = Some(true);
        let runs = vec![
            text_run("שלום"),
            Run::Text(TextRun {
                fmt: rtl,
                text: " mixed 世界".to_owned(),
                pm_start: None,
                pm_end: None,
                inline_sdt_widget: None,
            }),
        ];
        assert_parity(
            "cjk-bidi",
            &paragraph(runs, Some(attrs)),
            240.0,
            &fixture.config,
            None,
            0.0,
        );
    }

    #[test]
    fn tab_stops_match_the_json_path() {
        let fixture = fixture();
        let attrs = crate::types::ParagraphAttrs {
            tabs: Some(vec![crate::types::TabStop {
                val: "end".to_owned(),
                pos: 4000.0,
                leader: None,
            }]),
            ..Default::default()
        };
        let runs = vec![
            text_run("before"),
            Run::Tab(TabRun {
                fmt: RunFormatting::default(),
                pm_start: None,
                pm_end: None,
                width: None,
                leader_glyphs: None,
            }),
            text_run("after the stop"),
        ];
        assert_parity(
            "tabs",
            &paragraph(runs, Some(attrs)),
            400.0,
            &fixture.config,
            None,
            0.0,
        );
    }

    #[test]
    fn list_marker_matches_the_json_path() {
        let fixture = fixture();
        let attrs = crate::types::ParagraphAttrs {
            list_marker: Some("7.".to_owned()),
            list_marker_font_family: Some("Liberation Sans".to_owned()),
            list_marker_font_size: Some(12.0),
            indent: Some(crate::types::ParagraphIndent {
                left: Some(20.0),
                right: None,
                first_line: None,
                hanging: None,
            }),
            default_tab_stop_twips: Some(720.0),
            ..Default::default()
        };
        assert_parity(
            "list-marker",
            &paragraph(vec![text_run("numbered item text")], Some(attrs)),
            220.0,
            &fixture.config,
            None,
            0.0,
        );
    }

    /// Marker tab offsets survive typed conversion with JSON-equivalent precision.
    #[test]
    fn list_marker_tab_overrun_matches_the_json_path() {
        let fixture = fixture();
        let attrs = crate::types::ParagraphAttrs {
            list_marker: Some("1.2.3.4.5.6.7.8.9".to_owned()),
            list_marker_font_family: Some("Liberation Sans".to_owned()),
            list_marker_font_size: Some(12.0),
            indent: Some(crate::types::ParagraphIndent {
                left: Some(113.4),
                right: None,
                first_line: None,
                hanging: Some(113.4),
            }),
            default_tab_stop_twips: Some(709.0),
            ..Default::default()
        };
        assert_parity(
            "list-marker-tab-overrun",
            &paragraph(
                vec![text_run(&"numbered item text ".repeat(20))],
                Some(attrs),
            ),
            400.0,
            &fixture.config,
            None,
            0.0,
        );
    }

    #[test]
    fn field_run_matches_the_json_path() {
        let fixture = fixture();
        let runs = vec![Run::Field(FieldRun {
            fmt: RunFormatting::default(),
            field_type: "PAGE".to_owned(),
            raw_type: None,
            instruction: None,
            fallback: Some("42".to_owned()),
            locked: false,
            nested_sequences: Vec::new(),
            pm_start: None,
            pm_end: None,
        })];
        assert_parity(
            "field",
            &paragraph(runs, None),
            150.0,
            &fixture.config,
            None,
            0.0,
        );
    }

    fn img_run(rotation_bounds: Value) -> Run {
        Run::Image(
            serde_json::from_value(json!({
                "src": "a.png",
                "width": 24.0,
                "height": 18.0,
                "displayMode": "inline",
                "rotationBounds": rotation_bounds,
            }))
            .unwrap(),
        )
    }

    #[test]
    fn inline_image_matches_the_json_path() {
        let fixture = fixture();
        let block = paragraph(
            vec![img_run(json!({ "width": 30.0, "height": 22.0 }))],
            None,
        );
        assert_parity("image", &block, 200.0, &fixture.config, None, 0.0);
    }

    /// serde's derived `Deserialize` also takes a struct from a positional
    /// sequence, so `[width, height]` bounds must measure identically.
    #[test]
    fn positional_sequence_rotation_bounds_match_the_json_path() {
        let fixture = fixture();
        for bounds in [json!([]), json!([30.0]), json!([30.0, 22.0])] {
            assert_parity(
                "image-seq-bounds",
                &paragraph(vec![img_run(bounds)], None),
                200.0,
                &fixture.config,
                None,
                0.0,
            );
        }
    }

    /// Absent and explicit-`null` bounds are not malformed: serde parses
    /// `null` into `None`, so both paths must keep measuring.
    #[test]
    fn absent_and_null_rotation_bounds_measure_on_both_paths() {
        let fixture = fixture();
        let bare = Run::Image(
            serde_json::from_value(json!({
                "src": "a.png",
                "width": 24.0,
                "height": 18.0,
                "displayMode": "inline",
            }))
            .unwrap(),
        );
        assert_parity(
            "image-no-bounds",
            &paragraph(vec![bare], None),
            200.0,
            &fixture.config,
            None,
            0.0,
        );
        let null = paragraph(vec![img_run(Value::Null)], None);
        assert_parity(
            "image-null-bounds",
            &null,
            200.0,
            &fixture.config,
            None,
            0.0,
        );
        assert!(measure_paragraph(&null, 200.0, &fixture.config, Default::default()).is_some());
    }

    /// Values the old envelope's serde pass rejected — a non-object bounds
    /// value, or an object with a non-number dimension — must fall back on
    /// both paths; the typed conversion may not quietly drop them and measure.
    #[test]
    fn malformed_rotation_bounds_fall_back_on_both_paths() {
        let fixture = fixture();
        for bounds in [
            json!(1),
            json!("bad"),
            json!(true),
            json!({ "width": "bad" }),
            json!({ "width": true }),
            json!({ "height": [] }),
            json!(["x"]),
            json!([1, "x"]),
            json!([1, 2, 3]),
        ] {
            let block = paragraph(vec![img_run(bounds.clone())], None);
            let legacy = crate::measure_paragraph_json_resident(&legacy_envelope(
                &block,
                200.0,
                &fixture.config,
                None,
                0.0,
            ))
            .ok()
            .and_then(|out| serde_json::from_str::<ParagraphExtent>(&out).ok());
            let typed = measure_paragraph(&block, 200.0, &fixture.config, Default::default());
            assert!(legacy.is_none(), "{bounds}: legacy must fall back");
            assert!(typed.is_none(), "{bounds}: typed must fall back");
        }
    }

    #[test]
    fn floating_zones_match_the_json_path() {
        let fixture = fixture();
        let zones = [FloatingZone {
            left_margin: 60.0,
            right_margin: 10.0,
            top_y: -5.0,
            bottom_y: 40.0,
            segments: Vec::new(),
            full_width_block: false,
        }];
        assert_parity(
            "zones",
            &paragraph(
                vec![text_run(
                    "flowing around a floating image with several words",
                )],
                None,
            ),
            260.0,
            &fixture.config,
            Some(&zones),
            12.0,
        );
    }

    #[test]
    fn unsupported_run_falls_back_on_both_paths() {
        let fixture = fixture();
        let block = paragraph(vec![Run::Unsupported, text_run("after")], None);
        assert_parity("unsupported", &block, 200.0, &fixture.config, None, 0.0);
    }

    struct Rng(u64);

    impl Rng {
        fn next(&mut self) -> u64 {
            let mut x = self.0;
            x ^= x << 13;
            x ^= x >> 7;
            x ^= x << 17;
            self.0 = x;
            x
        }
        fn below(&mut self, n: u64) -> u64 {
            self.next() % n
        }
        fn chance(&mut self, n: u64) -> bool {
            self.below(n) == 0
        }
    }

    const FAMILIES: [&str; 4] = ["Liberation Sans", "Arial", "MS Mincho", ""];
    const TEXTS: [&str; 8] = [
        "The quick brown fox jumps over the lazy dog",
        "short",
        "",
        " ",
        "\t\t",
        "\u{5e9}\u{5dc}\u{5d5}\u{5dd} mixed \u{627}\u{644}\u{639}",
        "\u{65e5}\u{672c}\u{8a9e}\u{306e}\u{30c6}\u{30ad}\u{30b9}\u{30c8}",
        "ligature ffi fi fl and combining e\u{301}",
    ];

    fn num(rng: &mut Rng) -> f64 {
        match rng.below(7) {
            0 => 0.0,
            1 => 1.0,
            2 => 12.0,
            3 => 720.0,
            4 => (rng.below(4000) as f64) / 16.0,
            5 => -((rng.below(400) as f64) / 8.0),
            _ => (rng.below(100_000) as f64) / 1000.0,
        }
    }

    fn maybe_num(rng: &mut Rng) -> Option<Value> {
        (!rng.chance(3)).then(|| json!(num(rng)))
    }

    fn maybe_bool(rng: &mut Rng) -> Option<Value> {
        (!rng.chance(3)).then(|| json!(rng.chance(2)))
    }

    fn maybe_str(rng: &mut Rng, pool: &[&str]) -> Option<Value> {
        (!rng.chance(3)).then(|| json!(pool[rng.below(pool.len() as u64) as usize]))
    }

    fn put(map: &mut serde_json::Map<String, Value>, key: &str, value: Option<Value>) {
        if let Some(value) = value {
            map.insert(key.to_owned(), value);
        }
    }

    /// `RunFormatting` is `#[serde(flatten)]`, so its fields sit at run level;
    /// nesting them under `fmt` would silently drop every one.
    fn formatting(rng: &mut Rng, target: &mut serde_json::Map<String, Value>) {
        put(target, "bold", maybe_bool(rng));
        put(target, "italic", maybe_bool(rng));
        put(target, "boldCs", maybe_bool(rng));
        put(target, "italicCs", maybe_bool(rng));
        put(target, "fontSize", maybe_num(rng));
        put(target, "fontSizeCs", maybe_num(rng));
        put(target, "fontFamily", maybe_str(rng, &FAMILIES));
        put(target, "complexScript", maybe_bool(rng));
        put(target, "letterSpacing", maybe_num(rng));
        put(target, "allCaps", maybe_bool(rng));
        put(target, "smallCaps", maybe_bool(rng));
        put(target, "horizontalScale", maybe_num(rng));
        put(target, "kerningMinPt", maybe_num(rng));
        put(
            target,
            "ligatures",
            maybe_str(rng, &["none", "standardContextual", "all"]),
        );
        put(target, "contextualAlternates", maybe_bool(rng));
        put(target, "superscript", maybe_bool(rng));
        put(target, "subscript", maybe_bool(rng));
        put(target, "hidden", maybe_bool(rng));
        put(target, "rtl", maybe_bool(rng));
        if !rng.chance(3) {
            let mut slots = serde_json::Map::new();
            put(&mut slots, "ascii", maybe_str(rng, &FAMILIES));
            put(&mut slots, "hAnsi", maybe_str(rng, &FAMILIES));
            put(&mut slots, "eastAsia", maybe_str(rng, &FAMILIES));
            put(&mut slots, "cs", maybe_str(rng, &FAMILIES));
            put(&mut slots, "hint", maybe_str(rng, &["eastAsia", "default"]));
            target.insert("fontSlots".to_owned(), Value::Object(slots));
        }
        if !rng.chance(4) {
            let mut lang = serde_json::Map::new();
            put(&mut lang, "latin", maybe_str(rng, &["en-US"]));
            put(&mut lang, "eastAsia", maybe_str(rng, &["ja-JP"]));
            put(&mut lang, "bidi", maybe_str(rng, &["he-IL"]));
            target.insert("language".to_owned(), Value::Object(lang));
        }
    }

    fn random_run(rng: &mut Rng) -> Value {
        let mut m = serde_json::Map::new();
        match rng.below(7) {
            0..=2 => {
                m.insert("kind".to_owned(), json!("text"));
                let text = TEXTS[rng.below(TEXTS.len() as u64) as usize];
                m.insert("text".to_owned(), json!(text));
                formatting(rng, &mut m);
            }
            3 => {
                m.insert("kind".to_owned(), json!("tab"));
                formatting(rng, &mut m);
            }
            4 => {
                m.insert("kind".to_owned(), json!("lineBreak"));
            }
            5 => {
                m.insert("kind".to_owned(), json!("field"));
                m.insert("fieldType".to_owned(), json!("PAGE"));
                put(&mut m, "fallback", maybe_str(rng, &["42", "", "iv"]));
                formatting(rng, &mut m);
            }
            _ => {
                m.insert("kind".to_owned(), json!("image"));
                m.insert("src".to_owned(), json!("a.png"));
                m.insert("width".to_owned(), json!(num(rng)));
                m.insert("height".to_owned(), json!(num(rng)));
                put(&mut m, "distTop", maybe_num(rng));
                put(&mut m, "distBottom", maybe_num(rng));
                put(&mut m, "wrapType", maybe_str(rng, &["inline", "square"]));
                put(&mut m, "displayMode", maybe_str(rng, &["inline", "block"]));
                if !rng.chance(3) {
                    m.insert("position".to_owned(), json!({ "behindDoc": false }));
                }
                if !rng.chance(3) {
                    let bounds = match rng.below(5) {
                        0 => json!({ "width": num(rng), "height": num(rng) }),
                        1 => json!([num(rng), num(rng)]),
                        2 => json!([]),
                        3 => Value::Null,
                        _ => json!({ "width": num(rng) }),
                    };
                    m.insert("rotationBounds".to_owned(), bounds);
                }
            }
        }
        Value::Object(m)
    }

    fn random_attrs(rng: &mut Rng) -> Value {
        let mut m = serde_json::Map::new();
        put(
            &mut m,
            "alignment",
            maybe_str(rng, &["left", "center", "both"]),
        );
        if !rng.chance(3) {
            let mut sp = serde_json::Map::new();
            put(&mut sp, "before", maybe_num(rng));
            put(&mut sp, "after", maybe_num(rng));
            put(&mut sp, "line", maybe_num(rng));
            put(&mut sp, "lineUnit", maybe_str(rng, &["px", "multiple"]));
            put(
                &mut sp,
                "lineRule",
                maybe_str(rng, &["auto", "exact", "atLeast"]),
            );
            m.insert("spacing".to_owned(), Value::Object(sp));
        }
        if !rng.chance(3) {
            let mut ind = serde_json::Map::new();
            put(&mut ind, "left", maybe_num(rng));
            put(&mut ind, "right", maybe_num(rng));
            put(&mut ind, "firstLine", maybe_num(rng));
            put(&mut ind, "hanging", maybe_num(rng));
            m.insert("indent".to_owned(), Value::Object(ind));
        }
        if !rng.chance(3) {
            let stops: Vec<Value> = (0..rng.below(4))
                .map(|_| {
                    let val = ["start", "end", "center", "decimal"][rng.below(4) as usize];
                    let pos = num(rng);
                    json!({ "val": val, "pos": pos })
                })
                .collect();
            m.insert("tabs".to_owned(), json!(stops));
        }
        put(&mut m, "bidi", maybe_bool(rng));
        put(&mut m, "defaultFontSize", maybe_num(rng));
        put(&mut m, "defaultFontFamily", maybe_str(rng, &FAMILIES));
        put(&mut m, "suppressEmptyParagraphHeight", maybe_bool(rng));
        put(
            &mut m,
            "listMarker",
            maybe_str(rng, &["1.", "\u{2022}", ""]),
        );
        put(&mut m, "listMarkerHidden", maybe_bool(rng));
        put(&mut m, "listMarkerFontFamily", maybe_str(rng, &FAMILIES));
        put(&mut m, "listMarkerFontSize", maybe_num(rng));
        put(
            &mut m,
            "listMarkerSuffix",
            maybe_str(rng, &["tab", "space"]),
        );
        put(&mut m, "defaultTabStopTwips", maybe_num(rng));
        Value::Object(m)
    }

    fn random_paragraph(rng: &mut Rng) -> Value {
        let runs: Vec<Value> = (0..1 + rng.below(4)).map(|_| random_run(rng)).collect();
        let mut m = serde_json::Map::new();
        m.insert("id".to_owned(), json!(0.0));
        m.insert("runs".to_owned(), json!(runs));
        if !rng.chance(4) {
            m.insert("attrs".to_owned(), random_attrs(rng));
        }
        Value::Object(m)
    }

    /// The `BlockIn` the legacy envelope actually delivered to the engine.
    fn legacy_block_in(paragraph: &ParagraphBlock) -> Option<ooxml_text::measure::BlockIn> {
        let envelope = json!({ "block": LayoutBlock::Paragraph(paragraph.clone()) }).to_string();
        let parsed: Value = serde_json::from_str(&envelope).ok()?;
        let source = parsed.get("block")?;
        let mut block = serde_json::from_value(source.clone()).ok()?;
        crate::apply_word_features(&mut block, source);
        Some(block)
    }

    fn legacy_measure(
        paragraph: &ParagraphBlock,
        content_width: f64,
        config: &MeasurementConfig,
        zones: Option<&[FloatingZone]>,
        cumulative_y: f64,
    ) -> Option<ParagraphExtent> {
        let envelope = legacy_envelope(paragraph, content_width, config, zones, cumulative_y);
        let extent = crate::measure_paragraph_json_resident(&envelope).ok()?;
        serde_json::from_str::<ParagraphExtent>(&extent).ok()
    }

    /// Randomised whole-surface differential. Every mapped field varies, so a
    /// dropped or mistyped mapping shows up as a `BlockIn` difference before it
    /// can reach measurement.
    #[test]
    fn randomised_paragraphs_match_the_json_path() {
        let fixture = fixture();
        let mut rng = Rng(0x2f6e_2b13);
        let mut measured = 0usize;
        let mut fell_back = 0usize;
        for case in 0..3000 {
            let spec = random_paragraph(&mut rng);
            let paragraph: ParagraphBlock =
                serde_json::from_value(spec.clone()).expect("generated paragraph parses");
            let width = [200.0_f64, 60.0, 1000.0, 13.5][rng.below(4) as usize];
            let size = [8.0_f64, 11.0, 12.0, 24.0][rng.below(4) as usize];
            let family = FAMILIES[rng.below(FAMILIES.len() as u64) as usize];
            let no_leading = rng.chance(2);
            let no_expand = rng.chance(2);
            let config = MeasurementConfig {
                font_chains: fixture.config.font_chains.clone(),
                defaults: json!({ "fontSize": size, "fontFamily": family }),
                compat: json!({
                    "noLeading": no_leading,
                    "doNotExpandShiftReturn": no_expand,
                }),
                authoritative_shaping: rng.chance(2),
            };
            let full_width = rng.chance(2);
            let zones = rng.chance(4).then(|| {
                vec![FloatingZone {
                    left_margin: 40.0,
                    right_margin: 8.0,
                    top_y: -4.0,
                    bottom_y: 60.0,
                    segments: Vec::new(),
                    full_width_block: full_width,
                }]
            });

            assert_eq!(
                legacy_block_in(&paragraph).map(|b| format!("{b:?}")),
                block_in(&paragraph, 600.0).map(|b| format!("{b:?}")),
                "case {case}: BlockIn differs for {spec}"
            );

            let legacy = legacy_measure(&paragraph, width, &config, zones.as_deref(), 12.0);
            let typed = measure_paragraph(
                &paragraph,
                width,
                &config,
                ParagraphMeasureContext {
                    floating_zones: zones.as_deref(),
                    cumulative_y: 12.0,
                    in_table_cell: false,
                },
            );
            match (&legacy, &typed) {
                (None, None) => fell_back += 1,
                (Some(a), Some(b)) => {
                    measured += 1;
                    assert_eq!(
                        serde_json::to_string(a).unwrap(),
                        serde_json::to_string(b).unwrap(),
                        "case {case}: extent differs for {spec}"
                    );
                }
                _ => panic!(
                    "case {case}: fallback differs (legacy {}, typed {}) for {spec}",
                    legacy.is_some(),
                    typed.is_some()
                ),
            }
        }
        assert!(measured > 500, "corpus measured only {measured} paragraphs");
        assert!(
            fell_back > 100,
            "corpus exercised only {fell_back} fallbacks"
        );
    }

    /// `serde_json` writes a non-finite float as `null`, which the envelope read
    /// back as absent. Every site that crosses the boundary must still do that.
    #[test]
    fn non_finite_numbers_match_the_json_path() {
        use crate::types::{ParagraphIndent, ParagraphSpacing};
        let fixture = fixture();
        for site in 0..24 {
            for value in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
                let mut fmt = RunFormatting::default();
                let mut attrs = crate::types::ParagraphAttrs::default();
                let mut spacing = ParagraphSpacing {
                    before: Some(2.0),
                    after: Some(3.0),
                    line: Some(1.0),
                    line_unit: Some("multiple".to_owned()),
                    line_rule: Some("auto".to_owned()),
                    ..ParagraphSpacing::default()
                };
                let mut indent = ParagraphIndent {
                    left: Some(4.0),
                    right: Some(2.0),
                    first_line: Some(6.0),
                    hanging: Some(0.0),
                };
                let mut tab = crate::types::TabStop {
                    val: "end".to_owned(),
                    pos: 2000.0,
                    leader: None,
                };
                let mut image: crate::types::ImageRun = serde_json::from_value(json!({
                    "src": "a.png", "width": 20.0, "height": 14.0,
                    "displayMode": "inline", "distTop": 1.0, "distBottom": 1.0,
                }))
                .unwrap();
                let mut cumulative_y = 10.0_f64;
                let mut zone = [40.0_f64, 8.0, -4.0, 60.0];
                let mut width = 200.0_f64;
                let mut with_image = false;
                let mut with_zones = false;

                let name = match site {
                    0 => {
                        fmt.font_size = Some(value);
                        "run.fontSize"
                    }
                    1 => {
                        fmt.font_size_cs = Some(value);
                        "run.fontSizeCs"
                    }
                    2 => {
                        fmt.letter_spacing = Some(value);
                        "run.letterSpacing"
                    }
                    3 => {
                        fmt.horizontal_scale = Some(value);
                        "run.horizontalScale"
                    }
                    4 => {
                        fmt.kerning_min_pt = Some(value);
                        "run.kerningMinPt"
                    }
                    5 => {
                        attrs.default_font_size = Some(value);
                        "attrs.defaultFontSize"
                    }
                    6 => {
                        attrs.list_marker = Some("1.".to_owned());
                        attrs.list_marker_font_size = Some(value);
                        "attrs.listMarkerFontSize"
                    }
                    7 => {
                        attrs.default_tab_stop_twips = Some(value);
                        "attrs.defaultTabStopTwips"
                    }
                    8 => {
                        spacing.before = Some(value);
                        attrs.spacing = Some(spacing);
                        "spacing.before"
                    }
                    9 => {
                        spacing.after = Some(value);
                        attrs.spacing = Some(spacing);
                        "spacing.after"
                    }
                    10 => {
                        spacing.line = Some(value);
                        attrs.spacing = Some(spacing);
                        "spacing.line"
                    }
                    11 => {
                        indent.left = Some(value);
                        attrs.indent = Some(indent);
                        "indent.left"
                    }
                    12 => {
                        indent.right = Some(value);
                        attrs.indent = Some(indent);
                        "indent.right"
                    }
                    13 => {
                        indent.first_line = Some(value);
                        attrs.indent = Some(indent);
                        "indent.firstLine"
                    }
                    14 => {
                        indent.hanging = Some(value);
                        attrs.indent = Some(indent);
                        "indent.hanging"
                    }
                    15 => {
                        tab.pos = value;
                        attrs.tabs = Some(vec![tab]);
                        "tab.pos"
                    }
                    16 => {
                        image.width = value;
                        with_image = true;
                        "image.width"
                    }
                    17 => {
                        image.height = value;
                        with_image = true;
                        "image.height"
                    }
                    18 => {
                        image.dist_top = Some(value);
                        with_image = true;
                        "image.distTop"
                    }
                    19 => {
                        image.dist_bottom = Some(value);
                        with_image = true;
                        "image.distBottom"
                    }
                    20 => {
                        cumulative_y = value;
                        with_zones = true;
                        "paragraphYOffset"
                    }
                    21 => {
                        zone[0] = value;
                        with_zones = true;
                        "zone.leftMargin"
                    }
                    22 => {
                        zone[2] = value;
                        with_zones = true;
                        "zone.topY"
                    }
                    _ => {
                        width = value;
                        "maxWidth"
                    }
                };

                let mut runs = vec![Run::Text(TextRun {
                    fmt,
                    text: "hello world wrapping across a few lines".to_owned(),
                    pm_start: None,
                    pm_end: None,
                    inline_sdt_widget: None,
                })];
                if with_image {
                    runs.push(Run::Image(image));
                }
                let block = paragraph(runs, Some(attrs));
                let zones = with_zones.then(|| {
                    vec![FloatingZone {
                        left_margin: zone[0],
                        right_margin: zone[1],
                        top_y: zone[2],
                        bottom_y: zone[3],
                        segments: Vec::new(),
                        full_width_block: false,
                    }]
                });
                assert_eq!(
                    legacy_block_in(&block).map(|b| format!("{b:?}")),
                    block_in(&block, 600.0).map(|b| format!("{b:?}")),
                    "{name} = {value}: BlockIn differs"
                );
                let legacy = legacy_measure(
                    &block,
                    width,
                    &fixture.config,
                    zones.as_deref(),
                    cumulative_y,
                );
                let typed = measure_paragraph(
                    &block,
                    width,
                    &fixture.config,
                    ParagraphMeasureContext {
                        floating_zones: zones.as_deref(),
                        cumulative_y,
                        in_table_cell: false,
                    },
                );
                match (&legacy, &typed) {
                    (None, None) => {}
                    (Some(a), Some(b)) => assert_eq!(
                        serde_json::to_string(a).unwrap(),
                        serde_json::to_string(b).unwrap(),
                        "{name} = {value}: extent differs"
                    ),
                    _ => panic!(
                        "{name} = {value}: fallback differs (legacy {}, typed {})",
                        legacy.is_some(),
                        typed.is_some()
                    ),
                }
            }
        }
    }

    /// serde's derived `Deserialize` also takes a struct from a positional
    /// sequence, so the envelope accepted these and the typed path must too.
    #[test]
    fn sequence_form_defaults_and_compat_match_the_json_path() {
        let base = fixture();
        let block = paragraph(vec![text_run("hello world")], None);
        for (name, defaults, compat) in [
            ("defaults-seq", json!([12.0, "Liberation Sans"]), json!({})),
            (
                "compat-seq",
                json!({ "fontSize": 12.0, "fontFamily": "Liberation Sans" }),
                json!([true, false]),
            ),
            (
                "compat-seq-one",
                json!({ "fontSize": 12.0, "fontFamily": "Liberation Sans" }),
                json!([true]),
            ),
            (
                "compat-seq-empty",
                json!({ "fontSize": 12.0, "fontFamily": "Liberation Sans" }),
                json!([]),
            ),
            ("defaults-null", Value::Null, json!({})),
            (
                "compat-null",
                json!({ "fontSize": 12.0, "fontFamily": "Liberation Sans" }),
                Value::Null,
            ),
            ("defaults-scalar", json!(3), json!({})),
            (
                "compat-scalar",
                json!({ "fontSize": 12.0, "fontFamily": "Liberation Sans" }),
                json!(3),
            ),
            (
                "defaults-missing-key",
                json!({ "fontSize": 12.0 }),
                json!({}),
            ),
            (
                "defaults-wrong-type",
                json!({ "fontSize": "big", "fontFamily": "Liberation Sans" }),
                json!({}),
            ),
            (
                "compat-wrong-type",
                json!({ "fontSize": 12.0, "fontFamily": "Liberation Sans" }),
                json!({ "noLeading": "yes" }),
            ),
        ] {
            let config = MeasurementConfig {
                font_chains: base.config.font_chains.clone(),
                defaults,
                compat,
                authoritative_shaping: true,
            };
            let legacy = legacy_measure(&block, 200.0, &config, None, 0.0);
            let typed = measure_paragraph(&block, 200.0, &config, Default::default());
            assert_eq!(
                legacy.is_some(),
                typed.is_some(),
                "{name}: fallback differs (legacy {}, typed {})",
                legacy.is_some(),
                typed.is_some()
            );
        }
    }
}
