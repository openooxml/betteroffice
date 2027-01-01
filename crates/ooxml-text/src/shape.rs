//! OpenType shaping via harfrust.
//!
//! One shaping call covers one run of uniform font/size/features. Script is
//! inferred from the text (harfrust's segment-property guess); callers that
//! already resolved bidi levels should pass the run direction explicitly via
//! [`shape_with_direction`]. Bidi reordering happens above this layer using
//! [`crate::bidi`] runs, so text handed in here is a single directional run.

use crate::family_metrics::{FamilyMetrics, family_cluster_advance};
use crate::font_store::{
    FontError, FontId, FontStore, MAX_CACHED_SHAPE_TEXT_BYTES, ShapeCacheKey, ShapeCacheKeyRef,
    covered_character,
};
use std::collections::BTreeMap;

/// One positioned glyph produced by shaping.
///
/// `cluster` is the byte index into the input text of the character (cluster)
/// this glyph belongs to — the glyph↔char mapping the display-list
/// `cluster_map` and hit-testing are built from.
///
/// Advances and offsets are scaled to `size` (same unit the caller passed,
/// e.g. CSS px or twips): `value_font_units * size / units_per_em`.
#[derive(Debug, Clone, Copy, PartialEq, serde::Serialize, serde::Deserialize)]
pub struct ShapedGlyph {
    pub glyph_id: u32,
    pub cluster: u32,
    pub x_advance: f32,
    pub x_offset: f32,
    pub y_offset: f32,
}

/// An OpenType feature setting, e.g. `(*b"liga", 0)` to disable ligatures or
/// `(*b"smcp", 1)` for small caps. Applied over the whole run.
#[derive(Debug, Clone, Copy, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
#[serde(try_from = "String", into = "String")]
pub struct ShapeFeature {
    pub tag: [u8; 4],
    pub value: u32,
}

impl From<ShapeFeature> for String {
    fn from(feature: ShapeFeature) -> Self {
        let tag = String::from_utf8_lossy(&feature.tag);
        if feature.value == 1 {
            tag.into_owned()
        } else {
            format!("{tag}={}", feature.value)
        }
    }
}

impl TryFrom<String> for ShapeFeature {
    type Error = &'static str;

    fn try_from(value: String) -> Result<Self, Self::Error> {
        let (tag, value) = value.split_once('=').unwrap_or((&value, "1"));
        Ok(Self {
            tag: tag
                .as_bytes()
                .try_into()
                .map_err(|_| "expected four-byte tag")?,
            value: value.parse().map_err(|_| "invalid feature value")?,
        })
    }
}

/// Direction to use when shaping a single bidi-level run.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ShapeDirection {
    /// Let the shaper infer from script, preserving the historical `shape` API.
    #[default]
    Auto,
    Ltr,
    Rtl,
}

/// The logical text on either side of a shaped range.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct ShapeContext<'a> {
    pub before: &'a str,
    pub after: &'a str,
}

/// Whether `character` is a Unicode nonspacing mark.
pub fn is_nonspacing_mark(character: char) -> bool {
    unicode_bidi::bidi_class(character) == unicode_bidi::BidiClass::NSM
}

/// Shape `text` with the given registered font, returning glyphs in visual
/// order with advances/offsets scaled to `size`.
///
/// Kerning and default OpenType features (GSUB ligatures, GPOS kerning) are
/// applied by the shaper; `features` overrides/extends them.
pub fn shape(
    store: &FontStore,
    font: FontId,
    text: &str,
    size: f32,
    features: &[ShapeFeature],
) -> Result<Vec<ShapedGlyph>, FontError> {
    shape_with_direction(store, font, text, size, features, ShapeDirection::Auto)
}

/// Shape `text` with an explicit resolved direction.
///
/// Use this for UBA level runs. It keeps neutral-only or script-mixed slices
/// from depending on the shaper's script-based direction guess.
pub fn shape_with_direction(
    store: &FontStore,
    font: FontId,
    text: &str,
    size: f32,
    features: &[ShapeFeature],
    direction: ShapeDirection,
) -> Result<Vec<ShapedGlyph>, FontError> {
    shape_with_properties(store, font, text, size, features, direction, None)
}

/// Shape with explicit direction and an optional BCP-47 language tag.
///
/// Language-sensitive OpenType substitutions (localized forms, for example)
/// must receive the same run language during measurement and display-list
/// shaping. Invalid/empty tags are ignored rather than reaching a font parser.
pub fn shape_with_properties(
    store: &FontStore,
    font: FontId,
    text: &str,
    size: f32,
    features: &[ShapeFeature],
    direction: ShapeDirection,
    language: Option<&str>,
) -> Result<Vec<ShapedGlyph>, FontError> {
    shape_in_context(
        store,
        font,
        text,
        size,
        features,
        direction,
        language,
        ShapeContext::default(),
    )
}

/// Shapes Word's optional features only in Latin, Greek and Cyrillic text.
pub fn shape_with_word_features(
    store: &FontStore,
    font: FontId,
    text: &str,
    size: f32,
    features: &[ShapeFeature],
    direction: ShapeDirection,
    language: Option<&str>,
) -> Result<Vec<ShapedGlyph>, FontError> {
    if features.is_empty() {
        return shape_with_properties(store, font, text, size, features, direction, language);
    }
    let mask = crate::word_metrics::word_typography_mask(text);
    if mask.iter().all(|enabled| *enabled) {
        return shape_with_properties(store, font, text, size, features, direction, language);
    }
    let unmodified: Vec<_> = features
        .iter()
        .copied()
        .filter(|feature| {
            !matches!(
                &feature.tag,
                b"liga" | b"clig" | b"hlig" | b"dlig" | b"calt"
            )
        })
        .collect();
    if mask.iter().all(|enabled| !*enabled) {
        return shape_with_properties(store, font, text, size, &unmodified, direction, language);
    }
    let mut ranges: Vec<(std::ops::Range<usize>, bool)> = Vec::new();
    for ((byte, ch), enabled) in text.char_indices().zip(mask) {
        if let Some((range, previous)) = ranges.last_mut()
            && *previous == enabled
        {
            range.end = byte + ch.len_utf8();
        } else {
            ranges.push((byte..byte + ch.len_utf8(), enabled));
        }
    }
    if direction == ShapeDirection::Rtl {
        ranges.reverse();
    }
    let mut result = Vec::new();
    for (range, enabled) in ranges {
        let mut glyphs = shape_with_properties(
            store,
            font,
            &text[range.clone()],
            size,
            if enabled { features } else { &unmodified },
            direction,
            language,
        )?;
        for glyph in &mut glyphs {
            glyph.cluster += range.start as u32;
        }
        result.extend(glyphs);
    }
    Ok(result)
}

/// Shape with [`shape_with_properties`], letting joining at the edges see the
/// text around `text`. Context selects joining forms only: it forms no
/// ligature and places no mark across the edge.
#[allow(clippy::too_many_arguments)]
pub fn shape_in_context(
    store: &FontStore,
    font: FontId,
    text: &str,
    size: f32,
    features: &[ShapeFeature],
    direction: ShapeDirection,
    language: Option<&str>,
    context: ShapeContext<'_>,
) -> Result<Vec<ShapedGlyph>, FontError> {
    let cache_view = (text.len() <= MAX_CACHED_SHAPE_TEXT_BYTES).then(|| ShapeCacheKeyRef {
        font,
        text,
        size_bits: size.to_bits(),
        features,
        direction: match direction {
            ShapeDirection::Auto => 0,
            ShapeDirection::Ltr => 1,
            ShapeDirection::Rtl => 2,
        },
        // Over-long tags are ignored by shaping below, so they are keyed as
        // absent rather than retained verbatim in cache keys.
        language: language.filter(|tag| tag.len() <= 128),
        before: context.before,
        after: context.after,
    });
    if let Some(glyphs) = cache_view.as_ref().and_then(|key| store.cached_shape(key)) {
        return Ok(glyphs);
    }
    let face = store
        .harfrust_face(font)?
        .ok_or_else(|| FontError::Parse("harfrust rejected font bytes".to_string()))?;

    let no_break_hyphen = if text.contains('\u{2011}') {
        covered_character(store, font, '\u{2011}')?.unwrap_or('\u{2011}')
    } else {
        '\u{2011}'
    };
    let mut buffer = harfrust::Buffer::new();
    if no_break_hyphen == '\u{2011}' {
        buffer.push_str(text);
    } else {
        for (byte, ch) in text.char_indices() {
            let codepoint = if ch == '\u{2011}' {
                no_break_hyphen
            } else {
                ch
            };
            buffer.push(codepoint as u32, byte as u32);
        }
    }
    buffer.set_pre_context(context.before);
    buffer.set_post_context(context.after);
    match direction {
        ShapeDirection::Auto => {}
        ShapeDirection::Ltr => buffer.set_direction(harfrust::Direction::LeftToRight),
        ShapeDirection::Rtl => buffer.set_direction(harfrust::Direction::RightToLeft),
    }
    if let Some(language) = language
        && language.len() <= 128
        && let Some(language) = harfrust::Language::new(language)
    {
        buffer.set_language(Some(language));
    }
    // Resolves the script (and, for `Auto`, the direction) the run shapes
    // with. The plan is compiled for exactly these properties and cached on
    // them.
    buffer.guess_segment_properties();

    let mut features: Vec<harfrust::Feature> = features
        .iter()
        .map(|f| harfrust::Feature::new(harfrust::Tag::new(&f.tag), f.value, ..))
        .collect();
    if buffer.script() == Some(harfrust::Script::HANGUL) {
        // Windows and rustybuzz leave `calt` off for the whole Hangul run.
        let calt = harfrust::Tag::new(b"calt");
        features.retain(|feature| feature.tag != calt);
        features.push(harfrust::Feature::new(calt, 0, ..));
    }

    let plan = store.shape_plan(
        font,
        buffer.direction(),
        buffer.script(),
        buffer.language(),
        &features,
    )?;
    let shaper = harfrust::ShaperFont::new(face);
    harfrust::shape(
        &shaper,
        &mut buffer,
        harfrust::ShapeOptions::new()
            .plan(Some(&plan))
            .features(&features),
    )
    .map_err(|error| FontError::Parse(error.to_string()))?;

    let upem = store.metrics(font)?.units_per_em as f32;
    let scale = size / upem;
    let horizontal = scale * store.advance_scale(font)?;

    let mut glyphs: Vec<_> = buffer
        .glyph_infos()
        .iter()
        .zip(buffer.glyph_positions())
        .map(|(info, pos)| ShapedGlyph {
            // sfnt outlines and advances exist for 16-bit ids only
            glyph_id: u16::try_from(info.glyph_id).map_or(0, u32::from),
            cluster: info.cluster,
            x_advance: pos.x_advance as f32 * horizontal,
            x_offset: pos.x_offset as f32 * horizontal,
            y_offset: pos.y_offset as f32 * scale,
        })
        .collect();
    if let Some(widths) = store.family_widths(font)? {
        apply_family_widths(&mut glyphs, text, size, widths, no_break_hyphen);
    }
    if let Some(view) = cache_view.as_ref() {
        let cache_key = ShapeCacheKey {
            font: view.font,
            text: view.text.to_owned(),
            size_bits: view.size_bits,
            features: view.features.to_vec(),
            direction: view.direction,
            language: view.language.map(ToOwned::to_owned),
            before: view.before.to_owned(),
            after: view.after.to_owned(),
        };
        store.cache_shape(cache_key, &glyphs);
    }
    Ok(glyphs)
}

fn apply_family_widths(
    glyphs: &mut [ShapedGlyph],
    text: &str,
    size: f32,
    widths: &FamilyMetrics,
    no_break_hyphen: char,
) {
    let mut clusters: BTreeMap<u32, (bool, Option<f32>)> = BTreeMap::new();
    for glyph in glyphs.iter() {
        let (has_advance, _) = clusters.entry(glyph.cluster).or_insert((false, None));
        *has_advance |= glyph.x_advance != 0.0;
    }
    let offsets: Vec<_> = clusters
        .keys()
        .map(|&offset| offset as usize)
        .chain(std::iter::once(text.len()))
        .collect();
    for bounds in offsets.windows(2) {
        if !clusters[&(bounds[0] as u32)].0 {
            continue;
        }
        let advance = text
            .get(bounds[0]..bounds[1])
            .and_then(|cluster| {
                if no_break_hyphen != '\u{2011}' && cluster.contains('\u{2011}') {
                    let substituted: String = cluster
                        .chars()
                        .map(|ch| {
                            if ch == '\u{2011}' {
                                no_break_hyphen
                            } else {
                                ch
                            }
                        })
                        .collect();
                    family_cluster_advance(widths, &substituted)
                } else {
                    family_cluster_advance(widths, cluster)
                }
            })
            .map(|advance| (advance * 1000.0).round());
        clusters.insert(
            bounds[0] as u32,
            (true, advance.map(|advance| advance * (size / 1000.0))),
        );
    }
    for glyph in glyphs {
        if let Some((_, Some(advance))) = clusters.get_mut(&glyph.cluster) {
            glyph.x_advance = *advance;
            *advance = 0.0;
        }
    }
}

pub(crate) fn is_default_ignorable(ch: char) -> bool {
    matches!(
        ch as u32,
        0x00AD
            | 0x034F
            | 0x061C
            | 0x115F..=0x1160
            | 0x17B4..=0x17B5
            | 0x180B..=0x180F
            | 0x200B..=0x200F
            | 0x202A..=0x202E
            | 0x2060..=0x206F
            | 0x3164
            | 0xFE00..=0xFE0F
            | 0xFEFF
            | 0xFFA0
            | 0xFFF0..=0xFFF8
            | 0x1BCA0..=0x1BCA3
            | 0x1D173..=0x1D17A
            | 0xE0000..=0xE0FFF
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::family_metrics::family_advance;

    const LIBERATION_SANS: &[u8] = include_bytes!("../tests/fonts/LiberationSans-Regular.ttf");
    const KOREAN: &[u8] = include_bytes!("../tests/fonts/NotoSansKR-Subset.otf");
    const CALT_ON: ShapeFeature = ShapeFeature {
        tag: *b"calt",
        value: 1,
    };

    #[test]
    fn hangul_word_spaces_keep_the_isolated_glyph_and_advance() {
        let mut store = FontStore::new();
        let font = store.register(KOREAN.to_vec()).unwrap();
        let space = shape(&store, font, " ", 16.0, &[]).unwrap()[0];
        let kern = |value| ShapeFeature {
            tag: *b"kern",
            value,
        };
        for features in [&[][..], &[kern(0)], &[kern(1)], &[CALT_ON]] {
            let glyphs = shape(&store, font, "한글 입력", 16.0, features).unwrap();
            let gap = glyphs[2];
            assert_eq!(gap.cluster, "한글".len() as u32);
            assert_eq!(gap.glyph_id, space.glyph_id, "{features:?}");
            assert_eq!(gap.x_advance, space.x_advance, "{features:?}");
        }
    }

    #[test]
    fn hangul_jamo_compose_to_the_same_glyph_as_the_syllable() {
        let mut store = FontStore::new();
        let font = store.register(KOREAN.to_vec()).unwrap();
        let jamo = "\u{1100}\u{1161}\u{11a8}";
        assert_eq!(
            shape(&store, font, jamo, 16.0, &[]).unwrap(),
            shape(&store, font, "각", 16.0, &[]).unwrap()
        );
    }

    #[test]
    fn latin_and_hangul_runs_use_distinct_plans_for_the_same_features() {
        let mut store = FontStore::new();
        let font = store.register(KOREAN.to_vec()).unwrap();
        let latin = shape(&store, font, "A한글 입력", 1000.0, &[CALT_ON]).unwrap();
        assert_eq!(store.shape_plan_len(), 1);
        assert_eq!(latin[3].x_advance, 280.0);
        let hangul = shape(&store, font, "한글 입력", 1000.0, &[CALT_ON]).unwrap();
        assert_eq!(store.shape_plan_len(), 2);
        assert_ne!(latin[3].glyph_id, hangul[2].glyph_id);
        shape(&store, font, "입력 한글", 1000.0, &[]).unwrap();
        assert_eq!(store.shape_plan_len(), 2);
    }

    #[test]
    fn mixed_clusters_skip_default_ignorables_but_keep_visible_hyphens() {
        let widths = crate::family_metrics::family_metrics("arial narrow", false, false).unwrap();
        let expected =
            (family_advance(widths, 'f').unwrap() + family_advance(widths, 'i').unwrap()) * 32.0;
        for ch in [
            '\u{00AD}',
            '\u{034F}',
            '\u{061C}',
            '\u{115F}',
            '\u{1160}',
            '\u{17B4}',
            '\u{17B5}',
            '\u{180B}',
            '\u{180F}',
            '\u{200B}',
            '\u{200F}',
            '\u{202A}',
            '\u{202E}',
            '\u{2060}',
            '\u{206F}',
            '\u{3164}',
            '\u{FE00}',
            '\u{FE0F}',
            '\u{FEFF}',
            '\u{FFA0}',
            '\u{FFF0}',
            '\u{FFF8}',
            '\u{1BCA0}',
            '\u{1BCA3}',
            '\u{1D173}',
            '\u{1D17A}',
            '\u{E0000}',
            '\u{E0FFF}',
            '-',
        ] {
            let mut glyphs = [
                ShapedGlyph {
                    glyph_id: 1,
                    cluster: 0,
                    x_advance: 10.0,
                    x_offset: 0.0,
                    y_offset: 0.0,
                },
                ShapedGlyph {
                    glyph_id: 2,
                    cluster: 0,
                    x_advance: 0.0,
                    x_offset: 0.0,
                    y_offset: 0.0,
                },
            ];
            apply_family_widths(&mut glyphs, &format!("f{ch}i"), 32.0, widths, '\u{2011}');
            let expected = expected
                + if ch == '-' {
                    family_advance(widths, ch).unwrap() * 32.0
                } else {
                    0.0
                };
            assert!((glyphs[0].x_advance - expected).abs() < 1e-4, "{ch:?}");
            assert_eq!(glyphs[1].x_advance, 0.0);
        }
    }

    #[test]
    fn table_clusters_assign_the_total_to_the_first_visual_glyph() {
        let widths = crate::family_metrics::family_metrics("arial narrow", false, false).unwrap();
        for rtl in [false, true] {
            let mut glyphs: Vec<_> = [0, 0, 2, 3]
                .into_iter()
                .map(|cluster| ShapedGlyph {
                    glyph_id: 1,
                    cluster,
                    x_advance: 7.0,
                    x_offset: 2.0,
                    y_offset: 3.0,
                })
                .collect();
            if rtl {
                glyphs.reverse();
            }
            apply_family_widths(&mut glyphs, "fiA\u{03A9}", 32.0, widths, '\u{2011}');
            let cluster: Vec<_> = glyphs.iter().filter(|glyph| glyph.cluster == 0).collect();
            let expected = (family_advance(widths, 'f').unwrap()
                + family_advance(widths, 'i').unwrap())
                * 32.0;
            assert!((cluster[0].x_advance - expected).abs() < 1e-4);
            assert_eq!(cluster[1].x_advance, 0.0);
            assert_eq!(
                glyphs
                    .iter()
                    .find(|glyph| glyph.cluster == 3)
                    .unwrap()
                    .x_advance,
                7.0
            );
            assert!(
                glyphs
                    .iter()
                    .all(|glyph| glyph.x_offset == 2.0 && glyph.y_offset == 3.0)
            );
        }
    }

    /// `Liberation Sans` with its `tag` table replaced.
    fn with_table(tag: &[u8; 4], edit: impl FnOnce(&[u8]) -> Vec<u8>) -> Vec<u8> {
        let mut bytes = LIBERATION_SANS.to_vec();
        let entry = (12..bytes.len())
            .step_by(16)
            .find(|&at| &bytes[at..at + 4] == tag)
            .unwrap();
        let field = |at: usize| u32::from_be_bytes(bytes[at..at + 4].try_into().unwrap());
        let (start, length) = (field(entry + 8) as usize, field(entry + 12) as usize);
        let table = edit(&bytes[start..start + length]);
        let offset = bytes.len() as u32;
        bytes[entry + 8..entry + 12].copy_from_slice(&offset.to_be_bytes());
        bytes[entry + 12..entry + 16].copy_from_slice(&(table.len() as u32).to_be_bytes());
        bytes.extend(table);
        bytes
    }

    #[test]
    fn fonts_without_a_usable_em_or_glyph_count_do_not_shape() {
        let patched = |tag, at: usize, value: u16| {
            with_table(tag, |table| {
                let mut table = table.to_vec();
                table[at..at + 2].copy_from_slice(&value.to_be_bytes());
                table
            })
        };
        for bytes in [
            patched(b"head", 18, 0),
            patched(b"head", 18, 15),
            patched(b"head", 18, 16_385),
            patched(b"head", 50, 2),
            patched(b"maxp", 2, 1),
            patched(b"maxp", 4, 0),
            with_table(b"maxp", |table| table[..5].to_vec()),
        ] {
            let mut store = FontStore::new();
            let font = store.register(bytes).unwrap();
            assert!(shape(&store, font, "AV", 16.0, &[]).is_err());
        }
    }

    #[test]
    fn a_character_mapped_past_the_last_glyph_id_shapes_as_missing() {
        let bytes = with_table(b"cmap", |_| {
            let mut table: Vec<u8> = [0u16, 1, 3, 10, 0, 12, 12, 0]
                .iter()
                .flat_map(|value| value.to_be_bytes())
                .collect();
            for value in [28u32, 0, 1, 0x41, 0x41, 65_537] {
                table.extend(value.to_be_bytes());
            }
            table
        });
        let mut store = FontStore::new();
        let font = store.register(bytes).unwrap();
        let glyphs = shape(&store, font, "A", 16.0, &[]).unwrap();
        assert_eq!(glyphs.iter().map(|g| g.glyph_id).collect::<Vec<_>>(), [0]);
        assert!(!store.covers(font, 'A').unwrap());
    }

    #[test]
    fn plans_for_oversized_feature_lists_are_not_kept() {
        let mut store = FontStore::new();
        let font = store.register(LIBERATION_SANS.to_vec()).unwrap();
        let feature = ShapeFeature {
            tag: *b"kern",
            value: 1,
        };
        shape(&store, font, "AV", 16.0, &vec![feature; 65]).unwrap();
        assert_eq!(store.shape_plan_len(), 0);
    }

    #[test]
    fn new_outlines_drop_shaped_runs_and_plans() {
        let mut store = FontStore::new();
        let font = store.register(KOREAN.to_vec()).unwrap();
        shape(&store, font, "\u{ac00}", 16.0, &[]).unwrap();
        assert_eq!((store.shape_cache_len(), store.shape_plan_len()), (1, 1));
        store.update_outlines(font, KOREAN.to_vec()).unwrap();
        assert_eq!((store.shape_cache_len(), store.shape_plan_len()), (0, 0));
    }

    #[test]
    fn runs_with_the_same_properties_share_one_plan() {
        let mut store = FontStore::new();
        let font = store.register(LIBERATION_SANS.to_vec()).unwrap();
        for text in ["first run", "second run"] {
            shape_with_properties(
                &store,
                font,
                text,
                16.0,
                &[],
                ShapeDirection::Ltr,
                Some("en-US"),
            )
            .unwrap();
        }
        assert_eq!(
            store.shape_plan_len(),
            1,
            "different text with the same properties reuses the plan"
        );
        shape_with_properties(
            &store,
            font,
            "third run",
            16.0,
            &[],
            ShapeDirection::Rtl,
            Some("en-US"),
        )
        .unwrap();
        assert_eq!(
            store.shape_plan_len(),
            2,
            "a different direction is a distinct plan"
        );
        shape_with_properties(
            &store,
            font,
            "fourth run",
            16.0,
            &[ShapeFeature {
                tag: *b"kern",
                value: 0,
            }],
            ShapeDirection::Rtl,
            Some("en-US"),
        )
        .unwrap();
        assert_eq!(
            store.shape_plan_len(),
            3,
            "different features are a distinct plan"
        );
    }

    #[test]
    fn each_language_shapes_with_its_own_plan() {
        let korean = || {
            let mut store = FontStore::new();
            let font = store.register(KOREAN.to_vec()).unwrap();
            (store, font)
        };
        let ids = |(store, font): &(FontStore, FontId), language| -> Vec<u32> {
            let direction = ShapeDirection::Ltr;
            shape_with_properties(store, *font, "A0.", 16.0, &[], direction, language)
                .unwrap()
                .iter()
                .map(|glyph| glyph.glyph_id)
                .collect()
        };
        let languages = [None, Some("ko-KR")];
        let alone = languages.map(|language| ids(&korean(), language));
        assert_ne!(alone[0], alone[1]);
        let shared = korean();
        assert_eq!(languages.map(|language| ids(&shared, language)), alone);
    }

    #[test]
    fn first_shape_caches_and_repeats_reuse_the_resident_entry() {
        let mut store = FontStore::new();
        let font = store.register(LIBERATION_SANS.to_vec()).unwrap();
        let first = shape_with_properties(
            &store,
            font,
            "resident shaping",
            16.0,
            &[],
            ShapeDirection::Ltr,
            Some("en-US"),
        )
        .unwrap();
        assert_eq!(
            store.shape_cache_len(),
            1,
            "a run caches on the first shape"
        );
        let second = shape_with_properties(
            &store,
            font,
            "resident shaping",
            16.0,
            &[],
            ShapeDirection::Ltr,
            Some("en-US"),
        )
        .unwrap();
        assert_eq!(second, first);
        assert_eq!(store.shape_cache_len(), 1);

        shape_with_direction(
            &store,
            font,
            "resident shaping",
            16.0,
            &[],
            ShapeDirection::Rtl,
        )
        .unwrap();
        assert_eq!(
            store.shape_cache_len(),
            2,
            "a different direction is a distinct entry"
        );
    }
}
