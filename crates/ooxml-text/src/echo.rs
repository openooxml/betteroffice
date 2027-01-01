//! Typing echo model: the shaping facts a host needs to place glyphs exactly
//! where [`crate::shape`] would put them for simple left-to-right text, so a
//! keystroke can paint before the engine relays out.
//!
//! For one font at one shaping size, each alphabet character gets its isolated
//! glyph and advance in font or width-table units, and every ordered pair gets
//! the advance change shaping applies to the left one (pair kerning). Pairs
//! whose shaping is not two independent glyphs (ligatures, contextual forms,
//! glyph offsets) are reported unsafe. A host's advance in pixels is then
//! `(advance + pair) as f32 * horizontal`, the same product shaping computes.

use std::collections::{BTreeSet, HashMap};
use std::mem::discriminant;

use serde::Serialize;

use read_fonts::tables::gpos::{Gpos, PositionLookup, PositionSubtables};
use read_fonts::tables::gsub::{
    AlternateSubst, ChainedSequenceContext, Gsub, LigatureSubst, ReverseChainSingleSubst,
    SequenceContext, SingleSubst, SubstitutionLookup, SubstitutionSubtables,
};
use read_fonts::tables::layout::CoverageTable;
use read_fonts::types::{GlyphId, Tag};
use read_fonts::{FontRef, ReadError, TableProvider};

use crate::font_store::{FontError, FontId, FontStore, covered_character};
use crate::shape::{ShapeDirection, ShapedGlyph, shape_with_properties};
use crate::word_metrics::kern_features;

/// Layout table entries the model reads before it declines a font: far above any real
/// font, while a damaged one can claim billions.
const MAX_LAYOUT_STEPS: usize = 1 << 17;

/// The echo model of one font at one shaping size. Indices refer to the
/// alphabet's characters in order.
#[derive(Debug, Clone, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EchoGlyphSet {
    /// Pixels per advance unit, as shaping scales advances.
    pub horizontal: f32,
    /// Isolated glyph per character; 0 when the font cannot echo it.
    pub glyph_ids: Vec<u32>,
    /// Isolated advance per character, in font or width-table units.
    pub advances: Vec<i32>,
    /// `[left, right, units]` for every pair whose left advance changes.
    pub kerning: Vec<[i32; 3]>,
    /// `[left, right]` pairs that do not shape as two independent glyphs.
    pub unsafe_pairs: Vec<[u32; 2]>,
}

/// Builds the echo model of `font` at `size` for `alphabet`, shaped with the
/// kerning gate `kern` exactly as a run with that gate shapes.
pub fn echo_glyph_set(
    store: &FontStore,
    font: FontId,
    size: f32,
    kern: bool,
    alphabet: &[char],
) -> Result<EchoGlyphSet, FontError> {
    echo_glyph_set_with_language(store, font, size, kern, None, alphabet)
}

/// [`echo_glyph_set`] for a run shaped with the BCP-47 `language` tag, which
/// selects the font's language-specific forms as the run's shaping does.
pub fn echo_glyph_set_with_language(
    store: &FontStore,
    font: FontId,
    size: f32,
    kern: bool,
    language: Option<&str>,
    alphabet: &[char],
) -> Result<EchoGlyphSet, FontError> {
    echo_glyph_set_extending(store, font, size, kern, language, alphabet, 0)
}

/// [`echo_glyph_set_with_language`] for an `alphabet` whose first `known` characters an
/// earlier set of the same font, size, gate and language already paired with one another.
/// Every character is shaped alone again (the isolated glyphs and advances cover the whole
/// alphabet), but only pairs with a character from `known` on are shaped, so `kerning` and
/// `unsafe_pairs` hold those pairs (and every ligature barrier) for the caller to add to the
/// earlier set's. Shaping a pair costs the pair sequence, which grows with the square of the
/// alphabet; an alphabet that gains a few characters pays only for them.
pub fn echo_glyph_set_extending(
    store: &FontStore,
    font: FontId,
    size: f32,
    kern: bool,
    language: Option<&str>,
    alphabet: &[char],
    known: usize,
) -> Result<EchoGlyphSet, FontError> {
    let features = kern_features(kern);
    let upem = store.metrics(font)?.units_per_em as f32;
    let scale = size / upem;
    let horizontal = if store.family_widths(font)?.is_some() {
        size / 1000.0
    } else {
        scale * store.advance_scale(font)?
    };
    let shape = |text: &str| {
        shape_with_properties(
            store,
            font,
            text,
            size,
            &features,
            ShapeDirection::Ltr,
            language,
        )
    };
    let units = |glyph: &ShapedGlyph| {
        let value = (glyph.x_advance / horizontal).round() as i32;
        (horizontal > 0.0
            && glyph.x_offset == 0.0
            && glyph.y_offset == 0.0
            && value as f32 * horizontal == glyph.x_advance)
            .then_some(value)
    };

    let mut glyph_ids = vec![0; alphabet.len()];
    let mut advances = vec![0; alphabet.len()];
    for (index, ch) in alphabet.iter().enumerate() {
        if covered_character(store, font, *ch)?.is_none() {
            continue;
        }
        let glyphs = shape(&ch.to_string())?;
        if let [glyph] = glyphs.as_slice()
            && glyph.glyph_id != 0
            && let Some(value) = units(glyph)
        {
            glyph_ids[index] = glyph.glyph_id;
            advances[index] = value;
        }
    }
    let ligature_pairs = shaping_barriers(store, font, alphabet, &mut glyph_ids, kern)?;
    let supported: Vec<usize> = (0..alphabet.len())
        .filter(|&index| glyph_ids[index] != 0)
        .collect();

    let mut pairs: HashMap<(usize, usize), Option<i32>> = HashMap::new();
    let sequence: Vec<usize> = if known == 0 {
        pair_sequence(supported.len())
            .into_iter()
            .map(|index| supported[index])
            .collect()
    } else {
        extension_sequence(&supported, known)
    };
    if sequence.len() > 1 {
        let mut text = String::with_capacity(sequence.len() * 2);
        let mut offsets = Vec::with_capacity(sequence.len());
        for &index in &sequence {
            offsets.push(text.len() as u32);
            text.push(alphabet[index]);
        }
        let glyphs = shape(&text)?;
        let mut clusters: HashMap<u32, Vec<&ShapedGlyph>> = HashMap::new();
        for glyph in &glyphs {
            clusters.entry(glyph.cluster).or_default().push(glyph);
        }
        let shaped: Vec<Option<i32>> = sequence
            .iter()
            .zip(&offsets)
            .map(
                |(&index, offset)| match clusters.get(offset).map(Vec::as_slice) {
                    Some([glyph]) if glyph.glyph_id == glyph_ids[index] => units(glyph),
                    _ => None,
                },
            )
            .collect();
        for position in 0..sequence.len() - 1 {
            let delta = shaped[position]
                .zip(shaped[position + 1])
                .map(|(value, _)| value - advances[sequence[position]]);
            record(
                &mut pairs,
                (sequence[position], sequence[position + 1]),
                delta,
            );
        }
        // a glyph that ligates with its other neighbour in the sequence says nothing about this pair;
        // a letter keeps the pair shaped alone under the script the sequence resolved to
        let mut failed: Vec<_> = pairs
            .iter()
            .filter(|&(&(left, right), delta)| {
                delta.is_none()
                    && (alphabet[left].is_alphabetic() || alphabet[right].is_alphabetic())
            })
            .map(|(&key, _)| key)
            .collect();
        failed.sort_unstable();
        for (left, right) in failed {
            let text: String = [alphabet[left], alphabet[right]].into_iter().collect();
            let glyphs = shape(&text)?;
            if let [first, second] = glyphs.as_slice()
                && first.cluster == 0
                && second.cluster == alphabet[left].len_utf8() as u32
                && first.glyph_id == glyph_ids[left]
                && second.glyph_id == glyph_ids[right]
                && units(second) == Some(advances[right])
                && let Some(value) = units(first)
            {
                pairs.insert((left, right), Some(value - advances[left]));
            }
        }
    }

    let mut kerning = Vec::new();
    let mut unsafe_pairs = Vec::new();
    let mut keys: Vec<_> = pairs.keys().copied().collect();
    keys.sort_unstable();
    for key in keys {
        match pairs[&key] {
            Some(0) => {}
            Some(delta) => kerning.push([key.0 as i32, key.1 as i32, delta]),
            None => unsafe_pairs.push([key.0 as u32, key.1 as u32]),
        }
    }
    unsafe_pairs.extend(ligature_pairs);
    unsafe_pairs.sort_unstable();
    unsafe_pairs.dedup();
    Ok(EchoGlyphSet {
        horizontal,
        glyph_ids,
        advances,
        kerning,
        unsafe_pairs,
    })
}

fn spend(steps: &mut usize, count: usize) -> Result<(), ()> {
    *steps = steps.checked_sub(count).ok_or(())?;
    Ok(())
}

/// Whether the subtables of an extension lookup are of one type. `read-fonts` reads
/// them all as the type of the first, shaping reads each as its own.
fn one_type<T>(mut subtables: impl Iterator<Item = Result<T, ReadError>>) -> bool {
    let first = match subtables.next() {
        Some(Ok(first)) => first,
        Some(Err(_)) => return false,
        None => return true,
    };
    subtables.all(|next| next.is_ok_and(|next| discriminant(&next) == discriminant(&first)))
}

/// A list of a layout table, `None` where the table has none: then no lookup applies.
fn listed<T>(list: Result<T, ReadError>) -> Result<Option<T>, ()> {
    match list {
        Ok(list) => Ok(Some(list)),
        Err(ReadError::NullOffset) => Ok(None),
        Err(_) => Err(()),
    }
}

fn shaping_barriers(
    store: &FontStore,
    font: FontId,
    alphabet: &[char],
    glyph_ids: &mut [u32],
    kern: bool,
) -> Result<BTreeSet<[u32; 2]>, FontError> {
    // pairs whose left glyph starts a ligature that continues with the right glyph
    let mut ligatures = BTreeSet::new();
    let Ok(face) = FontRef::new(store.font_bytes(font)?) else {
        glyph_ids.fill(0);
        return Ok(ligatures);
    };
    if face.table_data(Tag::new(b"morx")).is_some() || face.table_data(Tag::new(b"trak")).is_some()
    {
        glyph_ids.fill(0);
        return Ok(ligatures);
    }
    if let Ok(table) = face.gpos()
        && contextual_positioning(&table, alphabet, glyph_ids, kern)
    {
        glyph_ids.fill(0);
        return Ok(ligatures);
    }
    let Ok(table) = face.gsub() else {
        return Ok(ligatures);
    };
    if table.feature_variations().is_some() {
        glyph_ids.fill(0);
        return Ok(ligatures);
    }
    let nominal: Vec<_> = alphabet
        .iter()
        .map(|&ch| match covered_character(store, font, ch)? {
            Some(ch) => store.glyph_id(font, ch),
            None => Ok(None),
        })
        .collect::<Result<_, _>>()?;
    if gsub_barriers(&table, alphabet, &nominal, glyph_ids, kern, &mut ligatures).is_err() {
        glyph_ids.fill(0);
    }
    Ok(ligatures)
}

/// Walks the GSUB lookups shaping applies to echoable single glyphs: records
/// the pairs a ligature continues, and clears the glyphs a contextual or
/// single/multiple/alternate lookup rewrites. `Err` means a table could not be
/// read, which declines the whole font as unechoable.
fn gsub_barriers(
    table: &Gsub<'_>,
    alphabet: &[char],
    nominal: &[Option<u16>],
    glyph_ids: &mut [u32],
    kern: bool,
    ligatures: &mut BTreeSet<[u32; 2]>,
) -> Result<(), ()> {
    let (Some(script_list), Some(feature_list), Some(lookup_list)) = (
        listed(table.script_list())?,
        listed(table.feature_list())?,
        listed(table.lookup_list())?,
    ) else {
        return Ok(());
    };
    let mut steps = MAX_LAYOUT_STEPS;
    let mut required = BTreeSet::new();
    for index in 0..script_list.script_count() {
        let Ok(record) = script_list.get(index) else {
            continue;
        };
        let script = &*record;
        spend(&mut steps, script.lang_sys_records().len())?;
        if let Some(Ok(language)) = script.default_lang_sys() {
            let feature = language.required_feature_index();
            if feature != 0xFFFF {
                required.insert(feature);
            }
        }
        for language_record in script.lang_sys_records() {
            if let Ok(language) = language_record.lang_sys(script.offset_data()) {
                let feature = language.required_feature_index();
                if feature != 0xFFFF {
                    required.insert(feature);
                }
            }
        }
    }
    let feature_data = feature_list.offset_data();
    let mut lookups = BTreeSet::new();
    for index in 0..feature_list.feature_count() {
        let Some(record) = feature_list.feature_records().get(index as usize) else {
            continue;
        };
        let Ok(feature) = record.feature(feature_data) else {
            continue;
        };
        let active = default_echo_feature(record.feature_tag().to_be_bytes(), alphabet, kern)
            || required.contains(&index);
        if active {
            spend(&mut steps, feature.lookup_list_indices().len())?;
            lookups.extend(feature.lookup_list_indices().iter().map(|i| i.get()));
        }
    }
    let lookup_offsets = lookup_list.lookups();
    for index in lookups {
        let lookup = lookup_offsets.get(index as usize).map_err(|_| ())?;
        if let SubstitutionLookup::Extension(extension) = &lookup {
            spend(&mut steps, extension.subtables().len())?;
            if !one_type(extension.subtables().iter()) {
                return Err(());
            }
        }
        let subtables = lookup.subtables().map_err(|_| ())?;
        match subtables {
            SubstitutionSubtables::EmptyExtension => {}
            SubstitutionSubtables::Ligature(set) => {
                for index in 0..set.len() {
                    let subtable = set.get(index).map_err(|_| ())?;
                    ligature_barriers(&subtable, &mut steps, nominal, glyph_ids, ligatures)?;
                }
            }
            SubstitutionSubtables::Contextual(set) => {
                for index in 0..set.len() {
                    let subtable = set.get(index).map_err(|_| ())?;
                    context_barriers(&subtable, &mut steps, nominal, glyph_ids)?;
                }
            }
            SubstitutionSubtables::ChainContextual(set) => {
                for index in 0..set.len() {
                    let subtable = set.get(index).map_err(|_| ())?;
                    chained_context_barriers(&subtable, &mut steps, nominal, glyph_ids)?;
                }
            }
            SubstitutionSubtables::Reverse(set) => {
                for index in 0..set.len() {
                    let subtable = set.get(index).map_err(|_| ())?;
                    reverse_barriers(&subtable, &mut steps, nominal, glyph_ids)?;
                }
            }
            SubstitutionSubtables::Single(set) => {
                for index in 0..set.len() {
                    let subtable = set.get(index).map_err(|_| ())?;
                    let coverage = match &subtable {
                        SingleSubst::Format1(t) => t.coverage(),
                        SingleSubst::Format2(t) => t.coverage(),
                        SingleSubst::Format3(t) => t.coverage(),
                        SingleSubst::Format4(t) => t.coverage(),
                    }
                    .map_err(|_| ())?;
                    clear_covering(&coverage, &mut steps, nominal, glyph_ids)?;
                }
            }
            SubstitutionSubtables::Multiple(set) => {
                for index in 0..set.len() {
                    let subtable = set.get(index).map_err(|_| ())?;
                    let coverage = subtable.coverage().map_err(|_| ())?;
                    clear_covering(&coverage, &mut steps, nominal, glyph_ids)?;
                }
            }
            SubstitutionSubtables::Alternate(set) => {
                for index in 0..set.len() {
                    let subtable = set.get(index).map_err(|_| ())?;
                    let coverage = match &subtable {
                        AlternateSubst::Format1(t) => t.coverage(),
                        AlternateSubst::Format2(t) => t.coverage(),
                    }
                    .map_err(|_| ())?;
                    clear_covering(&coverage, &mut steps, nominal, glyph_ids)?;
                }
            }
        }
    }
    Ok(())
}

/// The coverage index of a nominal glyph, or of the glyph echo currently
/// assigns it when shaping has already substituted it.
fn covered_index(coverage: &CoverageTable<'_>, nominal: Option<u16>, echoed: u32) -> Option<u32> {
    nominal
        .and_then(|id| coverage.get(GlyphId::from(id)))
        .or_else(|| {
            (echoed != 0)
                .then(|| coverage.get(GlyphId::from(echoed as u16)))
                .flatten()
        })
}

/// Clears every glyph the subtable covers, nominal or already substituted.
fn clear_covering(
    coverage: &CoverageTable<'_>,
    steps: &mut usize,
    nominal: &[Option<u16>],
    glyph_ids: &mut [u32],
) -> Result<(), ()> {
    spend(steps, 1)?;
    for (index, nominal_glyph) in nominal.iter().enumerate() {
        if covered_index(coverage, *nominal_glyph, glyph_ids[index]).is_some() {
            glyph_ids[index] = 0;
        }
    }
    Ok(())
}

/// Clears every nominal glyph any of the coverages covers.
fn clear_nominal_covered(
    coverages: &[CoverageTable<'_>],
    nominal: &[Option<u16>],
    glyph_ids: &mut [u32],
) {
    for (index, nominal_glyph) in nominal.iter().enumerate() {
        if nominal_glyph.is_some_and(|id| {
            coverages
                .iter()
                .any(|coverage| coverage.get(GlyphId::from(id)).is_some())
        }) {
            glyph_ids[index] = 0;
        }
    }
}

fn coverage_matches(coverage: &CoverageTable<'_>, nominal: &[Option<u16>]) -> bool {
    nominal
        .iter()
        .any(|id| id.is_some_and(|id| coverage.get(GlyphId::from(id)).is_some()))
}

fn ligature_barriers(
    subtable: &LigatureSubst<'_>,
    steps: &mut usize,
    nominal: &[Option<u16>],
    glyph_ids: &mut [u32],
    ligatures: &mut BTreeSet<[u32; 2]>,
) -> Result<(), ()> {
    spend(steps, 1)?;
    let LigatureSubst::Format1(table) = subtable else {
        return Err(());
    };
    let coverage = table.coverage().map_err(|_| ())?;
    for (index, nominal_glyph) in nominal.iter().enumerate() {
        let Some(covered) = covered_index(&coverage, *nominal_glyph, glyph_ids[index]) else {
            continue;
        };
        let Ok(set) = table.ligature_sets().get(covered as usize) else {
            glyph_ids[index] = 0;
            continue;
        };
        spend(steps, set.ligatures().len())?;
        for ligature in set.ligatures().iter().flatten() {
            let Some(next) = ligature.component_glyph_ids().first() else {
                glyph_ids[index] = 0;
                break;
            };
            let next = next.get().to_u16();
            for (right, right_glyph) in nominal.iter().enumerate() {
                if *right_glyph == Some(next)
                    || glyph_ids[right] != 0 && glyph_ids[right] == u32::from(next)
                {
                    ligatures.insert([index as u32, right as u32]);
                }
            }
        }
    }
    Ok(())
}

/// Declines the font when a contextual substitution that is not modelled can
/// start at a glyph of the alphabet.
fn decline_covered(
    coverage: Result<CoverageTable<'_>, ReadError>,
    nominal: &[Option<u16>],
    glyph_ids: &[u32],
) -> Result<(), ()> {
    let coverage = coverage.map_err(|_| ())?;
    let covered = nominal
        .iter()
        .zip(glyph_ids)
        .any(|(&nominal, &echoed)| covered_index(&coverage, nominal, echoed).is_some());
    if covered { Err(()) } else { Ok(()) }
}

/// A contextual substitution clears the glyphs its input coverage names; the
/// glyph and class formats cannot be modelled and decline the font.
fn context_barriers(
    subtable: &SequenceContext<'_>,
    steps: &mut usize,
    nominal: &[Option<u16>],
    glyph_ids: &mut [u32],
) -> Result<(), ()> {
    spend(steps, 1)?;
    let table = match subtable {
        SequenceContext::Format1(table) => {
            return decline_covered(table.coverage(), nominal, glyph_ids);
        }
        SequenceContext::Format2(table) => {
            return decline_covered(table.coverage(), nominal, glyph_ids);
        }
        SequenceContext::Format3(table) => table,
        _ => return Err(()),
    };
    spend(steps, table.coverages().len())?;
    let coverages: Vec<CoverageTable<'_>> = table
        .coverages()
        .iter()
        .collect::<Result<_, _>>()
        .map_err(|_| ())?;
    if coverages
        .iter()
        .all(|coverage| coverage_matches(coverage, nominal))
    {
        clear_nominal_covered(&coverages, nominal, glyph_ids);
    }
    Ok(())
}

fn chained_context_barriers(
    subtable: &ChainedSequenceContext<'_>,
    steps: &mut usize,
    nominal: &[Option<u16>],
    glyph_ids: &mut [u32],
) -> Result<(), ()> {
    spend(steps, 1)?;
    let table = match subtable {
        ChainedSequenceContext::Format1(table) => {
            return decline_covered(table.coverage(), nominal, glyph_ids);
        }
        ChainedSequenceContext::Format2(table) => {
            return decline_covered(table.coverage(), nominal, glyph_ids);
        }
        ChainedSequenceContext::Format3(table) => table,
        _ => return Err(()),
    };
    spend(steps, table.backtrack_coverages().len())?;
    spend(steps, table.input_coverages().len())?;
    spend(steps, table.lookahead_coverages().len())?;
    let backtrack: Vec<CoverageTable<'_>> = table
        .backtrack_coverages()
        .iter()
        .collect::<Result<_, _>>()
        .map_err(|_| ())?;
    let input: Vec<CoverageTable<'_>> = table
        .input_coverages()
        .iter()
        .collect::<Result<_, _>>()
        .map_err(|_| ())?;
    let lookahead: Vec<CoverageTable<'_>> = table
        .lookahead_coverages()
        .iter()
        .collect::<Result<_, _>>()
        .map_err(|_| ())?;
    if backtrack
        .iter()
        .chain(&input)
        .chain(&lookahead)
        .all(|coverage| coverage_matches(coverage, nominal))
    {
        clear_nominal_covered(&input, nominal, glyph_ids);
    }
    Ok(())
}

fn reverse_barriers(
    subtable: &ReverseChainSingleSubst<'_>,
    steps: &mut usize,
    nominal: &[Option<u16>],
    glyph_ids: &mut [u32],
) -> Result<(), ()> {
    let ReverseChainSingleSubst::Format1(table) = subtable else {
        return Err(());
    };
    spend(steps, 1 + table.backtrack_coverages().len())?;
    spend(steps, table.lookahead_coverages().len())?;
    let coverage = table.coverage().map_err(|_| ())?;
    let backtrack: Vec<CoverageTable<'_>> = table
        .backtrack_coverages()
        .iter()
        .collect::<Result<_, _>>()
        .map_err(|_| ())?;
    let lookahead: Vec<CoverageTable<'_>> = table
        .lookahead_coverages()
        .iter()
        .collect::<Result<_, _>>()
        .map_err(|_| ())?;
    if coverage_matches(&coverage, nominal)
        && backtrack
            .iter()
            .chain(&lookahead)
            .all(|coverage| coverage_matches(coverage, nominal))
    {
        clear_nominal_covered(std::slice::from_ref(&coverage), nominal, glyph_ids);
    }
    Ok(())
}

fn default_echo_feature(tag: [u8; 4], alphabet: &[char], kern: bool) -> bool {
    matches!(
        &tag,
        b"ccmp"
            | b"locl"
            | b"rlig"
            | b"calt"
            | b"clig"
            | b"liga"
            | b"rclt"
            | b"rvrn"
            | b"abvm"
            | b"blwm"
            | b"mark"
            | b"mkmk"
            | b"curs"
            | b"dist"
            | b"ltra"
            | b"ltrm"
            | b"rand"
            | b"trak"
            | b"Harf"
            | b"HARF"
            | b"Buzz"
            | b"BUZZ"
    ) || alphabet.contains(&'\u{2044}') && matches!(&tag, b"frac" | b"numr" | b"dnom")
        || kern && tag == *b"kern"
}

fn contextual_positioning(
    table: &Gpos<'_>,
    alphabet: &[char],
    glyph_ids: &[u32],
    kern: bool,
) -> bool {
    use unicode_script::{Script, UnicodeScript};

    if table.feature_variations().is_some() {
        return true;
    }
    let Ok(script_list) = listed(table.script_list()) else {
        return true;
    };
    let mut scripts = BTreeSet::new();
    for (&ch, &id) in alphabet.iter().zip(glyph_ids) {
        if id == 0 {
            continue;
        }
        let tags: [Tag; 3] = match ch.script() {
            Script::Latin => [Tag::new(b"latn"), Tag::new(b"DFLT"), Tag::new(b"dflt")],
            Script::Common | Script::Inherited | Script::Unknown => {
                [Tag::new(b"DFLT"), Tag::new(b"dflt"), Tag::new(b"latn")]
            }
            // Hangul syllables and compatibility jamo shape as single glyphs; the
            // conjoining jamo that the Hangul shaper composes are not an alphabet's
            Script::Hangul if !alphabet.iter().any(|&ch| is_conjoining_jamo(ch)) => {
                [Tag::new(b"hang"), Tag::new(b"DFLT"), Tag::new(b"dflt")]
            }
            _ => return true,
        };
        if let Some(list) = &script_list
            && let Some(&selected) = tags.iter().find(|&&tag| list.index_for_tag(tag).is_some())
        {
            scripts.insert(selected);
        }
    }
    let (Ok(feature_list), Ok(lookup_list)) =
        (listed(table.feature_list()), listed(table.lookup_list()))
    else {
        return true;
    };
    let (Some(script_list), Some(feature_list), Some(lookup_list)) =
        (script_list, feature_list, lookup_list)
    else {
        return false;
    };
    let feature_data = feature_list.offset_data();
    let lookup_offsets = lookup_list.lookups();
    let mut steps = MAX_LAYOUT_STEPS;
    let mut lookups = BTreeSet::new();
    for index in 0..script_list.script_count() {
        let Ok(record) = script_list.get(index) else {
            return true;
        };
        if !scripts.contains(&record.tag) {
            continue;
        }
        let script = &*record;
        if spend(&mut steps, 1 + script.lang_sys_records().len()).is_err() {
            return true;
        }
        let mut languages = Vec::new();
        match script.default_lang_sys() {
            Some(Ok(language)) => languages.push(language),
            Some(Err(_)) => return true,
            None => {}
        }
        for language_record in script.lang_sys_records() {
            match language_record.lang_sys(script.offset_data()) {
                Ok(language) => languages.push(language),
                Err(_) => return true,
            }
        }
        for language in &languages {
            let required = language.required_feature_index();
            let indices = language
                .feature_indices()
                .iter()
                .map(|i| i.get())
                .chain((required != 0xFFFF).then_some(required));
            for index in indices {
                if spend(&mut steps, 1).is_err() {
                    return true;
                }
                let Some(record) = feature_list.feature_records().get(index as usize) else {
                    return true;
                };
                let Ok(feature) = record.feature(feature_data) else {
                    return true;
                };
                if default_echo_feature(record.feature_tag().to_be_bytes(), alphabet, kern)
                    || required == index
                {
                    if spend(&mut steps, feature.lookup_list_indices().len()).is_err() {
                        return true;
                    }
                    lookups.extend(feature.lookup_list_indices().iter().map(|i| i.get()));
                }
            }
        }
    }
    for index in lookups {
        let Ok(lookup) = lookup_offsets.get(index as usize) else {
            return true;
        };
        if let PositionLookup::Extension(extension) = &lookup
            && (spend(&mut steps, extension.subtables().len()).is_err()
                || !one_type(extension.subtables().iter()))
        {
            return true;
        }
        let Ok(subtables) = lookup.subtables() else {
            return true;
        };
        match subtables {
            PositionSubtables::EmptyExtension => {}
            PositionSubtables::Contextual(set) if set.is_empty() => {}
            PositionSubtables::ChainContextual(set) if set.is_empty() => {}
            PositionSubtables::Contextual(_) | PositionSubtables::ChainContextual(_) => {
                return true;
            }
            PositionSubtables::Single(set) => {
                if set
                    .iter()
                    .any(|subtable| subtable.is_err() || spend(&mut steps, 1).is_err())
                {
                    return true;
                }
            }
            PositionSubtables::Pair(set) => {
                if set
                    .iter()
                    .any(|subtable| subtable.is_err() || spend(&mut steps, 1).is_err())
                {
                    return true;
                }
            }
            PositionSubtables::Cursive(set) => {
                if set
                    .iter()
                    .any(|subtable| subtable.is_err() || spend(&mut steps, 1).is_err())
                {
                    return true;
                }
            }
            PositionSubtables::MarkToBase(set) => {
                if set
                    .iter()
                    .any(|subtable| subtable.is_err() || spend(&mut steps, 1).is_err())
                {
                    return true;
                }
            }
            PositionSubtables::MarkToLig(set) => {
                if set
                    .iter()
                    .any(|subtable| subtable.is_err() || spend(&mut steps, 1).is_err())
                {
                    return true;
                }
            }
            PositionSubtables::MarkToMark(set) => {
                if set
                    .iter()
                    .any(|subtable| subtable.is_err() || spend(&mut steps, 1).is_err())
                {
                    return true;
                }
            }
        }
    }
    false
}

/// Jamo the Hangul shaper composes into syllables (`ljmo` · `vjmo` · `tjmo`).
fn is_conjoining_jamo(ch: char) -> bool {
    matches!(ch as u32, 0x1100..=0x11ff | 0xa960..=0xa97f | 0xd7b0..=0xd7ff)
}

/// A sequence over `count` symbols in which every ordered pair occurs exactly
/// once: the Lyndon words of length one and two in order, closed by its first
/// symbol (a linear de Bruijn sequence of order two).
/// A sequence of `supported` alphabet indices whose neighbours are exactly the ordered pairs
/// with at least one index from `known` on: `n x n y n …` for every new `n`.
fn extension_sequence(supported: &[usize], known: usize) -> Vec<usize> {
    let mut sequence = Vec::new();
    for &new in supported.iter().filter(|&&index| index >= known) {
        sequence.push(new);
        for &other in supported {
            sequence.push(other);
            sequence.push(new);
        }
    }
    sequence
}

fn pair_sequence(count: usize) -> Vec<usize> {
    let mut sequence = Vec::with_capacity(count * count + 1);
    for left in 0..count {
        sequence.push(left);
        for right in left + 1..count {
            sequence.push(left);
            sequence.push(right);
        }
    }
    if let Some(&first) = sequence.first() {
        sequence.push(first);
    }
    sequence
}

/// Keeps a pair's advance change only while every occurrence agrees.
fn record(
    pairs: &mut HashMap<(usize, usize), Option<i32>>,
    key: (usize, usize),
    value: Option<i32>,
) {
    let entry = pairs.entry(key).or_insert(value);
    if *entry != value {
        *entry = None;
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::shape::shape_with_direction;

    const LIBERATION_SANS: &[u8] = include_bytes!("../tests/fonts/LiberationSans-Regular.ttf");

    fn store() -> (FontStore, FontId) {
        let mut store = FontStore::new();
        let font = store.register(LIBERATION_SANS.to_vec()).unwrap();
        (store, font)
    }

    fn advance(set: &EchoGlyphSet, alphabet: &[char], text: &str) -> Vec<f32> {
        let chars: Vec<usize> = text
            .chars()
            .map(|ch| alphabet.iter().position(|&a| a == ch).unwrap())
            .collect();
        chars
            .iter()
            .enumerate()
            .map(|(position, &index)| {
                let pair = chars.get(position + 1).map_or(0, |&right| {
                    set.kerning
                        .iter()
                        .find(|entry| entry[0] == index as i32 && entry[1] == right as i32)
                        .map_or(0, |entry| entry[2])
                });
                (set.advances[index] + pair) as f32 * set.horizontal
            })
            .collect()
    }

    #[test]
    fn echo_advances_equal_shaped_advances_with_and_without_kerning() {
        let (store, font) = store();
        let alphabet: Vec<char> = "AVTRo.ywe xu".chars().collect();
        for kern in [false, true] {
            let set = echo_glyph_set(&store, font, 13.333_333, kern, &alphabet).unwrap();
            assert!(set.glyph_ids.iter().all(|&id| id != 0));
            assert_eq!(set.kerning.is_empty(), !kern);
            for text in ["AVATAR", "To. you", "wey xAV", "oVoToy"] {
                let shaped: Vec<f32> = shape_with_direction(
                    &store,
                    font,
                    text,
                    13.333_333,
                    &kern_features(kern),
                    ShapeDirection::Ltr,
                )
                .unwrap()
                .iter()
                .map(|glyph| glyph.x_advance)
                .collect();
                assert_eq!(advance(&set, &alphabet, text), shaped, "{text} kern={kern}");
            }
        }
    }

    const NOTO_SANS_KR: &[u8] = include_bytes!("../tests/fonts/NotoSansKR-Subset.otf");

    fn hangul_alphabet() -> Vec<char> {
        let mut alphabet: Vec<char> = (' '..='~').collect();
        alphabet.extend("한글입력시다문장가각".chars());
        alphabet.extend('\u{3131}'..='\u{318e}');
        alphabet
    }

    #[test]
    fn an_extended_glyph_set_adds_exactly_the_pairs_its_new_characters_make() {
        let mut store = FontStore::new();
        let fonts = [
            (
                store.register(NOTO_SANS_KR.to_vec()).unwrap(),
                Some("ko-KR"),
            ),
            (store.register(LIBERATION_SANS.to_vec()).unwrap(), None),
        ];
        let alphabet: Vec<char> = "AVTo.,가각한글ㄱㅏ fi".chars().collect();
        for (font, language) in fonts {
            for kern in [false, true] {
                let full = echo_glyph_set_with_language(
                    &store, font, 13.333_333, kern, language, &alphabet,
                )
                .unwrap();
                for known in [1, 4, alphabet.len() - 1, alphabet.len()] {
                    let earlier = echo_glyph_set_with_language(
                        &store,
                        font,
                        13.333_333,
                        kern,
                        language,
                        &alphabet[..known],
                    )
                    .unwrap();
                    let extended = echo_glyph_set_extending(
                        &store, font, 13.333_333, kern, language, &alphabet, known,
                    )
                    .unwrap();
                    assert_eq!(extended.glyph_ids, full.glyph_ids);
                    assert_eq!(extended.advances, full.advances);
                    assert_eq!(extended.horizontal, full.horizontal);
                    let new = |left: usize, right: usize| left >= known || right >= known;
                    assert!(
                        extended
                            .kerning
                            .iter()
                            .all(|&[left, right, _]| new(left as usize, right as usize))
                    );
                    let mut kerning = earlier.kerning.clone();
                    kerning.extend(&extended.kerning);
                    kerning.sort_unstable();
                    assert_eq!(kerning, full.kerning, "kern={kern} known={known}");
                    let mut unsafe_pairs = earlier
                        .unsafe_pairs
                        .iter()
                        .filter(|&&[left, right]| {
                            full.glyph_ids[left as usize] != 0
                                && full.glyph_ids[right as usize] != 0
                        })
                        .copied()
                        .collect::<Vec<_>>();
                    unsafe_pairs.extend(&extended.unsafe_pairs);
                    unsafe_pairs.sort_unstable();
                    unsafe_pairs.dedup();
                    let mut expected = full.unsafe_pairs.clone();
                    expected.retain(|&[left, right]| {
                        full.glyph_ids[left as usize] != 0 && full.glyph_ids[right as usize] != 0
                    });
                    unsafe_pairs.retain(|&[left, right]| {
                        full.glyph_ids[left as usize] != 0 && full.glyph_ids[right as usize] != 0
                    });
                    assert_eq!(unsafe_pairs, expected, "kern={kern} known={known}");
                }
                assert!(!kern || language.is_some() || !full.kerning.is_empty());
            }
        }
    }

    #[test]
    fn hangul_echo_advances_equal_the_advances_of_the_run_language() {
        let mut store = FontStore::new();
        let font = store.register(NOTO_SANS_KR.to_vec()).unwrap();
        let alphabet = hangul_alphabet();
        for language in [None, Some("ko-KR")] {
            for kern in [false, true] {
                let set = echo_glyph_set_with_language(
                    &store, font, 13.333_333, kern, language, &alphabet,
                )
                .unwrap();
                for ch in "한글입력ㄱㅎㅏ가각AV".chars() {
                    let index = alphabet.iter().position(|&a| a == ch).unwrap();
                    assert_ne!(set.glyph_ids[index], 0, "{ch} {language:?} kern={kern}");
                }
                // a space between syllables takes another glyph (calt), and digits and
                // punctuation have language forms (locl): those alone are not echoed
                for ch in " .0".chars() {
                    let index = alphabet.iter().position(|&a| a == ch).unwrap();
                    assert_eq!(set.glyph_ids[index], 0, "{ch:?} {language:?} kern={kern}");
                }
                for text in ["한글입력", "입력ㅎ", "가각시다", "문장AV", "ㄱ가각"] {
                    let shaped: Vec<f32> = shape_with_properties(
                        &store,
                        font,
                        text,
                        13.333_333,
                        &kern_features(kern),
                        ShapeDirection::Ltr,
                        language,
                    )
                    .unwrap()
                    .iter()
                    .map(|glyph| glyph.x_advance)
                    .collect();
                    assert_eq!(
                        advance(&set, &alphabet, text),
                        shaped,
                        "{text} {language:?} kern={kern}"
                    );
                }
            }
        }
    }

    #[test]
    fn conjoining_jamo_decline_hangul_echo() {
        let mut store = FontStore::new();
        let font = store.register(NOTO_SANS_KR.to_vec()).unwrap();
        let mut alphabet = hangul_alphabet();
        alphabet.push('\u{1100}');
        let set = echo_glyph_set(&store, font, 13.333_333, false, &alphabet).unwrap();
        assert!(set.glyph_ids.iter().all(|&id| id == 0));
    }

    #[test]
    fn pair_sequence_holds_every_ordered_pair_once() {
        for count in [1, 2, 3, 7] {
            let sequence = pair_sequence(count);
            assert_eq!(sequence.len(), count * count + 1);
            let mut seen: Vec<_> = sequence.windows(2).map(|pair| (pair[0], pair[1])).collect();
            seen.sort_unstable();
            seen.dedup();
            assert_eq!(seen.len(), count * count);
        }
    }

    #[test]
    fn ordinary_digits_do_not_enable_fraction_substitutions() {
        let (store, font) = store();
        let set = echo_glyph_set(&store, font, 16.0, false, &['0', '1', '2', '/', '3']).unwrap();
        assert!(set.glyph_ids.iter().all(|&id| id != 0));
    }

    #[test]
    fn uncovered_characters_and_ligatures_are_not_echoed() {
        let (store, font) = store();
        let alphabet: Vec<char> = "fi\u{4e00}".chars().collect();
        let set = echo_glyph_set(&store, font, 16.0, false, &alphabet).unwrap();
        assert_eq!(set.glyph_ids[2], 0);
        let ligated = shape_with_direction(
            &store,
            font,
            "fi",
            16.0,
            &kern_features(false),
            ShapeDirection::Ltr,
        )
        .unwrap()
        .len()
            == 1;
        assert_eq!(set.unsafe_pairs.contains(&[0, 1]), ligated);
    }

    /// Liberation Sans whose only GSUB lookup ligates `f` followed by `rest` into the `A` glyph.
    fn f_ligature_font(rest: &[char]) -> (FontStore, FontId) {
        let (store, font) = store();
        let glyph = |ch| store.glyph_id(font, ch).unwrap().unwrap();
        let f = glyph('f');
        let ligature = glyph('A');
        let components: Vec<u16> = rest.iter().map(|&ch| glyph(ch)).collect();
        let coverage = 16 + 2 * components.len() as u16;
        let mut subtable = vec![1, coverage, 1, 8, 1, 4, ligature];
        subtable.push(components.len() as u16 + 1);
        subtable.extend(&components);
        subtable.extend([1, 1, f]);
        font_with_substitution(4, &subtable)
    }

    fn font_with_substitution(kind: u16, subtable: &[u16]) -> (FontStore, FontId) {
        let mut gsub: Vec<u16> = vec![1, 0, 10, 30, 44, 1];
        gsub.extend([u16::from_be_bytes(*b"DF"), u16::from_be_bytes(*b"LT")]);
        gsub.extend([8, 4, 0, 0, 0xffff, 1, 0, 1]);
        gsub.extend([u16::from_be_bytes(*b"li"), u16::from_be_bytes(*b"ga")]);
        gsub.extend([8, 0, 1, 0, 1, 4, kind, 0, 1, 8]);
        gsub.extend(subtable);
        font_with_layout(b"GSUB", &gsub)
    }

    fn font_with_layout(tag: &[u8; 4], table: &[u16]) -> (FontStore, FontId) {
        let mut bytes = LIBERATION_SANS.to_vec();
        let count = u16::from_be_bytes(bytes[4..6].try_into().unwrap()) as usize;
        let entry = (0..count)
            .map(|index| 12 + index * 16)
            .find(|&offset| &bytes[offset..offset + 4] == tag)
            .unwrap();
        let offset = bytes.len() as u32;
        bytes[entry + 8..entry + 12].copy_from_slice(&offset.to_be_bytes());
        bytes[entry + 12..entry + 16].copy_from_slice(&(2 * table.len() as u32).to_be_bytes());
        bytes.extend(table.iter().flat_map(|value| value.to_be_bytes()));
        let mut store = FontStore::new();
        let font = store.register(bytes).unwrap();
        (store, font)
    }

    #[test]
    fn contextual_substitution_declines_echo_only_when_it_covers_the_alphabet() {
        let alphabet = ['A', 'B'];
        let (store, font) = store();
        let glyph = |ch| store.glyph_id(font, ch).unwrap().unwrap();
        let plain = echo_glyph_set(&store, font, 16.0, false, &alphabet).unwrap();
        for (covered, expected) in [('Z', &plain.glyph_ids), ('A', &vec![0, 0])] {
            let g = glyph(covered);
            for (kind, subtable) in [
                (5, vec![1, 8, 1, 0, 1, 1, g]),
                (5, vec![2, 10, 16, 1, 0, 1, 1, g, 2, 0]),
                (6, vec![1, 8, 1, 0, 1, 1, g]),
                (6, vec![2, 14, 20, 20, 20, 1, 0, 1, 1, g, 2, 0]),
            ] {
                let (store, font) = font_with_substitution(kind, &subtable);
                let set = echo_glyph_set(&store, font, 16.0, false, &alphabet).unwrap();
                assert_eq!(&set.glyph_ids, expected, "{covered} {kind} {subtable:?}");
            }
        }
    }

    #[test]
    fn a_font_that_claims_too_many_subtables_is_not_echoed() {
        // 20,000 lookups that share one table of ten subtables, none of them for the alphabet
        const LOOKUPS: u16 = 20_000;
        let lookup = 2 + 2 * LOOKUPS;
        let mut gsub: Vec<u16> = vec![1, 0, 10, 30, 42 + 2 * LOOKUPS, 1];
        gsub.extend([u16::from_be_bytes(*b"DF"), u16::from_be_bytes(*b"LT")]);
        gsub.extend([8, 4, 0, 0, 0xffff, 1, 0, 1]);
        gsub.extend([u16::from_be_bytes(*b"li"), u16::from_be_bytes(*b"ga")]);
        gsub.extend([8, 0, LOOKUPS]);
        gsub.extend(0..LOOKUPS);
        gsub.push(LOOKUPS);
        gsub.extend((0..LOOKUPS).map(|_| lookup));
        gsub.extend([1, 0, 10]);
        gsub.extend([26; 10]);
        gsub.extend([1, 6, 0, 1, 0]);
        let (store, font) = font_with_layout(b"GSUB", &gsub);
        let set = echo_glyph_set(&store, font, 16.0, false, &['A', 'B']).unwrap();
        assert_eq!(set.glyph_ids, [0, 0]);
    }

    #[test]
    fn a_font_that_claims_too_many_languages_is_not_echoed() {
        // 1,000 script records that share one script of 1,000 empty languages
        const RECORDS: u16 = 1_000;
        let list = 2 + 6 * RECORDS;
        let script = 4 + 6 * RECORDS;
        let end = 10 + list + script + 6;
        let record = |offset| {
            [
                u16::from_be_bytes(*b"DF"),
                u16::from_be_bytes(*b"LT"),
                offset,
            ]
        };
        let mut gpos: Vec<u16> = vec![1, 0, 10, end, end, RECORDS];
        gpos.extend((0..RECORDS).flat_map(|_| record(list)));
        gpos.extend([0, RECORDS]);
        gpos.extend((0..RECORDS).flat_map(|_| record(script)));
        gpos.extend([0, 0xffff, 0]);
        gpos.push(0);
        let (store, font) = font_with_layout(b"GPOS", &gpos);
        let set = echo_glyph_set(&store, font, 16.0, false, &['A', 'B']).unwrap();
        assert_eq!(set.glyph_ids, [0, 0]);
    }

    #[test]
    fn a_font_that_mixes_types_in_an_extension_lookup_is_not_echoed() {
        // the second subtable is a context rule that also reads as a single adjustment
        for (tag, extension, single, context) in [(b"GPOS", 9, 1, 7), (b"GSUB", 7, 1, 5)] {
            let mut table: Vec<u16> = vec![1, 0, 10, 28, 42, 1];
            table.extend([u16::from_be_bytes(*b"DF"), u16::from_be_bytes(*b"LT")]);
            table.extend([8, 4, 0, 0, 0, 0, 1]);
            table.extend([u16::from_be_bytes(*b"te"), u16::from_be_bytes(*b"st")]);
            table.extend([8, 0, 1, 0, 1, 4, extension, 0, 2, 10, 18]);
            table.extend([1, single, 0, 16, 1, context, 0, 20]);
            table.extend([1, 6, 0, 1, 1, 0]);
            table.extend([1, 8, 1, 14, 1, 1, 1, 0]);
            let (store, font) = font_with_layout(tag, &table);
            let set = echo_glyph_set(&store, font, 16.0, false, &['A', 'B']).unwrap();
            assert_eq!(set.glyph_ids, [0, 0], "{}", String::from_utf8_lossy(tag));
        }
    }

    #[test]
    fn a_lookup_without_subtables_and_a_table_without_lists_keep_echo() {
        let (store, font) = store();
        let plain = echo_glyph_set(&store, font, 16.0, false, &['A', 'B']).unwrap();
        for (tag, kinds) in [(b"GSUB", 1..=8), (b"GPOS", 1..=9)] {
            for kind in kinds {
                let mut table: Vec<u16> = vec![1, 0, 10, 28, 42, 1];
                table.extend([u16::from_be_bytes(*b"DF"), u16::from_be_bytes(*b"LT")]);
                table.extend([8, 4, 0, 0, 0, 0, 1]);
                table.extend([u16::from_be_bytes(*b"te"), u16::from_be_bytes(*b"st")]);
                table.extend([8, 0, 1, 0, 1, 4, kind, 0, 0]);
                for absent in [None, Some(2), Some(3), Some(4)] {
                    let mut table = table.clone();
                    if let Some(list) = absent {
                        table[list] = 0;
                    }
                    let (store, font) = font_with_layout(tag, &table);
                    let set = echo_glyph_set(&store, font, 16.0, false, &['A', 'B']).unwrap();
                    assert_eq!(set.glyph_ids, plain.glyph_ids, "{tag:?} {kind} {absent:?}");
                }
            }
        }
    }

    #[test]
    fn pairs_beside_a_ligature_in_the_pair_sequence_stay_echoable() {
        let (store, font) = f_ligature_font(&['i']);
        let shape = |text| {
            shape_with_direction(
                &store,
                font,
                text,
                16.0,
                &kern_features(false),
                ShapeDirection::Ltr,
            )
            .unwrap()
        };
        assert_eq!(shape("fi").len(), 1);
        assert_eq!(shape("if").len(), 2);
        assert_eq!(shape("ff").len(), 2);
        let set = echo_glyph_set(&store, font, 16.0, false, &['f', 'i', 'x']).unwrap();
        assert!(set.glyph_ids.iter().all(|&id| id != 0));
        assert_eq!(
            set.unsafe_pairs,
            vec![[0, 1]],
            "only the ligature itself declines, not the pairs its glyphs touch in the sequence"
        );
    }

    #[test]
    fn three_component_ligature_without_pair_ligatures_is_not_echoed() {
        let (store, font) = f_ligature_font(&['f', 'i']);
        let shape = |text| {
            shape_with_direction(
                &store,
                font,
                text,
                16.0,
                &kern_features(false),
                ShapeDirection::Ltr,
            )
            .unwrap()
        };
        assert_eq!(shape("ff").len(), 2);
        assert_eq!(shape("fi").len(), 2);
        assert_eq!(shape("ffi").len(), 1);
        let set = echo_glyph_set(&store, font, 16.0, false, &['f', 'a', 'i']).unwrap();
        assert!(
            set.glyph_ids[0] == 0
                || set.unsafe_pairs.contains(&[0, 0])
                || set.unsafe_pairs.contains(&[0, 2]),
            "ffi must decline even when ff and fi shape independently"
        );
        assert_ne!(set.glyph_ids[0], 0);
        assert!(set.unsafe_pairs.contains(&[0, 0]));
        assert!(
            !set.unsafe_pairs.contains(&[0, 1]) && !set.unsafe_pairs.contains(&[0, 2]),
            "a ligature start leaves the pairs no ligature continues with echoable"
        );
    }

    #[test]
    fn substituted_ligature_advances_by_all_its_characters() {
        let (mut store, base) = f_ligature_font(&['f', 'i']);
        let view = store
            .register_named_substitute(base, "Arial Narrow")
            .unwrap();
        let glyphs = shape_with_direction(
            &store,
            view,
            "ffi",
            16.0,
            &kern_features(true),
            ShapeDirection::Ltr,
        )
        .unwrap();
        assert_eq!(glyphs.len(), 1);
        let widths = crate::family_metrics::family_metrics("arial narrow", false, false).unwrap();
        let expected = "ffi"
            .chars()
            .map(|ch| crate::family_metrics::family_advance(widths, ch).unwrap())
            .sum::<f32>()
            * 16.0;
        assert!((glyphs[0].x_advance - expected).abs() < 1e-4);
    }

    #[test]
    fn substituted_ligature_ignores_a_soft_hyphen_inside_its_cluster() {
        let (mut store, base) = f_ligature_font(&['i']);
        let view = store
            .register_named_substitute(base, "Calibri Light")
            .unwrap();
        let glyphs = shape_with_direction(
            &store,
            view,
            "f\u{00AD}i",
            32.0,
            &kern_features(true),
            ShapeDirection::Ltr,
        )
        .unwrap();
        let ligature = glyphs.iter().find(|glyph| glyph.x_advance != 0.0).unwrap();
        assert!(
            glyphs
                .iter()
                .any(|glyph| glyph.cluster == ligature.cluster && glyph.x_advance == 0.0)
        );
        let expected: f32 = shape_with_direction(
            &store,
            view,
            "fi",
            32.0,
            &kern_features(true),
            ShapeDirection::Ltr,
        )
        .unwrap()
        .iter()
        .map(|glyph| glyph.x_advance)
        .sum();
        assert!((glyphs.iter().map(|glyph| glyph.x_advance).sum::<f32>() - expected).abs() < 1e-4);
        let widths = crate::family_metrics::family_metrics("calibri light", false, false).unwrap();
        let table = ['f', 'i']
            .into_iter()
            .map(|ch| crate::family_metrics::family_advance(widths, ch).unwrap())
            .sum::<f32>()
            * 32.0;
        assert!((expected - table).abs() < 1e-4);
    }

    fn contextual_positioning_font(kind: u16, extension: bool, feature: &[u8; 4]) -> Vec<u8> {
        let (store, font) = store();
        let a = store.glyph_id(font, 'A').unwrap().unwrap();
        let context: Vec<u16> = if kind == 7 {
            vec![3, 3, 1, 16, 16, 16, 1, 1, 1, 1, a]
        } else {
            vec![3, 1, 20, 1, 20, 1, 20, 1, 0, 1, 1, 1, a]
        };
        let mut gpos = Vec::new();
        for value in [1u16, 0, 10, 30, 44, 1] {
            gpos.extend(value.to_be_bytes());
        }
        gpos.extend(b"DFLT");
        for value in [8u16, 4, 0, 0, 0xffff, 1, 0, 1] {
            gpos.extend(value.to_be_bytes());
        }
        gpos.extend(feature);
        let second = 6 + 8 + context.len() as u16 * 2 + if extension { 8 } else { 0 };
        for value in [
            8u16,
            0,
            1,
            0,
            2,
            6,
            second,
            if extension { 9 } else { kind },
            0,
            1,
            8,
        ] {
            gpos.extend(value.to_be_bytes());
        }
        if extension {
            gpos.extend(1u16.to_be_bytes());
            gpos.extend(kind.to_be_bytes());
            gpos.extend(8u32.to_be_bytes());
        }
        for value in context {
            gpos.extend(value.to_be_bytes());
        }
        for value in [1u16, 0, 1, 8, 1, 8, 4, (-128i16) as u16, 1, 1, a] {
            gpos.extend(value.to_be_bytes());
        }
        let mut bytes = LIBERATION_SANS.to_vec();
        let count = u16::from_be_bytes(bytes[4..6].try_into().unwrap()) as usize;
        let entry = (0..count)
            .map(|index| 12 + index * 16)
            .find(|&offset| &bytes[offset..offset + 4] == b"GPOS")
            .unwrap();
        let offset = bytes.len() as u32;
        bytes[entry + 8..entry + 12].copy_from_slice(&offset.to_be_bytes());
        bytes[entry + 12..entry + 16].copy_from_slice(&(gpos.len() as u32).to_be_bytes());
        bytes.extend(gpos);
        bytes
    }

    fn assert_contextual_positioning_declines(kind: u16, extension: bool, feature: &[u8; 4]) {
        let mut store = FontStore::new();
        let font = store
            .register(contextual_positioning_font(kind, extension, feature))
            .unwrap();
        let alphabet = ['A', 'B'];
        let size = 16.0;
        let shape = |text: &str| {
            shape_with_direction(
                &store,
                font,
                text,
                size,
                &kern_features(true),
                ShapeDirection::Ltr,
            )
            .unwrap()
        };
        let isolated = shape("A")[0].x_advance;
        for text in ["AA", "AABBA"] {
            assert_eq!(
                shape(text)
                    .iter()
                    .map(|glyph| glyph.x_advance)
                    .collect::<Vec<_>>(),
                text.chars()
                    .map(|ch| shape(&ch.to_string())[0].x_advance)
                    .collect::<Vec<_>>()
            );
        }
        let triple = shape("AAA");
        assert_eq!(triple.len(), 3);
        assert_eq!(triple[0].x_advance, isolated);
        assert_ne!(triple[1].x_advance, isolated);
        assert_eq!(triple[2].x_advance, isolated);
        let set = echo_glyph_set(&store, font, size, true, &alphabet).unwrap();
        assert!(
            set.glyph_ids.iter().all(|&id| id == 0),
            "contextual positioning must decline the font"
        );
    }

    #[test]
    fn contextual_kern_positioning_declines_echo() {
        assert_contextual_positioning_declines(7, false, b"kern");
    }

    #[test]
    fn chained_contextual_kern_positioning_declines_echo() {
        assert_contextual_positioning_declines(8, false, b"kern");
    }

    #[test]
    fn extension_contextual_positioning_declines_echo() {
        for kind in [7, 8] {
            assert_contextual_positioning_declines(kind, true, b"kern");
        }
    }

    #[test]
    fn contextual_mark_positioning_declines_echo_without_kerning() {
        assert_contextual_positioning_declines(7, false, b"mark");
        let mut store = FontStore::new();
        let font = store
            .register(contextual_positioning_font(7, false, b"mark"))
            .unwrap();
        let set = echo_glyph_set(&store, font, 16.0, false, &['A', 'B']).unwrap();
        assert!(set.glyph_ids.iter().all(|&id| id == 0));
    }

    #[test]
    fn disabled_contextual_kern_positioning_keeps_echo() {
        for kind in [7, 8] {
            let mut store = FontStore::new();
            let font = store
                .register(contextual_positioning_font(kind, true, b"kern"))
                .unwrap();
            let set = echo_glyph_set(&store, font, 16.0, false, &['A', 'B']).unwrap();
            assert!(set.glyph_ids.iter().all(|&id| id != 0));
            let shaped: Vec<f32> = shape_with_direction(
                &store,
                font,
                "AAA",
                16.0,
                &kern_features(false),
                ShapeDirection::Ltr,
            )
            .unwrap()
            .iter()
            .map(|glyph| glyph.x_advance)
            .collect();
            assert_eq!(advance(&set, &['A', 'B'], "AAA"), shaped);
        }
    }

    fn rewrite_gpos(mut bytes: Vec<u8>, rewrite: impl FnOnce(&[u8]) -> Vec<u8>) -> Vec<u8> {
        let count = u16::from_be_bytes(bytes[4..6].try_into().unwrap()) as usize;
        let entry = (0..count)
            .map(|index| 12 + index * 16)
            .find(|&offset| &bytes[offset..offset + 4] == b"GPOS")
            .unwrap();
        let start = u32::from_be_bytes(bytes[entry + 8..entry + 12].try_into().unwrap()) as usize;
        let len = u32::from_be_bytes(bytes[entry + 12..entry + 16].try_into().unwrap()) as usize;
        let gpos = rewrite(&bytes[start..start + len]);
        let offset = bytes.len() as u32;
        bytes[entry + 8..entry + 12].copy_from_slice(&offset.to_be_bytes());
        bytes[entry + 12..entry + 16].copy_from_slice(&(gpos.len() as u32).to_be_bytes());
        bytes.extend(gpos);
        bytes
    }

    fn assert_latin_positioning_keeps_echo(bytes: Vec<u8>) {
        let mut store = FontStore::new();
        let font = store.register(bytes).unwrap();
        let alphabet = ['A', 'B'];
        let set = echo_glyph_set(&store, font, 16.0, true, &alphabet).unwrap();
        assert!(set.glyph_ids.iter().all(|&id| id != 0));
        for text in ["A", "AA", "AAA", "AABBA"] {
            let shaped: Vec<f32> = shape_with_direction(
                &store,
                font,
                text,
                16.0,
                &kern_features(true),
                ShapeDirection::Ltr,
            )
            .unwrap()
            .iter()
            .map(|glyph| glyph.x_advance)
            .collect();
            assert_eq!(advance(&set, &alphabet, text), shaped);
        }
    }

    #[test]
    fn contextual_positioning_in_another_script_keeps_latin_echo() {
        for kind in [7, 8] {
            let bytes = rewrite_gpos(contextual_positioning_font(kind, true, b"mark"), |table| {
                let mut table = table.to_vec();
                table[12..16].copy_from_slice(b"hebr");
                table
            });
            assert_latin_positioning_keeps_echo(bytes);
        }
    }

    #[test]
    fn disabled_optional_positioning_features_keep_echo() {
        for feature in [b"ss01", b"salt", b"dlig", b"vkrn"] {
            assert_latin_positioning_keeps_echo(contextual_positioning_font(7, true, feature));
        }
    }

    #[test]
    fn latin_script_precedes_default_contextual_positioning() {
        let bytes = rewrite_gpos(contextual_positioning_font(8, true, b"kern"), |table| {
            let mut gpos = table[..10].to_vec();
            gpos[6..8].copy_from_slice(&46u16.to_be_bytes());
            gpos[8..10].copy_from_slice(&60u16.to_be_bytes());
            gpos.extend(2u16.to_be_bytes());
            gpos.extend(b"DFLT");
            gpos.extend(14u16.to_be_bytes());
            gpos.extend(b"latn");
            gpos.extend(26u16.to_be_bytes());
            gpos.extend(&table[18..30]);
            for value in [4u16, 0, 0, 0xffff, 0] {
                gpos.extend(value.to_be_bytes());
            }
            gpos.extend(&table[30..]);
            gpos
        });
        assert_latin_positioning_keeps_echo(bytes);
    }
}
