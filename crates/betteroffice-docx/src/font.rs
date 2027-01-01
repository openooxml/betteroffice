#[cfg(any(feature = "fonts", feature = "raster", feature = "pdf"))]
use std::collections::BTreeMap;
use std::collections::HashMap;
#[cfg(feature = "fonts")]
use std::collections::HashSet;
use std::sync::PoisonError;

#[cfg(feature = "fonts")]
use betteroffice_fonts::{FontManager, LastResortOffice};
#[cfg(any(feature = "raster", feature = "pdf"))]
use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};
#[cfg(any(feature = "raster", feature = "pdf"))]
use docx_layout::display_list::{DisplayList, Primitive};
#[cfg(any(feature = "fonts", feature = "raster", feature = "pdf"))]
use docx_layout::measure_blocks::FontRequirement;
use ooxml_text::FontStore;

use crate::{Document, Error, Result};

#[derive(Default)]
pub(crate) struct FontRegistry {
    pub(crate) store: FontStore,
    pub(crate) chains: HashMap<String, Vec<ooxml_text::FontId>>,
    #[cfg(feature = "raster")]
    pub(crate) glyphs: docx_raster::GlyphCache,
    embedded: HashMap<String, usize>,
    application: HashMap<String, usize>,
    #[cfg(any(feature = "raster", feature = "pdf"))]
    substituted: HashMap<String, Substituted>,
    #[cfg(feature = "fonts")]
    resolved: HashSet<(String, Vec<String>)>,
    #[cfg(feature = "fonts")]
    views: HashMap<(ooxml_text::FontId, String), ooxml_text::FontId>,
    /// Faces each chain key draws its family with: the family's embedded and
    /// application faces and the face the font manager resolves it to.
    #[cfg(feature = "fonts")]
    own: HashSet<(String, ooxml_text::FontId)>,
    #[cfg(all(feature = "fonts", any(feature = "raster", feature = "pdf")))]
    alternate_faces: HashMap<String, (ooxml_text::FontId, String)>,
    pub(crate) registrations: usize,
    /// How often a face a family could be drawn with did not load.
    pub(crate) unloaded: usize,
}

/// The stand-in a chain key draws instead of the family it names.
#[cfg(any(feature = "raster", feature = "pdf"))]
#[derive(Clone)]
pub(crate) struct Substituted {
    requested: String,
    used: String,
    reason: SubstitutionReason,
}

#[cfg(any(feature = "raster", feature = "pdf"))]
pub(crate) type BackstopFonts = HashMap<String, (Vec<ooxml_text::FontId>, Substituted)>;

impl FontRegistry {
    fn register(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: &[u8],
        priority: u8,
    ) -> Result<u32> {
        if family.trim().is_empty() {
            return Err(Error::Font("font family is empty".into()));
        }
        self.register_keyed(chain_key(family, bold, italic), bytes, priority)
    }

    /// Registers `bytes` into the chain under `key`, ahead of bundled faces for
    /// embedded (`0`) and application (`1`) priorities.
    fn register_keyed(&mut self, key: String, bytes: &[u8], priority: u8) -> Result<u32> {
        let id = self.register_bytes(bytes)?;
        Ok(self.insert(key, id, priority))
    }

    fn register_bytes(&mut self, bytes: &[u8]) -> Result<ooxml_text::FontId> {
        if bytes.len() > 32 * 1024 * 1024 {
            return Err(Error::ResourceLimit("font exceeds 33554432 bytes".into()));
        }
        if self.registrations >= 4_096 {
            return Err(Error::ResourceLimit(
                "more than 4096 font registrations".into(),
            ));
        }
        if self.store.face_count() >= 256 && self.store.find_face(bytes).is_none() {
            return Err(Error::ResourceLimit("more than 256 font faces".into()));
        }
        self.store
            .register_slice(bytes)
            .map_err(|error| Error::Font(error.to_string()))
    }

    fn insert(&mut self, key: String, id: ooxml_text::FontId, priority: u8) -> u32 {
        #[cfg(feature = "fonts")]
        if priority < 2 {
            self.own.insert((key.clone(), id));
        }
        let chain = self.chains.entry(key.clone()).or_default();
        if priority == 2 && chain.contains(&id) {
            return id.to_u32();
        }
        let embedded = *self.embedded.get(&key).unwrap_or(&0);
        let application = *self.application.get(&key).unwrap_or(&0);
        match priority {
            0 => {
                chain.insert(embedded, id);
                *self.embedded.entry(key).or_default() += 1;
            }
            1 => {
                chain.insert(embedded + application, id);
                *self.application.entry(key).or_default() += 1;
            }
            _ => chain.push(id),
        }
        self.registrations += 1;
        id.to_u32()
    }

    /// `base` measured as Word measures `family`; `base` itself when `family` has no metrics.
    #[cfg(feature = "fonts")]
    fn measured_as(&mut self, base: ooxml_text::FontId, family: &str) -> ooxml_text::FontId {
        let owner = self.store.byte_owner(base).unwrap_or(base);
        let key = (owner, family.trim().to_lowercase());
        if let Some(view) = self.views.get(&key) {
            return *view;
        }
        let view = self
            .store
            .register_named_substitute(base, family)
            .unwrap_or(base);
        self.views.insert(key, view);
        view
    }

    #[cfg(feature = "fonts")]
    pub(crate) fn resolve(
        &mut self,
        manager: &FontManager,
        requirements: &[FontRequirement],
    ) -> Result<()> {
        for request in requirements {
            let key = chain_key(&request.family, request.bold, request.italic);
            let resolved_key = (key.clone(), request.scripts.clone());
            if self.resolved.contains(&resolved_key) {
                continue;
            }
            let family = if request.family.trim().is_empty() {
                DEFAULT_LAYOUT_FAMILY
            } else {
                request.family.as_str()
            };
            let (faces, glyph) = manager.resolve_with_glyph_fallback(
                family,
                request.bold,
                request.italic,
                &request.scripts,
                LastResortOffice::Word,
            );
            let primary = manager.resolves_family_face(family, request.bold, request.italic);
            let own = (!request.scripts.is_empty()).then(|| {
                manager.resolve(
                    family,
                    request.bold,
                    request.italic,
                    &[],
                    LastResortOffice::Word,
                )
            });
            let mut deferred = None;
            let mut scripts = Vec::new();
            let mut head = None;
            for (index, face) in faces.into_iter().enumerate() {
                let base = self.register_bytes(&face.load()?)?;
                let script = own.as_ref().is_some_and(|own| {
                    !own.iter().any(|known| {
                        known.family == face.family
                            && known.bold == face.bold
                            && known.italic == face.italic
                    })
                });
                if script {
                    scripts.push(base);
                } else {
                    head.get_or_insert_with(|| face.family.clone());
                    let id = self.measured_as(base, face.measure_as.as_deref().unwrap_or(family));
                    if primary && index == 0 {
                        self.own.insert((key.clone(), id));
                    }
                    if glyph == Some(index) {
                        deferred = Some(id);
                    } else {
                        self.insert(key.clone(), id, 2);
                    }
                }
            }
            for id in deferred.into_iter().chain(scripts) {
                self.insert(key.clone(), id, 2);
            }
            #[cfg(any(feature = "raster", feature = "pdf"))]
            if let Some(used) = head {
                self.note_substitution(&key, family, &used);
            }
            self.resolved.insert(resolved_key);
        }
        Ok(())
    }

    #[cfg(all(feature = "fonts", any(feature = "raster", feature = "pdf")))]
    /// Records that `key` draws `used` for `requested` when `used` is another family.
    fn note_substitution(&mut self, key: &str, requested: &str, used: &str) {
        if requested.trim().eq_ignore_ascii_case(used) {
            return;
        }
        let reason = if betteroffice_fonts::resolve_metric_compat_family(requested)
            .is_some_and(|family| family.eq_ignore_ascii_case(used))
        {
            SubstitutionReason::MetricCompatible
        } else {
            SubstitutionReason::Fallback
        };
        self.substituted
            .entry(key.to_owned())
            .or_insert_with(|| Substituted {
                requested: requested.trim().to_owned(),
                used: used.to_owned(),
                reason,
            });
    }

    /// The first face under `key` when it is the family's own.
    #[cfg(any(feature = "raster", feature = "pdf"))]
    fn own_face(&self, key: &str) -> Option<ooxml_text::FontId> {
        let head = *self.chains.get(key)?.first()?;
        #[cfg(feature = "fonts")]
        if !self.own.contains(&(key.to_owned(), head)) {
            return None;
        }
        Some(head)
    }

    #[cfg(feature = "raster")]
    pub(crate) fn backstop(
        &self,
        needs: &[FontRequirement],
        policy: FontPolicy,
        aliases: &mut BackstopFonts,
    ) {
        if policy == FontPolicy::Strict {
            return;
        }
        for need in needs {
            let family = if need.family.trim().is_empty() {
                DEFAULT_LAYOUT_FAMILY
            } else {
                need.family.as_str()
            };
            if family.eq_ignore_ascii_case(ooxml_text::BASE_LATIN_FAMILY) {
                continue;
            }
            let key = chain_key(family, need.bold, need.italic);
            if self.chains.get(&key).is_some_and(|chain| !chain.is_empty()) {
                continue;
            }
            aliases.entry(key).or_insert_with(|| {
                (
                    vec![ooxml_text::FontId::base_latin(need.bold, need.italic)],
                    Substituted {
                        requested: family.trim().to_owned(),
                        used: ooxml_text::BASE_LATIN_FAMILY.to_owned(),
                        reason: SubstitutionReason::Fallback,
                    },
                )
            });
        }
    }

    #[cfg(all(feature = "pdf", not(feature = "raster")))]
    pub(crate) fn backstop(
        &self,
        _needs: &[FontRequirement],
        _policy: FontPolicy,
        _aliases: &mut BackstopFonts,
    ) {
    }

    /// The stand-ins behind `runs`, the text runs per chain key, unless a caller supplied the family.
    #[cfg(any(feature = "raster", feature = "pdf"))]
    pub(crate) fn substitutions(
        &self,
        runs: &BTreeMap<String, u32>,
        aliases: &BackstopFonts,
    ) -> Vec<FontSubstitution> {
        let mut merged: BTreeMap<(String, String), FontSubstitution> = BTreeMap::new();
        for (key, runs) in runs {
            let supplied = self.embedded.get(key).copied().unwrap_or(0)
                + self.application.get(key).copied().unwrap_or(0);
            let stand_in = aliases
                .get(key)
                .map(|(_, stand_in)| stand_in)
                .or_else(|| self.substituted.get(key));
            let Some(stand_in) = stand_in.filter(|_| supplied == 0) else {
                continue;
            };
            merged
                .entry((stand_in.requested.to_lowercase(), stand_in.used.clone()))
                .and_modify(|entry| entry.runs = entry.runs.saturating_add(*runs))
                .or_insert_with(|| FontSubstitution {
                    requested: stand_in.requested.clone(),
                    used: stand_in.used.clone(),
                    reason: stand_in.reason,
                    runs: *runs,
                });
        }
        merged.into_values().collect()
    }

    /// Every chain as layout reads it, plus the face of the tracked paragraph
    /// mark when `requirements` name the default family and its chain starts
    /// with that family's own face.
    #[cfg(feature = "fonts")]
    pub(crate) fn layout_chains(
        &self,
        requirements: &[FontRequirement],
    ) -> BTreeMap<String, Vec<u32>> {
        let mut chains: BTreeMap<String, Vec<u32>> = self
            .chains
            .iter()
            .map(|(key, ids)| (key.clone(), ids.iter().map(|id| id.to_u32()).collect()))
            .collect();
        let key = chain_key(DEFAULT_LAYOUT_FAMILY, false, false);
        let named = requirements.iter().any(|requirement| {
            chain_key(&requirement.family, requirement.bold, requirement.italic) == key
        });
        if let Some(&head) = self.chains.get(&key).and_then(|chain| chain.first())
            && named
            && self.own.contains(&(key, head))
        {
            chains.insert(
                docx_layout::display_list::PARAGRAPH_MARK_FACE.to_owned(),
                vec![head.to_u32()],
            );
        }
        chains
    }
}

/// The family layout measures a run with when it names none.
#[cfg(any(feature = "fonts", feature = "raster"))]
const DEFAULT_LAYOUT_FAMILY: &str = "Calibri";

fn chain_key(family: &str, bold: bool, italic: bool) -> String {
    format!(
        "{}|{}|{}",
        family.trim().to_lowercase(),
        u8::from(bold),
        u8::from(italic)
    )
}

#[cfg(feature = "fonts")]
pub(crate) fn measurement_widths(input: &docx_layout::types::Input) -> Result<Vec<(f64, bool)>> {
    use docx_layout::prescan::{SectionLayoutConfig, collect_section_configs, default_columns};
    let options = &input.options;
    let body = SectionLayoutConfig {
        page_size: options
            .page_size
            .clone()
            .unwrap_or(docx_layout::types::Size {
                w: 816.0,
                h: 1056.0,
            }),
        margins: docx_layout::section_breaks::resolve_page_margins(options.margins.as_ref()),
        columns: options.columns.clone(),
    };
    let final_section = SectionLayoutConfig {
        page_size: options
            .final_page_size
            .clone()
            .unwrap_or_else(|| body.page_size.clone()),
        margins: options
            .final_margins
            .clone()
            .unwrap_or_else(|| body.margins.clone()),
        columns: options.columns.clone(),
    };
    let (sections, ends) = collect_section_configs(&input.measured, &body, final_section);
    let widths = sections
        .into_iter()
        .map(|section| {
            let columns = section.columns.unwrap_or_else(default_columns);
            let count = columns
                .column_count()
                .max(columns.columns.as_ref().map_or(0, Vec::len))
                .min(docx_layout::types::MAX_COLUMNS);
            let paginator = docx_layout::page_flow::Paginator::new(
                section.page_size,
                section.margins,
                columns,
                None,
            )?;
            let width = paginator.get_column_width(0);
            Ok((
                width,
                (1..count).all(|index| (paginator.get_column_width(index) - width).abs() < 0.01),
            ))
        })
        .collect::<Result<Vec<_>>>()?;
    Ok((0..input.measured.len())
        .map(|index| widths[ends.partition_point(|end| *end < index)])
        .collect())
}

impl Document {
    pub fn register_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: &[u8],
    ) -> Result<u32> {
        self.fonts
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .register(family, bold, italic, bytes, 1)
    }

    #[cfg(feature = "fonts")]
    pub(crate) fn load_embedded_fonts(&mut self) -> Result<()> {
        let part = |path: &str| {
            self.original_parts
                .iter()
                .find(|(name, _)| name == path)
                .map(|(_, bytes)| bytes.as_slice())
        };
        let fonts = betteroffice_fonts::embedded_font_definitions(
            "word/fontTable.xml",
            part("word/fontTable.xml").unwrap_or_default(),
            part("word/_rels/fontTable.xml.rels").unwrap_or_default(),
            part,
        );
        for font in fonts {
            match self
                .fonts
                .lock()
                .unwrap_or_else(PoisonError::into_inner)
                .register(&font.family, font.bold, font.italic, &font.data, 0)
            {
                Ok(_) | Err(Error::Font(_)) => {}
                Err(error) => return Err(error),
            }
        }
        Ok(())
    }

    /// The own face of `family`, with the name it is reported under, when it may draw `need`.
    #[cfg(any(feature = "raster", feature = "pdf"))]
    fn alternate_face(
        &self,
        fonts: &mut FontRegistry,
        need: &FontRequirement,
        family: &str,
    ) -> Option<(ooxml_text::FontId, String)> {
        let key = chain_key(family, need.bold, need.italic);
        let supplied = fonts.embedded.contains_key(&key) || fonts.application.contains_key(&key);
        if need.exact_alternates && !supplied {
            return None;
        }
        if let Some(id) = fonts.own_face(&key) {
            let used = fonts
                .substituted
                .get(&key)
                .filter(|_| !supplied)
                .map_or(family, |stand_in| stand_in.used.as_str());
            return Some((id, used.to_owned()));
        }
        if need.exact_alternates {
            return None;
        }
        #[cfg(not(feature = "fonts"))]
        {
            None
        }
        #[cfg(feature = "fonts")]
        {
            if let Some(face) = fonts.alternate_faces.get(&key) {
                return Some(face.clone());
            }
            let manager = &self.font_manager;
            if !manager.resolves_family_face(family, need.bold, need.italic) {
                return None;
            }
            let face = manager
                .resolve(family, need.bold, need.italic, &[], LastResortOffice::Word)
                .into_iter()
                .next()?;
            let loaded = face.load().ok();
            let Some(base) = loaded.and_then(|bytes| fonts.register_bytes(&bytes).ok()) else {
                fonts.unloaded += 1;
                return None;
            };
            let id = fonts.measured_as(base, face.measure_as.as_deref().unwrap_or(family));
            fonts.registrations += 1;
            let used = if family.eq_ignore_ascii_case(&face.family) {
                family.to_owned()
            } else {
                face.family
            };
            fonts.alternate_faces.insert(key, (id, used.clone()));
            Some((id, used))
        }
    }

    /// Whether more than a general fallback draws `family`: a face of it in some style, or the
    /// one its name leads to. Behind an exact alternate only a face of the style itself counts.
    #[cfg(any(feature = "raster", feature = "pdf"))]
    fn draws_family(&self, fonts: &FontRegistry, need: &FontRequirement, family: &str) -> bool {
        let (bold, italic) = (need.bold, need.italic);
        #[cfg(feature = "fonts")]
        if !need.exact_alternates
            && self
                .font_manager
                .draws_family(family, bold, italic, LastResortOffice::Word)
        {
            return true;
        }
        let supplied = |(bold, italic)| {
            let key = chain_key(family, bold, italic);
            fonts.embedded.contains_key(&key) || fonts.application.contains_key(&key)
        };
        let styles = [(false, false), (true, false), (false, true), (true, true)];
        fonts.own_face(&chain_key(family, bold, italic)).is_some()
            || !need.exact_alternates && styles.into_iter().any(supplied)
    }

    /// Puts the face of the first available alternate in front of the chain of every family
    /// without a face of its own. An alternate that fails to load counts as missing.
    #[cfg(any(feature = "raster", feature = "pdf"))]
    pub(crate) fn resolve_alternates(
        &self,
        fonts: &mut FontRegistry,
        needs: &[FontRequirement],
        aliases: &mut BackstopFonts,
    ) {
        for need in needs {
            let key = chain_key(&need.family, need.bold, need.italic);
            let painted = docx_layout::measure_blocks::css_primary_family(&need.family);
            if need.alternates.is_empty()
                || [need.family.as_str(), painted]
                    .into_iter()
                    .any(|family| self.draws_family(fonts, need, family))
            {
                continue;
            }
            let alternate = need
                .alternates
                .iter()
                .find_map(|family| self.alternate_face(fonts, need, family));
            let Some((id, used)) = alternate else {
                continue;
            };
            let mut ids = aliases.remove(&key).map(|(ids, _)| ids).unwrap_or_default();
            ids.insert(0, id);
            aliases.insert(
                key,
                (
                    ids,
                    Substituted {
                        requested: need.family.trim().to_owned(),
                        used,
                        reason: SubstitutionReason::Fallback,
                    },
                ),
            );
        }
    }

    /// Resolves, or backstops, the fonts `page` draws. With `count_runs`, returns the
    /// stand-ins of the page's own text runs, read under the same lock.
    #[cfg(any(feature = "raster", feature = "pdf"))]
    pub(crate) fn prepare_display_fonts(
        &self,
        fonts: &mut FontRegistry,
        display: &DisplayList,
        page: usize,
        policy: FontPolicy,
        count_runs: bool,
        aliases: &mut BackstopFonts,
    ) -> Result<Vec<FontSubstitution>> {
        let Some(page) = display.pages.get(page) else {
            return Ok(Vec::new());
        };
        let mut groups: Vec<&[Primitive]> = vec![&page.primitives];
        groups.extend(
            [&page.header, &page.footer]
                .into_iter()
                .flatten()
                .map(|parts| parts.primitives.as_slice()),
        );
        groups.extend(
            page.note_areas
                .iter()
                .map(|area| area.primitives.as_slice()),
        );
        let requests: Vec<_> = groups
            .into_iter()
            .flatten()
            .filter_map(|primitive| match primitive {
                Primitive::Text(run) => text_requirement(run),
                _ => None,
            })
            .collect();
        #[cfg(feature = "fonts")]
        fonts.resolve(&self.font_manager, &requests)?;
        fonts.backstop(&requests, policy, aliases);
        let mut runs = BTreeMap::new();
        if count_runs {
            for request in &requests {
                *runs.entry(request.key.clone()).or_insert(0) += 1;
            }
        }
        Ok(fonts.substitutions(&runs, aliases))
    }
}

/// The text runs per chain key of `needs`.
#[cfg(any(feature = "raster", feature = "pdf"))]
pub(crate) fn run_counts(needs: &[FontRequirement]) -> BTreeMap<String, u32> {
    needs
        .iter()
        .map(|need| (chain_key(&need.family, need.bold, need.italic), need.runs))
        .collect()
}

/// The family and style a text run's font shorthand names first.
#[cfg(any(feature = "raster", feature = "pdf"))]
fn text_face(run: &docx_layout::display_list::TextRunPrimitive) -> Option<(String, bool, bool)> {
    let (style, family) = run.font.split_once("px")?;
    let family = family
        .trim()
        .split(',')
        .next()
        .unwrap_or_default()
        .trim_matches(['\'', '"']);
    let bold = style.split_whitespace().any(|word| {
        matches!(word, "bold" | "bolder") || word.parse::<u16>().is_ok_and(|weight| weight >= 600)
    });
    let italic = style
        .split_whitespace()
        .any(|word| matches!(word, "italic" | "oblique"));
    Some((family.to_owned(), bold, italic))
}

#[cfg(any(feature = "raster", feature = "pdf"))]
fn text_requirement(run: &docx_layout::display_list::TextRunPrimitive) -> Option<FontRequirement> {
    let (family, bold, italic) = text_face(run)?;
    Some(FontRequirement {
        key: chain_key(&family, bold, italic),
        family,
        bold,
        italic,
        scripts: text_scripts(run),
        characters: Default::default(),
        runs: 0,
        alternates: Vec::new(),
        exact_alternates: false,
    })
}

#[cfg(any(feature = "raster", feature = "pdf"))]
fn text_scripts(run: &docx_layout::display_list::TextRunPrimitive) -> Vec<String> {
    let own = ooxml_text::paragraph_scripts_with_han_fallback([run.text.as_str()], false);
    let Some(paragraph) = run.scripts.as_deref().filter(|scripts| !scripts.is_empty()) else {
        return own;
    };
    let regional = paragraph
        .iter()
        .any(|script| matches!(script.as_str(), "cjk-jp" | "cjk-kr" | "cjk-tc"));
    let mut scripts = paragraph.clone();
    for script in own {
        if (regional && script == "cjk-sc") || scripts.contains(&script) {
            continue;
        }
        scripts.push(script);
    }
    scripts
}

#[cfg(all(test, feature = "fonts", feature = "raster"))]
mod tests {
    use super::text_requirement;
    use docx_layout::display_list::TextRunPrimitive;

    #[test]
    fn a_requirement_without_a_family_resolves_through_the_default_family() {
        use super::{FontRegistry, chain_key};
        use docx_layout::measure_blocks::FontRequirement;
        let options = crate::OpenOptions::default();
        let manager =
            betteroffice_fonts::FontManager::new(&options.font_source, options.font_loading)
                .unwrap();
        let requirement = |family: &str| FontRequirement {
            key: chain_key(family, false, false),
            family: family.to_owned(),
            bold: false,
            italic: false,
            scripts: Vec::new(),
            characters: Default::default(),
            runs: 0,
            alternates: Vec::new(),
            exact_alternates: false,
        };
        let mut empty = FontRegistry::default();
        empty.resolve(&manager, &[requirement("")]).unwrap();
        let mut calibri = FontRegistry::default();
        calibri
            .resolve(&manager, &[requirement("Calibri")])
            .unwrap();
        let chain = &empty.chains[&chain_key("", false, false)];
        assert!(!chain.is_empty());
        assert_eq!(
            chain.len(),
            calibri.chains[&chain_key("Calibri", false, false)].len()
        );
    }

    /// Each chain entry for a run of `family` as "<face family> <style> <view|raw>".
    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    fn chain(
        source: &betteroffice_fonts::FontSource,
        family: &str,
        bold: bool,
        italic: bool,
        scripts: &[&str],
    ) -> Vec<String> {
        use super::{FontManager, FontRegistry, LastResortOffice, chain_key};
        use docx_layout::measure_blocks::FontRequirement;
        let manager = FontManager::new(source, Default::default()).unwrap();
        let scripts: Vec<String> = scripts.iter().map(|script| (*script).to_owned()).collect();
        let key = chain_key(family, bold, italic);
        let mut registry = FontRegistry::default();
        registry
            .resolve(
                &manager,
                &[FontRequirement {
                    key: key.clone(),
                    family: family.to_owned(),
                    bold,
                    italic,
                    scripts: scripts.clone(),
                    characters: Default::default(),
                    runs: 0,
                    alternates: Vec::new(),
                    exact_alternates: false,
                }],
            )
            .unwrap();
        let faces: Vec<_> = manager
            .resolve(family, bold, italic, &scripts, LastResortOffice::Word)
            .into_iter()
            .map(|face| (registry.store.find_face(&face.load().unwrap()), face))
            .collect();
        registry.chains[&key]
            .iter()
            .map(|&id| {
                let owner = registry.store.byte_owner(id).unwrap_or(id);
                let (_, face) = faces
                    .iter()
                    .find(|(known, _)| *known == Some(owner))
                    .expect("every chain entry is a resolved face");
                let style = match (face.bold, face.italic) {
                    (false, false) => "regular",
                    (true, false) => "bold",
                    (false, true) => "italic",
                    (true, true) => "bold italic",
                };
                let kind = if registry.views.values().any(|view| *view == id) {
                    "view"
                } else {
                    "raw"
                };
                format!("{} {style} {kind}", face.family)
            })
            .collect()
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    fn bundled_chain(family: &str, bold: bool, scripts: &[&str]) -> Vec<String> {
        let source = crate::OpenOptions::default().font_source;
        chain(&source, family, bold, false, scripts)
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn a_bundled_family_with_hebrew_text_chains_its_face_then_the_last_resort_then_hebrew() {
        assert_eq!(
            bundled_chain("Cambria", false, &["hebrew"]),
            [
                "Caladea regular view",
                "Liberation Serif regular view",
                "Noto Sans Hebrew regular raw"
            ]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn a_bundled_family_with_cjk_text_chains_its_face_then_the_last_resort_then_cjk() {
        assert_eq!(
            bundled_chain("Calibri", false, &["cjk-jp"]),
            [
                "Carlito regular view",
                "Liberation Sans regular view",
                "Noto Sans JP regular raw"
            ]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn an_unbundled_family_with_cjk_text_chains_the_last_resort_then_the_glyph_fallback_then_cjk() {
        assert_eq!(
            bundled_chain("Segoe UI Heavy", false, &["cjk-jp"]),
            [
                "Selawik bold view",
                "Liberation Sans regular view",
                "Noto Sans JP regular raw"
            ]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn an_unbundled_family_with_hebrew_text_chains_the_last_resort_then_the_glyph_fallback_then_hebrew()
     {
        assert_eq!(
            bundled_chain("Segoe UI Black", false, &["hebrew"]),
            [
                "Selawik bold view",
                "Liberation Sans regular view",
                "Noto Sans Hebrew regular raw"
            ]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn aptos_narrow_chains_its_stand_in_then_the_word_base_face_then_hebrew() {
        assert_eq!(
            bundled_chain("Aptos Narrow", false, &["hebrew"]),
            [
                "Carlito regular view",
                "Liberation Sans regular view",
                "Noto Sans Hebrew regular raw"
            ]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn a_family_whose_face_is_the_base_face_drops_the_last_resort() {
        assert_eq!(
            bundled_chain("Arial", true, &[]),
            ["Liberation Sans bold view"]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn a_glyph_fallback_that_is_the_last_resort_chains_once() {
        assert_eq!(
            bundled_chain("Segoe UI", false, &[]),
            ["Selawik regular view", "Liberation Sans regular view"]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    struct LastResortCarlito(betteroffice_fonts::BundledFonts);

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    impl LastResortCarlito {
        fn face(
            &self,
            family: &str,
            bold: bool,
            italic: bool,
        ) -> betteroffice_fonts::FontFaceHandle {
            use betteroffice_fonts::resolve_bundled_family_face;
            let face = resolve_bundled_family_face(family, bold, italic).unwrap();
            let fonts = self.0.clone();
            betteroffice_fonts::FontFaceHandle::new(family, bold, italic, move || {
                fonts.load_face(face)
            })
        }
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    impl betteroffice_fonts::FontProvider for LastResortCarlito {
        fn resolve_family(
            &self,
            family: &str,
            bold: bool,
            italic: bool,
        ) -> Option<betteroffice_fonts::FontFaceHandle> {
            if family == "Segoe UI" {
                Some(self.face("Liberation Sans", bold, italic))
            } else {
                None
            }
        }

        fn resolve_script_fallback(
            &self,
            _script: &str,
            _bold: bool,
            _italic: bool,
        ) -> Option<betteroffice_fonts::FontFaceHandle> {
            None
        }

        fn resolve_glyph_fallback(
            &self,
            _family: &str,
            _bold: bool,
            _italic: bool,
            _office: super::LastResortOffice,
        ) -> Option<betteroffice_fonts::FontFaceHandle> {
            None
        }

        fn resolve_last_resort(
            &self,
            _family: &str,
            bold: bool,
            italic: bool,
            _office: super::LastResortOffice,
        ) -> betteroffice_fonts::FontFaceHandle {
            self.face("Carlito", bold, italic)
        }
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn a_provider_without_a_glyph_fallback_keeps_its_primary_first() {
        use betteroffice_fonts::BundledFonts;
        let fonts = BundledFonts::new(Default::default()).unwrap();
        let provider = std::sync::Arc::new(LastResortCarlito(fonts));
        let source = betteroffice_fonts::FontSource::Provider(provider);
        assert_eq!(
            chain(&source, "Segoe UI", false, false, &[]),
            ["Liberation Sans regular view", "Carlito regular view"]
        );
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    fn assert_resolvers_agree(
        manager: &super::FontManager,
        family: &str,
        bold: bool,
        italic: bool,
        scripts: &[String],
    ) {
        use super::LastResortOffice;
        let describe = |faces: &[betteroffice_fonts::FontFaceHandle]| -> Vec<(String, Vec<u8>)> {
            faces
                .iter()
                .map(|face| (format!("{face:?}"), face.load().unwrap()))
                .collect()
        };
        for office in [LastResortOffice::PowerPoint, LastResortOffice::Word] {
            let faces = manager.resolve(family, bold, italic, scripts, office);
            let (fallback_faces, glyph) =
                manager.resolve_with_glyph_fallback(family, bold, italic, scripts, office);
            let case = format!("{family} bold={bold} italic={italic} {scripts:?} {office:?}");
            assert!(!faces.is_empty(), "{case}");
            assert!(describe(&faces) == describe(&fallback_faces), "{case}");
            assert!(glyph.is_none_or(|index| index < faces.len()), "{case}");
        }
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-cjk"))]
    #[test]
    fn resolve_and_resolve_with_glyph_fallback_return_the_same_faces() {
        use betteroffice_fonts::BundledFonts;
        let fonts = BundledFonts::new(Default::default()).unwrap();
        let provider = std::sync::Arc::new(LastResortCarlito(fonts));
        let sources = [
            crate::OpenOptions::default().font_source,
            betteroffice_fonts::FontSource::Provider(provider),
        ];
        let families = ["Cambria", "Calibri", "Segoe UI", "Segoe UI Heavy", "Arial"];
        let scripts = [
            Vec::new(),
            vec!["hebrew".to_owned()],
            vec!["cjk-jp".to_owned()],
        ];
        for source in &sources {
            let manager = super::FontManager::new(source, Default::default()).unwrap();
            for family in families {
                for (bold, italic) in [(false, false), (true, false), (false, true), (true, true)] {
                    for scripts in &scripts {
                        assert_resolvers_agree(&manager, family, bold, italic, scripts);
                    }
                }
            }
        }
    }

    fn run(text: &str, scripts: &[&str]) -> TextRunPrimitive {
        serde_json::from_value(serde_json::json!({
            "text": text, "x": 0.0, "baselineY": 0.0, "width": 10.0,
            "font": "bold 16px 'MS Mincho', serif", "color": "#000000", "scripts": scripts
        }))
        .unwrap()
    }

    #[test]
    fn text_requirements_keep_their_own_scripts_next_to_the_paragraph_choice() {
        let field = text_requirement(&run("مرحبا", &["cjk-jp"])).unwrap();
        assert_eq!(field.scripts, ["cjk-jp", "arabic"]);
        let marker = text_requirement(&run("١.", &["cjk-jp"])).unwrap();
        assert_eq!(marker.scripts, ["cjk-jp", "arabic"]);
        assert_eq!(
            text_requirement(&run("骨", &["cjk-jp"])).unwrap().scripts,
            ["cjk-jp"]
        );
        assert_eq!(
            text_requirement(&run("骨", &["cjk-sc"])).unwrap().scripts,
            ["cjk-sc"]
        );
    }

    #[test]
    fn text_requirements_take_the_paragraph_scripts() {
        let japanese = text_requirement(&run("骨", &["cjk-jp"])).unwrap();
        assert_eq!(
            (japanese.family.as_str(), japanese.bold),
            ("MS Mincho", true)
        );
        assert_eq!(japanese.scripts, ["cjk-jp"]);
        assert_eq!(
            text_requirement(&run("漢字", &[])).unwrap().scripts,
            ["cjk-sc"]
        );
        assert!(
            text_requirement(&run("Latin", &[]))
                .unwrap()
                .scripts
                .is_empty()
        );
    }
}
