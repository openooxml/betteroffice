use std::borrow::Cow;
use std::collections::BTreeMap;
use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};
use docx_layout::display_list::{DisplayList, UnreadableDisplayInput};
use docx_layout::text_placement::FontChains;
use serde_json::{Value, json};

use crate::font::BackstopFonts;
use crate::requirements::{engine_requirements, json_error, layout_package, render_error};
use crate::{Document, DocumentPages, Error, ParseLimits, Result};

type RetainedDisplayList = (DisplayList, Vec<UnreadableDisplayInput>);

impl Document {
    pub(crate) fn model_display_list(
        &self,
        policy: FontPolicy,
        build: &dyn Fn(usize) -> bool,
    ) -> Result<(
        Option<RetainedDisplayList>,
        BackstopFonts,
        Vec<FontSubstitution>,
    )> {
        self.with_model_layout(policy, |engine, chains| {
            Ok(engine.retained_pages_display_list(chains, build).ok())
        })
    }

    /// Reads from zero-based `start`, through the end for `limit = None`.
    /// Past the end, returns no pages and the full `page_count`. Each call lays
    /// out the whole document once and draws nothing. Headers, footers and
    /// notes have their own fields. A missing font is measured with another face,
    /// which `RenderedPage::substitutions` names.
    pub fn read_pages(&self, start: usize, limit: Option<usize>) -> Result<DocumentPages> {
        Ok(self.read_pages_and_missing_fonts(start, limit)?.0)
    }

    /// [`Document::read_pages`] with the missing text fonts, for the bindings.
    #[doc(hidden)]
    pub fn read_pages_and_missing_fonts(
        &self,
        start: usize,
        limit: Option<usize>,
    ) -> Result<(DocumentPages, Vec<String>)> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            let read = |engine: &docx_edit::EngineSession, _: &BTreeMap<String, Vec<u32>>| {
                engine.read_pages(start, limit).map_err(render_error)
            };
            let policy = FontPolicy::default();
            let (pages, _, fonts) = if self.renders_from_model() {
                self.with_model_layout(policy, read)?
            } else {
                self.with_saved_engine(|engine, package, _| {
                    self.with_retained_layout(engine, package, policy, read)
                })?
            };
            let mut missing: Vec<_> = fonts
                .into_iter()
                .filter(|font| font.reason == SubstitutionReason::Fallback)
                .map(|font| font.requested)
                .filter(|family| {
                    let name = family.to_ascii_lowercase();
                    ooxml_text::symbol_font::SymbolFont::named(family).is_none()
                        && !name
                            .split_whitespace()
                            .any(|word| word.ends_with("symbol") || word.ends_with("symbols"))
                        && !name.ends_with(" math")
                })
                .collect();
            missing.dedup_by(|a, b| a.eq_ignore_ascii_case(b));
            Ok((pages, missing))
        })
    }

    fn with_model_layout<T>(
        &self,
        policy: FontPolicy,
        consume: impl FnOnce(&docx_edit::EngineSession, &BTreeMap<String, Vec<u32>>) -> Result<T>,
    ) -> Result<(T, BackstopFonts, Vec<FontSubstitution>)> {
        let package = layout_package(self.model())?;
        let engine = docx_edit::EngineSession::new(1);
        docx_edit::seed_from_parsed_docx(
            engine.doc(),
            self.envelope(),
            self.original_parts.clone(),
            self.source_bytes(),
            self.source_depth,
        )
        .map_err(render_error)?;
        self.with_retained_layout(&engine, &package, policy, consume)
    }

    fn with_retained_layout<T>(
        &self,
        engine: &docx_edit::EngineSession,
        package: &Value,
        policy: FontPolicy,
        consume: impl FnOnce(&docx_edit::EngineSession, &BTreeMap<String, Vec<u32>>) -> Result<T>,
    ) -> Result<(T, BackstopFonts, Vec<FontSubstitution>)> {
        self.with_layout_request(engine, package, policy, |request, chains| {
            engine
                .layout_document_with_regions_retained(request)
                .map_err(render_error)?;
            consume(engine, chains)
        })
    }

    fn with_saved_engine<T>(
        &self,
        consume: impl FnOnce(&docx_edit::EngineSession, &Value, usize) -> Result<T>,
    ) -> Result<T> {
        let bytes = self.save()?;
        let (parsed, parts, depth) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
            &bytes,
            docx_parse::S9ParseOptions {
                detect_variables: false,
                source_ordinals: true,
                ..Default::default()
            },
            &ParseLimits::default(),
        )?;
        docx_parse::nesting::with_nesting_stack(depth, || {
            let package = serde_json::to_value(&parsed.document.package).map_err(json_error)?;
            let engine = docx_edit::EngineSession::new(1);
            docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth)
                .map_err(render_error)?;
            consume(&engine, &package, depth)
        })
    }

    pub(crate) fn with_saved_display_list<T>(
        &self,
        policy: FontPolicy,
        consume: impl FnOnce(&DisplayList, BackstopFonts, Vec<FontSubstitution>) -> Result<T>,
    ) -> Result<T> {
        self.with_saved_engine(|engine, package, depth| {
            let (display_list, aliases, report) =
                self.with_layout_request(engine, package, policy, |request, chains| {
                    let output = engine
                        .layout_document_with_regions_json(request)
                        .map_err(render_error)?;
                    let mut output: Value = docx_parse::json::reparse_scanned_model(&output, depth)
                        .map_err(|error| match error {
                            docx_parse::ParseError::Canonical(message) => Error::Render(message),
                            error => error.into(),
                        })?;
                    output["fontChains"] = json!(chains);
                    docx_layout::build_display_list_from_layout(output).map_err(Error::Render)
                })?;
            consume(&display_list, aliases, report)
        })
    }

    fn with_layout_request<T>(
        &self,
        engine: &docx_edit::EngineSession,
        package: &Value,
        policy: FontPolicy,
        layout: impl FnOnce(&str, &BTreeMap<String, Vec<u32>>) -> Result<T>,
    ) -> Result<(T, BackstopFonts, Vec<FontSubstitution>)> {
        let mut request = docx_edit::layout_request::region_layout_request(package, 24.0);
        request["measurement"] = docx_edit::layout_request::measurement(package);
        let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        let requirements = engine_requirements(engine, &request)?;
        #[cfg(feature = "fonts")]
        fonts.resolve(&self.font_manager, &requirements)?;
        let mut aliases = BackstopFonts::new();
        fonts.backstop(&requirements, policy, &mut aliases);
        let report = fonts.substitutions(&crate::font::run_counts(&requirements), &aliases);
        #[cfg(feature = "fonts")]
        let mut chains = fonts.layout_chains(&requirements);
        #[cfg(not(feature = "fonts"))]
        let mut chains: BTreeMap<String, Vec<u32>> = fonts
            .chains
            .iter()
            .map(|(key, ids)| (key.clone(), ids.iter().map(|id| id.to_u32()).collect()))
            .collect();
        chains.extend(
            aliases
                .iter()
                .map(|(key, (id, _))| (key.clone(), vec![id.to_u32()])),
        );
        request["measurement"]["fontChains"] = json!(chains);
        let request = request.to_string();
        let display_list = docx_layout::with_measure_font_store(&mut fonts.store, || {
            layout(request.as_str(), &chains)
        });
        drop(fonts);
        Ok((display_list?, aliases, report))
    }
}

pub(crate) fn display_font_chains(
    chains: &FontChains,
    aliases: BackstopFonts,
) -> Cow<'_, FontChains> {
    if aliases.is_empty() {
        Cow::Borrowed(chains)
    } else {
        let mut chains = chains.clone();
        chains.extend(aliases.into_iter().map(|(key, (id, _))| (key, vec![id])));
        Cow::Owned(chains)
    }
}
