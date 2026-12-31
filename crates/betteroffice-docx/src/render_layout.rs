use std::borrow::Cow;
use std::collections::BTreeMap;
#[cfg(feature = "raster")]
use std::rc::Rc;
use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};
use docx_layout::display_list::DisplayList;
use docx_layout::text_placement::FontChains;
use serde_json::{Value, json};

use crate::font::BackstopFonts;
use crate::requirements::{engine_requirements, json_error, layout_package, render_error};
use crate::{Document, DocumentPages, Error, ParseLimits, Result};
#[cfg(feature = "raster")]
use crate::{RenderOptions, RenderedPage};

#[cfg(feature = "raster")]
type RetainedDisplayList = (
    DisplayList,
    Vec<docx_layout::display_list::UnreadableDisplayInput>,
);

/// A laid-out document, lent by [`Document::with_render_layout`].
///
/// For betteroffice-agents, no promise.
#[cfg(feature = "raster")]
#[doc(hidden)]
pub struct RenderLayout<'a> {
    pub engine: &'a docx_edit::EngineSession,
    pub request: &'a str,
    chains: &'a BTreeMap<String, Vec<u32>>,
    saved: Option<Rc<DisplayList>>,
}

#[cfg(feature = "raster")]
impl RenderLayout<'_> {
    /// The display list that paints the pages `build` selects, or `None` when this layout cannot
    /// paint all of them.
    ///
    /// For betteroffice-agents, no promise.
    pub fn display(&self, build: &dyn Fn(usize) -> bool) -> Option<Rc<DisplayList>> {
        if let Some(saved) = &self.saved {
            return Some(Rc::clone(saved));
        }
        let (list, unreadable) = self
            .engine
            .retained_pages_display_list(self.chains, build)
            .ok()?;
        unreadable.is_empty().then(|| Rc::new(list))
    }
}

impl Document {
    #[cfg(feature = "raster")]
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
                self.with_saved_engine(&ParseLimits::default(), |engine, package, _| {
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

    pub(crate) fn with_model_layout<T>(
        &self,
        policy: FontPolicy,
        consume: impl FnOnce(&docx_edit::EngineSession, &BTreeMap<String, Vec<u32>>) -> Result<T>,
    ) -> Result<(T, BackstopFonts, Vec<FontSubstitution>)> {
        let (engine, package) = self.model_engine()?;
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

    fn model_engine(&self) -> Result<(docx_edit::EngineSession, Value)> {
        let package = layout_package(self.model())?;
        let engine = docx_edit::EngineSession::new(1);
        docx_edit::seed_from_parsed_docx(
            engine.doc(),
            self.envelope(),
            self.original_parts.to_vec(),
            self.source_bytes(),
            self.source_depth,
        )
        .map_err(render_error)?;
        Ok((engine, package))
    }

    fn with_saved_engine<T, E: From<Error>>(
        &self,
        limits: &ParseLimits,
        consume: impl FnOnce(&docx_edit::EngineSession, &Value, usize) -> std::result::Result<T, E>,
    ) -> std::result::Result<T, E> {
        let bytes = self.save()?;
        let (parsed, parts, depth, _) = self
            .parse_as_opened(|| {
                docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
                    &bytes,
                    docx_parse::S9ParseOptions {
                        detect_variables: false,
                        source_ordinals: true,
                        ..Default::default()
                    },
                    limits,
                    |_| None,
                )
            })
            .map_err(Error::from)?;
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
        consume: impl FnOnce(
            &DisplayList,
            BackstopFonts,
            Vec<FontSubstitution>,
            &docx_edit::EngineSession,
        ) -> Result<T>,
    ) -> Result<T> {
        self.with_saved_engine(&ParseLimits::default(), |engine, package, depth| {
            let (display_list, aliases, report) =
                self.with_layout_request(engine, package, policy, |request, chains| {
                    saved_display_list(engine, request, chains, depth)
                })?;
            consume(&display_list, aliases, report, engine)
        })
    }

    /// Lays the document out and lends `probe` the layout: the model's first, and a saved copy's
    /// when the document was changed or `probe` returns `None`. `finish` then paints pages of the display
    /// list `probe` kept. `probe` runs under the font lock and must not render.
    ///
    /// For betteroffice-agents, no promise.
    #[cfg(feature = "raster")]
    #[doc(hidden)]
    pub fn with_render_layout<T, R, E: From<Error>>(
        &self,
        probe: impl Fn(&RenderLayout<'_>) -> std::result::Result<Option<T>, E>,
        finish: impl FnOnce(
            T,
            &dyn Fn(&DisplayList, usize, f32) -> Result<RenderedPage>,
        ) -> std::result::Result<R, E>,
    ) -> std::result::Result<R, E> {
        let finish = |found, aliases: BackstopFonts, report: Vec<FontSubstitution>| {
            finish(found, &|list, page, scale| {
                let options = RenderOptions {
                    scale,
                    ..RenderOptions::default()
                };
                crate::render::validate_scale(&options)?;
                self.render_display_list_scaled(
                    list,
                    page,
                    &options,
                    aliases.clone(),
                    Some(report.clone()),
                )
            })
        };
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            if self.renders_from_model() {
                let (engine, package) = self.model_engine()?;
                let (found, aliases, report) = self.with_layout_request(
                    &engine,
                    &package,
                    FontPolicy::default(),
                    |request, chains| {
                        engine
                            .layout_document_with_regions_retained(request)
                            .map_err(render_error)?;
                        Ok(probe(&RenderLayout {
                            engine: &engine,
                            request,
                            chains,
                            saved: None,
                        }))
                    },
                )?;
                if let Some(found) = found? {
                    return finish(found, aliases, report);
                }
            }
            self.with_saved_engine(&self.parse_limits, |engine, package, depth| {
                let (found, aliases, report) = self.with_layout_request(
                    engine,
                    package,
                    FontPolicy::default(),
                    |request, chains| {
                        let list = saved_display_list(engine, request, chains, depth)?;
                        Ok(probe(&RenderLayout {
                            engine,
                            request,
                            chains,
                            saved: Some(Rc::new(list)),
                        }))
                    },
                )?;
                let found =
                    found?.ok_or_else(|| Error::Render("page could not be built".into()))?;
                finish(found, aliases, report)
            })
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

fn saved_display_list(
    engine: &docx_edit::EngineSession,
    request: &str,
    chains: &BTreeMap<String, Vec<u32>>,
    depth: usize,
) -> Result<DisplayList> {
    let output = engine
        .layout_document_with_regions_json(request)
        .map_err(render_error)?;
    let mut output: Value =
        docx_parse::json::reparse_scanned_model(&output, depth).map_err(|error| match error {
            docx_parse::ParseError::Canonical(message) => Error::Render(message),
            error => error.into(),
        })?;
    output["fontChains"] = json!(chains);
    docx_layout::build_display_list_from_layout(output).map_err(Error::Render)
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
