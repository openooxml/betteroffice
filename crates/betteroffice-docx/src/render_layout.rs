use std::borrow::Cow;
use std::collections::BTreeMap;
#[cfg(feature = "raster")]
use std::rc::Rc;
use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution};
use docx_layout::display_list::{DisplayList, UnreadableDisplayInput};
use docx_layout::text_placement::FontChains;
use serde_json::{Value, json};

use crate::font::BackstopFonts;
use crate::requirements::{engine_requirements, json_error, layout_package, render_error};
use crate::{Document, Error, ParseLimits, Result};
#[cfg(feature = "raster")]
use crate::{RenderOptions, RenderedPage};

type RetainedDisplayList = (DisplayList, Vec<UnreadableDisplayInput>);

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
    pub(crate) fn model_display_list(
        &self,
        policy: FontPolicy,
        build: &dyn Fn(usize) -> bool,
    ) -> Result<(
        Option<RetainedDisplayList>,
        BackstopFonts,
        Vec<FontSubstitution>,
    )> {
        let (engine, package) = self.model_engine()?;
        self.seeded_display_list(&engine, &package, policy, |request, chains| {
            engine
                .layout_document_with_regions_retained(request)
                .map_err(render_error)?;
            Ok(engine.retained_pages_display_list(chains, build).ok())
        })
    }

    pub(crate) fn with_saved_display_list<T>(
        &self,
        policy: FontPolicy,
        consume: impl FnOnce(&DisplayList, BackstopFonts, Vec<FontSubstitution>) -> Result<T>,
    ) -> Result<T> {
        self.with_saved_engine(&ParseLimits::default(), |engine, package, depth| {
            let (display_list, aliases, report) =
                self.seeded_display_list(engine, package, policy, |request, chains| {
                    saved_display_list(engine, request, chains, depth)
                })?;
            consume(&display_list, aliases, report)
        })
    }

    /// Lays the document out and lends `probe` the layout: the model's first, and a saved copy's
    /// when that one fails or `probe` returns `None`. `finish` then paints pages of the display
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
                let (found, aliases, report) = self.seeded_display_list(
                    &engine,
                    &package,
                    FontPolicy::default(),
                    |request, chains| {
                        if engine
                            .layout_document_with_regions_retained(request)
                            .is_err()
                        {
                            return Ok(Ok(None));
                        }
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
                let (found, aliases, report) = self.seeded_display_list(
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

    fn model_engine(&self) -> Result<(docx_edit::EngineSession, Value)> {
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
        Ok((engine, package))
    }

    fn with_saved_engine<T, E: From<Error>>(
        &self,
        limits: &ParseLimits,
        consume: impl FnOnce(&docx_edit::EngineSession, &Value, usize) -> std::result::Result<T, E>,
    ) -> std::result::Result<T, E> {
        let bytes = self.save()?;
        let (parsed, parts, depth) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
            &bytes,
            docx_parse::S9ParseOptions {
                detect_variables: false,
                source_ordinals: true,
                ..Default::default()
            },
            limits,
        )
        .map_err(Error::from)?;
        docx_parse::nesting::with_nesting_stack(depth, || {
            let package = serde_json::to_value(&parsed.document.package).map_err(json_error)?;
            let engine = docx_edit::EngineSession::new(1);
            docx_edit::seed_from_parsed_docx(engine.doc(), parsed, parts, &bytes, depth)
                .map_err(render_error)?;
            consume(&engine, &package, depth)
        })
    }

    fn seeded_display_list<T>(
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
