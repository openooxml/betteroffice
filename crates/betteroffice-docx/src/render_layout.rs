use std::borrow::Cow;
use std::collections::BTreeMap;
#[cfg(feature = "raster")]
use std::rc::Rc;
use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};
use docx_layout::display_list::{DisplayList, UnreadableDisplayInput};
use docx_layout::text_placement::FontChains;
use serde_json::{Value, json};

use crate::font::BackstopFonts;
use crate::requirements::{engine_requirements, json_error, layout_package, render_error};
use crate::{Document, DocumentPages, Error, ParseLimits, Result};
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

    fn with_model_layout<T>(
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
        let (parsed, parts, depth, _) = docx_parse::s9::parse_docx_s9_wire_parts_with_depth(
            &bytes,
            docx_parse::S9ParseOptions {
                detect_variables: false,
                source_ordinals: true,
                ..Default::default()
            },
            limits,
            |_| None,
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

    pub(crate) fn with_saved_display_list<T>(
        &self,
        policy: FontPolicy,
        consume: impl FnOnce(&DisplayList, BackstopFonts, Vec<FontSubstitution>) -> Result<T>,
    ) -> Result<T> {
        self.with_saved_engine(&ParseLimits::default(), |engine, package, depth| {
            let (display_list, aliases, report) =
                self.with_layout_request(engine, package, policy, |request, chains| {
                    saved_display_list(engine, request, chains, depth)
                })?;
            consume(&display_list, aliases, report)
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
        if policy == FontPolicy::Fallback {
            fonts.table_aliases(engine, &requirements, &mut aliases);
        }
        let report = fonts.substitutions(&crate::font::run_counts(&requirements), &aliases);
        let mut chains = fonts.layout_chains(&requirements);
        chains.extend(
            aliases
                .iter()
                .map(|(key, (ids, _))| (key.clone(), ids.iter().map(|id| id.to_u32()).collect())),
        );
        engine.set_host_resolved_font_alternates(true);
        let display_list = docx_layout::with_measure_font_store(&mut fonts.store, || {
            request["measurement"]["fontChains"] = json!(chains);
            let request = request.to_string();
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
        chains.extend(aliases.into_iter().map(|(key, (ids, _))| (key, ids)));
        Cow::Owned(chains)
    }
}

#[cfg(all(test, feature = "raster"))]
#[test]
fn review_case_saved_font_chains() {
    let parts=[
        ("[Content_Types].xml",r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/></Types>"#),
        ("_rels/.rels",r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
        ("word/_rels/document.xml.rels",r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="fonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>"#),
        ("word/document.xml",r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Garden" w:hAnsi="Garden"/></w:rPr><w:t>Silver</w:t></w:r></w:p></w:body></w:document>"#),
        ("word/fontTable.xml",r#"<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:font w:name="Garden"><w:altName w:val="Orchard"/></w:font></w:fonts>"#),
    ].map(|(name,xml)|(name.to_owned(),xml.as_bytes().to_vec()));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let mut doc = Document::open(&bytes).unwrap();
    let face = doc
        .register_font(
            "Orchard",
            false,
            false,
            include_bytes!("../../ooxml-text/tests/fonts/NotoSansKR-Subset.otf"),
        )
        .unwrap();
    let engine = docx_edit::EngineSession::new(1);
    docx_edit::seed_from_parsed_docx(
        engine.doc(),
        doc.envelope(),
        doc.original_parts.to_vec(),
        doc.source_bytes(),
        doc.source_depth,
    )
    .unwrap();
    let package = layout_package(doc.model()).unwrap();
    let (_, aliases, report) = doc
        .with_layout_request(&engine, &package, Default::default(), |request, chains| {
            assert_eq!(chains["garden|0|0"][0], face);
            assert_eq!(chains["garden|0|0"], chains["orchard|0|0"]);
            let input: Value = serde_json::from_str(request).unwrap();
            assert_eq!(input["measurement"]["fontChains"]["garden|0|0"][0], face);
            Ok(())
        })
        .unwrap();
    assert_eq!(aliases["garden|0|0"].0[0].to_u32(), face);
    assert!(
        report
            .iter()
            .any(|entry| entry.requested.eq_ignore_ascii_case("garden")
                && entry.used.eq_ignore_ascii_case("orchard"))
    );
    let original = doc
        .register_font(
            "Garden",
            false,
            false,
            include_bytes!("../../base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf"),
        )
        .unwrap();
    let (_, aliases, _) = doc
        .with_layout_request(&engine, &package, Default::default(), |_, chains| {
            assert_eq!(chains["garden|0|0"][0], original);
            Ok(())
        })
        .unwrap();
    assert!(!aliases.contains_key("garden|0|0"));
}

#[cfg(all(test, feature = "raster"))]
#[test]
fn registered_base_latin_face_is_preserved_in_layout_and_saved_rendering() {
    use docx_layout::display_list::Primitive;

    const BASE_LATIN: &[u8] =
        include_bytes!("../../base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf");
    const ORCHARD: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");

    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="fonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>"#,
        ),
        (
            "word/document.xml",
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Garden" w:hAnsi="Garden"/></w:rPr><w:t>Silver lanterns in the courtyard</w:t></w:r></w:p></w:body></w:document>"#,
        ),
        (
            "word/fontTable.xml",
            r#"<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:font w:name="Garden"><w:altName w:val="Orchard"/></w:font></w:fonts>"#,
        ),
    ]
    .map(|(name, xml)| (name.to_owned(), xml.as_bytes().to_vec()));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();

    let page_runs = |list: &DisplayList| -> (Vec<u32>, f64) {
        let mut fonts = Vec::new();
        let mut width = 0.0;
        for primitive in &list.pages[0].primitives {
            if let Primitive::GlyphRun(run) = primitive
                && !run.glyphs.is_empty()
            {
                fonts.push(run.font_id);
                width += run.glyphs.iter().map(|g| g.advance).sum::<f64>();
            }
        }
        assert!(!fonts.is_empty(), "expected glyph runs on page 0");
        (fonts, width)
    };

    let measure_line_width = |doc: &Document| -> f64 {
        let package = layout_package(doc.model()).unwrap();
        let engine = docx_edit::EngineSession::new(1);
        docx_edit::seed_from_parsed_docx(
            engine.doc(),
            doc.envelope(),
            doc.original_parts.to_vec(),
            doc.source_bytes(),
            doc.source_depth,
        )
        .unwrap();
        let (width, _, _) = doc
            .with_layout_request(&engine, &package, FontPolicy::Fallback, |request, _| {
                let output: Value = serde_json::from_str(
                    &engine
                        .layout_document_with_regions_json(request)
                        .map_err(render_error)?,
                )
                .map_err(json_error)?;
                Ok(output["measured"][0]["measure"]["lines"][0]["width"]
                    .as_f64()
                    .unwrap())
            })
            .unwrap();
        width
    };

    // Unregistered Garden falls back to registered Orchard in layout, model
    // rendering, and saved rendering.
    let mut doc = Document::open(&bytes).unwrap();
    let orchard = doc.register_font("Orchard", false, false, ORCHARD).unwrap();
    let orchard_measured = measure_line_width(&doc);
    let (model_list, model_aliases, model_report) = doc
        .model_display_list(FontPolicy::Fallback, &|_| true)
        .unwrap();
    let (model_fonts, model_width) = page_runs(&model_list.unwrap().0);
    assert!(
        model_fonts.iter().all(|&id| id == orchard),
        "{model_fonts:?}"
    );
    assert!(
        (model_width - orchard_measured).abs() < 0.05,
        "model_width={model_width}, orchard_measured={orchard_measured}"
    );
    assert_eq!(model_aliases["garden|0|0"].0[0].to_u32(), orchard);
    assert!(
        model_report
            .iter()
            .any(|e| e.requested.eq_ignore_ascii_case("garden")
                && e.used.eq_ignore_ascii_case("orchard"))
    );
    doc.with_saved_display_list(FontPolicy::Fallback, |saved, aliases, report| {
        let (saved_fonts, saved_width) = page_runs(saved);
        assert!(
            saved_fonts.iter().all(|&id| id == orchard),
            "{saved_fonts:?}"
        );
        assert!(
            (saved_width - orchard_measured).abs() < 0.05,
            "saved_width={saved_width}, orchard_measured={orchard_measured}"
        );
        assert_eq!(aliases["garden|0|0"].0[0].to_u32(), orchard);
        assert!(
            report
                .iter()
                .any(|e| e.requested.eq_ignore_ascii_case("garden")
                    && e.used.eq_ignore_ascii_case("orchard"))
        );
        Ok(())
    })
    .unwrap();

    // Explicitly registering the built-in Latin bytes as Garden preserves
    // Garden in layout measurement, model rendering, and saved rendering.
    let garden = doc
        .register_font("Garden", false, false, BASE_LATIN)
        .unwrap();
    let garden_measured = measure_line_width(&doc);
    assert!(
        (garden_measured - orchard_measured).abs() > 1.0,
        "expected distinct measured widths: garden={garden_measured}, orchard={orchard_measured}"
    );
    let (model_list, model_aliases, model_report) = doc
        .model_display_list(FontPolicy::Fallback, &|_| true)
        .unwrap();
    let (model_fonts, model_width) = page_runs(&model_list.unwrap().0);
    assert!(
        model_fonts.iter().all(|&id| id == garden),
        "{model_fonts:?}"
    );
    assert!(
        (model_width - garden_measured).abs() < 0.05,
        "model_width={model_width}, garden_measured={garden_measured}"
    );
    assert!(!model_aliases.contains_key("garden|0|0"));
    assert!(
        !model_report
            .iter()
            .any(|e| e.requested.eq_ignore_ascii_case("garden"))
    );
    doc.with_saved_display_list(FontPolicy::Fallback, |saved, aliases, report| {
        let (saved_fonts, saved_width) = page_runs(saved);
        assert!(
            saved_fonts.iter().all(|&id| id == garden),
            "{saved_fonts:?}"
        );
        assert!(
            (saved_width - garden_measured).abs() < 0.05,
            "saved_width={saved_width}, garden_measured={garden_measured}"
        );
        assert!(!aliases.contains_key("garden|0|0"));
        assert!(
            !report
                .iter()
                .any(|e| e.requested.eq_ignore_ascii_case("garden"))
        );
        Ok(())
    })
    .unwrap();
    let model_png = doc
        .render_png(
            crate::PngTarget { page: 0 },
            &crate::RenderOptions::default(),
        )
        .unwrap();
    let saved_png = doc
        .render_png_saved(
            crate::PngTarget { page: 0 },
            &crate::RenderOptions::default(),
        )
        .unwrap();
    assert_eq!(model_png.bytes, saved_png.bytes);
}

#[cfg(all(test, feature = "raster"))]
#[test]
fn registered_non_declaring_face_is_preserved_against_declaring_alternate() {
    use docx_layout::display_list::Primitive;

    const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
    const LIBERATION: &[u8] =
        include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");

    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="fonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>"#,
        ),
        (
            "word/document.xml",
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Garden" w:hAnsi="Garden"/></w:rPr><w:t>Silver lanterns in the courtyard</w:t></w:r></w:p></w:body></w:document>"#,
        ),
        (
            "word/fontTable.xml",
            r#"<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:font w:name="Garden"><w:altName w:val="Liberation Sans"/></w:font></w:fonts>"#,
        ),
    ]
    .map(|(name, xml)| (name.to_owned(), xml.as_bytes().to_vec()));
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();

    let mut doc = Document::open(&bytes).unwrap();
    let _lib = doc
        .register_font("Liberation Sans", false, false, LIBERATION)
        .unwrap();
    let garden = doc.register_font("Garden", false, false, CARLITO).unwrap();

    let first_font = |list: &DisplayList| -> u32 {
        list.pages[0]
            .primitives
            .iter()
            .find_map(|p| match p {
                Primitive::GlyphRun(run) if !run.glyphs.is_empty() => Some(run.font_id),
                _ => None,
            })
            .unwrap()
    };
    let (model_list, model_aliases, _) = doc
        .model_display_list(FontPolicy::Fallback, &|_| true)
        .unwrap();
    assert_eq!(first_font(&model_list.unwrap().0), garden);
    assert!(!model_aliases.contains_key("garden|0|0"));
    doc.with_saved_display_list(FontPolicy::Fallback, |saved, aliases, _| {
        assert_eq!(first_font(saved), garden);
        assert!(!aliases.contains_key("garden|0|0"));
        Ok(())
    })
    .unwrap();
    let model_png = doc
        .render_png(
            crate::PngTarget { page: 0 },
            &crate::RenderOptions::default(),
        )
        .unwrap();
    let saved_png = doc
        .render_png_saved(
            crate::PngTarget { page: 0 },
            &crate::RenderOptions::default(),
        )
        .unwrap();
    assert_eq!(model_png.bytes, saved_png.bytes);
}
