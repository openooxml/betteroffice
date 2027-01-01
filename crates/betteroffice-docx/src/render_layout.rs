use std::borrow::Cow;
use std::collections::BTreeMap;
#[cfg(feature = "raster")]
use std::rc::Rc;
use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};
use docx_layout::display_list::DisplayList;
use docx_layout::text_placement::FontChains;
use ooxml_text::FontId;
use serde_json::{Value, json};

use crate::font::BackstopFonts;
use crate::requirements::{engine_requirements, json_error, layout_package, render_error};
use crate::{Document, DocumentPages, Error, ParseLimits, Result};
#[cfg(feature = "raster")]
use crate::{RenderOptions, RenderedPage};

/// What was laid out, with the stand-in fonts it was laid out in and the report of them.
pub(crate) type LaidOut<T> = (T, BackstopFonts, Vec<FontSubstitution>);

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
        pages: &docx_edit::LaidOutPages,
        build: &dyn Fn(usize) -> bool,
    ) -> Option<RetainedDisplayList> {
        let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        docx_layout::with_measure_font_store(&mut fonts.store, || pages.display_list(build)).ok()
    }

    /// Lays the whole document out from the model.
    #[cfg(feature = "raster")]
    pub(crate) fn lay_out_model(
        &self,
        policy: FontPolicy,
    ) -> Result<(LaidOut<docx_edit::LaidOutPages>, Option<usize>)> {
        let (engine, package) = self.model_engine()?;
        let ((chains, aliases, report), registrations) =
            self.lay_out_request(&engine, &package, policy, |request, chains| {
                engine
                    .layout_document_with_regions_retained(request)
                    .map_err(render_error)?;
                Ok(chains.clone())
            })?;
        let pages = engine.into_laid_out_pages(&chains).map_err(render_error)?;
        Ok(((pages, aliases, report), registrations))
    }

    /// Saves the document and lays the whole copy out.
    #[cfg(feature = "raster")]
    pub(crate) fn lay_out_saved(
        &self,
        policy: FontPolicy,
    ) -> Result<(LaidOut<DisplayList>, Option<usize>)> {
        self.with_saved_engine(&ParseLimits::default(), |engine, package, depth| {
            self.lay_out_request(engine, package, policy, |request, chains| {
                saved_display_list(engine, request, chains, depth)
            })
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

    #[cfg(any(feature = "pdf", test))]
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
    ) -> Result<LaidOut<T>> {
        let (laid_out, _) = self.lay_out_request(engine, package, policy, layout)?;
        Ok(laid_out)
    }

    /// The layout with the count of font registrations it was made at, or `None` where a font did
    /// not load that a later layout may find.
    fn lay_out_request<T>(
        &self,
        engine: &docx_edit::EngineSession,
        package: &Value,
        policy: FontPolicy,
        layout: impl FnOnce(&str, &BTreeMap<String, Vec<u32>>) -> Result<T>,
    ) -> Result<(LaidOut<T>, Option<usize>)> {
        let mut request = docx_edit::layout_request::region_layout_request(package, 24.0);
        request["measurement"] = docx_edit::layout_request::measurement(package);
        let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        let unloaded = fonts.unloaded;
        let requirements = engine_requirements(engine, &request)?;
        #[cfg(feature = "fonts")]
        fonts.resolve(&self.font_manager, &requirements)?;
        let mut aliases = BackstopFonts::new();
        fonts.backstop(&requirements, policy, &mut aliases);
        if policy == FontPolicy::Fallback {
            self.resolve_alternates(&mut fonts, &requirements, &mut aliases);
        }
        let report = fonts.substitutions(&crate::font::run_counts(&requirements), &aliases);
        #[cfg(feature = "fonts")]
        let mut chains = fonts.layout_chains(&requirements);
        #[cfg(not(feature = "fonts"))]
        let mut chains: BTreeMap<String, Vec<u32>> = fonts
            .chains
            .iter()
            .map(|(key, ids)| (key.clone(), ids.iter().map(|id| id.to_u32()).collect()))
            .collect();
        for (key, (ids, _)) in &aliases {
            let chain = alias_chain(&fonts.chains, key, ids);
            chains.insert(key.clone(), chain.iter().map(|id| id.to_u32()).collect());
        }
        request["measurement"]["fontChains"] = json!(chains);
        let request = request.to_string();
        let display_list = docx_layout::with_measure_font_store(&mut fonts.store, || {
            layout(request.as_str(), &chains)
        });
        let steady = fonts.unloaded == unloaded;
        #[cfg(feature = "fonts")]
        let steady = steady && !self.font_manager.asks_application();
        let registrations = steady.then_some(fonts.registrations);
        drop(fonts);
        Ok(((display_list?, aliases, report), registrations))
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

fn alias_chain(chains: &FontChains, key: &str, ids: &[FontId]) -> Vec<FontId> {
    if let Some(&head) = ids.first()
        && head.base_latin_style().is_none()
        && let Some(current) = chains.get(key)
    {
        let mut chain = vec![head];
        chain.extend(current.iter().copied().filter(|&id| id != head));
        return chain;
    }
    ids.to_vec()
}

pub(crate) fn display_font_chains(
    chains: &FontChains,
    aliases: BackstopFonts,
) -> Cow<'_, FontChains> {
    if aliases.is_empty() {
        Cow::Borrowed(chains)
    } else {
        let mut display = chains.clone();
        for (key, (ids, _)) in aliases {
            let chain = alias_chain(chains, &key, &ids);
            display.insert(key, chain);
        }
        Cow::Owned(display)
    }
}

#[cfg(all(test, feature = "raster"))]
mod font_table_tests {
    #[cfg(feature = "fonts")]
    use betteroffice_fonts::{
        BundledFontOptions, BundledFonts, FontFaceHandle, FontManager, FontPack, FontSource,
        LastResortOffice,
    };

    use super::*;
    use crate::{PngTarget, RenderOptions};

    const BASE_LATIN: &[u8] =
        include_bytes!("../../base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf");
    const CARLITO: &[u8] = include_bytes!("../../docx-raster/tests/assets/Carlito-Regular.ttf");
    const LIBERATION: &[u8] =
        include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
    #[cfg(feature = "fonts-latin")]
    const CONDENSED: &str = r#"<w:panose1 w:val="020F0506020204030204"/><w:family w:val="swiss"/>"#;

    /// One line of text in `family`, whose font table entry holds `hints`.
    fn open(family: &str, format: &str, hints: &str) -> Document {
        const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let kind = "application/vnd.openxmlformats-officedocument.wordprocessingml";
        let parts = [
            (
                "[Content_Types].xml",
                format!(
                    r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{kind}.document.main+xml"/><Override PartName="/word/fontTable.xml" ContentType="{kind}.fontTable+xml"/></Types>"#
                ),
            ),
            (
                "_rels/.rels",
                format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>"#
                ),
            ),
            (
                "word/_rels/document.xml.rels",
                format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="fonts" Type="{rel}/fontTable" Target="fontTable.xml"/></Relationships>"#
                ),
            ),
            (
                "word/document.xml",
                format!(
                    r#"<w:document {W}><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="{family}" w:hAnsi="{family}"/>{format}</w:rPr><w:t>Silver lanterns in the courtyard</w:t></w:r></w:p></w:body></w:document>"#
                ),
            ),
            (
                "word/fontTable.xml",
                format!(r#"<w:fonts {W}><w:font w:name="{family}">{hints}</w:font></w:fonts>"#),
            ),
        ]
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()));
        Document::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
    }

    fn alt_name(families: &str) -> String {
        format!(r#"<w:altName w:val="{families}"/>"#)
    }

    /// The face and width the page draws its text with, and the stand-ins as
    /// "requested -> used", the same for the model and the saved document.
    fn drawn(doc: &Document) -> (u32, f64, Vec<String>) {
        let read = |list: &DisplayList, report: &[FontSubstitution]| {
            let glyphs: Vec<_> = list.pages[0]
                .primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    docx_layout::display_list::Primitive::GlyphRun(run)
                        if !run.glyphs.is_empty() =>
                    {
                        Some(run)
                    }
                    _ => None,
                })
                .collect();
            assert!(glyphs.iter().all(|run| run.font_id == glyphs[0].font_id));
            let width = glyphs
                .iter()
                .flat_map(|run| &run.glyphs)
                .map(|glyph| glyph.advance)
                .sum::<f64>();
            let report = report
                .iter()
                // No run names the document's default family.
                .filter(|entry| entry.requested != "Calibri" || entry.runs > 0)
                .map(|entry| format!("{} -> {}", entry.requested, entry.used))
                .collect();
            (glyphs[0].font_id, width, report)
        };
        let (list, _, report) = model_display_list(doc).unwrap();
        let model = read(&list.unwrap().0, &report);
        doc.with_saved_display_list(FontPolicy::Fallback, |list, _, report, _| {
            assert_eq!(read(list, &report), model);
            Ok(())
        })
        .unwrap();
        assert_eq!(
            png(doc),
            doc.render_png_saved(PngTarget { page: 0 }, &RenderOptions::default())
                .unwrap()
                .bytes
        );
        model
    }

    fn model_display_list(
        doc: &Document,
    ) -> Result<(
        Option<RetainedDisplayList>,
        BackstopFonts,
        Vec<FontSubstitution>,
    )> {
        let layout = doc.kept_model_layout(FontPolicy::Fallback)?;
        let list = doc.model_display_list(&layout.pages, &|_| true);
        Ok((list, layout.aliases.clone(), layout.report.clone()))
    }

    fn families(doc: &Document) -> Vec<String> {
        let needs = doc.fonts_used().unwrap();
        needs.into_iter().map(|need| need.family).collect()
    }

    fn png(doc: &Document) -> Vec<u8> {
        doc.render_png(PngTarget { page: 0 }, &RenderOptions::default())
            .unwrap()
            .bytes
    }

    #[cfg(feature = "fonts")]
    fn missing_pack() -> BundledFontOptions {
        BundledFontOptions {
            packs: vec![FontPack::Intl],
            base_url: Some("missing-font-pack".into()),
        }
    }

    #[cfg(feature = "fonts")]
    fn with_source(source: &FontSource, family: &str, hints: &str) -> Document {
        let mut doc = open(family, "", hints);
        let manager = FontManager::new(source, Default::default()).unwrap();
        doc.font_manager = manager.into();
        doc
    }

    #[cfg(feature = "fonts")]
    fn with_missing_pack(family: &str, hints: &str) -> Document {
        with_source(&FontSource::Bundled(missing_pack()), family, hints)
    }

    #[cfg(feature = "fonts")]
    #[test]
    fn a_registered_alternate_works_without_its_pack_file() {
        let mut doc = with_missing_pack("Garden", &alt_name("Noto Sans Thai"));
        let registered = doc
            .register_font("Noto Sans Thai", false, false, CARLITO)
            .unwrap();
        let (face, _, report) = drawn(&doc);
        assert_eq!(face, registered);
        assert_eq!(report, ["Garden -> Noto Sans Thai"]);
        let (_, aliases, _) = model_display_list(&doc).unwrap();
        let chain = &aliases["garden|0|0"].0;
        assert_eq!(chain[0].to_u32(), registered);
        assert_eq!(chain[1..], [ooxml_text::FontId::base_latin(false, false)]);
    }

    #[cfg(all(feature = "fonts", feature = "raster"))]
    #[test]
    fn a_layout_without_a_missing_pack_file_is_not_kept() {
        for (hints, kept) in [(String::new(), true), (alt_name("Noto Sans Thai"), false)] {
            let doc = with_missing_pack("Garden", &hints);
            assert_eq!(png(&doc), png(&doc));
            assert_eq!(keeps_a_layout(&doc), kept, "{hints}");
        }
    }

    /// An application's source that has `Orchard` only once it is `ready`.
    #[cfg(feature = "fonts")]
    #[derive(Default)]
    struct LateOrchard {
        ready: std::sync::atomic::AtomicBool,
    }

    #[cfg(feature = "fonts")]
    impl betteroffice_fonts::FontProvider for LateOrchard {
        fn resolve_family(&self, family: &str, bold: bool, italic: bool) -> Option<FontFaceHandle> {
            let ready = self.ready.load(std::sync::atomic::Ordering::Relaxed);
            (ready && family == "Orchard")
                .then(|| FontFaceHandle::new(family, bold, italic, || Ok(CARLITO.to_vec())))
        }

        fn resolve_script_fallback(&self, _: &str, _: bool, _: bool) -> Option<FontFaceHandle> {
            None
        }

        fn resolve_glyph_fallback(
            &self,
            _: &str,
            _: bool,
            _: bool,
            _: LastResortOffice,
        ) -> Option<FontFaceHandle> {
            None
        }

        fn resolve_last_resort(
            &self,
            _: &str,
            bold: bool,
            italic: bool,
            _: LastResortOffice,
        ) -> FontFaceHandle {
            FontFaceHandle::new("Liberation Sans", bold, italic, || Ok(LIBERATION.to_vec()))
        }
    }

    #[cfg(feature = "fonts")]
    fn keeps_a_layout(doc: &Document) -> bool {
        let mut layouts = doc.kept_layouts.lock().unwrap();
        matches!(layouts.model(), crate::kept_layout::Slot::Kept(..))
    }

    #[cfg(feature = "fonts")]
    #[test]
    fn a_layout_in_fonts_of_an_application_is_not_kept() {
        let forwarded = std::sync::Arc::new(BundledFonts::new(missing_pack()).unwrap());
        let late = std::sync::Arc::new(LateOrchard::default());
        let opened = |source: &FontSource| with_source(source, "Garden", &alt_name("Orchard"));
        for (source, kept) in [
            (FontSource::Bundled(missing_pack()), true),
            (FontSource::Backstop, true),
            (FontSource::Provider(forwarded), false),
            (FontSource::Provider(late.clone()), false),
        ] {
            let doc = opened(&source);
            assert_eq!(png(&doc), png(&doc));
            assert_eq!(keeps_a_layout(&doc), kept, "{source:?}");
        }

        let doc = opened(&FontSource::Provider(late.clone()));
        let before = [(); 2].map(|()| png(&doc));
        late.ready.store(true, std::sync::atomic::Ordering::Relaxed);
        assert!(png(&doc) != before[1]);
        assert_eq!(drawn(&doc).2, ["Garden -> Orchard"]);
    }

    #[cfg(feature = "fonts")]
    #[test]
    fn a_missing_pack_file_skips_only_the_unavailable_alternate() {
        let hinted = with_missing_pack("Garden", &alt_name("Noto Sans Thai"));
        assert_eq!(png(&hinted), png(&with_missing_pack("Garden", "")));
        let mut next = with_missing_pack("Garden", &alt_name("Noto Sans Thai, Orchard"));
        let orchard = next
            .register_font("Orchard", false, false, CARLITO)
            .unwrap();
        assert_eq!(drawn(&next).0, orchard);
        assert!(model_display_list(&with_missing_pack("Noto Sans Thai", "")).is_err());
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn a_face_the_name_itself_leads_to_is_kept_against_an_alternate() {
        for family in [
            "Montserrat Light",
            "Poppins Black",
            "Verdana",
            "DM Serif Display",
        ] {
            for format in ["", "<w:b/>", "<w:i/>"] {
                let plain = drawn(&open(family, format, ""));
                let hinted = open(family, format, &alt_name("Times New Roman, Arial"));
                assert_eq!(drawn(&hinted), plain, "{family} {format}");
            }
        }
        let light = drawn(&open("Garden Light", "", &alt_name("Times New Roman")));
        assert_eq!(light.2, ["Garden Light -> Liberation Serif"]);
    }

    #[test]
    fn a_missing_family_is_drawn_with_the_first_alternate_that_is_available() {
        for names in ["Orchard", "Willow, Orchard", "Orchard,Willow"] {
            let mut doc = open("Garden", "", &alt_name(names));
            let orchard = doc.register_font("Orchard", false, false, CARLITO).unwrap();
            let (face, _, report) = drawn(&doc);
            assert_eq!(face, orchard, "{names}");
            assert_eq!(report, ["Garden -> Orchard"]);
            assert_eq!(families(&doc), families(&open("Garden", "", "")));
        }
    }

    #[cfg(all(feature = "fonts-latin", feature = "fonts-intl"))]
    #[test]
    fn the_first_render_keeps_the_script_face_loaded_for_a_list_marker() {
        let mut doc = open("Garden", "", &alt_name("Orchard"));
        doc.register_font("Orchard", false, false, CARLITO).unwrap();
        let render = |family: &str| {
            let (list, aliases, report) = model_display_list(&doc).unwrap();
            let mut list = list.unwrap().0;
            let marker = serde_json::from_value(json!({
                "kind": "text", "listMarker": true, "text": "ب", "x": 48, "baselineY": 96,
                "width": 24, "font": format!("24px '{family}'"), "color": "#000000"
            }))
            .unwrap();
            list.pages[0].primitives.push(marker);
            let options = RenderOptions::default();
            doc.render_display_list_scaled(&list, 0, &options, aliases, Some(report))
                .unwrap()
                .bytes
        };
        let first = render("Garden");
        assert_eq!(first, render("Garden"));
        assert_eq!(first, render("Noto Naskh Arabic"));
    }

    #[test]
    fn a_registered_family_keeps_its_face_whatever_the_face_calls_itself() {
        for bytes in [BASE_LATIN, CARLITO] {
            let mut doc = open("Garden", "", &alt_name("Liberation Sans"));
            doc.register_font("Liberation Sans", false, false, LIBERATION)
                .unwrap();
            let garden = doc.register_font("Garden", false, false, bytes).unwrap();
            let (face, _, report) = drawn(&doc);
            assert_eq!(face, garden);
            assert!(report.is_empty(), "{report:?}");
        }
    }

    #[test]
    fn a_family_registered_after_a_render_replaces_its_alternate() {
        let mut doc = open("Garden", "", &alt_name("Orchard"));
        let orchard = doc.register_font("Orchard", false, false, CARLITO).unwrap();
        assert_eq!(drawn(&doc).0, orchard);
        let garden = doc
            .register_font("Garden", false, false, LIBERATION)
            .unwrap();
        assert_eq!(drawn(&doc).0, garden);
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn a_condensed_hint_uses_the_bundled_face_and_reports_only_the_missing_family() {
        let calibri = drawn(&open("Calibri", "", "")).1;
        let plain = drawn(&open("Garden", "", "")).1;
        assert!((calibri - plain).abs() > 1.0);
        let unusable_alt_name = alt_name("Willow") + CONDENSED;
        for hints in [CONDENSED, unusable_alt_name.as_str()] {
            let doc = open("Garden", "", hints);
            let (_, width, report) = drawn(&doc);
            assert_eq!(width, calibri);
            assert_eq!(report, ["Garden -> Carlito"]);
            assert_eq!(families(&doc), families(&open("Garden", "", "")));
            assert_eq!(
                doc.read_pages_and_missing_fonts(0, None).unwrap().1,
                ["Garden"]
            );
        }
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn a_bundled_alternate_comes_before_a_registered_one_named_after_it() {
        let hints = alt_name("Willow, Cambria, Orchard");
        let mut doc = open("Garden", "", &hints);
        let orchard = doc.register_font("Orchard", false, false, CARLITO).unwrap();
        let (face, width, report) = drawn(&doc);
        assert_ne!(face, orchard);
        assert_eq!(width, drawn(&open("Cambria", "", "")).1);
        assert_eq!(report, ["Garden -> Caladea"]);
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn a_metric_compatible_stand_in_is_kept_against_an_alternate() {
        let mut doc = open("Calibri", "", &alt_name("Arial"));
        doc.register_font("Arial", false, false, LIBERATION)
            .unwrap();
        assert_eq!(drawn(&doc).1, drawn(&open("Calibri", "", "")).1);
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn aptos_narrow_keeps_its_stand_in_unless_a_real_calibri_is_registered() {
        let plain = png(&open("Aptos Narrow", "", ""));
        assert_ne!(png(&open("Calibri", "", "")), plain);
        for hints in [alt_name("Calibri"), CONDENSED.to_owned()] {
            assert_eq!(png(&open("Aptos Narrow", "", &hints)), plain);
        }
        for format in ["", "<w:smallCaps/>", r#"<w:em w:val="dot"/>"#] {
            let mut alternate = open("Aptos Narrow", format, "");
            let mut direct = open("Aptos Narrow", format, "");
            alternate
                .register_font("Calibri", false, false, LIBERATION)
                .unwrap();
            direct
                .register_font("Aptos Narrow", false, false, LIBERATION)
                .unwrap();
            assert_eq!(png(&alternate), png(&direct), "{format}");
            assert_ne!(png(&alternate), png(&open("Aptos Narrow", format, "")));
        }
        let mut doc = open("Aptos Narrow", "", "");
        doc.register_font("Calibri", false, false, LIBERATION)
            .unwrap();
        assert_eq!(drawn(&doc).2, ["Aptos Narrow -> Calibri"]);
    }
}
