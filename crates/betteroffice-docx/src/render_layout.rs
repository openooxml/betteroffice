use std::borrow::Cow;
use std::collections::BTreeMap;
use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution};
use docx_layout::display_list::{DisplayList, UnreadableDisplayInput};
use docx_layout::text_placement::FontChains;
use serde_json::{Value, json};

use crate::font::BackstopFonts;
use crate::requirements::{engine_requirements, json_error, layout_package, render_error};
use crate::{Document, Error, ParseLimits, Result};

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
            let (display_list, aliases, report) =
                self.seeded_display_list(&engine, &package, policy, |request, chains| {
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
        if policy == FontPolicy::Fallback {
            fonts.table_aliases(engine, &requirements, &mut aliases);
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
        chains.extend(
            aliases
                .iter()
                .map(|(key, (ids, _))| (key.clone(), ids.iter().map(|id| id.to_u32()).collect())),
        );
        let display_list = docx_layout::with_measure_font_store(&mut fonts.store, || {
            request["measurement"]["fontChains"] = json!(chains);
            let request = request.to_string();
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
        doc.original_parts.clone(),
        doc.source_bytes(),
        doc.source_depth,
    )
    .unwrap();
    let package = layout_package(doc.model()).unwrap();
    let (_, aliases, report) = doc
        .seeded_display_list(&engine, &package, Default::default(), |request, chains| {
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
        .seeded_display_list(&engine, &package, Default::default(), |_, chains| {
            assert_eq!(chains["garden|0|0"][0], original);
            Ok(())
        })
        .unwrap();
    assert!(!aliases.contains_key("garden|0|0"));
}
