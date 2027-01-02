use std::collections::{HashMap, HashSet};
#[cfg(feature = "raster")]
use std::sync::MutexGuard;
use std::sync::{Arc, PoisonError};

use std::collections::BTreeMap;

use betteroffice_fonts::{
    FaceError, FontPolicy, FontSubstitution, LastResortOffice, SubstitutionReason,
    resolve_metric_compat_family,
};
#[cfg(feature = "pdf")]
use xlsx_pdf::PdfFonts;
#[cfg(feature = "raster")]
use xlsx_raster::RasterFonts;
use xlsx_render::{DisplayList, DrawCmd};

#[cfg(feature = "raster")]
use crate::PngFontFace;
#[cfg(feature = "raster")]
use crate::embedded_report::embedded_report;
use crate::embedded_report::{EMBEDDED_FAMILY, base_drawn, primary_family};
use crate::{Error, Result, Workbook};

const MAX_FONT_BYTES: usize = 32 * 1024 * 1024;
const MAX_FONT_FACES: usize = 256;
const MAX_FONT_REGISTRATIONS: usize = 4_096;

#[derive(Clone)]
struct ApplicationFont {
    family: String,
    bold: bool,
    italic: bool,
    data: Arc<[u8]>,
}

impl ApplicationFont {
    #[cfg(feature = "raster")]
    fn register(&self, fonts: &mut RasterFonts) -> Result<()> {
        fonts
            .register_shared_font(
                &self.family,
                self.bold,
                self.italic,
                Arc::clone(&self.data),
                self.bold,
                self.italic,
            )
            .map_err(Error::Raster)
    }

    #[cfg(feature = "pdf")]
    fn register_pdf(&self, fonts: &mut PdfFonts) -> Result<()> {
        fonts
            .register_shared_font(
                &self.family,
                self.bold,
                self.italic,
                Arc::clone(&self.data),
                self.bold,
                self.italic,
            )
            .map_err(Error::Raster)
    }
}

#[derive(Default)]
pub(crate) struct FontRegistry {
    #[cfg(feature = "raster")]
    fonts: RasterFonts,
    #[cfg(feature = "pdf")]
    pdf_fonts: PdfFonts,
    application: Vec<ApplicationFont>,
    source: HashMap<SourceKey, Arc<[u8]>>,
    resolved: HashSet<(String, bool, bool, Vec<String>)>,
    stand_ins: HashMap<RunKey, StandIn>,
    runs: BTreeMap<RunKey, u32>,
}

/// A loaded font: its family, the family it stands for, which tells the weights apart, and its style.
type SourceKey = (String, Option<String>, bool, bool);

/// A requested family, its style and the scripts its text needs.
type RunKey = (String, bool, bool, Vec<String>);

/// The family the raster draws a requested one with, when it is another.
struct StandIn {
    /// No face resolved for the family, so the embedded one draws it.
    backstop: bool,
    requested: String,
    used: String,
    reason: SubstitutionReason,
}

fn check_raster_font_codec(bytes: &[u8]) -> Result<()> {
    if bytes.starts_with(b"wOF2") {
        return Err(Error::Raster(
            FaceError::UnsupportedCodec("woff2".into()).to_string(),
        ));
    }
    Ok(())
}

impl Workbook {
    pub fn register_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        bytes: &[u8],
    ) -> Result<()> {
        if bytes.len() > MAX_FONT_BYTES {
            return Err(Error::Raster(format!(
                "font exceeds {MAX_FONT_BYTES} bytes"
            )));
        }
        let registry = self.fonts.get_mut().unwrap_or_else(PoisonError::into_inner);
        if registry.application.len() >= MAX_FONT_REGISTRATIONS {
            return Err(Error::Raster(format!(
                "more than {MAX_FONT_REGISTRATIONS} font registrations"
            )));
        }
        check_raster_font_codec(bytes)?;
        let data = registry
            .application
            .iter()
            .find(|font| font.data.as_ref() == bytes)
            .map_or_else(|| Arc::from(bytes), |font| Arc::clone(&font.data));
        let definition = ApplicationFont {
            family: family.to_owned(),
            data,
            bold,
            italic,
        };
        #[cfg(feature = "raster")]
        let mut fonts = RasterFonts::default();
        #[cfg(feature = "pdf")]
        let mut pdf_fonts = PdfFonts::default();
        for font in registry
            .application
            .iter()
            .chain(std::iter::once(&definition))
        {
            #[cfg(feature = "raster")]
            font.register(&mut fonts)?;
            #[cfg(feature = "pdf")]
            font.register_pdf(&mut pdf_fonts)?;
        }
        registry.application.push(definition);
        #[cfg(feature = "raster")]
        {
            registry.fonts = fonts;
        }
        #[cfg(feature = "pdf")]
        {
            registry.pdf_fonts = pdf_fonts;
        }
        registry.source.clear();
        registry.resolved.clear();
        registry.stand_ins.clear();
        Ok(())
    }

    #[cfg(all(feature = "raster", test))]
    pub(crate) fn raster_fonts(
        &self,
        display: &DisplayList,
    ) -> Result<MutexGuard<'_, FontRegistry>> {
        self.raster_fonts_with(display, FontPolicy::Fallback)
    }

    #[cfg(feature = "raster")]
    pub(crate) fn raster_fonts_with(
        &self,
        display: &DisplayList,
        policy: FontPolicy,
    ) -> Result<MutexGuard<'_, FontRegistry>> {
        let mut registry = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        self.resolve_frame_fonts(&mut registry, display, policy)?;
        Ok(registry)
    }

    pub(crate) fn resolve_frame_fonts(
        &self,
        registry: &mut FontRegistry,
        display: &DisplayList,
        policy: FontPolicy,
    ) -> Result<()> {
        registry.runs.clear();
        for command in &display.commands {
            let DrawCmd::Text {
                font_family,
                bold,
                italic,
                text,
                ..
            } = command
            else {
                continue;
            };
            let pieces = xlsx_render::run_pieces(command).unwrap_or_default();
            let own_drawn = base_drawn(text, &pieces);
            let own = (font_family, *bold, *italic, &**text);
            let runs = pieces.iter().map(|piece| {
                let text = &text[piece.range.clone()];
                (&piece.font_family, piece.bold, piece.italic, text)
            });
            for (index, (font_family, bold, italic, text)) in
                std::iter::once(own).chain(runs).enumerate()
            {
                if index == 0 && !own_drawn {
                    continue;
                }
                let family = font_family.as_deref().unwrap_or("Calibri");
                self.resolve_font_run(
                    registry,
                    (family, bold, italic, text),
                    policy,
                    index > 0 || pieces.is_empty(),
                )?;
            }
        }
        Ok(())
    }

    pub(crate) fn resolve_font_run(
        &self,
        registry: &mut FontRegistry,
        (family, bold, italic, text): (&str, bool, bool, &str),
        policy: FontPolicy,
        count: bool,
    ) -> Result<()> {
        let requested = primary_family(family);
        let scripts = ooxml_text::paragraph_scripts_with_han_fallback([text], false);
        let stand_key = (
            requested.trim().to_lowercase(),
            bold,
            italic,
            scripts.clone(),
        );
        if count {
            *registry.runs.entry(stand_key.clone()).or_insert(0) += 1;
        }
        if policy == FontPolicy::Strict
            && registry
                .stand_ins
                .get(&stand_key)
                .is_some_and(|stand_in| stand_in.backstop)
        {
            return Err(Error::FontUnavailable {
                family: requested.trim().to_owned(),
            });
        }
        let key = (family.trim().to_lowercase(), bold, italic, scripts.clone());
        if registry.resolved.contains(&key) {
            return Ok(());
        }
        let faces =
            self.font_manager
                .resolve(requested, bold, italic, &scripts, LastResortOffice::Word);
        let supplied = registry.application.iter().any(|font| {
            font.family.trim().eq_ignore_ascii_case(requested.trim())
                && font.bold == bold
                && font.italic == italic
        });
        if !supplied {
            let stand_in = match faces.first() {
                None if requested.trim().eq_ignore_ascii_case(EMBEDDED_FAMILY) => None,
                None if policy == FontPolicy::Strict => {
                    return Err(Error::FontUnavailable {
                        family: requested.trim().to_owned(),
                    });
                }
                None => Some((
                    EMBEDDED_FAMILY.to_owned(),
                    SubstitutionReason::Fallback,
                    true,
                )),
                Some(face) if face.family.eq_ignore_ascii_case(requested.trim()) => None,
                Some(face) => {
                    let metric = resolve_metric_compat_family(requested)
                        .is_some_and(|family| family.eq_ignore_ascii_case(&face.family));
                    Some((
                        face.family.clone(),
                        if metric {
                            SubstitutionReason::MetricCompatible
                        } else {
                            SubstitutionReason::Fallback
                        },
                        false,
                    ))
                }
            };
            if let Some((used, reason, backstop)) = stand_in {
                registry
                    .stand_ins
                    .entry(stand_key)
                    .or_insert_with(|| StandIn {
                        backstop,
                        requested: requested.trim().to_owned(),
                        used,
                        reason,
                    });
            }
        }
        for face in faces {
            if registry.active_registration_count() >= MAX_FONT_REGISTRATIONS {
                break;
            }
            let cache_key = (
                face.family.clone(),
                face.measure_as.clone(),
                face.bold,
                face.italic,
            );
            let data = if let Some(data) = registry.source.get(&cache_key) {
                Arc::clone(data)
            } else {
                if registry.active_face_count() >= MAX_FONT_FACES {
                    continue;
                }
                let bytes = face.load()?;
                if bytes.len() > MAX_FONT_BYTES {
                    continue;
                }
                Arc::from(bytes)
            };
            if registry
                .register_shared_font(
                    family,
                    bold,
                    italic,
                    Arc::clone(&data),
                    face.bold,
                    face.italic,
                )
                .is_ok()
            {
                registry.source.entry(cache_key).or_insert(data);
            }
        }
        registry.resolved.insert(key);
        Ok(())
    }

    #[cfg(feature = "pdf")]
    pub(crate) fn print_fonts(&self) -> Result<FontRegistry> {
        let application = self
            .fonts
            .lock()
            .unwrap_or_else(PoisonError::into_inner)
            .application
            .clone();
        #[cfg(feature = "raster")]
        let mut fonts = RasterFonts::default();
        #[cfg(feature = "pdf")]
        let mut pdf_fonts = PdfFonts::default();
        for font in &application {
            #[cfg(feature = "raster")]
            font.register(&mut fonts)?;
            #[cfg(feature = "pdf")]
            font.register_pdf(&mut pdf_fonts)?;
        }
        Ok(FontRegistry {
            #[cfg(feature = "raster")]
            fonts,
            #[cfg(feature = "pdf")]
            pdf_fonts,
            application,
            ..FontRegistry::default()
        })
    }
}

/// The family a run can take a supplied face for: its own name, or a chart's first named family.
#[cfg(feature = "raster")]
fn suppliable_family(family: &str, chart: bool) -> Option<&str> {
    const GENERIC: [&str; 9] = [
        "serif",
        "sans-serif",
        "monospace",
        "cursive",
        "fantasy",
        "system-ui",
        "ui-sans-serif",
        "ui-serif",
        "ui-monospace",
    ];
    if family.is_empty() {
        return None;
    }
    if !chart {
        return Some(family);
    }
    let head = primary_family(family);
    (!head.is_empty() && !GENERIC.contains(&head.to_lowercase().as_str())).then_some(head)
}

/// The supplied face for a font: its family, dropping bold before italic, the last of equal faces winning.
#[cfg(feature = "raster")]
fn supplied_face<'a, 'b>(
    faces: &'b [PngFontFace<'a>],
    family: &str,
    bold: bool,
    italic: bool,
) -> Option<&'b PngFontFace<'a>> {
    let family = family.trim().to_lowercase();
    [
        (bold, italic),
        (bold, false),
        (false, italic),
        (false, false),
    ]
    .into_iter()
    .find_map(|(bold, italic)| {
        faces.iter().rev().find(|face| {
            face.family.trim().to_lowercase() == family
                && face.bold == bold
                && face.italic == italic
        })
    })
}

/// The fonts for an export given `faces`: those alone, as the canvas export paints without the bundled faces.
#[cfg(feature = "raster")]
pub(crate) fn supplied_fonts(
    display: &DisplayList,
    faces: &[PngFontFace<'_>],
) -> Result<RasterFonts> {
    let mut fonts = RasterFonts::default();
    let mut seen = HashSet::new();
    for command in &display.commands {
        let DrawCmd::Text {
            font_family,
            bold,
            italic,
            chart,
            ..
        } = command
        else {
            continue;
        };
        let pieces = xlsx_render::run_pieces(command).unwrap_or_default();
        let own = (font_family, *bold, *italic);
        let runs = pieces
            .iter()
            .map(|piece| (&piece.font_family, piece.bold, piece.italic));
        for (font_family, bold, italic) in std::iter::once(own).chain(runs) {
            let Some(family) = font_family else {
                continue;
            };
            if !seen.insert((family.trim().to_lowercase(), bold, italic, *chart)) {
                continue;
            }
            if let Some(face) = suppliable_family(family, *chart)
                .and_then(|name| supplied_face(faces, name, bold, italic))
            {
                check_raster_font_codec(face.bytes)?;
                fonts
                    .register_font(
                        family,
                        bold,
                        italic,
                        face.bytes.to_vec(),
                        face.bold,
                        face.italic,
                    )
                    .map_err(|_| Error::FontUnavailable {
                        family: face.family.to_owned(),
                    })?;
            }
        }
    }
    Ok(fonts)
}

/// The stand-ins for an export that paints with `faces` alone; strict refuses a run none covers.
#[cfg(feature = "raster")]
pub(crate) fn supplied_report(
    display: &DisplayList,
    faces: &[PngFontFace<'_>],
    policy: FontPolicy,
) -> Result<Vec<FontSubstitution>> {
    embedded_report(display, policy, |family, bold, italic, chart| {
        suppliable_family(family, chart)
            .and_then(|name| supplied_face(faces, name, bold, italic))
            .is_some()
    })
}

impl FontRegistry {
    #[cfg(feature = "pdf")]
    pub(crate) fn has_application_fonts(&self) -> bool {
        !self.application.is_empty()
    }

    #[cfg(feature = "raster")]
    pub(crate) fn fonts(&self) -> &RasterFonts {
        &self.fonts
    }

    #[cfg(feature = "pdf")]
    pub(crate) fn pdf_fonts(&self) -> &PdfFonts {
        &self.pdf_fonts
    }

    fn active_registration_count(&self) -> usize {
        #[cfg(feature = "raster")]
        {
            return self.fonts.registration_count();
        }
        #[cfg(all(feature = "pdf", not(feature = "raster")))]
        {
            return self.pdf_fonts.registration_count();
        }
        #[allow(unreachable_code)]
        0
    }

    fn active_face_count(&self) -> usize {
        #[cfg(feature = "raster")]
        {
            return self.fonts.face_count();
        }
        #[cfg(all(feature = "pdf", not(feature = "raster")))]
        {
            return self.pdf_fonts.face_count();
        }
        #[allow(unreachable_code)]
        0
    }

    fn register_shared_font(
        &mut self,
        family: &str,
        bold: bool,
        italic: bool,
        data: Arc<[u8]>,
        face_bold: bool,
        face_italic: bool,
    ) -> std::result::Result<(), String> {
        #[cfg(feature = "raster")]
        let result = self.fonts.register_shared_font(
            family,
            bold,
            italic,
            Arc::clone(&data),
            face_bold,
            face_italic,
        );
        #[cfg(all(feature = "pdf", not(feature = "raster")))]
        let result = self.pdf_fonts.register_shared_font(
            family,
            bold,
            italic,
            data,
            face_bold,
            face_italic,
        );
        #[cfg(all(feature = "raster", feature = "pdf"))]
        let result = result.and(self.pdf_fonts.register_shared_font(
            family,
            bold,
            italic,
            data,
            face_bold,
            face_italic,
        ));
        result
    }
    /// The stand-ins the last resolved display list drew, one per requested family and stand-in.
    pub(crate) fn substitutions(&self) -> Vec<FontSubstitution> {
        let mut merged: BTreeMap<(String, String), FontSubstitution> = BTreeMap::new();
        for (key, runs) in &self.runs {
            let Some(stand_in) = self.stand_ins.get(key) else {
                continue;
            };
            merged
                .entry((key.0.clone(), stand_in.used.clone()))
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

}

#[cfg(all(test, feature = "raster"))]
mod tests {
    #[test]
    fn supplied_faces_match_as_the_canvas_export_does() {
        let face = |family, bold, italic, bytes| PngFontFace {
            family,
            bold,
            italic,
            bytes,
        };
        let faces = [
            face("Body", false, false, &b"regular"[..]),
            face(" body ", false, true, &b"italic"[..]),
            face("BODY", false, false, &b"last regular"[..]),
        ];
        let chosen = |family, bold, italic| {
            supplied_face(&faces, family, bold, italic).map(|face| face.bytes)
        };
        assert_eq!(chosen("body", false, false), Some(&b"last regular"[..]));
        assert_eq!(chosen("Body", true, true), Some(&b"italic"[..]));
        assert_eq!(chosen("Body", true, false), Some(&b"last regular"[..]));
        assert_eq!(chosen("Other", false, false), None);
    }

    #[test]
    fn charts_supply_their_first_named_family_only() {
        assert_eq!(
            suppliable_family("\"Aptos\", sans-serif", true),
            Some("Aptos")
        );
        assert_eq!(suppliable_family("sans-serif, Aptos", true), None);
        assert_eq!(suppliable_family("A, B", false), Some("A, B"));
        assert_eq!(suppliable_family("", false), None);
    }

    #[test]
    fn woff2_faces_fail_when_selected_or_registered() {
        let bytes = fixture();
        let mut workbook = Workbook::open(&bytes).unwrap();
        let display = workbook.display_list(&viewport()).unwrap();
        let unsupported = "unsupported font face codec: woff2";
        let face = PngFontFace {
            family: "Calibri",
            bold: false,
            italic: false,
            bytes: include_bytes!(
                "../../betteroffice-fonts/tests/fixtures/Synthetic-Regular.woff2"
            ),
        };
        let unused = PngFontFace {
            family: "Not On The Sheet",
            ..face
        };

        let fonts = supplied_fonts(&display, &[unused]).unwrap();
        assert_eq!(fonts.registration_count(), 0);
        let error = workbook
            .render_png_with_faces(
                crate::PngTarget::Viewport {
                    sheet: SheetId(0),
                    viewport: viewport(),
                },
                &crate::RenderOptions::default(),
                Some(&[face]),
            )
            .expect_err("selected WOFF2 face should fail");
        assert!(matches!(error, Error::Raster(message) if message == unsupported));

        let error = workbook
            .register_font(face.family, face.bold, face.italic, face.bytes)
            .expect_err("registering a WOFF2 face should fail");
        assert!(matches!(error, Error::Raster(message) if message == unsupported));

        let error = Workbook::open_with_options(
            &bytes,
            &OpenOptions {
                font_source: FontSource::Backstop,
                fonts: vec![FontDefinition {
                    family: face.family.to_owned(),
                    data: face.bytes.to_vec(),
                    bold: face.bold,
                    italic: face.italic,
                }],
                ..FontOptions::default()
            },
        )
        .err()
        .expect("opening with a WOFF2 face should fail");
        assert!(matches!(error, Error::Raster(message) if message == unsupported));
    }

    use super::*;
    use crate::{Cell, CellRef, CellValue, OpenOptions, Sheet, SheetId, Viewport, WorkbookModel};
    #[cfg(feature = "fonts-latin")]
    use betteroffice_fonts::{BundledFonts, FontProvider};
    use betteroffice_fonts::{FontDefinition, FontSource, OpenOptions as FontOptions};
    use xlsx_model::{CellFormat, Font};

    fn fixture() -> Vec<u8> {
        let mut model = WorkbookModel::default();
        let style = model
            .styles
            .intern_cell_format(&CellFormat {
                font: Font {
                    name: Some("Calibri".into()),
                    bold: true,
                    ..Default::default()
                },
                ..Default::default()
            })
            .unwrap();
        let mut sheet = Sheet::new("Text");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Text {
                    value: "Office".into(),
                },
                style,
                ..Default::default()
            },
        );
        model.sheets.push(sheet);
        Workbook::from_model(model).unwrap().save().unwrap()
    }

    #[test]
    fn every_png_target_paints_with_the_supplied_faces() {
        let workbook = Workbook::open(&fixture()).unwrap();
        let faces = [PngFontFace {
            family: "Calibri",
            bold: false,
            italic: false,
            bytes: &[1, 2, 3],
        }];
        let targets = [
            crate::PngTarget::Viewport {
                sheet: SheetId(0),
                viewport: viewport(),
            },
            crate::PngTarget::Range {
                sheet: SheetId(0),
                range: crate::CellRange::new(CellRef::new(0, 0), CellRef::new(0, 0)),
            },
            crate::PngTarget::UsedRange { sheet: SheetId(0) },
        ];
        for target in targets {
            let result = workbook.render_png_with_faces(
                target.clone(),
                &crate::RenderOptions::default(),
                Some(&faces),
            );
            assert!(
                matches!(&result, Err(Error::FontUnavailable { family }) if family == "Calibri"),
                "{target:?}: {result:?}"
            );
        }
    }

    fn viewport() -> Viewport {
        Viewport {
            x: 0.0,
            y: 0.0,
            width: 160.0,
            height: 48.0,
        }
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn bold_calibri_uses_the_real_carlito_bold_face() {
        let workbook = Workbook::open(&fixture()).unwrap();
        let display = workbook.display_list(&viewport()).unwrap();
        assert!(
            display
                .commands
                .iter()
                .any(|command| matches!(command, DrawCmd::Text { bold: true, .. }))
        );
        let fonts = workbook.raster_fonts(&display).unwrap();
        let expected = BundledFonts::default()
            .resolve_family("Calibri", true, false)
            .unwrap();
        assert_eq!(expected.family, "Carlito");
        assert!(expected.bold);
        let bold = expected.load().unwrap();
        let regular = BundledFonts::default()
            .resolve_family("Calibri", false, false)
            .unwrap()
            .load()
            .unwrap();
        assert_ne!(bold, regular);
        assert_eq!(fonts.fonts.font_data("Calibri", true, false).unwrap(), bold);
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn a_family_list_resolves_its_first_family() {
        let workbook = Workbook::open(&fixture()).unwrap();
        let mut display = workbook.display_list(&viewport()).unwrap();
        for command in &mut display.commands {
            if let DrawCmd::Text { font_family, .. } = command {
                *font_family = Some("\"Calibri\", sans-serif".into());
            }
        }
        let fonts = workbook.raster_fonts(&display).unwrap();
        let bold = BundledFonts::default()
            .resolve_family("Calibri", true, false)
            .unwrap()
            .load()
            .unwrap();
        assert_eq!(
            fonts
                .fonts
                .font_data("\"Calibri\", sans-serif", true, false)
                .unwrap(),
            bold
        );
    }

    fn with_runs(display: &mut DisplayList, runs: &[xlsx_render::TextRun]) {
        for command in &mut display.commands {
            if let DrawCmd::Text { runs: slot, .. } = command {
                *slot = runs.to_vec();
            }
        }
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn a_run_resolves_a_font_of_its_own() {
        let workbook = Workbook::open(&fixture()).unwrap();
        let mut display = workbook.display_list(&viewport()).unwrap();
        let regular_run = xlsx_render::TextRun {
            start: 0,
            end: 3,
            bold: Some(false),
            ..Default::default()
        };
        with_runs(&mut display, &[regular_run]);
        let fonts = workbook.raster_fonts(&display).unwrap();
        let regular = BundledFonts::default()
            .resolve_family("Calibri", false, false)
            .unwrap()
            .load()
            .unwrap();
        assert_eq!(
            fonts.fonts.font_data("Calibri", false, false),
            Some(&regular[..])
        );
    }

    #[cfg(feature = "fonts-latin")]
    #[test]
    fn weights_of_one_family_keep_their_own_fonts() {
        let workbook = Workbook::open(&fixture()).unwrap();
        let mut fonts = workbook.fonts.lock().unwrap();
        let families = [
            "Segoe UI Semilight",
            "Segoe UI",
            "Segoe UI Semibold",
            "Segoe UI Light",
        ];
        for family in families {
            let run = (family, false, false, "Total");
            workbook
                .resolve_font_run(&mut fonts, run, FontPolicy::Fallback, false)
                .unwrap();
        }
        for family in families {
            let own = BundledFonts::default()
                .resolve_family(family, false, false)
                .unwrap()
                .load()
                .unwrap();
            let used = fonts.fonts.font_data(family, false, false);
            assert!(used == Some(&own[..]), "{family} has another font");
        }
    }

    #[test]
    fn a_run_takes_the_supplied_face_of_its_family() {
        let bytes = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        let workbook = Workbook::open(&fixture()).unwrap();
        let mut display = workbook.display_list(&viewport()).unwrap();
        let run = xlsx_render::TextRun {
            start: 0,
            end: 3,
            font_family: Some("Cambria".into()),
            bold: Some(false),
            ..Default::default()
        };
        with_runs(&mut display, &[run]);
        let faces = [PngFontFace {
            family: "Cambria",
            bold: false,
            italic: false,
            bytes,
        }];
        let fonts = supplied_fonts(&display, &faces).unwrap();
        assert_eq!(fonts.font_data("Cambria", false, false), Some(&bytes[..]));
    }

    #[test]
    fn backstop_preserves_the_embedded_carlito_raster() {
        let workbook = Workbook::open_with_options(
            &fixture(),
            &OpenOptions {
                font_source: FontSource::Backstop,
                ..FontOptions::default()
            },
        )
        .unwrap();
        let display = workbook.display_list(&viewport()).unwrap();
        assert!(
            workbook
                .raster_fonts(&display)
                .unwrap()
                .fonts
                .font_data("Calibri", true, false)
                .is_none()
        );
        assert_eq!(
            workbook
                .render_png(
                    crate::PngTarget::Viewport {
                        sheet: SheetId(0),
                        viewport: viewport()
                    },
                    &crate::RenderOptions::default()
                )
                .unwrap()
                .bytes,
            xlsx_raster::render_png(&display).unwrap()
        );
    }

    #[test]
    fn supplied_font_wins_over_the_pack() {
        let bytes = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
        let mut workbook = Workbook::open(&fixture()).unwrap();
        let display = workbook.display_list(&viewport()).unwrap();
        drop(workbook.raster_fonts(&display).unwrap());
        workbook
            .register_font("Calibri", true, false, bytes)
            .unwrap();
        let display = workbook.display_list(&viewport()).unwrap();
        let fonts = workbook.raster_fonts(&display).unwrap();
        assert_eq!(
            fonts.fonts.font_data("Calibri", true, false).unwrap(),
            bytes
        );
    }
}
