mod options;
#[cfg(feature = "raster")]
mod raster;

#[cfg(all(test, feature = "raster"))]
mod split_row_tests;
#[cfg(test)]
mod tests;

use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution};
use docx_layout::pdf::{Navigation, PdfAdapterError, PdfPainter};

use crate::font::BackstopFonts;
use crate::render_layout::display_font_chains;
use crate::{DisplayList, Document, Error, Result};

pub use options::{PdfExport, PdfOptions, PdfWarning, PdfWarningKind};

#[doc(hidden)]
pub type PdfAgreementData = (
    Vec<u8>,
    Vec<(String, Vec<[i64; 5]>)>,
    usize,
    usize,
    Vec<[usize; 4]>,
);

type PdfModel = (
    ooxml_pdf::Document,
    Vec<PdfWarning>,
    Vec<(String, Vec<[i64; 5]>)>,
    usize,
    usize,
    Vec<[usize; 4]>,
);

impl Document {
    #[doc(hidden)]
    pub fn pdf_agreement_data(&self, options: &PdfOptions) -> Result<PdfAgreementData> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            self.with_pdf_display_list(options, |list, aliases, report, navigation| {
                let (document, _, agreement, unmapped_runs, unmapped_pages, text_counts) =
                    self.pdf_model(list, options, aliases, report, navigation, true)?;
                let output =
                    ooxml_pdf::write(&document, &options.write_options()).map_err(pdf_error)?;
                Ok((
                    output.bytes,
                    agreement,
                    unmapped_runs,
                    unmapped_pages,
                    text_counts,
                ))
            })
        })
    }

    /// Exports pages using the document's native layout and font registry.
    pub fn export_pdf(&self, options: &PdfOptions) -> Result<PdfExport> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            self.with_pdf_display_list(options, |list, aliases, report, navigation| {
                let (document, mut warnings, ..) =
                    self.pdf_model(list, options, aliases, report, navigation, false)?;
                let output =
                    ooxml_pdf::write(&document, &options.write_options()).map_err(pdf_error)?;
                let pages: Vec<_> = (0..list.pages.len())
                    .filter(|&index| options.selects(index))
                    .collect();
                // the writer has no word on these, of which there may be one for each picture
                let missing: Vec<_> = warnings
                    .extract_if(.., |warning| warning.kind == PdfWarningKind::AltTextMissing)
                    .collect();
                for warning in output.warnings {
                    let warning = docx_layout::pdf::warning(
                        warning
                            .page
                            .and_then(|index| pages.get(index as usize))
                            .map(|&index| index as u32),
                        PdfWarningKind::from_writer(warning.kind),
                    );
                    if !warnings.contains(&warning) {
                        warnings.push(warning);
                    }
                }
                warnings.extend(missing);
                Ok(PdfExport {
                    bytes: output.bytes,
                    warnings,
                })
            })
        })
    }

    fn with_pdf_display_list<T>(
        &self,
        options: &PdfOptions,
        consume: impl FnOnce(
            &DisplayList,
            BackstopFonts,
            Vec<FontSubstitution>,
            Navigation,
        ) -> Result<T>,
    ) -> Result<T> {
        options.validate_selection()?;
        let policy = FontPolicy::default();
        if self.renders_from_model() {
            let (display, aliases, report) = self.with_model_layout(policy, |engine, chains| {
                let display = engine
                    .retained_pages_display_list(chains, &|index| options.selects(index))
                    .ok()
                    .filter(|(_, unreadable)| unreadable.is_empty())
                    .map(|(list, _)| {
                        let navigation = engine.pdf_navigation(&list);
                        (list, navigation)
                    });
                Ok(display)
            })?;
            if let Some((display, navigation)) = display {
                return consume(&display, aliases, report, navigation);
            }
        }
        self.with_saved_display_list(policy, |list, aliases, report, engine| {
            consume(list, aliases, report, engine.pdf_navigation(list))
        })
    }

    fn pdf_model(
        &self,
        list: &DisplayList,
        options: &PdfOptions,
        aliases: BackstopFonts,
        report: Vec<FontSubstitution>,
        navigation: Navigation,
        collect_agreement: bool,
    ) -> Result<PdfModel> {
        options.validate(list.pages.len())?;
        #[cfg(feature = "raster")]
        let registered_images = Some(&self.images.entries);
        #[cfg(not(feature = "raster"))]
        let registered_images = None;
        #[cfg(feature = "raster")]
        let mut raster_impl = raster::PdfPictureRaster::new();
        #[cfg(feature = "raster")]
        let raster: Option<&mut dyn docx_layout::pdf::PictureRaster> = Some(&mut raster_impl);
        #[cfg(not(feature = "raster"))]
        let raster: Option<&mut dyn docx_layout::pdf::PictureRaster> = None;
        let mut painter = PdfPainter::new(
            self.default_pdf_language().map(str::to_owned),
            registered_images,
            raster,
        );
        painter.set_navigation(navigation);
        if !options.is_tagged() {
            painter = painter.untagged();
        }
        if collect_agreement {
            painter.collect_agreement();
        }
        if !report.is_empty() {
            painter.add_warning(docx_layout::pdf::warning(
                None,
                PdfWarningKind::FontSubstituted,
            ));
        }
        let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
        for (index, page) in list
            .pages
            .iter()
            .enumerate()
            .filter(|(index, _)| options.selects(*index))
        {
            let mut aliases = aliases.clone();
            let page_report = self.prepare_display_fonts(
                &mut fonts,
                list,
                index,
                FontPolicy::default(),
                true,
                &mut aliases,
            )?;
            if page_report.iter().any(|page| {
                !report.iter().any(|layout| {
                    page.requested.eq_ignore_ascii_case(&layout.requested)
                        && page.used == layout.used
                })
            }) {
                painter.add_warning(docx_layout::pdf::warning(
                    Some(index as u32),
                    PdfWarningKind::FontSubstituted,
                ));
            }
            let chains = display_font_chains(&fonts.chains, aliases);
            painter
                .paint_page(page, index as u32, &fonts.store, &chains)
                .map_err(pdf_adapter_error)?;
        }
        let mut agreement = Vec::new();
        let mut text_counts = Vec::new();
        for (index, _) in list
            .pages
            .iter()
            .enumerate()
            .filter(|(index, _)| options.selects(*index))
        {
            text_counts.push(painter.text_counts().get(index).copied().unwrap_or([0; 4]));
            let entries: &[docx_layout::pdf::AgreementRun] = painter
                .agreement()
                .get(index)
                .map(Vec::as_slice)
                .unwrap_or(&[]);
            let mut text = String::new();
            let mut previous: Option<&docx_layout::pdf::AgreementRun> = None;
            for entry in entries {
                let filtered: String = entry
                    .text
                    .chars()
                    .filter(|char| !matches!(char, '\u{ad}' | '\u{fffc}'))
                    .collect();
                if filtered.is_empty() {
                    continue;
                }
                if let Some(previous) = previous {
                    let gap = (entry.left - previous.right).max(previous.left - entry.right);
                    let raised_mark = (previous.note_ref || entry.note_ref)
                        && previous.top < entry.bottom
                        && entry.top < previous.bottom
                        && gap > -0.01;
                    if previous.baseline != entry.baseline && !raised_mark {
                        text.push('\n');
                    } else if gap > 0.15 * (previous.bottom - previous.top)
                        && (previous.note_ref
                            || entry.note_ref
                            || (previous.list_marker && !entry.list_marker)
                            || (previous.cell.is_some() && previous.cell != entry.cell))
                        && !text.ends_with(char::is_whitespace)
                        && !filtered.starts_with(char::is_whitespace)
                    {
                        text.push(' ');
                    }
                }
                text.push_str(&filtered);
                previous = Some(entry);
            }
            let ink = entries.iter().filter_map(|entry| entry.ink).collect();
            agreement.push((text, ink));
        }
        let unmapped_pages = painter.unmapped_pages();
        let unmapped_runs = painter.unmapped_runs();
        let (mut document, warnings) = painter.finish();
        document.metadata = options.metadata();
        Ok((
            document,
            warnings,
            agreement,
            unmapped_runs,
            unmapped_pages,
            text_counts,
        ))
    }

    fn default_pdf_language(&self) -> Option<&str> {
        let language = self
            .model()
            .styles
            .as_ref()?
            .doc_defaults
            .as_ref()?
            .r_pr
            .as_ref()?
            .language
            .as_ref()?;
        language
            .latin
            .as_deref()
            .or(language.east_asia.as_deref())
            .or(language.bidi.as_deref())
    }
}

fn pdf_adapter_error(error: PdfAdapterError) -> Error {
    match error {
        PdfAdapterError::Render(message) => Error::Render(message),
        PdfAdapterError::ResourceLimit(message) => Error::ResourceLimit(message),
        PdfAdapterError::Font(message) => Error::Font(message),
    }
}

fn pdf_error(error: ooxml_pdf::PdfError) -> Error {
    match error {
        ooxml_pdf::PdfError::MaxBytesExceeded { .. }
        | ooxml_pdf::PdfError::MemoryBudgetExceeded { .. } => {
            Error::ResourceLimit(error.to_string())
        }
        ooxml_pdf::PdfError::FontNotEmbeddable { .. }
        | ooxml_pdf::PdfError::MalformedFont { .. } => Error::Font(error.to_string()),
        _ => Error::Render(error.to_string()),
    }
}
