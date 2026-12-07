mod adapter;
mod geometry;
mod options;
mod pictures;
mod shapes;
mod text;

#[cfg(test)]
mod tests;

use std::sync::PoisonError;

use betteroffice_fonts::{FontPolicy, FontSubstitution};

use crate::font::BackstopFonts;
use crate::render_layout::display_font_chains;
use crate::{DisplayList, Document, Error, Result};

use adapter::Resources;
pub use options::{PdfExport, PdfOptions, PdfWarning, PdfWarningKind};

impl Document {
    /// Exports pages using the document's native layout and font registry.
    pub fn export_pdf(&self, options: &PdfOptions) -> Result<PdfExport> {
        docx_parse::nesting::with_nesting_stack(self.nesting_depth, || {
            self.with_pdf_display_list(options, |list, aliases, report| {
                let (document, mut warnings) = self.pdf_model(list, options, aliases, report)?;
                let output =
                    ooxml_pdf::write(&document, &options.write_options()).map_err(pdf_error)?;
                let pages: Vec<_> = (0..list.pages.len())
                    .filter(|&index| options.selects(index))
                    .collect();
                for warning in output.warnings {
                    let warning = PdfWarning {
                        page: warning
                            .page
                            .and_then(|index| pages.get(index as usize))
                            .map(|&index| index as u32),
                        kind: PdfWarningKind::from_writer(warning.kind),
                    };
                    if !warnings.contains(&warning) {
                        warnings.push(warning);
                    }
                }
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
        consume: impl FnOnce(&DisplayList, BackstopFonts, Vec<FontSubstitution>) -> Result<T>,
    ) -> Result<T> {
        let policy = FontPolicy::default();
        if self.renders_from_model() {
            let (display, aliases, report) = self.model_display_list(policy, |build| {
                let first = options.first();
                let (mut list, unreadable) = build(first.unwrap_or(usize::MAX)).ok()?;
                if !unreadable.is_empty() {
                    return None;
                }
                for index in (0..list.pages.len())
                    .filter(|&index| Some(index) != first && options.selects(index))
                {
                    let (display, unreadable) = build(index).ok()?;
                    if !unreadable.is_empty() {
                        return None;
                    }
                    list.pages[index] = display.pages.into_iter().nth(index)?;
                }
                Some(list)
            })?;
            if let Some(display) = display {
                return consume(&display, aliases, report);
            }
        }
        self.with_saved_display_list(policy, consume)
    }

    fn pdf_model(
        &self,
        list: &DisplayList,
        options: &PdfOptions,
        aliases: BackstopFonts,
        report: Vec<FontSubstitution>,
    ) -> Result<(ooxml_pdf::Document, Vec<PdfWarning>)> {
        options.validate(list.pages.len())?;
        #[cfg(feature = "raster")]
        let registered_images = Some(&self.images.entries);
        #[cfg(not(feature = "raster"))]
        let registered_images = None;
        let mut resources = Resources::new(
            self.default_pdf_language().map(str::to_owned),
            options.metadata(),
            registered_images,
        );
        if !report.is_empty() {
            resources.warnings.push(PdfWarning {
                page: None,
                kind: PdfWarningKind::FontSubstituted,
            });
        }
        for (index, page) in list
            .pages
            .iter()
            .enumerate()
            .filter(|(index, _)| options.selects(*index))
        {
            let mut aliases = aliases.clone();
            let mut fonts = self.fonts.lock().unwrap_or_else(PoisonError::into_inner);
            self.prepare_display_fonts(
                &mut fonts,
                list,
                index,
                FontPolicy::default(),
                false,
                &mut aliases,
            )?;
            let chains = display_font_chains(&fonts.chains, aliases);
            let painted =
                adapter::paint_page(page, index as u32, &fonts.store, &chains, &mut resources)?;
            resources.document.pages.push(painted);
        }
        Ok((resources.document, resources.warnings))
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
