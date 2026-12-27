//! Vector PDF export of a laid-out presentation.

use std::collections::{BTreeSet, HashMap};

use ooxml_pdf::{Metadata, WriteOptions};
use pptx_edit::structured::{ExportFailure, ExportFailureCode};
use pptx_render::TextLinkTarget;
use pptx_render::pdf::{PdfBuilder, PdfSlide, warning};

use crate::{Error, FontPolicy, Presentation, Result};

pub use pptx_render::pdf::{PdfWarning, PdfWarningKind, pdf_warning_kind_name};

/// Budget for the PDF writer's page buffers.
const MAX_WRITER_MEMORY: u64 = 256 * 1024 * 1024;

/// Options for [`Presentation::export_pdf`].
#[non_exhaustive]
#[derive(Debug, Clone, Default)]
pub struct PdfOptions {
    slides: Option<BTreeSet<u32>>,
    include_hidden: bool,
    title: Option<String>,
    author: Option<String>,
    max_bytes: Option<u64>,
}

impl PdfOptions {
    /// Selects slides by zero-based index, as [`crate::PngTarget::slide`]; duplicates are
    /// collapsed and slides are exported in deck order whatever the given order.
    /// An empty selection or an index at or past the slide count makes `export_pdf` fail with
    /// `ExportFailureCode::InvalidOptions`. The default exports every slide.
    pub fn slides(mut self, slides: impl IntoIterator<Item = u32>) -> Self {
        self.slides = Some(slides.into_iter().collect());
        self
    }

    /// Whether hidden slides (`p:sld/@show="0"`) take part. The default leaves them out, like
    /// PowerPoint's own PDF export; a selected slide that is hidden is skipped.
    pub fn include_hidden(mut self, include_hidden: bool) -> Self {
        self.include_hidden = include_hidden;
        self
    }

    /// The document title written to the PDF metadata.
    pub fn title(mut self, title: impl Into<String>) -> Self {
        self.title = Some(title.into());
        self
    }

    /// The document author written to the PDF metadata.
    pub fn author(mut self, author: impl Into<String>) -> Self {
        self.author = Some(author.into());
        self
    }

    /// Refuses a PDF larger than `max_bytes`.
    pub fn max_bytes(mut self, max_bytes: u64) -> Self {
        self.max_bytes = Some(max_bytes);
        self
    }

    fn validate_selection(&self) -> Result<()> {
        if self.slides.as_ref().is_some_and(BTreeSet::is_empty) {
            return Err(ExportFailure {
                code: ExportFailureCode::InvalidOptions,
                target: None,
                message: "PDF slide selection must contain at least one slide".into(),
            }
            .into());
        }
        Ok(())
    }

    fn selects(&self, index: usize) -> bool {
        self.slides
            .as_ref()
            .is_none_or(|slides| slides.contains(&(index as u32)))
    }

    fn validate(&self, count: usize) -> Result<()> {
        self.validate_selection()?;
        if let Some(slide) = self.slides.as_ref().and_then(BTreeSet::last)
            && *slide as usize >= count
        {
            return Err(ExportFailure {
                code: ExportFailureCode::InvalidOptions,
                target: None,
                message: format!("slide {slide} is out of range for {count} slides"),
            }
            .into());
        }
        Ok(())
    }

    fn metadata(&self) -> Option<Metadata> {
        (self.title.is_some() || self.author.is_some()).then(|| Metadata {
            title: self.title.clone(),
            author: self.author.clone(),
            subject: None,
            keywords: None,
            creator: None,
            creation_date: None,
        })
    }

    fn write_options(&self) -> WriteOptions {
        let options = WriteOptions::default().max_memory(MAX_WRITER_MEMORY);
        match self.max_bytes {
            Some(limit) => options.max_bytes(limit),
            None => options,
        }
    }
}

/// The written PDF and every recoverable problem the export ran into.
#[non_exhaustive]
#[derive(Debug, Clone)]
pub struct PdfExport {
    pub bytes: Vec<u8>,
    /// Warnings; `page` is the zero-based slide index.
    pub warnings: Vec<PdfWarning>,
}

impl Presentation {
    /// Exports slides as vector PDF pages through the deck's own layout and font registry.
    ///
    /// Every slide becomes one page at the slide size, with its text as selectable glyph runs,
    /// embedded fonts, vector shapes and gradients, pictures, and hyperlinks. A hidden slide is
    /// left out unless [`PdfOptions::include_hidden`] asks for it. Effects the PDF writer keeps
    /// no state for (shadows, picture filters, tiling, line ends) are dropped and reported as
    /// warnings instead of failing the export.
    pub fn export_pdf(&self, options: &PdfOptions) -> Result<PdfExport> {
        let slides = self.slides();
        let count = slides.len();
        options.validate(count)?;
        let selected: Vec<usize> = (0..count)
            .filter(|&index| options.selects(index))
            .filter(|&index| options.include_hidden || !slides[index].hidden.unwrap_or(false))
            .collect();
        if selected.is_empty() {
            return Err(ExportFailure {
                code: ExportFailureCode::InvalidOptions,
                target: None,
                message: "PDF export selected no visible slides".into(),
            }
            .into());
        }
        // Destinations keep the deck's own slide indexes, so a link still points at the right
        // slide when the export holds only part of the deck, or names a slide that is missing
        // from the export instead of silently jumping to whichever page sits at that position.
        let positions: HashMap<u32, usize> = selected
            .iter()
            .enumerate()
            .map(|(page, &slide)| (slide as u32, page))
            .collect();
        let policy = FontPolicy::default();
        let mut builder = PdfBuilder::new();
        for &index in &selected {
            let (rendered, fallback) = self.render_slide_with_renderer(index, policy)?;
            let package = self.session.package();
            let pending: Vec<(String, Vec<u8>)> = rendered
                .display_list
                .primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    pptx_render::Primitive::Image {
                        asset_id: Some(id), ..
                    } if id.starts_with("pending-media:") => Some(id.as_str()),
                    _ => None,
                })
                .map(|id| Ok((id.to_owned(), self.session.media_bytes(id)?)))
                .collect::<Result<_>>()?;
            let media = |asset: &str| -> Option<Vec<u8>> {
                package
                    .media
                    .iter()
                    .find(|part| part.part_path == asset)
                    .map(|part| part.bytes.clone())
                    .or_else(|| {
                        pending
                            .iter()
                            .find(|(id, _)| id == asset)
                            .map(|(_, bytes)| bytes.clone())
                    })
            };
            if !crate::font_substitutions(&rendered).is_empty() {
                builder.add_warning(warning(
                    Some(builder.page_count() as u32),
                    PdfWarningKind::FontSubstituted,
                ));
            }
            let position = positions[&(index as u32)];
            let destination = |target: &TextLinkTarget| -> Option<String> {
                let target_slide = match target {
                    TextLinkTarget::Slide { index } => *index,
                    TextLinkTarget::Jump { jump } => {
                        let neighbour = match jump.as_str() {
                            "next" => selected.get(position + 1).copied(),
                            "previous" => position
                                .checked_sub(1)
                                .and_then(|page| selected.get(page).copied()),
                            "first" => selected.first().copied(),
                            "last" => selected.last().copied(),
                            _ => None,
                        }?;
                        neighbour as u32
                    }
                    TextLinkTarget::Url { .. } => return None,
                };
                positions
                    .contains_key(&target_slide)
                    .then(|| format!("slide-{target_slide}"))
            };
            let fallback_guard;
            let fonts = if let Some(renderer) = &fallback {
                renderer.fonts()
            } else {
                fallback_guard = self.renderer();
                fallback_guard.fonts()
            };
            builder.add_slide(PdfSlide {
                list: &rendered.display_list,
                fonts,
                media: &media,
                index: index as u32,
                destination: &destination,
            })?;
        }
        let (mut document, warnings) = builder.finish();
        document.metadata = options.metadata();
        let output = ooxml_pdf::write(&document, &options.write_options()).map_err(pdf_error)?;
        let mut warnings: Vec<PdfWarning> = warnings
            .into_iter()
            .map(|warning| PdfWarning {
                page: warning
                    .page
                    .and_then(|page| selected.get(page as usize).map(|&slide| slide as u32)),
                kind: warning.kind,
            })
            .collect();
        for warning in output.warnings {
            let warning = pptx_render::pdf::warning(
                warning
                    .page
                    .and_then(|page| selected.get(page as usize))
                    .map(|&slide| slide as u32),
                PdfWarningKind::from_writer(warning.kind),
            );
            if !warnings.contains(&warning) {
                warnings.push(warning);
            }
        }
        Ok(PdfExport {
            bytes: output.bytes,
            warnings,
        })
    }
}

fn pdf_error(error: ooxml_pdf::PdfError) -> Error {
    match error {
        ooxml_pdf::PdfError::MaxBytesExceeded { .. }
        | ooxml_pdf::PdfError::MemoryBudgetExceeded { .. } => {
            Error::Render(pptx_render::RenderError::ResourceLimit(error.to_string()))
        }
        ooxml_pdf::PdfError::FontNotEmbeddable { .. }
        | ooxml_pdf::PdfError::MalformedFont { .. } => {
            Error::Render(pptx_render::RenderError::Font(error.to_string()))
        }
        _ => Error::Pdf(error.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn option_validation_names_the_slide() {
        let options = PdfOptions::default().slides([0, 4]);
        let error = options.validate(3).unwrap_err().to_string();
        assert!(error.contains("slide 4"), "{error}");
    }

    #[test]
    fn empty_selection_is_refused() {
        assert!(PdfOptions::default().slides([]).validate(3).is_err());
    }
}
