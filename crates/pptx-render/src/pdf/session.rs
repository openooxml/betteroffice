//! Session-level PDF export: turns a laid-out deck into vector PDF pages.
//!
//! Lives beside the slide painter in `pptx-render` so engines other than the
//! `betteroffice-pptx` facade (the browser wasm boundary) can export PDF
//! without the facade's parser and font features.

use std::collections::{BTreeSet, HashMap, HashSet};
use std::fmt;

use ooxml_pdf::{Metadata, WriteOptions};
use pptx_parse::PptxPackage;

use super::{DeckLinks, PdfBuilder, PdfSlide, PdfWarning, PdfWarningKind, SlidePictures, warning};
use crate::{RenderError, RenderedSlide, SlideRenderer, TextLinkTarget};

/// Budget for the PDF writer's page buffers.
const MAX_WRITER_MEMORY: u64 = 256 * 1024 * 1024;

/// Options for [`export_session_pdf`].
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
    /// Selects slides by zero-based position in the edited deck, counting hidden slides.
    /// Duplicate positions are ignored. Pages follow deck order.
    /// An empty selection or an index at or past the slide count makes the export fail with
    /// an invalid-options error. The default selects every slide.
    pub fn slides(mut self, slides: impl IntoIterator<Item = u32>) -> Self {
        self.slides = Some(slides.into_iter().collect());
        self
    }

    /// Includes hidden slides (`p:sld/@show="0"`). By default even selected hidden slides
    /// are skipped. Slides with unknown visibility are included with a warning.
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

    fn validate_selection(&self) -> Result<(), PdfExportError> {
        if self.slides.as_ref().is_some_and(BTreeSet::is_empty) {
            return Err(PdfExportError::InvalidOptions(
                "PDF slide selection must contain at least one slide".into(),
            ));
        }
        Ok(())
    }

    fn selects(&self, index: usize) -> bool {
        self.slides
            .as_ref()
            .is_none_or(|slides| slides.contains(&(index as u32)))
    }

    fn validate(&self, count: usize) -> Result<(), PdfExportError> {
        self.validate_selection()?;
        if let Some(slide) = self.slides.as_ref().and_then(BTreeSet::last)
            && *slide as usize >= count
        {
            return Err(PdfExportError::InvalidOptions(format!(
                "slide {slide} is out of range for {count} slides"
            )));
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
    /// A warning's `page`, when present, is the zero-based slide index in the edited deck.
    pub warnings: Vec<PdfWarning>,
}

/// Why a session-level PDF export failed.
#[derive(Debug)]
pub enum PdfExportError {
    /// The selection or options cannot describe a PDF.
    InvalidOptions(String),
    /// The deck could not be read for export.
    Edit(pptx_edit::EditError),
    /// Laying out or painting a slide failed.
    Render(RenderError),
    /// The PDF writer refused the document.
    Pdf(String),
}

impl fmt::Display for PdfExportError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidOptions(message) => formatter.write_str(message),
            Self::Edit(error) => error.fmt(formatter),
            Self::Render(error) => error.fmt(formatter),
            Self::Pdf(message) => formatter.write_str(message),
        }
    }
}

impl std::error::Error for PdfExportError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Edit(error) => Some(error),
            Self::Render(error) => Some(error),
            Self::InvalidOptions(_) | Self::Pdf(_) => None,
        }
    }
}

impl From<RenderError> for PdfExportError {
    fn from(error: RenderError) -> Self {
        Self::Render(error)
    }
}

impl From<pptx_edit::EditError> for PdfExportError {
    fn from(error: pptx_edit::EditError) -> Self {
        Self::Edit(error)
    }
}

/// Exports the session's slides as vector PDF pages.
///
/// `layout` lays out one selected slide and hands the rendered slide and the
/// renderer that shaped it to `paint`. With `pictures`, picture filters, tiles
/// and outer shadows are rendered as pixels; otherwise they are omitted with
/// warnings. A hidden slide is left out unless [`PdfOptions::include_hidden`]
/// asks for it, and a slide whose visibility is unknown gets a
/// [`VisibilityUnknown`](PdfWarningKind::VisibilityUnknown) warning.
pub fn export_session_pdf(
    session: &pptx_edit::DeckSession,
    options: &PdfOptions,
    mut pictures: Option<&mut dyn SlidePictures>,
    mut layout: impl FnMut(
        usize,
        &mut dyn FnMut(&RenderedSlide, &SlideRenderer) -> Result<(), PdfExportError>,
    ) -> Result<(), PdfExportError>,
) -> Result<PdfExport, PdfExportError> {
    let hidden = session.slide_hidden_flags()?;
    options.validate(hidden.len())?;
    let selected: Vec<usize> = (0..hidden.len())
        .filter(|&index| options.selects(index))
        .filter(|&index| options.include_hidden || hidden[index] != Some(true))
        .collect();
    if selected.is_empty() {
        return Err(PdfExportError::InvalidOptions(
            "PDF export selected no visible slides".into(),
        ));
    }
    // Destinations keep the deck's own slide indexes, so a link still points at the right
    // slide when the export holds only part of the deck, or names a slide that is missing
    // from the export instead of silently jumping to whichever page sits at that position.
    let positions: HashMap<u32, usize> = selected
        .iter()
        .enumerate()
        .map(|(page, &slide)| (slide as u32, page))
        .collect();
    let mut builder = PdfBuilder::new();
    let package = session.package();
    let assets: HashMap<_, _> = package
        .media
        .iter()
        .map(|part| (part.part_path.as_str(), part.bytes.as_slice()))
        .collect();
    let slides = session.link_part_paths()?;
    let mut links = DeckLinks::new(package, &slides);
    for &index in &selected {
        let page = Some(builder.page_count() as u32);
        if hidden[index].is_none() {
            builder.add_warning(warning(page, PdfWarningKind::VisibilityUnknown));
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
        layout(index, &mut |rendered, renderer| {
            if !rendered.font_substitutions.is_empty() {
                builder.add_warning(warning(page, PdfWarningKind::FontSubstituted));
            }
            let pending = rendered
                .display_list
                .primitives
                .iter()
                .filter_map(|primitive| match primitive {
                    crate::Primitive::Image {
                        asset_id: Some(id), ..
                    } if id.starts_with("pending-media:") => Some(id.as_str()),
                    _ => None,
                })
                .map(|id| Ok((id, session.media_bytes(id)?)))
                .collect::<Result<HashMap<_, _>, PdfExportError>>()?;
            let media = |asset: &str| {
                assets
                    .get(asset)
                    .map(|bytes| bytes.to_vec())
                    .or_else(|| pending.get(asset).cloned())
            };
            let slide = PdfSlide {
                list: &rendered.display_list,
                fonts: renderer.fonts(),
                media: &media,
                index: index as u32,
                destination: &destination,
            };
            if let Some(pictures) = &mut pictures {
                let assets = Some(&assets);
                builder.add_rendered_slide(rendered, &mut links, slide, Some(*pictures), assets)?;
            } else {
                builder.add_rendered_slide(rendered, &mut links, slide, None, None)?;
            }
            Ok(())
        })?;
    }
    let (mut document, mut warnings) = builder.finish();
    document.metadata = options.metadata();
    document.lang = deck_language(package).map(str::to_owned);
    let output = ooxml_pdf::write(&document, &options.write_options()).map_err(pdf_error)?;
    let slide_index = |page: u32| selected.get(page as usize).map(|&slide| slide as u32);
    for item in &mut warnings {
        item.page = item.page.and_then(slide_index);
    }
    if !output.warnings.is_empty() {
        let mut seen: HashSet<_> = warnings.iter().cloned().collect();
        for item in output.warnings {
            let item = warning(
                item.page.and_then(slide_index),
                PdfWarningKind::from_writer(item.kind),
            );
            if seen.insert(item.clone()) {
                warnings.push(item);
            }
        }
    }
    Ok(PdfExport {
        bytes: output.bytes,
        warnings,
    })
}

/// The first language the deck names for its text. Some programs write `x-none` for none.
fn deck_language(package: &PptxPackage) -> Option<&str> {
    let styles = package.masters.first().map(|master| &master.text_styles);
    [
        package.presentation.default_text_paragraph.as_deref(),
        package.presentation.default_text_style.first(),
        styles.and_then(|styles| styles.title.first()),
        styles.and_then(|styles| styles.body.first()),
        styles.and_then(|styles| styles.other.first()),
    ]
    .into_iter()
    .flatten()
    .filter_map(|paragraph| Some(paragraph.default_run.as_ref()?.language.as_deref()?.trim()))
    .find(|tag| {
        let mut parts = tag.split('-');
        let first = parts.next().unwrap_or_default();
        (2..=8).contains(&first.len())
            && first.bytes().all(|byte| byte.is_ascii_alphabetic())
            && parts.all(|part| {
                (1..=8).contains(&part.len())
                    && part.bytes().all(|byte| byte.is_ascii_alphanumeric())
            })
    })
}

fn pdf_error(error: ooxml_pdf::PdfError) -> PdfExportError {
    match error {
        ooxml_pdf::PdfError::MaxBytesExceeded { .. }
        | ooxml_pdf::PdfError::MemoryBudgetExceeded { .. } => {
            PdfExportError::Render(RenderError::ResourceLimit(error.to_string()))
        }
        ooxml_pdf::PdfError::FontNotEmbeddable { .. }
        | ooxml_pdf::PdfError::MalformedFont { .. } => {
            PdfExportError::Render(RenderError::Font(error.to_string()))
        }
        _ => PdfExportError::Pdf(error.to_string()),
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
