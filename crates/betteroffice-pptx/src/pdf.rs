//! Vector PDF export of a laid-out presentation.

use pptx_edit::structured::{ExportFailure, ExportFailureCode};
use pptx_render::pdf::{
    PdfExportError, SlidePictures, export_session_pdf as export_render_session_pdf,
};
use pptx_render::{RenderError, RenderedSlide, SlideRenderer};

use crate::{Error, FontPolicy, Presentation, Result};

pub use pptx_render::pdf::{
    PdfExport, PdfOptions, PdfWarning, PdfWarningKind, pdf_warning_kind_name,
};

impl From<PdfExportError> for Error {
    fn from(error: PdfExportError) -> Self {
        match error {
            PdfExportError::InvalidOptions(message) => Self::Export(
                ExportFailure {
                    code: ExportFailureCode::InvalidOptions,
                    target: None,
                    message,
                }
                .into(),
            ),
            PdfExportError::Edit(error) => Self::Edit(error),
            PdfExportError::Render(error) => Self::Render(error),
            PdfExportError::Pdf(message) => Self::Pdf(message),
        }
    }
}

impl Presentation {
    /// Exports slides as vector PDF pages through the deck's own layout and font registry.
    ///
    /// Each exported slide becomes one page at the slide size, with selectable glyph runs,
    /// embedded fonts, vector shapes and gradients, pictures, and hyperlinks. The links of whole
    /// shapes come from the source file, so a session without one lacks them. A hidden slide is
    /// left out unless [`PdfOptions::include_hidden`] asks for it. Older sessions without
    /// a source file may lack visibility data. Those slides are exported with a
    /// [`VisibilityUnknown`](PdfWarningKind::VisibilityUnknown) warning each. Reopen with
    /// the source file to recover their visibility.
    ///
    /// With `raster`, picture filters, tiles and outer shadows are rendered as pixels.
    /// Omitted effects are reported as warnings.
    pub fn export_pdf(&self, options: &PdfOptions) -> Result<PdfExport> {
        self.export_pdf_with_fonts(options, FontPolicy::default())
    }

    #[doc(hidden)]
    pub fn export_pdf_with_fonts(
        &self,
        options: &PdfOptions,
        policy: FontPolicy,
    ) -> Result<PdfExport> {
        #[cfg(feature = "raster")]
        let mut raster = pptx_raster::PdfPictures::default();
        #[cfg(feature = "raster")]
        let pictures = Some(&mut raster as &mut dyn SlidePictures);
        #[cfg(not(feature = "raster"))]
        let pictures = None;
        Self::export_session_pdf(&self.session, options, pictures, |index, paint| {
            let (rendered, fallback) = self
                .render_slide_with_renderer(index, policy)
                .map_err(render_error)?;
            match fallback {
                Some(renderer) => paint(&rendered, &renderer),
                None => paint(&rendered, &self.renderer()),
            }
        })
    }

    #[doc(hidden)]
    pub fn export_session_pdf(
        session: &pptx_edit::DeckSession,
        options: &PdfOptions,
        pictures: Option<&mut dyn SlidePictures>,
        mut layout: impl FnMut(
            usize,
            &mut dyn FnMut(&RenderedSlide, &SlideRenderer) -> std::result::Result<(), RenderError>,
        ) -> std::result::Result<(), RenderError>,
    ) -> Result<PdfExport> {
        Ok(export_render_session_pdf(
            session,
            options,
            pictures,
            |index, paint| {
                layout(index, &mut |rendered, renderer| {
                    paint(rendered, renderer).map_err(|error| match error {
                        PdfExportError::Render(error) => error,
                        other => RenderError::Font(other.to_string()),
                    })
                })
                .map_err(PdfExportError::Render)
            },
        )?)
    }
}

fn render_error(error: Error) -> RenderError {
    match error {
        Error::Render(error) => error,
        other => RenderError::Font(other.to_string()),
    }
}
