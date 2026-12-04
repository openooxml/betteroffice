use std::fmt;

#[derive(Debug)]
#[non_exhaustive]
pub enum Error {
    #[cfg(feature = "fonts")]
    FontSource(betteroffice_fonts::FontError),
    Parse(pptx_parse::PptxError),
    Edit(pptx_edit::EditError),
    Proposal(pptx_edit::ProposalError),
    Render(pptx_render::RenderError),
    /// A headless export read unusable bytes or refused its options.
    Export(pptx_edit::structured::ExportError),
    /// The raster backend refused a surface or could not paint a primitive.
    Raster(String),
    /// A change reference this format cannot resolve to a before and after state.
    UnsupportedChange(String),
    /// A batch the presentation refuses, so it has no after state to render.
    ChangeRefused(Box<pptx_edit::EditRefusal>),
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            #[cfg(feature = "fonts")]
            Self::FontSource(error) => error.fmt(formatter),
            Self::Parse(error) => error.fmt(formatter),
            Self::Edit(error) => error.fmt(formatter),
            Self::Proposal(error) => error.fmt(formatter),
            Self::Render(error) => error.fmt(formatter),
            Self::Export(error) => error.fmt(formatter),
            Self::Raster(message) | Self::UnsupportedChange(message) => {
                formatter.write_str(message)
            }
            Self::ChangeRefused(refusal) => formatter.write_str(&refusal.failure.message),
        }
    }
}

impl std::error::Error for Error {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            #[cfg(feature = "fonts")]
            Self::FontSource(error) => Some(error),
            Self::Parse(error) => Some(error),
            Self::Edit(error) => Some(error),
            Self::Proposal(error) => Some(error),
            Self::Render(error) => Some(error),
            Self::Export(error) => Some(error),
            Self::Raster(_) | Self::UnsupportedChange(_) | Self::ChangeRefused(_) => None,
        }
    }
}

impl From<pptx_parse::PptxError> for Error {
    fn from(error: pptx_parse::PptxError) -> Self {
        Self::Parse(error)
    }
}

impl From<pptx_edit::EditError> for Error {
    fn from(error: pptx_edit::EditError) -> Self {
        Self::Edit(error)
    }
}

impl From<pptx_edit::ProposalError> for Error {
    fn from(error: pptx_edit::ProposalError) -> Self {
        Self::Proposal(error)
    }
}

impl From<pptx_render::RenderError> for Error {
    fn from(error: pptx_render::RenderError) -> Self {
        Self::Render(error)
    }
}

impl From<pptx_edit::structured::ExportError> for Error {
    fn from(error: pptx_edit::structured::ExportError) -> Self {
        Self::Export(error)
    }
}

impl From<pptx_edit::structured::ExportFailure> for Error {
    fn from(failure: pptx_edit::structured::ExportFailure) -> Self {
        Self::Export(pptx_edit::structured::ExportError::Refused(failure))
    }
}

#[cfg(feature = "fonts")]
impl From<betteroffice_fonts::FontError> for Error {
    fn from(error: betteroffice_fonts::FontError) -> Self {
        Self::FontSource(error)
    }
}
