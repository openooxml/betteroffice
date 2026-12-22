use std::fmt;

use serde::Serialize;
use serde_json::Value;

pub type Result<T> = std::result::Result<T, DocumentToolError>;

#[derive(Debug, Clone, PartialEq, Serialize)]
pub struct DocumentToolError {
    pub code: String,
    pub message: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub details: Option<Value>,
}

impl DocumentToolError {
    pub(crate) fn new(code: &str, message: impl Into<String>) -> Self {
        Self {
            code: code.to_owned(),
            message: message.into(),
            details: None,
        }
    }

    #[cfg(feature = "raster")]
    pub(crate) fn engine(error: impl fmt::Display) -> Self {
        Self::new("ENGINE_ERROR", error.to_string())
    }
}

impl fmt::Display for DocumentToolError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.message)
    }
}

impl std::error::Error for DocumentToolError {}

impl From<betteroffice_docx::Error> for DocumentToolError {
    fn from(error: betteroffice_docx::Error) -> Self {
        use betteroffice_docx::structured::ExportFailureCode;
        use betteroffice_docx::{EditError, Error, OpError};
        use docx_parse::ParseError;

        let code = match &error {
            Error::ParagraphNotFound(_)
            | Error::Edit(EditError::ParagraphNotFound(_))
            | Error::Operation(OpError::UnknownPara(_)) => "UNKNOWN_REF",
            Error::Edit(EditError::StoryNotFound(_) | EditError::CellHasNoStory(_))
            | Error::Operation(OpError::UnknownStory(_) | OpError::CellHasNoStory(_)) => {
                "UNKNOWN_STORY"
            }
            Error::Edit(EditError::InvalidRange { .. } | EditError::OutOfBounds { .. })
            | Error::Operation(
                OpError::EmptyRange | OpError::InvalidRange { .. } | OpError::OutOfBounds { .. },
            ) => "INVALID_RANGE",
            Error::RenderTooLarge { .. } | Error::RenderAreaTooLarge { .. } => "PAGE_TOO_LARGE",
            #[cfg(feature = "fonts")]
            Error::FontSource(_) => "FONT_UNAVAILABLE",
            Error::ResourceLimit(_) | Error::Parse(ParseError::ResourceLimit { .. }) => {
                "LIMIT_EXCEEDED"
            }
            Error::Export(failure) => {
                let code = match failure.code {
                    ExportFailureCode::InvalidOptions => "INVALID_ARGUMENT",
                    ExportFailureCode::LimitExceeded => "LIMIT_EXCEEDED",
                    ExportFailureCode::Unsupported
                    | ExportFailureCode::UnsupportedRevisionLayout => "UNSUPPORTED",
                    _ => "ENGINE_ERROR",
                };
                return Self::new(code, &failure.message);
            }
            _ => "ENGINE_ERROR",
        };
        Self::new(code, error.to_string())
    }
}

impl From<betteroffice_pptx::Error> for DocumentToolError {
    fn from(error: betteroffice_pptx::Error) -> Self {
        use betteroffice_pptx::{
            EditError, Error, ExportError, ExportFailureCode, PptxError, RenderError,
        };

        let code = match &error {
            Error::Edit(EditError::SlideNotFound(_)) => "UNKNOWN_SLIDE",
            #[cfg(feature = "fonts")]
            Error::FontSource(_) => "FONT_UNAVAILABLE",
            Error::Render(RenderError::NoFont) => "FONT_UNAVAILABLE",
            Error::Render(RenderError::SlideNotFound(index)) => {
                let page = index.saturating_add(1);
                return Self::new("SLIDE_OUT_OF_RANGE", format!("slide {page} does not exist"));
            }
            Error::Edit(EditError::ShapeNotFound(_)) => "UNKNOWN_SHAPE",
            Error::Edit(EditError::StoryNotFound(_)) => "UNKNOWN_STORY",
            Error::Edit(EditError::OutOfBounds { .. } | EditError::ParagraphBoundary { .. }) => {
                "INVALID_RANGE"
            }
            Error::Parse(PptxError::ResourceLimit { .. })
            | Error::Render(RenderError::ResourceLimit(_)) => "LIMIT_EXCEEDED",
            Error::Export(ExportError::Refused(failure)) => match failure.code {
                ExportFailureCode::InvalidOptions => "INVALID_ARGUMENT",
                ExportFailureCode::LimitExceeded => "LIMIT_EXCEEDED",
                ExportFailureCode::InvalidContent => "ENGINE_ERROR",
            },
            _ => "ENGINE_ERROR",
        };
        Self::new(code, error.to_string())
    }
}

impl From<betteroffice_xlsx::Error> for DocumentToolError {
    fn from(error: betteroffice_xlsx::Error) -> Self {
        use betteroffice_xlsx::{Error, RenderError};
        use xlsx_parse::ParseError;

        let code = match &error {
            Error::SheetOutOfRange(_) => "UNKNOWN_SHEET",
            Error::CellOutOfRange(_) => "INVALID_RANGE",
            Error::InvalidScale(_) => "INVALID_SCALE",
            #[cfg(feature = "fonts")]
            Error::FontSource(_) => "FONT_UNAVAILABLE",
            Error::FontUnavailable { .. } => "FONT_UNAVAILABLE",
            Error::InvalidViewport | Error::InvalidRequest(_) => "INVALID_ARGUMENT",
            Error::RenderTooLarge { .. } | Error::RenderAreaTooLarge { .. } => "PREVIEW_LIMIT",
            Error::RangeTooLarge { .. }
            | Error::DisplayTooLarge { .. }
            | Error::CollaborationDataTooLarge { .. }
            | Error::CollaborationPendingUpdatesTooMany { .. }
            | Error::RecoveryCheckpointTooLarge { .. }
            | Error::DisplayList(RenderError::ChartOpBudgetExceeded { .. })
            | Error::Spreadsheet(
                ParseError::DepthExceeded
                | ParseError::TooManyCells
                | ParseError::TooManyStrings
                | ParseError::TooManyDefinedNames
                | ParseError::TooManyHyperlinks
                | ParseError::TooManyColumnStyles
                | ParseError::TooManyRowStyles
                | ParseError::TooManyStyles
                | ParseError::TreeTooLarge
                | ParseError::TooManyCharts,
            ) => "LIMIT_EXCEEDED",
            _ => "ENGINE_ERROR",
        };
        Self::new(code, error.to_string())
    }
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::*;

    #[test]
    fn error_codes_follow_variants_and_absent_details_are_omitted() {
        let error = DocumentToolError::from(betteroffice_docx::Error::Render("too large".into()));
        assert_eq!(error.to_string(), "too large");
        assert_eq!(
            serde_json::to_value(error).unwrap(),
            json!({ "code": "ENGINE_ERROR", "message": "too large" })
        );
        let error = DocumentToolError::from(betteroffice_docx::Error::RenderTooLarge {
            width: 16_385,
            height: 1,
            max: 16_384,
        });
        assert_eq!(error.code, "PAGE_TOO_LARGE");
        let render = betteroffice_pptx::RenderError::SlideNotFound(9);
        let error = DocumentToolError::from(betteroffice_pptx::Error::Render(render));
        assert_eq!(error.code, "SLIDE_OUT_OF_RANGE");
        assert_eq!(error.message, "slide 10 does not exist");
        let render = betteroffice_pptx::RenderError::NoFont;
        let error = DocumentToolError::from(betteroffice_pptx::Error::Render(render));
        assert_eq!(error.code, "FONT_UNAVAILABLE");
        let render = betteroffice_pptx::RenderError::ResourceLimit("too large".into());
        let error = DocumentToolError::from(betteroffice_pptx::Error::Render(render));
        assert_eq!(error.code, "LIMIT_EXCEEDED");
        let error = DocumentToolError::from(betteroffice_xlsx::Error::RenderTooLarge {
            width: 16_385,
            height: 1,
            max: 16_384,
        });
        assert_eq!(error.code, "PREVIEW_LIMIT");
    }
}
