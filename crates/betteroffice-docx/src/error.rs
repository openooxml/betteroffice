use std::fmt;

const SUGGESTING_EDIT_UNSUPPORTED: &str =
    "suggesting (tracked-change) edits are not supported by this call";

const MIXED_PARAGRAPH_HINT: &str =
    "edit its text with apply_edits: a ReplaceText step on a Range or Search target";

/// What keeps a paragraph from being a plain single-run paragraph.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum ParagraphEditReason {
    /// Several runs, or one with its own revision or format history.
    MixedRuns,
    Hyperlink,
    Bookmark,
    Field,
    ContentControl,
    TrackedChange,
    Comment,
    /// A run holding a tab, break, image or another non-text item.
    NonTextRun,
    Other,
}

impl ParagraphEditReason {
    fn as_str(self) -> &'static str {
        match self {
            Self::MixedRuns => "several runs",
            Self::Hyperlink => "a hyperlink",
            Self::Bookmark => "a bookmark",
            Self::Field => "a field",
            Self::ContentControl => "a content control",
            Self::TrackedChange => "a tracked change",
            Self::Comment => "a comment",
            Self::NonTextRun => "a tab, break, image or other non-text item",
            Self::Other => "content it cannot rewrite",
        }
    }
}

impl fmt::Display for ParagraphEditReason {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(self.as_str())
    }
}

#[derive(Debug)]
#[non_exhaustive]
pub enum Error {
    #[cfg(feature = "fonts")]
    FontSource(betteroffice_fonts::FontError),
    Parse(docx_parse::ParseError),
    NotAWordDocument(String),
    Edit(docx_edit::EditError),
    Operation(docx_edit::OpError),
    Layout(docx_layout::LayoutError),
    DisplayList(String),
    ParagraphNotFound(String),
    /// More than one body paragraph has the ID.
    AmbiguousParagraph(String),
    /// No body paragraph has the index.
    ParagraphIndexOutOfRange {
        index: usize,
        len: usize,
    },
    /// The paragraph cannot be located for a whole-text replacement.
    UnsupportedParagraphEdit(String),
    /// `replace_paragraph_text*` refuses a paragraph that is not one plain run; range edits through
    /// `Document::apply_edits` edit it.
    MixedParagraphEdit {
        paragraph: String,
        reason: ParagraphEditReason,
    },
    /// The edit context is in suggesting mode, which a text box paragraph edit cannot save.
    SuggestingEditUnsupported,
    /// The native session save refused or failed to write the session's edits.
    SessionSave(docx_edit::save::session::SessionSaveError),
    /// The model holds changes the editing session cannot replay, such as a `model_mut` borrow.
    SessionConflict,
    /// A collaboration call on a document not opened with [`crate::Document::open_collaborative`].
    NotCollaborative,
    /// The client id is the seed's or exceeds the largest Yrs client id peers can encode.
    InvalidClientId {
        client_id: u64,
        max: u64,
    },
    /// The update depends on changes this document has not received.
    MissingUpdateDependencies,
    Font(String),
    Image(String),
    ResourceLimit(String),
    RenderTooLarge {
        width: u32,
        height: u32,
        max: u32,
    },
    RenderAreaTooLarge {
        width: u32,
        height: u32,
        max_pixels: u64,
    },
    Render(String),
    /// A structured export refused its options.
    Export(docx_edit::structured::ExportFailure),
    Proposal(docx_edit::ProposalError),
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            #[cfg(feature = "fonts")]
            Self::FontSource(error) => error.fmt(formatter),
            Self::Parse(error) => error.fmt(formatter),
            Self::NotAWordDocument(message) => formatter.write_str(message),
            Self::Edit(error) => error.fmt(formatter),
            Self::Operation(error) => error.fmt(formatter),
            Self::Layout(error) => error.fmt(formatter),
            Self::DisplayList(error) => formatter.write_str(error),
            Self::ParagraphNotFound(id) => write!(formatter, "paragraph {id:?} was not found"),
            Self::AmbiguousParagraph(id) => {
                write!(formatter, "more than one paragraph has the ID {id:?}")
            }
            Self::ParagraphIndexOutOfRange { index, len } => write!(
                formatter,
                "paragraph index {index} is out of range for {len} paragraphs"
            ),
            Self::UnsupportedParagraphEdit(id) => {
                write!(
                    formatter,
                    "paragraph {id:?} is not a plain single-run paragraph"
                )
            }
            Self::MixedParagraphEdit { paragraph, reason } => write!(
                formatter,
                "paragraph {paragraph:?} is not a plain single-run paragraph ({reason}); {MIXED_PARAGRAPH_HINT}"
            ),
            Self::SuggestingEditUnsupported => formatter.write_str(SUGGESTING_EDIT_UNSUPPORTED),
            Self::SessionSave(error) => error.fmt(formatter),
            Self::SessionConflict => {
                formatter.write_str("the model holds changes the editing session cannot replay")
            }
            Self::NotCollaborative => {
                formatter.write_str("the document was not opened for collaboration")
            }
            Self::InvalidClientId { client_id, max } => write!(
                formatter,
                "client id {client_id} is reserved or out of range; use 2..={max}"
            ),
            Self::MissingUpdateDependencies => {
                formatter.write_str("the update depends on changes this document has not received")
            }
            Self::Font(error) => formatter.write_str(error),
            Self::Image(error) => formatter.write_str(error),
            Self::ResourceLimit(error) => formatter.write_str(error),
            Self::RenderTooLarge { width, height, max } => write!(
                formatter,
                "requested render is {width}x{height}px, exceeds the {max}px per-side cap; lower the page dimensions"
            ),
            Self::RenderAreaTooLarge {
                width,
                height,
                max_pixels,
            } => write!(
                formatter,
                "requested render is {width}x{height}px, exceeds the {max_pixels}-pixel allocation cap; lower the page dimensions"
            ),
            Self::Render(error) => formatter.write_str(error),
            Self::Export(failure) => failure.fmt(formatter),
            Self::Proposal(error) => error.fmt(formatter),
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
            Self::Operation(error) => Some(error),
            Self::Layout(error) => Some(error),
            Self::Export(failure) => Some(failure),
            Self::SessionSave(error) => Some(error),
            Self::Proposal(error) => Some(error),
            Self::NotAWordDocument(_)
            | Self::DisplayList(_)
            | Self::ParagraphNotFound(_)
            | Self::AmbiguousParagraph(_)
            | Self::ParagraphIndexOutOfRange { .. }
            | Self::UnsupportedParagraphEdit(_)
            | Self::MixedParagraphEdit { .. }
            | Self::SuggestingEditUnsupported
            | Self::SessionConflict
            | Self::NotCollaborative
            | Self::InvalidClientId { .. }
            | Self::MissingUpdateDependencies
            | Self::Font(_)
            | Self::Image(_)
            | Self::ResourceLimit(_)
            | Self::RenderTooLarge { .. }
            | Self::RenderAreaTooLarge { .. }
            | Self::Render(_) => None,
        }
    }
}

impl From<docx_parse::ParseError> for Error {
    fn from(error: docx_parse::ParseError) -> Self {
        match error {
            docx_parse::ParseError::Container(message)
                if message.starts_with("not a Word document") =>
            {
                Self::NotAWordDocument(message)
            }
            error => Self::Parse(error),
        }
    }
}

impl From<docx_edit::EditError> for Error {
    fn from(error: docx_edit::EditError) -> Self {
        Self::Edit(error)
    }
}

impl From<docx_edit::ProposalError> for Error {
    fn from(error: docx_edit::ProposalError) -> Self {
        match error {
            docx_edit::ProposalError::Edit(error) => Self::Edit(error),
            error => Self::Proposal(error),
        }
    }
}

impl From<docx_edit::OpError> for Error {
    fn from(error: docx_edit::OpError) -> Self {
        Self::Operation(error)
    }
}

impl From<docx_layout::LayoutError> for Error {
    fn from(error: docx_layout::LayoutError) -> Self {
        Self::Layout(error)
    }
}

impl From<docx_edit::structured::ExportFailure> for Error {
    fn from(failure: docx_edit::structured::ExportFailure) -> Self {
        Self::Export(failure)
    }
}

impl From<docx_edit::structured::ExportError> for Error {
    fn from(error: docx_edit::structured::ExportError) -> Self {
        match error {
            docx_edit::structured::ExportError::Parse(message) => {
                if let Some(part) = docx_parse::nesting::nesting_depth_part(&message) {
                    return Self::Parse(docx_parse::ParseError::ResourceLimit {
                        kind: "nestingDepth",
                        part: part.to_owned(),
                    });
                }
                Self::Edit(docx_edit::EditError::InvalidUpdate(message))
            }
            docx_edit::structured::ExportError::Refused(failure) => Self::Export(failure),
        }
    }
}

#[cfg(feature = "fonts")]
impl From<betteroffice_fonts::FontError> for Error {
    fn from(error: betteroffice_fonts::FontError) -> Self {
        Self::FontSource(error)
    }
}
