//! Typed facade for opening, editing, laying out, and saving DOCX files.

/// The font pack decoder shared by every engine.
pub use betteroffice_fonts as fonts;
#[cfg(feature = "fonts")]
pub use fonts::OpenOptions;
#[cfg(not(feature = "fonts"))]
pub use open_options::OpenOptions;

mod document;
mod error;
#[cfg(any(feature = "fonts", feature = "raster"))]
mod font;
#[cfg(feature = "raster")]
mod render;
mod types;

pub use document::{Document, DocxOutline, DocxOutlineSummary, render_docx_markdown};
#[cfg(feature = "raster")]
pub use docx_raster::{ImageScope, NoteKind, RenderedPage};
pub use error::Error;
#[cfg(feature = "raster")]
pub use render::{MAX_PIXMAP_DIM, MAX_PIXMAP_PIXELS, PngTarget, RenderOptions};
pub use types::{
    DocumentModel, DocumentStructure, KeptUnchanged, LayoutResult, SaveOptions, SaveReport,
};

pub use docx_edit::compare::{
    ChangeKind, CompareDiagnostic, CompareDiagnosticCode, CompareInput, CompareLimits,
    CompareLocation, CompareOptions, CompareResult, CompareTextSpan, ComparedChange, Granularity,
    UnsupportedPolicy,
};
pub use docx_edit::content_controls;
pub use docx_edit::content_controls::{
    ContentControl, ContentControlQuery, ContentControlSelector, ContentControlsOptions,
    ContentControlsSnapshot,
};
pub use docx_edit::save::session::{SessionSaveError, Unsupported};
pub use docx_edit::structured;
pub use docx_edit::structured::{
    DocxStructuredContent, ExportOptions, MarkdownContent, MarkdownOptions, RevisionView,
    StorySelection,
};
pub use docx_edit::{
    ChangeTarget, DocumentVersion, EditApplication, EditCtx, EditError, EditFailure,
    EditFailureCode, EditFailureReason, EditGuard, EditHistory, EditOperation, EditOrigin,
    EditPreview, EditReceipt, EditRefusal, EditRequest, EditSource, EditStep, EditSuggestion,
    EditTarget, EditValidation, EditingDoc, FormatPolicy, Loc, LocRange, OpError, ParagraphInput,
    ParagraphTarget, Proposal, ProposalAcceptance, ProposalChange, ProposalChangeKind,
    ProposalError, ProposalPreview, ProposalRequest, Receipt, SearchScope, StoryRange, SuggestCtx,
    TargetEdge, TextPosition, TextRange, TextRun, TextSearchError, TextSearchMatch, TextTarget,
    TextView,
};
pub use docx_layout::display_list::{DisplayList, DisplayPage, HfParts, Primitive};
pub use docx_layout::types::{Input as LayoutInput, Layout, LayoutOptions, MeasuredBlock, Page};
pub use docx_parse::xml::ParseLimits;
pub use docx_parse::{
    BlockContent, DirectionKind, DirectionScope, DocumentBody, DroppedParagraph, DroppedStructure,
    HeaderFooter, InlineNode, KeptParagraph, Paragraph, ParagraphContent, Run, RunContent, Section,
    SectionProperties, Table, TableCell, TableRow, get_paragraph_text,
};
pub use ooxml_edit::{
    Budget, FindQuery, FindResult, Found, Location, Outline, OutlineEntry, OutlineKind,
    OutlineOptions, ReadAnchor, ReadFormat, ReadRange, ReadResult,
};

pub type Result<T> = std::result::Result<T, Error>;

/// Compares two DOCX packages and returns the original with the revised body text differences
/// as tracked changes by `options.author` at `options.date`, byte-identical to the JavaScript
/// `compareDocx`. Other differences, unusable options and saves the native writer refuses
/// return [`CompareResult::Refused`]; `Err` is an internal failure.
pub fn compare_docx(
    original: &[u8],
    revised: &[u8],
    options: &CompareOptions,
) -> Result<CompareResult> {
    Ok(docx_edit::compare::compare_docx(
        original, revised, options,
    )?)
}

#[cfg(not(feature = "fonts"))]
mod open_options;
