//! Typed facade for opening, editing, laying out, and saving DOCX files.

/// The font pack decoder shared by every engine.
pub use betteroffice_fonts as fonts;
pub use betteroffice_fonts::{FontNeed, FontPolicy, SubstitutionReason};
#[cfg(feature = "fonts")]
pub use fonts::OpenOptions;
#[cfg(not(feature = "fonts"))]
pub use open_options::OpenOptions;

mod document;
mod error;
#[cfg(any(feature = "fonts", feature = "raster", feature = "pdf"))]
mod font;
#[cfg(feature = "pdf")]
mod pdf;
#[cfg(feature = "raster")]
mod render;
#[cfg(any(feature = "raster", feature = "pdf"))]
mod render_layout;
mod requirements;
mod types;

pub use document::{Document, render_docx_markdown};
#[cfg(feature = "raster")]
pub use docx_raster::{ImageScope, NoteKind, RenderedPage};
pub use error::Error;
#[cfg(feature = "pdf")]
pub use pdf::{PdfExport, PdfOptions, PdfWarning, PdfWarningKind};
#[cfg(feature = "raster")]
pub use render::{MAX_PIXMAP_DIM, MAX_PIXMAP_PIXELS, PngTarget, RenderOptions};
#[cfg(feature = "raster")]
#[doc(hidden)]
pub use render_layout::RenderLayout;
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
pub use docx_edit::page_read::{
    DocumentPage, DocumentPages, PageChart, PageChartSeries, PageImage, PageParagraph, PageTable,
    PageTableCell, PageTableRow,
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
    ParagraphTarget, Receipt, SearchScope, StoryRange, SuggestCtx, TargetEdge, TextPosition,
    TextRange, TextRun, TextSearchError, TextSearchMatch, TextTarget, TextView,
};
pub use docx_layout::display_list::{DisplayList, DisplayPage, HfParts, Primitive};
pub use docx_layout::types::{Input as LayoutInput, Layout, LayoutOptions, MeasuredBlock, Page};
pub use docx_parse::xml::ParseLimits;
pub use docx_parse::{
    BlockContent, DirectionKind, DirectionScope, DocumentBody, DroppedParagraph, DroppedStructure,
    HeaderFooter, InlineNode, KeptParagraph, Paragraph, ParagraphContent, Run, RunContent, Section,
    SectionProperties, Table, TableCell, TableRow, get_paragraph_text,
};

pub type Result<T> = std::result::Result<T, Error>;

/// Compares two DOCX packages and returns the original with the revised body text differences
/// as tracked changes by `options.author` at `options.date`. The native writer refuses edits
/// that require writing unsourced tabs or body stories with comment ranges, which JavaScript
/// `compareDocx` can redline. Refusals return [`CompareResult::Refused`].
/// `Err` is an internal failure.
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
