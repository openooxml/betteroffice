//! Typed facade for opening, editing, laying out, and saving DOCX files.

/// The font pack decoder shared by every engine.
pub use betteroffice_fonts as fonts;
#[cfg(feature = "fonts")]
pub use fonts::OpenOptions;
#[cfg(not(feature = "fonts"))]
pub use open_options::OpenOptions;

#[cfg(feature = "raster")]
mod around;
mod document;
mod error;
#[cfg(any(feature = "fonts", feature = "raster"))]
mod font;
#[cfg(feature = "raster")]
mod labels;
#[cfg(feature = "raster")]
mod render;
mod types;

#[cfg(feature = "raster")]
pub use around::{Margin, PageRect, Rect, RenderAround, RenderedArea};
pub use document::{Document, render_docx_markdown};
#[cfg(feature = "raster")]
pub use docx_edit::structured::Anchor;
#[cfg(feature = "raster")]
pub use docx_raster::{ImageScope, NoteKind, RenderedPage};
pub use error::Error;
#[cfg(feature = "raster")]
pub use labels::{Bounds, LabelLevel, LabelOptions, Region};
#[cfg(feature = "raster")]
pub use ooxml_raster::LabelStyle;
#[cfg(feature = "raster")]
pub use render::{MAX_PIXMAP_DIM, MAX_PIXMAP_PIXELS, PngTarget, RenderOptions, RenderedPng};
pub use types::{
    DocumentModel, DocumentStructure, KeptUnchanged, LayoutResult, SaveOptions, SaveReport,
};

pub use docx_edit::content_controls;
pub use docx_edit::content_controls::{
    ContentControl, ContentControlQuery, ContentControlSelector, ContentControlsOptions,
    ContentControlsSnapshot,
};
pub use docx_edit::structured;
pub use docx_edit::structured::{
    DocxStructuredContent, ExportOptions, MarkdownContent, MarkdownOptions, RevisionView,
    StorySelection,
};
pub use docx_edit::{
    EditCtx, EditError, EditOrigin, EditingDoc, FormatPolicy, Loc, LocRange, OpError, Receipt,
    StoryRange, TextSearchError, TextSearchMatch, TextView,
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

#[cfg(not(feature = "fonts"))]
mod open_options;
