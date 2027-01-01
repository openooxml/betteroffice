//! Format-neutral PDF page model and writing API for BetterOffice engines.

#![forbid(unsafe_code)]

mod font;
mod hash;
mod page;
mod write;

/// Types for describing PDF pages and their resources.
pub use page::{
    Affine, Artifact, ArtifactKind, Cluster, Color, Dash, Document, FillRule, Font, FontId, Glyph,
    GlyphRun, GradientStop, ImageData, ImageId, ImageSource, LineCap, LineJoin, LinearGradient,
    LinkTarget, Metadata, Op, OutlineItem, Page, Paint, Path, PathSeg, Point, RadialGradient, Rect,
    Stroke, Tag4, TextMode,
};
#[doc(hidden)]
pub use page::{Element, ElementId, Kid, Language, Role, Structure};
/// PDF writing and font embedding interfaces.
pub use write::{
    Embedding, PdfError, PdfOutput, Warning, WarningKind, WriteOptions, font_embedding, write,
};
