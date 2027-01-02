//! Bounded PresentationML parsing and part-preserving package writes.

mod attribute_patch;
mod builtin_table_styles;
mod chart;
mod comment_patch;
mod comments;
mod custom_geometry;
mod drawing;
mod error;
mod fmath;
mod inventory;
mod model;
mod notes;
mod package;
mod regroup;
mod relationships;
mod slide_splice;
mod table_style;
#[cfg(feature = "test-counters")]
#[doc(hidden)]
pub mod test_counters;
mod theme;
mod timing;
mod transition;
mod write;
mod xml;

pub use builtin_table_styles::builtin_table_style;
#[doc(hidden)]
pub use comments::PageNumber;
pub use comments::{
    Comment, CommentAuthor, CommentAuthorWrite, CommentFlavor, CommentSlide, CommentWrite,
    CommentsWrite,
};
#[doc(hidden)]
pub use drawing::paragraph_without_runs;
pub use drawing::text_paragraph_properties;
pub use error::PptxError;
pub use inventory::{
    MediaKind, NotesSource, OmittedElement, OmittedInline, SlideSource, SourceShape,
};
pub use model::*;
pub use package::{
    effective_color_map, master_for_layout, parse_pptx, parse_pptx_with_limits,
    parse_pptx_without_connectors, slide_theme, write_pptx,
};
pub use regroup::{GroupingLimits, GroupingReader};
pub use relationships::{Relationship, TargetMode, relationship_types};
pub use transition::{
    SlideTransition, TransitionDirection, TransitionEffect, TransitionMotion,
    TransitionOrientation, TransitionSpeed,
};
pub use write::{
    BackgroundWrite, DeckWrite, GroupAdd, InheritedTransform, NotesWrite, ParagraphWrite,
    PictureAdd, RunWrite, ShapeAdd, ShapePatch, ShapeWrite, SlideWrite, TableAdd, TableRowAdd,
    TableRowSource, TableStructure, TextTarget, TextWrite, TransitionWrite,
    is_supported_image_content_type, text_paragraph_xml, write_pptx_with_edits,
};
pub use xml::ParseLimits;

#[doc(hidden)]
pub use write::{
    FileLines, Letters, LinkTextColor, SLIDE_SIDE, paragraph_properties_template,
    write_pptx_with_edits_reusing,
};
