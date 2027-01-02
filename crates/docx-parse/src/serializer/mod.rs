//! Safe, deterministic XML serialization primitives and DOCX writer families.

mod code_spans;
pub(crate) mod comment_references;
mod comment_splice;
pub mod context;
mod field_changes;
mod field_data;
mod field_spans;
pub mod foundation;
mod note_parts;
pub mod numbering;
mod page_numbers;
pub mod paragraph;
pub mod paragraph_ids;
pub(crate) mod paragraph_patch;
mod paragraph_settings;
mod part_links;
pub mod parts;
mod permissions;
pub(crate) mod raw;
pub mod run;
pub mod s10;
pub mod s11;
pub mod s12;
pub mod s13;
mod save_message;
pub mod sdt;
pub mod section;
mod section_patch;
mod settings_patch;
pub mod shape_edit;
mod single_marks;
mod smart_art;
pub use section_patch::{SectionEdit, SectionEdits};
pub(crate) mod splice;
pub mod table;
mod table_splice;
mod text_box;
mod text_controls;
mod tracked_equation;
mod unread;
pub mod watermark;
pub mod xml_writer;

pub use context::{
    DroppedParagraph, DroppedStructure, KeptParagraph, S13SaveReport, SerializerContext,
};
#[doc(hidden)]
pub use field_data::{FieldOrigins, like_ones_beside, with_other_field_data};
pub use foundation::{
    BorderSide, serialize_border, serialize_conditional_format_style, serialize_table_grid,
};
pub use numbering::serialize_numbering_xml;
#[doc(hidden)]
pub use page_numbers::{S13PageNumber, S13PageNumbers, numbers_in_place};
pub use paragraph::{
    serialize_inline_sdt, serialize_paragraph, serialize_paragraph_content,
    serialize_paragraph_formatting, synthesize_sdt_properties,
};
#[doc(hidden)]
pub use paragraph_ids::{
    S13EditedLines, S13StayedRun, S13StayedUnits, S13ToldBreaks, S13WrittenParagraph,
};
pub use paragraph_ids::{
    S13ParagraphId, S13ParagraphIds, S13PatchedPart, S13SpliceAnchor, S13SplicedPart, S13TablePatch,
};
#[doc(hidden)]
pub use paragraph_patch::ParagraphPatchSource;
pub use paragraph_patch::language::patch_style_languages;
pub use parts::{
    CommentParaInfo, serialize_comments_extended_part, serialize_comments_extensible_part,
    serialize_comments_ids_part, serialize_comments_part, serialize_comments_with_info,
    serialize_document_body, serialize_document_part, serialize_endnotes_part,
    serialize_footnotes_part, serialize_header_footer_part, try_serialize_comments_part,
    try_serialize_comments_with_info,
};
pub use run::{
    serialize_drawing_content, serialize_run, serialize_shape_content, serialize_text_formatting,
};
pub use s10::{
    CanonicalXmlAttribute, CanonicalXmlEvent, S10SerializeRequest, S10SerializeResponse,
    SerializerDeterminism, canonical_xml_events, serialize_s10_wire,
};
pub use s11::{S11SerializeRequest, S11SerializeResponse, serialize_s11_wire};
pub use s12::{S12SerializeRequest, S12SerializeResponse, serialize_s12_wire};
#[doc(hidden)]
pub use s13::TAKEN_OVER;
pub use s13::{
    S13SaveOptions, S13SaveRequest, S13SelectiveSave, S13SourceParagraph, S13SourceParagraphs,
    build_patched_document_xml, element_span, update_core_properties, write_docx_s13,
    write_docx_s13_parts, write_docx_s13_parts_with_report, write_docx_s13_with_warnings,
};
#[doc(hidden)]
pub use s13::{
    with_text_controls_joined, write_docx_s13_parts_to_hand_out,
    write_docx_s13_parts_with_complete_changes,
};
pub use sdt::{serialize_block_content, serialize_block_sdt};
pub use section::serialize_section_properties;
#[doc(hidden)]
pub use section_patch::{holds_content, holds_part_of_a_field};
#[doc(hidden)]
pub use splice::{LineBreak, breaks_of_line, holds_break, holds_counted_marks};
pub use table::{
    serialize_table, serialize_table_cell, serialize_table_cell_formatting,
    serialize_table_formatting, serialize_table_row, serialize_table_row_formatting,
};
#[doc(hidden)]
pub use unread::{
    MarkChange, change_numbers, change_of_mark, holds_change, holds_unwritten, leaves_out,
    may_hold_unwritten,
};
pub use watermark::serialize_watermark;
pub use xml_writer::{XmlWriter, escape_xml, int_attr, js_number};
