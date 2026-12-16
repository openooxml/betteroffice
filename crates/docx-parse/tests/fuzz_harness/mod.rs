//! Input bounds and oracle of the `docx-s9-wire` fuzz target.

use docx_parse::{ParseError, ParseLimits, S9ParseOptions, parse_docx_s9_wire_with_limits};

/// The parser's defaults are sized for real documents; fuzzing wants them tight so a
/// single input cannot spend the corpus budget on one deep or oversized part.
fn limits() -> ParseLimits {
    ParseLimits {
        max_xml_bytes: 1 << 20,
        max_xml_events: 200_000,
        max_xml_text_bytes: 1 << 20,
        max_xml_depth: 48,
        max_attributes_per_element: 64,
        max_attribute_bytes: 16 << 10,
        max_relationships: 64,
        max_leaf_values: 4_096,
        max_blocks: 256,
        max_paragraphs: 256,
        max_tables: 32,
        max_table_rows: 256,
        max_table_cells: 4_096,
        max_notes: 32,
        max_comments: 32,
        max_nesting_depth: 32,
    }
}

/// Parses one fuzz input as a loaded DOCX part through the S9 wire projection.
pub fn run(data: &[u8]) -> Result<(), ParseError> {
    let options = S9ParseOptions::default();
    parse_docx_s9_wire_with_limits(data, options, &limits()).map(|_| ())
}
