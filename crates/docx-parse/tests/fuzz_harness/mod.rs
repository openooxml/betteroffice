//! Input decoding and oracle of the `docx-s9-wire` fuzz target.

use std::borrow::Cow;

use docx_parse::{
    BlockContent, ParseError, ParseLimits, S9ParseOptions, S9WireEnvelope,
    parse_docx_s9_wire_with_limits,
};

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

fn package_bytes(data: &[u8]) -> Option<Cow<'_, [u8]>> {
    let (mode, payload) = data.split_first()?;
    if mode & 1 == 1 {
        return Some(Cow::Borrowed(payload));
    }
    let parts = payload
        .split(|byte| *byte == 0)
        .map(|record| {
            let split = record
                .iter()
                .position(|byte| *byte == b'\n')
                .unwrap_or(record.len());
            let (path, content) = record.split_at(split);
            (
                String::from_utf8_lossy(path).into_owned(),
                content.get(1..).unwrap_or_default().to_vec(),
            )
        })
        .collect::<Vec<_>>();
    ooxml_opc::rezip_parts(&parts).ok().map(Cow::Owned)
}

fn assert_within_limits(envelope: &S9WireEnvelope, limits: &ParseLimits) {
    let package = &envelope.document.package;
    let comments = package.document.comments.as_ref().map_or(0, Vec::len);
    let notes = [
        &package.footnotes,
        &package.footnote_separators,
        &package.endnotes,
        &package.endnote_separators,
    ]
    .into_iter()
    .flatten()
    .map(Vec::len)
    .sum::<usize>();
    let blocks = package
        .document
        .content
        .iter()
        .filter(|block| !matches!(block, BlockContent::RawXml(_)))
        .count();

    assert!(comments <= limits.max_comments, "comments {comments}");
    assert!(notes <= limits.max_notes, "notes {notes}");
    assert!(blocks <= limits.max_blocks, "blocks {blocks}");
}

/// Parses one fuzz input; `None` when it does not decode to a package.
pub fn run(data: &[u8]) -> Option<Result<(), ParseError>> {
    let bytes = package_bytes(data)?;
    let limits = limits();
    Some(
        parse_docx_s9_wire_with_limits(&bytes, S9ParseOptions::default(), &limits)
            .map(|envelope| assert_within_limits(&envelope, &limits)),
    )
}
