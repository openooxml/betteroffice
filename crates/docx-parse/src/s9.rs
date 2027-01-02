//! S9 full package orchestration and the versioned read-facade wire model.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

use base64::Engine as _;
use indexmap::IndexMap;
use ooxml_opc::PackageBytes;
use serde::{Deserialize, Serialize};

use crate::block::{BlockContent, StoryParser};
use crate::canonical::{CanonicalValue, canonical_sha256, from_serializable, to_canonical_bytes};
use crate::chart::{Chart, parse_chart_parts};
use crate::comments::remove_orphan_comment_ranges;
use crate::document::{DocumentBody, extract_all_template_variables, parse_document_body_compact};
use crate::fonts::{FontTable, parse_font_table};
use crate::header_footer::{HeaderFooter, parse_related_header_footers};
use crate::media::{MediaFile, MediaScan, MediaTable, build_media_map_with_warnings};
use crate::nesting::{scan_package, with_nesting_stack};
use crate::notes::Note;
use crate::numbering::{NumberingDefinitions, parse_numbering};
use crate::paragraph::{HexIdAllocator, Paragraph};
use crate::paragraph_identity::parse_paragraph_id;
use crate::relationships::{Relationship, RelationshipMap, parse_relationships};
use crate::s8::{find_part, parse_comment_part, parse_note_part, partition_notes};
use crate::settings::{DocumentSettings, is_valid_utf8_xml_text, parse_settings};
use crate::shape::Shape;
use crate::smart_art::create_smart_art_context;
use crate::styles::{
    DocDefaults, StyleDefinitions, StyleMap, parse_style_definitions, word_paragraph_defaults,
};
use crate::theme::{Theme, apply_theme_font_lang, parse_theme};
use crate::xml::{ParseBudget, ParseError, ParseLimits, parse_xml};

#[doc(hidden)]
pub type PreviewConnectorGuides = Vec<(Vec<usize>, String, HashMap<String, f64>)>;

#[doc(hidden)]
pub type PreviewConnectorSources =
    BTreeMap<(String, Option<String>), Vec<(Shape, PreviewConnectorGuides)>>;

#[doc(hidden)]
pub type PreviewWithConnectors = (S9WireEnvelope, bool, PreviewConnectorSources);

crate::json::pairs! { MediaList of MediaPair (String, Arc<MediaFile>) }
crate::json::pairs! { ChartList of ChartPair (String, Chart) }

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
pub struct S9ParseOptions {
    pub parse_headers_footers: bool,
    pub parse_notes: bool,
    pub detect_variables: bool,
    pub determinism_seed: Option<String>,
    pub include_canonical: bool,
    /// Records each paragraph's `w:p` occurrence in its part as `sourceOrdinal`.
    pub source_ordinals: bool,
}

impl Default for S9ParseOptions {
    fn default() -> Self {
        Self {
            parse_headers_footers: true,
            parse_notes: true,
            detect_variables: true,
            determinism_seed: None,
            include_canonical: false,
            source_ordinals: false,
        }
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S9PackageWire {
    pub document: S9DocumentBodyWire,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub styles: Option<StyleDefinitions>,
    pub theme: Theme,
    pub numbering: NumberingDefinitions,
    pub settings: DocumentSettings,
    pub font_table: FontTable,
    #[serde(skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "crate::serializer::s13::StoryList")]
    pub header_entries: Option<Vec<(String, HeaderFooter)>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    #[hyperfly(via = "crate::serializer::s13::StoryList")]
    pub footer_entries: Option<Vec<(String, HeaderFooter)>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnotes: Option<Vec<Note>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub endnotes: Option<Vec<Note>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub footnote_separators: Option<Vec<Note>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub endnote_separators: Option<Vec<Note>>,
    #[hyperfly(via = "crate::relationships::RelationshipList")]
    pub relationship_entries: Vec<(String, Relationship)>,
    #[hyperfly(via = "MediaList")]
    pub media_entries: Vec<(String, Arc<MediaFile>)>,
    #[hyperfly(via = "ChartList")]
    pub chart_entries: Vec<(String, Chart)>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S9DocumentBodyWire {
    pub content: Vec<BlockContent>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sections: Option<Vec<S9SectionWire>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub final_section_properties: Option<crate::section::SectionProperties>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub custom_root_bindings: Vec<crate::paragraph::RawAttribute>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub comments: Option<Vec<crate::comments::Comment>>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S9SectionWire {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    pub properties: crate::section::SectionProperties,
    pub content_start: usize,
    pub content_end: usize,
}

impl From<DocumentBody> for S9DocumentBodyWire {
    fn from(body: DocumentBody) -> Self {
        let mut section_ends = Vec::new();
        for (index, block) in body.content.iter().enumerate() {
            if matches!(block, BlockContent::Paragraph(paragraph) if paragraph.section_properties.is_some())
            {
                section_ends.push(index + 1);
            }
        }
        if section_ends.last().copied() != Some(body.content.len()) || section_ends.is_empty() {
            section_ends.push(body.content.len());
        }
        let mut section_index = 0usize;
        let mut offset = 0usize;
        let sections = body.sections.map(|sections| {
            sections
                .into_iter()
                .map(|section| {
                    let content_start = offset;
                    offset = section_ends
                        .get(section_index)
                        .copied()
                        .unwrap_or(body.content.len());
                    section_index += 1;
                    S9SectionWire {
                        id: section.id,
                        properties: section.properties,
                        content_start,
                        content_end: offset,
                    }
                })
                .collect()
        });
        Self {
            content: body.content,
            sections,
            final_section_properties: body.final_section_properties,
            custom_root_bindings: body.custom_root_bindings,
            comments: body.comments,
        }
    }
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S9DocumentWire {
    pub package: S9PackageWire,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub template_variables: Option<Vec<String>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub warnings: Option<Vec<String>>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct BinaryPartWire {
    pub path: String,
    pub base64: String,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
#[serde(rename_all = "camelCase")]
pub struct S9WireEnvelope {
    pub wire_version: u8,
    pub document: S9DocumentWire,
    pub embedded_font_parts: Vec<BinaryPartWire>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_table_relationships_xml: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub canonical_base64: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub canonical_sha256: Option<String>,
}

pub fn parse_docx_s9_wire(
    data: &[u8],
    options: S9ParseOptions,
) -> Result<S9WireEnvelope, ParseError> {
    parse_docx_s9_wire_with_limits(data, options, &ParseLimits::default())
}

/// [`parse_docx_s9_wire`] with a caller-supplied resource budget.
pub fn parse_docx_s9_wire_with_limits(
    data: &[u8],
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<S9WireEnvelope, ParseError> {
    Ok(parse_docx_s9_wire_parts_with_limits(data, options, limits)?.0)
}

/// [`parse_docx_s9_wire_with_limits`] plus the inflated parts in archive order.
pub fn parse_docx_s9_wire_parts_with_limits(
    data: &[u8],
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<(S9WireEnvelope, Vec<(String, Vec<u8>)>), ParseError> {
    parse_docx_s9_wire_parts_with_depth(data, options, limits, |_| None)
        .map(|(envelope, parts, _, _)| (envelope, parts))
}

/// Also returns the package's nesting depth. `leading` may name how many blocks of the body the
/// envelope needs, and up to which size, two for an element and one for a byte of text, a body
/// may be read in part. For a body read in part the last result is how many blocks it holds and
/// its size, or `usize::MAX` where that was the size to stay within: after those blocks it holds
/// an empty paragraph and, without their content, the later paragraphs that end a section.
#[doc(hidden)]
#[allow(clippy::type_complexity)]
pub fn parse_docx_s9_wire_parts_with_depth(
    data: &[u8],
    options: S9ParseOptions,
    limits: &ParseLimits,
    leading: impl FnOnce(&[(String, Vec<u8>)]) -> Option<(usize, usize)>,
) -> Result<
    (
        S9WireEnvelope,
        Vec<(String, Vec<u8>)>,
        usize,
        Option<(usize, usize)>,
    ),
    ParseError,
> {
    let parts = ooxml_opc::unzip_parts(data).map_err(ParseError::Container)?;
    let mut leading = leading(&parts);
    let (parsed, depth) = parse_s9_package_impl(
        &parts,
        data,
        options,
        limits,
        None,
        None,
        true,
        None,
        false,
        &mut leading,
    )?;
    let (envelope, _, _) =
        parsed.ok_or_else(|| ParseError::Container("missing document body".into()))?;
    Ok((envelope, parts, depth, leading))
}

pub(crate) fn source_body_blocks(
    parts: &[(String, Vec<u8>)],
    data: Option<&[u8]>,
    limits: &ParseLimits,
) -> Option<Vec<BlockContent>> {
    let options = S9ParseOptions {
        source_ordinals: true,
        parse_headers_footers: false,
        parse_notes: false,
        detect_variables: false,
        ..Default::default()
    };
    let (parsed, _) =
        parse_s9_package(parts, data.unwrap_or_default(), options, limits, None, None).ok()?;
    Some(parsed?.document.package.document.content)
}

/// [`parse_docx_s9_wire_parts_with_limits`] leaving the media in the package:
/// an image names its part by a [`MediaTable`] token where it would carry a
/// `data:` URL, and the envelope lists no media entries. Watermarks keep
/// their `data:` URLs. Returns the parts the parse inflated and the media
/// table.
pub fn parse_docx_s9_wire_with_media_table(
    data: Arc<[u8]>,
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<(S9WireEnvelope, Vec<(String, Vec<u8>)>, MediaTable), ParseError> {
    parse_docx_s9_wire_with_media_table_bytes(data.into(), options, limits)
}

/// [`parse_docx_s9_wire_with_media_table`] with shared or owned package bytes.
pub fn parse_docx_s9_wire_with_media_table_bytes(
    data: PackageBytes,
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<(S9WireEnvelope, Vec<(String, Vec<u8>)>, MediaTable), ParseError> {
    parse_docx_s9_wire_with_media_and_depth(data, options, limits)
        .map(|(envelope, parts, table, _)| (envelope, parts, table))
}

#[doc(hidden)]
pub fn parse_docx_s9_wire_with_media_and_depth(
    data: PackageBytes,
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<(S9WireEnvelope, Vec<(String, Vec<u8>)>, MediaTable, usize), ParseError> {
    let (parts, table) = media_table_parts_bytes(&data)?;
    let (envelope, depth) = parse_s9_package(&parts, &data, options, limits, None, Some(&table))?;
    let envelope = envelope.ok_or_else(|| ParseError::Container("missing document body".into()))?;
    Ok((envelope, parts, table, depth))
}

/// The package's parts other than its media, inflated, and its media table.
pub fn media_table_parts(
    data: &Arc<[u8]>,
) -> Result<(Vec<(String, Vec<u8>)>, MediaTable), ParseError> {
    media_table_parts_bytes(&Arc::clone(data).into())
}

/// [`media_table_parts`] with shared or owned package bytes.
pub fn media_table_parts_bytes(
    data: &PackageBytes,
) -> Result<(Vec<(String, Vec<u8>)>, MediaTable), ParseError> {
    media_table_parts_within_bytes(data, ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES)
}

/// Bounded extraction before transcoding, reserving compressed images' sizes.
#[doc(hidden)]
pub fn media_table_parts_within(
    data: &Arc<[u8]>,
    budget: u64,
) -> Result<(Vec<(String, Vec<u8>)>, MediaTable), ParseError> {
    media_table_parts_within_bytes(&Arc::clone(data).into(), budget)
}

/// [`media_table_parts_within`] with shared or owned package bytes.
#[doc(hidden)]
pub fn media_table_parts_within_bytes(
    data: &PackageBytes,
    budget: u64,
) -> Result<(Vec<(String, Vec<u8>)>, MediaTable), ParseError> {
    let package =
        ooxml_opc::RetainedPackage::from_bytes(data.clone()).map_err(ParseError::Container)?;
    let scan = MediaScan::new(package, budget).map_err(ParseError::Container)?;
    let mut parts = ooxml_opc::unzip_parts_where(data, scan.remaining_budget(), |path| {
        !scan.keeps_compressed(path)
    })
    .map_err(ParseError::Container)?;
    let table = scan.finish(&mut parts).map_err(ParseError::Container)?;
    Ok((parts, table))
}

/// Parses already inflated package parts with only the body's first
/// `blocks` blocks, for a preview of its first pages: at least that many, and
/// on until no field spans past the last one. `None` when the document holds
/// a float placed from outside the text or a section with columns, which the
/// layout may apply to the body's first pages, so no cut of the body lays out
/// like the whole. The parts alone cannot be hashed into generated IDs, so
/// `options.determinism_seed` is required.
pub fn parse_docx_s9_preview_from_parts(
    parts: &[(String, Vec<u8>)],
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<Option<S9WireEnvelope>, ParseError> {
    parse_docx_s9_preview_from_parts_with_budget(parts, blocks, options, limits, None)
        .map(|preview| preview.map(|(envelope, _)| envelope))
}

/// Returns the preview and whether its paragraph budget stopped the cut.
pub fn parse_docx_s9_preview_from_parts_with_budget(
    parts: &[(String, Vec<u8>)],
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
    paragraph_budget: Option<usize>,
) -> Result<Option<(S9WireEnvelope, bool)>, ParseError> {
    if options.determinism_seed.is_none() || options.include_canonical {
        return Err(ParseError::Canonical(
            "parsing parts needs a determinism seed and no canonical envelope".to_owned(),
        ));
    }
    parse_s9_package_impl(
        parts,
        &[],
        options,
        limits,
        Some(blocks),
        None,
        true,
        paragraph_budget,
        false,
        &mut None,
    )
    .map(|(preview, _)| preview.map(|(envelope, stopped, _)| (envelope, stopped)))
}

#[doc(hidden)]
pub fn parse_docx_s9_preview_from_parts_full_dom(
    parts: &[(String, Vec<u8>)],
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<Option<S9WireEnvelope>, ParseError> {
    parse_docx_s9_preview_from_parts_full_dom_with_budget(parts, blocks, options, limits, None)
        .map(|preview| preview.map(|(envelope, _)| envelope))
}

#[doc(hidden)]
pub fn parse_docx_s9_preview_from_parts_full_dom_with_budget(
    parts: &[(String, Vec<u8>)],
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
    paragraph_budget: Option<usize>,
) -> Result<Option<(S9WireEnvelope, bool)>, ParseError> {
    if options.determinism_seed.is_none() || options.include_canonical {
        return Err(ParseError::Canonical(
            "parsing parts needs a determinism seed and no canonical envelope".to_owned(),
        ));
    }
    parse_s9_package_impl(
        parts,
        &[],
        options,
        limits,
        Some(blocks),
        None,
        false,
        paragraph_budget,
        false,
        &mut None,
    )
    .map(|(preview, _)| preview.map(|(envelope, stopped, _)| (envelope, stopped)))
}

/// [`parse_docx_s9_preview_from_parts`] with images naming their parts by
/// `table`'s tokens, as [`parse_docx_s9_wire_with_media_table`] does; `parts`
/// need not hold the media.
pub fn parse_docx_s9_preview_with_media_table(
    parts: &[(String, Vec<u8>)],
    table: &MediaTable,
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
) -> Result<Option<S9WireEnvelope>, ParseError> {
    parse_docx_s9_preview_with_media_table_with_budget(parts, table, blocks, options, limits, None)
        .map(|preview| preview.map(|(envelope, _)| envelope))
}

/// Returns a media-token preview and whether its paragraph budget stopped the cut.
pub fn parse_docx_s9_preview_with_media_table_with_budget(
    parts: &[(String, Vec<u8>)],
    table: &MediaTable,
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
    paragraph_budget: Option<usize>,
) -> Result<Option<(S9WireEnvelope, bool)>, ParseError> {
    parse_media_preview(
        parts,
        table,
        blocks,
        options,
        limits,
        paragraph_budget,
        false,
    )
    .map(|(preview, _)| preview.map(|(envelope, stopped, _)| (envelope, stopped)))
}

#[doc(hidden)]
pub fn parse_docx_preview_with_connectors(
    parts: &[(String, Vec<u8>)],
    table: &MediaTable,
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
    paragraph_budget: Option<usize>,
) -> Result<Option<PreviewWithConnectors>, ParseError> {
    parse_docx_preview_with_connectors_and_depth(
        parts,
        table,
        blocks,
        options,
        limits,
        paragraph_budget,
    )
    .map(|(preview, _)| preview)
}

#[doc(hidden)]
pub fn parse_docx_preview_with_connectors_and_depth(
    parts: &[(String, Vec<u8>)],
    table: &MediaTable,
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
    paragraph_budget: Option<usize>,
) -> Result<(Option<PreviewWithConnectors>, usize), ParseError> {
    parse_media_preview(
        parts,
        table,
        blocks,
        options,
        limits,
        paragraph_budget,
        true,
    )
}

fn parse_media_preview(
    parts: &[(String, Vec<u8>)],
    table: &MediaTable,
    blocks: usize,
    options: S9ParseOptions,
    limits: &ParseLimits,
    paragraph_budget: Option<usize>,
    capture_connectors: bool,
) -> Result<(Option<PreviewWithConnectors>, usize), ParseError> {
    if options.determinism_seed.is_none() || options.include_canonical {
        return Err(ParseError::Canonical(
            "parsing parts needs a determinism seed and no canonical envelope".to_owned(),
        ));
    }
    parse_s9_package_impl(
        parts,
        &[],
        options,
        limits,
        Some(blocks),
        Some(table),
        true,
        paragraph_budget,
        capture_connectors,
        &mut None,
    )
}

/// `None` only when `body_blocks` would cut a body the preview refuses; see
/// [`parse_docx_s9_preview_from_parts`].
fn parse_s9_package(
    parts: &[(String, Vec<u8>)],
    data: &[u8],
    options: S9ParseOptions,
    limits: &ParseLimits,
    body_blocks: Option<usize>,
    media_table: Option<&MediaTable>,
) -> Result<(Option<S9WireEnvelope>, usize), ParseError> {
    parse_s9_package_impl(
        parts,
        data,
        options,
        limits,
        body_blocks,
        media_table,
        true,
        None,
        false,
        &mut None,
    )
    .map(|(preview, depth)| (preview.map(|(envelope, _, _)| envelope), depth))
}

fn validate_main_root(name: &str, namespace: Option<&str>, path: &str) -> Result<(), ParseError> {
    if crate::xml::local_name(name) != "document" {
        return Err(ParseError::Container(format!(
            "not a Word document: invalid main root in {path}: {name}"
        )));
    }
    if !matches!(
        namespace,
        Some(crate::xml::namespaces::W | "http://purl.oclc.org/ooxml/wordprocessingml/main")
    ) {
        return Err(ParseError::Container(format!(
            "not a Word document: unsupported main namespace in {path}: {}",
            namespace.unwrap_or("(missing)")
        )));
    }
    Ok(())
}

fn is_styles_relationship(kind: &str) -> bool {
    matches!(
        kind,
        crate::relationships::relationship_types::STYLES
            | "http://purl.oclc.org/ooxml/officeDocument/relationships/styles"
    )
}

#[doc(hidden)]
pub fn absent_styles_defaults(
    parts: &[(String, Vec<u8>)],
    document_path: Option<&str>,
    limits: &ParseLimits,
) -> Option<StyleDefinitions> {
    if find_part(parts, "word/styles.xml").is_some() {
        return None;
    }
    let types = ooxml_opc::parse_content_types(parts).ok()?;
    if types.declares("application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml") {
        return None;
    }
    let mut budget = ParseBudget::new(limits);
    let resolved;
    let document_path = match document_path {
        Some(path) => path,
        None => {
            resolved = crate::relationships::office_document_target(parts, &mut budget).ok()?;
            resolved.as_deref().unwrap_or("word/document.xml")
        }
    };
    let rels = crate::relationships::relationship_part_path(document_path);
    if let Some((path, xml)) = find_part(parts, &rels) {
        let document = crate::xml::parse_xml(xml, path, &mut budget).ok()?;
        let root = document.root()?;
        if document.roots.len() != 1
            || root.local_name() != "Relationships"
            || root
                .children_by_local_name("Relationship")
                .filter_map(|rel| rel.attribute(None, "Type"))
                .any(is_styles_relationship)
        {
            return None;
        }
    }
    Some(StyleDefinitions {
        doc_defaults: Some(DocDefaults {
            p_pr: Some(word_paragraph_defaults()),
            r_pr: Some(Default::default()),
        }),
        ..Default::default()
    })
}

#[allow(clippy::too_many_arguments)]
fn parse_s9_package_impl(
    parts: &[(String, Vec<u8>)],
    data: &[u8],
    options: S9ParseOptions,
    limits: &ParseLimits,
    body_blocks: Option<usize>,
    media_table: Option<&MediaTable>,
    prefix_preview: bool,
    paragraph_budget: Option<usize>,
    capture_connectors: bool,
    leading: &mut Option<(usize, usize)>,
) -> Result<(Option<PreviewWithConnectors>, usize), ParseError> {
    if media_table.is_some() && options.include_canonical {
        return Err(ParseError::Canonical(
            "a canonical envelope needs the media inflated".to_owned(),
        ));
    }
    let mut budget = ParseBudget::new(limits);
    let document_path = crate::relationships::office_document_path(parts, &mut budget)?;
    let depth = scan_package(parts, false);
    with_nesting_stack(depth, || {
        parse_s9_package_inner(
            parts,
            data,
            options,
            limits,
            body_blocks,
            media_table,
            prefix_preview,
            paragraph_budget,
            capture_connectors,
            leading,
            document_path,
            budget,
            depth,
        )
    })
}

#[allow(clippy::too_many_arguments)]
fn parse_s9_package_inner<'a>(
    parts: &[(String, Vec<u8>)],
    data: &[u8],
    options: S9ParseOptions,
    limits: &ParseLimits,
    body_blocks: Option<usize>,
    media_table: Option<&'a MediaTable>,
    prefix_preview: bool,
    paragraph_budget: Option<usize>,
    capture_connectors: bool,
    leading: &mut Option<(usize, usize)>,
    document_path: String,
    mut budget: ParseBudget<'a>,
    depth: usize,
) -> Result<(Option<PreviewWithConnectors>, usize), ParseError> {
    budget.preview_connectors = capture_connectors.then(Default::default);
    if let Some(table) = media_table {
        budget.read_media_from(table);
    }
    if options.source_ordinals {
        budget.record_source_ordinals();
    }
    let document_relationships_path = crate::relationships::relationship_part_path(&document_path);

    let settings = parse_settings(
        find_part(parts, "word/settings.xml").map(|(_, bytes)| bytes),
        "word/settings.xml",
        &mut budget,
    )?;
    let mut theme = parse_theme(
        find_part(parts, "word/theme/theme1.xml").map(|(_, bytes)| bytes),
        "word/theme/theme1.xml",
        &mut budget,
    )?;
    apply_theme_font_lang(&mut theme, settings.theme_font_lang.as_ref());

    let styles = find_part(parts, "word/styles.xml")
        .filter(|(_, xml)| !xml.is_empty())
        .map(|(path, xml)| parse_style_definitions(xml, Some(&theme), path, &mut budget))
        .transpose()?
        .or_else(|| absent_styles_defaults(parts, Some(&document_path), limits));
    let style_map: StyleMap = styles
        .as_ref()
        .map(|definitions| {
            definitions
                .styles
                .iter()
                .map(|style| (style.style_id.clone(), style.clone()))
                .collect()
        })
        .unwrap_or_default();
    let doc_defaults = styles
        .as_ref()
        .and_then(|definitions| definitions.doc_defaults.as_ref());
    let numbering = parse_numbering(
        find_part(parts, "word/numbering.xml").map(|(_, bytes)| bytes),
        "word/numbering.xml",
        &mut budget,
    )?;
    let font_table = parse_font_table(
        find_part(parts, "word/fontTable.xml").map(|(_, bytes)| bytes),
        "word/fontTable.xml",
        &mut budget,
    )?;
    let relationships = match find_part(parts, &document_relationships_path) {
        Some((path, xml)) => parse_relationships(xml, path, &mut budget)?,
        None => RelationshipMap::new(),
    };
    let (media, media_warnings) = match media_table {
        Some(table) => (table.media_map(), table.warnings().to_vec()),
        None => build_media_map_with_warnings(parts),
    };
    let all_xml: IndexMap<_, _> = parts
        .iter()
        .filter(|(path, _)| {
            let lower = path.to_ascii_lowercase();
            lower.ends_with(".xml") || lower.ends_with(".rels")
        })
        .map(|(path, bytes)| (path.clone(), bytes.as_slice()))
        .collect::<IndexMap<String, &[u8]>>();
    let charts = parse_chart_parts(&all_xml, limits);
    let mut smart_art = create_smart_art_context(&all_xml);
    let digest = options
        .determinism_seed
        .clone()
        .unwrap_or_else(|| format!("{:x}", crate::sha256::digest(data)));
    let mut ids = HexIdAllocator::from_sha256(&digest)?;

    let document_part = find_part(parts, &document_path);
    let mut warnings = crate::package_integrity::package_warnings(parts, media_table, limits);
    let mut later_para_ids = Vec::new();
    let (mut body, budget_stopped) = match document_part {
        Some((path, xml)) => {
            let mut legacy_partial = None;
            let prefix = if let Some(blocks) = body_blocks.filter(|_| prefix_preview) {
                let mut scanned_budget = budget.clone();
                match crate::document::streaming_body_cut_with_limit(
                    xml,
                    &mut scanned_budget,
                    body_blocks.filter(|_| paragraph_budget.is_some()),
                ) {
                    Ok(cut) => {
                        if cut.refused {
                            validate_main_root(
                                cut.root_name.as_deref().unwrap_or_default(),
                                cut.root_namespace.as_deref(),
                                path,
                            )?;
                            return Ok((None, depth));
                        }
                        legacy_partial = paragraph_budget.map(|_| cut.partial);
                        let keep = blocks.saturating_mul(2).max(blocks.saturating_add(64));
                        crate::document::body_prefix(xml, keep)
                            .map(|xml| (xml, keep, scanned_budget))
                    }
                    _ => None,
                }
            } else {
                None
            };
            let (parsed, prefix_keep) = if let Some((prefix, keep, scanned_budget)) = prefix {
                let parsed = parse_xml(&prefix, path, &mut budget)?;
                budget = scanned_budget;
                (parsed, Some(keep))
            } else {
                (parse_xml(xml, path, &mut budget)?, None)
            };
            match parsed.root() {
                Some(root) => {
                    let namespace = match root.namespace_prefix() {
                        Some(prefix) => root.attributes.get(&format!("xmlns:{prefix}")),
                        None => root.attributes.get("xmlns"),
                    }
                    .map(String::as_str);
                    validate_main_root(&root.name, namespace, path)?;
                    if body_blocks.is_some() && crate::document::refuses_a_body_cut(root) {
                        return Ok((None, depth));
                    }
                    budget.connector_story(path, None);
                    let mut parser = StoryParser {
                        relationships: Some(&relationships),
                        theme: Some(&theme),
                        styles: Some(&style_map),
                        doc_defaults,
                        numbering: Some(&numbering),
                        media: &media,
                        charts: &charts,
                        smart_art: &mut smart_art,
                        budget: &mut budget,
                        ids: &mut ids,
                        part: path,
                    };
                    if let Some((blocks, size)) = leading.take() {
                        let (body, later) = crate::document::parse_leading_document_body(
                            root,
                            &mut parser,
                            blocks,
                            size,
                        )?;
                        if let Some(later) = later {
                            *leading = Some((later.leading, later.body_size));
                            later_para_ids = later.para_ids;
                        }
                        (body, false)
                    } else if let Some(keep) = prefix_keep {
                        let kept_children = root.child("w", "body").map_or(0, |body| {
                            body.child_elements()
                                .take(keep)
                                .map(|child| {
                                    if matches!(child.local_name(), "customXml" | "smartTag") {
                                        crate::block::transparent_children(child, false).len()
                                    } else {
                                        1
                                    }
                                })
                                .sum::<usize>()
                        });
                        let (body, read, budget_stopped) =
                            crate::document::parse_document_body_compact_with_read(
                                root,
                                &mut parser,
                                body_blocks,
                                kept_children,
                                paragraph_budget,
                                legacy_partial,
                            )?;
                        if read >= kept_children {
                            return parse_s9_package_impl(
                                parts,
                                data,
                                options,
                                limits,
                                body_blocks,
                                media_table,
                                false,
                                paragraph_budget,
                                capture_connectors,
                                leading,
                            );
                        }
                        (body, budget_stopped)
                    } else {
                        parse_document_body_compact(
                            root,
                            &mut parser,
                            body_blocks,
                            paragraph_budget,
                            legacy_partial,
                        )?
                    }
                }
                None => {
                    return Err(ParseError::Container(format!(
                        "not a Word document: main document root is missing in {path}"
                    )));
                }
            }
        }
        None => {
            return Err(ParseError::Container(format!(
                "not a Word document: main document part is missing: {document_path}"
            )));
        }
    };
    budget.connector_story = None;

    let (mut headers, mut footers) = if options.parse_headers_footers {
        let (headers, footers) = parse_related_header_footers(
            parts,
            &relationships,
            Some(&theme),
            Some(&style_map),
            doc_defaults,
            Some(&numbering),
            &media,
            &charts,
            &mut smart_art,
            &mut budget,
            &mut ids,
        )?;
        (Some(headers), Some(footers))
    } else {
        (None, None)
    };

    let (mut footnotes, mut endnotes, mut footnote_separators, mut endnote_separators) =
        if options.parse_notes {
            let all_footnotes = parse_note_part(
                parts,
                "word/footnotes.xml",
                true,
                &relationships,
                Some(&theme),
                Some(&style_map),
                doc_defaults,
                Some(&numbering),
                &media,
                &charts,
                &mut smart_art,
                &mut budget,
                &mut ids,
            )?;
            let all_endnotes = parse_note_part(
                parts,
                "word/endnotes.xml",
                false,
                &relationships,
                Some(&theme),
                Some(&style_map),
                doc_defaults,
                Some(&numbering),
                &media,
                &charts,
                &mut smart_art,
                &mut budget,
                &mut ids,
            )?;
            let (footnotes, footnote_separators) = partition_notes(all_footnotes);
            let (endnotes, endnote_separators) = partition_notes(all_endnotes);
            (
                Some(footnotes),
                Some(endnotes),
                Some(footnote_separators),
                Some(endnote_separators),
            )
        } else {
            (None, None, None, None)
        };

    let comments = parse_comment_part(
        parts,
        &relationships,
        Some(&theme),
        Some(&style_map),
        doc_defaults,
        &media,
        &charts,
        &mut smart_art,
        &mut budget,
        &mut ids,
    )?;
    let comment_ids: Vec<_> = comments.iter().map(|comment| comment.id).collect();
    if !comments.is_empty() {
        body.comments = Some(comments);
    }

    remove_orphan_comment_ranges(&mut body.content, &comment_ids);
    if let Some(sections) = &mut body.sections {
        for section in sections {
            remove_orphan_comment_ranges(&mut section.content, &comment_ids);
        }
    }
    for story in headers
        .iter_mut()
        .flat_map(IndexMap::values_mut)
        .chain(footers.iter_mut().flat_map(IndexMap::values_mut))
    {
        remove_orphan_comment_ranges(&mut story.content, &comment_ids);
    }
    for note in footnotes
        .iter_mut()
        .flat_map(|notes| notes.iter_mut())
        .chain(endnotes.iter_mut().flat_map(|notes| notes.iter_mut()))
        .chain(
            footnote_separators
                .iter_mut()
                .flat_map(|notes| notes.iter_mut()),
        )
        .chain(
            endnote_separators
                .iter_mut()
                .flat_map(|notes| notes.iter_mut()),
        )
    {
        remove_orphan_comment_ranges(&mut note.content, &comment_ids);
    }

    let repeated_para_ids = dedupe_package_paragraph_ids(
        &mut body,
        &later_para_ids,
        headers.as_mut(),
        footers.as_mut(),
        footnotes.as_mut(),
        endnotes.as_mut(),
        footnote_separators.as_mut(),
        endnote_separators.as_mut(),
    );
    if repeated_para_ids > 0 {
        warnings.push(format!(
            "BetterOffice found {repeated_para_ids} paragraphs sharing a `w14:paraId` on open. A host addressing paragraphs by that raw Word ID should not assume it is unique; prefer a session anchor with `resolveParagraphAnchor()` or call `persistParagraphIds()` to repair the duplicates."
        ));
    }

    let template_variables = options
        .detect_variables
        .then(|| extract_all_template_variables(&body.content));
    warnings.extend(media_warnings);
    warnings.extend(smart_art.warnings);
    warnings.extend(budget.take_unmodeled_inline_warnings());
    let warnings = (!warnings.is_empty()).then_some(warnings);

    let mut document = S9DocumentWire {
        package: S9PackageWire {
            document: body.into(),
            styles,
            theme,
            numbering: numbering.definitions,
            settings,
            font_table,
            header_entries: headers.map(|stories| stories.into_iter().collect()),
            footer_entries: footers.map(|stories| stories.into_iter().collect()),
            footnotes,
            endnotes,
            footnote_separators,
            endnote_separators,
            relationship_entries: relationships.into_iter().collect(),
            media_entries: match media_table {
                Some(_) => Vec::new(),
                None => media.into_iter().collect(),
            },
            chart_entries: charts.into_iter().collect(),
        },
        template_variables,
        warnings,
    };
    if let Some(error) = budget.media_read_error() {
        return Err(ParseError::Container(error));
    }
    if let Some(table) = media_table {
        resolve_host_media(&mut document.package, table)?;
    }

    let (canonical_base64, canonical_sha256) = if options.include_canonical {
        let canonical = canonical_document(&document, data)?;
        let canonical_bytes = to_canonical_bytes(&canonical)
            .map_err(|error| ParseError::Canonical(error.to_string()))?;
        let sha = canonical_sha256(&canonical)
            .map_err(|error| ParseError::Canonical(error.to_string()))?;
        (
            Some(base64::engine::general_purpose::STANDARD.encode(canonical_bytes)),
            Some(sha),
        )
    } else {
        (None, None)
    };
    let embedded_font_parts = parts
        .iter()
        .filter(|(path, _)| path.to_ascii_lowercase().starts_with("word/fonts/"))
        .map(|(path, bytes)| BinaryPartWire {
            path: path.clone(),
            base64: base64::engine::general_purpose::STANDARD.encode(bytes),
        })
        .collect();
    let font_table_relationships_xml = find_part(parts, "word/_rels/fontTable.xml.rels")
        .filter(|(_, xml)| is_valid_utf8_xml_text(xml))
        .map(|(_, xml)| String::from_utf8_lossy(xml).into_owned());

    let connectors = budget
        .preview_connectors
        .map(|sources| {
            sources
                .lock()
                .map(|mut sources| std::mem::take(&mut *sources))
                .map_err(|_| ParseError::Container("preview connectors unavailable".into()))
        })
        .transpose()?
        .unwrap_or_default();
    Ok((
        Some((
            S9WireEnvelope {
                wire_version: 1,
                document,
                embedded_font_parts,
                font_table_relationships_xml,
                canonical_base64,
                canonical_sha256,
            },
            budget_stopped,
            connectors,
        )),
        depth,
    ))
}

/// Flags every paragraph whose ID repeats one earlier in the package,
/// comparing values numerically; each keeps its authored ID.
fn dedupe_package_paragraph_ids(
    body: &mut DocumentBody,
    later: &[u32],
    headers: Option<&mut IndexMap<String, HeaderFooter>>,
    footers: Option<&mut IndexMap<String, HeaderFooter>>,
    footnotes: Option<&mut Vec<Note>>,
    endnotes: Option<&mut Vec<Note>>,
    footnote_separators: Option<&mut Vec<Note>>,
    endnote_separators: Option<&mut Vec<Note>>,
) -> usize {
    let mut seen = HashSet::new();
    let mut repeated = dedupe_blocks(&mut body.content, &mut seen);
    repeated += later.iter().filter(|id| !seen.insert(**id)).count();
    for story in headers.into_iter().flat_map(IndexMap::values_mut) {
        repeated += dedupe_blocks(&mut story.content, &mut seen);
    }
    for story in footers.into_iter().flat_map(IndexMap::values_mut) {
        repeated += dedupe_blocks(&mut story.content, &mut seen);
    }
    for note in footnotes
        .into_iter()
        .flat_map(|notes| notes.iter_mut())
        .chain(endnotes.into_iter().flat_map(|notes| notes.iter_mut()))
        .chain(
            footnote_separators
                .into_iter()
                .flat_map(|notes| notes.iter_mut()),
        )
        .chain(
            endnote_separators
                .into_iter()
                .flat_map(|notes| notes.iter_mut()),
        )
    {
        repeated += dedupe_blocks(&mut note.content, &mut seen);
    }
    repeated
}

fn dedupe_blocks(blocks: &mut [BlockContent], seen: &mut HashSet<u32>) -> usize {
    let mut repeated = 0;
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) => {
                repeated += dedupe_paragraph(Arc::make_mut(paragraph), seen);
            }
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        repeated += dedupe_blocks(&mut cell.content, seen);
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => {
                repeated += dedupe_blocks(&mut Arc::make_mut(sdt).content, seen);
            }
            BlockContent::RawXml(_) => {}
        }
    }
    repeated
}

fn dedupe_paragraph(paragraph: &mut Paragraph, seen: &mut HashSet<u32>) -> usize {
    if let Some(id) = paragraph.para_id.as_deref().and_then(parse_paragraph_id)
        && !seen.insert(id)
    {
        paragraph.repeated_para_id = Some(true);
        return 1;
    }
    0
}

fn canonical_document(
    document: &S9DocumentWire,
    original: &[u8],
) -> Result<CanonicalValue, ParseError> {
    let package = &document.package;
    let mut package_entries = vec![
        (
            "document".to_owned(),
            canonical_document_body(&package.document)?,
        ),
        serializable_entry("theme", &package.theme)?,
        serializable_entry("numbering", &package.numbering)?,
        serializable_entry("settings", &package.settings)?,
        serializable_entry("fontTable", &package.font_table)?,
        (
            "relationships".to_owned(),
            ordered_map(&package.relationship_entries)?,
        ),
        ("media".to_owned(), canonical_media(&package.media_entries)?),
        ("charts".to_owned(), ordered_map(&package.chart_entries)?),
    ];
    if let Some(styles) = &package.styles {
        package_entries.push(serializable_entry("styles", styles)?);
    }
    for (name, stories) in [
        ("headers", package.header_entries.as_ref()),
        ("footers", package.footer_entries.as_ref()),
    ] {
        if let Some(stories) = stories {
            package_entries.push((name.to_owned(), ordered_map(stories)?));
        }
    }
    for (name, notes) in [
        ("footnotes", package.footnotes.as_ref()),
        ("endnotes", package.endnotes.as_ref()),
        ("footnoteSeparators", package.footnote_separators.as_ref()),
        ("endnoteSeparators", package.endnote_separators.as_ref()),
    ] {
        if let Some(notes) = notes {
            package_entries.push(serializable_entry(name, notes)?);
        }
    }

    let mut document_entries = vec![
        (
            "package".to_owned(),
            CanonicalValue::Object(package_entries),
        ),
        (
            "originalBuffer".to_owned(),
            CanonicalValue::Binary(original.to_vec()),
        ),
    ];
    if let Some(variables) = &document.template_variables {
        document_entries.push(serializable_entry("templateVariables", variables)?);
    }
    if let Some(warnings) = &document.warnings {
        document_entries.push(serializable_entry("warnings", warnings)?);
    }
    Ok(CanonicalValue::Object(document_entries))
}

fn canonical_document_body(body: &S9DocumentBodyWire) -> Result<CanonicalValue, ParseError> {
    let mut entries = vec![serializable_entry("content", &body.content)?];
    if let Some(sections) = &body.sections {
        let sections = sections
            .iter()
            .map(|section| {
                if section.content_start > section.content_end
                    || section.content_end > body.content.len()
                {
                    return Err(ParseError::Canonical(
                        "S9 section content range is invalid".to_owned(),
                    ));
                }
                let mut section_entries = vec![
                    serializable_entry("properties", &section.properties)?,
                    serializable_entry(
                        "content",
                        &body.content[section.content_start..section.content_end],
                    )?,
                ];
                if let Some(id) = &section.id {
                    section_entries.push(serializable_entry("id", id)?);
                }
                Ok(CanonicalValue::Object(section_entries))
            })
            .collect::<Result<Vec<_>, ParseError>>()?;
        entries.push(("sections".to_owned(), CanonicalValue::Array(sections)));
    }
    if let Some(properties) = &body.final_section_properties {
        entries.push(serializable_entry("finalSectionProperties", properties)?);
    }
    if let Some(comments) = &body.comments {
        entries.push(serializable_entry("comments", comments)?);
    }
    Ok(CanonicalValue::Object(entries))
}

fn serializable_entry<T: Serialize + ?Sized>(
    name: &str,
    value: &T,
) -> Result<(String, CanonicalValue), ParseError> {
    Ok((
        name.to_owned(),
        from_serializable(value).map_err(|error| ParseError::Canonical(error.to_string()))?,
    ))
}

fn ordered_map<T: Serialize>(entries: &[(String, T)]) -> Result<CanonicalValue, ParseError> {
    entries
        .iter()
        .map(|(key, value)| {
            Ok((
                key.clone(),
                from_serializable(value)
                    .map_err(|error| ParseError::Canonical(error.to_string()))?,
            ))
        })
        .collect::<Result<Vec<_>, ParseError>>()
        .map(CanonicalValue::OrderedMap)
}

/// Gives the watermarks of a package parsed against `table` the `data:` URLs
/// their tokens stand for, since they reach the host as parsed.
fn resolve_host_media(package: &mut S9PackageWire, table: &MediaTable) -> Result<(), ParseError> {
    for (_, story) in package
        .header_entries
        .iter_mut()
        .chain(package.footer_entries.iter_mut())
        .flatten()
    {
        if let Some(crate::vml::Watermark::Picture {
            data_url: Some(data_url),
            ..
        }) = story.watermark.as_mut()
            && let Some(index) =
                crate::media::media_token_index(data_url).filter(|index| *index < table.len())
        {
            *data_url = table.data_url(index).map_err(ParseError::Container)?;
        }
    }
    Ok(())
}

fn canonical_media(entries: &[(String, Arc<MediaFile>)]) -> Result<CanonicalValue, ParseError> {
    entries
        .iter()
        .map(|(key, file)| {
            let data = base64::engine::general_purpose::STANDARD
                .decode(&file.base64)
                .map_err(|error| ParseError::Canonical(error.to_string()))?;
            let mut values = vec![
                ("path".to_owned(), CanonicalValue::String(file.path.clone())),
                (
                    "mimeType".to_owned(),
                    CanonicalValue::String(file.mime_type.clone()),
                ),
                ("data".to_owned(), CanonicalValue::Binary(data)),
                (
                    "dataUrl".to_owned(),
                    CanonicalValue::String(file.data_url.clone()),
                ),
            ];
            if let Some(filename) = &file.filename {
                values.push((
                    "filename".to_owned(),
                    CanonicalValue::String(filename.clone()),
                ));
            }
            Ok((key.clone(), CanonicalValue::Object(values)))
        })
        .collect::<Result<Vec<_>, ParseError>>()
        .map(CanonicalValue::OrderedMap)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn paragraph_defaults_require_an_absent_styles_part() {
        use crate::relationships::relationship_types::{OFFICE_DOCUMENT, STYLES};
        use crate::xml::namespaces::{CT, PR, W};

        let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        let strict_rel = "http://purl.oclc.org/ooxml/officeDocument/relationships/styles";
        let mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
        let word = StyleDefinitions {
            doc_defaults: Some(DocDefaults {
                p_pr: Some(word_paragraph_defaults()),
                r_pr: None,
            }),
            ..Default::default()
        };
        let mut absent = word.clone();
        absent.doc_defaults.as_mut().unwrap().r_pr = Some(Default::default());
        let empty = StyleDefinitions::default();
        let inherited = Ok(Some(&absent));
        let present = Ok(Some(&word));
        let unchanged = Ok(Some(&empty));
        let none = Ok(None);
        let part = |name: &str, xml: &[u8]| (name.to_owned(), xml.to_vec());
        let styles = |xml: &[u8]| part("word/styles.xml", xml);
        let bare = format!("<w:styles xmlns:w='{W}'/>");
        let strict_styles = format!("<w:styles xmlns:w='{strict}'/>");
        let link =
            |target: &str| format!("<Relationship Id='s' Type='{STYLES}' Target='{target}'/>");
        let dangling = link("alt.xml");
        let external = format!(
            "<Relationship Id='s' Type='{strict_rel}' Target='elsewhere' TargetMode='External'/>"
        );
        let query = "<Relationship Id='h' Type='link' Target='x?a=1&b=2' TargetMode='External'/>";
        let glossary = "word/glossary/styles.xml";
        let override_only = format!("<Override PartName='/word/styles.xml' ContentType='{mime}'/>");
        let default_only = format!("<Default Extension='other' ContentType='{mime}'/>");
        let parameter =
            format!("<Override PartName='/word/alt.xml' ContentType='{mime}; charset=utf-8'/>");
        let glossary_type = format!("<Override PartName='/{glossary}' ContentType='{mime}'/>");
        let wrong = "<Override PartName='/word/styles.xml' ContentType='text/xml'/>";
        let alt = Some(part("word/alt.xml", bare.as_bytes()));
        let other_case = Some(part("WORD/Styles.XML", b"<styles/>"));
        let glossary_part = Some(part(glossary, bare.as_bytes()));
        let linked = Some(styles(bare.as_bytes()));
        let strict_part = Some(styles(strict_styles.as_bytes()));
        let malformed = Some(styles(b"<w:styles>"));
        let plain = || Some(styles(b"<styles/>"));
        for (case, rel, declaration, extra, expected) in [
            ("absent", "", "", None, inherited),
            ("no relationships", "", "", None, inherited),
            ("strict document", "", "", None, inherited),
            ("relocated document", "", "", None, inherited),
            ("stray ampersand", query, "", None, inherited),
            ("relocated dangling", &dangling, "", None, none),
            ("dangling", &dangling, "", None, none),
            ("strict dangling", &external, "", None, none),
            ("empty target", &link(""), "", None, none),
            ("override", "", &override_only, None, none),
            ("default", "", &default_only, None, none),
            ("other case", "", "", other_case, unchanged),
            ("unlinked", "", "", plain(), unchanged),
            ("type parameter", "", &parameter, alt.clone(), none),
            ("other path", &dangling, "", alt, present),
            ("wrong type", "", wrong, plain(), unchanged),
            ("glossary", "", &glossary_type, glossary_part, none),
            ("zero bytes", "", "", Some(styles(b"")), none),
            ("empty styles", &link("styles.xml"), "", linked, present),
            ("strict styles", "", "", strict_part, unchanged),
            ("malformed styles", "", "", malformed, Err(())),
            ("bad utf8", "", "", Some(styles(&[0xff])), unchanged),
            ("malformed relationships", "<bad>", "", None, Err(())),
            ("empty relationships", "", "", None, none),
            ("malformed types", "", "<bad>", None, none),
            ("missing types", "", "", None, none),
        ] {
            let main = if case.starts_with("relocated") {
                "other/main.xml"
            } else {
                "word/document.xml"
            };
            let ns = if case == "strict document" { strict } else { W };
            let document =
                format!("<w:document xmlns:w='{ns}'><w:body><w:p/></w:body></w:document>");
            let root = format!(
                "<Relationships xmlns='{PR}'><Relationship Id='d' Type='{OFFICE_DOCUMENT}' Target='{main}'/></Relationships>"
            );
            let mut parts = vec![
                part("_rels/.rels", root.as_bytes()),
                part(main, document.as_bytes()),
            ];
            parts.extend(extra);
            if case != "no relationships" {
                let path = crate::relationships::relationship_part_path(main);
                let mut xml = format!("<Relationships xmlns='{PR}'>{rel}</Relationships>");
                if case == "empty relationships" {
                    xml.clear();
                }
                parts.push((path, xml.into_bytes()));
            }
            if case != "missing types" {
                let xml = format!(
                    "<Types xmlns='{CT}'><Override PartName='/{main}' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/>{declaration}</Types>"
                );
                parts.push(part("[Content_Types].xml", xml.as_bytes()));
            }
            let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
            let parsed = parse_docx_s9_wire(&bytes, S9ParseOptions::default());
            let actual = parsed
                .as_ref()
                .map(|wire| wire.document.package.styles.as_ref())
                .map_err(|_| ());
            assert_eq!(actual, expected, "{case}");
        }
    }

    #[test]
    fn connector_canonical_output_keeps_the_released_path() {
        use crate::drawingml::GeometryPathCommand::{Line, Move};
        use crate::inline::{InlineNode, RunContent};
        use crate::paragraph::ParagraphContent;

        let bytes = ooxml_opc::rezip_parts(&[(
            "word/document.xml".to_owned(),
            br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
              <w:body><w:p><w:r><w:drawing><wp:inline>
                <wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Connector"/>
                <a:graphic><a:graphicData><wps:wsp><wps:spPr>
                  <a:xfrm><a:ext cx="914400" cy="457200"/></a:xfrm>
                  <a:prstGeom prst="bentConnector4"><a:avLst>
                    <a:gd name="adj1" fmla="val 150000"/><a:gd name="adj2" fmla="val -25000"/>
                  </a:avLst></a:prstGeom>
                </wps:spPr></wps:wsp></a:graphicData></a:graphic>
              </wp:inline></w:drawing></w:r></w:p></w:body>
            </w:document>"#
                .to_vec(),
        )])
        .unwrap();
        let parsed = parse_docx_s9_wire(
            &bytes,
            S9ParseOptions {
                include_canonical: true,
                ..Default::default()
            },
        )
        .unwrap();
        let mut released = parsed.document;
        let BlockContent::Paragraph(paragraph) = &mut released.package.document.content[0] else {
            panic!("paragraph");
        };
        let paragraph = Arc::make_mut(paragraph);
        let ParagraphContent::Inline(InlineNode::Run(run)) = &mut paragraph.content[0] else {
            panic!("run");
        };
        let RunContent::Shape { shape, .. } = &mut run.content[0] else {
            panic!("shape");
        };
        let previous_path = shape.geometry_path.replace(vec![
            Move { x: 0.0, y: 0.0 },
            Line { x: 1.0, y: 0.0 },
            Line { x: 0.25, y: 0.5 },
            Line { x: 0.75, y: 0.5 },
            Line { x: 1.0, y: 1.0 },
        ]);
        let released_path = shape.geometry_path.clone();
        let canonical = canonical_document(&released, &bytes).unwrap();
        let expected_bytes = to_canonical_bytes(&canonical).unwrap();
        let actual_bytes = base64::engine::general_purpose::STANDARD
            .decode(parsed.canonical_base64.unwrap())
            .unwrap();
        assert!(actual_bytes == expected_bytes, "released canonical bytes");
        assert_eq!(
            parsed.canonical_sha256.unwrap(),
            canonical_sha256(&canonical).unwrap()
        );
        assert_eq!(previous_path, released_path);
    }

    #[test]
    fn full_wire_applies_options_and_package_wide_paragraph_ids() {
        let parts = vec![
            (
                "word/document.xml".to_owned(),
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="00000001"><w:r><w:t>{name}</w:t></w:r></w:p><w:p w14:paraId="00000001"/></w:body></w:document>"#.to_vec(),
            ),
            (
                "word/header1.xml".to_owned(),
                br#"<w:hdr xmlns:w="w"><w:p/></w:hdr>"#.to_vec(),
            ),
        ];
        let package = ooxml_opc::rezip_parts(&parts).unwrap();
        let parsed = parse_docx_s9_wire(
            &package,
            S9ParseOptions {
                parse_headers_footers: false,
                parse_notes: false,
                detect_variables: true,
                determinism_seed: None,
                include_canonical: true,
                source_ordinals: false,
            },
        )
        .unwrap();
        assert!(parsed.document.package.header_entries.is_none());
        assert!(parsed.document.package.footnotes.is_none());
        assert_eq!(
            parsed.document.template_variables.as_deref(),
            Some(["name".to_owned()].as_slice())
        );
        let BlockContent::Paragraph(first) = &parsed.document.package.document.content[0] else {
            panic!("paragraph")
        };
        let BlockContent::Paragraph(second) = &parsed.document.package.document.content[1] else {
            panic!("paragraph")
        };
        assert_eq!(first.para_id.as_deref(), Some("00000001"));
        assert_eq!(second.para_id.as_deref(), Some("00000001"));
        assert_eq!(
            (first.repeated_para_id, second.repeated_para_id),
            (None, Some(true))
        );
        assert_eq!(parsed.canonical_sha256.as_deref().unwrap().len(), 64);
    }

    #[test]
    fn text_bearing_unmodeled_inline_elements_warn_once_per_document() {
        let parts = vec![
            (
                "[Content_Types].xml".to_owned(),
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "word/document.xml".to_owned(),
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>a</w:t></w:r><w:zzz><w:r><w:t>x</w:t></w:r></w:zzz></w:p><w:p><w:zzz><w:r><w:t>y</w:t></w:r></w:zzz><w:yyy/></w:p></w:body></w:document>"#.to_vec(),
            ),
        ];
        let package = ooxml_opc::rezip_parts(&parts).unwrap();
        let parsed = parse_docx_s9_wire(&package, S9ParseOptions::default()).unwrap();
        let warnings = parsed.document.warnings.unwrap_or_default();
        let unmodeled: Vec<_> = warnings
            .iter()
            .filter(|warning| warning.contains("DOCX_UNMODELED_INLINE"))
            .collect();
        assert_eq!(unmodeled.len(), 1, "{warnings:?}");
        assert!(unmodeled[0].contains("w:zzz"), "{warnings:?}");
        assert!(!unmodeled[0].contains("w:yyy"), "{warnings:?}");
    }

    #[test]
    fn unmodeled_inline_warnings_name_only_the_elements_the_model_keeps() {
        let parts = vec![
            (
                "[Content_Types].xml".to_owned(),
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "word/document.xml".to_owned(),
                br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>a</w:t></w:r><w:zzz><w:r><w:t>x</w:t></w:r></w:zzz><w:ins w:id="1" w:author="Ann"><w:yyy><w:r><w:t>yy</w:t></w:r></w:yyy></w:ins><w:del w:id="2" w:author="Ann"><w:xxx><w:r><w:delText>xx</w:delText></w:r></w:xxx></w:del><w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent><w:vvv><w:r><w:t>vv</w:t></w:r></w:vvv></w:sdtContent></w:sdt><w:fldSimple w:instr=" SUBJECT "><w:uuu><w:r><w:t>uu</w:t></w:r></w:uuu></w:fldSimple><w:hyperlink w:anchor="target"><w:ttt><w:r><w:t>t</w:t></w:r></w:ttt></w:hyperlink></w:p></w:body></w:document>"#.to_vec(),
            ),
        ];
        let package = ooxml_opc::rezip_parts(&parts).unwrap();
        let parsed = parse_docx_s9_wire(&package, S9ParseOptions::default()).unwrap();
        let warnings = parsed.document.warnings.unwrap_or_default();
        let unmodeled: Vec<_> = warnings
            .iter()
            .filter(|warning| warning.contains("DOCX_UNMODELED_INLINE"))
            .map(String::as_str)
            .collect();
        assert_eq!(
            unmodeled,
            [
                "DOCX_UNMODELED_INLINE w:zzz chars=1",
                "DOCX_UNMODELED_INLINE w:ttt chars=1"
            ],
            "{warnings:?}"
        );
    }
}
