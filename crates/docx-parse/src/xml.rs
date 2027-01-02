//! Bounded, resolver-free OOXML event/tree core.

use std::cell::Cell;
use std::sync::{Arc, Mutex};

use indexmap::IndexMap;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use thiserror::Error;

/// Maximum block and inline nesting depth.
pub const MAX_NESTING_DEPTH: usize = crate::nesting::MAX_NESTING_DEPTH;

const MAX_GROUP_TEXT_BOX_BYTES: usize = 16 * 1024 * 1024;
const MAX_GROUP_TEXT_BOX_NESTING: usize = 4;
/// The bytes of `w:dir`/`w:bdo` data a document may copy onto the children inside them.
pub(crate) const MAX_DIRECTION_SCOPE_BYTES: usize = 64 * 1024 * 1024;

/// OOXML namespace URIs.
pub mod namespaces {
    pub const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    pub const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    pub const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    pub const WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    pub const WP14: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
    pub const WPS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    pub const WPC: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
    pub const WPG: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    pub const PIC: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    pub const M: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    pub const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    pub const V: &str = "urn:schemas-microsoft-com:vml";
    pub const O: &str = "urn:schemas-microsoft-com:office:office";
    pub const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
    pub const W15: &str = "http://schemas.microsoft.com/office/word/2012/wordml";
    pub const CT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
    pub const PR: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
}

/// Conservative defaults for the XML/relationship foundation.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ParseLimits {
    pub max_xml_bytes: usize,
    pub max_xml_events: usize,
    pub max_xml_text_bytes: usize,
    pub max_xml_depth: usize,
    pub max_attributes_per_element: usize,
    pub max_attribute_bytes: usize,
    pub max_relationships: usize,
    pub max_leaf_values: usize,
    pub max_blocks: usize,
    pub max_paragraphs: usize,
    pub max_tables: usize,
    pub max_table_rows: usize,
    pub max_table_cells: usize,
    pub max_notes: usize,
    pub max_comments: usize,
    pub max_nesting_depth: usize,
}

impl Default for ParseLimits {
    fn default() -> Self {
        Self {
            max_xml_bytes: 128 * 1024 * 1024,
            max_xml_events: 4_000_000,
            max_xml_text_bytes: 128 * 1024 * 1024,
            max_xml_depth: crate::nesting::MAX_XML_DEPTH,
            max_attributes_per_element: 1024,
            max_attribute_bytes: 4 * 1024 * 1024,
            max_relationships: 250_000,
            max_leaf_values: 1_000_000,
            max_blocks: 500_000,
            max_paragraphs: 500_000,
            max_tables: 100_000,
            max_table_rows: 500_000,
            max_table_cells: 2_000_000,
            max_notes: 100_000,
            max_comments: 100_000,
            max_nesting_depth: MAX_NESTING_DEPTH,
        }
    }
}

thread_local! {
    static FIELDS_IN_CHANGES: Cell<bool> = const { Cell::new(false) };
}

/// Sets whether packages this thread reads from now on keep the links and fields inside their
/// tracked changes, and returns what was set before.
///
/// Off, they are left out, as earlier versions leave them out: a shared document can be open in
/// both, and the one that saves takes what it does not find there for deleted. Only a document
/// that nobody else can hold may turn it on, for its opening and for every later reading of its
/// source; its state may not be handed on either, since the two save different files.
#[doc(hidden)]
pub fn read_fields_in_changes(enabled: bool) -> bool {
    FIELDS_IN_CHANGES.replace(enabled)
}

/// What [`read_fields_in_changes`] set.
#[doc(hidden)]
pub fn reads_fields_in_changes() -> bool {
    FIELDS_IN_CHANGES.get()
}

/// Runs `read` under [`read_fields_in_changes`] and sets it back after.
#[doc(hidden)]
pub fn with_fields_in_changes<R>(enabled: bool, read: impl FnOnce() -> R) -> R {
    struct Restore(bool);
    impl Drop for Restore {
        fn drop(&mut self) {
            read_fields_in_changes(self.0);
        }
    }
    let _restore = Restore(read_fields_in_changes(enabled));
    read()
}

/// One package-wide budget shared across every XML part.
#[derive(Clone, Debug)]
pub struct ParseBudget<'a> {
    limits: &'a ParseLimits,
    fields_in_changes: bool,
    xml_bytes: usize,
    xml_events: usize,
    xml_text_bytes: usize,
    relationships: usize,
    leaf_values: usize,
    blocks: usize,
    paragraphs: usize,
    tables: usize,
    table_rows: usize,
    table_cells: usize,
    notes: usize,
    comments: usize,
    source_ordinals: bool,
    media: Option<&'a crate::media::MediaTable>,
    media_error: Option<String>,
    group_text_box_bytes: usize,
    group_text_box_depth: usize,
    paragraph_runs: Vec<Option<usize>>,
    direction_scopes: u32,
    direction_scope_bytes: std::cell::Cell<usize>,
    unmodeled_inline: Vec<(String, usize)>,
    pub(crate) preview_connectors: Option<Arc<Mutex<crate::s9::PreviewConnectorSources>>>,
    pub(crate) connector_story: Option<(String, Option<String>)>,
}

impl<'a> ParseBudget<'a> {
    pub fn new(limits: &'a ParseLimits) -> Self {
        Self {
            limits,
            fields_in_changes: reads_fields_in_changes(),
            xml_bytes: 0,
            xml_events: 0,
            xml_text_bytes: 0,
            relationships: 0,
            leaf_values: 0,
            blocks: 0,
            paragraphs: 0,
            tables: 0,
            table_rows: 0,
            table_cells: 0,
            notes: 0,
            comments: 0,
            source_ordinals: false,
            media: None,
            media_error: None,
            group_text_box_bytes: 0,
            group_text_box_depth: 0,
            paragraph_runs: Vec::new(),
            direction_scopes: 0,
            direction_scope_bytes: std::cell::Cell::new(0),
            unmodeled_inline: Vec::new(),
            preview_connectors: None,
            connector_story: None,
        }
    }

    pub(crate) fn connector_story(&mut self, part: &str, item: Option<String>) {
        if self.preview_connectors.is_some() {
            self.connector_story = Some((part.trim_start_matches('/').to_owned(), item));
        }
    }

    pub(crate) fn record_connector(
        &mut self,
        baseline: &crate::shape::Shape,
        guides: crate::s9::PreviewConnectorGuides,
    ) {
        if !guides.is_empty()
            && let (Some(sources), Some(story)) = (&self.preview_connectors, &self.connector_story)
        {
            sources
                .lock()
                .unwrap()
                .entry(story.clone())
                .or_default()
                .push((baseline.clone(), guides));
        }
    }

    /// Reads the bytes behind `media:{n}` image sources from `table`.
    pub(crate) fn read_media_from(&mut self, table: &'a crate::media::MediaTable) {
        self.media = Some(table);
    }

    /// The table `media:{n}` image sources name, when parsing with one.
    pub(crate) fn media_table(&self) -> Option<&'a crate::media::MediaTable> {
        self.media
    }

    /// Fails the parse with the first media part that could not be read.
    pub(crate) fn fail_media_read(&mut self, error: String) {
        self.media_error.get_or_insert(error);
    }

    pub(crate) fn media_read_error(&mut self) -> Option<String> {
        self.media_error.take()
    }

    /// Records each parsed paragraph's `w:p` occurrence in its part; see
    /// [`XmlElement::paragraph_ordinal`].
    pub fn record_source_ordinals(&mut self) {
        self.source_ordinals = true;
    }

    /// Whether the fields inside tracked changes are read; see [`read_fields_in_changes`].
    pub(crate) fn reads_fields_in_changes(&self) -> bool {
        self.fields_in_changes
    }

    pub(crate) fn records_source_ordinals(&self) -> bool {
        self.source_ordinals
    }

    pub(crate) fn charge_xml_bytes(&mut self, amount: usize, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.xml_bytes,
            amount,
            self.limits.max_xml_bytes,
            "xmlBytes",
            part,
        )
    }

    pub(crate) fn limits(&self) -> &ParseLimits {
        self.limits
    }

    pub(crate) fn begin_group_text_box_materialization(&mut self) -> Option<bool> {
        if self.group_text_box_depth >= MAX_GROUP_TEXT_BOX_NESTING {
            return None;
        }
        self.group_text_box_depth += 1;
        Some(self.group_text_box_depth > 1)
    }

    pub(crate) fn end_group_text_box_materialization(&mut self) {
        self.group_text_box_depth = self.group_text_box_depth.saturating_sub(1);
    }

    fn group_text_box_limit(&self) -> usize {
        self.limits.max_xml_bytes.min(MAX_GROUP_TEXT_BOX_BYTES)
    }

    pub(crate) fn group_text_box_budget_spent(&self) -> bool {
        self.group_text_box_bytes >= self.group_text_box_limit()
    }

    pub(crate) fn charge_group_text_box_materialization<T: serde::Serialize + ?Sized>(
        &mut self,
        value: &T,
    ) -> bool {
        let limit = self.group_text_box_limit();
        let mut meter = GroupTextBoxMeter {
            used: self.group_text_box_bytes,
            limit,
        };
        let within = serde_json::to_writer(&mut meter, value).is_ok();
        self.group_text_box_bytes = if within { meter.used } else { limit };
        within
    }

    /// Records, for each `w:r` of the paragraph just parsed, the index of the run it became in
    /// the paragraph content, or `None` when a field absorbed it.
    pub(crate) fn record_paragraph_runs(&mut self, runs: Vec<Option<usize>>) {
        self.paragraph_runs = runs;
    }

    pub(crate) fn take_paragraph_runs(&mut self) -> Vec<Option<usize>> {
        std::mem::take(&mut self.paragraph_runs)
    }

    /// Starts the `w:dir`/`w:bdo` ordinals of a paragraph, returning the enclosing one's.
    pub(crate) fn begin_direction_scopes(&mut self) -> u32 {
        std::mem::take(&mut self.direction_scopes)
    }

    pub(crate) fn end_direction_scopes(&mut self, enclosing: u32) {
        self.direction_scopes = enclosing;
    }

    /// Charge a copy of direction scope data onto one child, before it is made. Every walk of
    /// the document charges this one counter, including walks that only hold a shared borrow.
    pub(crate) fn charge_direction_scope_bytes(
        &self,
        amount: usize,
        part: &str,
    ) -> Result<(), ParseError> {
        let mut used = self.direction_scope_bytes.get();
        charge(
            &mut used,
            amount,
            MAX_DIRECTION_SCOPE_BYTES,
            "directionScopeBytes",
            part,
        )?;
        self.direction_scope_bytes.set(used);
        Ok(())
    }

    pub(crate) fn next_direction_scope(&mut self) -> u32 {
        let id = self.direction_scopes;
        self.direction_scopes = id.saturating_add(1);
        id
    }

    pub(crate) fn record_unmodeled_inline(&mut self, name: &str, chars: usize) {
        match self
            .unmodeled_inline
            .iter_mut()
            .find(|(known, _)| *known == name)
        {
            Some((_, total)) => *total = total.saturating_add(chars),
            None => self.unmodeled_inline.push((name.to_owned(), chars)),
        }
    }

    /// One `DOCX_UNMODELED_INLINE` warning per text-bearing element name kept as raw XML.
    pub(crate) fn take_unmodeled_inline_warnings(&mut self) -> Vec<String> {
        std::mem::take(&mut self.unmodeled_inline)
            .into_iter()
            .map(|(name, chars)| format!("DOCX_UNMODELED_INLINE {name} chars={chars}"))
            .collect()
    }

    /// XML events charged so far.
    pub(crate) fn xml_events(&self) -> usize {
        self.xml_events
    }

    pub(crate) fn charge_event(&mut self, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.xml_events,
            1,
            self.limits.max_xml_events,
            "xmlEvents",
            part,
        )
    }

    pub(crate) fn charge_text(&mut self, amount: usize, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.xml_text_bytes,
            amount,
            self.limits.max_xml_text_bytes,
            "xmlTextBytes",
            part,
        )
    }

    pub(crate) fn charge_relationship(&mut self, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.relationships,
            1,
            self.limits.max_relationships,
            "relationships",
            part,
        )
    }

    pub fn charge_leaf_value(&mut self, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.leaf_values,
            1,
            self.limits.max_leaf_values,
            "leafValues",
            part,
        )
    }

    /// Charge one block before allocating its model node.
    pub fn charge_block(&mut self, part: &str) -> Result<(), ParseError> {
        charge(&mut self.blocks, 1, self.limits.max_blocks, "blocks", part)
    }

    /// Charge one paragraph before parsing its inline subtree.
    pub fn charge_paragraph(&mut self, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.paragraphs,
            1,
            self.limits.max_paragraphs,
            "paragraphs",
            part,
        )
    }

    pub(crate) fn paragraph_count(&self) -> usize {
        self.paragraphs
    }

    /// Charge one table before parsing its grid and rows.
    pub fn charge_table(&mut self, part: &str) -> Result<(), ParseError> {
        charge(&mut self.tables, 1, self.limits.max_tables, "tables", part)
    }

    /// Charge one table row before allocating its model node.
    pub fn charge_table_row(&mut self, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.table_rows,
            1,
            self.limits.max_table_rows,
            "tableRows",
            part,
        )
    }

    /// Charge one table cell before descending into its story.
    pub fn charge_table_cell(&mut self, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.table_cells,
            1,
            self.limits.max_table_cells,
            "tableCells",
            part,
        )
    }

    /// Charge one footnote/endnote before allocating its story model.
    pub fn charge_note(&mut self, part: &str) -> Result<(), ParseError> {
        charge(&mut self.notes, 1, self.limits.max_notes, "notes", part)
    }

    /// Charge one comment before allocating its metadata and story model.
    pub fn charge_comment(&mut self, part: &str) -> Result<(), ParseError> {
        charge(
            &mut self.comments,
            1,
            self.limits.max_comments,
            "comments",
            part,
        )
    }

    /// Check the shared story/container depth before descending.
    pub fn check_nesting_depth(&self, depth: usize, part: &str) -> Result<(), ParseError> {
        if depth
            > self
                .limits
                .max_nesting_depth
                .min(crate::nesting::MAX_NESTING_CEILING)
        {
            return Err(ParseError::ResourceLimit {
                kind: "nestingDepth",
                part: part.to_owned(),
            });
        }
        Ok(())
    }

    pub(crate) fn check_inline_depth(&self, depth: usize, part: &str) -> Result<(), ParseError> {
        let limit = self
            .limits
            .max_nesting_depth
            .min(crate::nesting::MAX_NESTING_CEILING)
            + crate::nesting::MAX_INLINE_WRAPPERS;
        if depth > limit {
            return Err(crate::nesting::limit("nestingDepth", part));
        }
        Ok(())
    }
}

struct GroupTextBoxMeter {
    used: usize,
    limit: usize,
}

impl std::io::Write for GroupTextBoxMeter {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        self.used = self.used.saturating_add(bytes.len());
        if self.used > self.limit {
            return Err(std::io::Error::other(
                "group text box materialization limit",
            ));
        }
        Ok(bytes.len())
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

fn charge(
    used: &mut usize,
    amount: usize,
    limit: usize,
    kind: &'static str,
    part: &str,
) -> Result<(), ParseError> {
    let next = used
        .checked_add(amount)
        .ok_or_else(|| ParseError::ResourceLimit {
            kind,
            part: part.to_owned(),
        })?;
    if next > limit {
        return Err(ParseError::ResourceLimit {
            kind,
            part: part.to_owned(),
        });
    }
    *used = next;
    Ok(())
}

#[derive(Debug, Error, PartialEq, Eq)]
pub enum ParseError {
    #[error("container error: {0}")]
    Container(String),
    #[error("unsafe XML in {part}: {kind}")]
    UnsafeXml { kind: &'static str, part: String },
    #[error("resource limit {kind} exceeded in {part}")]
    ResourceLimit { kind: &'static str, part: String },
    #[error("malformed XML in {part} at byte {offset}: {message}")]
    MalformedXml {
        part: String,
        offset: u64,
        message: String,
    },
    #[error("invalid relationship in {part}: {message}")]
    Relationship { part: String, message: String },
    #[error("canonical encoding failed: {0}")]
    Canonical(String),
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XmlDocument {
    pub roots: Vec<XmlElement>,
}

impl XmlDocument {
    pub fn root(&self) -> Option<&XmlElement> {
        self.roots.first()
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum XmlNode {
    Element(XmlElement),
    Text(String),
    CData(String),
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct XmlElement {
    pub name: String,
    pub attributes: IndexMap<String, String>,
    pub children: Vec<XmlNode>,
    /// For a `w:p` element, its zero-based index among the part's `w:p`
    /// elements in document order.
    pub paragraph_ordinal: Option<u32>,
    /// For a `w:p` element, the name of its attribute that resolves to the
    /// Word 2010 `paraId` under the namespace bindings in scope; see
    /// [`crate::paragraph_identity::word_para_id_name`].
    pub para_id_attribute: Option<String>,
    pub bookmark_xml: Option<String>,
    /// For a block-level bookmark, its source slice plus the namespace
    /// bindings it needs when replayed outside its source ancestors.
    pub bookmark_replay_xml: Option<String>,
    /// Set when the part rebinds a standard prefix.
    pub(crate) matches_local_names: bool,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ParsedColor {
    pub value: Option<String>,
    pub theme_color: Option<String>,
    pub theme_tint: Option<String>,
    pub theme_shade: Option<String>,
}

impl XmlElement {
    pub fn local_name(&self) -> &str {
        local_name(&self.name)
    }

    pub fn namespace_prefix(&self) -> Option<&str> {
        namespace_prefix(&self.name)
    }

    /// Matches namespace:local; other prefixes, or a rebound standard prefix, match by local name.
    pub fn matches_name(&self, namespace: &str, local: &str) -> bool {
        self.local_name() == local
            && (self.matches_local_names
                || self.namespace_prefix().is_none_or(|prefix| {
                    prefix == namespace
                        || !STANDARD_NAMESPACES
                            .iter()
                            .any(|standard| standard.prefix == prefix)
                }))
    }

    pub fn child(&self, namespace: &str, local: &str) -> Option<&XmlElement> {
        self.child_elements()
            .find(|child| child.matches_name(namespace, local))
    }

    pub fn children_named<'a>(
        &'a self,
        namespace: &'a str,
        local: &'a str,
    ) -> impl Iterator<Item = &'a XmlElement> + 'a {
        self.child_elements()
            .filter(move |child| child.matches_name(namespace, local))
    }

    pub fn child_by_local_name(&self, local: &str) -> Option<&XmlElement> {
        self.child_elements()
            .find(|child| child.local_name() == local)
    }

    pub fn children_by_local_name<'a>(
        &'a self,
        local: &'a str,
    ) -> impl Iterator<Item = &'a XmlElement> + 'a {
        self.child_elements()
            .filter(move |child| child.local_name() == local)
    }

    pub fn child_by_full_name(&self, full_name: &str) -> Option<&XmlElement> {
        self.child_elements().find(|child| child.name == full_name)
    }

    pub fn child_elements(&self) -> impl Iterator<Item = &XmlElement> {
        self.children.iter().filter_map(|node| match node {
            XmlNode::Element(element) => Some(element),
            XmlNode::Text(_) | XmlNode::CData(_) => None,
        })
    }

    pub fn attribute(&self, namespace: Option<&str>, name: &str) -> Option<&str> {
        namespace
            .and_then(|namespace| {
                self.attributes.iter().find_map(|(key, value)| {
                    key.strip_prefix(namespace)
                        .and_then(|rest| rest.strip_prefix(':'))
                        .filter(|local| *local == name)
                        .map(|_| value.as_str())
                })
            })
            .or_else(|| self.attributes.get(name).map(String::as_str))
    }

    pub fn attribute_any<'a>(&'a self, names: &[&str]) -> Option<&'a str> {
        names
            .iter()
            .find_map(|name| self.attributes.get(*name).map(String::as_str))
    }

    pub fn parse_boolean_attribute(&self, namespace: Option<&str>, name: &str) -> Option<bool> {
        parse_on_off(self.attribute(namespace, name)?)
    }

    pub(crate) fn parse_boolean_attribute_or_false(
        &self,
        namespace: Option<&str>,
        name: &str,
    ) -> Option<bool> {
        self.attribute(namespace, name)
            .map(|value| parse_on_off(value).unwrap_or(false))
    }

    pub fn text_content(&self) -> String {
        let mut text = String::new();
        self.append_text(&mut text);
        text
    }

    fn append_text(&self, output: &mut String) {
        for child in &self.children {
            match child {
                XmlNode::Text(text) | XmlNode::CData(text) => output.push_str(text),
                XmlNode::Element(element) => element.append_text(output),
            }
        }
    }

    pub fn has_flag(&self, namespace: Option<&str>, name: &str) -> bool {
        !matches!(
            self.attribute(namespace, name),
            None | Some("0" | "false" | "off")
        )
    }

    pub fn has_child(&self, namespace: &str, local: &str) -> bool {
        self.child(namespace, local).is_some()
    }

    pub fn parse_color(&self) -> ParsedColor {
        ParsedColor {
            value: self.attribute(Some("w"), "val").map(str::to_owned),
            theme_color: self.attribute(Some("w"), "themeColor").map(str::to_owned),
            theme_tint: self.attribute(Some("w"), "themeTint").map(str::to_owned),
            theme_shade: self.attribute(Some("w"), "themeShade").map(str::to_owned),
        }
    }

    pub fn parse_numeric_attribute(
        &self,
        namespace: Option<&str>,
        name: &str,
        scale: f64,
    ) -> Option<f64> {
        let value = self.attribute(namespace, name)?;
        self.parse_measure(namespace, name, value)
            .or_else(|| parse_javascript_integer_prefix(value))
            .map(|value| value * scale)
    }

    /// A measure with its unit, as Strict files write it (`12.95pt`, `50%`), in the unit a bare
    /// number has there: half points for font sizes, fiftieths of a percent for widths, else
    /// twentieths of a point.
    fn parse_measure(&self, namespace: Option<&str>, name: &str, value: &str) -> Option<f64> {
        let value = value.trim();
        if namespace != Some("w") || value.ends_with(|last: char| last.is_ascii_digit()) {
            return None;
        }
        if let Some(percent) = value.strip_suffix('%') {
            let percent = percent.parse::<f64>().ok().filter(|_| name == "w")?;
            return percent.is_finite().then(|| (percent * 50.0).round());
        }
        let twips = parse_twips_measure(value, true)?;
        Some(match self.local_name() {
            "sz" | "szCs" | "kern" | "position" => (twips / 10.0).round(),
            _ => twips,
        })
    }

    pub fn parse_boolean(&self, namespace: &str) -> bool {
        self.parse_boolean_attribute(Some(namespace), "val") != Some(false)
    }

    pub fn find_deep(&self, namespace: &str, local: &str) -> Option<&XmlElement> {
        if self.matches_name(namespace, local) {
            return Some(self);
        }
        self.child_elements()
            .find_map(|child| child.find_deep(namespace, local))
    }

    pub fn find_all_deep<'a>(
        &'a self,
        namespace: &str,
        local: &str,
        output: &mut Vec<&'a XmlElement>,
    ) {
        if self.matches_name(namespace, local) {
            output.push(self);
        }
        for child in self.child_elements() {
            child.find_all_deep(namespace, local, output);
        }
    }

    /// Structural XML serialization with text/attribute escaping by construction.
    pub fn to_xml(&self) -> String {
        let mut output = String::new();
        self.write_xml(&mut output);
        output
    }

    /// Serializes raw inline XML, escaping only double quotes in attributes.
    /// The occurrence of the first `w:p` in this subtree; see [`Self::paragraph_ordinal`].
    pub fn first_paragraph_ordinal(&self) -> Option<u32> {
        self.paragraph_ordinal.or_else(|| {
            self.child_elements()
                .find_map(Self::first_paragraph_ordinal)
        })
    }

    pub fn to_raw_inline_xml(&self) -> String {
        let mut output = String::new();
        self.write_raw_inline_xml(&mut output, false);
        output
    }

    pub(crate) fn to_bookmarked_raw_inline_xml(&self) -> String {
        let mut output = String::new();
        self.write_raw_inline_xml(&mut output, true);
        output
    }

    fn write_xml(&self, output: &mut String) {
        output.push('<');
        output.push_str(&self.name);
        for (name, value) in &self.attributes {
            output.push(' ');
            output.push_str(name);
            output.push_str("=\"");
            escape_attribute(value, output);
            output.push('"');
        }
        if self.children.is_empty() {
            output.push_str("/>");
            return;
        }
        output.push('>');
        for child in &self.children {
            match child {
                XmlNode::Element(element) => element.write_xml(output),
                XmlNode::Text(text) => escape_text(text, output),
                XmlNode::CData(text) => {
                    // Re-emit CDATA safely even when its payload contains the terminator.
                    output.push_str("<![CDATA[");
                    output.push_str(&text.replace("]]>", "]]]]><![CDATA[>"));
                    output.push_str("]]>");
                }
            }
        }
        output.push_str("</");
        output.push_str(&self.name);
        output.push('>');
    }

    fn write_raw_inline_xml(&self, output: &mut String, retain_bookmarks: bool) {
        if retain_bookmarks && let Some(xml) = &self.bookmark_xml {
            output.push_str(xml);
            return;
        }
        output.push('<');
        output.push_str(&self.name);
        for (name, value) in &self.attributes {
            output.push(' ');
            output.push_str(name);
            output.push_str("=\"");
            for character in value.chars() {
                match character {
                    '&' => output.push_str("&amp;"),
                    '<' => output.push_str("&lt;"),
                    '>' => output.push_str("&gt;"),
                    '"' => output.push_str("&quot;"),
                    _ => output.push(character),
                }
            }
            output.push('"');
        }
        if self.children.is_empty() {
            output.push_str("/>");
            return;
        }
        output.push('>');
        for child in &self.children {
            match child {
                XmlNode::Element(element) => element.write_raw_inline_xml(output, retain_bookmarks),
                XmlNode::Text(text) => escape_text(text, output),
                XmlNode::CData(text) => {
                    output.push_str("<![CDATA[");
                    output.push_str(&text.replace("]]>", "]]]]><![CDATA[>"));
                    output.push_str("]]>");
                }
            }
        }
        output.push_str("</");
        output.push_str(&self.name);
        output.push('>');
    }
}

pub fn parse_on_off(value: &str) -> Option<bool> {
    let value = value.trim();
    if value == "1" || value.eq_ignore_ascii_case("true") || value.eq_ignore_ascii_case("on") {
        Some(true)
    } else if value == "0"
        || value.eq_ignore_ascii_case("false")
        || value.eq_ignore_ascii_case("off")
    {
        Some(false)
    } else {
        None
    }
}

/// Parse one XML part without a DTD/entity resolver and under a shared budget.
pub fn parse_xml(
    xml: &[u8],
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlDocument, ParseError> {
    parse_xml_strict(repaired(xml).as_ref(), part, budget)
}

/// `xml` as [`parse_xml`] reads it: borrowed unless the part needed repair.
fn repaired(xml: &[u8]) -> std::borrow::Cow<'_, [u8]> {
    escape_stray_ampersands(xml)
}

/// Whether a splice may keep `xml`'s bytes verbatim: [`parse_xml`] reads it without repair, and
/// it is UTF-8 holding only the plain XML below, a subset of XML 1.0 (Fifth Edition) with
/// Namespaces in XML 1.0 (Third Edition). Any other part is written whole.
///
/// ```text
/// part        ::= BOM? XMLDecl? S? element S?
/// XMLDecl     ::= '<?xml' S 'version' Eq Q('1.0') (S 'encoding' Eq Q('UTF-8'))?
///                 (S 'standalone' Eq Q('yes' | 'no'))? S? '?>'
/// element     ::= '<' QName (S Attribute)* S? ('/>' | '>' content '</' QName S? '>')
/// Attribute   ::= QName Eq ('"' ((Char - [<&"]) | Reference)* '"'
///                         | "'" ((Char - [<&']) | Reference)* "'")
/// content     ::= ((Char - [<&]) | Reference | element)*
/// Reference   ::= '&' ('amp' | 'lt' | 'gt' | 'quot' | 'apos') ';'
///               | '&#' [0-9]+ ';' | '&#x' [0-9a-fA-F]+ ';'
/// QName       ::= NCName (':' NCName)?
/// NCName      ::= [A-Za-z_] [A-Za-z0-9._-]*
/// Eq          ::= S? '=' S?
/// S           ::= (#x20 | #x9 | #xD | #xA)+
/// Char        ::= #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]
/// ```
///
/// `Q(v)` is `v` in single or double quotes, `UTF-8` in any case. Character data holds no `]]>`,
/// a character reference names a `Char` in at most 12 bytes, and an end tag's name is its start
/// tag's. So there are no comments, processing instructions, CDATA sections or document type
/// declarations. Namespaces: every element and attribute prefix is bound (`xml` implicitly), no
/// element has the `xmlns` prefix, attributes are unique by expanded name, a prefixed declaration
/// is non-empty, `xmlns` is never declared, `xml` only to its own namespace, and no other prefix or
/// default to the `xml` or `xmlns` namespace; declaration values hold no reference or whitespace.
///
/// The loader names elements and attributes by their written prefix and local name, so a part
/// is also refused where that reading and a namespace-aware one could differ: a standard prefix
/// used for another namespace or a loader-sensitive name under another prefix, an element of another
/// namespace inside a `w` element, and an unprefixed attribute on a WordprocessingML element. It is
/// refused too where a `w:t`, `w:delText`, `w:instrText`, `w:delInstrText` or `m:t` holds an
/// element or, without `xml:space="preserve"` in scope, a leading or trailing space, and where
/// other text that is not only whitespace between tags holds a carriage return, but for the base64
/// of a `w:fldData`, where white space means nothing and Word ends its lines so. Other whitespace
/// (tabs, line breaks and inner runs of spaces in text, attribute-value normalization) is left as
/// written: kept bytes read in Word as they did before the save.
pub fn reads_as_written(xml: &[u8]) -> bool {
    unusual_spots(xml).is_some_and(|spots| spots.is_empty())
}

/// The offsets of what alone makes [`reads_as_written`] refuse `xml` though its bytes can be kept
/// where nothing is edited: a comment, processing instruction or CDATA section without `<`, an
/// element of another namespace inside a `w` element (both its tags), an unprefixed attribute
/// other than `id` on a WordprocessingML element, and an element or an unpreserved outer space in
/// a text element. `None` when `xml` is refused for any other reason.
pub(crate) fn unusual_spots(xml: &[u8]) -> Option<Vec<usize>> {
    matches!(repaired(xml), std::borrow::Cow::Borrowed(_))
        .then(|| PlainXml::new(xml).scan())
        .flatten()
}

/// Prefix, transitional namespace and Strict namespace.
struct StandardNamespace {
    prefix: &'static str,
    transitional: &'static str,
    strict: Option<&'static str>,
}

const fn standard(
    prefix: &'static str,
    transitional: &'static str,
    strict: Option<&'static str>,
) -> StandardNamespace {
    StandardNamespace {
        prefix,
        transitional,
        strict,
    }
}

/// Prefixes the loader reads by name, with the namespaces they stand for.
const STANDARD_NAMESPACES: [StandardNamespace; 22] = [
    standard(
        "w",
        namespaces::W,
        Some("http://purl.oclc.org/ooxml/wordprocessingml/main"),
    ),
    standard("v", namespaces::V, None),
    standard("o", namespaces::O, None),
    standard(
        "a",
        namespaces::A,
        Some("http://purl.oclc.org/ooxml/drawingml/main"),
    ),
    standard(
        "r",
        namespaces::R,
        Some("http://purl.oclc.org/ooxml/officeDocument/relationships"),
    ),
    standard(
        "wp",
        namespaces::WP,
        Some("http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing"),
    ),
    standard("wp14", namespaces::WP14, None),
    standard("wps", namespaces::WPS, None),
    standard("wpc", namespaces::WPC, None),
    standard("wpg", namespaces::WPG, None),
    standard(
        "pic",
        namespaces::PIC,
        Some("http://purl.oclc.org/ooxml/drawingml/picture"),
    ),
    standard(
        "m",
        namespaces::M,
        Some("http://purl.oclc.org/ooxml/officeDocument/math"),
    ),
    standard("mc", namespaces::MC, None),
    standard("w14", namespaces::W14, None),
    standard("w15", namespaces::W15, None),
    standard("w10", "urn:schemas-microsoft-com:office:word", None),
    standard(
        "w16se",
        "http://schemas.microsoft.com/office/word/2015/wordml/symex",
        None,
    ),
    standard(
        "w16cid",
        "http://schemas.microsoft.com/office/word/2016/wordml/cid",
        None,
    ),
    standard(
        "w16",
        "http://schemas.microsoft.com/office/word/2018/wordml",
        None,
    ),
    standard(
        "w16cex",
        "http://schemas.microsoft.com/office/word/2018/wordml/cex",
        None,
    ),
    standard(
        "w16sdtdh",
        "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
        None,
    ),
    standard(
        "wne",
        "http://schemas.microsoft.com/office/word/2006/wordml",
        None,
    ),
];

/// WordprocessingML prefixes, whose attributes are always prefixed.
const WORD_PREFIXES: [&[u8]; 9] = [
    b"w",
    b"w14",
    b"w15",
    b"w16se",
    b"w16cid",
    b"w16",
    b"w16cex",
    b"w16sdtdh",
    b"wne",
];

const XML_NAMESPACE: &[u8] = b"http://www.w3.org/XML/1998/namespace";
const XMLNS_NAMESPACE: &[u8] = b"http://www.w3.org/2000/xmlns/";
const UNPREFIXED: &[u8] = b"";

/// A part's attribute: its prefix (empty when unprefixed), local name and raw value.
type PlainAttribute<'a> = (&'a [u8], &'a [u8], &'a [u8]);

/// An element [`PlainXml`] has read the start tag of.
struct OpenElement<'a> {
    name: &'a [u8],
    namespace: &'a [u8],
    /// The length of `bindings` before its start tag.
    mark: usize,
    /// Whether `xml:space="preserve"` is in scope.
    preserve: bool,
    /// For a text element, where its content starts.
    text: Option<usize>,
    /// Whether its namespace is not one a `w` element holds, and its parent is one.
    foreign: bool,
    /// Whether it is a `w:fldData`.
    data: bool,
}

/// The scanner behind [`unusual_spots`].
struct PlainXml<'a> {
    xml: &'a [u8],
    at: usize,
    open: Vec<OpenElement<'a>>,
    /// In-scope prefix bindings, innermost last; the default namespace has the empty prefix.
    bindings: Vec<(&'a [u8], &'a [u8])>,
    attributes: Vec<PlainAttribute<'a>>,
    names: Vec<(&'a [u8], &'a [u8])>,
    spots: Vec<usize>,
}

impl<'a> PlainXml<'a> {
    fn new(xml: &'a [u8]) -> Self {
        Self {
            xml,
            at: 0,
            open: Vec::new(),
            bindings: Vec::new(),
            attributes: Vec::new(),
            names: Vec::new(),
            spots: Vec::new(),
        }
    }

    fn scan(mut self) -> Option<Vec<usize>> {
        self.accepts().then_some(self.spots)
    }

    fn accepts(&mut self) -> bool {
        let xml = self.xml;
        if std::str::from_utf8(xml).is_err()
            || xml.iter().enumerate().any(|(index, &byte)| {
                (byte < 0x20 && !matches!(byte, b'\t' | b'\n' | b'\r'))
                    || (byte == 0xEF
                        && xml.get(index + 1) == Some(&0xBF)
                        && matches!(xml.get(index + 2), Some(0xBE | 0xBF)))
            })
        {
            return false;
        }
        self.eat(b"\xEF\xBB\xBF");
        if xml[self.at..].starts_with(b"<?xml") && !self.declaration() {
            return false;
        }
        let mut roots = 0usize;
        loop {
            let start = self.at;
            while !matches!(xml.get(self.at), None | Some(b'<' | b'&')) {
                self.at += 1;
            }
            let run = &xml[start..self.at];
            if self.open.is_empty() {
                if !run.iter().all(is_xml_space) {
                    return false;
                }
            } else if run.windows(3).any(|window| window == b"]]>")
                || (run.contains(&b'\r')
                    && self.open.last().is_some_and(|open| {
                        open.text.is_none() && !(open.data && run.iter().all(is_base64_or_space))
                    })
                    && !(run.iter().all(is_xml_space)
                        && xml.get(self.at) == Some(&b'<')
                        && xml[..start].last() == Some(&b'>')))
            {
                return false;
            }
            match xml.get(self.at) {
                None => return self.open.is_empty() && roots == 1,
                Some(b'&') => {
                    if self.open.is_empty() || !self.reference() {
                        return false;
                    }
                }
                Some(_) => {
                    self.at += 1;
                    let accepted = if self.eat(b"/") {
                        self.end_tag()
                    } else if matches!(xml.get(self.at), Some(b'!' | b'?')) {
                        self.aside()
                    } else {
                        if self.open.is_empty() {
                            roots += 1;
                        }
                        roots == 1 && self.start_tag()
                    };
                    if !accepted {
                        return false;
                    }
                }
            }
        }
    }

    fn declaration(&mut self) -> bool {
        self.at += b"<?xml".len();
        if !(self.space()
            && self.eat(b"version")
            && self.eq()
            && self.quoted(|value| value == b"1.0"))
        {
            return false;
        }
        let mut spaced = self.space();
        if spaced && self.eat(b"encoding") {
            if !(self.eq() && self.quoted(|value| value.eq_ignore_ascii_case(b"utf-8"))) {
                return false;
            }
            spaced = self.space();
        }
        if spaced && self.eat(b"standalone") {
            if !(self.eq() && self.quoted(|value| value == b"yes" || value == b"no")) {
                return false;
            }
            self.space();
        }
        self.eat(b"?>")
    }

    /// A comment, processing instruction or CDATA section that holds no `<`, so that no reader of
    /// the part's tags can take its content for markup.
    fn aside(&mut self) -> bool {
        let start = self.at - 1;
        let (comment, terminator): (bool, &[u8]) = if self.eat(b"!--") {
            (true, b"-->")
        } else if !self.open.is_empty() && self.eat(b"![CDATA[") {
            (false, b"]]>")
        } else if self.eat(b"?") {
            let Some(target) = self.ncname() else {
                return false;
            };
            if target.eq_ignore_ascii_case(b"xml")
                || !(self.xml[self.at..].starts_with(b"?>") || self.space())
            {
                return false;
            }
            (false, b"?>")
        } else {
            return false;
        };
        let rest = &self.xml[self.at..];
        let Some(length) = memchr::memmem::find(rest, terminator) else {
            return false;
        };
        let content = &rest[..length];
        self.at += length + terminator.len();
        self.spots.push(start);
        !content.contains(&b'<')
            && !(comment
                && (content.ends_with(b"-") || memchr::memmem::find(content, b"--").is_some()))
    }

    fn start_tag(&mut self) -> bool {
        let start = self.at - 1;
        let Some((name, prefix, local)) = self.qname() else {
            return false;
        };
        let mark = self.bindings.len();
        let mut attributes = std::mem::take(&mut self.attributes);
        attributes.clear();
        let empty = loop {
            let spaced = self.space();
            if self.eat(b">") {
                break false;
            }
            if self.eat(b"/>") {
                break true;
            }
            let Some((_, key_prefix, key_local)) = self.qname().filter(|_| spaced) else {
                return false;
            };
            if !self.eq() {
                return false;
            }
            let Some(value) = self.attribute_value() else {
                return false;
            };
            attributes.push((key_prefix, key_local, value));
        };
        let parent = self.open.last();
        let mut preserve = parent.is_some_and(|parent| parent.preserve);
        for &(key_prefix, key_local, value) in &attributes {
            if (key_prefix, key_local) == (b"xml", b"space") {
                preserve = value == b"preserve";
            }
            let declared = match (key_prefix, key_local) {
                (b"xmlns", b"xmlns") => return false,
                (b"xmlns", local) => {
                    if value.is_empty() || (local == b"xml") != (value == XML_NAMESPACE) {
                        return false;
                    }
                    local
                }
                (b"", b"xmlns") => {
                    if value == XML_NAMESPACE {
                        return false;
                    }
                    UNPREFIXED
                }
                _ => continue,
            };
            if value == XMLNS_NAMESPACE
                || value
                    .iter()
                    .any(|&byte| byte == b'&' || is_xml_space(&byte))
            {
                return false;
            }
            self.bindings.push((declared, value));
        }
        let namespace = self.resolve(prefix).unwrap_or(UNPREFIXED);
        if prefix == b"xmlns"
            || (!prefix.is_empty() && self.resolve(prefix).is_none())
            || !Self::name_reads_as_written(prefix, local, namespace, false)
        {
            return false;
        }
        let foreign = parent.is_some_and(|parent| {
            parent.namespace == namespaces::W.as_bytes()
                && !STANDARD_NAMESPACES
                    .iter()
                    .any(|standard| standard.transitional.as_bytes() == namespace)
        });
        let mut unusual = foreign || parent.is_some_and(|parent| parent.text.is_some());
        if STANDARD_NAMESPACES.iter().any(|standard| {
            WORD_PREFIXES.contains(&standard.prefix.as_bytes())
                && standard.transitional.as_bytes() == namespace
        }) {
            for &(key_prefix, key_local, _) in &attributes {
                if key_prefix.is_empty() && key_local != b"xmlns" {
                    // Range and note IDs are compared by their prefixed name.
                    if key_local == b"id" {
                        return false;
                    }
                    unusual = true;
                }
            }
        }
        if unusual {
            self.spots.push(start);
        }
        let mut names = std::mem::take(&mut self.names);
        names.clear();
        for &(key_prefix, key_local, _) in &attributes {
            let namespace = match (key_prefix, key_local) {
                (b"xmlns", _) | (b"", b"xmlns") => XMLNS_NAMESPACE,
                (b"", _) => UNPREFIXED,
                _ => match self.resolve(key_prefix) {
                    Some(namespace) => namespace,
                    None => return false,
                },
            };
            let local = if key_prefix.is_empty() && key_local == b"xmlns" {
                UNPREFIXED
            } else {
                key_local
            };
            if namespace != XMLNS_NAMESPACE
                && !Self::name_reads_as_written(key_prefix, key_local, namespace, true)
            {
                return false;
            }
            names.push((namespace, local));
        }
        names.sort_unstable();
        let unique = names.windows(2).all(|pair| pair[0] != pair[1]);
        self.attributes = attributes;
        self.names = names;
        if !unique {
            return false;
        }
        if empty {
            self.bindings.truncate(mark);
        } else {
            let text = ((namespace == namespaces::W.as_bytes()
                && matches!(local, b"t" | b"delText" | b"instrText" | b"delInstrText"))
                || (namespace == namespaces::M.as_bytes() && local == b"t"))
                .then_some(self.at);
            self.open.push(OpenElement {
                name,
                namespace,
                mark,
                preserve,
                text,
                foreign,
                data: namespace == namespaces::W.as_bytes() && local == b"fldData",
            });
        }
        true
    }

    fn end_tag(&mut self) -> bool {
        let close = self.at - 2;
        let Some((name, _, _)) = self.qname() else {
            return false;
        };
        self.space();
        let Some(open) = self.open.pop() else {
            return false;
        };
        self.bindings.truncate(open.mark);
        if open.foreign
            || open
                .text
                .is_some_and(|start| !self.text_reads_as_written(start, close, open.preserve))
        {
            self.spots.push(close);
        }
        open.name == name && self.eat(b">")
    }

    /// Whether the text content `xml[start..end]` starts and ends with something other than a
    /// space, written or referenced, unless `preserve`.
    fn text_reads_as_written(&self, start: usize, end: usize, preserve: bool) -> bool {
        let content = &self.xml[start..end];
        let space = |reference: &[u8]| {
            let value = match reference {
                [b'&', b'#', b'x', digits @ .., b';'] => std::str::from_utf8(digits)
                    .ok()
                    .and_then(|digits| u32::from_str_radix(digits, 16).ok()),
                [b'&', b'#', digits @ .., b';'] => std::str::from_utf8(digits)
                    .ok()
                    .and_then(|digits| digits.parse().ok()),
                _ => None,
            };
            value == Some(u32::from(b' '))
        };
        let first = match content.first() {
            Some(b'&') => content
                .iter()
                .position(|&byte| byte == b';')
                .is_some_and(|end| space(&content[..=end])),
            first => first == Some(&b' '),
        };
        let last = match content.last() {
            Some(b';') => content
                .iter()
                .rposition(|&byte| byte == b'&')
                .is_some_and(|start| space(&content[start..])),
            last => last == Some(&b' '),
        };
        preserve || !(first || last)
    }

    fn resolve(&self, prefix: &[u8]) -> Option<&'a [u8]> {
        if prefix == b"xml" {
            return Some(XML_NAMESPACE);
        }
        self.bindings
            .iter()
            .rev()
            .find(|(bound, _)| *bound == prefix)
            .map(|(_, namespace)| *namespace)
    }

    fn name_reads_as_written(
        prefix: &[u8],
        local: &[u8],
        namespace: &[u8],
        attribute: bool,
    ) -> bool {
        if namespace == namespaces::MC.as_bytes()
            && if attribute {
                matches!(
                    local,
                    b"Ignorable"
                        | b"MustUnderstand"
                        | b"ProcessContent"
                        | b"PreserveElements"
                        | b"PreserveAttributes"
                )
            } else {
                matches!(local, b"AlternateContent" | b"Choice" | b"Fallback")
            }
        {
            return true;
        }
        STANDARD_NAMESPACES.iter().all(|standard| {
            (standard.prefix.as_bytes() == prefix)
                == (standard.transitional.as_bytes() == namespace)
        })
    }

    fn attribute_value(&mut self) -> Option<&'a [u8]> {
        let quote = *self
            .xml
            .get(self.at)
            .filter(|&&byte| byte == b'"' || byte == b'\'')?;
        self.at += 1;
        let start = self.at;
        loop {
            match *self.xml.get(self.at)? {
                byte if byte == quote => {
                    self.at += 1;
                    let xml = self.xml;
                    return Some(&xml[start..self.at - 1]);
                }
                b'<' => return None,
                b'&' => {
                    if !self.reference() {
                        return None;
                    }
                }
                _ => self.at += 1,
            }
        }
    }

    fn reference(&mut self) -> bool {
        let rest = &self.xml[self.at..];
        let Some(end) = rest.iter().take(12).position(|&byte| byte == b';') else {
            return false;
        };
        self.at += end + 1;
        let number = |digits: &[u8], radix: u32| {
            !digits.is_empty()
                && std::str::from_utf8(digits)
                    .ok()
                    .filter(|digits| digits.bytes().all(|byte| byte.is_ascii_hexdigit()))
                    .and_then(|digits| u32::from_str_radix(digits, radix).ok())
                    .and_then(char::from_u32)
                    .is_some_and(is_legal_xml_character)
        };
        match &rest[1..end] {
            b"amp" | b"lt" | b"gt" | b"quot" | b"apos" => true,
            [b'#', b'x', digits @ ..] => number(digits, 16),
            [b'#', digits @ ..] => digits.iter().all(u8::is_ascii_digit) && number(digits, 10),
            _ => false,
        }
    }

    /// A QName as (whole name, prefix, local name), the prefix empty when unprefixed.
    fn qname(&mut self) -> Option<(&'a [u8], &'a [u8], &'a [u8])> {
        let start = self.at;
        let first = self.ncname()?;
        if !self.eat(b":") {
            return Some((first, UNPREFIXED, first));
        }
        let local = self.ncname()?;
        let xml = self.xml;
        Some((&xml[start..self.at], first, local))
    }

    fn ncname(&mut self) -> Option<&'a [u8]> {
        let start = self.at;
        if !matches!(self.xml.get(self.at), Some(byte) if byte.is_ascii_alphabetic() || *byte == b'_')
        {
            return None;
        }
        self.at += 1;
        while matches!(self.xml.get(self.at), Some(byte) if byte.is_ascii_alphanumeric() || matches!(byte, b'.' | b'-' | b'_'))
        {
            self.at += 1;
        }
        let xml = self.xml;
        Some(&xml[start..self.at])
    }

    fn quoted(&mut self, valid: impl Fn(&[u8]) -> bool) -> bool {
        let Some(&quote) = self
            .xml
            .get(self.at)
            .filter(|&&byte| byte == b'"' || byte == b'\'')
        else {
            return false;
        };
        let start = self.at + 1;
        let Some(length) = self.xml[start..].iter().position(|&byte| byte == quote) else {
            return false;
        };
        self.at = start + length + 1;
        valid(&self.xml[start..start + length])
    }

    fn eq(&mut self) -> bool {
        self.space();
        let equals = self.eat(b"=");
        self.space();
        equals
    }

    fn space(&mut self) -> bool {
        let start = self.at;
        while self.xml.get(self.at).is_some_and(is_xml_space) {
            self.at += 1;
        }
        self.at > start
    }

    fn eat(&mut self, token: &[u8]) -> bool {
        let found = self.xml[self.at..].starts_with(token);
        if found {
            self.at += token.len();
        }
        found
    }
}

fn is_base64_or_space(byte: &u8) -> bool {
    is_xml_space(byte) || byte.is_ascii_alphanumeric() || matches!(byte, b'+' | b'/' | b'=')
}

fn is_xml_space(byte: &u8) -> bool {
    matches!(byte, b' ' | b'\t' | b'\r' | b'\n')
}

/// Parse emitted XML without repairing malformed entity references.
pub(crate) fn parse_xml_strict(
    xml: &[u8],
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlDocument, ParseError> {
    budget.charge_xml_bytes(xml.len(), part)?;
    // The reader skips a UTF-8 byte order mark without counting it, so its offsets index the
    // bytes after it; slice retained source XML from those same bytes.
    let xml = xml.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(xml);
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = true;

    let mut roots = Vec::new();
    let mut stack: Vec<XmlElement> = Vec::new();
    let mut starts = Vec::new();
    let mut bookmarks_below: Vec<bool> = Vec::new();
    let mut paragraphs = 0u32;
    let mut local_names = false;
    let mut number = |mut element: XmlElement, ancestors: &[XmlElement]| {
        let namespace = |prefix: &str| {
            let declaration = format!("xmlns:{prefix}");
            std::iter::once(&element)
                .chain(ancestors.iter().rev())
                .find_map(|scope| scope.attributes.get(&declaration))
                .map(String::as_str)
        };
        if element.name == "w:p" {
            element.para_id_attribute = crate::paragraph_identity::word_para_id_name(
                element.attributes.keys().map(String::as_str),
                namespace,
            )
            .map(str::to_owned);
            element.paragraph_ordinal = Some(paragraphs);
            paragraphs += 1;
        } else if element.name == "w:contextualSpacing"
            && !element.attributes.contains_key("w:val")
            && namespace("w").is_none_or(|uri| is_wordprocessing(Some(uri)))
        {
            let alias = element.attributes.keys().position(|key| {
                key.strip_suffix(":val")
                    .is_some_and(|prefix| is_wordprocessing(namespace(prefix)))
            });
            if let Some(index) = alias {
                let (_, value) = element.attributes.shift_remove_index(index).unwrap();
                element
                    .attributes
                    .shift_insert(index, "w:val".into(), value);
            }
        }
        element
    };
    loop {
        let offset = reader.buffer_position() as usize;
        let event = reader
            .read_event()
            .map_err(|error| malformed(&reader, part, error))?;
        budget.charge_event(part)?;
        match event {
            Event::Start(start) => {
                if stack.len() + 1 > budget.limits.max_xml_depth {
                    return Err(ParseError::ResourceLimit {
                        kind: "xmlDepth",
                        part: part.to_owned(),
                    });
                }
                let mut element = decode_element(&reader, start, part, budget)?;
                name_strict_shape(&mut element, &stack);
                scope_name_matching(&mut element, &mut stack, &mut local_names);
                let element = number(element, &stack);
                stack.push(element);
                starts.push(offset);
                bookmarks_below.push(false);
            }
            Event::Empty(start) => {
                if stack.len() + 1 > budget.limits.max_xml_depth {
                    return Err(ParseError::ResourceLimit {
                        kind: "xmlDepth",
                        part: part.to_owned(),
                    });
                }
                let mut element = decode_element(&reader, start, part, budget)?;
                name_strict_shape(&mut element, &stack);
                scope_name_matching(&mut element, &mut stack, &mut local_names);
                let mut element = number(element, &stack);
                retain_bookmark_xml(&mut element, xml, offset, reader.buffer_position() as usize);
                let holds = is_bookmark_boundary(&element);
                retain_replayed_namespace_aliases(&mut element, &stack, holds, part, budget)?;
                if let Some(parent) = bookmarks_below.last_mut() {
                    *parent |= holds;
                }
                append_element(element, &mut stack, &mut roots, part)?;
            }
            Event::End(_) => {
                let mut element = stack.pop().ok_or_else(|| ParseError::MalformedXml {
                    part: part.to_owned(),
                    offset: reader.buffer_position(),
                    message: "unexpected closing element".to_owned(),
                })?;
                let start = starts.pop().unwrap();
                let holds = bookmarks_below.pop().unwrap() || is_bookmark_boundary(&element);
                retain_bookmark_xml(&mut element, xml, start, reader.buffer_position() as usize);
                retain_replayed_namespace_aliases(&mut element, &stack, holds, part, budget)?;
                if let Some(parent) = bookmarks_below.last_mut() {
                    *parent |= holds;
                }
                append_element(element, &mut stack, &mut roots, part)?;
            }
            Event::Text(text) => {
                let decoded = text
                    .decode()
                    .map_err(|error| malformed(&reader, part, error))?;
                let unescaped = quick_xml::escape::unescape(&decoded)
                    .map_err(|error| malformed(&reader, part, error))?;
                budget.charge_text(unescaped.len(), part)?;
                append_text_node(
                    XmlNode::Text(unescaped.into_owned()),
                    &mut stack,
                    part,
                    reader.buffer_position(),
                )?;
            }
            Event::CData(text) => {
                let decoded = text
                    .decode()
                    .map_err(|error| malformed(&reader, part, error))?
                    .into_owned();
                budget.charge_text(decoded.len(), part)?;
                append_text_node(
                    XmlNode::CData(decoded),
                    &mut stack,
                    part,
                    reader.buffer_position(),
                )?;
            }
            Event::DocType(_) => {
                return Err(ParseError::UnsafeXml {
                    kind: "DTD/entity declarations are forbidden",
                    part: part.to_owned(),
                });
            }
            Event::Decl(_) | Event::PI(_) | Event::Comment(_) => {}
            Event::GeneralRef(reference) => {
                // quick-xml deliberately surfaces every reference separately.
                // Resolve only the five predefined XML entities and legal
                // numeric character references; there is no DTD entity table.
                let decoded = reference
                    .decode()
                    .map_err(|error| malformed(&reader, part, error))?;
                let resolved = if reference.is_char_ref() {
                    reference
                        .resolve_char_ref()
                        .map_err(|error| malformed(&reader, part, error))?
                        .filter(|character| is_legal_xml_character(*character))
                        .map(|character| character.to_string())
                } else {
                    quick_xml::escape::resolve_predefined_entity(&decoded).map(str::to_owned)
                };
                let Some(resolved) = resolved else {
                    return Err(ParseError::UnsafeXml {
                        kind: "non-predefined or illegal entity reference",
                        part: part.to_owned(),
                    });
                };
                budget.charge_text(resolved.len(), part)?;
                append_text_node(
                    XmlNode::Text(resolved),
                    &mut stack,
                    part,
                    reader.buffer_position(),
                )?;
            }
            Event::Eof => break,
        }
    }

    if !stack.is_empty() {
        return Err(ParseError::MalformedXml {
            part: part.to_owned(),
            offset: reader.buffer_position(),
            message: "unclosed element".to_owned(),
        });
    }
    if local_names {
        match_local_names(&mut roots);
    }
    Ok(XmlDocument { roots })
}

/// The Strict conformance namespace that stands for the transitional `namespace`.
pub(crate) fn strict_namespace(namespace: &str) -> Option<&'static str> {
    STANDARD_NAMESPACES
        .iter()
        .find(|standard| standard.transitional == namespace)
        .and_then(|standard| standard.strict)
}

/// Whether `xml` binds `prefix`, or the default namespace for an empty one, to a standard namespace.
pub(crate) fn binds_standard_namespace(xml: &str, prefix: &str) -> bool {
    let declaration = match prefix {
        "" => "xmlns".to_owned(),
        prefix => format!("xmlns:{prefix}"),
    };
    xml.match_indices(&declaration).any(|(at, _)| {
        let value = xml[at + declaration.len()..].trim_start();
        let Some(value) = value.strip_prefix('=').map(str::trim_start) else {
            return false;
        };
        let Some(uri) = value
            .get(1..)
            .and_then(|rest| rest.split(['"', '\'']).next())
        else {
            return false;
        };
        STANDARD_NAMESPACES
            .iter()
            .any(|standard| uri == standard.transitional || standard.strict == Some(uri))
    })
}

/// Whether `element` binds a standard prefix to a foreign namespace.
fn rebinds_a_standard_prefix(element: &XmlElement) -> bool {
    element.attributes.iter().any(|(key, uri)| {
        key.strip_prefix("xmlns:").is_some_and(|prefix| {
            STANDARD_NAMESPACES.iter().any(|standard| {
                standard.prefix == prefix
                    && uri != standard.transitional
                    && standard.strict != Some(uri.as_str())
            })
        })
    })
}

pub(crate) fn rebinds_standard_prefix(prefix: &str, uri: &str) -> bool {
    STANDARD_NAMESPACES.iter().any(|standard| {
        standard.prefix == prefix && uri != standard.transitional && standard.strict != Some(uri)
    })
}

/// Strict files name a shape and what is in it in the namespace of `wp` and its text in that of
/// `wne`. Gives such an `element` of a drawing that is one shape the name it has in every other file.
fn name_strict_shape(element: &mut XmlElement, ancestors: &[XmlElement]) {
    let Some((prefix @ ("wp" | "wne"), local)) = element.name.split_once(':') else {
        return;
    };
    let Some(parent) = ancestors.last().map(|parent| parent.name.as_str()) else {
        return;
    };
    let name = match (parent, prefix, local) {
        ("wps:txbx", "wne", "txbxContent") => "w:txbxContent".to_owned(),
        ("a:graphicData", "wp", "wsp") => "wps:wsp".to_owned(),
        (parent, "wp", local) if namespace_prefix(parent) == Some("wps") => format!("wps:{local}"),
        _ => return,
    };
    let address = |prefix: &str| {
        let declaration = format!("xmlns:{prefix}");
        std::iter::once(&*element)
            .chain(ancestors.iter().rev())
            .find_map(|scope| scope.attributes.get(&declaration))
            .map(String::as_str)
    };
    // The text is that of a Strict shape only where `wp` is Strict too.
    let strict = address("wp") == strict_namespace(namespaces::WP)
        && (prefix == "wp"
            || address(prefix) == Some("http://schemas.microsoft.com/office/word/2006/wordml"));
    if strict {
        element.name = name;
    }
}

fn scope_name_matching(element: &mut XmlElement, open: &mut [XmlElement], local_names: &mut bool) {
    if !*local_names && rebinds_a_standard_prefix(element) {
        *local_names = true;
        for ancestor in open.iter_mut() {
            ancestor.matches_local_names = true;
        }
    }
    element.matches_local_names = *local_names;
}

fn match_local_names(roots: &mut [XmlElement]) {
    let mut pending: Vec<&mut XmlElement> = roots.iter_mut().collect();
    while let Some(element) = pending.pop() {
        element.matches_local_names = true;
        pending.extend(element.children.iter_mut().filter_map(|child| match child {
            XmlNode::Element(child) => Some(child),
            _ => None,
        }));
    }
}

/// Whether a markup compatibility attribute holds a list of prefixes or prefixed names.
pub(crate) fn lists_prefixes(local: &str) -> bool {
    matches!(
        local,
        "Ignorable"
            | "MustUnderstand"
            | "Requires"
            | "ProcessContent"
            | "PreserveElements"
            | "PreserveAttributes"
    )
}

pub(crate) fn canonical_namespace(prefix: &str) -> Option<&'static str> {
    if !crate::serializer::parts::is_story_root_prefix(prefix) {
        return None;
    }
    STANDARD_NAMESPACES
        .iter()
        .find(|standard| standard.prefix == prefix)
        .map(|standard| standard.transitional)
}

fn is_bookmark_boundary(element: &XmlElement) -> bool {
    matches!(element.local_name(), "bookmarkStart" | "bookmarkEnd")
}

fn retain_replayed_namespace_aliases(
    element: &mut XmlElement,
    ancestors: &[XmlElement],
    holds_bookmark: bool,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), ParseError> {
    if ancestors
        .iter()
        .rev()
        .find(|ancestor| {
            !ancestor.matches_name("w", "customXml") && !ancestor.matches_name("w", "smartTag")
        })
        .is_some_and(|parent| crate::block::is_block_bookmark(parent, element))
    {
        return retain_bookmark_bindings(element, ancestors, part, budget);
    }
    let table_properties = is_kept_table_property(element, ancestors.last());
    let alias = if table_properties
        || is_aliased_table_property(element, ancestors)
        || element.matches_name("w", "ffData")
    {
        normalize_kept_names(element, ancestors)
    } else {
        None
    };
    let kept = element.name == "w:ffData" || table_properties;
    let row = element.name == "w:tr" && !element.attributes.is_empty();
    let smart_art =
        element.local_name() == "drawing" && crate::smart_art::is_smart_art_drawing(element);
    let smart_art_run = element.local_name() == "r"
        && element.child_elements().any(|child| {
            child.local_name() == "drawing" && crate::smart_art::is_smart_art_drawing(child)
        });
    let drawing = matches!(element.local_name(), "drawing" | "AlternateContent");
    let bookmarked_drawing =
        drawing && holds_bookmark && crate::text_box::has_bookmarked_text_box(element);
    let text_box_drawing =
        drawing && !bookmarked_drawing && crate::text_box::contains_text_box(element);
    if !row
        && !smart_art
        && !smart_art_run
        && !bookmarked_drawing
        && !text_box_drawing
        && !matches!(element.local_name(), "pict" | "object")
        && !kept
    {
        return Ok(());
    }
    let mut bindings = IndexMap::new();
    for ancestor in ancestors {
        for (name, value) in &ancestor.attributes {
            if name == "xmlns" || name.starts_with("xmlns:") {
                let prefix = name.strip_prefix("xmlns:").unwrap_or("");
                if canonical_namespace(prefix) == Some(value.as_str())
                    || (kept && prefix == "w" && is_wordprocessing(Some(value.as_str())))
                {
                    bindings.shift_remove(name.as_str());
                } else {
                    bindings.insert(name.as_str(), value.as_str());
                }
            }
        }
    }
    if (row || text_box_drawing)
        && let Some(root) = ancestors.first()
        && matches!(root.name.as_str(), "w:document" | "w:hdr" | "w:ftr")
    {
        bindings.retain(|name, value| {
            let prefix = name.strip_prefix("xmlns:").unwrap_or("");
            crate::serializer::parts::is_story_root_prefix(prefix)
                || root.attributes.get(*name).map(String::as_str) != Some(*value)
        });
    }
    if bindings.is_empty() {
        return Ok(());
    }
    let mut used_prefixes = std::collections::HashSet::new();
    let mut pending = vec![&*element];
    while let Some(node) = pending.pop() {
        used_prefixes.insert(node.namespace_prefix().unwrap_or("").to_owned());
        for (name, value) in &node.attributes {
            if lists_prefixes(local_name(name)) {
                for token in value.split_whitespace() {
                    used_prefixes.insert(
                        token
                            .split_once(':')
                            .map_or(token, |(prefix, _)| prefix)
                            .to_owned(),
                    );
                }
            }
            if let Some((prefix, _)) = name.split_once(':')
                && prefix != "xmlns"
            {
                used_prefixes.insert(prefix.to_owned());
            }
            if kept
                && !name.starts_with("xmlns")
                && let Some(prefix) = value_prefix(value)
            {
                used_prefixes.insert(prefix.to_owned());
            }
        }
        if !row {
            pending.extend(
                node.child_elements()
                    .filter(|child| !smart_art_run || child.local_name() != "drawing"),
            );
        }
    }
    let mut attribute_bytes: usize = element
        .attributes
        .iter()
        .map(|(key, value)| key.len() + value.len())
        .sum();
    let alias = alias.map(|prefix| format!("xmlns:{prefix}"));
    for (name, value) in bindings {
        let name = if name == "xmlns:w" {
            alias.as_deref().unwrap_or(name)
        } else {
            name
        };
        let prefix = name.strip_prefix("xmlns:").unwrap_or("");
        if !used_prefixes.contains(prefix) || element.attributes.contains_key(name) {
            continue;
        }
        attribute_bytes += name.len() + value.len();
        if element.attributes.len() >= budget.limits.max_attributes_per_element
            || attribute_bytes > budget.limits.max_attribute_bytes
        {
            return Err(ParseError::ResourceLimit {
                kind: if row {
                    "rowNamespaceAliases"
                } else {
                    "drawingNamespaceAliases"
                },
                part: part.to_owned(),
            });
        }
        budget.charge_text(name.len() + value.len(), part)?;
        element.attributes.insert(name.to_owned(), value.to_owned());
    }
    Ok(())
}

fn namespace_declaration<'a>(
    (name, value): (&'a String, &'a String),
) -> Option<(&'a str, &'a str)> {
    match name.strip_prefix("xmlns") {
        Some("") => Some(("", value.as_str())),
        Some(rest) => rest
            .strip_prefix(':')
            .map(|prefix| (prefix, value.as_str())),
        None => None,
    }
}

fn is_wordprocessing(namespace: Option<&str>) -> bool {
    namespace.is_some_and(|namespace| {
        namespace == namespaces::W || strict_namespace(namespaces::W) == Some(namespace)
    })
}

fn resolve<'a>(scope: &[(&'a str, &'a str)], prefix: &str) -> Option<&'a str> {
    scope
        .iter()
        .rev()
        .find(|(declared, _)| *declared == prefix)
        .map(|(_, namespace)| *namespace)
}

fn declares_foreign_w(element: &XmlElement) -> bool {
    element
        .attributes
        .get("xmlns:w")
        .is_some_and(|namespace| !is_wordprocessing(Some(namespace.as_str())))
        || element.child_elements().any(declares_foreign_w)
}

/// Whether `element` is a table property that a table keeps as source XML.
fn is_kept_table_property(element: &XmlElement, parent: Option<&XmlElement>) -> bool {
    parent.is_some_and(|parent| {
        (element.matches_name("w", "tblPrEx") && parent.matches_name("w", "tr"))
            || (element.matches_name("w", "tblGridChange") && parent.matches_name("w", "tblGrid"))
    })
}

fn is_aliased_table_property(element: &XmlElement, ancestors: &[XmlElement]) -> bool {
    if element.namespace_prefix() == Some("w") {
        return false;
    }
    match (
        element.local_name(),
        ancestors.last().map(XmlElement::local_name),
    ) {
        ("tcPr", Some("tc")) | ("trPr", Some("tr")) | ("tblPr", Some("tbl")) => true,
        ("gridCol", Some("tblGrid")) => ancestors
            .iter()
            .rev()
            .nth(1)
            .is_some_and(|table| table.local_name() == "tbl"),
        _ => false,
    }
}

/// A prefix that cannot shadow a binding inherited by or declared inside a kept fragment.
fn free_table_prefix(element: &XmlElement, scope: &[(&str, &str)]) -> String {
    let mut used: std::collections::HashSet<_> = scope.iter().map(|(prefix, _)| *prefix).collect();
    let mut pending = vec![element];
    while let Some(node) = pending.pop() {
        used.extend(
            node.attributes
                .keys()
                .filter_map(|name| name.strip_prefix("xmlns:")),
        );
        pending.extend(node.child_elements());
    }
    (0..)
        .map(|index| format!("wx{index}"))
        .find(|prefix| !used.contains(prefix.as_str()))
        .unwrap()
}

/// Rewrites WordprocessingML names to `w`, returning the alias for any displaced binding.
fn normalize_kept_names(element: &mut XmlElement, ancestors: &[XmlElement]) -> Option<String> {
    let scope: Vec<(&str, &str)> = ancestors
        .iter()
        .flat_map(|ancestor| ancestor.attributes.iter())
        .filter_map(namespace_declaration)
        .collect();
    let own: Vec<(&str, &str)> = scope
        .iter()
        .copied()
        .chain(element.attributes.iter().filter_map(namespace_declaration))
        .collect();
    if !is_wordprocessing(resolve(&own, element.namespace_prefix().unwrap_or(""))) {
        return None;
    }
    let bound = resolve(&scope, "w");
    let conflict =
        bound.is_some_and(|uri| !is_wordprocessing(Some(uri))) || declares_foreign_w(element);
    if element.local_name() == "ffData" && (bound.is_none() || conflict) {
        return None;
    }
    let alias = conflict.then(|| free_table_prefix(element, &scope));
    let mut scope: Vec<(String, String)> = scope
        .into_iter()
        .map(|(prefix, namespace)| (prefix.to_owned(), namespace.to_owned()))
        .collect();
    let mut kept = std::collections::HashSet::new();
    collect_value_prefixes(element, &mut kept);
    rename_wordprocessing_names(element, &mut scope, &kept, alias.as_deref());
    alias
}

/// The prefix an attribute value names a QName with, as `xsi:type="q:CT_FFData"` does.
fn value_prefix(value: &str) -> Option<&str> {
    let (prefix, _) = value.split_once(':')?;
    let qualified = !prefix.is_empty()
        && prefix
            .chars()
            .all(|c| c.is_alphanumeric() || matches!(c, '_' | '-' | '.'));
    qualified.then_some(prefix)
}

fn collect_value_prefixes(element: &XmlElement, prefixes: &mut std::collections::HashSet<String>) {
    for (name, value) in &element.attributes {
        if namespace_declaration((name, value)).is_none()
            && let Some(prefix) = value_prefix(value)
        {
            prefixes.insert(prefix.to_owned());
        }
    }
    for child in element.child_elements() {
        collect_value_prefixes(child, prefixes);
    }
}

fn bound_to_wordprocessing(scope: &[(String, String)], prefix: &str) -> bool {
    is_wordprocessing(
        scope
            .iter()
            .rev()
            .find(|(declared, _)| declared == prefix)
            .map(|(_, namespace)| namespace.as_str()),
    )
}

fn remap_prefix(value: &str, alias: &str) -> String {
    if value == "w" {
        alias.to_owned()
    } else if let Some(local) = value.strip_prefix("w:") {
        format!("{alias}:{local}")
    } else {
        value.to_owned()
    }
}

fn rename_wordprocessing_names(
    element: &mut XmlElement,
    scope: &mut Vec<(String, String)>,
    kept: &std::collections::HashSet<String>,
    alias: Option<&str>,
) {
    let declared = scope.len();
    scope.extend(
        element
            .attributes
            .iter()
            .filter_map(namespace_declaration)
            .map(|(prefix, namespace)| (prefix.to_owned(), namespace.to_owned())),
    );
    let current: &[(String, String)] = scope;
    let displaced = alias.filter(|_| !bound_to_wordprocessing(current, "w"));
    if bound_to_wordprocessing(current, element.namespace_prefix().unwrap_or("")) {
        element.name = format!("w:{}", element.local_name());
    } else if let Some(alias) = displaced
        && element.namespace_prefix() == Some("w")
    {
        element.name = remap_prefix(&element.name, alias);
    }
    element.attributes = std::mem::take(&mut element.attributes)
        .into_iter()
        .filter(|(name, value)| match namespace_declaration((name, value)) {
            Some((prefix, namespace)) => {
                !is_wordprocessing(Some(namespace)) || kept.contains(prefix)
            }
            None => true,
        })
        .map(|(name, mut value)| {
            if let Some(alias) = displaced {
                if name == "xmlns:w" {
                    return (format!("xmlns:{alias}"), value);
                }
                if lists_prefixes(local_name(&name)) {
                    value = value
                        .split_whitespace()
                        .map(|token| remap_prefix(token, alias))
                        .collect::<Vec<_>>()
                        .join(" ");
                } else if name.ends_with(":type") && value.starts_with("w:") {
                    value = remap_prefix(&value, alias);
                }
                if name.starts_with("w:") {
                    return (remap_prefix(&name, alias), value);
                }
            }
            let renamed = name
                .split_once(':')
                .filter(|(prefix, _)| {
                    !matches!(*prefix, "xml" | "xmlns") && bound_to_wordprocessing(current, prefix)
                })
                .map(|(_, local)| format!("w:{local}"));
            (renamed.unwrap_or(name), value)
        })
        .collect();
    for child in &mut element.children {
        if let XmlNode::Element(child) = child {
            rename_wordprocessing_names(child, scope, kept, alias);
        }
    }
    scope.truncate(declared);
}

/// Records, beside the exact source slice, the bindings a block bookmark needs
/// when it is replayed on its own: every prefix it uses whose in-scope binding
/// is not that prefix's standard namespace.
fn retain_bookmark_bindings(
    element: &mut XmlElement,
    ancestors: &[XmlElement],
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<(), ParseError> {
    let Some(source) = &element.bookmark_xml else {
        return Ok(());
    };
    let mut prefixes = Vec::new();
    for name in
        std::iter::once(element.name.as_str()).chain(element.attributes.keys().map(String::as_str))
    {
        if let Some((prefix, _)) = name.split_once(':')
            && !matches!(prefix, "xml" | "xmlns")
            && !element.attributes.contains_key(&format!("xmlns:{prefix}"))
            && !prefixes.contains(&prefix)
        {
            prefixes.push(prefix);
        }
    }
    let story_root = ancestors
        .first()
        .filter(|root| matches!(root.name.as_str(), "w:document" | "w:hdr" | "w:ftr"));
    let mut bindings = String::new();
    for prefix in prefixes {
        let declaration = format!("xmlns:{prefix}");
        let Some((depth, namespace)) =
            ancestors
                .iter()
                .enumerate()
                .rev()
                .find_map(|(depth, ancestor)| {
                    ancestor
                        .attributes
                        .get(&declaration)
                        .map(|value| (depth, value))
                })
        else {
            continue;
        };
        let identity = element.attributes.keys().any(|name| {
            name.split_once(':')
                .is_some_and(|(used, local)| used == prefix && matches!(local, "id" | "name"))
        });
        if canonical_namespace(prefix) == Some(namespace.as_str())
            || (depth == 0
                && story_root.is_some()
                && !identity
                && !crate::serializer::parts::is_story_root_prefix(prefix))
        {
            continue;
        }
        budget.charge_text(declaration.len() + namespace.len(), part)?;
        bindings.push(' ');
        bindings.push_str(&declaration);
        bindings.push_str("=\"");
        escape_attribute(namespace, &mut bindings);
        bindings.push('"');
    }
    if bindings.is_empty() {
        return Ok(());
    }
    if element.attributes.len() >= budget.limits.max_attributes_per_element {
        return Err(ParseError::ResourceLimit {
            kind: "bookmarkNamespaceAliases",
            part: part.to_owned(),
        });
    }
    let tag = crate::serializer::splice::root_tag(source)
        .ok_or_else(|| ParseError::Canonical("invalid block bookmark".to_owned()))?;
    let mut replay = source.clone();
    let close = tag.range.end - if tag.empty { 2 } else { 1 };
    let at = replay[..close].trim_end().len();
    replay.insert_str(at, &bindings);
    element.bookmark_replay_xml = Some(replay);
    Ok(())
}

fn retain_bookmark_xml(element: &mut XmlElement, xml: &[u8], start: usize, end: usize) {
    if matches!(element.name.as_str(), "w:bookmarkStart" | "w:bookmarkEnd") {
        element.bookmark_xml = std::str::from_utf8(&xml[start..end])
            .ok()
            .map(str::to_owned);
    }
}

fn decode_element(
    reader: &Reader<&[u8]>,
    start: BytesStart<'_>,
    part: &str,
    budget: &mut ParseBudget<'_>,
) -> Result<XmlElement, ParseError> {
    let name = reader
        .decoder()
        .decode(start.name().as_ref())
        .map_err(|error| malformed(reader, part, error))?
        .into_owned();
    budget.charge_text(name.len(), part)?;

    let mut attributes = IndexMap::new();
    let mut attribute_bytes = 0usize;
    for (index, attribute) in start.attributes().enumerate() {
        if index >= budget.limits.max_attributes_per_element {
            return Err(ParseError::ResourceLimit {
                kind: "attributesPerElement",
                part: part.to_owned(),
            });
        }
        let attribute = attribute.map_err(|error| malformed(reader, part, error))?;
        if attribute.value.contains(&b'<') {
            return Err(ParseError::MalformedXml {
                part: part.to_owned(),
                offset: reader.buffer_position(),
                message: "unescaped '<' in attribute value".to_owned(),
            });
        }
        let key = reader
            .decoder()
            .decode(attribute.key.as_ref())
            .map_err(|error| malformed(reader, part, error))?
            .into_owned();
        // Deliberately NOT decoded_and_normalized_value(): normalization folds
        // whitespace in attribute values, which would break byte-faithful round-trips.
        #[allow(deprecated)]
        let value = attribute
            .decode_and_unescape_value(reader.decoder())
            .map_err(|error| malformed(reader, part, error))?
            .into_owned();
        attribute_bytes = attribute_bytes
            .checked_add(key.len() + value.len())
            .ok_or_else(|| ParseError::ResourceLimit {
                kind: "attributeBytes",
                part: part.to_owned(),
            })?;
        if attribute_bytes > budget.limits.max_attribute_bytes {
            return Err(ParseError::ResourceLimit {
                kind: "attributeBytes",
                part: part.to_owned(),
            });
        }
        budget.charge_text(key.len() + value.len(), part)?;
        if attributes.insert(key.clone(), value).is_some() {
            return Err(ParseError::MalformedXml {
                part: part.to_owned(),
                offset: reader.buffer_position(),
                message: format!("duplicate attribute {key:?}"),
            });
        }
    }
    Ok(XmlElement {
        name,
        attributes,
        children: Vec::new(),
        paragraph_ordinal: None,
        para_id_attribute: None,
        bookmark_xml: None,
        bookmark_replay_xml: None,
        matches_local_names: false,
    })
}

fn append_element(
    element: XmlElement,
    stack: &mut [XmlElement],
    roots: &mut Vec<XmlElement>,
    part: &str,
) -> Result<(), ParseError> {
    if let Some(parent) = stack.last_mut() {
        parent.children.push(XmlNode::Element(element));
    } else {
        if !roots.is_empty() {
            return Err(ParseError::MalformedXml {
                part: part.to_owned(),
                offset: 0,
                message: "multiple root elements".to_owned(),
            });
        }
        roots.push(element);
    }
    Ok(())
}

fn append_text_node(
    node: XmlNode,
    stack: &mut [XmlElement],
    part: &str,
    offset: u64,
) -> Result<(), ParseError> {
    if let Some(parent) = stack.last_mut() {
        if let XmlNode::Text(text) = &node
            && let Some(XmlNode::Text(previous)) = parent.children.last_mut()
        {
            // Adjacent decoded text forms one DOM text node.
            previous.push_str(text);
            return Ok(());
        }
        parent.children.push(node);
        return Ok(());
    }
    let text = match &node {
        XmlNode::Text(text) | XmlNode::CData(text) => text,
        XmlNode::Element(_) => unreachable!(),
    };
    if text.trim().is_empty() {
        return Ok(());
    }
    Err(ParseError::MalformedXml {
        part: part.to_owned(),
        offset,
        message: "text outside the root element".to_owned(),
    })
}

fn malformed(reader: &Reader<&[u8]>, part: &str, error: impl ToString) -> ParseError {
    ParseError::MalformedXml {
        part: part.to_owned(),
        offset: reader.buffer_position(),
        message: error.to_string(),
    }
}

pub(crate) fn escape_stray_ampersands(xml: &[u8]) -> std::borrow::Cow<'_, [u8]> {
    // Stray ampersands are repaired only in UTF-8 or ASCII input.
    let mut output: Option<Vec<u8>> = None;
    let mut start = 0;
    let mut semicolon = 0;
    let mut aside = 0..0;
    for index in memchr::memchr_iter(b'&', xml) {
        if semicolon <= index {
            semicolon =
                memchr::memchr(b';', &xml[index..]).map_or(xml.len(), |offset| index + offset);
        }
        if semicolon < xml.len() && is_entity_body(&xml[index + 1..semicolon]) {
            continue;
        }
        while aside.end <= index && aside.start < xml.len() {
            aside = next_aside(xml, aside.end);
        }
        if aside.contains(&index) {
            continue;
        }
        let output = output.get_or_insert_with(|| Vec::with_capacity(xml.len()));
        output.extend_from_slice(&xml[start..index]);
        output.extend_from_slice(b"&amp;");
        start = index + 1;
    }
    if let Some(mut output) = output {
        output.extend_from_slice(&xml[start..]);
        std::borrow::Cow::Owned(output)
    } else {
        std::borrow::Cow::Borrowed(xml)
    }
}

/// The first comment, processing instruction or CDATA section of `xml` from `from` on, or its end.
/// A `&` in one stands for itself.
fn next_aside(xml: &[u8], from: usize) -> std::ops::Range<usize> {
    for offset in memchr::memchr_iter(b'<', &xml[from..]) {
        let start = from + offset;
        let rest = &xml[start..];
        let terminator: &[u8] = if rest.starts_with(b"<!--") {
            b"-->"
        } else if rest.starts_with(b"<![CDATA[") {
            b"]]>"
        } else if rest.starts_with(b"<?") {
            b"?>"
        } else {
            continue;
        };
        let end = memchr::memmem::find(rest, terminator);
        return start..end.map_or(xml.len(), |end| start + end + terminator.len());
    }
    xml.len()..xml.len()
}

pub(crate) fn is_legal_xml_character(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{A}' | '\u{D}')
        || matches!(character as u32, 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

/// The bytes between `&` and `;`.
fn is_entity_body(body: &[u8]) -> bool {
    if let Some(decimal) = body.strip_prefix(b"#") {
        if let Some(hex) = decimal
            .strip_prefix(b"x")
            .or_else(|| decimal.strip_prefix(b"X"))
        {
            return !hex.is_empty() && hex.iter().all(u8::is_ascii_hexdigit);
        }
        return !decimal.is_empty() && decimal.iter().all(u8::is_ascii_digit);
    }
    body.first().is_some_and(u8::is_ascii_alphabetic)
        && body
            .iter()
            .all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-' | b'.' | b':'))
}

pub fn local_name(name: &str) -> &str {
    name.split_once(':').map_or(name, |(_, local)| local)
}

pub fn namespace_prefix(name: &str) -> Option<&str> {
    name.split_once(':').map(|(prefix, _)| prefix)
}

/// Parse twips or an OOXML universal measure into whole twips.
pub(crate) fn parse_twips_measure(value: &str, signed: bool) -> Option<f64> {
    let trimmed = value.trim_matches([' ', '\t', '\r', '\n']);
    let unit = [
        ("mm", 1440.0 / 25.4),
        ("cm", 1440.0 / 2.54),
        ("in", 1440.0),
        ("pt", 20.0),
        ("pc", 240.0),
        ("pi", 240.0),
    ]
    .into_iter()
    .find_map(|(suffix, scale)| trimmed.strip_suffix(suffix).map(|number| (number, scale)));
    let Some((number, scale)) = unit else {
        let value = if let Some((integer, fraction)) = trimmed.split_once('.') {
            if fraction.is_empty() || !fraction.bytes().all(|byte| byte.is_ascii_digit()) {
                return None;
            }
            integer
        } else {
            trimmed
        };
        let digits = value.strip_prefix(['+', '-']).unwrap_or(value);
        if digits.is_empty() || !digits.bytes().all(|byte| byte.is_ascii_digit()) {
            return None;
        }
        return if signed {
            value.parse::<f64>().ok().filter(|value| value.is_finite())
        } else {
            value.parse::<u64>().ok().map(|value| value as f64)
        };
    };
    let digits = if signed {
        number.strip_prefix('-').unwrap_or(number)
    } else {
        number
    };
    let (integer, fraction) = digits
        .split_once('.')
        .map_or((digits, None), |(a, b)| (a, Some(b)));
    if integer.is_empty()
        || !integer.bytes().all(|byte| byte.is_ascii_digit())
        || fraction
            .is_some_and(|part| part.is_empty() || !part.bytes().all(|byte| byte.is_ascii_digit()))
    {
        return None;
    }
    let twips = number.parse::<f64>().ok()? * scale;
    twips.is_finite().then(|| twips.round())
}

pub(crate) fn parse_javascript_integer_prefix(value: &str) -> Option<f64> {
    let value = value.trim_start();
    let bytes = value.as_bytes();
    let mut end = usize::from(matches!(bytes.first(), Some(b'+' | b'-')));
    let start = end;
    while matches!(bytes.get(end), Some(byte) if byte.is_ascii_digit()) {
        end += 1;
    }
    if end == start {
        return None;
    }
    value[..end]
        .parse::<f64>()
        .ok()
        .filter(|value| value.is_finite())
}

fn escape_text(value: &str, output: &mut String) {
    for character in value.chars() {
        match character {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            _ => output.push(character),
        }
    }
}

fn escape_attribute(value: &str, output: &mut String) {
    for character in value.chars() {
        match character {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            '"' => output.push_str("&quot;"),
            '\'' => output.push_str("&apos;"),
            _ => output.push(character),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn row_attributes_retain_local_namespace_bindings() {
        let document = parse(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:root" xmlns:bofx="urn:root"><w:body><w:tbl xmlns:x="urn:table"><w:tr x:keep="1" bofx:keep="2"/></w:tbl></w:body></w:document>"#,
        )
        .unwrap();
        let row = document
            .root()
            .unwrap()
            .child("w", "body")
            .unwrap()
            .child("w", "tbl")
            .unwrap()
            .child("w", "tr")
            .unwrap();
        assert_eq!(
            row.attributes.get("xmlns:x").map(String::as_str),
            Some("urn:table")
        );
        assert!(!row.attributes.contains_key("xmlns:bofx"));
        assert!(!row.attributes.contains_key("xmlns:w"));
    }

    #[test]
    fn note_and_comment_rows_retain_root_namespace_bindings() {
        for root in ["footnotes", "endnotes", "comments"] {
            let document = parse(&format!(
                r#"<w:{root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:root"><w:tr x:keep="1"/></w:{root}>"#,
            ))
            .unwrap();
            let row = document.root().unwrap().child("w", "tr").unwrap();
            assert_eq!(
                row.attributes.get("xmlns:x").map(String::as_str),
                Some("urn:root")
            );
        }
    }

    #[test]
    fn row_attributes_retain_rebound_root_prefixes() {
        let document = parse(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="urn:custom"><w:tr w14:keep="1"/></w:document>"#,
        )
        .unwrap();
        let row = document.root().unwrap().child("w", "tr").unwrap();
        assert_eq!(
            row.attributes.get("xmlns:w14").map(String::as_str),
            Some("urn:custom")
        );
    }

    #[test]
    fn parses_on_off_values() {
        for (value, expected) in [
            ("1", Some(true)),
            ("true", Some(true)),
            ("on", Some(true)),
            ("ON", Some(true)),
            ("0", Some(false)),
            ("false", Some(false)),
            ("off", Some(false)),
            ("FALSE", Some(false)),
            ("Off", Some(false)),
            (" \tTrUe\r\n", Some(true)),
            (" off ", Some(false)),
            ("garbage", None),
            ("", None),
            ("   ", None),
        ] {
            assert_eq!(parse_on_off(value), expected, "{value:?}");
        }
    }

    #[test]
    fn contextual_spacing_reads_only_word_val_aliases_in_scope() {
        for uri in [namespaces::W, strict_namespace(namespaces::W).unwrap()] {
            let xml = format!(
                r#"<w:pPr xmlns:x="{uri}">
                    <w:contextualSpacing x:val="0"/>
                    <w:contextualSpacing x:val="off"></w:contextualSpacing>
                    <w:contextualSpacing xmlns:x="urn:other" x:val="0"/>
                    <w:contextualSpacing w:val="1" x:val="0"/>
                    <w:contextualSpacing xmlns:w="urn:other" x:val="0"/>
                    <w:contextualSpacing xmlns:w="{uri}" x:val="0"/>
                    <w:keepNext x:val="0"/>
                    <w:pPr xmlns:x="urn:other">
                        <w:contextualSpacing x:val="0"/>
                        <w:contextualSpacing xmlns:x="{uri}" x:val="0"/>
                    </w:pPr>
                </w:pPr>"#
            );
            let doc = parse(&xml).unwrap();
            let root = doc.root().unwrap();
            let flags = |parent: &XmlElement| {
                parent
                    .children_named("w", "contextualSpacing")
                    .map(|child| child.parse_boolean("w"))
                    .collect::<Vec<_>>()
            };
            assert_eq!(flags(root), [false, false, true, true, true, false]);
            assert!(root.child("w", "keepNext").unwrap().parse_boolean("w"));
            assert_eq!(flags(root.child("w", "pPr").unwrap()), [true, false]);
        }
    }

    #[test]
    fn parses_boolean_attributes() {
        let doc = parse(
            r#"<w:spacing w:beforeAutospacing=" On " w:afterAutospacing="off" invalid="garbage"/>"#,
        )
        .unwrap();
        let root = doc.root().unwrap();
        assert_eq!(
            root.parse_boolean_attribute(Some("w"), "beforeAutospacing"),
            Some(true)
        );
        assert_eq!(
            root.parse_boolean_attribute(Some("w"), "afterAutospacing"),
            Some(false)
        );
        assert_eq!(root.parse_boolean_attribute(None, "invalid"), None);
        assert_eq!(root.parse_boolean_attribute(None, "missing"), None);
    }

    #[test]
    fn a_measure_with_a_unit_reads_as_the_bare_number_of_other_files() {
        for (with_unit, name, bare) in [
            (r#"<w:spacing w:line="12.95pt"/>"#, "line", 259.0),
            (r#"<w:spacing w:after="8pt"/>"#, "after", 160.0),
            (r#"<w:spacing w:val="-1pt"/>"#, "val", -20.0),
            (r#"<w:ind w:hanging="0.25in"/>"#, "hanging", 360.0),
            (r#"<w:ind w:start="1.27cm"/>"#, "start", 720.0),
            (r#"<w:tab w:pos="467.50pt"/>"#, "pos", 9350.0),
            (r#"<w:tcW w:w="155.85pt"/>"#, "w", 3117.0),
            (r#"<w:tblW w:w="50%"/>"#, "w", 2500.0),
            (r#"<w:tblW w:w="33.3%"/>"#, "w", 1665.0),
            (r#"<w:sz w:val="11pt"/>"#, "val", 22.0),
            (r#"<w:szCs w:val="10.5pt"/>"#, "val", 21.0),
            (r#"<w:position w:val="-3pt"/>"#, "val", -6.0),
            (r#"<w:kern w:val="16pt"/>"#, "val", 32.0),
            (r#"<w:w w:val="90%"/>"#, "val", 90.0),
            (r#"<w:spacing w:line="259"/>"#, "line", 259.0),
            (r#"<w:spacing w:line="259.7"/>"#, "line", 259.0),
            (r#"<w:spacing w:line="24x"/>"#, "line", 24.0),
            (r#"<w:spacing w:line="24 "/>"#, "line", 24.0),
        ] {
            let document = parse(with_unit).unwrap();
            let read = document
                .root()
                .unwrap()
                .parse_numeric_attribute(Some("w"), name, 1.0);
            assert_eq!(read, Some(bare), "{with_unit}");
        }
        let plain = parse(r#"<a:ext cx="12pt"/>"#).unwrap();
        let read = plain
            .root()
            .unwrap()
            .parse_numeric_attribute(None, "cx", 1.0);
        assert_eq!(read, Some(12.0));
    }

    #[test]
    fn twips_measures_convert_supported_units_and_validate_the_entire_value() {
        for value in ["25.4mm", "2.54cm", "1in", "72pt", "6pc", "6pi"] {
            assert_eq!(parse_twips_measure(value, false), Some(1440.0), "{value}");
            assert_eq!(
                parse_twips_measure(&format!("-{value}"), true),
                Some(-1440.0)
            );
            assert_eq!(parse_twips_measure(&format!("-{value}"), false), None);
        }
        for (value, expected) in [
            ("1440", 1440.0),
            ("+1440", 1440.0),
            (" \t1440\r\n", 1440.0),
            ("0.5", 0.0),
            (" 1.5", 1.0),
            ("1.5 ", 1.0),
            ("  1.5 ", 1.0),
            ("+1.5", 1.0),
            (" 10mm ", 567.0),
            ("0.5pt", 10.0),
            ("0mm", 0.0),
        ] {
            assert_eq!(parse_twips_measure(value, false), Some(expected), "{value}");
        }
        assert_eq!(parse_twips_measure("-720", true), Some(-720.0));
        assert_eq!(parse_twips_measure("-720", false), None);
        assert_eq!(parse_twips_measure("+720.5", true), Some(720.0));
        assert_eq!(parse_twips_measure("+720.5", false), Some(720.0));
        assert_eq!(parse_twips_measure("-0.5", false), None);
        assert_eq!(parse_twips_measure("-0.5", true), Some(0.0));
        assert_eq!(parse_twips_measure("-1.25cm", true), Some(-709.0));
        for value in [
            "",
            "mm",
            ".5pt",
            "1.pt",
            "1.2.3pt",
            "+1pt",
            "1e2pt",
            "10px",
            "10PT",
            "10mmjunk",
            "10 mm",
            "NaN",
            "Infinity",
            "--1pt",
            "18446744073709551616",
        ] {
            assert_eq!(parse_twips_measure(value, false), None, "{value}");
        }
        assert_eq!(
            parse_twips_measure(&format!("{}in", "9".repeat(310)), true),
            None
        );
    }

    #[test]
    fn decimal_twips_keep_integer_magnitude_limits() {
        for length in [400, 10_000] {
            let value = format!("{}.5", "9".repeat(length));
            assert_eq!(parse_twips_measure(&value, true), None);
            assert_eq!(parse_twips_measure(&value, false), None);
        }
        let value = format!("850.{}", "9".repeat(10_000));
        for signed in [false, true] {
            assert_eq!(parse_twips_measure(&value, signed), Some(850.0));
            assert_eq!(parse_twips_measure(&format!("{value}x"), signed), None);
        }
        let max = format!("{}.99", u64::MAX);
        assert_eq!(parse_twips_measure(&max, false), Some(u64::MAX as f64));
        let overflow = "18446744073709551616.5";
        assert_eq!(parse_twips_measure(overflow, false), None);
        assert_eq!(parse_twips_measure(overflow, true), Some(2_f64.powi(64)));
    }

    #[test]
    fn retained_bookmark_xml_after_a_byte_order_mark_is_the_source_element() {
        let start = "<w:bookmarkStart w:id=\"0\" w:name=\"_Toc1\"/>";
        let end = "<w:bookmarkEnd w:id=\"0\"/>";
        let part = format!(
            "<w:document xmlns:w=\"urn:w\"><w:body>{start}<w:p/>{end}</w:body></w:document>"
        );
        for input in [part.clone(), format!("\u{feff}{part}")] {
            let document = parse(&input).unwrap();
            let retained: Vec<_> = document
                .root()
                .unwrap()
                .child_by_local_name("body")
                .unwrap()
                .child_elements()
                .filter_map(|element| element.bookmark_xml.as_deref())
                .collect();
            assert_eq!(retained, [start, end], "{input:?}");
        }
    }

    fn parse(input: &str) -> Result<XmlDocument, ParseError> {
        let limits = ParseLimits::default();
        parse_xml(
            input.as_bytes(),
            "word/test.xml",
            &mut ParseBudget::new(&limits),
        )
    }

    #[test]
    fn reads_as_written_accepts_unused_namespace_aliases_and_mc_names_by_uri() {
        for namespace in STANDARD_NAMESPACES.map(|standard| standard.transitional) {
            let xml = format!(
                "<w:document xmlns:w=\"{}\" xmlns:alias=\"{namespace}\"><w:body><w:p/></w:body></w:document>",
                namespaces::W
            );
            assert!(reads_as_written(xml.as_bytes()), "{xml}");
        }
        let default = format!(
            "<w:document xmlns:w=\"{}\" xmlns=\"http://schemas.microsoft.com/office/tasks/2019/documenttasks\"><w:body><w:p/></w:body></w:document>",
            namespaces::W
        );
        assert!(reads_as_written(default.as_bytes()));
        for prefix in ["ve", "wp14"] {
            for metadata in [String::new(), format!(" {prefix}:Ignorable=\"v\"")] {
                let xml = format!(
                    "<w:document xmlns:w=\"{}\" xmlns:{prefix}=\"{}\" xmlns:mc=\"{}\" xmlns:v=\"{}\"{metadata}><w:body><w:p><w:r><{prefix}:AlternateContent><{prefix}:Choice Requires=\"v\"><w:pict><v:shape/></w:pict></{prefix}:Choice><{prefix}:Fallback/></{prefix}:AlternateContent></w:r></w:p></w:body></w:document>",
                    namespaces::W,
                    namespaces::MC,
                    namespaces::MC,
                    namespaces::V
                );
                assert!(reads_as_written(xml.as_bytes()), "{xml}");
            }
        }
    }

    #[test]
    fn reads_as_written_only_plain_xml() {
        let w = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        let part = |body: &str| {
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<w:document {w}><w:body>{body}</w:body></w:document>"
            )
        };
        let paragraph = "<w:p w:rsidR='00A1'><w:r><w:t xml:space=\"preserve\">A &amp; B &#x41;&#66; ]] &gt; \u{e9} </w:t></w:r></w:p>";
        for xml in [
            part(paragraph),
            format!("\u{feff}{}", part(paragraph)),
            part(paragraph).replacen(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>",
                "<?xml version='1.0'?>",
                1,
            ),
            format!(
                "<w:document {w} xmlns=\"urn:x\" xmlns:mc=\"{}\"><w:body><mc:AlternateContent><mc:Choice Requires=\"x\"><p xmlns=\"\"/><x:p xmlns:x=\"urn:y\" x:a=\"1\" a=\"1\"/></mc:Choice></mc:AlternateContent></w:body></w:document>\n",
                namespaces::MC
            ),
            part("<w:p><w:r xml:space=\"preserve\"><w:t> a </w:t></w:r></w:p>"),
            part("<w:p><w:r><w:t>a  b</w:t></w:r></w:p>"),
            part("<w:p w:val=\"a\tb\r\nc\"/>"),
            part("<w:p>\r\n<w:r/>\r\n</w:p>"),
            part("<w:p><w:r><w:t>a\tb\r\nc&#10;d&#x9;e</w:t></w:r></w:p>"),
            part(
                "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"><w:fldData xml:space=\"preserve\">QUFB\r\nQk+/QkI=\r\n</w:fldData></w:fldChar></w:r></w:p>",
            ),
        ] {
            assert!(reads_as_written(xml.as_bytes()), "{xml}");
        }
        let declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
        for (case, xml) in [
            (
                "stray ampersand",
                part("<w:p><w:r><w:t>A & B</w:t></w:r></w:p>"),
            ),
            (
                "undefined entity",
                part("<w:p><w:r><w:t>A&nbsp;B</w:t></w:r></w:p>"),
            ),
            (
                "reference to a control",
                part("<w:p><w:r><w:t>&#1;</w:t></w:r></w:p>"),
            ),
            (
                "reference to a noncharacter",
                part("<w:p w:val=\"&#xFFFE;\"/>"),
            ),
            (
                "control character",
                part("<w:p><w:r><w:t>\u{1}</w:t></w:r></w:p>"),
            ),
            (
                "noncharacter",
                part("<w:p><w:r><w:t>\u{ffff}</w:t></w:r></w:p>"),
            ),
            (
                "declared encoding",
                part("").replace("UTF-8", "windows-1252"),
            ),
            (
                "declaration without a version",
                part("").replacen(declaration, "<?xml?>", 1),
            ),
            (
                "declaration without a version, with an encoding",
                part("").replacen(declaration, "<?xml encoding=\"UTF-8\"?>", 1),
            ),
            ("version 1.1", part("").replacen("1.0", "1.1", 1)),
            (
                "declaration fields out of order",
                part("").replacen(
                    declaration,
                    "<?xml version=\"1.0\" standalone=\"yes\" encoding=\"UTF-8\"?>",
                    1,
                ),
            ),
            ("space before the declaration", format!(" {}", part(""))),
            ("late declaration", part("<?xml version=\"1.0\"?>")),
            ("processing instruction", part("<?pi x?>")),
            ("empty processing instruction", part("<??>")),
            ("comment", part("<!-- note -->")),
            ("control character in a comment", part("<!--\u{1}-->")),
            (
                "CDATA section",
                part("<w:p><w:r><w:t><![CDATA[x]]></w:t></w:r></w:p>"),
            ),
            (
                "document type",
                part("").replacen("<w:document", "<!DOCTYPE w:document><w:document", 1),
            ),
            (
                "character data end",
                part("<w:p><w:r><w:t>A ]]> B</w:t></w:r></w:p>"),
            ),
            ("invalid attribute name", part("<w:p bad?=\"x\"/>")),
            ("non-ASCII name", part("<w:p\u{e9}/>")),
            (
                "attributes without space",
                part("<w:p w:a=\"1\"w:b=\"2\"/>"),
            ),
            ("less-than in a value", part("<w:p w:a=\"<\"/>")),
            ("duplicate attribute", part("<w:p w:a=\"1\" w:a=\"2\"/>")),
            (
                "duplicate expanded name",
                part("<w:p><w:r xmlns:y=\"urn:d\" xmlns:z=\"urn:d\" y:a=\"1\" z:a=\"2\"/></w:p>"),
            ),
            (
                "standard prefix bound to another namespace",
                part("<w:p xmlns:r=\"urn:unrelated\" r:id=\"1\"/>"),
            ),
            (
                "standard namespace under another prefix",
                part(&format!("<w:p xmlns:x=\"{}\" x:id=\"1\"/>", namespaces::R)),
            ),
            (
                "standard namespace as the default",
                part(&format!("<w:p xmlns=\"{}\"><r/></w:p>", namespaces::W)),
            ),
            (
                "element of another namespace in a w element",
                part("<w:p><x:r xmlns:x=\"urn:x\"/></w:p>"),
            ),
            ("unprefixed element in a w element", part("<w:p><r/></w:p>")),
            (
                "unprefixed attribute on a WordprocessingML element",
                part("<w:p val=\"1\"/>"),
            ),
            (
                "unprefixed ID on a WordprocessingML element",
                part("<w:bookmarkStart id=\"1\" w:name=\"b\"/>"),
            ),
            ("markup in a comment", part("<!-- <w:p/> -->")),
            ("double hyphen in a comment", part("<!-- a--b -->")),
            ("unclosed comment", part("<!-- a")),
            (
                "element in text",
                part("<w:p><w:r><w:t>a<w:b/></w:t></w:r></w:p>"),
            ),
            (
                "leading space without preserve",
                part("<w:p><w:r><w:t> a</w:t></w:r></w:p>"),
            ),
            (
                "leading referenced space without preserve",
                part("<w:p><w:r><w:t>&#x020;a</w:t></w:r></w:p>"),
            ),
            (
                "trailing referenced space without preserve",
                part("<w:p><w:r><w:delText>a&#32;</w:delText></w:r></w:p>"),
            ),
            (
                "preserve overridden by default",
                part(
                    "<w:p xml:space=\"preserve\"><w:r><w:t xml:space=\"default\">a </w:t></w:r></w:p>",
                ),
            ),
            ("carriage return in other text", part("<w:p>a\r</w:p>")),
            (
                "carriage return in field data that is no base64",
                part("<w:p><w:r><w:fldChar><w:fldData>a-b\r\n</w:fldData></w:fldChar></w:r></w:p>"),
            ),
            (
                "carriage return in the field data of another namespace",
                part("<w:p><x:fldData xmlns:x=\"urn:x\">QUFB\r\n</x:fldData></w:p>"),
            ),
            (
                "carriage return in other text beside field data",
                part(
                    "<w:p>a\r<w:r><w:fldChar><w:fldData>QUFB\r\n</w:fldData></w:fldChar></w:r></w:p>",
                ),
            ),
            ("unbound element", part("<x:p/>")),
            ("unbound attribute", part("<w:p x:a=\"1\"/>")),
            ("element with the xmlns prefix", part("<xmlns:p/>")),
            ("empty prefixed declaration", part("<w:p xmlns:x=\"\"/>")),
            ("declared xmlns", part("<w:p xmlns:xmlns=\"urn:x\"/>")),
            ("xml rebound", part("<w:p xmlns:xml=\"urn:x\"/>")),
            (
                "xml namespace on another prefix",
                part("<w:p xmlns:x=\"http://www.w3.org/XML/1998/namespace\"/>"),
            ),
            (
                "xmlns namespace as the default",
                part("<w:p xmlns=\"http://www.w3.org/2000/xmlns/\"/>"),
            ),
            (
                "reference in a declaration",
                part("<w:p xmlns:x=\"urn:&amp;\"/>"),
            ),
            ("mismatched end tag", part("<w:p></w:r>")),
            ("unclosed element", part("<w:p>")),
            ("second root", format!("{}<w:document {w}/>", part(""))),
            ("text after the root", format!("{}text", part(""))),
            ("reference after the root", format!("{}&amp;", part(""))),
        ] {
            assert!(!reads_as_written(xml.as_bytes()), "{case}");
            let copied = [
                "processing instruction",
                "comment",
                "CDATA section",
                "element of another namespace in a w element",
                "unprefixed element in a w element",
                "unprefixed attribute on a WordprocessingML element",
                "element in text",
                "leading space without preserve",
                "leading referenced space without preserve",
                "trailing referenced space without preserve",
                "preserve overridden by default",
            ];
            let kept = unusual_spots(xml.as_bytes()).is_some();
            assert_eq!(kept, copied.contains(&case), "{case}");
        }
        let mut latin1 = part("<w:p w:val=\"#\"/>").into_bytes();
        let at = latin1.iter().position(|&byte| byte == b'#').unwrap();
        latin1[at] = 0xE9;
        assert!(!reads_as_written(&latin1), "not UTF-8");
    }

    #[test]
    fn preserves_whitespace_repairs_stray_ampersands_and_supports_helpers() {
        let doc =
            parse("<w:p w:val=\"12px\"><w:r> left & right </w:r><w:r><![CDATA[<x>]]></w:r></w:p>")
                .unwrap();
        let root = doc.root().unwrap();
        assert!(root.matches_name("w", "p"));
        assert_eq!(
            root.parse_numeric_attribute(Some("w"), "val", 2.0),
            Some(24.0)
        );
        assert_eq!(root.text_content(), " left & right <x>");
        assert_eq!(root.children_named("w", "r").count(), 2);
        assert!(root.to_xml().contains(" left &amp; right "));
    }

    #[test]
    fn standard_prefixes_name_their_own_namespace_and_aliases_fall_back_to_local_names() {
        let doc = parse(concat!(
            r#"<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
            r#"xmlns:wx="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main">"#,
            r#"<w14:shadow w14:blurRad="1"/><w:shadow/><wx:pict/><s:p/></w:rPr>"#
        ))
        .unwrap();
        let root = doc.root().unwrap();
        assert_eq!(root.child("w", "shadow").unwrap().name, "w:shadow");
        assert_eq!(root.child("w14", "shadow").unwrap().name, "w14:shadow");
        assert_eq!(root.children_named("w", "shadow").count(), 1);
        assert_eq!(root.children_named("w14", "shadow").count(), 1);
        assert_eq!(root.find_deep("w", "pict").unwrap().name, "wx:pict");
        assert_eq!(root.find_deep("w", "p").unwrap().name, "s:p");
    }

    #[test]
    fn a_standard_prefix_bound_to_its_strict_namespace_still_names_its_own_namespace() {
        let doc = parse(concat!(
            r#"<w:rPr xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#,
            r#"<w14:shadow w14:blurRad="1"/><w:shadow/></w:rPr>"#
        ))
        .unwrap();
        let root = doc.root().unwrap();
        assert_eq!(root.child("w", "shadow").unwrap().name, "w:shadow");
        assert_eq!(root.child("w14", "shadow").unwrap().name, "w14:shadow");
        assert_eq!(root.children_named("w", "shadow").count(), 1);
        assert_eq!(root.children_named("w14", "shadow").count(), 1);
    }

    #[test]
    fn a_strict_part_declaring_strict_drawingml_keeps_prefixes_apart() {
        let doc = parse(concat!(
            r#"<w:rPr xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" "#,
            r#"xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#,
            r#"<w:shadow/><w14:shadow w14:blurRad="38100"/></w:rPr>"#
        ))
        .unwrap();
        let root = doc.root().unwrap();
        assert!(!root.matches_local_names);
        assert!(
            root.child_elements()
                .all(|child| !child.matches_local_names)
        );
        assert_eq!(root.child("w", "shadow").unwrap().name, "w:shadow");
        assert_eq!(root.child("w14", "shadow").unwrap().name, "w14:shadow");
        assert_eq!(root.children_named("w", "shadow").count(), 1);
    }

    #[test]
    fn strict_shape_names_are_read_inside_a_drawing_only() {
        let names = |wp: &str, graphic: &str| {
            let doc = parse(&format!(
                r#"<w:drawing xmlns:wp="{wp}" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"><wp:anchor><wp:extent/><a:graphic><a:graphicData>{graphic}</a:graphicData></a:graphic></wp:anchor><wne:txbxContent/></w:drawing>"#
            ))
            .unwrap();
            let mut names = Vec::new();
            let mut pending = vec![doc.root().unwrap()];
            while let Some(element) = pending.pop() {
                names.push(element.name.clone());
                pending.extend(element.child_elements());
            }
            names.retain(|name| !name.starts_with("a:"));
            names.sort_unstable();
            names
        };
        let shape = "<wp:wsp><wp:spPr/><wp:txbx><wne:txbxContent><w:p/></wne:txbxContent></wp:txbx></wp:wsp>";
        let outside = ["w:drawing", "wne:txbxContent", "wp:anchor", "wp:extent"];
        let sorted = |inside: &[&str]| {
            let mut all: Vec<_> = outside
                .iter()
                .chain(inside)
                .map(|name| name.to_string())
                .collect();
            all.sort_unstable();
            all
        };
        let strict = strict_namespace(namespaces::WP).unwrap();
        assert_eq!(
            names(strict, shape),
            sorted(&["w:p", "w:txbxContent", "wps:spPr", "wps:txbx", "wps:wsp"])
        );
        let kept = ["w:p", "wne:txbxContent", "wp:spPr", "wp:txbx", "wp:wsp"];
        assert_eq!(names(namespaces::WP, shape), sorted(&kept));
        let mut group = kept.to_vec();
        group.push("wp:wgp");
        assert_eq!(
            names(strict, &format!("<wp:wgp>{shape}</wp:wgp>")),
            sorted(&group)
        );
        let fill = r#"<wps:wsp><wps:spPr><wp:solidFill xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/main"/></wps:spPr></wps:wsp>"#;
        assert_eq!(
            names(strict, fill),
            sorted(&["wp:solidFill", "wps:spPr", "wps:wsp"])
        );
        let ordinary = "<wps:wsp><wps:txbx><wne:txbxContent/><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp>";
        assert_eq!(
            names(namespaces::WP, ordinary),
            sorted(&[
                "w:p",
                "w:txbxContent",
                "wne:txbxContent",
                "wps:txbx",
                "wps:wsp"
            ])
        );
    }

    #[test]
    fn every_standard_prefix_decides_its_strict_namespace() {
        for (index, standard) in STANDARD_NAMESPACES.iter().enumerate() {
            assert!(
                STANDARD_NAMESPACES[..index]
                    .iter()
                    .all(|earlier| earlier.prefix != standard.prefix),
                "{} is listed twice",
                standard.prefix
            );
            assert_eq!(strict_namespace(standard.transitional), standard.strict);
            let Some(strict) = standard.strict else {
                continue;
            };
            assert!(
                strict.starts_with("http://purl.oclc.org/ooxml/"),
                "{strict}"
            );
            assert_ne!(strict, standard.transitional);
            let xml = format!(
                r#"<x:rPr xmlns:x="{}" xmlns:{}="{strict}"><x:shadow/></x:rPr>"#,
                namespaces::W,
                standard.prefix
            );
            let doc = parse(&xml).unwrap();
            assert!(!doc.root().unwrap().matches_local_names, "{xml}");
        }
    }

    #[test]
    fn a_standard_prefix_bound_to_another_namespace_matches_local_names_across_the_part() {
        let doc = parse(concat!(
            r#"<w:document "#,
            r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
            r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#,
            r#"<w:rPr><w14:shadow/><w:shadow/></w:rPr><w14:body "#,
            r#"xmlns:w14="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<w14:p/></w14:body></w:document>"#
        ))
        .unwrap();
        let root = doc.root().unwrap();
        assert_eq!(root.child("w", "body").unwrap().name, "w14:body");
        assert_eq!(root.find_deep("w", "p").unwrap().name, "w14:p");
        let properties = root.child("w", "rPr").unwrap();
        assert_eq!(properties.children_named("w", "shadow").count(), 2);
    }

    fn is_entity_reference_scalar(input: &[u8]) -> bool {
        if input.len() < 3 || input[0] != b'&' {
            return false;
        }
        let Some(end) = input.iter().position(|byte| *byte == b';') else {
            return false;
        };
        if end < 2 {
            return false;
        }
        let body = &input[1..end];
        if let Some(decimal) = body.strip_prefix(b"#") {
            if let Some(hex) = decimal
                .strip_prefix(b"x")
                .or_else(|| decimal.strip_prefix(b"X"))
            {
                return !hex.is_empty() && hex.iter().all(u8::is_ascii_hexdigit);
            }
            return !decimal.is_empty() && decimal.iter().all(u8::is_ascii_digit);
        }
        body[0].is_ascii_alphabetic()
            && body.iter().all(|byte| {
                byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-' | b'.' | b':')
            })
    }

    fn escape_stray_ampersands_scalar(xml: &[u8]) -> std::borrow::Cow<'_, [u8]> {
        let mut output: Option<Vec<u8>> = None;
        let mut index = 0;
        while index < xml.len() {
            if xml[index] != b'&' || is_entity_reference_scalar(&xml[index..]) {
                if let Some(output) = &mut output {
                    output.push(xml[index]);
                }
                index += 1;
                continue;
            }
            let output = output.get_or_insert_with(|| xml[..index].to_vec());
            output.extend_from_slice(b"&amp;");
            index += 1;
        }
        output.map_or(std::borrow::Cow::Borrowed(xml), std::borrow::Cow::Owned)
    }

    #[test]
    fn ampersand_repair_matches_scalar_on_token_combinations() {
        const TOKENS: [&[u8]; 13] = [
            b"&", b";", b"#", b"&#", b"&#x", b"&#X", b"&a;", b"a", b"1", b"g", b".", b" ", b"\xff",
        ];
        for length in 0..=4 {
            for number in 0..TOKENS.len().pow(length) {
                let mut rest = number;
                let mut bytes = Vec::new();
                for _ in 0..length {
                    bytes.extend_from_slice(TOKENS[rest % TOKENS.len()]);
                    rest /= TOKENS.len();
                }
                let repaired = escape_stray_ampersands(&bytes);
                let scalar = escape_stray_ampersands_scalar(&bytes);
                let text = String::from_utf8_lossy(&bytes);
                assert_eq!(repaired, scalar, "{text:?}");
                assert_eq!(
                    matches!(repaired, std::borrow::Cow::Borrowed(_)),
                    matches!(scalar, std::borrow::Cow::Borrowed(_)),
                    "{text:?}"
                );
            }
        }
    }

    #[test]
    fn ampersand_repair_borrows_unchanged_bytes() {
        for xml in [
            "",
            "<w:t>plain text</w:t>",
            "雪 café 🦀",
            "&amp;",
            "&lt;&gt;&quot;&apos;&custom_name-1.a:b;",
            "&#0;&#65;&#1234567890;",
            "&#x0;&#xAf;&#X1F980;",
            "雪&amp;café&#65;🦀&#x1F980;",
        ] {
            let bytes = xml.as_bytes();
            let repaired = escape_stray_ampersands(bytes);
            assert_eq!(repaired.as_ref(), bytes, "{xml:?}");
            assert_eq!(
                repaired.as_ref(),
                escape_stray_ampersands_scalar(bytes).as_ref(),
                "{xml:?}"
            );
            assert!(matches!(repaired, std::borrow::Cow::Borrowed(_)));
            assert_eq!(repaired.as_ptr(), bytes.as_ptr());
        }
    }

    #[test]
    fn ampersand_repair_leaves_comments_instructions_and_cdata() {
        for (xml, expected) in [
            ("<a><![CDATA[b & c]]></a>", None),
            ("<a><!-- b & c --><?d e & f?></a>", None),
            (
                "<a>&<![CDATA[&]]>&<!-- <![CDATA[ & -->&</a>",
                Some("<a>&amp;<![CDATA[&]]>&amp;<!-- <![CDATA[ & -->&amp;</a>"),
            ),
        ] {
            let repaired = escape_stray_ampersands(xml.as_bytes());
            assert_eq!(repaired.as_ref(), expected.unwrap_or(xml).as_bytes());
            assert_eq!(
                matches!(repaired, std::borrow::Cow::Borrowed(_)),
                expected.is_none()
            );
        }
        let doc = parse("<w:p><![CDATA[a & b &amp; c]]></w:p>").unwrap();
        assert_eq!(doc.root().unwrap().text_content(), "a & b &amp; c");
    }

    #[test]
    fn ampersand_repair_matches_scalar_bytes() {
        for (xml, expected) in [
            ("&start", "&amp;start"),
            ("middle & text", "middle &amp; text"),
            ("end&", "end&amp;"),
            ("&", "&amp;"),
            ("&&", "&amp;&amp;"),
            ("&&amp;", "&amp;&amp;"),
            ("&amp;&&#65;&&#x41;&", "&amp;&amp;&#65;&amp;&#x41;&amp;"),
            ("text&amp", "text&amp;amp"),
            ("text&#", "text&amp;#"),
            ("text&#12", "text&amp;#12"),
            ("text&#x", "text&amp;#x"),
            ("text&#xAf", "text&amp;#xAf"),
            ("&amp;&incomplete", "&amp;&amp;incomplete"),
            ("&#;&\u{e9};&9name;", "&amp;#;&amp;\u{e9};&amp;9name;"),
            ("雪&café&&🦀&amp;終&", "雪&amp;café&amp;&amp;🦀&amp;終&amp;"),
        ] {
            let repaired = escape_stray_ampersands(xml.as_bytes());
            assert_eq!(repaired.as_ref(), expected.as_bytes(), "{xml:?}");
            assert_eq!(
                repaired.as_ref(),
                escape_stray_ampersands_scalar(xml.as_bytes()).as_ref(),
                "{xml:?}"
            );
            assert!(matches!(repaired, std::borrow::Cow::Owned(_)));
        }
        let bytes = [0xff, b'&', 0xfe, b'&', b'a', b'm', b'p', b';'];
        assert_eq!(
            escape_stray_ampersands(&bytes).as_ref(),
            escape_stray_ampersands_scalar(&bytes).as_ref()
        );
    }

    #[test]
    fn raw_inline_xml_escapes_attribute_values() {
        let doc = parse(r#"<x a="x&apos;y&gt;z&quot;q&lt;l&amp;m"/>"#).unwrap();
        assert_eq!(
            doc.root().unwrap().to_raw_inline_xml(),
            r#"<x a="x'y&gt;z&quot;q&lt;l&amp;m"/>"#
        );
        assert_eq!(
            doc.root().unwrap().to_xml(),
            r#"<x a="x&apos;y&gt;z&quot;q&lt;l&amp;m"/>"#
        );
    }

    #[test]
    fn parses_color_value_theme_and_tint() {
        let doc = parse("<w:color w:val=\"112233\" w:themeColor=\"accent1\" w:themeTint=\"80\"/>")
            .unwrap();
        assert_eq!(
            doc.root().unwrap().parse_color(),
            ParsedColor {
                value: Some("112233".to_owned()),
                theme_color: Some("accent1".to_owned()),
                theme_tint: Some("80".to_owned()),
                theme_shade: None,
            }
        );
    }

    #[test]
    fn rejects_dtd_xxe_and_entity_declarations() {
        for xml in [
            "<!DOCTYPE x [<!ENTITY xxe SYSTEM 'file:///etc/passwd'>]><x>&xxe;</x>",
            "<!DOCTYPE x SYSTEM 'https://attacker.invalid/evil.dtd'><x/>",
            "<!DOCTYPE x [<!ENTITY a 'ha'><!ENTITY b '&a;&a;'>]><x>&b;</x>",
            "<!DOCTYPE x [<!ENTITY % p SYSTEM 'file:///tmp/p'>%p;]><x/>",
        ] {
            assert!(
                matches!(parse(xml), Err(ParseError::UnsafeXml { .. })),
                "{xml}"
            );
        }
    }

    #[test]
    fn accepts_only_predefined_and_numeric_references() {
        assert_eq!(
            parse("<x>&amp;&#65;&#x42;</x>")
                .unwrap()
                .root()
                .unwrap()
                .text_content(),
            "&AB"
        );
        assert!(matches!(
            parse("<x>&notDeclared;</x>"),
            Err(ParseError::UnsafeXml { .. } | ParseError::MalformedXml { .. })
        ));
    }

    #[test]
    fn enforces_depth_event_and_text_limits() {
        let limits = ParseLimits {
            max_xml_depth: 2,
            ..ParseLimits::default()
        };
        let error = parse_xml(
            b"<a><b><c/></b></a>",
            "deep.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap_err();
        assert!(matches!(
            error,
            ParseError::ResourceLimit {
                kind: "xmlDepth",
                ..
            }
        ));

        let limits = ParseLimits {
            max_xml_text_bytes: 1,
            ..ParseLimits::default()
        };
        let error =
            parse_xml(b"<a>xx</a>", "text.xml", &mut ParseBudget::new(&limits)).unwrap_err();
        assert!(matches!(
            error,
            ParseError::ResourceLimit {
                kind: "xmlTextBytes",
                ..
            }
        ));
    }

    #[test]
    fn budget_clones_share_preview_connector_captures() {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        budget.preview_connectors = Some(Default::default());
        let shape = crate::shape::Shape::empty("bentConnector2".to_owned(), Default::default());
        let guides = || vec![(Vec::new(), "bentConnector2".to_owned(), Default::default())];
        budget.connector_story("word/header1.xml", None);
        budget.record_connector(&shape, guides());

        let checkpoint = budget.clone();
        budget.connector_story("word/footer1.xml", None);
        budget.record_connector(&shape, guides());
        assert!(format!("{:?}", checkpoint.preview_connectors).contains("word/footer1.xml"));
    }
}
