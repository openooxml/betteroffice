//! Shared story dispatcher for body and recursively nested block content.

use std::sync::Arc;

use serde::{Deserialize, Serialize};

use crate::chart::ChartPartsMap;
use crate::inline::{
    ComplexField, DirectionScope, InlineNode, MathEquation, MathType, Run, RunContent,
    SdtProperties, StructuredFieldContent, inline_holds_field, parse_sdt_properties,
};
use crate::media::MediaMap;
use crate::numbering::NumberingMap;
use crate::paragraph::{
    DrawingContext, HexIdAllocator, Paragraph, ParagraphContent, authored_paragraph_id,
    paragraph_text_id, parse_paragraph_with_story_context,
};
use crate::paragraph_identity::parse_paragraph_id;
use crate::relationships::RelationshipMap;
use crate::shape::{RelativeRect, Shape, ShapeTextBody, ShapeTextBodyProperties};
use crate::smart_art::SmartArtContext;
use crate::styles::{DocDefaults, StyleMap};
use crate::table::{
    Table, TableCell, TableRow, infer_implicit_single_cell_row_spans,
    parse_document_table_cell_properties, parse_document_table_properties,
    parse_document_table_row_properties, parse_table_cell_property_changes,
    parse_table_cell_structural_change, parse_table_grid, parse_table_property_changes,
    parse_table_row_property_changes, parse_table_row_structural_change,
    row_is_hidden_content_only,
};
use crate::text_box::get_text_box_content_element;
use crate::theme::Theme;
use crate::xml::{ParseBudget, ParseError, XmlElement, XmlNode};

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize, hyperfly_core::typed::Typed)]
pub struct BlockSdt {
    #[serde(rename = "type")]
    #[hyperfly(skip = "BlockSdt::kind")]
    pub node_type: String,
    pub properties: SdtProperties,
    pub content: Vec<BlockContent>,
}

/// Block payloads live behind `Arc` so derived views (section content,
/// structured field caches) share the parsed allocation instead of
/// deep-cloning it. Mutation goes through `Arc::make_mut` copy-on-write.
#[derive(Clone, Debug, PartialEq, hyperfly_core::typed::Typed)]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum BlockContent {
    Paragraph(Arc<Paragraph>),
    Table(Arc<Table>),
    BlockSdt(Arc<BlockSdt>),
    RawXml(Arc<crate::inline::RawInlineXml>),
}

impl Serialize for BlockContent {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        match self {
            Self::Paragraph(block) => block.serialize(serializer),
            Self::Table(block) => block.serialize(serializer),
            Self::BlockSdt(block) => block.serialize(serializer),
            Self::RawXml(block) => block.serialize(serializer),
        }
    }
}

impl BlockSdt {
    fn kind() -> String {
        "blockSdt".to_owned()
    }
}

impl<'de> Deserialize<'de> for BlockContent {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: serde::Deserializer<'de>,
    {
        let value = serde_json::Value::deserialize(deserializer)?;
        decode_block(value).map_err(serde::de::Error::custom)
    }
}

fn decode_block(value: serde_json::Value) -> serde_json::Result<BlockContent> {
    use serde_json::Value;

    enum Pending {
        Block(Value),
        Control(Arc<BlockSdt>, usize),
        Table(Arc<Table>, Vec<usize>),
    }

    let mut pending = vec![Pending::Block(value)];
    let mut blocks = Vec::new();
    while let Some(task) = pending.pop() {
        let block = match task {
            Pending::Block(mut value) => match value.get("type").and_then(Value::as_str) {
                Some("paragraph") => BlockContent::Paragraph(serde_json::from_value(value)?),
                Some("rawXml") => BlockContent::RawXml(serde_json::from_value(value)?),
                Some("blockSdt") => {
                    let children = value
                        .get_mut("content")
                        .and_then(Value::as_array_mut)
                        .map(std::mem::take)
                        .unwrap_or_default();
                    pending.push(Pending::Control(
                        serde_json::from_value(value)?,
                        children.len(),
                    ));
                    pending.extend(children.into_iter().rev().map(Pending::Block));
                    continue;
                }
                Some("table") => {
                    let cells = value
                        .get_mut("rows")
                        .and_then(Value::as_array_mut)
                        .into_iter()
                        .flatten()
                        .filter_map(|row| row.get_mut("cells").and_then(Value::as_array_mut))
                        .flatten();
                    let mut lengths = Vec::new();
                    let mut children = Vec::new();
                    for cell in cells {
                        if let Some(content) = cell.get_mut("content").and_then(Value::as_array_mut)
                        {
                            lengths.push(content.len());
                            children.append(content);
                        }
                    }
                    pending.push(Pending::Table(serde_json::from_value(value)?, lengths));
                    pending.extend(children.into_iter().rev().map(Pending::Block));
                    continue;
                }
                _ => return Err(serde::de::Error::custom("invalid block type")),
            },
            Pending::Control(mut control, length) => {
                Arc::make_mut(&mut control).content = blocks.split_off(blocks.len() - length);
                BlockContent::BlockSdt(control)
            }
            Pending::Table(mut table, lengths) => {
                let start = blocks.len() - lengths.iter().sum::<usize>();
                let mut children = blocks.drain(start..);
                for (cell, length) in Arc::make_mut(&mut table)
                    .rows
                    .iter_mut()
                    .flat_map(|row| &mut row.cells)
                    .zip(lengths)
                {
                    cell.content = children.by_ref().take(length).collect();
                }
                BlockContent::Table(table)
            }
        };
        blocks.push(block);
    }
    Ok(blocks.pop().unwrap())
}

impl BlockContent {
    pub fn node_type(&self) -> &str {
        match self {
            Self::Paragraph(paragraph) => &paragraph.node_type,
            Self::Table(table) => &table.node_type,
            Self::RawXml(_) => "rawXml",
            Self::BlockSdt(sdt) => &sdt.node_type,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum FieldMode {
    Code,
    Result,
}

#[derive(Clone, Debug, Default)]
struct FieldEvents {
    external_separates: usize,
    external_ends: usize,
    unmatched_modes: Vec<FieldMode>,
}

#[derive(Clone, Debug)]
struct FieldRecord {
    owner_block: usize,
    owner_content: usize,
    code_end: Option<usize>,
    result_end: Option<usize>,
}

#[derive(Clone, Copy, Debug)]
struct OpenField {
    record: usize,
    mode: FieldMode,
}

/// Dispatches every recursive story boundary.
pub struct StoryParser<'a, 'limits> {
    pub relationships: Option<&'a RelationshipMap>,
    pub theme: Option<&'a Theme>,
    pub styles: Option<&'a StyleMap>,
    pub doc_defaults: Option<&'a DocDefaults>,
    pub numbering: Option<&'a NumberingMap>,
    pub media: &'a MediaMap,
    pub charts: &'a ChartPartsMap,
    pub smart_art: &'a mut SmartArtContext,
    pub budget: &'a mut ParseBudget<'limits>,
    pub ids: &'a mut HexIdAllocator,
    pub part: &'a str,
}

#[derive(Clone, Copy, Default)]
pub(crate) struct StoryContext {
    pub in_header_footer: bool,
    pub watermark_claimed_separately: bool,
}

pub const PREVIEW_MIN_BLOCKS: usize = 32;

pub(crate) struct LegacyBodyCut {
    limit: usize,
    blocks: usize,
    open_fields: usize,
    stopped: bool,
}

impl LegacyBodyCut {
    pub(crate) fn new(limit: usize) -> Self {
        Self {
            limit,
            blocks: 0,
            open_fields: 0,
            stopped: false,
        }
    }

    pub(crate) fn read_child(&mut self, name: &str) {
        if is_story_block_name(name) {
            self.stopped |= self.blocks >= self.limit && self.open_fields == 0;
            self.blocks = self.blocks.saturating_add(1);
        }
    }

    pub(crate) fn finish_block(&mut self, external_ends: usize, unmatched_fields: usize) {
        if !self.stopped {
            // Unparsed field openings can only overestimate the fields the dispatcher retains.
            self.open_fields = self
                .open_fields
                .saturating_sub(external_ends)
                .saturating_add(unmatched_fields);
        }
    }

    pub(crate) fn is_partial(&self) -> bool {
        self.stopped
    }
}

impl StoryParser<'_, '_> {
    pub(crate) fn parse_header_footer_blocks(
        &mut self,
        parent: &XmlElement,
        is_header: bool,
    ) -> Result<Vec<BlockContent>, ParseError> {
        self.parse_blocks_with_context(
            parent,
            0,
            StoryContext {
                in_header_footer: true,
                watermark_claimed_separately: is_header,
            },
        )
    }

    fn parse_blocks_with_context(
        &mut self,
        parent: &XmlElement,
        depth: usize,
        context: StoryContext,
    ) -> Result<Vec<BlockContent>, ParseError> {
        self.parse_blocks_until_with_context(parent, depth, context, None, None, None, None)
            .map(|(content, _, _)| content)
    }

    pub fn parse_blocks(
        &mut self,
        parent: &XmlElement,
        depth: usize,
        in_header_footer: bool,
    ) -> Result<Vec<BlockContent>, ParseError> {
        self.parse_blocks_until(parent, depth, in_header_footer, None)
            .map(|(content, _)| content)
    }

    /// [`Self::parse_blocks`] that stops once it holds `limit` blocks and no
    /// field it opened is still open. Also returns how many of the parent's
    /// children it read.
    pub fn parse_blocks_until(
        &mut self,
        parent: &XmlElement,
        depth: usize,
        in_header_footer: bool,
        limit: Option<usize>,
    ) -> Result<(Vec<BlockContent>, usize), ParseError> {
        self.parse_blocks_until_with_read_limit(
            parent,
            depth,
            in_header_footer,
            limit,
            None,
            None,
            None,
        )
        .map(|(content, read, _)| (content, read))
    }

    #[allow(clippy::too_many_arguments)]
    pub(crate) fn parse_blocks_until_with_read_limit(
        &mut self,
        parent: &XmlElement,
        depth: usize,
        in_header_footer: bool,
        limit: Option<usize>,
        read_limit: Option<usize>,
        paragraph_budget: Option<usize>,
        legacy_partial: Option<bool>,
    ) -> Result<(Vec<BlockContent>, usize, bool), ParseError> {
        self.parse_blocks_until_with_context(
            parent,
            depth,
            StoryContext {
                in_header_footer,
                watermark_claimed_separately: in_header_footer,
            },
            limit,
            read_limit,
            paragraph_budget,
            legacy_partial,
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn parse_blocks_until_with_context(
        &mut self,
        parent: &XmlElement,
        depth: usize,
        context: StoryContext,
        limit: Option<usize>,
        read_limit: Option<usize>,
        paragraph_budget: Option<usize>,
        mut legacy_partial: Option<bool>,
    ) -> Result<(Vec<BlockContent>, usize, bool), ParseError> {
        self.budget.check_nesting_depth(depth, self.part)?;
        let mut content = Vec::new();
        let mut records: Vec<FieldRecord> = Vec::new();
        let mut open_fields: Vec<OpenField> = Vec::new();
        let mut read = 0;
        let mut weight = 0usize;
        let mut budget_stopped = false;
        let mut legacy_cut = paragraph_budget
            .filter(|_| legacy_partial.is_none())
            .and_then(|_| limit.map(LegacyBodyCut::new));

        let children = transparent_children(parent, false);
        for child in &children {
            if read_limit.is_some_and(|limit| read >= limit) {
                break;
            }
            let budget_reached = paragraph_budget.is_some_and(|budget| weight >= budget)
                && content.len() >= PREVIEW_MIN_BLOCKS
                && is_story_block(child)
                && open_fields.is_empty()
                && *legacy_partial.get_or_insert_with(|| {
                    let Some(mut cut) = legacy_cut.take() else {
                        return false;
                    };
                    for child in children
                        .iter()
                        .take(read_limit.unwrap_or(children.len()))
                        .skip(read)
                    {
                        cut.read_child(&child.name);
                        if cut.is_partial() {
                            return true;
                        }
                        if typed_block(child) {
                            let events = scan_field_block_events(child);
                            cut.finish_block(events.external_ends, events.unmatched_modes.len());
                        }
                    }
                    false
                });
            if open_fields.is_empty()
                && (limit.is_some_and(|limit| content.len() >= limit) || budget_reached)
            {
                budget_stopped = budget_reached;
                break;
            }
            read += 1;
            ooxml_opc::progress::tick();
            if let Some(cut) = &mut legacy_cut {
                cut.read_child(&child.name);
            }
            let paragraphs_before = self.budget.paragraph_count();
            if !typed_block(child) {
                if let Some(raw) = self.raw_block(parent, child) {
                    extend_open_fields(&mut records, &open_fields, content.len());
                    content.push(BlockContent::RawXml(Arc::new(raw)));
                    weight = weight.saturating_add(
                        self.budget
                            .paragraph_count()
                            .saturating_sub(paragraphs_before)
                            .max(1),
                    );
                }
                continue;
            }
            let events = scan_field_block_events(child);
            if let Some(cut) = &mut legacy_cut {
                cut.finish_block(events.external_ends, events.unmatched_modes.len());
            }
            if events.external_separates > 0
                && let Some(open) = open_fields.last_mut()
            {
                open.mode = FieldMode::Result;
            }
            let mut parsed = self.parse_typed_block(child, depth, context)?;

            remove_external_field_end_runs(&mut parsed, events.external_ends);
            let parsed_index = content.len();
            extend_open_fields(&mut records, &open_fields, parsed_index);
            for _ in 0..events.external_ends {
                if open_fields.pop().is_none() {
                    break;
                }
            }
            content.push(parsed);
            weight = weight.saturating_add(
                self.budget
                    .paragraph_count()
                    .saturating_sub(paragraphs_before)
                    .max(1),
            );

            if !events.unmatched_modes.is_empty() {
                let candidates = top_level_complex_field_indices(&content[parsed_index]);
                let start = candidates
                    .len()
                    .saturating_sub(events.unmatched_modes.len());
                for (content_index, mode) in candidates[start..]
                    .iter()
                    .copied()
                    .zip(events.unmatched_modes.iter().copied())
                {
                    let record = records.len();
                    records.push(FieldRecord {
                        owner_block: parsed_index,
                        owner_content: content_index,
                        code_end: None,
                        result_end: None,
                    });
                    open_fields.push(OpenField { record, mode });
                }
            }
        }

        attach_recorded_field_blocks(&mut content, records);
        Ok((content, read, budget_stopped))
    }

    /// Reads the body blocks among `children` for what the whole document takes from them:
    /// budget charges, warnings and the paragraph IDs it returns. Keeps an empty paragraph where
    /// they start and, without their content, the paragraphs that end a section.
    pub(crate) fn skim_blocks(
        &mut self,
        children: &[&XmlElement],
    ) -> Result<(Vec<BlockContent>, Vec<u32>), ParseError> {
        let mut kept = vec![BlockContent::Paragraph(Arc::new(empty_paragraph()))];
        let mut para_ids = Vec::new();
        for child in children.iter().filter(|child| typed_block(child)) {
            ooxml_opc::progress::tick();
            if is_plain_paragraph(child) {
                self.budget.charge_block(self.part)?;
                self.budget.charge_paragraph(self.part)?;
                paragraph_text_id(child, self.ids);
                para_ids.extend(
                    authored_paragraph_id(child).and_then(|(_, id)| parse_paragraph_id(id)),
                );
                continue;
            }
            match self.parse_typed_block(child, 0, StoryContext::default())? {
                BlockContent::Paragraph(paragraph) if paragraph.section_properties.is_some() => {
                    let mut paragraph = Arc::unwrap_or_clone(paragraph);
                    paragraph.content.clear();
                    kept.push(BlockContent::Paragraph(Arc::new(paragraph)));
                }
                block => push_paragraph_ids(&block, &mut para_ids),
            }
        }
        Ok((kept, para_ids))
    }

    fn raw_block(
        &self,
        parent: &XmlElement,
        child: &XmlElement,
    ) -> Option<crate::inline::RawInlineXml> {
        if is_block_bookmark(parent, child) {
            return Some(crate::inline::RawInlineXml {
                node_type: crate::inline::RawInlineXmlType::RawXml,
                xml: bookmark_source(child),
                source_ordinal: None,
            });
        }
        crate::inline::raw_foreign_node(child, self.budget)
    }

    fn parse_typed_block(
        &mut self,
        child: &XmlElement,
        depth: usize,
        context: StoryContext,
    ) -> Result<BlockContent, ParseError> {
        self.budget.charge_block(self.part)?;
        Ok(match child.local_name() {
            "p" => self.parse_story_paragraph(child, depth, context)?,
            "tbl" => BlockContent::Table(Arc::new(self.parse_table(child, depth, context)?)),
            "sdt" => BlockContent::BlockSdt(Arc::new(self.parse_block_sdt(child, depth, context)?)),
            "oMath" | "oMathPara" => {
                self.budget.charge_paragraph(self.part)?;
                BlockContent::Paragraph(Arc::new(math_paragraph(child)))
            }
            _ => unreachable!(),
        })
    }

    #[inline(never)]
    fn parse_story_paragraph(
        &mut self,
        child: &XmlElement,
        depth: usize,
        context: StoryContext,
    ) -> Result<BlockContent, ParseError> {
        let mut drawing = DrawingContext {
            media: self.media,
            charts: self.charts,
            smart_art: &mut *self.smart_art,
        };
        let mut paragraph = parse_paragraph_with_story_context(
            child,
            self.relationships,
            self.theme,
            self.styles,
            self.doc_defaults,
            self.numbering,
            self.part,
            self.budget,
            self.ids,
            Some(&mut drawing),
            context,
            depth,
        )?;
        self.enrich_paragraph_text_boxes(&mut paragraph, child, depth)?;
        Ok(BlockContent::Paragraph(Arc::new(paragraph)))
    }

    fn parse_block_sdt(
        &mut self,
        element: &XmlElement,
        depth: usize,
        context: StoryContext,
    ) -> Result<BlockSdt, ParseError> {
        let next_depth = depth.saturating_add(1);
        self.budget.check_nesting_depth(next_depth, self.part)?;
        let nested = match element.child("w", "sdtContent") {
            Some(container) => self.parse_blocks_with_context(container, next_depth, context)?,
            None => Vec::new(),
        };
        Ok(BlockSdt {
            node_type: "blockSdt".to_owned(),
            properties: parse_sdt_properties(
                element.child("w", "sdtPr"),
                element.child("w", "sdtEndPr"),
                self.theme,
            ),
            content: nested,
        })
    }

    fn parse_table(
        &mut self,
        element: &XmlElement,
        depth: usize,
        context: StoryContext,
    ) -> Result<Table, ParseError> {
        self.budget.charge_table(self.part)?;
        let properties = element.child("w", "tblPr");
        let formatting = parse_document_table_properties(properties);
        let mut table = Table {
            node_type: "table".to_owned(),
            property_changes: parse_table_property_changes(properties, formatting.as_ref()),
            formatting,
            column_widths: parse_table_grid(element.child("w", "tblGrid")),
            grid_change: (element.child("w", "tblGrid"))
                .and_then(|grid| grid.child("w", "tblGridChange"))
                .and_then(|change| kept_properties(change, "w:tblGridChange")),
            rows: Vec::new(),
            trailing_bookmarks: None,
        };
        let mut pending = Vec::new();
        for child in transparent_children(element, true) {
            if is_block_bookmark(element, child) {
                pending.push(bookmark_source(child));
            } else if child.matches_name("w", "tr") {
                self.budget.charge_table_row(self.part)?;
                let mut row = self.parse_table_row(child, depth, context)?;
                row.leading_bookmarks = take_bookmarks(&mut pending);
                table.rows.push(row);
            }
        }
        table.trailing_bookmarks = take_bookmarks(&mut pending);
        infer_implicit_single_cell_row_spans(&mut table);
        Ok(table)
    }

    fn parse_table_row(
        &mut self,
        element: &XmlElement,
        depth: usize,
        context: StoryContext,
    ) -> Result<TableRow, ParseError> {
        let properties = element.child("w", "trPr");
        let mut formatting = parse_document_table_row_properties(properties);
        let property_changes = parse_table_row_property_changes(properties, formatting.as_ref());
        let exceptions = element.child("w", "tblPrEx");
        if let Some(margins) =
            crate::table::parse_cell_margins(exceptions.and_then(|pr| pr.child("w", "tblCellMar")))
        {
            formatting.get_or_insert_with(Default::default).cell_margins = Some(margins);
        }
        if let Some(formatting) = formatting
            .as_mut()
            .filter(|value| value.hidden == Some(true))
        {
            formatting.hidden_content_only =
                row_is_hidden_content_only(element, self.styles, self.doc_defaults).then_some(true);
        }
        let mut row = TableRow {
            node_type: "tableRow".to_owned(),
            extra_attributes: (!element.attributes.is_empty()).then(|| {
                element
                    .attributes
                    .iter()
                    .map(|(name, value)| crate::paragraph::RawAttribute {
                        name: name.clone(),
                        value: value.clone(),
                    })
                    .collect()
            }),
            property_exceptions: exceptions
                .filter(|pr| {
                    pr.child_elements()
                        .any(|child| !child.matches_name("w", "tblCellMar"))
                })
                .and_then(|pr| kept_properties(pr, "w:tblPrEx")),
            property_changes,
            structural_change: parse_table_row_structural_change(properties),
            structural_deletion: properties
                .filter(|pr| pr.child("w", "ins").is_some())
                .and_then(|pr| pr.child("w", "del"))
                .map(crate::table::parse_change_info),
            formatting,
            cells: Vec::new(),
            leading_bookmarks: None,
            trailing_bookmarks: None,
        };
        let mut pending = Vec::new();
        for child in transparent_children(element, true) {
            if is_block_bookmark(element, child) {
                pending.push(bookmark_source(child));
            } else if child.matches_name("w", "tc") {
                self.budget.charge_table_cell(self.part)?;
                let mut cell = self.parse_table_cell(child, depth, context)?;
                cell.leading_bookmarks = take_bookmarks(&mut pending);
                row.cells.push(cell);
            }
        }
        row.trailing_bookmarks = take_bookmarks(&mut pending);
        Ok(row)
    }

    fn parse_table_cell(
        &mut self,
        element: &XmlElement,
        depth: usize,
        context: StoryContext,
    ) -> Result<TableCell, ParseError> {
        let properties = element.child_by_full_name("w:tcPr");
        let formatting = parse_document_table_cell_properties(properties);
        let cell_depth = depth.saturating_add(1);
        self.budget.check_nesting_depth(cell_depth, self.part)?;
        let mut content = self.parse_blocks_with_context(element, cell_depth, context)?;
        if content.iter().all(is_bookmark_block) {
            self.budget.charge_block(self.part)?;
            self.budget.charge_paragraph(self.part)?;
            content.push(BlockContent::Paragraph(Arc::new(empty_paragraph())));
        }
        Ok(TableCell {
            node_type: "tableCell".to_owned(),
            property_changes: parse_table_cell_property_changes(properties, formatting.as_ref()),
            structural_change: parse_table_cell_structural_change(properties),
            formatting,
            content,
            leading_bookmarks: None,
        })
    }

    fn enrich_paragraph_text_boxes(
        &mut self,
        paragraph: &mut Paragraph,
        source: &XmlElement,
        depth: usize,
    ) -> Result<(), ParseError> {
        let runs = self.budget.take_paragraph_runs();
        if paragraph.content.is_empty() {
            return Ok(());
        }
        let children = direction_scoped_elements(source);
        let mut run_index = 0usize;
        for run in children.iter().filter(|child| child.local_name() == "r") {
            let target = runs.get(run_index).copied().flatten().unwrap_or(run_index);
            for child in run.child_elements() {
                match child.local_name() {
                    "drawing" => {
                        self.enrich_text_box_drawing(paragraph, child, child, target, depth)?
                    }
                    "pict" => self.enrich_vml_text_box(paragraph, child, depth)?,
                    "AlternateContent" => {
                        let shared = crate::text_box::shares_a_bookmarked_branch(child);
                        if shared
                            && holds_whole_alternate_content(
                                paragraph,
                                &crate::text_box::source_xml(child),
                            )
                        {
                            continue;
                        }
                        if let Some(branch) = drawn_branch(child) {
                            for item in branch.child_elements() {
                                match item.local_name() {
                                    "drawing" => self.enrich_text_box_drawing(
                                        paragraph,
                                        item,
                                        if shared { item } else { child },
                                        target,
                                        depth,
                                    )?,
                                    "pict" => self.enrich_vml_text_box(paragraph, item, depth)?,
                                    _ => {}
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            run_index = run_index.saturating_add(1);
        }
        self.show_nested_text_boxes(paragraph, &children, depth);
        Ok(())
    }

    /// A text box in a tracked change or a link stays the XML it was read from. This puts the box to
    /// show beside it, matching the drawings of the file and of the paragraph in their order.
    fn show_nested_text_boxes(
        &mut self,
        paragraph: &mut Paragraph,
        children: &[&XmlElement],
        depth: usize,
    ) {
        let mut sources = Vec::new();
        for child in children {
            nested_text_boxes(child, &mut sources);
        }
        if sources.is_empty() {
            return;
        }
        let sources: Vec<_> = sources
            .into_iter()
            .map(|source| (crate::text_box::source_xml(source), source))
            .collect();
        let ids = self.ids.clone();
        let budget = self.budget.clone();
        self.budget.connector_story = None;
        let mut next = 0;
        for (xml, slot) in nested_text_box_slots(paragraph) {
            let Some(at) = sources[next..].iter().position(|(source, _)| source == xml) else {
                continue;
            };
            *slot = self
                .shown_text_box(sources[next + at].1, depth)
                .map(Box::new);
            next += at + 1;
        }
        *self.ids = ids;
        *self.budget = budget;
    }

    /// The box `source`, a drawing or its alternate content, shows.
    fn shown_text_box(&mut self, source: &XmlElement, depth: usize) -> Option<Shape> {
        match source.local_name() {
            "drawing" => {
                let mut shape = crate::text_box::text_box_shape(source, Vec::new())?;
                let container = find_descendant_by_name(source, "wps:wsp", 0)
                    .and_then(get_text_box_content_element)?;
                shape.text_body.as_mut()?.content =
                    self.parse_text_box_content(container, depth).ok()?;
                Some(shape)
            }
            "pict" => self.vml_text_box(source, depth),
            "AlternateContent" => drawn_branch(source)?
                .child_elements()
                .filter(|item| matches!(item.local_name(), "drawing" | "pict"))
                .find_map(|item| self.shown_text_box(item, depth)),
            _ => None,
        }
    }

    fn enrich_text_box_drawing(
        &mut self,
        paragraph: &mut Paragraph,
        drawing: &XmlElement,
        source: &XmlElement,
        run_index: usize,
        depth: usize,
    ) -> Result<(), ParseError> {
        let Some(mut shape) = crate::text_box::text_box_shape(drawing, Vec::new()) else {
            return Ok(());
        };
        let content = if let Some(shape) = find_descendant_by_name(drawing, "wps:wsp", 0)
            && let Some(container) = get_text_box_content_element(shape)
        {
            self.parse_text_box_content(container, depth)?
        } else {
            Vec::new()
        };
        shape.text_body.as_mut().unwrap().content = content;
        crate::text_box::capture_bookmark_source(&mut shape, source);
        let mut target = run_index;
        if target >= paragraph.content.len() {
            let Some(last_run) = paragraph.content.iter().rposition(|content| {
                matches!(content, ParagraphContent::Inline(InlineNode::Run(_)))
            }) else {
                return Ok(());
            };
            target = last_run;
        }
        if let Some(ParagraphContent::Inline(InlineNode::Run(run))) =
            paragraph.content.get_mut(target)
        {
            run.content.push(RunContent::Shape {
                shape: Box::new(shape),
                drawing_properties: crate::image::parse_drawing_properties(drawing),
            });
        }
        Ok(())
    }

    pub(crate) fn parse_text_box_content(
        &mut self,
        container: &XmlElement,
        depth: usize,
    ) -> Result<Vec<serde_json::Value>, ParseError> {
        self.parse_blocks(container, depth.saturating_add(1), false)?
            .into_iter()
            .map(serde_json::to_value)
            .collect::<Result<_, _>>()
            .map_err(|error| ParseError::Canonical(error.to_string()))
    }

    fn enrich_vml_text_box(
        &mut self,
        paragraph: &mut Paragraph,
        pict: &XmlElement,
        depth: usize,
    ) -> Result<(), ParseError> {
        if crate::vml::vml_text_box_content_element(pict).is_none() {
            return Ok(());
        }
        let pict_xml = crate::text_box::source_xml(pict);
        let slot = paragraph
            .content
            .iter_mut()
            .filter_map(|content| match content {
                ParagraphContent::Inline(InlineNode::Run(run)) => Some(run),
                _ => None,
            })
            .flat_map(|run| run.content.iter_mut())
            .find_map(|content| match content {
                RunContent::OpaqueDrawing {
                    kind,
                    xml,
                    text_box: slot @ None,
                    ..
                } if (kind == "pict" && *xml == pict_xml)
                    || (kind == "alternateContent" && xml.contains(&pict_xml)) =>
                {
                    Some(slot)
                }
                _ => None,
            });
        let Some(slot) = slot else {
            return Ok(());
        };
        // The box is display-only: its paragraphs take no ids or budget
        // from the document the save writes.
        let ids = self.ids.clone();
        let budget = self.budget.clone();
        self.budget.connector_story = None;
        *slot = self.vml_text_box(pict, depth).map(Box::new);
        *self.ids = ids;
        *self.budget = budget;
        Ok(())
    }

    fn vml_text_box(&mut self, pict: &XmlElement, depth: usize) -> Option<Shape> {
        let mut text_box = crate::vml::parse_vml_text_box(pict)?;
        let container = crate::vml::vml_text_box_content_element(pict)?;
        let content = self.parse_text_box_content(container, depth).ok()?;
        let mut shape = Shape::empty("textBox".to_owned(), text_box.size);
        shape.text_box = Some(true);
        shape.id = text_box.id;
        shape.name = text_box.name;
        shape.hidden = text_box
            .position
            .as_ref()
            .and_then(|position| position.hidden);
        shape.position = text_box.position;
        shape.wrap = text_box.wrap;
        shape.fill = text_box.fill;
        shape.outline = text_box.outline;
        let rotation = text_box
            .body_properties
            .as_mut()
            .and_then(|body| body.rotation.take());
        shape.transform = rotation.map(|rotation| crate::drawingml::Transform2D {
            rotation: Some(rotation),
            flip_h: None,
            flip_v: None,
        });
        let body: Option<ShapeTextBodyProperties> = text_box.body_properties.map(Into::into);
        shape.text_body = Some(ShapeTextBody {
            vertical: None,
            rotation: None,
            anchor: body.as_ref().and_then(|body| body.anchor.clone()),
            anchor_center: None,
            auto_fit: None,
            margins: text_box.margins.map(|margins| RelativeRect {
                left: margins.left,
                top: margins.top,
                right: margins.right,
                bottom: margins.bottom,
            }),
            content,
        });
        shape.text_body_properties = body;
        Some(shape)
    }
}

/// Collects the drawings with a text box in the runs that a tracked change or a link holds.
fn nested_text_boxes<'a>(element: &'a XmlElement, sources: &mut Vec<&'a XmlElement>) {
    if !matches!(
        element.local_name(),
        "ins" | "del" | "moveFrom" | "moveTo" | "hyperlink"
    ) {
        return;
    }
    for child in direction_scoped_elements(element) {
        if child.local_name() == "r" {
            sources.extend(child.child_elements().filter(|item| {
                matches!(item.local_name(), "drawing" | "pict" | "AlternateContent")
                    && find_descendant_by_name(item, "w:txbxContent", 0).is_some()
            }));
        } else {
            nested_text_boxes(child, sources);
        }
    }
}

/// The XML of each drawing with a text box that a tracked change or a link of the paragraph keeps,
/// and where the box to show goes.
fn nested_text_box_slots(paragraph: &mut Paragraph) -> Vec<(&str, &mut Option<Box<Shape>>)> {
    fn collect<'a>(
        nodes: &'a mut [InlineNode],
        slots: &mut Vec<(&'a str, &'a mut Option<Box<Shape>>)>,
    ) {
        for node in nodes {
            match node {
                InlineNode::Run(run) => {
                    slots.extend(run.content.iter_mut().filter_map(|content| match content {
                        RunContent::OpaqueDrawing { xml, text_box, .. }
                            if xml.contains("txbxContent") =>
                        {
                            Some((xml.as_str(), text_box))
                        }
                        _ => None,
                    }));
                }
                InlineNode::Hyperlink(link) => match &mut link.structured_children {
                    Some(children) => collect(children, slots),
                    None => collect(&mut link.children, slots),
                },
                InlineNode::Tracked(change) => collect(&mut change.content, slots),
                _ => {}
            }
        }
    }
    let mut slots = Vec::new();
    for content in &mut paragraph.content {
        match content {
            ParagraphContent::Tracked(change) => collect(&mut change.content, &mut slots),
            ParagraphContent::Inline(node @ InlineNode::Hyperlink(_)) => {
                collect(std::slice::from_mut(node), &mut slots);
            }
            _ => {}
        }
    }
    slots
}

/// The branch of an `mc:AlternateContent` that is read: the choice, else the fallback.
fn drawn_branch(alternate: &XmlElement) -> Option<&XmlElement> {
    ["Choice", "Fallback"].into_iter().find_map(|name| {
        alternate
            .child_elements()
            .find(|branch| branch.local_name() == name)
    })
}

/// `parent`'s children in document order, descending through `w:customXml`
/// and `w:smartTag` wrappers, and through `w:sdt`/`w:sdtContent` when `through_sdt`.
fn holds_whole_alternate_content(paragraph: &Paragraph, xml: &str) -> bool {
    paragraph.content.iter().any(|content| {
        matches!(content, ParagraphContent::Inline(InlineNode::Run(run))
            if run.content.iter().any(|item| matches!(item,
                RunContent::OpaqueDrawing { kind, xml: whole, .. }
                    if kind == "alternateContent" && whole == xml)))
    })
}

pub(crate) fn transparent_children(parent: &XmlElement, through_sdt: bool) -> Vec<&XmlElement> {
    let mut children = Vec::new();
    visit_transparent_children(parent, through_sdt, &mut Vec::new(), &mut |_, child| {
        children.push(child)
    });
    children
}

fn visit_transparent_children<'a>(
    parent: &'a XmlElement,
    through_sdt: bool,
    path: &mut Vec<u32>,
    visit: &mut impl FnMut(&[u32], &'a XmlElement),
) {
    for (ordinal, child) in parent.child_elements().enumerate() {
        path.push(ordinal as u32);
        if child.matches_name("w", "customXml") || child.matches_name("w", "smartTag") {
            visit_transparent_children(child, through_sdt, path, visit);
        } else if through_sdt && child.matches_name("w", "sdt") {
            if let Some((index, content)) = child
                .child_elements()
                .enumerate()
                .find(|(_, element)| element.matches_name("w", "sdtContent"))
            {
                path.push(index as u32);
                visit_transparent_children(content, through_sdt, path, visit);
                path.pop();
            }
        } else {
            visit(path, child);
        }
        path.pop();
    }
}

/// `parent`'s inline children in document order, descending through `w:customXml`,
/// `w:smartTag`, `w:dir` and `w:bdo`, each with the `w:dir`/`w:bdo` scopes around it inside
/// `parent`, outermost first.
pub(crate) fn direction_scoped_children<'a>(
    parent: &'a XmlElement,
    scope_budget: &mut impl DirectionScopeBudget,
) -> Result<Vec<(Vec<DirectionScope>, &'a XmlElement)>, ParseError> {
    let mut children = Vec::new();
    visit_direction_scoped_children(parent, &mut Vec::new(), scope_budget, &mut children)?;
    Ok(children)
}

/// The scope ids of a walk and the budget its copies of scope data are charged to.
pub(crate) trait DirectionScopeBudget {
    fn next_id(&mut self) -> u32;
    fn charge_copy(&mut self, scopes: &[DirectionScope]) -> Result<(), ParseError>;
}

/// Ids and charges from the document's parse budget.
pub(crate) struct BudgetScopes<'b, 'l> {
    pub(crate) budget: &'b mut ParseBudget<'l>,
    pub(crate) part: &'b str,
}

impl DirectionScopeBudget for BudgetScopes<'_, '_> {
    fn next_id(&mut self) -> u32 {
        self.budget.next_direction_scope()
    }

    fn charge_copy(&mut self, scopes: &[DirectionScope]) -> Result<(), ParseError> {
        self.budget
            .charge_direction_scope_bytes(crate::inline::scope_copy_bytes(scopes), self.part)
    }
}

/// Ids counted from zero, with copies charged to the document's parse budget.
pub(crate) struct LocalScopes<'b, 'l> {
    pub(crate) next: u32,
    pub(crate) budget: &'b ParseBudget<'l>,
    pub(crate) part: &'b str,
}

impl DirectionScopeBudget for LocalScopes<'_, '_> {
    fn next_id(&mut self) -> u32 {
        self.next += 1;
        self.next - 1
    }

    fn charge_copy(&mut self, scopes: &[DirectionScope]) -> Result<(), ParseError> {
        self.budget
            .charge_direction_scope_bytes(crate::inline::scope_copy_bytes(scopes), self.part)
    }
}

fn visit_direction_scoped_children<'a>(
    parent: &'a XmlElement,
    scopes: &mut Vec<DirectionScope>,
    scope_budget: &mut impl DirectionScopeBudget,
    children: &mut Vec<(Vec<DirectionScope>, &'a XmlElement)>,
) -> Result<(), ParseError> {
    for child in parent.child_elements() {
        if child.matches_name("w", "customXml") || child.matches_name("w", "smartTag") {
            visit_direction_scoped_children(child, scopes, scope_budget, children)?;
        } else if (child.matches_name("w", "dir") || child.matches_name("w", "bdo"))
            && let Some(scope) = crate::inline::direction_scope(child, scope_budget.next_id())
        {
            scopes.push(scope);
            visit_direction_scoped_children(child, scopes, scope_budget, children)?;
            scopes.pop();
        } else {
            if !scopes.is_empty() {
                scope_budget.charge_copy(scopes)?;
            }
            children.push((scopes.clone(), child));
        }
    }
    Ok(())
}

/// `parent`'s inline children in document order, descending as `direction_scoped_children`
/// does, without their scopes.
pub(crate) fn direction_scoped_elements(parent: &XmlElement) -> Vec<&XmlElement> {
    let mut children = Vec::new();
    visit_direction_scoped_elements(parent, &mut children);
    children
}

fn visit_direction_scoped_elements<'a>(parent: &'a XmlElement, children: &mut Vec<&'a XmlElement>) {
    for child in parent.child_elements() {
        if child.matches_name("w", "customXml")
            || child.matches_name("w", "smartTag")
            || ((child.matches_name("w", "dir") || child.matches_name("w", "bdo"))
                && crate::inline::direction_scope(child, 0).is_some())
        {
            visit_direction_scoped_elements(child, children);
        } else {
            children.push(child);
        }
    }
}

/// Whether the story dispatcher reads `element` as a typed block.
pub(crate) fn typed_block(element: &XmlElement) -> bool {
    typed_block_name(&element.name)
}

/// How many of the blocks among these `children` of `body` to parse for its first `limit` ones.
/// The last of them is a paragraph, for what an export says about a block can name the paragraph
/// after it. `None` when there are no more blocks, and when blocks in front may depend on them:
/// an export says up front where raw markup after the last paragraph lies, and a tracked move
/// makes other changes with the same revision moves too.
pub(crate) fn leading_blocks(
    body: &XmlElement,
    children: &[&XmlElement],
    limit: usize,
) -> Option<usize> {
    let mut blocks = children
        .iter()
        .filter(|child| is_story_block(child) || is_block_bookmark(body, child));
    let paragraph = |child: &&&XmlElement| child.matches_name("w", "p");
    let last = blocks
        .clone()
        .rfind(|child| paragraph(child) || !typed_block(child))?;
    let before = limit.saturating_sub(1);
    let rest = blocks
        .by_ref()
        .skip(before)
        .position(|child| paragraph(&child))?;
    let more = blocks.clone().next().is_some();
    (paragraph(&last) && more && !blocks.any(|child| holds_move(child)))
        .then_some(before + rest + 1)
}

/// Whether `element` holds a tracked move. The path of a drawn shape holds commands of that name.
fn holds_move(element: &XmlElement) -> bool {
    let path = element.local_name() == "path";
    element.child_elements().any(|child| {
        let moved = matches!(child.local_name(), "moveFrom" | "moveTo");
        (moved && !path) || holds_move(child)
    })
}

/// Whether `element` is a paragraph of plain text runs that ends no section: parsing it raises
/// nothing and adds nothing but the paragraph.
fn is_plain_paragraph(element: &XmlElement) -> bool {
    let named = |element: &XmlElement, names: &[&str]| {
        names.iter().any(|name| element.matches_name("w", name))
    };
    named(element, &["p"])
        && element.child_elements().all(|child| {
            if named(child, &["pPr"]) {
                child.child("w", "sectPr").is_none()
            } else if named(child, &["r"]) {
                child
                    .child_elements()
                    .all(|item| named(item, &["rPr", "t", "tab", "br", "cr"]))
            } else {
                named(child, &["proofErr", "bookmarkStart", "bookmarkEnd"])
            }
        })
}

/// The authored paragraph IDs of `block` and the blocks inside it, repeats included.
fn push_paragraph_ids(block: &BlockContent, ids: &mut Vec<u32>) {
    match block {
        BlockContent::Paragraph(paragraph) => {
            ids.extend(paragraph.para_id.as_deref().and_then(parse_paragraph_id));
        }
        BlockContent::Table(table) => {
            let cells = table.rows.iter().flat_map(|row| &row.cells);
            for block in cells.flat_map(|cell| &cell.content) {
                push_paragraph_ids(block, ids);
            }
        }
        BlockContent::BlockSdt(sdt) => {
            for block in &sdt.content {
                push_paragraph_ids(block, ids);
            }
        }
        BlockContent::RawXml(_) => {}
    }
}

pub(crate) fn typed_block_name(name: &str) -> bool {
    matches!(
        crate::xml::local_name(name),
        "p" | "tbl" | "sdt" | "oMath" | "oMathPara"
    )
}

pub(crate) fn is_bookmark_block(block: &BlockContent) -> bool {
    let BlockContent::RawXml(raw) = block else {
        return false;
    };
    let name = raw
        .xml
        .trim_start()
        .strip_prefix('<')
        .unwrap_or_default()
        .split(|character: char| character.is_ascii_whitespace() || matches!(character, '/' | '>'))
        .next()
        .unwrap_or_default();
    matches!(name, "w:bookmarkStart" | "w:bookmarkEnd")
}

/// A bookmark boundary's XML for replay outside its source ancestors.
pub(crate) fn bookmark_source(element: &XmlElement) -> String {
    element
        .bookmark_replay_xml
        .clone()
        .or_else(|| element.bookmark_xml.clone())
        .unwrap_or_else(|| element.to_raw_inline_xml())
}

/// The source XML of table properties the model does not read, as the element `name`. It declares
/// the prefixes that not every story part does.
fn kept_properties(element: &XmlElement, name: &str) -> Option<String> {
    let xml = element.to_raw_inline_xml();
    let known = element.name == name
        && crate::serializer::splice::required_prefixes(&xml)?
            .into_iter()
            .all(crate::serializer::parts::is_story_root_prefix);
    known.then_some(xml)
}

fn take_bookmarks(pending: &mut Vec<String>) -> Option<Vec<String>> {
    (!pending.is_empty()).then(|| std::mem::take(pending))
}

/// Whether `parent` holds a block bookmark directly or through `w:customXml` / `w:smartTag`.
pub(crate) fn has_direct_block_bookmark(parent: &XmlElement) -> bool {
    transparent_children(parent, false)
        .into_iter()
        .any(|child| is_block_bookmark(parent, child))
}

pub(crate) fn contains_bookmark_block(block: &BlockContent) -> bool {
    match block {
        BlockContent::BlockSdt(control) => control.content.iter().any(contains_bookmark_block),
        BlockContent::Table(table) => {
            table.trailing_bookmarks.is_some()
                || table.rows.iter().any(|row| {
                    row.leading_bookmarks.is_some()
                        || row.trailing_bookmarks.is_some()
                        || row.cells.iter().any(|cell| {
                            cell.leading_bookmarks.is_some()
                                || cell.content.iter().any(contains_bookmark_block)
                        })
                })
        }
        _ => is_bookmark_block(block),
    }
}

pub(crate) fn is_block_bookmark(parent: &XmlElement, element: &XmlElement) -> bool {
    matches!(
        parent.name.as_str(),
        "w:body"
            | "w:tbl"
            | "w:tr"
            | "w:tc"
            | "w:sdtContent"
            | "w:hdr"
            | "w:ftr"
            | "w:footnote"
            | "w:endnote"
            | "w:comment"
            | "w:txbxContent"
    ) && matches!(element.name.as_str(), "w:bookmarkStart" | "w:bookmarkEnd")
}

/// Whether the story dispatcher reads `element` as a block: a typed one, or foreign markup it
/// keeps as a raw block.
fn is_story_block(element: &XmlElement) -> bool {
    is_story_block_name(&element.name)
}

fn is_story_block_name(name: &str) -> bool {
    typed_block_name(name) || crate::inline::is_foreign_name(name)
}

/// The elements [`StoryParser::parse_blocks`] reads as blocks from `parent`, in order, each with
/// its element-child ordinals below `parent`.
pub fn story_block_elements(parent: &XmlElement) -> Vec<(Vec<u32>, &XmlElement)> {
    let mut blocks = Vec::new();
    visit_transparent_children(parent, false, &mut Vec::new(), &mut |path, child| {
        if is_story_block(child) || is_block_bookmark(parent, child) {
            blocks.push((path.to_vec(), child));
        }
    });
    blocks
}

/// The rows of a `w:tbl`, or the cells of a `w:tr`, as the table parser reads them, each with
/// its element-child ordinals below `parent`.
pub fn table_part_elements<'a>(
    parent: &'a XmlElement,
    local: &str,
) -> Vec<(Vec<u32>, &'a XmlElement)> {
    let mut parts = Vec::new();
    visit_transparent_children(parent, true, &mut Vec::new(), &mut |path, child| {
        if child.matches_name("w", local) {
            parts.push((path.to_vec(), child));
        }
    });
    parts
}

fn scan_field_block_events(root: &XmlElement) -> FieldEvents {
    let mut events = FieldEvents::default();
    let mut modes = Vec::new();
    let mut stack = vec![root];
    while let Some(element) = stack.pop() {
        if element.local_name() == "fldChar" {
            match element.attribute(Some("w"), "fldCharType") {
                Some("begin") => modes.push(FieldMode::Code),
                Some("separate") => match modes.last_mut() {
                    Some(mode) => *mode = FieldMode::Result,
                    None => events.external_separates += 1,
                },
                Some("end") => {
                    if modes.pop().is_none() {
                        events.external_ends += 1;
                    }
                }
                _ => {}
            }
        }
        let children: Vec<_> = element.child_elements().collect();
        stack.extend(children.into_iter().rev());
    }
    events.unmatched_modes = modes;
    events
}

fn top_level_complex_field_indices(block: &BlockContent) -> Vec<usize> {
    let BlockContent::Paragraph(paragraph) = block else {
        return Vec::new();
    };
    paragraph
        .content
        .iter()
        .enumerate()
        .filter_map(|(index, content)| {
            matches!(
                content,
                ParagraphContent::Inline(InlineNode::ComplexField(_))
            )
            .then_some(index)
        })
        .collect()
}

/// Extends every open field's span to the block at `index`, in the phase the field is in.
fn extend_open_fields(records: &mut [FieldRecord], open_fields: &[OpenField], index: usize) {
    for open in open_fields {
        let target = &mut records[open.record];
        match open.mode {
            FieldMode::Code => target.code_end = Some(index),
            FieldMode::Result => target.result_end = Some(index),
        }
    }
}

fn attach_recorded_field_blocks(content: &mut [BlockContent], records: Vec<FieldRecord>) {
    for record in records.into_iter().rev() {
        let owner = record.owner_block;
        let Some(end) = record.result_end.or(record.code_end) else {
            continue;
        };
        let (head, later) = content.split_at_mut(owner + 1);
        let Some(field) = complex_field_mut(head, owner, record.owner_content) else {
            continue;
        };
        if let Some(code_end) = record.code_end {
            let code = structured_or_runs(&mut field.structured_code, &field.field_code);
            code.block_count = Some(code_end - owner);
        }
        if let Some(result_end) = record.result_end {
            let result = structured_or_runs(&mut field.structured_result, &field.field_result);
            result.block_count = Some(result_end - record.code_end.unwrap_or(owner));
        }
        field.project_leaf_tree(&later[..end - owner]);
    }
}

fn structured_or_runs<'a>(
    content: &'a mut Option<StructuredFieldContent>,
    runs: &[Run],
) -> &'a mut StructuredFieldContent {
    content.get_or_insert_with(|| StructuredFieldContent {
        inline: Some(runs.iter().cloned().map(InlineNode::Run).collect()),
        blocks: None,
        block_count: None,
    })
}

pub(crate) fn blocks_hold_field(blocks: &[BlockContent]) -> bool {
    blocks.iter().any(|block| match block {
        BlockContent::Paragraph(paragraph) => {
            paragraph.content.iter().any(|content| match content {
                ParagraphContent::Inline(node) => inline_holds_field(std::slice::from_ref(node)),
                ParagraphContent::Tracked(change) => inline_holds_field(&change.content),
                _ => false,
            })
        }
        BlockContent::Table(table) => table
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .any(|cell| blocks_hold_field(&cell.content)),
        BlockContent::BlockSdt(sdt) => blocks_hold_field(&sdt.content),
        BlockContent::RawXml(_) => false,
    })
}

fn complex_field_mut(
    content: &mut [BlockContent],
    block_index: usize,
    content_index: usize,
) -> Option<&mut ComplexField> {
    let BlockContent::Paragraph(paragraph) = content.get_mut(block_index)? else {
        return None;
    };
    let ParagraphContent::Inline(InlineNode::ComplexField(field)) =
        Arc::make_mut(paragraph).content.get_mut(content_index)?
    else {
        return None;
    };
    Some(field)
}

fn remove_external_field_end_runs(block: &mut BlockContent, count: usize) {
    let BlockContent::Paragraph(paragraph) = block else {
        return;
    };
    let mut remaining = count;
    Arc::make_mut(paragraph).content.retain(|content| {
        if remaining == 0 {
            return true;
        }
        let ParagraphContent::Inline(InlineNode::Run(run)) = content else {
            return true;
        };
        let non_instruction: Vec<_> = run
            .content
            .iter()
            .filter(|content| !matches!(content, RunContent::InstrText { .. }))
            .collect();
        let end_only = !non_instruction.is_empty()
            && non_instruction.iter().all(|content| {
                matches!(
                    content,
                    RunContent::FieldChar { char_type, .. } if char_type == "end"
                )
            });
        if end_only {
            remaining -= 1;
            false
        } else {
            true
        }
    });
}

fn math_paragraph(element: &XmlElement) -> Paragraph {
    Paragraph {
        node_type: "paragraph".to_owned(),
        para_id: None,
        repeated_para_id: None,
        para_id_attribute: None,
        source_ordinal: None,
        field_origins: None,
        text_id: None,
        extra_attributes: Vec::new(),
        formatting: None,
        property_changes: None,
        p_pr_ins: None,
        p_pr_del: None,
        content: vec![ParagraphContent::Inline(InlineNode::Math(MathEquation {
            node_type: MathType::MathEquation,
            display: if element.local_name() == "oMathPara" {
                "block"
            } else {
                "inline"
            }
            .to_owned(),
            omml_xml: element.to_raw_inline_xml(),
            plain_text: {
                let mut text = String::new();
                append_text(element, &mut text);
                (!text.is_empty()).then_some(text)
            },
        }))],
        list_rendering: None,
        rendered_page_break_before: None,
        section_properties: None,
    }
}

fn empty_paragraph() -> Paragraph {
    Paragraph {
        node_type: "paragraph".to_owned(),
        para_id: None,
        repeated_para_id: None,
        para_id_attribute: None,
        source_ordinal: None,
        field_origins: None,
        text_id: None,
        extra_attributes: Vec::new(),
        formatting: None,
        property_changes: None,
        p_pr_ins: None,
        p_pr_del: None,
        content: Vec::new(),
        list_rendering: None,
        rendered_page_break_before: None,
        section_properties: None,
    }
}

fn append_text(element: &XmlElement, output: &mut String) {
    for child in &element.children {
        match child {
            XmlNode::Text(text) | XmlNode::CData(text) => output.push_str(text),
            XmlNode::Element(child) => append_text(child, output),
        }
    }
}

fn find_descendant_by_name<'a>(
    element: &'a XmlElement,
    full_name: &str,
    depth: usize,
) -> Option<&'a XmlElement> {
    if depth > 64 {
        return None;
    }
    if element.name == full_name {
        return Some(element);
    }
    element
        .child_elements()
        .find_map(|child| find_descendant_by_name(child, full_name, depth + 1))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml::{ParseLimits, parse_xml};
    use indexmap::IndexMap;

    fn parse(xml: &str) -> Vec<BlockContent> {
        parse_with(xml, &ParseLimits::default()).0
    }

    fn parse_with(xml: &str, limits: &ParseLimits) -> (Vec<BlockContent>, Vec<String>) {
        let mut budget = ParseBudget::new(limits);
        let document = parse_xml(xml.as_bytes(), "word/document.xml", &mut budget).unwrap();
        let media = IndexMap::new();
        let charts = IndexMap::new();
        let mut smart_art = SmartArtContext::default();
        let mut ids = HexIdAllocator::from_sha256(&"0".repeat(64)).unwrap();
        let blocks = StoryParser {
            relationships: None,
            theme: None,
            styles: None,
            doc_defaults: None,
            numbering: None,
            media: &media,
            charts: &charts,
            smart_art: &mut smart_art,
            budget: &mut budget,
            ids: &mut ids,
            part: "word/document.xml",
        }
        .parse_blocks(document.root().unwrap(), 0, false)
        .unwrap();
        (blocks, smart_art.warnings)
    }

    #[test]
    fn kept_table_properties_take_the_w_prefix_and_declare_the_others() {
        let w = crate::namespaces::W;
        let table = |root: &str| {
            let blocks = parse(&format!(
                r#"<q:body xmlns:q="{w}" xmlns:x="urn:x"{root}><q:tbl><q:tblGrid><q:gridCol q:w="1"/><q:tblGridChange q:id="9"><q:tblGrid/></q:tblGridChange></q:tblGrid><q:tr><q:tblPrEx><q:tblPrExChange q:id="4" x:at="1"><q:tblPrEx/></q:tblPrExChange></q:tblPrEx><q:tc><q:p/></q:tc></q:tr></q:tbl></q:body>"#
            ));
            let BlockContent::Table(table) = &blocks[0] else {
                panic!("{blocks:?}");
            };
            (
                table.grid_change.clone(),
                table.rows[0].property_exceptions.clone(),
            )
        };
        let kept = (
            Some(r#"<w:tblGridChange w:id="9"><w:tblGrid/></w:tblGridChange>"#.to_owned()),
            Some(r#"<w:tblPrEx xmlns:x="urn:x"><w:tblPrExChange w:id="4" x:at="1"><w:tblPrEx/></w:tblPrExChange></w:tblPrEx>"#.to_owned()),
        );
        assert_eq!(table(""), kept);
        assert_eq!(table(&format!(r#" xmlns:w="{w}""#)), kept);
    }

    fn written_table(body: &str) -> String {
        use crate::serializer::{SerializerContext, SerializerDeterminism, serialize_table};
        let blocks = parse(body);
        let BlockContent::Table(table) = &blocks[0] else {
            panic!("{blocks:?}");
        };
        let mut context = SerializerContext::new(&SerializerDeterminism {
            seed: "0".repeat(64),
            now: "2000-01-01T00:00:00.000Z".to_owned(),
        })
        .unwrap();
        serialize_table(table, &mut context).unwrap()
    }

    #[test]
    fn table_properties_write_one_cell_width_under_any_word_prefix() {
        let w = crate::namespaces::W;
        for prefix in ["w", "q"] {
            let table = r#"<q:tbl><q:tblPr><q:tblW q:w="4000" q:type="dxa"/></q:tblPr>
                <q:tblGrid><q:gridCol q:w="4000"/></q:tblGrid><q:tr><q:tc>
                <q:tcPr><q:tcW q:w="2000" q:type="dxa"/></q:tcPr>
                <q:p/></q:tc></q:tr></q:tbl>"#
                .replace("q:", &format!("{prefix}:"));
            let xml = written_table(&format!(
                r#"<w:body xmlns:w="{w}" xmlns:q="{w}">{table}</w:body>"#
            ));
            assert_eq!(xml.matches("<w:tcPr>").count(), 1, "{xml}");
            assert!(!xml.contains("<q:tcPr"));
            assert!(xml.contains(r#"<w:tcW w:w="2000" w:type="dxa"/>"#), "{xml}");
            assert!(xml.contains(r#"<w:gridCol w:w="4000"/>"#), "{xml}");
            assert!(
                xml.contains(r#"<w:tblW w:w="4000" w:type="dxa"/>"#),
                "{xml}"
            );
        }
    }

    #[test]
    fn table_properties_ignore_a_foreign_cell_property_name_when_reading_the_width() {
        let w = crate::namespaces::W;
        let xml = written_table(&format!(
            r#"<w:body xmlns:w="{w}" xmlns:q="{w}"><w:tbl><w:tr><w:tc>
                 <x:tcPr xmlns:x="urn:custom" x:keep="yes"/>
                 <q:tcPr><q:tcW q:w="1700" q:type="dxa"/></q:tcPr>
                 <w:p/></w:tc></w:tr></w:tbl></w:body>"#
        ));
        assert!(xml.contains(r#"<w:tcW w:w="1700" w:type="dxa"/>"#), "{xml}");
        assert!(
            xml.contains(r#"<x:tcPr xmlns:x="urn:custom" x:keep="yes"/>"#),
            "{xml}"
        );
        assert!(!xml.contains("<q:tcPr"));
    }

    #[test]
    fn table_properties_keep_local_extension_bindings_separate_from_word() {
        let w = crate::namespaces::W;
        let mc = crate::xml::namespaces::MC;
        let utc = "http://schemas.microsoft.com/office/word/2023/wordml/word16du";
        let xml = written_table(&format!(
            r#"<w:body xmlns:w="{w}" xmlns:q="{w}" xmlns:mc="{mc}" xmlns:wx0="urn:x">
            <w:tbl><w:tblGrid><w:gridCol w:w="2000"/>
              <q:tblGridChange q:id="9" xmlns:w="{utc}" mc:Ignorable="w">
                <q:tblGrid><q:gridCol q:w="1500"/></q:tblGrid>
              </q:tblGridChange></w:tblGrid>
              <w:tr><q:tblPrEx xmlns:w="{utc}" mc:Ignorable="w">
                <q:shd q:fill="11CC99"/>
                <q:tblPrExChange q:id="4" w:dateUtc="2026-03-01T10:00:00Z" wx0:custom="1">
                  <q:tblPrEx xmlns:w="{w}"><w:jc w:val="center"/></q:tblPrEx>
                </q:tblPrExChange>
              </q:tblPrEx><w:tc><w:p/></w:tc></w:tr></w:tbl></w:body>"#
        ));
        assert!(xml.contains(r#"<w:tblGridChange w:id="9""#), "{xml}");
        assert!(xml.contains(r#"<w:gridCol w:w="1500"/>"#), "{xml}");
        assert!(xml.contains(r#"<w:shd w:fill="11CC99"/>"#), "{xml}");
        assert!(xml.contains(r#"<w:tblPrExChange w:id="4""#), "{xml}");
        assert!(xml.contains(r#"<w:jc w:val="center"/>"#), "{xml}");
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        let document = parse_xml(xml.as_bytes(), "word/document.xml", &mut budget).unwrap();
        let table = document.root().unwrap();
        let change = table.find_deep("w", "tblGridChange").unwrap();
        let row = table.find_deep("w", "tblPrEx").unwrap();
        for element in [change, row] {
            let alias = element.attribute(Some("mc"), "Ignorable").unwrap();
            assert_ne!(alias, "w");
            assert_ne!(alias, "wx0");
            assert_eq!(element.attribute(Some("xmlns"), alias), Some(utc));
        }
        let alias = row.attribute(Some("mc"), "Ignorable").unwrap();
        let info = row.child("w", "tblPrExChange").unwrap();
        assert_eq!(
            info.attribute(Some(alias), "dateUtc"),
            Some("2026-03-01T10:00:00Z")
        );
        assert_eq!(info.attribute(Some("wx0"), "custom"), Some("1"));
    }

    fn text_box_chain_story(levels: usize, leaf: &str) -> String {
        let mut story = format!("<w:p><w:r><w:t>{leaf}</w:t></w:r></w:p>");
        for _ in 0..levels {
            story = format!(
                r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="100" cy="50"/><a:graphic><a:graphicData><wpg:wgp><wps:wsp><wps:cNvPr id="2"/><wps:txbx><w:txbxContent>{story}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
            );
        }
        story
    }

    fn text_box_body(story: &str) -> String {
        format!(
            r#"<w:body xmlns:w="w" xmlns:wp="wp" xmlns:a="a" xmlns:wps="wps" xmlns:wpg="wpg">{story}</w:body>"#
        )
    }

    fn nested_text_box_chain(levels: usize, leaf: &str) -> String {
        text_box_body(&text_box_chain_story(levels, leaf))
    }

    fn contains(blocks: &[BlockContent], text: &str) -> bool {
        serde_json::to_string(blocks).unwrap().contains(text)
    }

    #[test]
    fn group_text_boxes_nested_past_four_levels_open_without_their_text() {
        let limits = ParseLimits::default();
        let (blocks, warnings) = parse_with(&nested_text_box_chain(4, "deepest"), &limits);
        assert!(contains(&blocks, "deepest"));
        assert!(warnings.is_empty());
        for levels in [5, 20] {
            let (blocks, warnings) = parse_with(&nested_text_box_chain(levels, "deepest"), &limits);
            assert_eq!(blocks.len(), 1);
            assert!(!contains(&blocks, "deepest"));
            assert_eq!(warnings, [crate::shape::GROUP_TEXT_BOX_NESTING_WARNING]);
        }
    }

    #[test]
    fn group_text_boxes_nested_past_the_scene_depth_open_with_a_warning() {
        let group = |levels: usize| {
            format!(
                r#"<w:body xmlns:w="w" xmlns:wp="wp" xmlns:a="a" xmlns:wps="wps" xmlns:wpg="wpg"><w:p><w:r><w:drawing><wp:inline><wp:extent cx="100" cy="50"/><a:graphic><a:graphicData><wpg:wgp>{}<wps:wsp><wps:cNvPr id="2"/><wps:txbx><w:txbxContent><w:p><w:r><w:t>deep</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>{}</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>"#,
                "<wpg:grpSp>".repeat(levels),
                "</wpg:grpSp>".repeat(levels)
            )
        };
        let limits = ParseLimits::default();
        let (blocks, warnings) = parse_with(&group(crate::shape::MAX_SCENE_DEPTH - 1), &limits);
        assert!(contains(&blocks, "deep"));
        assert!(warnings.is_empty());
        for levels in [
            crate::shape::MAX_SCENE_DEPTH,
            crate::shape::MAX_SCENE_DEPTH + 40,
        ] {
            let (blocks, warnings) = parse_with(&group(levels), &limits);
            assert_eq!(blocks.len(), 1);
            assert!(!contains(&blocks, "deep"));
            assert_eq!(warnings, [crate::shape::GROUP_SCENE_LIMIT_WARNING]);
        }
    }

    #[test]
    fn nested_group_text_box_stories_share_one_budget_and_open_past_it() {
        let limits = ParseLimits {
            max_xml_bytes: 1024 * 1024,
            ..ParseLimits::default()
        };
        let large = "x".repeat(700 * 1024);
        let (blocks, warnings) = parse_with(&nested_text_box_chain(1, &large), &limits);
        assert!(contains(&blocks, &large));
        assert!(warnings.is_empty());
        let leaf = "y".repeat(200 * 1024);
        let chain = text_box_chain_story(3, &leaf);
        let (single, warnings) = parse_with(&text_box_body(&chain), &limits);
        assert!(warnings.is_empty());
        let single = serde_json::to_string(&single)
            .unwrap()
            .matches(&leaf)
            .count();
        let (both, warnings) = parse_with(&text_box_body(&chain.repeat(2)), &limits);
        assert_eq!(both.len(), 2);
        assert_eq!(warnings, [crate::shape::GROUP_TEXT_BOX_BUDGET_WARNING]);
        let both = serde_json::to_string(&both).unwrap().matches(&leaf).count();
        assert!(single > 0 && both < 2 * single);
    }

    #[test]
    fn preserves_block_sdts_empty_paragraphs_math_and_nested_tables() {
        let blocks = parse(
            r#"<w:body xmlns:w="w" xmlns:m="m">
              <w:p/>
              <w:sdt><w:sdtPr><w:alias w:val="box"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>x</w:t></w:r></w:p><w:tbl/></w:sdtContent></w:sdt>
              <m:oMathPara><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></m:oMathPara>
            </w:body>"#,
        );
        let BlockContent::Paragraph(empty) = &blocks[0] else {
            panic!("empty paragraph")
        };
        assert!(empty.content.is_empty());
        let BlockContent::BlockSdt(sdt) = &blocks[1] else {
            panic!("block sdt")
        };
        assert_eq!(sdt.properties.alias.as_deref(), Some("box"));
        assert!(matches!(sdt.content[1], BlockContent::Table(_)));
        let BlockContent::Paragraph(math) = &blocks[2] else {
            panic!("math block")
        };
        assert!(matches!(
            math.content[0],
            ParagraphContent::Inline(InlineNode::Math(_))
        ));
    }

    #[test]
    fn pins_fields_and_bookmarks_spanning_blocks() {
        let blocks = parse(
            r#"<w:body xmlns:w="w">
              <w:p><w:bookmarkStart w:id="1" w:name="span"/><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r></w:p>
              <w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>entry</w:t></w:r></w:p>
              <w:tbl/>
              <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkEnd w:id="1"/></w:p>
            </w:body>"#,
        );
        let BlockContent::Paragraph(opening) = &blocks[0] else {
            panic!("opening")
        };
        assert!(matches!(
            opening.content[0],
            ParagraphContent::Inline(InlineNode::BookmarkStart(_))
        ));
        let field = opening
            .content
            .iter()
            .find_map(|content| match content {
                ParagraphContent::Inline(InlineNode::ComplexField(field)) => Some(field),
                _ => None,
            })
            .unwrap();
        let result = field.structured_result.as_ref().unwrap();
        assert_eq!(result.block_count, Some(3));
        assert!(result.blocks.is_none());
        assert!(matches!(blocks[2], BlockContent::Table(_)));
        let BlockContent::Paragraph(closing) = &blocks[3] else {
            panic!("closing")
        };
        assert_eq!(closing.content.len(), 1);
        assert!(matches!(
            closing.content[0],
            ParagraphContent::Inline(InlineNode::BookmarkEnd(_))
        ));
    }

    #[test]
    fn row_revisions_round_trip_before_property_changes() {
        use crate::serializer::{SerializerContext, SerializerDeterminism, serialize_table_row};

        let ins = r#"<w:ins w:id="7" w:author="Alice"/>"#;
        let del = r#"<w:del w:id="8" w:author="Carol"/>"#;
        let change = concat!(
            r#"<w:trPrChange w:id="9" w:author="Bob">"#,
            "<w:trPr><w:cantSplit/></w:trPr></w:trPrChange>"
        );
        let row = |marks: &str| format!("<w:tr><w:trPr>{marks}</w:trPr></w:tr>");
        let pair = row(&format!("{ins}{del}{change}"));
        let blocks = parse(&format!(
            r#"<w:body xmlns:w="w"><w:tbl>{pair}{}{}</w:tbl></w:body>"#,
            row(ins),
            row(del)
        ));
        let BlockContent::Table(table) = &blocks[0] else {
            panic!("table")
        };
        let mut context = SerializerContext::new(&SerializerDeterminism {
            seed: "0".repeat(64),
            now: "2000-01-01T00:00:00.000Z".to_owned(),
        })
        .unwrap();
        let mut serialize = |row: &TableRow| serialize_table_row(row, &mut context).unwrap();
        let paired = &table.rows[0];
        let json = serde_json::to_value(paired).unwrap();
        assert_eq!(json["structuralChange"]["type"], "tableRowInsertion");
        assert_eq!(json["structuralChange"]["info"]["author"], "Alice");
        assert_eq!(json["structuralDeletion"]["author"], "Carol");
        assert_eq!(serialize(paired), pair);
        for (single, mark) in table.rows[1..].iter().zip([ins, del]) {
            let json = serde_json::to_value(single).unwrap();
            assert!(json.get("structuralDeletion").is_none());
            assert_eq!(serialize(single), row(mark));
        }

        let mut deleted = table.rows[2].clone();
        deleted.structural_deletion = Some(paired.structural_change.as_ref().unwrap().info.clone());
        assert_eq!(serialize(&deleted), row(del));
        deleted.structural_change = None;
        deleted.structural_deletion = paired.structural_deletion.clone();
        assert_eq!(serialize(&deleted), row(del));
    }

    #[test]
    fn parses_typed_rows_cells_and_nested_tables_through_the_same_dispatcher() {
        let blocks = parse(
            r#"<w:body xmlns:w="w"><w:tbl>
              <w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblpPr w:horzAnchor="page"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/></w:tblGrid>
              <w:tr><w:trPr><w:tblHeader/></w:trPr>
                <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>
                  <w:p><w:r><w:t>outer</w:t></w:r></w:p>
                  <w:tbl><w:tr><w:tc/></w:tr></w:tbl>
                </w:tc>
              </w:tr>
            </w:tbl></w:body>"#,
        );
        let BlockContent::Table(table) = &blocks[0] else {
            panic!("table")
        };
        assert_eq!(table.column_widths.as_deref(), Some(&[2000.0, 3000.0][..]));
        assert!(crate::table::is_floating_table(table));
        assert!(crate::table::has_header_row(table));
        assert_eq!(crate::table::get_table_column_count(table), 2);
        assert_eq!(crate::table::get_table_text(table), "outer");
        let cell = &table.rows[0].cells[0];
        assert!(crate::table::is_cell_horizontally_merged(cell));
        assert!(matches!(cell.content[1], BlockContent::Table(_)));
        let BlockContent::Table(nested) = &cell.content[1] else {
            unreachable!()
        };
        assert!(matches!(
            nested.rows[0].cells[0].content[0],
            BlockContent::Paragraph(_)
        ));
    }

    #[test]
    fn text_box_story_uses_the_shared_dispatcher_for_ordered_blocks() {
        let blocks = parse(
            r#"<w:body xmlns:w="w" xmlns:wp="wp" xmlns:a="a" xmlns:wps="wps"><w:p><w:r><w:drawing>
              <wp:inline><wp:extent cx="914400" cy="457200"/><a:graphic><a:graphicData><wps:wsp>
                <wps:txbx><w:txbxContent>
                  <w:p><w:r><w:t>first</w:t></w:r></w:p>
                  <w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                  <w:sdt><w:sdtPr><w:alias w:val="nested"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>
                </w:txbxContent></wps:txbx>
              </wps:wsp></a:graphicData></a:graphic></wp:inline>
            </w:drawing></w:r></w:p></w:body>"#,
        );
        let BlockContent::Paragraph(paragraph) = &blocks[0] else {
            panic!("paragraph")
        };
        let shape = paragraph
            .content
            .iter()
            .find_map(|content| match content {
                ParagraphContent::Inline(InlineNode::Run(run)) => {
                    run.content.iter().find_map(|content| match content {
                        RunContent::Shape { shape, .. } => Some(shape.as_ref()),
                        _ => None,
                    })
                }
                _ => None,
            })
            .expect("text box shape");
        let content = &shape.text_body.as_ref().expect("text body").content;
        assert_eq!(
            content
                .iter()
                .map(|block| block["type"].as_str().unwrap())
                .collect::<Vec<_>>(),
            ["paragraph", "table", "blockSdt"]
        );
        assert_eq!(
            content[1]["rows"][0]["cells"][0]["content"][0]["type"],
            "paragraph"
        );
    }

    #[test]
    fn a_strict_text_box_reads_as_in_every_other_file() {
        let shape = r#"<wps:wsp><wps:cNvPr id="1"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="190500" y="95250"/><a:ext cx="762000" cy="381000"/></a:xfrm></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr lIns="9525" anchor="ctr"/></wps:wsp>"#;
        let read = |shape: &str| {
            let blocks = parse(&format!(
                r#"<w:body xmlns:w="w" xmlns:wp="http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing" xmlns:a="a" xmlns:wps="wps" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"><w:p><w:r><w:drawing><wp:inline><wp:extent cx="3810000" cy="1905000"/><wp:docPr id="1"/><a:graphic><a:graphicData>{shape}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>"#
            ));
            serde_json::to_value(blocks).unwrap()
        };
        let strict = shape
            .replace("w:txbxContent", "wne:txbxContent")
            .replace("<wps:", "<wp:")
            .replace("</wps:", "</wp:");
        assert_eq!(read(&strict), read(shape));
        assert!(read(&strict).to_string().contains(r#""text":"Boxed""#));
    }

    #[test]
    fn grouped_text_boxes_keep_recursive_block_stories_and_body_properties() {
        let blocks = parse(
            r#"<w:body xmlns:w="w" xmlns:wp="wp" xmlns:a="a" xmlns:wps="wps" xmlns:wpg="wpg"><w:p><w:r><w:drawing>
              <wp:inline><wp:extent cx="3810000" cy="1905000"/><wp:docPr id="1"/><a:graphic><a:graphicData><wpg:wgp>
                <wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1905000"/><a:chOff x="95250" y="47625"/><a:chExt cx="1905000" cy="952500"/></a:xfrm></wpg:grpSpPr>
                <wps:wsp><wps:cNvPr id="2"/><wps:spPr><a:xfrm><a:off x="190500" y="95250"/><a:ext cx="762000" cy="381000"/></a:xfrm></wps:spPr>
                  <wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Alpha</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                  <wps:bodyPr lIns="9525" tIns="19050" anchor="ctr"/>
                </wps:wsp>
                <wpg:grpSp><wpg:grpSpPr><a:xfrm><a:off x="1047750" y="428625"/><a:ext cx="762000" cy="381000"/><a:chOff x="0" y="0"/><a:chExt cx="381000" cy="190500"/></a:xfrm></wpg:grpSpPr>
                  <wps:wsp><wps:cNvPr id="3"/><wps:spPr><a:xfrm><a:off x="47625" y="23812"/><a:ext cx="285750" cy="142875"/></a:xfrm></wps:spPr>
                    <wps:txbx><w:txbxContent><w:sdt><w:sdtPr><w:alias w:val="label"/></w:sdtPr><w:sdtContent>
                      <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Beta</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    </w:sdtContent></w:sdt></w:txbxContent></wps:txbx><wps:bodyPr lIns="0" tIns="0"/>
                  </wps:wsp>
                </wpg:grpSp>
              </wpg:wgp></a:graphicData></a:graphic></wp:inline>
            </w:drawing></w:r></w:p></w:body>"#,
        );
        let BlockContent::Paragraph(paragraph) = &blocks[0] else {
            panic!("paragraph")
        };
        let ParagraphContent::Inline(InlineNode::Run(run)) = &paragraph.content[0] else {
            panic!("run")
        };
        assert_eq!(run.content.len(), 1);
        let RunContent::Shape { shape, .. } = &run.content[0] else {
            panic!("group")
        };
        let children = shape.children.as_ref().unwrap();
        assert_eq!(children.len(), 2);
        let alpha = &children[0];
        let body = alpha.text_body.as_ref().unwrap();
        assert_eq!(body.content[0]["content"][0]["content"][0]["text"], "Alpha");
        assert_eq!(body.content[0]["content"][0]["formatting"]["bold"], true);
        assert_eq!(body.anchor.as_deref(), Some("middle"));
        assert_eq!(body.margins.as_ref().unwrap().left, Some(9525.0));
        assert_eq!(alpha.offset.as_ref().unwrap().x, 190500.0);
        assert_eq!(alpha.offset.as_ref().unwrap().y, 95250.0);
        assert_eq!(alpha.size.width, 1524000.0);
        let nested = &children[1];
        let beta = &nested.children.as_ref().unwrap()[0];
        let content = &beta.text_body.as_ref().unwrap().content;
        assert_eq!(content.len(), 1);
        assert_eq!(content[0]["type"], "blockSdt");
        assert_eq!(content[0]["properties"]["alias"], "label");
        assert_eq!(content[0]["content"][0]["type"], "table");
        assert_eq!(
            content[0]["content"][0]["rows"][0]["cells"][0]["content"][0]["content"][0]["content"]
                [0]["text"],
            "Beta"
        );
        assert_eq!(nested.offset.as_ref().unwrap().x, 1905000.0);
        assert_eq!(beta.offset.as_ref().unwrap().x, 2095500.0);
        assert_eq!(beta.size.width, 1143000.0);
        let scene = shape.scene.as_ref().unwrap().root.as_ref().unwrap();
        assert_eq!(
            scene.children.as_ref().unwrap()[0]
                .shape
                .as_ref()
                .unwrap()
                .text_body,
            alpha.text_body
        );
    }

    #[test]
    fn text_boxes_inside_wrapped_runs_are_enriched() {
        let blocks = parse(
            r#"<w:body xmlns:w="w" xmlns:wp="wp" xmlns:a="a" xmlns:wps="wps"><w:p>
              <w:r><w:t>lead</w:t></w:r>
              <w:smartTag w:element="place"><w:r><w:drawing>
                <wp:inline><wp:extent cx="914400" cy="457200"/><a:graphic><a:graphicData><wps:wsp>
                  <wps:txbx><w:txbxContent><w:p><w:r><w:t>boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                </wps:wsp></a:graphicData></a:graphic></wp:inline>
              </w:drawing></w:r></w:smartTag>
            </w:p></w:body>"#,
        );
        let BlockContent::Paragraph(paragraph) = &blocks[0] else {
            panic!("paragraph")
        };
        let ParagraphContent::Inline(InlineNode::Run(run)) = &paragraph.content[1] else {
            panic!("wrapped run")
        };
        let shape = run
            .content
            .iter()
            .find_map(|content| match content {
                RunContent::Shape { shape, .. } => Some(shape.as_ref()),
                _ => None,
            })
            .expect("text box shape");
        let content = &shape.text_body.as_ref().expect("text body").content;
        assert_eq!(content[0]["content"][0]["content"][0]["text"], "boxed");
    }

    #[test]
    fn cell_story_keeps_block_field_ownership_and_order() {
        let blocks = parse(
            r#"<w:body xmlns:w="w"><w:tbl><w:tr><w:tc>
              <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>TOC</w:instrText></w:r></w:p>
              <w:p><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>entry</w:t></w:r></w:p>
              <w:tbl/>
              <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            </w:tc></w:tr></w:tbl></w:body>"#,
        );
        let BlockContent::Table(table) = &blocks[0] else {
            panic!("table")
        };
        let content = &table.rows[0].cells[0].content;
        assert!(matches!(content[0], BlockContent::Paragraph(_)));
        assert!(matches!(content[1], BlockContent::Paragraph(_)));
        assert!(matches!(content[2], BlockContent::Table(_)));
        assert!(matches!(content[3], BlockContent::Paragraph(_)));
        let BlockContent::Paragraph(opening) = &content[0] else {
            unreachable!()
        };
        let field = opening
            .content
            .iter()
            .find_map(|content| match content {
                ParagraphContent::Inline(InlineNode::ComplexField(field)) => Some(field),
                _ => None,
            })
            .unwrap();
        assert_eq!(
            field
                .structured_result
                .as_ref()
                .and_then(|result| result.block_count),
            Some(3)
        );
    }

    #[test]
    fn body_and_cell_level_custom_xml_wrappers_are_transparent() {
        let blocks = parse(
            r#"<w:body xmlns:w="w">
              <w:customXml w:uri="urn:x" w:element="section">
                <w:customXmlPr><w:placeholder w:val="p"/></w:customXmlPr>
                <w:p><w:r><w:t>wrapped</w:t></w:r></w:p>
                <w:tbl><w:tr><w:tc>
                  <w:customXml w:element="cell"><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:customXml>
                </w:tc></w:tr></w:tbl>
              </w:customXml>
            </w:body>"#,
        );
        assert_eq!(blocks.len(), 2);
        let BlockContent::Paragraph(paragraph) = &blocks[0] else {
            panic!("paragraph")
        };
        let ParagraphContent::Inline(InlineNode::Run(run)) = &paragraph.content[0] else {
            panic!("run")
        };
        assert!(matches!(
            &run.content[0],
            RunContent::Text { text, .. } if text == "wrapped"
        ));
        let BlockContent::Table(table) = &blocks[1] else {
            panic!("table")
        };
        assert_eq!(crate::table::get_table_text(table), "cell");
    }

    #[test]
    fn sdt_and_custom_xml_wrapped_rows_and_cells_are_flattened() {
        let blocks = parse(
            r#"<w:body xmlns:w="w"><w:tbl>
              <w:sdt><w:sdtPr><w:alias w:val="row"/></w:sdtPr><w:sdtContent>
                <w:tr>
                  <w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>
                  <w:sdt><w:sdtContent><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt>
                  <w:customXml w:element="cell"><w:tc><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:customXml>
                </w:tr>
              </w:sdtContent></w:sdt>
              <w:customXml w:element="row"><w:tr><w:tc><w:p><w:r><w:t>d</w:t></w:r></w:p></w:tc></w:tr></w:customXml>
            </w:tbl></w:body>"#,
        );
        let BlockContent::Table(table) = &blocks[0] else {
            panic!("table")
        };
        assert_eq!(table.rows.len(), 2);
        assert_eq!(table.rows[0].cells.len(), 3);
        assert_eq!(crate::table::get_table_text(table), "a\tb\tc\nd");
    }

    #[test]
    fn table_row_cell_and_nesting_budgets_fail_stably_before_unbounded_growth() {
        fn parse_with_limits(
            xml: &str,
            limits: &ParseLimits,
        ) -> Result<Vec<BlockContent>, ParseError> {
            let mut budget = ParseBudget::new(limits);
            let document = parse_xml(xml.as_bytes(), "word/document.xml", &mut budget).unwrap();
            let media = IndexMap::new();
            let charts = IndexMap::new();
            let mut smart_art = SmartArtContext::default();
            let mut ids = HexIdAllocator::from_sha256(&"0".repeat(64)).unwrap();
            StoryParser {
                relationships: None,
                theme: None,
                styles: None,
                doc_defaults: None,
                numbering: None,
                media: &media,
                charts: &charts,
                smart_art: &mut smart_art,
                budget: &mut budget,
                ids: &mut ids,
                part: "word/document.xml",
            }
            .parse_blocks(document.root().unwrap(), 0, false)
        }

        let rows = parse_with_limits(
            r#"<w:body xmlns:w="w"><w:tbl><w:tr/><w:tr/></w:tbl></w:body>"#,
            &ParseLimits {
                max_table_rows: 1,
                ..ParseLimits::default()
            },
        )
        .unwrap_err();
        assert!(matches!(
            rows,
            ParseError::ResourceLimit {
                kind: "tableRows",
                ..
            }
        ));

        let cells = parse_with_limits(
            r#"<w:body xmlns:w="w"><w:tbl><w:tr><w:tc/><w:tc/></w:tr></w:tbl></w:body>"#,
            &ParseLimits {
                max_table_cells: 1,
                ..ParseLimits::default()
            },
        )
        .unwrap_err();
        assert!(matches!(
            cells,
            ParseError::ResourceLimit {
                kind: "tableCells",
                ..
            }
        ));

        let depth = parse_with_limits(
            r#"<w:body xmlns:w="w"><w:tbl><w:tr><w:tc><w:tbl><w:tr><w:tc/></w:tr></w:tbl></w:tc></w:tr></w:tbl></w:body>"#,
            &ParseLimits {
                max_nesting_depth: 1,
                ..ParseLimits::default()
            },
        )
        .unwrap_err();
        assert!(matches!(
            depth,
            ParseError::ResourceLimit {
                kind: "nestingDepth",
                ..
            }
        ));
    }
}
