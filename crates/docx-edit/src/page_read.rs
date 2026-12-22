//! Typed reads of the retained page layout.

use std::collections::{HashMap, HashSet};
use std::ptr;

use docx_layout::header_footer::HeaderFooterKind;
use docx_layout::page_text::{PageFields, page_fields, run_text};
use docx_layout::placement::{
    PlacedItem, PlacedParagraph, PlacedRegion, PlacedTable, PlacementInput, PlacementIssueKind,
    place_layout_window,
};
use docx_layout::types::{
    ChartBlock, ImageRun, LayoutBlock, ParagraphBlock, Run, ShapeBlock, TableBlock, TableCell,
    TypesetRow,
};
use ooxml_drawingml::chart::{ChartSeries, ChartSpace};
use ooxml_text::math::MathItem;
use serde::Deserialize;

use crate::heading::{OutlineInputs, resolve_heading};
use crate::seed::SourceMetadata;

/// A window into a whole document.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct DocumentPages {
    /// Total pages, including those outside the window.
    pub page_count: usize,
    pub pages: Vec<DocumentPage>,
}

/// The body and separate stories shown on one page.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct DocumentPage {
    /// Zero-based physical page index.
    pub index: usize,
    /// Body text in reading order, including list markers and table rows. An
    /// equation reads as its characters in order.
    pub text: String,
    pub paragraphs: Vec<PageParagraph>,
    /// Outer tables. Nested tables belong to their cells.
    pub tables: Vec<PageTable>,
    pub images: Vec<PageImage>,
    pub charts: Vec<PageChart>,
    pub header: String,
    pub footer: String,
    /// Footnotes and endnotes placed here.
    pub notes: String,
}

/// The lines of a body paragraph on this page.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct PageParagraph {
    /// Word's `w14:paraId`.
    pub id: Option<String>,
    pub text: String,
    /// Zero is the top heading level. Only for body flow.
    pub outline_level: Option<u8>,
    /// List number or bullet on the first line, excluded from `text`.
    pub marker: Option<String>,
    pub in_table: bool,
    pub continued_from_previous: bool,
    pub continued_on_next: bool,
}

/// A table fragment in reading order.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct PageTable {
    pub rows: Vec<PageTableRow>,
    pub continued_from_previous: bool,
    pub continued_on_next: bool,
}

/// The visible part of one row.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct PageTableRow {
    /// Zero-based source row index.
    pub index: usize,
    pub cells: Vec<PageTableCell>,
    pub repeated_header: bool,
    pub continued_from_previous: bool,
    pub continued_on_next: bool,
}

/// A cell with its nested table fragments.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct PageTableCell {
    /// Paragraphs separated by newlines, preserving tabs and line breaks.
    pub text: String,
    /// Number of grid columns spanned.
    pub grid_span: Option<u32>,
    /// Vertical merge role, `restart` or `continue`.
    pub v_merge: Option<String>,
    pub tables: Vec<PageTable>,
}

/// A body picture, sized in points.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct PageImage {
    pub rel_id: Option<String>,
    pub alt_text: Option<String>,
    pub width: f64,
    pub height: f64,
}

/// A chart and its cached data.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct PageChart {
    pub chart_type: String,
    pub title: Option<String>,
    pub alt_text: Option<String>,
    pub categories: Vec<String>,
    pub series: Vec<PageChartSeries>,
    /// Series excluded by parser limits.
    pub omitted_series: usize,
    /// Points excluded by parser limits, once per series index.
    pub omitted_points: usize,
}

/// One series, with missing or non-finite numbers represented by `None`.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct PageChartSeries {
    pub name: Option<String>,
    pub values: Vec<Option<f64>>,
    /// The series' own scatter or bubble coordinates.
    pub x_values: Vec<Option<f64>>,
    pub number_format: Option<String>,
}

fn numbers(values: Vec<f64>) -> Vec<Option<f64>> {
    values
        .into_iter()
        .map(|n| n.is_finite().then_some(n))
        .collect()
}

fn read_chart(block: &ChartBlock) -> Result<PageChart, String> {
    let chart = ChartSpace::deserialize(&block.chart)
        .map_err(|error| format!("cannot read chart data: {error}"))?;
    let mut result = PageChart {
        chart_type: chart
            .plot_groups
            .first()
            .and_then(|g| g.chart_type.clone())
            .unwrap_or(chart.chart_type),
        title: chart.title,
        alt_text: block
            .chart
            .get("description")
            .and_then(|v| v.as_str())
            .map(str::to_owned),
        omitted_series: chart.omitted_series,
        omitted_points: chart.omitted_points,
        ..Default::default()
    };
    let add = |series: ChartSeries| {
        let x = series.x_values.unwrap_or_default();
        let numeric_labels = !x.is_empty()
            && series.categories.len() == x.len()
            && series.categories.iter().zip(&x).all(|(s, n)| {
                (s.is_empty() && !n.is_finite())
                    || s.parse::<f64>()
                        .is_ok_and(|v| v == *n || (!v.is_finite() && !n.is_finite()))
            });
        if result.categories.is_empty() && !numeric_labels {
            result.categories = series.categories;
        }
        result.series.push(PageChartSeries {
            name: series.name,
            values: numbers(series.values),
            x_values: numbers(x),
            number_format: series.value_format,
        });
    };
    if chart.plot_groups.is_empty() {
        chart.series.into_iter().for_each(add);
    } else {
        chart
            .plot_groups
            .into_iter()
            .flat_map(|group| group.series)
            .for_each(add);
    }
    Ok(result)
}

#[derive(Default)]
struct Seen {
    lines: HashMap<*const ParagraphBlock, usize>,
    blocks: HashSet<*const LayoutBlock>,
    units: HashMap<*const Run, Vec<u16>>,
    columns: HashMap<*const TableBlock, HashMap<(usize, usize), usize>>,
}

impl Seen {
    fn first_line(&mut self, paragraph: &PlacedParagraph<'_>) -> usize {
        let end = self
            .lines
            .entry(ptr::from_ref(paragraph.block))
            .or_default();
        let first = paragraph.lines.start.max(*end);
        *end = (*end).max(paragraph.lines.end);
        first
    }

    fn remember(&mut self, items: &[PlacedItem<'_>]) {
        for item in items {
            match item {
                PlacedItem::Paragraph(p) if !p.repeated_header => {
                    self.first_line(p);
                }
                PlacedItem::Block(block) => {
                    self.blocks.insert(ptr::from_ref(*block));
                }
                _ => {}
            }
        }
    }
}

pub(crate) fn read_pages(
    input: PlacementInput<'_>,
    headings: &HashMap<String, u8>,
    source: Option<&SourceMetadata>,
    start: usize,
    limit: Option<usize>,
) -> Result<DocumentPages, String> {
    let page_count = input.layout.pages.len();
    let end = start
        .saturating_add(limit.unwrap_or(usize::MAX))
        .min(page_count);
    let mut result = DocumentPages {
        page_count,
        pages: Vec::new(),
    };
    if start >= end {
        return Ok(result);
    }
    let placements = place_layout_window(&input, start..end);
    for issue in placements.issues {
        let problem = match issue.kind {
            PlacementIssueKind::UnresolvedFragment => "unresolved layout fragment",
            PlacementIssueKind::UnmeasuredBand => "missing measured header or footer",
            PlacementIssueKind::MissingNote { .. } => "missing measured note",
            PlacementIssueKind::NoteOverflow { .. }
            | PlacementIssueKind::NoteReferenceElsewhere { .. } => continue,
        };
        return Err(format!("{problem} on page {}", issue.page_index + 1));
    }
    let mut seen = Seen::default();
    for placed in placements.pages {
        let mut page = DocumentPage {
            index: placed.page_index,
            ..Default::default()
        };
        for region in placed.regions {
            if placed.page_index < start {
                seen.remember(&region.items);
                continue;
            }
            let mut reader = Reader {
                page: &mut page,
                body: matches!(region.region, PlacedRegion::Body { .. }),
                fields: page_fields(placed.page, input.layout),
                headings,
                source,
                seen: &mut seen,
            };
            let text = reader.region(&region.items)?;
            let target = match region.region {
                PlacedRegion::Body { .. } => &mut page.text,
                PlacedRegion::Band { kind, .. } => match kind {
                    HeaderFooterKind::Header => &mut page.header,
                    HeaderFooterKind::Footer => &mut page.footer,
                },
                PlacedRegion::Note { .. } => &mut page.notes,
            };
            append(target, &text);
        }
        if placed.page_index >= start {
            result.pages.push(page);
        }
    }
    Ok(result)
}

fn append(out: &mut String, text: &str) {
    if !text.trim().is_empty() {
        if !out.is_empty() {
            out.push('\n');
        }
        out.push_str(text);
    }
}

struct Reader<'a> {
    page: &'a mut DocumentPage,
    body: bool,
    fields: PageFields<'a>,
    headings: &'a HashMap<String, u8>,
    source: Option<&'a SourceMetadata>,
    seen: &'a mut Seen,
}

#[derive(Clone, Copy, Default)]
struct Context {
    in_table: bool,
    repeated: bool,
    in_shape: bool,
}

impl Reader<'_> {
    fn region(&mut self, mut items: &[PlacedItem<'_>]) -> Result<String, String> {
        let mut out = String::new();
        while let Some((item, rest)) = items.split_first() {
            items = rest;
            match item {
                PlacedItem::Table(table) => {
                    let mut cells = Cells {
                        paths: &table.cell_paths,
                        items,
                        next: 0,
                    };
                    let table = self.table(table, &mut cells, 0)?;
                    items = &items[cells.next..];
                    append(&mut out, &table.text());
                    if self.body && !table.rows.is_empty() {
                        self.page.tables.push(table);
                    }
                }
                _ => self.item(item, Context::default(), &mut out)?,
            }
        }
        Ok(out)
    }

    fn item(
        &mut self,
        item: &PlacedItem<'_>,
        context: Context,
        out: &mut String,
    ) -> Result<(), String> {
        match item {
            PlacedItem::Paragraph(p) => {
                let first = if self.body && context.in_table && !context.repeated {
                    self.seen.first_line(p)
                } else {
                    p.lines.start
                };
                if first < p.lines.end || p.measure.lines.is_empty() {
                    let lines = p
                        .measure
                        .lines
                        .get(first..p.lines.end)
                        .ok_or("invalid paragraph lines")?;
                    self.paragraph(
                        p.block,
                        lines,
                        first > 0 || p.continued_from_previous,
                        p.continued_on_next,
                        context,
                        out,
                    )?;
                }
            }
            PlacedItem::Block(block) => {
                if self.body && !context.repeated && !self.seen.blocks.insert(ptr::from_ref(*block))
                {
                    return Ok(());
                }
                match block {
                    LayoutBlock::TextBox(text_box) => {
                        self.inner(&text_box.content, context, out)?
                    }
                    LayoutBlock::Shape(shape) => self.shape(shape, context, out)?,
                    LayoutBlock::Chart(chart) => self.chart(chart, context)?,
                    LayoutBlock::Image(image) if self.body && !context.repeated => {
                        self.picture(
                            image.relationship_id.as_deref(),
                            image.alt.as_deref(),
                            image.width,
                            image.height,
                        );
                    }
                    _ => {}
                }
            }
            PlacedItem::Table(_) => return Err("unresolved nested table".into()),
        }
        Ok(())
    }

    fn inner(
        &mut self,
        paragraphs: &[ParagraphBlock],
        mut context: Context,
        out: &mut String,
    ) -> Result<(), String> {
        context.in_shape = true;
        for paragraph in paragraphs {
            self.paragraph(paragraph, &[], false, false, context, out)?;
        }
        Ok(())
    }

    fn shape(
        &mut self,
        shape: &ShapeBlock,
        context: Context,
        out: &mut String,
    ) -> Result<(), String> {
        if !shape.is_deletion {
            if let Some(text) = &shape.inner_text {
                self.inner(text, context, out)?;
            }
            for child in &shape.children {
                self.shape(child, context, out)?;
            }
        }
        Ok(())
    }

    fn picture(&mut self, id: Option<&str>, alt: Option<&str>, width: f64, height: f64) {
        self.page.images.push(PageImage {
            rel_id: id.map(str::to_owned),
            alt_text: alt.map(str::to_owned),
            width: width * 0.75,
            height: height * 0.75,
        });
    }

    fn chart(&mut self, chart: &ChartBlock, context: Context) -> Result<(), String> {
        if self.body && !context.repeated && !chart.is_deletion {
            self.page.charts.push(read_chart(chart)?);
        }
        Ok(())
    }

    fn image(
        &mut self,
        image: &ImageRun,
        context: Context,
        out: &mut String,
    ) -> Result<(), String> {
        if let Some(chart) = &image.inline_chart {
            self.chart(chart, context)?;
        } else if let Some(shape) = &image.inline_shape {
            self.shape(shape, context, out)?;
        } else if self.body && !context.repeated && image.horizontal_rule != Some(true) {
            self.picture(
                image.relationship_id.as_deref(),
                image.alt.as_deref(),
                image.width,
                image.height,
            );
        }
        Ok(())
    }

    fn paragraph(
        &mut self,
        block: &ParagraphBlock,
        lines: &[TypesetRow],
        continued_from_previous: bool,
        continued_on_next: bool,
        context: Context,
        out: &mut String,
    ) -> Result<(), String> {
        let mut text = String::new();
        let mut drawings = Vec::new();
        let mut read = |index: usize, start: usize, end: usize| {
            let Some(run) = block.runs.get(index) else {
                return;
            };
            let format = match run {
                Run::Text(t) => &t.fmt,
                Run::LineBreak(br) => {
                    if !br.is_deletion {
                        text.push('\n');
                    }
                    return;
                }
                _ if end == 0 => return,
                Run::Image(image) => {
                    match &image.inline_math {
                        _ if image.is_deletion == Some(true) => {}
                        Some(math) => {
                            text.extend(math.items.iter().filter_map(|item| match item {
                                MathItem::Glyph { text, .. } => Some(text.as_str()),
                                MathItem::Rule { .. } => None,
                            }))
                        }
                        None => drawings.push(image),
                    }
                    return;
                }
                Run::Tab(tab) => &tab.fmt,
                Run::Field(field) => &field.fmt,
                _ => return,
            };
            if format.is_deletion == Some(true) || format.hidden == Some(true) {
                return;
            }
            if let Some(value) = run_text(run, self.fields) {
                if matches!(run, Run::Text(_)) && (start != 0 || end != usize::MAX) {
                    let units = self
                        .seen
                        .units
                        .entry(ptr::from_ref(run))
                        .or_insert_with(|| value.encode_utf16().collect());
                    let end = end.min(units.len());
                    text.push_str(&String::from_utf16_lossy(&units[start.min(end)..end]));
                } else {
                    text.push_str(&value);
                }
            }
        };
        if lines.is_empty() {
            for index in 0..block.runs.len() {
                read(index, 0, usize::MAX);
            }
        } else {
            for line in lines {
                for index in line.head_run..=line.tail_run {
                    let start = if index == line.head_run {
                        line.head_char
                    } else {
                        0
                    };
                    let end = if index == line.tail_run {
                        line.tail_char
                    } else {
                        usize::MAX
                    };
                    read(index, start, end);
                }
            }
        }
        if !text.trim().is_empty() {
            let attrs = block.attrs.as_ref();
            let marker = attrs
                .filter(|a| {
                    !continued_from_previous
                        && a.list_marker_hidden != Some(true)
                        && a.list_marker_revision.as_deref() != Some("del")
                })
                .and_then(|a| a.list_marker.as_ref())
                .filter(|s| !s.is_empty())
                .cloned();
            if let Some(label) = &marker {
                append(out, &format!("{label} {text}"));
            } else {
                append(out, &text);
            }
            if self.body && !context.repeated {
                let outline_level = if context.in_table || context.in_shape {
                    None
                } else if let Some(id) = &block.para_id {
                    self.headings.get(id).copied()
                } else {
                    resolve_heading(
                        &OutlineInputs {
                            effective: None,
                            direct: None,
                            style_id: attrs.and_then(|a| a.style_id.as_deref()),
                        },
                        self.source,
                    )
                    .map(|h| h.outline_level)
                };
                self.page.paragraphs.push(PageParagraph {
                    id: block.para_id.clone(),
                    text,
                    outline_level,
                    marker,
                    in_table: context.in_table,
                    continued_from_previous,
                    continued_on_next,
                });
            }
        }
        for image in drawings {
            self.image(image, context, out)?;
        }
        Ok(())
    }

    fn table(
        &mut self,
        table: &PlacedTable<'_>,
        cells: &mut Cells<'_, '_>,
        depth: usize,
    ) -> Result<PageTable, String> {
        let mut content = HashMap::<(usize, usize), PageTableCell>::new();
        let mut repeated = HashSet::new();
        for row in &table.rows {
            if row.repeated_header {
                repeated.insert(row.row_index);
            }
        }
        while let Some(&(r, c, _)) = cells.paths.get(cells.next).and_then(|p| p.get(depth)) {
            let item = &cells.items[cells.next];
            cells.next += 1;
            let row = &table.block.rows[r];
            let cell = &row.cells[c];
            if row.tracked_del.is_some() || deleted_cell(cell) {
                while cells
                    .paths
                    .get(cells.next)
                    .is_some_and(|p| p.len() > depth + 1)
                {
                    cells.next += 1;
                }
                continue;
            }
            let target = content.entry((r, c)).or_default();
            if let PlacedItem::Table(nested) = item {
                let nested = self.table(nested, cells, depth + 1)?;
                append(&mut target.text, &nested.text());
                if !nested.rows.is_empty() {
                    target.tables.push(nested);
                }
            } else {
                let context = Context {
                    in_table: true,
                    repeated: repeated.contains(&r) || table.repeated_header,
                    in_shape: false,
                };
                self.item(item, context, &mut target.text)?;
            }
        }
        let mut rows = Vec::new();
        for placed in &table.rows {
            let r = placed.row_index;
            let row = &table.block.rows[r];
            if row.tracked_del.is_some() {
                continue;
            }
            let mut cells = Vec::new();
            for (c, cell) in row.cells.iter().enumerate() {
                if !deleted_cell(cell) {
                    let mut value = content.remove(&(r, c)).unwrap_or_default();
                    value.set_span(cell, false);
                    cells.push(value);
                }
            }
            rows.push(PageTableRow {
                index: row.source_row.map_or(r, |index| index as usize),
                cells,
                repeated_header: placed.repeated_header,
                continued_from_previous: placed.continued_from_previous,
                continued_on_next: placed.continued_on_next,
            });
        }
        // A merged cell can still paint after its source row has left the page.
        if !content.is_empty()
            && let Some(row) = rows.iter_mut().find(|row| !row.repeated_header)
        {
            let columns = self
                .seen
                .columns
                .entry(ptr::from_ref(table.block))
                .or_insert_with(|| {
                    docx_layout::table_grid::resolve_cell_grid(table.block)
                        .into_iter()
                        .map(|cell| ((cell.row_index, cell.cell_index), cell.column_index))
                        .collect()
                });
            let mut carried = Vec::with_capacity(content.len());
            for ((r, c), mut value) in content {
                if !value.text.is_empty() || !value.tables.is_empty() {
                    value.set_span(&table.block.rows[r].cells[c], true);
                    carried.push((columns[&(r, c)], value));
                }
            }
            carried.sort_unstable_by_key(|(column, _)| *column);
            let mut carried = carried.into_iter().peekable();
            let mut column = 0usize;
            for cell in std::mem::take(&mut row.cells) {
                while let Some((_, value)) = carried.next_if(|(start, _)| *start <= column) {
                    column += value.grid_span.unwrap_or(1) as usize;
                    row.cells.push(value);
                }
                column += cell.grid_span.unwrap_or(1) as usize;
                row.cells.push(cell);
            }
            row.cells.extend(carried.map(|(_, value)| value));
        }
        Ok(PageTable {
            rows,
            continued_from_previous: table.continued_from_previous,
            continued_on_next: table.continued_on_next,
        })
    }
}

struct Cells<'i, 'a> {
    items: &'i [PlacedItem<'a>],
    paths: &'i [Vec<(usize, usize, usize)>],
    next: usize,
}

fn deleted_cell(cell: &TableCell) -> bool {
    cell.tracked_marker
        .as_ref()
        .and_then(|v| v.get("kind"))
        .and_then(|v| v.as_str())
        == Some("del")
}

impl PageTableCell {
    fn set_span(&mut self, cell: &TableCell, carried: bool) {
        self.grid_span = cell.col_span.filter(|n| *n > 1.0).map(|n| n as u32);
        self.v_merge = if carried || cell.merge_continuation == Some(true) {
            Some("continue".to_owned())
        } else if cell.row_span.is_some_and(|n| n > 1.0) {
            Some("restart".to_owned())
        } else {
            None
        };
    }
}

impl PageTable {
    fn text(&self) -> String {
        let mut text = String::new();
        for row in &self.rows {
            let line = row
                .cells
                .iter()
                .map(|cell| cell.text.replace(['\n', '\t'], " "))
                .collect::<Vec<_>>()
                .join("\t");
            append(&mut text, &line);
        }
        text
    }
}
