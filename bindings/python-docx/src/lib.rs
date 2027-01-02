//! PyO3 bindings over the `betteroffice-docx` facade.

mod pages;

use std::collections::BTreeMap;
use std::fs;
use std::io;
use std::path::PathBuf;
use std::sync::OnceLock;

use pyo3::create_exception;
use pyo3::exceptions::{
    PyException, PyIndexError, PyKeyError, PyRuntimeWarning, PyTypeError, PyValueError,
};
use pyo3::prelude::*;
use pyo3::types::{PyBool, PyBytes, PyDict, PyInt, PyString};
use python_common::{host_font, map_io_error};

use betteroffice_docx::{
    BlockContent, ContentControlQuery, ContentControlsOptions, DisplayList,
    Document as CoreDocument, DocxStructuredContent, DroppedParagraph, DroppedStructure, EditCtx,
    EditOrigin, Error as CoreError, ExportOptions, HeaderFooter, ImageScope, InlineNode,
    KeptParagraph, KeptUnchanged, LayoutInput, MarkdownOptions, NoteKind, Paragraph,
    ParagraphContent, ParseLimits, PdfOptions, PdfWarning as CorePdfWarning, PdfWarningKind,
    Receipt, RevisionView, Run, RunContent, SaveOptions, SaveReport, Section, StorySelection,
    Table, get_paragraph_text,
};

const MAX_FONT_BYTES: usize = 32 * 1024 * 1024;

/// The engine builds and discards an editing document per call, so one client
/// ID serves every edit this binding makes.
const EDIT_CLIENT_ID: u64 = 1;

create_exception!(
    _betteroffice_docx,
    DocxError,
    PyException,
    "Base class for every error raised by the engine."
);
create_exception!(
    _betteroffice_docx,
    ParseError,
    DocxError,
    "The document could not be read."
);
create_exception!(
    _betteroffice_docx,
    EditError,
    DocxError,
    "The engine rejected an edit."
);
create_exception!(
    _betteroffice_docx,
    UnsupportedEditError,
    EditError,
    "The engine cannot rewrite this paragraph yet."
);
create_exception!(
    _betteroffice_docx,
    LayoutError,
    DocxError,
    "Pagination or display-list construction failed."
);
create_exception!(
    _betteroffice_docx,
    RenderError,
    DocxError,
    "Rasterization failed or exceeded a resource limit."
);
create_exception!(
    _betteroffice_docx,
    ExportError,
    DocxError,
    "The engine refused a structured export's or a content-control listing's options."
);

fn page_index(index: &Bound<'_, PyAny>, invalid: impl Fn() -> PyErr) -> PyResult<usize> {
    if index.is_instance_of::<PyBool>() {
        return Err(invalid());
    }
    index.extract::<usize>().map_err(|_| invalid())
}

fn png_target_index(target: &Bound<'_, PyAny>) -> PyResult<usize> {
    let invalid =
        || PyValueError::new_err("target must be a dict containing only a nonnegative page index");
    let target = target.cast::<PyDict>().map_err(|_| invalid())?;
    if target.len() != 1 {
        return Err(invalid());
    }
    let index = target.get_item("page")?.ok_or_else(invalid)?;
    page_index(&index, invalid)
}

fn map_error(error: CoreError) -> PyErr {
    let message = error.to_string();
    match error {
        CoreError::Parse(docx_parse::ParseError::ResourceLimit {
            kind: "nestingDepth",
            ..
        }) => {
            let error = ParseError::new_err(message);
            Python::attach(|py| {
                let _ = error.value(py).setattr("code", "nestingDepth");
            });
            error
        }
        CoreError::Parse(_) => ParseError::new_err(message),
        CoreError::Edit(_) | CoreError::Operation(_) => EditError::new_err(message),
        CoreError::ParagraphNotFound(_) | CoreError::AmbiguousParagraph(_) => {
            PyKeyError::new_err(message)
        }
        CoreError::ParagraphIndexOutOfRange { .. } => PyIndexError::new_err(message),
        CoreError::UnsupportedParagraphEdit(_) => UnsupportedEditError::new_err(message),
        CoreError::Layout(_) | CoreError::DisplayList(_) => LayoutError::new_err(message),
        CoreError::Font(_) | CoreError::Image(_) => PyValueError::new_err(message),
        CoreError::ResourceLimit(_)
        | CoreError::Render(_)
        | CoreError::RenderTooLarge { .. }
        | CoreError::RenderAreaTooLarge { .. } => RenderError::new_err(message),
        CoreError::Export(_) => ExportError::new_err(message),
        _ => DocxError::new_err(message),
    }
}

/// [`map_error`], with an export refusal attached to its `ExportError` as the `failure` dict.
fn map_export_error(py: Python<'_>, error: CoreError) -> PyErr {
    let CoreError::Export(failure) = &error else {
        return map_error(error);
    };
    let exception = ExportError::new_err(error.to_string());
    if let Ok(failure) = to_dict(py, serde_json::to_string(failure)) {
        let _ = exception.value(py).setattr("failure", failure);
    }
    exception
}

fn parse_limits(limits: Option<&Bound<'_, PyDict>>) -> PyResult<ParseLimits> {
    let mut parsed = ParseLimits::default();
    let Some(limits) = limits else {
        return Ok(parsed);
    };
    for (key, value) in limits.iter() {
        let key = key
            .extract::<String>()
            .map_err(|_| PyTypeError::new_err("parse limit names must be strings"))?;
        let value = value.extract::<usize>()?;
        match key.as_str() {
            "max_xml_bytes" => parsed.max_xml_bytes = value,
            "max_xml_events" => parsed.max_xml_events = value,
            "max_xml_text_bytes" => parsed.max_xml_text_bytes = value,
            "max_xml_depth" => parsed.max_xml_depth = value,
            "max_attributes_per_element" => parsed.max_attributes_per_element = value,
            "max_attribute_bytes" => parsed.max_attribute_bytes = value,
            "max_relationships" => parsed.max_relationships = value,
            "max_leaf_values" => parsed.max_leaf_values = value,
            "max_blocks" => parsed.max_blocks = value,
            "max_paragraphs" => parsed.max_paragraphs = value,
            "max_tables" => parsed.max_tables = value,
            "max_table_rows" => parsed.max_table_rows = value,
            "max_table_cells" => parsed.max_table_cells = value,
            "max_notes" => parsed.max_notes = value,
            "max_comments" => parsed.max_comments = value,
            "max_nesting_depth" => parsed.max_nesting_depth = value,
            other => {
                return Err(PyValueError::new_err(format!(
                    "unknown parse limit {other:?}"
                )));
            }
        }
    }
    Ok(parsed)
}

fn parse_origin(origin: &str) -> PyResult<EditOrigin> {
    match origin.to_ascii_lowercase().as_str() {
        "local" => Ok(EditOrigin::Local),
        "agent" => Ok(EditOrigin::Agent),
        "remote" => Ok(EditOrigin::Remote),
        "system" => Ok(EditOrigin::System),
        other => Err(PyValueError::new_err(format!(
            "origin must be local, agent, remote, or system, not {other:?}"
        ))),
    }
}

fn parse_revision_view(view: &str) -> PyResult<RevisionView> {
    match view {
        "accepted" => Ok(RevisionView::Accepted),
        "original" => Ok(RevisionView::Original),
        "markup" => Ok(RevisionView::Markup),
        other => Err(PyValueError::new_err(format!(
            "revision_view must be accepted, original, or markup, not {other:?}"
        ))),
    }
}

fn parse_story(story: &str) -> PyResult<StorySelection> {
    match story {
        "body" => Ok(StorySelection::Body),
        "headers" => Ok(StorySelection::Headers),
        "footers" => Ok(StorySelection::Footers),
        "footnotes" => Ok(StorySelection::Footnotes),
        "endnotes" => Ok(StorySelection::Endnotes),
        "comments" => Ok(StorySelection::Comments),
        other => Err(PyValueError::new_err(format!(
            "stories may name body, headers, footers, footnotes, endnotes, or comments, not {other:?}"
        ))),
    }
}

fn export_options(
    revision_view: &str,
    stories: Option<Vec<String>>,
    include_formatting: bool,
    max_blocks: u32,
    max_bytes: u32,
) -> PyResult<ExportOptions> {
    Ok(ExportOptions {
        revision_view: parse_revision_view(revision_view)?,
        stories: stories
            .map(|stories| stories.iter().map(|story| parse_story(story)).collect())
            .transpose()?,
        include_formatting: Some(include_formatting),
        max_blocks: Some(max_blocks),
        max_bytes: Some(max_bytes),
    })
}

fn controls_options(
    stories: Option<Vec<String>>,
    max_controls: u32,
    max_bytes: u32,
) -> PyResult<ContentControlsOptions> {
    Ok(ContentControlsOptions {
        stories: stories
            .map(|stories| stories.iter().map(|story| parse_story(story)).collect())
            .transpose()?,
        max_controls: Some(max_controls),
        max_bytes: Some(max_bytes),
    })
}

/// An engine value's JSON as the equivalent Python dict.
fn to_dict<'py>(py: Python<'py>, json: serde_json::Result<String>) -> PyResult<Bound<'py, PyAny>> {
    let text = json.map_err(|error| DocxError::new_err(error.to_string()))?;
    py.import("json")?.call_method1("loads", (text,))
}

/// Render structured content (an `export_structured` dict) as Markdown.
/// `block_markers=False` omits numbered comments and leaves `anchors` empty.
#[pyfunction]
#[pyo3(signature = (content, *, max_bytes = 8_388_608, block_markers = true))]
fn render_docx_markdown<'py>(
    py: Python<'py>,
    content: &Bound<'py, PyAny>,
    max_bytes: u32,
    block_markers: bool,
) -> PyResult<Bound<'py, PyAny>> {
    let text = py
        .import("json")?
        .call_method1("dumps", (content,))?
        .extract::<String>()?;
    let content: DocxStructuredContent = serde_json::from_str(&text)
        .map_err(|error| PyValueError::new_err(format!("invalid structured content: {error}")))?;
    let options = MarkdownOptions {
        max_bytes: Some(max_bytes),
        block_markers: Some(block_markers),
    };
    let rendered = py
        .detach(|| betteroffice_docx::render_docx_markdown(&content, &options))
        .map_err(|error| map_export_error(py, error))?;
    to_dict(py, serde_json::to_string(&rendered))
}

fn origin_name(origin: EditOrigin) -> &'static str {
    match origin {
        EditOrigin::Local => "local",
        EditOrigin::Agent => "agent",
        EditOrigin::Remote => "remote",
        EditOrigin::System => "system",
    }
}

fn extract_page_index(page: &Bound<'_, PyAny>) -> PyResult<usize> {
    page.extract::<usize>()
        .map_err(|_| PyIndexError::new_err(format!("page index {page} out of range")))
}

/// Renders `Option<String>` the way Python would, not the way Rust would.
fn optional_repr(value: &Option<String>) -> String {
    value
        .as_ref()
        .map_or_else(|| "None".to_owned(), |text| format!("{text:?}"))
}

fn join_text<'a>(parts: impl Iterator<Item = &'a str>) -> String {
    parts
        .filter(|part| !part.is_empty())
        .collect::<Vec<_>>()
        .join("\n")
}

/// The text of one run. `separators` mirrors the engine's own paragraph
/// extraction, which keeps tabs and breaks only for top-level runs.
fn run_text(run: &Run, separators: bool) -> String {
    let mut text = String::new();
    for content in &run.content {
        match content {
            RunContent::Text { text: value, .. } => text.push_str(value),
            RunContent::Tab if separators => text.push('\t'),
            RunContent::Break { break_type, .. } if separators => {
                text.push(if break_type.as_deref() == Some("page") {
                    '\u{000c}'
                } else {
                    '\n'
                });
            }
            _ => {}
        }
    }
    text
}

/// Every run whose text `get_paragraph_text` would emit, paired with whether
/// it contributes tabs and breaks.
fn paragraph_runs(paragraph: &Paragraph) -> Vec<(&Run, bool)> {
    let mut runs = Vec::new();
    for content in &paragraph.content {
        let ParagraphContent::Inline(node) = content else {
            continue;
        };
        match node {
            InlineNode::Run(run) => runs.push((run, true)),
            InlineNode::Hyperlink(link) => {
                for child in &link.children {
                    if let InlineNode::Run(run) = child {
                        runs.push((run, false));
                    }
                }
            }
            InlineNode::SimpleField(field) => {
                runs.extend(field.content.iter().map(|run| (run, false)));
            }
            InlineNode::ComplexField(field) => {
                runs.extend(field.field_result.iter().map(|run| (run, false)));
            }
            _ => {}
        }
    }
    runs
}

fn collect_paragraphs<'a>(blocks: &'a [BlockContent], output: &mut Vec<&'a Paragraph>) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) => output.push(paragraph),
            BlockContent::Table(table) => {
                for row in &table.rows {
                    for cell in &row.cells {
                        collect_paragraphs(&cell.content, output);
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => collect_paragraphs(&sdt.content, output),
            BlockContent::RawXml(_) => {}
        }
    }
}

fn paragraphs_of(blocks: &[BlockContent]) -> Vec<PyParagraph> {
    let mut found = Vec::new();
    collect_paragraphs(blocks, &mut found);
    found.into_iter().map(PyParagraph::from_core).collect()
}

fn collect_tables<'a>(blocks: &'a [BlockContent], output: &mut Vec<&'a Table>) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(_) | BlockContent::RawXml(_) => {}
            BlockContent::Table(table) => {
                output.push(table);
                for row in &table.rows {
                    for cell in &row.cells {
                        collect_tables(&cell.content, output);
                    }
                }
            }
            BlockContent::BlockSdt(sdt) => collect_tables(&sdt.content, output),
        }
    }
}

fn tables_of(blocks: &[BlockContent]) -> Vec<PyTable> {
    let mut found = Vec::new();
    collect_tables(blocks, &mut found);
    found.into_iter().map(PyTable::from_core).collect()
}

/// One styled run of text inside a paragraph.
#[pyclass(
    module = "betteroffice_docx",
    name = "TextRun",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyTextRun {
    #[pyo3(get)]
    text: String,
    #[pyo3(get)]
    bold: Option<bool>,
    #[pyo3(get)]
    italic: Option<bool>,
    #[pyo3(get)]
    underline: Option<String>,
    #[pyo3(get)]
    strike: Option<bool>,
    #[pyo3(get)]
    font_size: Option<f64>,
    #[pyo3(get)]
    font_family: Option<String>,
    #[pyo3(get)]
    color: Option<String>,
    #[pyo3(get)]
    style_id: Option<String>,
    #[pyo3(get)]
    highlight: Option<String>,
}

impl PyTextRun {
    fn from_core(run: &Run, separators: bool) -> Self {
        let formatting = run.formatting.as_ref();
        Self {
            text: run_text(run, separators),
            bold: formatting.and_then(|format| format.bold),
            italic: formatting.and_then(|format| format.italic),
            underline: formatting
                .and_then(|format| format.underline.as_ref())
                .map(|underline| underline.style.clone()),
            strike: formatting.and_then(|format| format.strike),
            // `w:sz` counts half-points.
            font_size: formatting
                .and_then(|format| format.font_size)
                .map(|size| size / 2.0),
            font_family: formatting
                .and_then(|format| format.font_family.as_ref())
                .and_then(|family| family.ascii.clone().or_else(|| family.h_ansi.clone())),
            color: formatting
                .and_then(|format| format.color.as_ref())
                .and_then(|color| color.rgb.clone()),
            style_id: formatting.and_then(|format| format.style_id.clone()),
            highlight: formatting.and_then(|format| format.highlight.clone()),
        }
    }
}

#[pymethods]
impl PyTextRun {
    fn __repr__(&self) -> String {
        format!("TextRun({:?})", self.text)
    }
}

#[pyclass(
    module = "betteroffice_docx",
    name = "Paragraph",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyParagraph {
    #[pyo3(get)]
    id: Option<String>,
    #[pyo3(get)]
    style: Option<String>,
    #[pyo3(get)]
    alignment: Option<String>,
    #[pyo3(get)]
    runs: Vec<PyTextRun>,
    #[pyo3(get)]
    text: String,
}

impl PyParagraph {
    fn from_core(paragraph: &Paragraph) -> Self {
        let formatting = paragraph.formatting.as_ref();
        Self {
            id: paragraph.para_id.clone(),
            style: formatting.and_then(|format| format.style_id.clone()),
            alignment: formatting.and_then(|format| format.alignment.clone()),
            runs: paragraph_runs(paragraph)
                .into_iter()
                .map(|(run, separators)| PyTextRun::from_core(run, separators))
                .collect(),
            text: get_paragraph_text(paragraph),
        }
    }
}

#[pymethods]
impl PyParagraph {
    fn __repr__(&self) -> String {
        format!(
            "Paragraph(id={}, text={:?})",
            optional_repr(&self.id),
            self.text
        )
    }
}

#[pyclass(
    module = "betteroffice_docx",
    name = "TableCell",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyTableCell {
    #[pyo3(get)]
    paragraphs: Vec<PyParagraph>,
    #[pyo3(get)]
    tables: Vec<PyTable>,
    #[pyo3(get)]
    text: String,
    #[pyo3(get)]
    grid_span: Option<i64>,
    #[pyo3(get)]
    v_merge: Option<String>,
}

impl PyTableCell {
    fn from_core(cell: &betteroffice_docx::TableCell) -> Self {
        let paragraphs = paragraphs_of(&cell.content);
        let tables = tables_of(&cell.content);
        let text = join_text(paragraphs.iter().map(|paragraph| paragraph.text.as_str()));
        let formatting = cell.formatting.as_ref();
        Self {
            paragraphs,
            tables,
            text,
            grid_span: formatting
                .and_then(|format| format.grid_span)
                .and_then(whole_number),
            v_merge: formatting.and_then(|format| format.v_merge.clone()),
        }
    }
}

/// `value` as an integer, when it is one that an `f64` holds exactly.
fn whole_number(value: f64) -> Option<i64> {
    const EXACT: f64 = 9_007_199_254_740_992.0;
    (value.fract() == 0.0 && value.abs() <= EXACT).then_some(value as i64)
}

#[pymethods]
impl PyTableCell {
    fn __repr__(&self) -> String {
        format!("TableCell(text={:?})", self.text)
    }
}

#[pyclass(
    module = "betteroffice_docx",
    name = "TableRow",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyTableRow {
    #[pyo3(get)]
    cells: Vec<PyTableCell>,
    #[pyo3(get)]
    text: String,
}

impl PyTableRow {
    fn from_core(row: &betteroffice_docx::TableRow) -> Self {
        let cells: Vec<PyTableCell> = row.cells.iter().map(PyTableCell::from_core).collect();
        let text = cells
            .iter()
            .map(|cell| cell.text.as_str())
            .collect::<Vec<_>>()
            .join("\t");
        Self { cells, text }
    }
}

#[pymethods]
impl PyTableRow {
    fn __len__(&self) -> usize {
        self.cells.len()
    }

    fn __repr__(&self) -> String {
        format!("TableRow(cells={})", self.cells.len())
    }
}

#[pyclass(
    module = "betteroffice_docx",
    name = "Table",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyTable {
    #[pyo3(get)]
    rows: Vec<PyTableRow>,
    #[pyo3(get)]
    column_widths: Option<Vec<f64>>,
    #[pyo3(get)]
    text: String,
}

impl PyTable {
    fn from_core(table: &Table) -> Self {
        let rows: Vec<PyTableRow> = table.rows.iter().map(PyTableRow::from_core).collect();
        let text = join_text(rows.iter().map(|row| row.text.as_str()));
        Self {
            rows,
            column_widths: table.column_widths.clone(),
            text,
        }
    }
}

#[pymethods]
impl PyTable {
    fn __len__(&self) -> usize {
        self.rows.len()
    }

    fn __repr__(&self) -> String {
        format!("Table(rows={})", self.rows.len())
    }
}

/// One section's page setup and content. Lengths are twips: 1440 to the inch.
#[pyclass(
    module = "betteroffice_docx",
    name = "Section",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PySection {
    #[pyo3(get)]
    id: Option<String>,
    #[pyo3(get)]
    page_width: Option<f64>,
    #[pyo3(get)]
    page_height: Option<f64>,
    #[pyo3(get)]
    orientation: Option<String>,
    #[pyo3(get)]
    margin_top: Option<f64>,
    #[pyo3(get)]
    margin_bottom: Option<f64>,
    #[pyo3(get)]
    margin_left: Option<f64>,
    #[pyo3(get)]
    margin_right: Option<f64>,
    #[pyo3(get)]
    paragraphs: Vec<PyParagraph>,
    #[pyo3(get)]
    text: String,
}

impl PySection {
    fn from_core(section: &Section) -> Self {
        let properties = &section.properties;
        let paragraphs = paragraphs_of(&section.content);
        let text = join_text(paragraphs.iter().map(|paragraph| paragraph.text.as_str()));
        Self {
            id: section.id.clone().or_else(|| properties.section_id.clone()),
            page_width: properties.page_width,
            page_height: properties.page_height,
            orientation: properties.orientation.clone(),
            margin_top: properties.margin_top,
            margin_bottom: properties.margin_bottom,
            margin_left: properties.margin_left,
            margin_right: properties.margin_right,
            paragraphs,
            text,
        }
    }
}

#[pymethods]
impl PySection {
    fn __repr__(&self) -> String {
        format!(
            "Section(id={}, paragraphs={})",
            optional_repr(&self.id),
            self.paragraphs.len()
        )
    }
}

#[pyclass(
    module = "betteroffice_docx",
    name = "HeaderFooter",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyHeaderFooter {
    #[pyo3(get)]
    rel_id: String,
    #[pyo3(get)]
    kind: String,
    #[pyo3(get)]
    paragraphs: Vec<PyParagraph>,
    #[pyo3(get)]
    text: String,
}

impl PyHeaderFooter {
    fn from_core(entry: &(String, HeaderFooter)) -> Self {
        let (rel_id, story) = entry;
        let paragraphs = paragraphs_of(&story.content);
        let text = join_text(paragraphs.iter().map(|paragraph| paragraph.text.as_str()));
        Self {
            rel_id: rel_id.clone(),
            kind: story.hdr_ftr_type.clone(),
            paragraphs,
            text,
        }
    }
}

#[pymethods]
impl PyHeaderFooter {
    fn __repr__(&self) -> String {
        format!(
            "HeaderFooter(rel_id={:?}, kind={:?})",
            self.rel_id, self.kind
        )
    }
}

/// How much of each kind the document holds.
#[pyclass(module = "betteroffice_docx", name = "Structure", frozen)]
pub struct PyStructure {
    #[pyo3(get)]
    body_paragraphs: usize,
    #[pyo3(get)]
    body_tables: usize,
    #[pyo3(get)]
    sections: usize,
    #[pyo3(get)]
    headers: usize,
    #[pyo3(get)]
    footers: usize,
    #[pyo3(get)]
    footnotes: usize,
    #[pyo3(get)]
    endnotes: usize,
}

#[pymethods]
impl PyStructure {
    fn __repr__(&self) -> String {
        format!(
            "Structure(body_paragraphs={}, body_tables={}, sections={})",
            self.body_paragraphs, self.body_tables, self.sections
        )
    }
}

/// What an edit touched. Offsets are UTF-16 code units inside the paragraph.
#[pyclass(module = "betteroffice_docx", name = "Edit", frozen)]
pub struct PyEdit {
    #[pyo3(get)]
    para_id: Option<String>,
    #[pyo3(get)]
    index: Option<usize>,
    #[pyo3(get)]
    story: Option<String>,
    #[pyo3(get)]
    start: Option<u32>,
    #[pyo3(get)]
    end: Option<u32>,
    #[pyo3(get)]
    new_para_ids: Vec<String>,
    #[pyo3(get)]
    revision_ids: Vec<String>,
}

impl PyEdit {
    fn from_core(receipt: Receipt) -> Self {
        let range = receipt.range;
        Self {
            para_id: range.as_ref().map(|range| range.start.para.clone()),
            index: None,
            story: range.as_ref().map(|range| range.start.story.clone()),
            start: range.as_ref().map(|range| range.start.offset),
            end: range.as_ref().map(|range| range.end.offset),
            new_para_ids: receipt.new_para_ids,
            revision_ids: receipt.revision_ids,
        }
    }
}

#[pymethods]
impl PyEdit {
    fn __repr__(&self) -> String {
        format!(
            "Edit(para_id={}, start={}, end={})",
            optional_repr(&self.para_id),
            offset_repr(self.start),
            offset_repr(self.end)
        )
    }
}

fn offset_repr(offset: Option<u32>) -> String {
    offset.map_or_else(|| "None".to_owned(), |offset| offset.to_string())
}

/// A paginated document as the renderer's drawing contract.
#[pyclass(
    module = "betteroffice_docx",
    name = "DisplayList",
    frozen,
    from_py_object
)]
pub struct PyDisplayList {
    inner: DisplayList,
    payload: OnceLock<Py<PyString>>,
    #[pyo3(get)]
    contract_version: Option<u32>,
}

impl Clone for PyDisplayList {
    fn clone(&self) -> Self {
        Self::new(self.inner.clone())
    }
}

impl PyDisplayList {
    fn new(inner: DisplayList) -> Self {
        Self {
            contract_version: inner.contract_version,
            inner,
            payload: OnceLock::new(),
        }
    }

    fn payload<'py>(&self, py: Python<'py>) -> Result<Bound<'py, PyString>, serde_json::Error> {
        if let Some(text) = self.payload.get() {
            return Ok(text.bind(py).clone());
        }
        let text = py.detach(|| serde_json::to_string(&self.inner))?;
        let text = PyString::new(py, &text).unbind();
        Ok(self.payload.get_or_init(|| text).bind(py).clone())
    }
}

#[pymethods]
impl PyDisplayList {
    /// Adopt a display list produced elsewhere, so it can be rasterized here.
    #[staticmethod]
    fn from_json(text: &str) -> PyResult<Self> {
        let inner: DisplayList = serde_json::from_str(text)
            .map_err(|error| PyValueError::new_err(format!("invalid display list: {error}")))?;
        Ok(Self::new(inner))
    }

    #[getter]
    fn json<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyString>> {
        self.payload(py)
            .map_err(|error| LayoutError::new_err(error.to_string()))
    }

    #[getter]
    fn primitives(&self) -> usize {
        self.inner
            .pages
            .iter()
            .map(|page| page.primitives.len())
            .sum()
    }

    fn to_dict<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyAny>> {
        let payload = self.json(py)?;
        py.import("json")?.call_method1("loads", (payload,))
    }

    fn write(&self, py: Python<'_>, path: PathBuf) -> PyResult<()> {
        let payload = self
            .payload(py)
            .map_err(|error| map_io_error(&io::Error::from(error), &path))?;
        let bytes = payload.encode_utf8()?;
        let bytes = bytes.as_bytes();
        py.detach(|| fs::write(&path, bytes))
            .map_err(|error| map_io_error(&error, &path))
    }

    fn __len__(&self) -> usize {
        self.inner.pages.len()
    }

    fn __repr__(&self) -> String {
        format!(
            "DisplayList(pages={}, primitives={})",
            self.inner.pages.len(),
            self.primitives()
        )
    }
}

/// A paginated document: the page boxes plus the display list that paints them.
#[pyclass(module = "betteroffice_docx", name = "Layout", frozen)]
pub struct PyLayout {
    payload: String,
    #[pyo3(get)]
    pages: usize,
    display_list: Py<PyDisplayList>,
}

#[pymethods]
impl PyLayout {
    #[getter]
    fn display_list(&self, py: Python<'_>) -> Py<PyDisplayList> {
        self.display_list.clone_ref(py)
    }

    #[getter]
    fn json(&self) -> &str {
        &self.payload
    }

    fn to_dict<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyAny>> {
        py.import("json")?
            .call_method1("loads", (self.payload.as_str(),))
    }

    fn write(&self, py: Python<'_>, path: PathBuf) -> PyResult<()> {
        py.detach(|| fs::write(&path, self.payload.as_bytes()))
            .map_err(|error| map_io_error(&error, &path))
    }

    fn __len__(&self) -> usize {
        self.pages
    }

    fn __repr__(&self) -> String {
        format!("Layout(pages={})", self.pages)
    }
}

/// One rasterized page. `skipped_images` counts the image references the
/// backend could not resolve and left undrawn; `skipped_effects` counts, by
/// kind, the effects it left out of primitives it otherwise drew.
#[pyclass(module = "betteroffice_docx", name = "Png", frozen)]
pub struct PyPng {
    data: Vec<u8>,
    #[pyo3(get)]
    skipped_images: usize,
    #[pyo3(get)]
    skipped_effects: BTreeMap<String, usize>,
}

#[pymethods]
impl PyPng {
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.data)
    }

    fn write(&self, py: Python<'_>, path: PathBuf) -> PyResult<()> {
        py.detach(|| fs::write(&path, &self.data))
            .map_err(|error| map_io_error(&error, &path))
    }

    fn __len__(&self) -> usize {
        self.data.len()
    }

    fn __repr__(&self) -> String {
        format!(
            "Png(bytes={}, skipped_images={})",
            self.data.len(),
            self.skipped_images
        )
    }
}

#[pyclass(
    module = "betteroffice_docx",
    name = "PdfWarning",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyPdfWarning {
    #[pyo3(get)]
    page: Option<u32>,
    #[pyo3(get)]
    kind: String,
    #[pyo3(get)]
    name: Option<String>,
}

impl PyPdfWarning {
    fn from_core(warning: CorePdfWarning) -> Self {
        let name = match &warning.kind {
            PdfWarningKind::DestinationMissing { name } => Some(name.clone()),
            _ => None,
        };
        Self {
            page: warning.page,
            kind: pdf_warning_kind(&warning.kind).to_owned(),
            name,
        }
    }
}

fn pdf_warning_kind(kind: &PdfWarningKind) -> &'static str {
    docx_layout::pdf::pdf_warning_kind_name(kind)
}

#[pymethods]
impl PyPdfWarning {
    fn __repr__(&self) -> String {
        format!(
            "PdfWarning(page={}, kind={:?}, name={})",
            offset_repr(self.page),
            self.kind,
            optional_repr(&self.name)
        )
    }
}

#[pyclass(module = "betteroffice_docx", name = "PdfExport", frozen)]
pub struct PyPdfExport {
    data: Vec<u8>,
    #[pyo3(get)]
    warnings: Vec<PyPdfWarning>,
}

#[pymethods]
impl PyPdfExport {
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.data)
    }

    fn write(&self, py: Python<'_>, path: PathBuf) -> PyResult<()> {
        py.detach(|| fs::write(&path, &self.data))
            .map_err(|error| map_io_error(&error, &path))
    }

    fn __len__(&self) -> usize {
        self.data.len()
    }

    fn __repr__(&self) -> String {
        format!(
            "PdfExport(bytes={}, warnings={})",
            self.data.len(),
            self.warnings.len()
        )
    }
}

/// The bytes a save writes and the structure it kept or dropped.
#[pyclass(module = "betteroffice_docx", name = "SaveReport", frozen)]
pub struct PySaveReport {
    data: Vec<u8>,
    #[pyo3(get)]
    kept_unchanged: Option<PyKeptUnchanged>,
    /// Structure the save dropped from the body, header, footer and note parts it wrote whole,
    /// part by part, or `None` when none was found. Comment parts, and parts that do not use the
    /// usual `w:` names, are not checked. Permission ranges count, those of edited paragraphs too.
    /// When `whole_model_write` is true, text effects such as `w14:textFill`, tracked changes of
    /// paragraph and section properties, alignment tabs, and what the edits themselves removed do.
    /// A part that holds fewer foreign elements, XML comments or processing instructions than its
    /// source is listed too, the last two as `#comment` and `#processing-instruction`.
    #[pyo3(get)]
    structure_dropped: Option<Vec<PyDroppedStructure>>,
    /// The save had no session plan and wrote the document's stories from the model: what the
    /// model does not carry is gone. `structure_dropped` does not name other properties inside
    /// paragraphs.
    #[pyo3(get)]
    whole_model_write: bool,
}

impl PySaveReport {
    fn from_core(report: SaveReport) -> Self {
        Self {
            data: report.bytes,
            kept_unchanged: report.kept_unchanged.map(PyKeptUnchanged::from_core),
            structure_dropped: report.structure_dropped.map(|structures| {
                structures
                    .into_iter()
                    .map(PyDroppedStructure::from_core)
                    .collect()
            }),
            whole_model_write: report.whole_model_write,
        }
    }
}

#[pymethods]
impl PySaveReport {
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.data)
    }

    fn __repr__(&self) -> String {
        let whole_model_write = if self.whole_model_write {
            "True"
        } else {
            "False"
        };
        format!(
            "SaveReport(bytes={}, kept_unchanged={}, structure_dropped={}, whole_model_write={})",
            self.data.len(),
            self.kept_unchanged
                .as_ref()
                .map_or(0, |kept| kept.structure),
            self.structure_dropped.as_ref().map_or(0, Vec::len),
            whole_model_write
        )
    }
}

/// Paragraphs a save wrote as their source bytes, counted, with the first ones described.
#[pyclass(
    module = "betteroffice_docx",
    name = "KeptUnchanged",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyKeptUnchanged {
    #[pyo3(get)]
    structure: u32,
    #[pyo3(get)]
    paragraphs: Vec<PyKeptParagraph>,
}

impl PyKeptUnchanged {
    fn from_core(kept: KeptUnchanged) -> Self {
        Self {
            structure: kept.structure,
            paragraphs: kept
                .paragraphs
                .into_iter()
                .map(PyKeptParagraph::from_core)
                .collect(),
        }
    }
}

/// A paragraph a save wrote as its source bytes because writing it would have dropped structure.
#[pyclass(
    module = "betteroffice_docx",
    name = "KeptParagraph",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyKeptParagraph {
    #[pyo3(get)]
    part: String,
    #[pyo3(get)]
    ordinal: u32,
    #[pyo3(get)]
    para_id: Option<String>,
    #[pyo3(get)]
    text: String,
    #[pyo3(get)]
    scope: String,
    #[pyo3(get)]
    dropped: Vec<String>,
}

impl PyKeptParagraph {
    fn from_core(paragraph: KeptParagraph) -> Self {
        Self {
            part: paragraph.part,
            ordinal: paragraph.ordinal,
            para_id: paragraph.para_id,
            text: paragraph.text,
            scope: paragraph.scope,
            dropped: paragraph.dropped,
        }
    }
}

/// A story part written whole with fewer structural elements than its source.
#[pyclass(
    module = "betteroffice_docx",
    name = "DroppedStructure",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyDroppedStructure {
    #[pyo3(get)]
    part: String,
    #[pyo3(get)]
    dropped: Vec<String>,
    #[pyo3(get)]
    paragraphs: Vec<PyDroppedParagraph>,
}

impl PyDroppedStructure {
    fn from_core(structure: DroppedStructure) -> Self {
        Self {
            part: structure.part,
            dropped: structure.dropped,
            paragraphs: structure
                .paragraphs
                .into_iter()
                .map(PyDroppedParagraph::from_core)
                .collect(),
        }
    }
}

/// A paragraph of a part written whole that holds fewer structural elements than its source.
#[pyclass(
    module = "betteroffice_docx",
    name = "DroppedParagraph",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyDroppedParagraph {
    #[pyo3(get)]
    ordinal: u32,
    #[pyo3(get)]
    para_id: String,
    #[pyo3(get)]
    text: String,
    #[pyo3(get)]
    dropped: Vec<String>,
}

impl PyDroppedParagraph {
    fn from_core(paragraph: DroppedParagraph) -> Self {
        Self {
            ordinal: paragraph.ordinal,
            para_id: paragraph.para_id,
            text: paragraph.text,
            dropped: paragraph.dropped,
        }
    }
}

#[pyclass(module = "betteroffice_docx", name = "Document")]
pub struct PyDocument {
    inner: CoreDocument,
    author: String,
    origin: EditOrigin,
    timestamp: String,
}

impl PyDocument {
    fn wrap(inner: CoreDocument) -> Self {
        Self {
            inner,
            author: "python".to_owned(),
            origin: EditOrigin::Local,
            timestamp: SaveOptions::default().now,
        }
    }

    fn open_owned(py: Python<'_>, data: Vec<u8>, limits: ParseLimits) -> PyResult<Self> {
        py.detach(|| CoreDocument::open_with_limits(&data, &limits))
            .map(Self::wrap)
            .map_err(map_error)
    }

    /// Copies first: a borrow of a Python buffer cannot cross `detach`.
    fn open_bytes(
        py: Python<'_>,
        data: &[u8],
        limits: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<Self> {
        let limits = parse_limits(limits)?;
        let data = data.to_vec();
        Self::open_owned(py, data, limits)
    }

    fn edit_ctx(&self) -> EditCtx {
        EditCtx {
            author: self.author.clone(),
            origin: self.origin,
            suggesting: None,
            now_iso: self.timestamp.clone(),
        }
    }

    fn save_options(
        &self,
        now: Option<String>,
        update_modified_date: bool,
        modified_by: Option<String>,
    ) -> SaveOptions {
        SaveOptions {
            now: now.unwrap_or_else(|| self.timestamp.clone()),
            update_modified_date,
            modified_by,
        }
    }

    fn resolve_paragraph(&self, key: &Bound<'_, PyAny>) -> PyResult<PyParagraph> {
        // bool is an int subclass, so True would otherwise select paragraph 1.
        if key.is_instance_of::<PyBool>() {
            return Err(PyTypeError::new_err(
                "paragraph must be an ID (str) or an index (int), not bool",
            ));
        }
        if let Ok(id) = key.extract::<String>() {
            return self
                .inner
                .paragraph(&id)
                .map(PyParagraph::from_core)
                .ok_or_else(|| PyKeyError::new_err(format!("no paragraph with ID {id:?}")));
        }
        let paragraphs = self.inner.paragraphs();
        if key.is_instance_of::<PyInt>() {
            return key
                .extract::<usize>()
                .ok()
                .and_then(|index| {
                    paragraphs
                        .get(index)
                        .map(|found| PyParagraph::from_core(found))
                })
                .ok_or_else(|| {
                    PyIndexError::new_err(format!(
                        "paragraph index {key} out of range for {} paragraph(s)",
                        paragraphs.len()
                    ))
                });
        }
        Err(PyTypeError::new_err(
            "paragraph must be an ID (str) or an index (int)",
        ))
    }

    fn image_scope<'a>(scope: &str, part: Option<&'a str>) -> PyResult<ImageScope<'a>> {
        match scope.to_ascii_lowercase().as_str() {
            "body" => Ok(ImageScope::Body),
            "header_footer" => part.map(ImageScope::HeaderFooter).ok_or_else(|| {
                PyValueError::new_err("the header_footer scope needs the part's relationship id")
            }),
            "footnotes" => Ok(ImageScope::Notes(NoteKind::Footnote)),
            "endnotes" => Ok(ImageScope::Notes(NoteKind::Endnote)),
            other => Err(PyValueError::new_err(format!(
                "scope must be body, header_footer, footnotes, or endnotes, not {other:?}"
            ))),
        }
    }
}

#[pymethods]
impl PyDocument {
    #[staticmethod]
    #[pyo3(signature = (data, *, limits = None))]
    fn open(py: Python<'_>, data: &[u8], limits: Option<&Bound<'_, PyDict>>) -> PyResult<Self> {
        Self::open_bytes(py, data, limits)
    }

    #[staticmethod]
    #[pyo3(signature = (path, *, limits = None))]
    fn open_path(
        py: Python<'_>,
        path: PathBuf,
        limits: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<Self> {
        let data = py
            .detach(|| fs::read(&path))
            .map_err(|error| map_io_error(&error, &path))?;
        let limits = parse_limits(limits)?;
        Self::open_owned(py, data, limits)
    }

    /// Stamped on every edit this document makes.
    #[getter]
    fn author(&self) -> String {
        self.author.clone()
    }

    #[setter]
    fn set_author(&mut self, author: String) {
        self.author = author;
    }

    /// One of local, agent, remote, or system.
    #[getter]
    fn origin(&self) -> &'static str {
        origin_name(self.origin)
    }

    #[setter]
    fn set_origin(&mut self, origin: &str) -> PyResult<()> {
        self.origin = parse_origin(origin)?;
        Ok(())
    }

    /// The ISO-8601 clock reading edits and saves record. The engine has no
    /// clock of its own, so it defaults to the epoch and output stays
    /// reproducible until you set one.
    #[getter]
    fn timestamp(&self) -> String {
        self.timestamp.clone()
    }

    #[setter]
    fn set_timestamp(&mut self, timestamp: String) {
        self.timestamp = timestamp;
    }

    /// Body paragraph IDs in document order, each addressing one paragraph. A
    /// paragraph that repeats an earlier paragraph's ID reads as a fresh one,
    /// which a save writes once the paragraph is edited. A paragraph Word never
    /// stamped with a `w14:paraId` reads as `None` and cannot be edited by ID.
    #[getter]
    fn paragraph_ids(&self) -> Vec<Option<String>> {
        self.inner
            .paragraphs()
            .into_iter()
            .map(|paragraph| paragraph.para_id.clone())
            .collect()
    }

    /// What the parser could not represent. Parsing still succeeded.
    #[getter]
    fn warnings(&self) -> Vec<String> {
        self.inner.model().warnings.clone()
    }

    /// `{{name}}` placeholders the parser found in body text.
    #[getter]
    fn template_variables(&self) -> Vec<String> {
        self.inner.model().template_variables.clone()
    }

    #[getter]
    fn text(&self) -> String {
        let paragraphs: Vec<String> = self
            .inner
            .paragraphs()
            .into_iter()
            .map(get_paragraph_text)
            .collect();
        join_text(paragraphs.iter().map(String::as_str))
    }

    fn structure(&self) -> PyStructure {
        let structure = self.inner.structure();
        PyStructure {
            body_paragraphs: structure.body_paragraphs,
            body_tables: structure.body_tables,
            sections: structure.sections,
            headers: structure.headers,
            footers: structure.footers,
            footnotes: structure.footnotes,
            endnotes: structure.endnotes,
        }
    }

    /// Every paragraph in the body, table cells and content controls included.
    fn paragraphs(&self) -> Vec<PyParagraph> {
        self.inner
            .paragraphs()
            .into_iter()
            .map(PyParagraph::from_core)
            .collect()
    }

    fn tables(&self) -> Vec<PyTable> {
        self.inner
            .tables()
            .into_iter()
            .map(PyTable::from_core)
            .collect()
    }

    fn sections(&self) -> Vec<PySection> {
        self.inner
            .sections()
            .iter()
            .map(PySection::from_core)
            .collect()
    }

    fn headers(&self) -> Vec<PyHeaderFooter> {
        self.inner
            .headers()
            .iter()
            .map(PyHeaderFooter::from_core)
            .collect()
    }

    fn footers(&self) -> Vec<PyHeaderFooter> {
        self.inner
            .footers()
            .iter()
            .map(PyHeaderFooter::from_core)
            .collect()
    }

    /// One paragraph by ID or by index into the body.
    fn paragraph(&self, paragraph: &Bound<'_, PyAny>) -> PyResult<PyParagraph> {
        self.resolve_paragraph(paragraph)
    }

    /// Rewrite one paragraph's text, keeping its style and run formatting.
    ///
    /// Raises `KeyError` for an unknown ID and `UnsupportedEditError` for a
    /// paragraph the engine cannot rebuild from a single run.
    fn replace_text(&mut self, para_id: &str, text: &str) -> PyResult<PyEdit> {
        let context = self.edit_ctx();
        let receipt = self
            .inner
            .replace_paragraph_text_with(para_id, text, EDIT_CLIENT_ID, &context)
            .map_err(map_error)?;
        Ok(PyEdit::from_core(receipt))
    }

    fn replace_paragraph_text(&mut self, para_id: &str, text: &str) -> PyResult<PyEdit> {
        self.replace_text(para_id, text)
    }

    /// Replace paragraph `index`'s text; raises IndexError out of range, TypeError for a non-int.
    fn replace_text_at(&mut self, index: &Bound<'_, PyAny>, text: &str) -> PyResult<PyEdit> {
        if index.is_instance_of::<PyBool>() || !index.is_instance_of::<PyInt>() {
            return Err(PyTypeError::new_err("paragraph index must be an int"));
        }
        let (position, para_id) = {
            let paragraphs = self.inner.paragraphs();
            let len = paragraphs.len();
            let position = index.extract::<usize>().map_err(|_| {
                PyIndexError::new_err(format!(
                    "paragraph index {index} out of range for {len} paragraph(s)"
                ))
            })?;
            let para_id = paragraphs
                .get(position)
                .and_then(|paragraph| paragraph.para_id.clone());
            (position, para_id)
        };
        let context = self.edit_ctx();
        let receipt = self
            .inner
            .replace_paragraph_text_at_with(position, text, EDIT_CLIENT_ID, &context)
            .map_err(map_error)?;
        Ok(PyEdit {
            para_id,
            index: Some(position),
            ..PyEdit::from_core(receipt)
        })
    }

    fn replace_paragraph_text_at(
        &mut self,
        index: &Bound<'_, PyAny>,
        text: &str,
    ) -> PyResult<PyEdit> {
        self.replace_text_at(index, text)
    }

    /// Export the document as read-only structured content: a dict with the
    /// camelCase `schemaVersion: 1` schema, anchors scoped to this snapshot.
    ///
    /// Raises `ExportError` when the options are unusable (a limit out of range
    /// or no stories selected); its `failure` is the refusal as a dict.
    #[pyo3(signature = (
        *,
        revision_view,
        stories = None,
        include_formatting = true,
        max_blocks = 10_000,
        max_bytes = 8_388_608
    ))]
    fn export_structured<'py>(
        &self,
        py: Python<'py>,
        revision_view: &str,
        stories: Option<Vec<String>>,
        include_formatting: bool,
        max_blocks: u32,
        max_bytes: u32,
    ) -> PyResult<Bound<'py, PyAny>> {
        let options = export_options(
            revision_view,
            stories,
            include_formatting,
            max_blocks,
            max_bytes,
        )?;
        let content = py
            .detach(|| self.inner.export_structured(&options))
            .map_err(|error| map_export_error(py, error))?;
        to_dict(py, serde_json::to_string(&content))
    }

    /// `export_structured` rendered as Markdown: `{"markdown", "anchors",
    /// "diagnostics", "truncated"}`. Markdown keeps no Word layout.
    /// `block_markers=False` omits numbered comments and leaves `anchors` empty.
    #[pyo3(signature = (
        *,
        revision_view,
        stories = None,
        include_formatting = true,
        max_blocks = 10_000,
        max_bytes = 8_388_608,
        block_markers = true
    ))]
    #[allow(clippy::too_many_arguments)]
    fn export_markdown<'py>(
        &self,
        py: Python<'py>,
        revision_view: &str,
        stories: Option<Vec<String>>,
        include_formatting: bool,
        max_blocks: u32,
        max_bytes: u32,
        block_markers: bool,
    ) -> PyResult<Bound<'py, PyAny>> {
        let options = export_options(
            revision_view,
            stories,
            include_formatting,
            max_blocks,
            max_bytes,
        )?;
        let markdown = MarkdownOptions {
            max_bytes: None,
            block_markers: Some(block_markers),
        };
        let content = py
            .detach(|| self.inner.export_markdown_with_options(&options, &markdown))
            .map_err(|error| map_export_error(py, error))?;
        to_dict(py, serde_json::to_string(&content))
    }

    /// The content controls of the current model in document order, as the
    /// camelCase snapshot dict. Ids and anchors address this snapshot.
    #[pyo3(signature = (*, stories = None, max_controls = 10_000, max_bytes = 8_388_608))]
    fn list_content_controls<'py>(
        &self,
        py: Python<'py>,
        stories: Option<Vec<String>>,
        max_controls: u32,
        max_bytes: u32,
    ) -> PyResult<Bound<'py, PyAny>> {
        let options = controls_options(stories, max_controls, max_bytes)?;
        let snapshot = py
            .detach(|| self.inner.list_content_controls(&options))
            .map_err(|error| map_export_error(py, error))?;
        to_dict(py, serde_json::to_string(&snapshot))
    }

    /// The content controls matching `query` exactly: `{"kind": "id", "controlId"}`,
    /// `{"kind": "tag", "tag"}` or `{"kind": "alias", "alias"}`.
    #[pyo3(signature = (query, *, stories = None, max_controls = 10_000, max_bytes = 8_388_608))]
    fn find_content_controls<'py>(
        &self,
        py: Python<'py>,
        query: &Bound<'py, PyAny>,
        stories: Option<Vec<String>>,
        max_controls: u32,
        max_bytes: u32,
    ) -> PyResult<Bound<'py, PyAny>> {
        let text = py
            .import("json")?
            .call_method1("dumps", (query,))?
            .extract::<String>()?;
        let query: ContentControlQuery = serde_json::from_str(&text)
            .map_err(|error| PyValueError::new_err(format!("invalid query: {error}")))?;
        let options = controls_options(stories, max_controls, max_bytes)?;
        let snapshot = py
            .detach(|| self.inner.find_content_controls(&query, &options))
            .map_err(|error| map_export_error(py, error))?;
        to_dict(py, serde_json::to_string(&snapshot))
    }

    /// Paginate a `{"measured": [...], "options": {...}}` envelope.
    ///
    /// The engine paginates blocks that were already measured; it does not
    /// measure them, so the envelope carries the metrics.
    fn layout(&self, py: Python<'_>, input: &Bound<'_, PyAny>) -> PyResult<PyLayout> {
        let text = match input.extract::<String>() {
            Ok(text) => text,
            Err(_) => py
                .import("json")?
                .call_method1("dumps", (input,))?
                .extract::<String>()?,
        };
        let input: LayoutInput = serde_json::from_str(&text)
            .map_err(|error| PyValueError::new_err(format!("invalid layout input: {error}")))?;
        let result = py.detach(|| self.inner.layout(input)).map_err(map_error)?;
        let payload = serde_json::to_string(&result.layout)
            .map_err(|error| LayoutError::new_err(error.to_string()))?;
        Ok(PyLayout {
            payload,
            pages: result.layout.pages.len(),
            display_list: Py::new(py, PyDisplayList::new(result.display_list))?,
        })
    }

    /// Register a face for rasterization. No face is embedded in the wheel, so
    /// text paints only in families registered here.
    #[pyo3(signature = (family, data, *, bold = false, italic = false))]
    fn register_font(
        &mut self,
        family: &str,
        data: &[u8],
        bold: bool,
        italic: bool,
    ) -> PyResult<u32> {
        let data = host_font::decode(data, MAX_FONT_BYTES);
        self.inner
            .register_font(family, bold, italic, &data)
            .map_err(map_error)
    }

    /// Supply the bytes behind one relationship id the display list left
    /// unresolved, scoped to the part that owns the id.
    #[pyo3(signature = (rel_id, data, *, scope = "body", part = None))]
    fn register_image(
        &mut self,
        rel_id: &str,
        data: &[u8],
        scope: &str,
        part: Option<&str>,
    ) -> PyResult<()> {
        let scope = Self::image_scope(scope, part)?;
        self.inner
            .register_image(scope, rel_id, data)
            .map_err(map_error)
    }

    #[pyo3(signature = (start, limit))]
    fn read_pages(
        &self,
        py: Python<'_>,
        start: &Bound<'_, PyAny>,
        limit: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<pages::PyPages> {
        let start = page_index(start, || {
            PyValueError::new_err("start must be a nonnegative integer")
        })?;
        let limit = limit
            .map(|limit| {
                page_index(limit, || {
                    PyValueError::new_err("limit must be None or a nonnegative integer")
                })
            })
            .transpose()?;
        let (read, missing) = py
            .detach(|| self.inner.read_pages_and_missing_fonts(start, limit))
            .map_err(map_error)?;
        if !missing.is_empty() {
            let message = std::ffi::CString::new(format!(
                "missing fonts: {}; page breaks can differ from Word until register_font adds them",
                missing.join(", ")
            ))?;
            let category = py.get_type::<PyRuntimeWarning>();
            PyErr::warn(py, category.as_any(), &message, 2)?;
        }
        pages::PyPages::from_core(py, read)
    }

    #[pyo3(signature = (target, *, scale = 1.0))]
    fn render_png(&self, py: Python<'_>, target: &Bound<'_, PyAny>, scale: f32) -> PyResult<PyPng> {
        let target = betteroffice_docx::PngTarget {
            page: png_target_index(target)?,
        };
        let options = betteroffice_docx::RenderOptions {
            scale,
            fonts: betteroffice_docx::FontPolicy::Strict,
        };
        let rendered = py
            .detach(|| self.inner.render_png(target, &options))
            .map_err(map_error)?;
        Ok(PyPng {
            data: rendered.bytes,
            skipped_images: rendered.skipped_images,
            skipped_effects: rendered.skipped_effects,
        })
    }

    #[pyo3(signature = (*, pages = None, title = None, author = None, max_bytes = None, tagged = true))]
    fn export_pdf(
        &self,
        py: Python<'_>,
        pages: Option<Vec<Bound<'_, PyAny>>>,
        title: Option<String>,
        author: Option<String>,
        max_bytes: Option<u64>,
        tagged: bool,
    ) -> PyResult<PyPdfExport> {
        let mut options = PdfOptions::default().tagged(tagged);
        if let Some(pages) = pages {
            let invalid =
                || PyValueError::new_err("pages must contain only nonnegative page indexes");
            let pages = pages
                .iter()
                .map(|page| {
                    page_index(page, invalid)
                        .and_then(|index| u32::try_from(index).map_err(|_| invalid()))
                })
                .collect::<PyResult<Vec<u32>>>()?;
            options = options.pages(pages);
        }
        if let Some(title) = title {
            options = options.title(title);
        }
        if let Some(author) = author {
            options = options.author(author);
        }
        if let Some(max_bytes) = max_bytes {
            options = options.max_bytes(max_bytes);
        }
        let exported = py
            .detach(|| self.inner.export_pdf(&options))
            .map_err(|error| {
                if matches!(error, CoreError::Export(_)) {
                    map_export_error(py, error)
                } else {
                    map_error(error)
                }
            })?;
        Ok(PyPdfExport {
            data: exported.bytes,
            warnings: exported
                .warnings
                .into_iter()
                .map(PyPdfWarning::from_core)
                .collect(),
        })
    }

    #[pyo3(signature = (display_list, page = 0))]
    fn render_display_list_png(
        &self,
        py: Python<'_>,
        display_list: &PyDisplayList,
        #[pyo3(from_py_with = extract_page_index)] page: usize,
    ) -> PyResult<PyPng> {
        let list = &display_list.inner;
        let options = betteroffice_docx::RenderOptions {
            fonts: betteroffice_docx::FontPolicy::Strict,
            ..Default::default()
        };
        let rendered = py
            .detach(|| {
                self.inner
                    .render_display_list_png_with_options(list, page, &options)
            })
            .map_err(map_error)?;
        Ok(PyPng {
            data: rendered.bytes,
            skipped_images: rendered.skipped_images,
            skipped_effects: rendered.skipped_effects,
        })
    }

    #[pyo3(signature = (*, now = None, update_modified_date = false, modified_by = None))]
    fn save<'py>(
        &self,
        py: Python<'py>,
        now: Option<String>,
        update_modified_date: bool,
        modified_by: Option<String>,
    ) -> PyResult<Bound<'py, PyBytes>> {
        let options = self.save_options(now, update_modified_date, modified_by);
        let bytes = py
            .detach(|| self.inner.save_with_options(options))
            .map_err(map_error)?;
        Ok(PyBytes::new(py, &bytes))
    }

    #[pyo3(signature = (*, now = None, update_modified_date = false, modified_by = None))]
    fn save_report(
        &self,
        py: Python<'_>,
        now: Option<String>,
        update_modified_date: bool,
        modified_by: Option<String>,
    ) -> PyResult<PySaveReport> {
        let options = self.save_options(now, update_modified_date, modified_by);
        let report = py
            .detach(|| self.inner.save_report_with_options(options))
            .map_err(map_error)?;
        Ok(PySaveReport::from_core(report))
    }

    #[pyo3(signature = (path, *, now = None, update_modified_date = false, modified_by = None))]
    fn save_path(
        &self,
        py: Python<'_>,
        path: PathBuf,
        now: Option<String>,
        update_modified_date: bool,
        modified_by: Option<String>,
    ) -> PyResult<()> {
        enum Failure {
            Engine(CoreError),
            Io(std::io::Error),
        }

        let options = self.save_options(now, update_modified_date, modified_by);
        py.detach(|| {
            let bytes = self
                .inner
                .save_with_options(options)
                .map_err(Failure::Engine)?;
            fs::write(&path, bytes).map_err(Failure::Io)
        })
        .map_err(|failure| match failure {
            Failure::Engine(error) => map_error(error),
            Failure::Io(error) => map_io_error(&error, &path),
        })
    }

    fn __len__(&self) -> usize {
        self.inner.paragraphs().len()
    }

    fn __getitem__(&self, paragraph: &Bound<'_, PyAny>) -> PyResult<PyParagraph> {
        self.resolve_paragraph(paragraph)
    }

    fn __repr__(&self) -> String {
        let structure = self.inner.structure();
        format!(
            "Document(paragraphs={}, tables={}, sections={})",
            structure.body_paragraphs, structure.body_tables, structure.sections
        )
    }
}

#[pymodule]
fn _betteroffice_docx(module: &Bound<'_, PyModule>) -> PyResult<()> {
    module.add_function(wrap_pyfunction!(python_common::decode_font_face, module)?)?;
    module.add_function(wrap_pyfunction!(python_common::font_substitute, module)?)?;
    module.add_function(wrap_pyfunction!(python_common::font_packs, module)?)?;
    let py = module.py();
    python_common::install_font_packs(py)?;
    module.add("__version__", env!("CARGO_PKG_VERSION"))?;
    module.add_class::<PyDocument>()?;
    module.add_class::<PyParagraph>()?;
    module.add_class::<PyTextRun>()?;
    module.add_class::<PyTable>()?;
    module.add_class::<PyTableRow>()?;
    module.add_class::<PyTableCell>()?;
    module.add_class::<PySection>()?;
    module.add_class::<PyHeaderFooter>()?;
    module.add_class::<PyStructure>()?;
    module.add_class::<PyEdit>()?;
    module.add_class::<PyLayout>()?;
    module.add_class::<PyDisplayList>()?;
    module.add_class::<PyPng>()?;
    module.add_class::<PyPdfExport>()?;
    module.add_class::<PyPdfWarning>()?;
    module.add_class::<PySaveReport>()?;
    module.add_class::<PyKeptUnchanged>()?;
    module.add_class::<PyKeptParagraph>()?;
    module.add_class::<PyDroppedStructure>()?;
    module.add_class::<PyDroppedParagraph>()?;
    pages::register(module)?;
    module.add("DocxError", py.get_type::<DocxError>())?;
    module.add("ParseError", py.get_type::<ParseError>())?;
    module.add("EditError", py.get_type::<EditError>())?;
    module.add(
        "UnsupportedEditError",
        py.get_type::<UnsupportedEditError>(),
    )?;
    module.add("LayoutError", py.get_type::<LayoutError>())?;
    module.add("RenderError", py.get_type::<RenderError>())?;
    module.add("ExportError", py.get_type::<ExportError>())?;
    module.add_function(wrap_pyfunction!(render_docx_markdown, module)?)?;
    module.add("MAX_PIXMAP_DIM", betteroffice_docx::MAX_PIXMAP_DIM)?;
    module.add("MAX_PIXMAP_PIXELS", betteroffice_docx::MAX_PIXMAP_PIXELS)?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeSet;

    use super::PdfWarningKind;
    use super::pdf_warning_kind;

    #[test]
    fn pdf_warning_kind_names_match_stub() {
        let cases = [
            (PdfWarningKind::TextShadowDropped, "text_shadow_dropped"),
            (PdfWarningKind::EffectDropped, "effect_dropped"),
            (PdfWarningKind::PictureRasterized, "picture_rasterized"),
            (PdfWarningKind::ImageUndecodable, "image_undecodable"),
            (PdfWarningKind::FontSubstituted, "font_substituted"),
            (
                PdfWarningKind::FontCollectionIndexIgnored,
                "font_collection_index_ignored",
            ),
            (
                PdfWarningKind::FontVariationIgnored,
                "font_variation_ignored",
            ),
            (PdfWarningKind::FontEmbeddedWhole, "font_embedded_whole"),
            (PdfWarningKind::LinkSchemeRejected, "link_scheme_rejected"),
            (
                PdfWarningKind::DestinationMissing {
                    name: String::new(),
                },
                "destination_missing",
            ),
            (
                PdfWarningKind::VerticalTextUnsupported,
                "vertical_text_unsupported",
            ),
            (PdfWarningKind::OpUnsupported, "op_unsupported"),
            (PdfWarningKind::TextUnmapped, "text_unmapped"),
            (PdfWarningKind::AltTextMissing, "alt_text_missing"),
            (PdfWarningKind::Other, "other"),
        ];
        for (kind, expected) in &cases {
            assert_eq!(pdf_warning_kind(kind), *expected);
        }
        let stub = include_str!("../python/betteroffice_docx/_betteroffice_docx.pyi");
        let warning = stub
            .split("class PdfWarning:")
            .nth(1)
            .expect("PdfWarning stub");
        let after_kind = warning.split("kind").nth(1).expect("PdfWarning kind");
        let literal = after_kind
            .split("Literal[")
            .nth(1)
            .expect("PdfWarning kind Literal")
            .split(']')
            .next()
            .expect("PdfWarning kind Literal end");
        let stub_names: BTreeSet<&str> = literal
            .split('"')
            .enumerate()
            .filter_map(|(index, part)| (index % 2 == 1).then_some(part))
            .collect();
        let mut mapped: BTreeSet<&str> = cases.iter().map(|(_, name)| *name).collect();
        mapped.insert("other");
        assert_eq!(mapped, stub_names);
    }
}
