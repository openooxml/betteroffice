//! What `Document.read_pages` returns.

use betteroffice_docx::{
    DocumentPage, DocumentPages, PageChart, PageChartSeries, PageImage, PageParagraph, PageTable,
    PageTableCell, PageTableRow,
};
use pyo3::PyClass;
use pyo3::prelude::*;
use pyo3::types::{PyIterator, PyList, PyTuple};

use crate::optional_repr;

fn objects<T, P>(
    py: Python<'_>,
    items: Vec<T>,
    convert: impl Fn(Python<'_>, T) -> PyResult<P>,
) -> PyResult<Vec<Py<P>>>
where
    P: PyClass + Into<PyClassInitializer<P>>,
{
    items
        .into_iter()
        .map(|item| Py::new(py, convert(py, item)?))
        .collect()
}

#[pyclass(module = "betteroffice_docx", name = "Pages", frozen)]
pub struct PyPages {
    #[pyo3(get)]
    page_count: usize,
    pages: Py<PyTuple>,
}

impl PyPages {
    pub fn from_core(py: Python<'_>, read: DocumentPages) -> PyResult<Self> {
        Ok(Self {
            page_count: read.page_count,
            pages: PyTuple::new(py, objects(py, read.pages, PyPage::from_core)?)?.unbind(),
        })
    }
}

#[pymethods]
impl PyPages {
    #[getter]
    fn pages<'py>(&self, py: Python<'py>) -> Bound<'py, PyList> {
        self.pages.bind(py).to_list()
    }

    fn __len__(&self, py: Python<'_>) -> usize {
        self.pages.bind(py).len()
    }

    fn __getitem__<'py>(
        &self,
        py: Python<'py>,
        index: &Bound<'py, PyAny>,
    ) -> PyResult<Bound<'py, PyAny>> {
        self.pages.bind(py).as_any().get_item(index)
    }

    fn __iter__<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyIterator>> {
        self.pages.bind(py).try_iter()
    }

    fn __repr__(&self, py: Python<'_>) -> String {
        format!(
            "Pages(page_count={}, pages={})",
            self.page_count,
            self.__len__(py)
        )
    }
}

#[pyclass(module = "betteroffice_docx", name = "Page", frozen)]
pub struct PyPage {
    #[pyo3(get)]
    index: usize,
    #[pyo3(get)]
    text: String,
    #[pyo3(get)]
    paragraphs: Vec<Py<PyPageParagraph>>,
    #[pyo3(get)]
    tables: Vec<Py<PyPageTable>>,
    #[pyo3(get)]
    images: Vec<Py<PyPageImage>>,
    #[pyo3(get)]
    charts: Vec<Py<PyPageChart>>,
    #[pyo3(get)]
    header: String,
    #[pyo3(get)]
    footer: String,
    #[pyo3(get)]
    notes: String,
}

impl PyPage {
    fn from_core(py: Python<'_>, page: DocumentPage) -> PyResult<Self> {
        Ok(Self {
            index: page.index,
            text: page.text,
            paragraphs: objects(py, page.paragraphs, PyPageParagraph::from_core)?,
            tables: objects(py, page.tables, PyPageTable::from_core)?,
            images: objects(py, page.images, PyPageImage::from_core)?,
            charts: objects(py, page.charts, PyPageChart::from_core)?,
            header: page.header,
            footer: page.footer,
            notes: page.notes,
        })
    }
}

#[pymethods]
impl PyPage {
    fn __repr__(&self) -> String {
        format!("Page(index={}, text={:?})", self.index, self.text)
    }
}

#[pyclass(module = "betteroffice_docx", name = "PageParagraph", frozen)]
pub struct PyPageParagraph {
    #[pyo3(get)]
    id: Option<String>,
    #[pyo3(get)]
    text: String,
    #[pyo3(get)]
    outline_level: Option<u8>,
    #[pyo3(get)]
    marker: Option<String>,
    #[pyo3(get)]
    in_table: bool,
    #[pyo3(get)]
    continued_from_previous: bool,
    #[pyo3(get)]
    continued_on_next: bool,
}

impl PyPageParagraph {
    fn from_core(_: Python<'_>, paragraph: PageParagraph) -> PyResult<Self> {
        Ok(Self {
            id: paragraph.id,
            text: paragraph.text,
            outline_level: paragraph.outline_level,
            marker: paragraph.marker,
            in_table: paragraph.in_table,
            continued_from_previous: paragraph.continued_from_previous,
            continued_on_next: paragraph.continued_on_next,
        })
    }
}

#[pymethods]
impl PyPageParagraph {
    fn __repr__(&self) -> String {
        format!(
            "PageParagraph(id={}, text={:?})",
            optional_repr(&self.id),
            self.text
        )
    }
}

#[pyclass(module = "betteroffice_docx", name = "PageTable", frozen)]
pub struct PyPageTable {
    #[pyo3(get)]
    rows: Vec<Py<PyPageTableRow>>,
    #[pyo3(get)]
    continued_from_previous: bool,
    #[pyo3(get)]
    continued_on_next: bool,
}

impl PyPageTable {
    fn from_core(py: Python<'_>, table: PageTable) -> PyResult<Self> {
        Ok(Self {
            rows: objects(py, table.rows, PyPageTableRow::from_core)?,
            continued_from_previous: table.continued_from_previous,
            continued_on_next: table.continued_on_next,
        })
    }
}

#[pymethods]
impl PyPageTable {
    fn __repr__(&self) -> String {
        format!("PageTable(rows={})", self.rows.len())
    }
}

#[pyclass(module = "betteroffice_docx", name = "PageTableRow", frozen)]
pub struct PyPageTableRow {
    #[pyo3(get)]
    index: usize,
    #[pyo3(get)]
    cells: Vec<Py<PyPageTableCell>>,
    #[pyo3(get)]
    repeated_header: bool,
    #[pyo3(get)]
    continued_from_previous: bool,
    #[pyo3(get)]
    continued_on_next: bool,
}

impl PyPageTableRow {
    fn from_core(py: Python<'_>, row: PageTableRow) -> PyResult<Self> {
        Ok(Self {
            index: row.index,
            cells: objects(py, row.cells, PyPageTableCell::from_core)?,
            repeated_header: row.repeated_header,
            continued_from_previous: row.continued_from_previous,
            continued_on_next: row.continued_on_next,
        })
    }
}

#[pymethods]
impl PyPageTableRow {
    fn __repr__(&self) -> String {
        format!(
            "PageTableRow(index={}, cells={})",
            self.index,
            self.cells.len()
        )
    }
}

#[pyclass(module = "betteroffice_docx", name = "PageTableCell", frozen)]
pub struct PyPageTableCell {
    #[pyo3(get)]
    text: String,
    #[pyo3(get)]
    grid_span: Option<u32>,
    #[pyo3(get)]
    v_merge: Option<String>,
    #[pyo3(get)]
    tables: Vec<Py<PyPageTable>>,
}

impl PyPageTableCell {
    fn from_core(py: Python<'_>, cell: PageTableCell) -> PyResult<Self> {
        Ok(Self {
            text: cell.text,
            grid_span: cell.grid_span,
            v_merge: cell.v_merge,
            tables: objects(py, cell.tables, PyPageTable::from_core)?,
        })
    }
}

#[pymethods]
impl PyPageTableCell {
    fn __repr__(&self) -> String {
        format!("PageTableCell(text={:?})", self.text)
    }
}

#[pyclass(module = "betteroffice_docx", name = "PageImage", frozen)]
pub struct PyPageImage {
    #[pyo3(get)]
    rel_id: Option<String>,
    #[pyo3(get)]
    alt_text: Option<String>,
    #[pyo3(get)]
    width: f64,
    #[pyo3(get)]
    height: f64,
}

impl PyPageImage {
    fn from_core(_: Python<'_>, image: PageImage) -> PyResult<Self> {
        Ok(Self {
            rel_id: image.rel_id,
            alt_text: image.alt_text,
            width: image.width,
            height: image.height,
        })
    }
}

#[pymethods]
impl PyPageImage {
    fn __repr__(&self) -> String {
        format!(
            "PageImage(rel_id={}, alt_text={})",
            optional_repr(&self.rel_id),
            optional_repr(&self.alt_text)
        )
    }
}

#[pyclass(module = "betteroffice_docx", name = "PageChart", frozen)]
pub struct PyPageChart {
    #[pyo3(get)]
    chart_type: String,
    #[pyo3(get)]
    title: Option<String>,
    #[pyo3(get)]
    alt_text: Option<String>,
    #[pyo3(get)]
    categories: Vec<String>,
    #[pyo3(get)]
    series: Vec<Py<PyPageChartSeries>>,
    #[pyo3(get)]
    omitted_series: usize,
    #[pyo3(get)]
    omitted_points: usize,
}

impl PyPageChart {
    fn from_core(py: Python<'_>, chart: PageChart) -> PyResult<Self> {
        Ok(Self {
            chart_type: chart.chart_type,
            title: chart.title,
            alt_text: chart.alt_text,
            categories: chart.categories,
            series: objects(py, chart.series, PyPageChartSeries::from_core)?,
            omitted_series: chart.omitted_series,
            omitted_points: chart.omitted_points,
        })
    }
}

#[pymethods]
impl PyPageChart {
    fn __repr__(&self) -> String {
        format!(
            "PageChart(chart_type={:?}, title={}, series={})",
            self.chart_type,
            optional_repr(&self.title),
            self.series.len()
        )
    }
}

#[pyclass(module = "betteroffice_docx", name = "PageChartSeries", frozen)]
pub struct PyPageChartSeries {
    #[pyo3(get)]
    name: Option<String>,
    #[pyo3(get)]
    categories: Vec<String>,
    #[pyo3(get)]
    values: Vec<Option<f64>>,
    #[pyo3(get)]
    x_values: Vec<Option<f64>>,
    #[pyo3(get)]
    bubble_sizes: Vec<Option<f64>>,
    #[pyo3(get)]
    number_format: Option<String>,
}

impl PyPageChartSeries {
    fn from_core(_: Python<'_>, series: PageChartSeries) -> PyResult<Self> {
        Ok(Self {
            name: series.name,
            categories: series.categories,
            values: series.values,
            x_values: series.x_values,
            bubble_sizes: series.bubble_sizes,
            number_format: series.number_format,
        })
    }
}

#[pymethods]
impl PyPageChartSeries {
    fn __repr__(&self) -> String {
        format!(
            "PageChartSeries(name={}, values={})",
            optional_repr(&self.name),
            self.values.len()
        )
    }
}

pub fn register(module: &Bound<'_, PyModule>) -> PyResult<()> {
    module.add_class::<PyPages>()?;
    module.add_class::<PyPage>()?;
    module.add_class::<PyPageParagraph>()?;
    module.add_class::<PyPageTable>()?;
    module.add_class::<PyPageTableRow>()?;
    module.add_class::<PyPageTableCell>()?;
    module.add_class::<PyPageImage>()?;
    module.add_class::<PyPageChart>()?;
    module.add_class::<PyPageChartSeries>()
}
