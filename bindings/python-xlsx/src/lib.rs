//! PyO3 bindings over the `betteroffice-xlsx` facade.

use std::fs;
use std::path::PathBuf;

use pyo3::create_exception;
use pyo3::exceptions::{PyException, PyIndexError, PyKeyError, PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::sync::PyOnceLock;
use pyo3::types::{PyBool, PyByteArray, PyBytes, PyInt, PyString, PyTuple, PyType};
use python_common::{generated_client_id, map_io_error};
use serde::Deserialize;
use serde::de::DeserializeOwned;

use betteroffice_xlsx::{
    CalculationOptions, CalculationResult, CapturedFormat, CellAddress, CellInput, CellRange,
    CellRef, CellValue, ChartMutation, Error as CoreError, HorizontalAlignment,
    MAX_COLLABORATION_BYTES, MAX_COLLABORATION_CLIENT_ID, MutationResult, NumberFormatMutation, Op,
    PdfOptions, PdfWarning as CorePdfWarning, PdfWarningKind, Proposal, ProposalEditInput,
    ProposalPreview, ProposalRequest, ProtectedSheets, RenderOptions, Sheet, SheetId, StylePatch,
    Stylesheet, TextWrapping, VerticalAlignment, Workbook as CoreWorkbook, WorkbookModel,
    pdf_warning_kind_name,
};
use pyo3::types::PyDict;

create_exception!(
    _betteroffice_xlsx,
    XlsxError,
    PyException,
    "Base class for every error raised by the engine."
);
create_exception!(
    _betteroffice_xlsx,
    ParseError,
    XlsxError,
    "The workbook could not be read."
);
create_exception!(
    _betteroffice_xlsx,
    RangeError,
    XlsxError,
    "A sheet, cell, or range was out of bounds or too large."
);
create_exception!(
    _betteroffice_xlsx,
    RenderError,
    XlsxError,
    "Rendering failed or exceeded a size limit."
);
create_exception!(
    _betteroffice_xlsx,
    InvalidUpdateError,
    XlsxError,
    "A peer sent an invalid collaboration update."
);
create_exception!(
    _betteroffice_xlsx,
    CollaborativeStateError,
    XlsxError,
    "The local collaborative state is invalid."
);
create_exception!(
    _betteroffice_xlsx,
    StaleProposalError,
    XlsxError,
    "A proposal's target cells changed before acceptance."
);
create_exception!(
    _betteroffice_xlsx,
    NotCollaborativeError,
    XlsxError,
    "The operation requires a collaborative workbook."
);
create_exception!(
    _betteroffice_xlsx,
    CollaborativeStructureError,
    XlsxError,
    "A structural operation was refused because the workbook is collaborative."
);

static OPERATION_ERROR: PyOnceLock<Py<PyType>> = PyOnceLock::new();

/// `OperationError` subclasses both `XlsxError` and `ValueError`, which `create_exception!`
/// cannot express, so it is built once with `type()`.
fn operation_error_type(py: Python<'_>) -> PyResult<&Bound<'_, PyType>> {
    OPERATION_ERROR
        .get_or_try_init(py, || {
            let bases = PyTuple::new(
                py,
                [
                    py.get_type::<XlsxError>().into_any(),
                    py.get_type::<PyValueError>().into_any(),
                ],
            )?;
            let namespace = PyDict::new(py);
            namespace.set_item(
                "__doc__",
                "The engine refused a well-formed edit operation for this workbook.",
            )?;
            namespace.set_item("__module__", "betteroffice_xlsx")?;
            let created = py.import("builtins")?.getattr("type")?.call1((
                "OperationError",
                bases,
                namespace,
            ))?;
            Ok::<_, PyErr>(created.cast_into::<PyType>()?.unbind())
        })
        .map(|created| created.bind(py))
}

fn operation_error(message: String) -> PyErr {
    Python::attach(|py| match operation_error_type(py) {
        Ok(created) => PyErr::from_type(created.clone(), message),
        Err(error) => error,
    })
}

/// `sheet_ids` names each drifted cell's sheet in `targets`; without them only `cells` is set.
fn stale_proposal_error(message: String, cells: Vec<CellAddress>, sheet_ids: &[String]) -> PyErr {
    Python::attach(|py| {
        let error = StaleProposalError::new_err(message);
        let attach = || -> PyResult<()> {
            let value = error.value(py);
            value.setattr(
                "cells",
                cells
                    .iter()
                    .map(|address| address.cell.to_a1())
                    .collect::<Vec<_>>(),
            )?;
            let targets = cells
                .iter()
                .map(|address| {
                    let target = PyDict::new(py);
                    target.set_item("sheet", address.sheet.0)?;
                    target.set_item("sheetId", sheet_ids.get(address.sheet.0 as usize).cloned())?;
                    target.set_item("row", address.cell.row)?;
                    target.set_item("col", address.cell.col)?;
                    target.set_item("a1", address.cell.to_a1())?;
                    Ok(target)
                })
                .collect::<PyResult<Vec<_>>>()?;
            value.setattr("targets", targets)
        };
        match attach() {
            Ok(()) => error,
            Err(attribute_error) => attribute_error,
        }
    })
}

fn map_error(error: CoreError) -> PyErr {
    let message = error.to_string();
    match error {
        CoreError::InvalidUpdate(_) => InvalidUpdateError::new_err(message),
        CoreError::CollaborativeState(_) => CollaborativeStateError::new_err(message),
        CoreError::StaleProposal(cells) => stale_proposal_error(message, cells, &[]),
        CoreError::ProposalNotFound(_) => PyKeyError::new_err(message),
        CoreError::NotCollaborative => NotCollaborativeError::new_err(message),
        CoreError::CollaborativeStructureOperation
        | CoreError::CollaborativeSheetPosition
        | CoreError::CollaborativeUndoRefused => CollaborativeStructureError::new_err(message),
        CoreError::Operation(_)
        | CoreError::InvalidOperation(_)
        | CoreError::ChartFrameShifted { .. } => operation_error(message),
        CoreError::InvalidRequest(_) => PyValueError::new_err(message),
        CoreError::Package(_)
        | CoreError::Spreadsheet(_)
        | CoreError::DuplicatePart(_)
        | CoreError::NoSheets => ParseError::new_err(message),
        CoreError::SheetOutOfRange(_)
        | CoreError::CellOutOfRange(_)
        | CoreError::RangeTooLarge { .. }
        | CoreError::DisplayTooLarge { .. }
        | CoreError::InvalidViewport => RangeError::new_err(message),
        CoreError::InvalidScale(_)
        | CoreError::RenderTooLarge { .. }
        | CoreError::RenderAreaTooLarge { .. }
        | CoreError::Pdf(_)
        | CoreError::Raster(_) => RenderError::new_err(message),
        _ => XlsxError::new_err(message),
    }
}

fn pdf_limit<T>(name: &str, value: &Bound<'_, PyAny>) -> PyResult<T>
where
    T: for<'a, 'py> FromPyObject<'a, 'py>,
{
    if value.is_instance_of::<PyBool>() || !value.is_instance_of::<PyInt>() {
        return Err(PyTypeError::new_err(format!("{name} must be an integer")));
    }
    value
        .extract()
        .map_err(|_| PyValueError::new_err(format!("{name} must be between 0 and 2**64 - 1")))
}

/// The `protected_sheets` keyword of a direct write: absent means refuse, and a supplied value
/// other than the strings `"refuse"` and `"allow"`, `None` included, is an invalid request.
fn protected_sheets(options: Option<&Bound<'_, PyDict>>) -> PyResult<ProtectedSheets> {
    let Some(options) = options else {
        return Ok(ProtectedSheets::Refuse);
    };
    for (key, _) in options.iter() {
        let key = key.extract::<String>()?;
        if key != "protected_sheets" {
            return Err(PyTypeError::new_err(format!(
                "unexpected keyword argument {key:?}"
            )));
        }
    }
    let Some(value) = options.get_item("protected_sheets")? else {
        return Ok(ProtectedSheets::Refuse);
    };
    match value.extract::<String>() {
        Ok(value) => ProtectedSheets::parse(&value),
        Err(_) => ProtectedSheets::parse(""),
    }
    .map_err(map_error)
}

fn map_style_error(error: CoreError) -> PyErr {
    if matches!(error, CoreError::Operation(_)) {
        PyValueError::new_err(error.to_string())
    } else {
        map_error(error)
    }
}

/// Decodes call arguments as the TypeScript handle does, failing with its `bad {what}: ...` text.
fn wire_args<T: DeserializeOwned>(json: &str, what: &str) -> PyResult<T> {
    serde_json::from_str(json)
        .map_err(|error| PyValueError::new_err(format!("bad {what}: {error}")))
}

/// An A1 range as the TypeScript handle parses one: either case, `bad range: ...` on failure.
fn wire_range(range: &str) -> PyResult<CellRange> {
    CellRange::parse_a1(&range.to_ascii_uppercase())
        .map_err(|error| RangeError::new_err(format!("bad range: {error}")))
}

#[derive(Deserialize)]
struct OpsArgs {
    ops: Vec<Op>,
}

#[derive(Deserialize)]
struct MoveRangeArgs {
    sheet: u32,
    source: String,
    destination: String,
}

#[derive(Deserialize)]
struct MoveChartArgs {
    sheet: u32,
    chart: String,
    dx: f32,
    dy: f32,
}

#[derive(Deserialize)]
struct RangeArgs {
    sheet: u32,
    range: String,
}

#[derive(Deserialize)]
struct ApplyFormatArgs {
    sheet: u32,
    range: String,
    format: CapturedFormat,
}

fn parse_cell(address: &str) -> PyResult<CellRef> {
    CellRef::parse_a1(&address.to_ascii_uppercase())
        .map_err(|error| RangeError::new_err(format!("invalid cell {address:?}: {error}")))
}

fn parse_range(address: &str) -> PyResult<CellRange> {
    CellRange::parse_a1(&address.to_ascii_uppercase())
        .map_err(|error| RangeError::new_err(format!("invalid range {address:?}: {error}")))
}

/// A PNG range: an A1 string, or the address dictionaries the edit API takes.
fn png_range(range: &Bound<'_, PyAny>) -> PyResult<CellRange> {
    if let Ok(address) = range.extract::<String>() {
        return parse_range(&address);
    }
    let invalid = || RangeError::new_err("range must be an A1 string or a range address");
    let address = range.cast::<PyDict>().map_err(|_| invalid())?;
    let kind = address.get_item("kind")?.ok_or_else(invalid)?;
    match kind.extract::<String>().map_err(|_| invalid())?.as_str() {
        "a1" if address.len() == 2 => {
            let a1 = address.get_item("a1")?.ok_or_else(invalid)?;
            parse_range(&a1.extract::<String>().map_err(|_| invalid())?)
        }
        "rowCol" if address.len() == 3 => {
            let position = |key: &str| -> PyResult<CellRef> {
                let position = address.get_item(key)?.ok_or_else(invalid)?;
                let position = position.cast::<PyDict>().map_err(|_| invalid())?;
                if position.len() != 2 {
                    return Err(invalid());
                }
                let index = |key: &str| -> PyResult<u32> {
                    let value = position.get_item(key)?.ok_or_else(invalid)?;
                    if value.is_instance_of::<PyBool>() {
                        return Err(invalid());
                    }
                    value.extract::<u32>().map_err(|_| invalid())
                };
                Ok(CellRef::new(index("row")?, index("col")?))
            };
            let start = position("start")?;
            let end = position("end")?;
            if start.row > end.row || start.col > end.col {
                return Err(RangeError::new_err(
                    "range start must be above and left of its end",
                ));
            }
            Ok(CellRange::new(start, end))
        }
        _ => Err(invalid()),
    }
}

/// An Excel error value, distinct from a cell holding that text.
#[pyclass(module = "betteroffice_xlsx", name = "CellError", frozen)]
pub struct PyCellError {
    #[pyo3(get)]
    code: String,
}

#[pymethods]
impl PyCellError {
    fn __str__(&self) -> &str {
        &self.code
    }

    fn __repr__(&self) -> String {
        format!("CellError({:?})", self.code)
    }

    fn __eq__(&self, other: &Bound<'_, PyAny>) -> bool {
        if let Ok(other) = other.extract::<PyRef<'_, Self>>() {
            return self.code == other.code;
        }
        other
            .extract::<String>()
            .is_ok_and(|text| text == self.code)
    }

    /// Must match `str`'s hash, since `__eq__` accepts one.
    fn __hash__(&self, py: Python<'_>) -> PyResult<isize> {
        self.code.as_str().into_pyobject(py)?.hash()
    }
}

#[pyclass(module = "betteroffice_xlsx", name = "Png", frozen)]
pub struct PyPng {
    data: Vec<u8>,
    #[pyo3(get)]
    width: u32,
    #[pyo3(get)]
    height: u32,
    /// Pictures the backend could not draw: bytes missing from the package,
    /// undecodable, or past its budget.
    #[pyo3(get)]
    skipped_images: usize,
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
            "Png(width={}, height={}, bytes={})",
            self.width,
            self.height,
            self.data.len()
        )
    }
}

#[pyclass(
    module = "betteroffice_xlsx",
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
        Self {
            page: warning.page,
            kind: pdf_warning_kind_name(&warning.kind).to_owned(),
            name: match warning.kind {
                PdfWarningKind::DestinationMissing { name } => Some(name),
                _ => None,
            },
        }
    }
}

#[pymethods]
impl PyPdfWarning {
    fn __repr__(&self) -> String {
        format!(
            "PdfWarning(page={}, kind={:?}, name={})",
            self.page.map_or_else(|| "None".into(), |p| p.to_string()),
            self.kind,
            self.name
                .as_ref()
                .map_or_else(|| "None".into(), |s| format!("{s:?}"))
        )
    }
}

#[pyclass(module = "betteroffice_xlsx", name = "PdfExport", frozen)]
pub struct PyPdfExport {
    data: Vec<u8>,
    #[pyo3(get)]
    warnings: Vec<PyPdfWarning>,
    #[pyo3(get)]
    page_sources: Vec<(u32, usize)>,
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
            "PdfExport(bytes={}, pages={}, warnings={})",
            self.data.len(),
            self.page_sources.len(),
            self.warnings.len()
        )
    }
}

#[pyclass(module = "betteroffice_xlsx", name = "Calculation", frozen)]
pub struct PyCalculation {
    #[pyo3(get)]
    changed: usize,
    #[pyo3(get)]
    cycles: usize,
    #[pyo3(get)]
    limited: usize,
    /// `(address, functions)` for each formula cell the engine could not
    /// compute, which keeps Excel's saved value.
    #[pyo3(get)]
    unevaluated: Vec<(String, Vec<String>)>,
}

impl PyCalculation {
    fn from_core(workbook: &CoreWorkbook, result: &CalculationResult) -> Self {
        Self {
            changed: result.changed.len(),
            cycles: result.cycle_cells.len(),
            limited: result.limited_cells.len(),
            unevaluated: result
                .unevaluated_cells
                .iter()
                .map(|cell| {
                    (
                        workbook.format_address(cell.address),
                        cell.functions.clone(),
                    )
                })
                .collect(),
        }
    }
}

#[pymethods]
impl PyCalculation {
    fn __repr__(&self) -> String {
        format!(
            "Calculation(changed={}, cycles={}, limited={})",
            self.changed, self.cycles, self.limited
        )
    }
}

/// What a mutating call changed.
#[pyclass(module = "betteroffice_xlsx", name = "Mutation", frozen)]
pub struct PyMutation {
    #[pyo3(get)]
    applied: bool,
    #[pyo3(get)]
    changed: Vec<String>,
    #[pyo3(get)]
    cycles: Vec<String>,
    #[pyo3(get)]
    limited: Vec<String>,
}

impl PyMutation {
    fn from_core(workbook: &CoreWorkbook, result: &MutationResult) -> Self {
        let names = |cells: &[CellAddress]| -> Vec<String> {
            cells
                .iter()
                .map(|at| workbook.format_address(*at))
                .collect()
        };
        Self {
            applied: result.applied,
            changed: names(&result.changed),
            cycles: names(&result.cycle_cells),
            limited: names(&result.limited_cells),
        }
    }
}

#[pymethods]
impl PyMutation {
    fn __bool__(&self) -> bool {
        self.applied
    }

    fn __repr__(&self) -> String {
        format!(
            "Mutation(applied={}, changed={})",
            if self.applied { "True" } else { "False" },
            self.changed.len()
        )
    }
}

#[pyclass(module = "betteroffice_xlsx", name = "History", frozen)]
pub struct PyHistory {
    #[pyo3(get)]
    can_undo: bool,
    #[pyo3(get)]
    can_redo: bool,
    #[pyo3(get)]
    undo_depth: usize,
    #[pyo3(get)]
    redo_depth: usize,
}

#[pymethods]
impl PyHistory {
    fn __repr__(&self) -> String {
        format!(
            "History(undo_depth={}, redo_depth={})",
            self.undo_depth, self.redo_depth
        )
    }
}

/// A staged edit set awaiting a human decision.
#[pyclass(
    module = "betteroffice_xlsx",
    name = "Proposal",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyProposal {
    #[pyo3(get)]
    id: String,
    #[pyo3(get)]
    agent_id: String,
    #[pyo3(get)]
    note: Option<String>,
    #[pyo3(get)]
    edits: Vec<PyProposedEdit>,
    #[pyo3(get)]
    stale_targets: Vec<String>,
}

impl PyProposal {
    fn from_core(workbook: &CoreWorkbook, proposal: &Proposal) -> Self {
        Self {
            id: proposal.id.clone(),
            agent_id: proposal.agent_id.clone(),
            note: proposal.note.clone(),
            edits: proposal
                .edits
                .iter()
                .map(|edit| PyProposedEdit {
                    sheet: edit.sheet as usize,
                    address: CellRef::new(edit.row, edit.col).to_a1(),
                    input: edit.input.clone(),
                    before: edit.old_text.clone(),
                    after: edit.new_text.clone(),
                })
                .collect(),
            stale_targets: proposal
                .edits
                .iter()
                .filter(|edit| workbook.proposal_edit_is_stale(edit))
                .map(|edit| CellRef::new(edit.row, edit.col).to_a1())
                .collect(),
        }
    }
}

#[pymethods]
impl PyProposal {
    fn __repr__(&self) -> String {
        format!(
            "Proposal(id={:?}, agent_id={:?}, edits={})",
            self.id,
            self.agent_id,
            self.edits.len()
        )
    }
}

/// One cell inside a proposal, with the text a reviewer would compare.
#[pyclass(
    module = "betteroffice_xlsx",
    name = "ProposedEdit",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyProposedEdit {
    #[pyo3(get)]
    sheet: usize,
    #[pyo3(get)]
    address: String,
    #[pyo3(get)]
    input: String,
    #[pyo3(get)]
    before: String,
    #[pyo3(get)]
    after: String,
}

#[pymethods]
impl PyProposedEdit {
    fn __repr__(&self) -> String {
        format!(
            "ProposedEdit({} {:?} -> {:?})",
            self.address, self.before, self.after
        )
    }
}

/// What accepting a proposal would change, without changing the workbook.
#[pyclass(module = "betteroffice_xlsx", name = "ProposalPreview", frozen)]
pub struct PyProposalPreview {
    #[pyo3(get)]
    proposal: PyProposal,
    #[pyo3(get)]
    cells: Vec<PyPreviewedCell>,
    #[pyo3(get)]
    recalculated: Vec<PyPreviewedCell>,
}

impl PyProposalPreview {
    fn from_core(workbook: &CoreWorkbook, preview: ProposalPreview) -> Self {
        let cell = |sheet: SheetId,
                    address: String,
                    inputs: Option<(String, String)>,
                    before: CellValue,
                    after: CellValue| {
            let (input_before, input_after) = inputs.unzip();
            PyPreviewedCell {
                sheet: sheet.0 as usize,
                address,
                input_before,
                input_after,
                before,
                after,
            }
        };
        Self {
            proposal: PyProposal::from_core(workbook, &preview.proposal),
            cells: preview
                .cells
                .into_iter()
                .map(|change| {
                    cell(
                        change.address.sheet,
                        change.a1,
                        Some((change.input_before, change.input_after)),
                        change.value_before,
                        change.value_after,
                    )
                })
                .collect(),
            recalculated: preview
                .recalculated
                .into_iter()
                .map(|change| {
                    cell(
                        change.address.sheet,
                        change.a1,
                        None,
                        change.value_before,
                        change.value_after,
                    )
                })
                .collect(),
        }
    }
}

#[pymethods]
impl PyProposalPreview {
    fn __repr__(&self) -> String {
        format!(
            "ProposalPreview(cells={}, recalculated={})",
            self.cells.len(),
            self.recalculated.len()
        )
    }
}

/// One cell a proposal changes; the inputs are `None` for a cell only recalculation changes.
#[pyclass(
    module = "betteroffice_xlsx",
    name = "PreviewedCell",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyPreviewedCell {
    #[pyo3(get)]
    sheet: usize,
    #[pyo3(get)]
    address: String,
    #[pyo3(get)]
    input_before: Option<String>,
    #[pyo3(get)]
    input_after: Option<String>,
    before: CellValue,
    after: CellValue,
}

#[pymethods]
impl PyPreviewedCell {
    #[getter]
    fn before(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        py_cell_value(py, &self.before)
    }

    #[getter]
    fn after(&self, py: Python<'_>) -> PyResult<Py<PyAny>> {
        py_cell_value(py, &self.after)
    }

    fn __repr__(&self) -> String {
        format!("PreviewedCell({} on sheet {})", self.address, self.sheet)
    }
}

fn py_cell_value(py: Python<'_>, value: &CellValue) -> PyResult<Py<PyAny>> {
    match value {
        CellValue::Empty => Ok(py.None()),
        CellValue::Number { value } => Ok(value.into_pyobject(py)?.unbind().into_any()),
        CellValue::Text { value } => Ok(value.into_pyobject(py)?.unbind().into_any()),
        CellValue::Bool { value } => Ok(value
            .into_pyobject(py)
            .map(|bound| bound.to_owned())?
            .unbind()
            .into_any()),
        CellValue::Error { value } => Ok(Py::new(
            py,
            PyCellError {
                code: value.as_str().to_string(),
            },
        )?
        .into_any()),
    }
}

#[pyclass(module = "betteroffice_xlsx", name = "Workbook")]
pub struct PyWorkbook {
    inner: CoreWorkbook,
}

impl PyWorkbook {
    fn proposal_error(&self, error: CoreError) -> PyErr {
        match error {
            CoreError::StaleProposal(cells) => {
                let sheet_ids = self
                    .inner
                    .sheet_info()
                    .map(|info| info.sheet_ids)
                    .unwrap_or_default();
                stale_proposal_error(
                    CoreError::StaleProposal(cells.clone()).to_string(),
                    cells,
                    &sheet_ids,
                )
            }
            other => map_error(other),
        }
    }

    /// Copies first: a borrow of a Python buffer cannot cross `detach`.
    fn open_bytes(
        py: Python<'_>,
        data: &[u8],
        options: Option<CalculationOptions>,
    ) -> PyResult<Self> {
        let data = data.to_vec();
        py.detach(|| match options {
            Some(options) => CoreWorkbook::open_recalculated(&data, options),
            None => CoreWorkbook::open(&data),
        })
        .map(|inner| Self { inner })
        .map_err(map_error)
    }

    fn resolve_sheet(&self, key: &Bound<'_, PyAny>) -> PyResult<SheetId> {
        // bool is an int subclass, so True would otherwise select sheet 1.
        if key.is_instance_of::<PyBool>() {
            return Err(PyTypeError::new_err(
                "sheet must be a name (str) or an index (int), not bool",
            ));
        }
        if let Ok(name) = key.extract::<String>() {
            return self
                .inner
                .sheet_id(&name)
                .ok_or_else(|| PyKeyError::new_err(format!("no sheet named {name:?}")));
        }
        if key.is_instance_of::<PyInt>() {
            let count = self.inner.sheet_count();
            let index = key.extract::<usize>().map_err(|_| {
                PyIndexError::new_err(format!(
                    "sheet index {key} out of range for {count} sheet(s)"
                ))
            })?;
            if index >= count {
                return Err(PyIndexError::new_err(format!(
                    "sheet index {index} out of range for {count} sheet(s)"
                )));
            }
            return Ok(SheetId(index as u32));
        }
        Err(PyTypeError::new_err(
            "sheet must be a name (str) or an index (int)",
        ))
    }
}

fn blank_stylesheet() -> Stylesheet {
    let mut styles = Stylesheet::default();
    styles.fonts.push(Default::default());
    styles.fonts[0].name = Some("Calibri".to_owned());
    styles.fonts[0].size_pt = Some(11.0);
    styles.fills.push(Default::default());
    styles.fills.push(
        serde_json::from_value(serde_json::json!({
            "Pattern": {"pattern": "gray125", "fg": null, "bg": null}
        }))
        .expect("gray125 fill"),
    );
    styles.borders.push(Default::default());
    styles.cell_xfs.push(Default::default());
    styles.cell_xfs[0].font = Some(0);
    styles.cell_xfs[0].fill = Some(0);
    styles.cell_xfs[0].border = Some(0);
    styles.cell_xfs[0].num_fmt_id = Some(0);
    styles
}

#[pymethods]
impl PyWorkbook {
    /// A workbook with one empty sheet, `Sheet1`. Reopened from its saved
    /// package so it behaves like any opened file, including sheet visibility.
    #[staticmethod]
    fn new(py: Python<'_>) -> PyResult<Self> {
        let data = py
            .detach(|| {
                CoreWorkbook::from_model(WorkbookModel {
                    sheets: vec![Sheet::new("Sheet1")],
                    styles: blank_stylesheet(),
                    ..WorkbookModel::default()
                })
                .and_then(|workbook| workbook.save())
            })
            .map_err(map_error)?;
        Self::open_bytes(py, &data, None)
    }

    /// Keeps the values already cached in the file.
    #[staticmethod]
    fn open(py: Python<'_>, data: &[u8]) -> PyResult<Self> {
        Self::open_bytes(py, data, None)
    }

    #[staticmethod]
    fn open_path(py: Python<'_>, path: PathBuf) -> PyResult<Self> {
        let data = py
            .detach(|| fs::read(&path))
            .map_err(|error| map_io_error(&error, &path))?;
        Self::open_bytes(py, &data, None)
    }

    #[staticmethod]
    #[pyo3(signature = (data, *, now_serial = None))]
    fn open_recalculated(py: Python<'_>, data: &[u8], now_serial: Option<f64>) -> PyResult<Self> {
        Self::open_bytes(py, data, Some(CalculationOptions { now_serial }))
    }

    #[pyo3(signature = (*, now_serial = None))]
    fn recalculate(&mut self, py: Python<'_>, now_serial: Option<f64>) -> PyCalculation {
        let result = py.detach(|| {
            self.inner
                .recalculate_all(CalculationOptions { now_serial })
        });
        PyCalculation::from_core(&self.inner, &result)
    }

    #[getter]
    fn sheet_count(&self) -> usize {
        self.inner.sheet_count()
    }

    #[getter]
    fn sheet_ids(&self) -> Vec<String> {
        self.inner.sheet_ids()
    }

    fn sheet_index(&self, sheet: &Bound<'_, PyAny>) -> PyResult<usize> {
        self.resolve_sheet(sheet).map(|sheet| sheet.0 as usize)
    }

    #[getter]
    fn sheet_names(&self) -> PyResult<Vec<String>> {
        (0..self.inner.sheet_count())
            .map(|index| {
                self.inner
                    .sheet(SheetId(index as u32))
                    .map(|sheet| sheet.name.clone())
                    .map_err(map_error)
            })
            .collect()
    }

    fn value(
        &self,
        py: Python<'_>,
        sheet: &Bound<'_, PyAny>,
        address: &str,
    ) -> PyResult<Py<PyAny>> {
        let sheet = self.resolve_sheet(sheet)?;
        let cell = parse_cell(address)?;
        let sheet = self.inner.sheet(sheet).map_err(map_error)?;
        match sheet.cell(cell) {
            Some(found) => py_cell_value(py, &found.value),
            None => Ok(py.None()),
        }
    }

    /// Source formula without the leading `=`.
    fn formula(&self, sheet: &Bound<'_, PyAny>, address: &str) -> PyResult<Option<String>> {
        let sheet = self.resolve_sheet(sheet)?;
        let cell = parse_cell(address)?;
        let shown = self.inner.cell(sheet, cell).map_err(map_error)?;
        Ok(shown.is_formula.then(|| {
            shown
                .input
                .strip_prefix('=')
                .unwrap_or(&shown.input)
                .to_owned()
        }))
    }

    /// Takes what a user would type; returns whether anything changed.
    #[pyo3(signature = (sheet, address, value, *, now_serial = None, **options))]
    fn set(
        &mut self,
        sheet: &Bound<'_, PyAny>,
        address: &str,
        value: &str,
        now_serial: Option<f64>,
        options: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<PyMutation> {
        let protection = protected_sheets(options)?;
        let sheet = self.resolve_sheet(sheet)?;
        let cell = parse_cell(address)?;
        let result = self
            .inner
            .edit_cell_with_protection(
                sheet,
                cell,
                value,
                CalculationOptions { now_serial },
                protection,
            )
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    #[pyo3(signature = (*, sheets = None, include_hidden = false, title = None, author = None, file_name = None, date = None, time = None, max_bytes = None, max_pages = None))]
    #[allow(clippy::too_many_arguments)]
    fn export_pdf(
        &self,
        py: Python<'_>,
        sheets: Option<&Bound<'_, PyAny>>,
        include_hidden: bool,
        title: Option<String>,
        author: Option<String>,
        file_name: Option<String>,
        date: Option<String>,
        time: Option<String>,
        max_bytes: Option<&Bound<'_, PyAny>>,
        max_pages: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<PyPdfExport> {
        let mut options = PdfOptions::default().include_hidden(include_hidden);
        if let Some(sheets) = sheets {
            if sheets.is_instance_of::<PyString>()
                || sheets.is_instance_of::<PyBytes>()
                || sheets.is_instance_of::<PyByteArray>()
            {
                return Err(PyTypeError::new_err(
                    "sheets must be a sequence of names or indexes",
                ));
            }
            let ids = sheets
                .try_iter()?
                .map(|sheet| self.resolve_sheet(&sheet?))
                .collect::<PyResult<Vec<_>>>()?;
            options = options.sheets(ids);
        }
        if let Some(title) = title {
            options = options.title(title);
        }
        if let Some(author) = author {
            options = options.author(author);
        }
        if let Some(file_name) = file_name {
            options = options.file_name(file_name);
        }
        if let Some(date) = date {
            options = options.date(date);
        }
        if let Some(time) = time {
            options = options.time(time);
        }
        if let Some(limit) = max_bytes {
            options = options.max_bytes(pdf_limit("max_bytes", limit)?);
        }
        if let Some(limit) = max_pages {
            options = options.max_pages(pdf_limit("max_pages", limit)?);
        }
        let output = py
            .detach(|| self.inner.export_pdf(&options))
            .map_err(map_error)?;
        Ok(PyPdfExport {
            data: output.bytes,
            warnings: output
                .warnings
                .into_iter()
                .map(PyPdfWarning::from_core)
                .collect(),
            page_sources: output
                .page_sources
                .into_iter()
                .map(|(id, i)| (id.0, i))
                .collect(),
        })
    }

    #[pyo3(signature = (target, *, scale = 1.0, max_width = None, max_height = None))]
    fn render_png(
        &self,
        py: Python<'_>,
        target: &Bound<'_, PyAny>,
        scale: f32,
        max_width: Option<u32>,
        max_height: Option<u32>,
    ) -> PyResult<PyPng> {
        let invalid =
            || RangeError::new_err("target requires a sheet and exactly one viewport or range");
        let target = target.cast::<PyDict>().map_err(|_| invalid())?;
        if target.len() != 2 {
            return Err(invalid());
        }
        let sheet = target.get_item("sheet")?.ok_or_else(invalid)?;
        let sheet = self.resolve_sheet(&sheet)?;
        let target = match (target.get_item("viewport")?, target.get_item("range")?) {
            (Some(viewport), None) => {
                let viewport = viewport.cast::<PyDict>().map_err(|_| invalid())?;
                if viewport.len() != 4 {
                    return Err(invalid());
                }
                let number = |key: &str| -> PyResult<f32> {
                    let value = viewport.get_item(key)?.ok_or_else(invalid)?;
                    if value.is_instance_of::<PyBool>() {
                        return Err(invalid());
                    }
                    value.extract::<f32>().map_err(|_| invalid())
                };
                betteroffice_xlsx::PngTarget::Viewport {
                    sheet,
                    viewport: betteroffice_xlsx::Viewport {
                        x: number("x")?,
                        y: number("y")?,
                        width: number("width")?,
                        height: number("height")?,
                    },
                }
            }
            (None, Some(range)) => {
                if matches!(range.extract::<String>().as_deref(), Ok("used")) {
                    betteroffice_xlsx::PngTarget::UsedRange { sheet }
                } else {
                    betteroffice_xlsx::PngTarget::Range {
                        sheet,
                        range: png_range(&range)?,
                    }
                }
            }
            _ => return Err(invalid()),
        };
        let options = RenderOptions {
            range: None,
            scale,
            max_width,
            max_height,
            fonts: betteroffice_xlsx::FontPolicy::Strict,
        };
        let rendered = py
            .detach(|| self.inner.render_png(target, &options))
            .map_err(map_error)?;
        Ok(PyPng {
            data: rendered.bytes,
            width: rendered.width,
            height: rendered.height,
            skipped_images: rendered.skipped_images,
        })
    }

    #[pyo3(signature = (sheet, *, scale = 1.0, range = None, max_width = None, max_height = None))]
    fn render_sheet(
        &self,
        py: Python<'_>,
        sheet: &Bound<'_, PyAny>,
        scale: f32,
        range: Option<&str>,
        max_width: Option<u32>,
        max_height: Option<u32>,
    ) -> PyResult<PyPng> {
        let sheet = self.resolve_sheet(sheet)?;
        let range = range.map(parse_range).transpose()?;
        let options = RenderOptions {
            range,
            scale,
            max_width,
            max_height,
            fonts: betteroffice_xlsx::FontPolicy::Strict,
        };
        let rendered = py
            .detach(|| self.inner.render_sheet(sheet, &options))
            .map_err(map_error)?;
        Ok(PyPng {
            data: rendered.bytes,
            width: rendered.width,
            height: rendered.height,
            skipped_images: rendered.skipped_images,
        })
    }

    fn save<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let bytes = py.detach(|| self.inner.save()).map_err(map_error)?;
        Ok(PyBytes::new(py, &bytes))
    }

    fn _save_warnings_json(&self, py: Python<'_>) -> PyResult<String> {
        let warnings = py.detach(|| self.inner.save_warnings());
        serde_json::to_string(&warnings)
            .map_err(|error| pyo3::exceptions::PyRuntimeError::new_err(error.to_string()))
    }

    fn save_path(&self, py: Python<'_>, path: PathBuf) -> PyResult<()> {
        enum Failure {
            Engine(CoreError),
            Io(std::io::Error),
        }

        py.detach(|| {
            let bytes = self.inner.save().map_err(Failure::Engine)?;
            fs::write(&path, bytes).map_err(Failure::Io)
        })
        .map_err(|failure| match failure {
            Failure::Engine(error) => map_error(error),
            Failure::Io(error) => map_io_error(&error, &path),
        })
    }

    /// Open a replica with a generated ID unless `client_id` is supplied.
    #[staticmethod]
    #[pyo3(signature = (data, *, client_id = None, recalculate = false, now_serial = None))]
    fn open_collaborative(
        py: Python<'_>,
        data: &[u8],
        client_id: Option<u64>,
        recalculate: bool,
        now_serial: Option<f64>,
    ) -> PyResult<Self> {
        let client_id =
            client_id.map_or_else(|| generated_client_id(MAX_COLLABORATION_CLIENT_ID), Ok)?;
        let data = data.to_vec();
        py.detach(|| {
            if recalculate {
                CoreWorkbook::open_collaborative_recalculated(
                    &data,
                    client_id,
                    CalculationOptions { now_serial },
                )
            } else {
                CoreWorkbook::open_collaborative(&data, client_id)
            }
        })
        .map(|inner| Self { inner })
        .map_err(map_error)
    }

    #[getter]
    fn client_id(&self) -> PyResult<u64> {
        self.inner.try_client_id().map_err(map_error)
    }

    #[getter]
    fn is_collaborative(&self) -> bool {
        self.inner.is_collaborative()
    }

    /// This replica's state vector, to hand a peer so it can compute a diff.
    fn state_vector<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let state_vector = self.inner.try_encode_state_vector_v1().map_err(map_error)?;
        Ok(PyBytes::new(py, &state_vector))
    }

    /// The whole document as one update, for a peer joining from nothing.
    fn state_as_update<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let update = self
            .inner
            .try_encode_state_as_update_v1()
            .map_err(map_error)?;
        Ok(PyBytes::new(py, &update))
    }

    /// The update carrying everything the peer's state vector is missing.
    fn diff<'py>(&self, py: Python<'py>, state_vector: &[u8]) -> PyResult<Bound<'py, PyBytes>> {
        let update = self.inner.encode_diff_v1(state_vector).map_err(map_error)?;
        Ok(PyBytes::new(py, &update))
    }

    #[pyo3(signature = (update, *, now_serial = None))]
    fn apply_update(
        &mut self,
        py: Python<'_>,
        update: &[u8],
        now_serial: Option<f64>,
    ) -> PyResult<PyMutation> {
        if update.len() > MAX_COLLABORATION_BYTES {
            return Err(map_error(CoreError::CollaborationDataTooLarge {
                bytes: update.len(),
                max: MAX_COLLABORATION_BYTES,
            }));
        }
        let update = update.to_vec();
        let result = py
            .detach(|| {
                self.inner
                    .apply_update_v1(&update, CalculationOptions { now_serial })
            })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    #[getter]
    fn can_undo(&self) -> bool {
        self.inner.can_undo()
    }

    #[getter]
    fn can_redo(&self) -> bool {
        self.inner.can_redo()
    }

    fn history(&self) -> PyHistory {
        let state = self.inner.history_state();
        PyHistory {
            can_undo: state.can_undo,
            can_redo: state.can_redo,
            undo_depth: state.undo_depth,
            redo_depth: state.redo_depth,
        }
    }

    #[pyo3(signature = (*, now_serial = None))]
    fn undo(&mut self, now_serial: Option<f64>) -> PyResult<PyMutation> {
        let result = self
            .inner
            .undo(CalculationOptions { now_serial })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    #[pyo3(signature = (*, now_serial = None))]
    fn redo(&mut self, now_serial: Option<f64>) -> PyResult<PyMutation> {
        let result = self
            .inner
            .redo(CalculationOptions { now_serial })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    /// Write many cells as one undo step.
    #[pyo3(signature = (sheet, edits, *, now_serial = None, **options))]
    fn set_many(
        &mut self,
        sheet: &Bound<'_, PyAny>,
        edits: Vec<(String, String)>,
        now_serial: Option<f64>,
        options: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<PyMutation> {
        let protection = protected_sheets(options)?;
        let sheet = self.resolve_sheet(sheet)?;
        let inputs = edits
            .into_iter()
            .map(|(address, input)| parse_cell(&address).map(|cell| CellInput { cell, input }))
            .collect::<PyResult<Vec<_>>>()?;
        let result = self
            .inner
            .edit_cells_with_protection(
                sheet,
                &inputs,
                CalculationOptions { now_serial },
                protection,
            )
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    /// Apply raw op objects (`{"ops": [...]}` JSON) as one undo step.
    #[pyo3(signature = (transaction, *, now_serial = None))]
    fn apply_ops_json(
        &mut self,
        py: Python<'_>,
        transaction: &str,
        now_serial: Option<f64>,
    ) -> PyResult<PyMutation> {
        let args: OpsArgs = wire_args(transaction, "ops")?;
        let result = py
            .detach(|| {
                self.inner
                    .apply_ops(args.ops, CalculationOptions { now_serial })
            })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    #[pyo3(signature = (args, *, now_serial = None))]
    fn move_range_json(
        &mut self,
        py: Python<'_>,
        args: &str,
        now_serial: Option<f64>,
    ) -> PyResult<PyMutation> {
        let args: MoveRangeArgs = wire_args(args, "move range args")?;
        let source = wire_range(&args.source)?;
        let destination = CellRef::parse_a1(&args.destination)
            .map_err(|error| RangeError::new_err(format!("bad move destination: {error}")))?;
        let result = py
            .detach(|| {
                self.inner.move_range(
                    SheetId(args.sheet),
                    source,
                    destination,
                    CalculationOptions { now_serial },
                )
            })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    #[pyo3(signature = (edits, *, now_serial = None))]
    fn edit_charts_json(
        &mut self,
        py: Python<'_>,
        edits: &str,
        now_serial: Option<f64>,
    ) -> PyResult<PyMutation> {
        let edits: Vec<ChartMutation> = wire_args(edits, "chart edits")?;
        let result = py
            .detach(|| {
                self.inner
                    .edit_charts(edits, CalculationOptions { now_serial })
            })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    #[pyo3(signature = (args, *, now_serial = None))]
    fn move_chart_json(
        &mut self,
        py: Python<'_>,
        args: &str,
        now_serial: Option<f64>,
    ) -> PyResult<PyMutation> {
        let args: MoveChartArgs = wire_args(args, "chart move args")?;
        let result = py
            .detach(|| {
                self.inner.move_chart(
                    SheetId(args.sheet),
                    &args.chart,
                    args.dx,
                    args.dy,
                    CalculationOptions { now_serial },
                )
            })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    fn capture_format_json(&self, args: &str) -> PyResult<String> {
        let args: RangeArgs = wire_args(args, "range args")?;
        let range = wire_range(&args.range)?;
        let format = self
            .inner
            .capture_format(SheetId(args.sheet), range)
            .map_err(map_error)?;
        serde_json::to_string(&format).map_err(|error| XlsxError::new_err(error.to_string()))
    }

    #[pyo3(signature = (args, *, now_serial = None))]
    fn apply_format_json(
        &mut self,
        py: Python<'_>,
        args: &str,
        now_serial: Option<f64>,
    ) -> PyResult<PyMutation> {
        let args: ApplyFormatArgs = wire_args(args, "format args")?;
        let range = wire_range(&args.range)?;
        let result = py
            .detach(|| {
                self.inner.apply_format(
                    SheetId(args.sheet),
                    range,
                    args.format,
                    CalculationOptions { now_serial },
                )
            })
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    /// Stage edits for a human to accept or reject instead of applying them.
    #[pyo3(signature = (agent_id, edits, *, note = None, now_serial = None))]
    fn propose(
        &mut self,
        agent_id: String,
        edits: Vec<(Bound<'_, PyAny>, String, String)>,
        note: Option<String>,
        now_serial: Option<f64>,
    ) -> PyResult<PyProposal> {
        let edits = edits
            .into_iter()
            .map(|(sheet, address, input)| {
                Ok(ProposalEditInput {
                    sheet: self.resolve_sheet(&sheet)?,
                    cell: parse_cell(&address)?,
                    input,
                    number_format: None,
                })
            })
            .collect::<PyResult<Vec<_>>>()?;

        let proposal = self
            .inner
            .propose(
                ProposalRequest {
                    agent_id,
                    note,
                    edits,
                },
                CalculationOptions { now_serial },
            )
            .map_err(map_error)?;
        Ok(PyProposal::from_core(&self.inner, &proposal))
    }

    fn proposals(&self) -> Vec<PyProposal> {
        self.inner
            .proposals()
            .iter()
            .map(|proposal| PyProposal::from_core(&self.inner, proposal))
            .collect()
    }

    #[pyo3(signature = (proposal_id, *, force = false, now_serial = None))]
    fn accept_proposal(
        &mut self,
        proposal_id: &str,
        force: bool,
        now_serial: Option<f64>,
    ) -> PyResult<PyMutation> {
        let acceptance = self
            .inner
            .accept_proposal(proposal_id, force, CalculationOptions { now_serial })
            .map_err(|error| self.proposal_error(error))?;
        Ok(PyMutation::from_core(&self.inner, &acceptance.mutation))
    }

    #[pyo3(signature = (proposal_id, *, now_serial = None))]
    fn preview_proposal(
        &self,
        py: Python<'_>,
        proposal_id: &str,
        now_serial: Option<f64>,
    ) -> PyResult<PyProposalPreview> {
        let preview = py
            .detach(|| {
                self.inner
                    .preview_proposal(proposal_id, CalculationOptions { now_serial })
            })
            .map_err(|error| self.proposal_error(error))?;
        Ok(PyProposalPreview::from_core(&self.inner, preview))
    }

    #[pyo3(signature = (proposal_id, sheet, *, scale = 1.0, range = None, max_width = None, max_height = None, now_serial = None))]
    #[allow(clippy::too_many_arguments)]
    fn render_proposal(
        &self,
        py: Python<'_>,
        proposal_id: &str,
        sheet: &Bound<'_, PyAny>,
        scale: f32,
        range: Option<&str>,
        max_width: Option<u32>,
        max_height: Option<u32>,
        now_serial: Option<f64>,
    ) -> PyResult<PyPng> {
        let sheet = self.resolve_sheet(sheet)?;
        let range = range.map(parse_range).transpose()?;
        let options = RenderOptions {
            range,
            scale,
            max_width,
            max_height,
            fonts: betteroffice_xlsx::FontPolicy::Strict,
        };
        let rendered = py
            .detach(|| {
                self.inner.render_proposal(
                    proposal_id,
                    sheet,
                    &options,
                    CalculationOptions { now_serial },
                )
            })
            .map_err(|error| self.proposal_error(error))?;
        Ok(PyPng {
            data: rendered.bytes,
            width: rendered.width,
            height: rendered.height,
            skipped_images: rendered.skipped_images,
        })
    }

    fn version(&self) -> String {
        self.inner.version().to_string()
    }

    fn cell_json(&self, sheet: &Bound<'_, PyAny>, row: u32, col: u32) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        self.inner
            .cell_json(sheet, CellRef::new(row, col))
            .map_err(map_error)
    }

    fn range_cells_json(&self, sheet: &Bound<'_, PyAny>, range: &str) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        let range = parse_range(range)?;
        self.inner.range_cells_json(sheet, range).map_err(map_error)
    }

    fn sheet_info_json(&self) -> PyResult<String> {
        self.inner.sheet_info_json().map_err(map_error)
    }

    fn sheet_info_for_json(&self, sheet: &Bound<'_, PyAny>) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        self.inner.sheet_info_for_json(sheet).map_err(map_error)
    }

    fn calculation_status_json(&self) -> PyResult<String> {
        self.inner.calculation_status_json().map_err(map_error)
    }

    fn list_defined_names_json(&self, request: &str) -> PyResult<String> {
        self.inner
            .list_defined_names_json(request)
            .map_err(map_error)
    }

    fn conditional_formats_json(&self, sheet: &Bound<'_, PyAny>) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        self.inner
            .conditional_formats_json(sheet)
            .map_err(map_error)
    }

    #[pyo3(signature = (sheet, range = None))]
    fn data_validations_json(
        &self,
        sheet: &Bound<'_, PyAny>,
        range: Option<&str>,
    ) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        self.inner
            .data_validations_json(sheet, range)
            .map_err(map_error)
    }

    #[pyo3(signature = (query, *, case_sensitive = false, limit = None))]
    fn search_text_json(
        &self,
        query: &str,
        case_sensitive: bool,
        limit: Option<u32>,
    ) -> PyResult<String> {
        self.inner
            .search_text_json(query, case_sensitive, limit)
            .map_err(map_error)
    }

    fn selection_formatting_json(&self, sheet: &Bound<'_, PyAny>, range: &str) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        let range = parse_range(range)?;
        self.inner
            .selection_formatting_json(sheet, range)
            .map_err(map_error)
    }

    fn merged_range_list_json(&self, sheet: &Bound<'_, PyAny>, range: &str) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        let range = parse_range(range)?;
        self.inner
            .merged_range_list_json(sheet, range)
            .map_err(map_error)
    }

    fn visible_merged_ranges_json(
        &self,
        sheet: &Bound<'_, PyAny>,
        viewport: &str,
    ) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        self.inner
            .visible_merged_ranges_json(sheet, viewport)
            .map_err(map_error)
    }

    fn charts_json(&self, sheet: &Bound<'_, PyAny>) -> PyResult<String> {
        let sheet = self.resolve_sheet(sheet)?;
        self.inner.charts_json(sheet).map_err(map_error)
    }

    fn read_cells_json(&self, request: &str) -> PyResult<String> {
        self.inner.read_cells_json(request).map_err(map_error)
    }

    fn find_text_json(&self, request: &str) -> PyResult<String> {
        self.inner.find_text_json(request).map_err(map_error)
    }

    fn validate_edits_json(&self, py: Python<'_>, request: &str) -> PyResult<String> {
        py.detach(|| self.inner.validate_edits_json(request))
            .map_err(map_error)
    }

    fn apply_edits_json(&mut self, py: Python<'_>, request: &str) -> PyResult<String> {
        py.detach(|| self.inner.apply_edits_json(request))
            .map_err(map_error)
    }

    fn export_structured_json(&self, py: Python<'_>, options: &str) -> PyResult<String> {
        py.detach(|| self.inner.export_structured_json(options))
            .map_err(map_error)
    }

    fn export_markdown_json(
        &self,
        py: Python<'_>,
        options: &str,
        markdown_options: &str,
    ) -> PyResult<String> {
        py.detach(|| self.inner.export_markdown_json(options, markdown_options))
            .map_err(map_error)
    }
    fn reject_proposal(&mut self, proposal_id: &str) -> bool {
        self.inner.reject_proposal(proposal_id)
    }

    #[getter]
    fn active_sheet(&self) -> usize {
        self.inner.active_sheet().0 as usize
    }

    /// Select a sheet and persist it as the workbook's active tab.
    fn set_active_sheet(&mut self, sheet: &Bound<'_, PyAny>) -> PyResult<()> {
        let sheet = self.resolve_sheet(sheet)?;
        self.inner.set_active_sheet(sheet).map_err(map_error)
    }

    fn merged_ranges(&self, sheet: &Bound<'_, PyAny>, range: &str) -> PyResult<Vec<String>> {
        let sheet = self.resolve_sheet(sheet)?;
        let range = parse_range(range)?;
        Ok(self
            .inner
            .merged_ranges(sheet, range)
            .map_err(map_error)?
            .into_iter()
            .map(|found| found.to_a1())
            .collect())
    }

    fn last_calculation(&self) -> PyCalculation {
        PyCalculation::from_core(&self.inner, self.inner.last_calculation())
    }

    /// Set a number format over a range. `format` is one of automatic, text,
    /// number, percent, scientific, currency, date, time, or a custom pattern.
    #[pyo3(signature = (sheet, range, format, *, now_serial = None, **options))]
    fn set_number_format(
        &mut self,
        sheet: &Bound<'_, PyAny>,
        range: &str,
        format: &str,
        now_serial: Option<f64>,
        options: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<PyMutation> {
        let protection = protected_sheets(options)?;
        let sheet = self.resolve_sheet(sheet)?;
        let range = parse_range(range)?;
        let format = match format.to_ascii_lowercase().as_str() {
            "automatic" => NumberFormatMutation::Automatic,
            "text" => NumberFormatMutation::PlainText,
            "number" => NumberFormatMutation::Number,
            "percent" => NumberFormatMutation::Percent,
            "scientific" => NumberFormatMutation::Scientific,
            "currency" => NumberFormatMutation::Currency,
            "date" => NumberFormatMutation::Date,
            "time" => NumberFormatMutation::Time,
            _ => NumberFormatMutation::Custom {
                pattern: format.to_string(),
            },
        };
        let result = self
            .inner
            .set_range_number_format_with_protection(
                sheet,
                range,
                format,
                CalculationOptions { now_serial },
                protection,
            )
            .map_err(map_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    /// Patch styling over a range. Every argument is optional; omitted ones are
    /// left as they are.
    #[pyo3(signature = (
        sheet, range, *,
        bold = None, italic = None, underline = None, strikethrough = None,
        font_family = None, font_size = None,
        text_color = None, fill_color = None,
        horizontal_alignment = None, vertical_alignment = None, text_wrapping = None,
        now_serial = None, **options
    ))]
    #[allow(clippy::too_many_arguments)]
    fn set_style(
        &mut self,
        sheet: &Bound<'_, PyAny>,
        range: &str,
        bold: Option<bool>,
        italic: Option<bool>,
        underline: Option<bool>,
        strikethrough: Option<bool>,
        font_family: Option<String>,
        font_size: Option<f64>,
        text_color: Option<String>,
        fill_color: Option<String>,
        horizontal_alignment: Option<String>,
        vertical_alignment: Option<String>,
        text_wrapping: Option<String>,
        now_serial: Option<f64>,
        options: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<PyMutation> {
        let protection = protected_sheets(options)?;
        let sheet = self.resolve_sheet(sheet)?;
        let range = parse_range(range)?;

        let horizontal = horizontal_alignment
            .as_deref()
            .map(|value| match value.to_ascii_lowercase().as_str() {
                "left" => Ok(HorizontalAlignment::Left),
                "center" => Ok(HorizontalAlignment::Center),
                "right" => Ok(HorizontalAlignment::Right),
                other => Err(PyValueError::new_err(format!(
                    "horizontal_alignment must be left, center, or right, not {other:?}"
                ))),
            })
            .transpose()?;
        let vertical = vertical_alignment
            .as_deref()
            .map(|value| match value.to_ascii_lowercase().as_str() {
                "top" => Ok(VerticalAlignment::Top),
                "middle" => Ok(VerticalAlignment::Middle),
                "bottom" => Ok(VerticalAlignment::Bottom),
                other => Err(PyValueError::new_err(format!(
                    "vertical_alignment must be top, middle, or bottom, not {other:?}"
                ))),
            })
            .transpose()?;
        let wrapping = text_wrapping
            .as_deref()
            .map(|value| match value.to_ascii_lowercase().as_str() {
                "overflow" => Ok(TextWrapping::Overflow),
                "wrap" => Ok(TextWrapping::Wrap),
                "clip" => Ok(TextWrapping::Clip),
                other => Err(PyValueError::new_err(format!(
                    "text_wrapping must be overflow, wrap, or clip, not {other:?}"
                ))),
            })
            .transpose()?;

        let patch = StylePatch {
            bold,
            italic,
            underline,
            strikethrough,
            font_family,
            font_size,
            text_color,
            fill_color,
            border: None,
            horizontal_alignment: horizontal,
            vertical_alignment: vertical,
            text_wrapping: wrapping,
            clear: Vec::new(),
        };
        let result = self
            .inner
            .patch_range_style_with_protection(
                sheet,
                range,
                patch,
                CalculationOptions { now_serial },
                protection,
            )
            .map_err(map_style_error)?;
        Ok(PyMutation::from_core(&self.inner, &result))
    }

    fn __len__(&self) -> usize {
        self.inner.sheet_count()
    }

    fn __repr__(&self) -> String {
        format!("Workbook(sheets={})", self.inner.sheet_count())
    }
}

/// Exports `.xlsx` bytes as read, without recalculating.
#[pyfunction]
fn export_xlsx_structured_json(py: Python<'_>, data: &[u8], options: &str) -> PyResult<String> {
    py.detach(|| betteroffice_xlsx::export_xlsx_structured_json(data, options))
        .map_err(map_error)
}

/// An English formula in the language of a BCP-47 tag; unchanged without a table for it.
#[pyfunction]
fn localize_formula(formula: &str, locale: &str) -> String {
    betteroffice_xlsx::localize_formula(formula, locale)
}

/// The English form of a formula in the language of a BCP-47 tag.
#[pyfunction]
fn delocalize_formula(formula: &str, locale: &str) -> String {
    betteroffice_xlsx::delocalize_formula(formula, locale)
}

#[pyfunction]
fn export_xlsx_markdown_json(
    py: Python<'_>,
    data: &[u8],
    options: &str,
    markdown_options: &str,
) -> PyResult<String> {
    py.detach(|| betteroffice_xlsx::export_xlsx_markdown_json(data, options, markdown_options))
        .map_err(map_error)
}

#[pyfunction]
fn render_xlsx_markdown_json(py: Python<'_>, content: &str, options: &str) -> PyResult<String> {
    py.detach(|| betteroffice_xlsx::render_xlsx_markdown_json(content, options))
        .map_err(map_error)
}

#[pymodule]
fn _betteroffice_xlsx(module: &Bound<'_, PyModule>) -> PyResult<()> {
    module.add_function(wrap_pyfunction!(python_common::decode_font_face, module)?)?;
    module.add_function(wrap_pyfunction!(python_common::font_substitute, module)?)?;
    module.add_function(wrap_pyfunction!(python_common::font_packs, module)?)?;
    let py = module.py();
    python_common::install_font_packs(py)?;
    module.add("__version__", env!("CARGO_PKG_VERSION"))?;
    module.add_class::<PyWorkbook>()?;
    module.add_class::<PyCellError>()?;
    module.add_class::<PyPng>()?;
    module.add_class::<PyPdfExport>()?;
    module.add_class::<PyPdfWarning>()?;
    module.add_class::<PyCalculation>()?;
    module.add_class::<PyMutation>()?;
    module.add_class::<PyHistory>()?;
    module.add_class::<PyProposal>()?;
    module.add_class::<PyProposedEdit>()?;
    module.add_class::<PyProposalPreview>()?;
    module.add_class::<PyPreviewedCell>()?;
    module.add("XlsxError", py.get_type::<XlsxError>())?;
    module.add("ParseError", py.get_type::<ParseError>())?;
    module.add("RangeError", py.get_type::<RangeError>())?;
    module.add("RenderError", py.get_type::<RenderError>())?;
    module.add("InvalidUpdateError", py.get_type::<InvalidUpdateError>())?;
    module.add(
        "CollaborativeStateError",
        py.get_type::<CollaborativeStateError>(),
    )?;
    module.add("StaleProposalError", py.get_type::<StaleProposalError>())?;
    module.add(
        "NotCollaborativeError",
        py.get_type::<NotCollaborativeError>(),
    )?;
    module.add(
        "CollaborativeStructureError",
        py.get_type::<CollaborativeStructureError>(),
    )?;
    module.add("OperationError", operation_error_type(py)?)?;
    module.add("MAX_COLLABORATION_BYTES", MAX_COLLABORATION_BYTES)?;
    module.add_function(wrap_pyfunction!(export_xlsx_structured_json, module)?)?;
    module.add_function(wrap_pyfunction!(export_xlsx_markdown_json, module)?)?;
    module.add_function(wrap_pyfunction!(localize_formula, module)?)?;
    module.add_function(wrap_pyfunction!(delocalize_formula, module)?)?;
    module.add_function(wrap_pyfunction!(render_xlsx_markdown_json, module)?)?;
    Ok(())
}
