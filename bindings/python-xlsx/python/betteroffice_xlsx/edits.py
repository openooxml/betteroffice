"""Typed dictionaries for versioned reads and version-checked edit batches.

Fields keep the camelCase wire names every binding shares, so one request serializes the same
from Python, JavaScript and Rust. Rows and columns are zero-based and ranges inclusive. Sheet ids
come from the current catalog (``sheet:{index}`` standalone, the replica's sheet keys in
collaboration); versions and sheet ids are session-scoped. Standalone ids are positional, so each
is valid only for the version it was read at.
"""

from __future__ import annotations

from typing import List, Literal, Optional, TypedDict, Union

EditSource = Literal["host", "agent"]
EditHistory = Literal["separate", "none"]
EditFailureCode = Literal[
    "stale-version",
    "missing-target",
    "content-mismatch",
    "overlapping-steps",
    "locked-target",
    "unsupported",
    "invalid-step",
    "limit-exceeded",
]


class CellPosition(TypedDict):
    row: int
    col: int


class A1Address(TypedDict):
    kind: Literal["a1"]
    a1: str


class RowColAddress(TypedDict):
    kind: Literal["rowCol"]
    start: CellPosition
    end: CellPosition


RangeAddress = Union[A1Address, RowColAddress]


class RangeTarget(TypedDict):
    sheetId: str
    range: RangeAddress


class CellAddress(TypedDict):
    sheetId: str
    row: int
    col: int
    a1: str


class _TaggedValue(TypedDict):
    kind: Literal["empty", "number", "text", "bool", "error"]


class TaggedValue(_TaggedValue, total=False):
    """``{"kind": "number", "value": 1.5}``; errors carry codes such as ``"#DIV/0!"``."""

    value: Union[float, str, bool]


class CellGuard(TypedDict, total=False):
    """Conditions on a cell's pre-batch state. Omitted fields impose no conditions.

    ``displayText`` accepts the formatted text or the structured export's display text.
    """

    value: TaggedValue
    formula: Optional[str]
    displayText: str


class StepGuard(TypedDict, total=False):
    """``cells`` has the target's shape; ``sourceInputs``, for ``copyRange`` alone, the source's."""

    cells: List[List[CellGuard]]
    sourceInputs: List[List[str]]


class _Step(TypedDict):
    target: RangeTarget


class _Guarded(_Step, total=False):
    expect: StepGuard


class SetCellInputs(_Guarded):
    """What a user would type, parsed against each cell's current number format."""

    op: Literal["setCellInputs"]
    inputs: List[List[str]]


class SetFormulas(_Guarded):
    """Formula source without the leading ``=``, stored whatever the cell's format."""

    op: Literal["setFormulas"]
    formulas: List[List[str]]


class SetNumberFormat(_Guarded):
    """``format`` is ``"percent"`` and the like or ``{"type": "custom", "pattern": ...}``."""

    op: Literal["setNumberFormat"]
    format: Union[str, dict]


class PatchStyle(_Guarded):
    op: Literal["patchStyle"]
    patch: dict


class CopyRange(_Guarded):
    """Copies stored contents, shifting formulas, with formats and contained merges."""

    op: Literal["copyRange"]
    source: RangeTarget


class ReplaceText(_Step, total=False):
    """Literal replacement in each cell's entered text, entered again as if typed.

    Case-insensitive unless ``matchCase``. ``lookIn`` defaults to ``values``, which skips
    formula cells; ``formulas`` rewrites them too. Rich text cells and entries that would
    not parse are refused one by one and listed in ``refusedCells``.
    """

    op: Literal["replaceText"]
    query: str
    replacement: str
    entireCell: bool
    lookIn: Literal["values", "formulas"]
    matchCase: bool
    within: Literal["sheet", "workbook"]


class _AddTable(_Step):
    op: Literal["addTable"]
    name: str


class AddTable(_AddTable, total=False):
    """Makes a table of ``target``, header and totals rows included.

    Header cells name the columns and become unique text. ``headerRow`` defaults to true,
    ``totalsRow`` to false and ``style`` to ``TableStyleMedium2``; ``None`` draws no style.
    """

    headerRow: bool
    totalsRow: bool
    style: Optional[str]


class _DataValidationRule(TypedDict):
    type: Literal[
        "any", "whole", "decimal", "list", "date", "time", "textLength", "custom"
    ]


class DataValidationRule(_DataValidationRule, total=False):
    """What a cell accepts. A list takes ``values`` or a range in ``formula1``; the other types
    but ``any`` and ``custom`` take an ``operator`` and one or two formulas. The booleans default
    to true and ``errorStyle`` to ``"stop"``.
    """

    operator: Literal[
        "between",
        "notBetween",
        "equal",
        "notEqual",
        "greaterThan",
        "lessThan",
        "greaterThanOrEqual",
        "lessThanOrEqual",
    ]
    values: List[str]
    formula1: str
    formula2: str
    allowBlank: bool
    inCellDropdown: bool
    showInputMessage: bool
    showErrorMessage: bool
    errorStyle: Literal["stop", "warning", "information"]
    errorTitle: str
    error: str
    promptTitle: str
    prompt: str


class AddDataValidation(_Step):
    """Puts ``rule`` on ``target``; a rule already there keeps its other cells."""

    op: Literal["addDataValidation"]
    rule: DataValidationRule


class RemoveDataValidation(_Step):
    op: Literal["removeDataValidation"]


EditStep = Union[
    SetCellInputs,
    SetFormulas,
    SetNumberFormat,
    PatchStyle,
    CopyRange,
    ReplaceText,
    AddTable,
    AddDataValidation,
    RemoveDataValidation,
]


class CalculationRequest(TypedDict, total=False):
    """Without ``nowSerial``, volatile functions such as NOW() have no clock."""

    nowSerial: float


class _EditRequest(TypedDict):
    expectVersion: str
    steps: List[EditStep]


class EditRequest(_EditRequest, total=False):
    source: EditSource
    history: EditHistory
    calculation: CalculationRequest


class _Failure(TypedDict):
    code: EditFailureCode
    message: str


class EditFailure(_Failure, total=False):
    stepIndex: int
    conflictingStepIndex: int
    target: RangeTarget


class Refusal(TypedDict):
    ok: Literal[False]
    version: str
    failure: EditFailure


class RefusedCell(TypedDict):
    """One matched cell a replace left unchanged, and why."""

    cell: str
    reason: str


class ReplaceStats(TypedDict):
    """Counts for one ``replaceText`` step; omitted for other operations."""

    matched: int
    replaced: int
    skippedFormulas: int
    skippedLocked: int
    skippedValues: int
    skippedCells: list[str]
    refusedCells: list[RefusedCell]
    refused: int


class _OptionalReplace(TypedDict, total=False):
    replace: ReplaceStats


class EditReceipt(_OptionalReplace):
    stepIndex: int
    changed: bool
    target: RangeTarget
    changedCells: List[CellAddress]


class EditPreview(_OptionalReplace):
    stepIndex: int
    target: RangeTarget
    wouldChange: bool
    changedCellCount: int


class EditCalculation(TypedDict):
    changed: List[CellAddress]
    cycleCells: List[CellAddress]
    limitedCells: List[CellAddress]
    truncated: bool


class EditApplication(TypedDict):
    ok: Literal[True]
    baseVersion: str
    version: str
    applied: bool
    source: EditSource
    receipts: List[EditReceipt]
    changedSheets: List[str]
    calculation: EditCalculation


class EditValidation(TypedDict):
    ok: Literal[True]
    baseVersion: str
    wouldApply: bool
    previews: List[EditPreview]


EditResult = Union[EditApplication, Refusal]
ValidationResult = Union[EditValidation, Refusal]


class _ReadRequest(TypedDict):
    ranges: List[RangeTarget]


class ReadRequest(_ReadRequest, total=False):
    """An empty ``ranges`` reads only the sheet catalog."""

    include: List[Literal["input"]]


class SheetEntry(TypedDict):
    sheetId: str
    name: str
    editable: bool


class _CellRead(TypedDict):
    a1: str
    value: TaggedValue
    formula: Optional[str]
    displayText: str


class CellRead(_CellRead, total=False):
    input: str


class RangeRead(TypedDict):
    target: RangeTarget
    cells: List[List[CellRead]]


class UnevaluatedCellAddress(CellAddress):
    functions: List[str]


class ReadCalculation(TypedDict):
    cycleCells: List[CellAddress]
    limitedCells: List[CellAddress]
    unevaluatedCells: List[UnevaluatedCellAddress]
    truncated: bool


class CellsRead(TypedDict):
    ok: Literal[True]
    version: str
    sheets: List[SheetEntry]
    ranges: List[RangeRead]
    calculation: ReadCalculation


ReadResult = Union[CellsRead, Refusal]


class _FindRequest(TypedDict):
    text: str


class FindRequest(_FindRequest, total=False):
    """Literal search, case-insensitive unless ``matchCase``; ``limit`` defaults to 100.

    Omit ``lookIn`` or pass ``values`` to search formatted text of every stored cell;
    ``formulas`` searches the entered text the formula bar shows.
    """

    sheetIds: List[str]
    range: RangeTarget
    lookIn: Literal["values", "formulas"]
    entireCell: bool
    matchCase: bool
    limit: int


class FindMatch(TypedDict):
    cell: CellAddress
    text: str


class TextFound(TypedDict):
    ok: Literal[True]
    version: str
    matches: List[FindMatch]
    truncated: bool


FindResult = Union[TextFound, Refusal]
