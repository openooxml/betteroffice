"""Read, recalculate, render, and write XLSX workbooks on the BetterOffice Rust engine."""

from __future__ import annotations

import dataclasses
import datetime
import json
import math
import numbers
import os
import warnings
from typing import (
    Any, Callable, Iterable, Iterator, Literal, Mapping, Sequence, TypedDict, TypeVar, Union,
)

from ._betteroffice_xlsx import (
    decode_font_face,
    font_substitute,
    Calculation,
    CellError,
    CollaborativeStateError,
    CollaborativeStructureError,
    History,
    InvalidUpdateError,
    MAX_COLLABORATION_BYTES,
    Mutation,
    NotCollaborativeError,
    OperationError,
    Proposal,
    ProposalPreview,
    ProposedEdit,
    PreviewedCell,
    ParseError,
    PdfExport,
    PdfWarning,
    Png,
    RangeError,
    RenderError,
    StaleProposalError,
    delocalize_formula,
    localize_formula,
)
from ._betteroffice_xlsx import Workbook as _Workbook
from ._betteroffice_xlsx import XlsxError, __version__
from ._betteroffice_xlsx import export_xlsx_markdown_json as _export_xlsx_markdown_json
from ._betteroffice_xlsx import export_xlsx_structured_json as _export_xlsx_structured_json
from ._betteroffice_xlsx import render_xlsx_markdown_json as _render_xlsx_markdown_json
from .edits import (
    RangeAddress,
    EditRequest,
    EditResult,
    EditStep,
    FindRequest,
    FindResult,
    RangeTarget,
    ReadRequest,
    ReadResult,
    ValidationResult,
)
from .ops import (
    CapturedFormat,
    CellRange,
    ChartMutation,
    WorkbookHyperlink,
    XlsxOp,
)
from .exports import (
    ExportOptions,
    ExportScope,
    MarkdownContent,
    MarkdownOptions,
    MarkdownResult,
    StructuredContent,
    StructuredResult,
)

class Viewport(TypedDict):
    x: float
    y: float
    width: float
    height: float

class ViewportTarget(TypedDict):
    sheet: "int | str"
    viewport: Viewport

class PngRangeTarget(TypedDict):
    """A required range: "used", an A1 string, or an address dictionary."""
    sheet: "int | str"
    range: "str | RangeAddress"


@dataclasses.dataclass(frozen=True)
class SaveWarning:
    """A part a save wrote differently from what the workbook holds, and why.

    `code` is stable to match on; `message` is for people."""

    code: str
    part: str
    message: str
    element: "str | None" = None
    sheet: "str | None" = None


@dataclasses.dataclass(frozen=True)
class SaveResult:
    """The saved bytes and the warnings the save carries."""

    bytes: bytes
    warnings: "list[SaveWarning]"


def _warn_save(found: "list[SaveWarning]") -> None:
    for warning in found:
        warnings.warn(warning.message, RuntimeWarning, stacklevel=3)


__all__ = [
    "SaveResult",
    "SaveWarning",
    "Viewport",
    "ViewportTarget",
    "PngRangeTarget",
    "decode_font_face",
    "font_substitute",
    "Calculation",
    "CapturedFormat",
    "CellError",
    "CellRange",
    "CellValue",
    "ChartMutation",
    "CollaborativeStateError",
    "CollaborativeStructureError",
    "EditRequest",
    "EditResult",
    "EditStep",
    "ExportOptions",
    "ExportScope",
    "FindRequest",
    "FindResult",
    "History",
    "InvalidUpdateError",
    "MAX_COLLABORATION_BYTES",
    "MarkdownContent",
    "MarkdownOptions",
    "MarkdownResult",
    "Mutation",
    "NotCollaborativeError",
    "OperationError",
    "Proposal",
    "ProposalPreview",
    "ProposedEdit",
    "PreviewedCell",
    "ParseError",
    "PdfExport",
    "PdfWarning",
    "Png",
    "RangeError",
    "RangeTarget",
    "ReadRequest",
    "ReadResult",
    "RenderError",
    "Sheet",
    "SheetKey",
    "StaleProposalError",
    "StructuredContent",
    "StructuredResult",
    "ValidationResult",
    "Workbook",
    "WorkbookHyperlink",
    "XlsxError",
    "XlsxOp",
    "__version__",
    "export_xlsx_markdown",
    "export_xlsx_structured",
    "localize_formula",
    "delocalize_formula",
    "render_xlsx_markdown",
]

CellValue = Union[None, bool, float, str, CellError]
SheetKey = Union[int, str]
_T = TypeVar("_T")


class Sheet:
    """One sheet, bound to its workbook.

    Assignments use format-aware input parsing and recalculate dependents;
    indexing reads the current value.
    """

    __slots__ = ("_key", "_workbook")

    def __init__(self, workbook: "Workbook", index: int) -> None:
        self._workbook = workbook
        self._key = workbook._current_sheet_keys()[index]

    @classmethod
    def _bound(cls, workbook: "Workbook", key: "int | str") -> "Sheet":
        sheet = cls.__new__(cls)
        sheet._workbook = workbook
        sheet._key = key
        return sheet

    @property
    def index(self) -> int:
        try:
            return self._workbook._current_sheet_keys().index(self._key)
        except ValueError:
            raise KeyError("sheet was removed from the workbook") from None

    @property
    def name(self) -> str:
        return self._workbook.sheet_names[self.index]

    def __getitem__(self, address: str) -> CellValue:
        return self._workbook.value(self.index, address)

    def __setitem__(self, address: str, value: object) -> None:
        self._workbook.set(self.index, address, value)

    def formula(self, address: str) -> "str | None":
        return self._workbook.formula(self.index, address)

    def render_png(
        self,
        target: "ViewportTarget | PngRangeTarget | Mapping[str, object] | None" = None,
        *,
        scale: float = 1.0,
        range: "str | None" = None,
        max_width: "int | None" = None,
        max_height: "int | None" = None,
    ) -> Png:
        """Render this sheet to PNG.

        Without a target it frames `range`, or the used range when there is none, like
        `render_sheet`. A target without a `sheet` renders this sheet."""
        if target is None:
            return self.render_sheet(
                scale=scale, range=range, max_width=max_width, max_height=max_height
            )
        if range is not None:
            raise TypeError("render_png takes a target or a range, not both")
        return self._workbook.render_png(
            {"sheet": self.index, **target},
            scale=scale,
            max_width=max_width,
            max_height=max_height,
        )

    def render_sheet(
        self,
        *,
        scale: float = 1.0,
        range: "str | None" = None,
        max_width: "int | None" = None,
        max_height: "int | None" = None,
    ) -> Png:
        """Render this sheet to PNG, framing its used range when no range is given."""
        return self._workbook.render_sheet(
            self.index, scale=scale, range=range, max_width=max_width, max_height=max_height
        )

    def __repr__(self) -> str:
        try:
            return f"Sheet({self.name!r})"
        except KeyError:
            return "Sheet(<removed>)"


class Workbook:
    """An XLSX workbook."""

    __slots__ = ("_inner", "_sheet_keys", "_next_sheet_key", "_sheet_history")

    def __init__(self, inner: _Workbook) -> None:
        self._inner = inner
        self._sheet_keys: "list[int] | None" = None

    def _standalone_sheet_keys(self) -> "list[int]":
        if self._sheet_keys is None:
            self._next_sheet_key = self._inner.sheet_count
            self._sheet_keys = list(range(self._next_sheet_key))
            self._sheet_history: "list[tuple[list[int], list[int]] | None]" = []
        return self._sheet_keys

    def _current_sheet_keys(self) -> "Sequence[int | str]":
        if self._inner.is_collaborative:
            return self._inner.sheet_ids
        return self._standalone_sheet_keys()

    def _commit(
        self,
        call: Callable[[], _T],
        *,
        ops: "Sequence[object]" = (),
        history_step: "Literal['undo', 'redo'] | None" = None,
    ) -> _T:
        if self._inner.is_collaborative:
            return call()

        version = self.version()
        before_depth = self.history().undo_depth
        before_keys = self._standalone_sheet_keys()
        result = call()
        if self.version() == version:
            return result

        after_depth = self.history().undo_depth
        history = self._sheet_history
        after_keys = before_keys
        if history_step == "undo":
            anchor = history[before_depth] if before_depth < len(history) else None
            if anchor is not None:
                after_keys = anchor[0]
        elif history_step == "redo":
            anchor = history[after_depth] if after_depth < len(history) else None
            if anchor is not None:
                after_keys = anchor[1]
        else:
            for op in ops:
                positional = isinstance(op, (list, tuple))
                kind = op[0] if positional else op.get("type") if isinstance(op, Mapping) else None
                if kind == "moveSheet":
                    moved = op[1:3] if positional else (op["from"], op["to"])
                    fields = [int(moved[0]), int(moved[1])]
                elif kind in ("addSheet", "removeSheet"):
                    fields = [int(op[1] if positional else op["index"])]
                else:
                    continue
                if after_keys is before_keys:
                    after_keys = before_keys.copy()
                if kind == "addSheet":
                    after_keys.insert(fields[0], self._next_sheet_key)
                    self._next_sheet_key += 1
                elif kind == "removeSheet":
                    after_keys.pop(fields[0])
                else:
                    after_keys.insert(fields[1], after_keys.pop(fields[0]))

        if len(after_keys) != self.sheet_count:
            raise RuntimeError("sheet handle keys do not match the workbook's sheet count")
        if history_step is None and after_depth > before_depth:
            del history[before_depth + 1 :]
            history.extend([None] * (after_depth - len(history)))
            history.append((before_keys, after_keys))
        self._sheet_keys = after_keys
        return result

    @classmethod
    def new(cls) -> "Workbook":
        """Create a workbook with one empty sheet, ``Sheet1``."""
        return cls(_Workbook.new())

    @classmethod
    def open(cls, data: "bytes | bytearray | memoryview") -> "Workbook":
        """Open from bytes. Formulas keep the values cached in the file."""
        return cls(_Workbook.open(_as_bytes(data)))

    @classmethod
    def open_path(cls, path: "str | os.PathLike[str]") -> "Workbook":
        """Open from a filesystem path."""
        return cls(_Workbook.open_path(os.fspath(path)))

    @classmethod
    def open_recalculated(
        cls,
        data: "bytes | bytearray | memoryview",
        *,
        now_serial: "float | None" = None,
    ) -> "Workbook":
        """Open from bytes and recalculate every formula up front."""
        return cls(_Workbook.open_recalculated(_as_bytes(data), now_serial=now_serial))

    def recalculate(self, *, now_serial: "float | None" = None) -> Calculation:
        """Recalculate every formula.

        ``now_serial`` is the current date and time as a 1900 date-system
        serial (days since 1899-12-30), also for 1904 workbooks.
        """
        return self._commit(lambda: self._inner.recalculate(now_serial=now_serial))

    @property
    def sheet_names(self) -> "list[str]":
        return self._inner.sheet_names

    @property
    def sheet_count(self) -> int:
        return self._inner.sheet_count

    def sheet(self, key: SheetKey) -> Sheet:
        """A sheet by name or index. Raises if it does not exist."""
        index = self._inner.sheet_index(key)
        return Sheet._bound(self, self._current_sheet_keys()[index])

    def value(self, sheet: SheetKey, address: str) -> CellValue:
        """The value of a cell, recalculated only if the workbook has been."""
        return self._inner.value(sheet, address)

    def formula(self, sheet: SheetKey, address: str) -> "str | None":
        """The source formula of a cell, without the leading ``=``."""
        return self._inner.formula(sheet, address)

    def set(
        self,
        sheet: SheetKey,
        address: str,
        value: object,
        *,
        now_serial: "float | None" = None,
        protected_sheets: str = "refuse",
    ) -> Mutation:
        """Set a cell from what a user would type. A locked cell on a protected sheet raises
        unless ``protected_sheets="allow"``, which keeps the protection."""
        text = _as_input(value)
        return self._commit(
            lambda: self._inner.set(
                sheet, address, text, now_serial=now_serial, protected_sheets=protected_sheets
            )
        )

    def export_pdf(
        self,
        *,
        sheets: Sequence[SheetKey] | None = None,
        include_hidden: bool = False,
        title: str | None = None,
        author: str | None = None,
        file_name: str | None = None,
        date: str | None = None,
        time: str | None = None,
        max_bytes: int | None = None,
        max_pages: int | None = None,
    ) -> PdfExport:
        """Print worksheets in workbook order. Select by name or zero-based index."""
        return self._inner.export_pdf(
            sheets=sheets,
            include_hidden=include_hidden,
            title=title,
            author=author,
            file_name=file_name,
            date=date,
            time=time,
            max_bytes=max_bytes,
            max_pages=max_pages,
        )

    def render_png(
        self,
        target: ViewportTarget | PngRangeTarget,
        *,
        scale: float = 1.0,
        max_width: "int | None" = None,
        max_height: "int | None" = None,
    ) -> Png:
        """Render a viewport or range of a sheet to PNG."""
        return self._inner.render_png(
            target, scale=scale, max_width=max_width, max_height=max_height
        )

    def render_sheet(
        self,
        sheet: SheetKey,
        *,
        scale: float = 1.0,
        range: "str | None" = None,
        max_width: "int | None" = None,
        max_height: "int | None" = None,
    ) -> Png:
        """Render a sheet to PNG, framing its used range when no range is given."""
        return self._inner.render_sheet(
            sheet, scale=scale, range=range, max_width=max_width, max_height=max_height
        )

    def save(self) -> bytes:
        """Serialize back to XLSX bytes. Each save warning is also raised as a
        RuntimeWarning; `save_with_warnings` returns them instead."""
        data = self._inner.save()
        _warn_save(self._save_warnings())
        return data

    def save_path(self, path: "str | os.PathLike[str]") -> None:
        """Serialize to a filesystem path, raising each save warning as a
        RuntimeWarning."""
        self._inner.save_path(os.fspath(path))
        _warn_save(self._save_warnings())

    def save_with_warnings(self) -> "SaveResult":
        """Serialize back to XLSX bytes, with a warning for every part the save
        wrote differently from what the workbook holds; none on an ordinary
        save."""
        data = self._inner.save()
        return SaveResult(bytes=data, warnings=self._save_warnings())

    def _save_warnings(self) -> "list[SaveWarning]":
        return [
            SaveWarning(
                code=entry["code"],
                part=entry["part"],
                message=entry["message"],
                element=entry.get("element"),
                sheet=entry.get("sheet"),
            )
            for entry in json.loads(self._inner._save_warnings_json())
        ]

    @classmethod
    def open_collaborative(
        cls,
        data: "bytes | bytearray | memoryview",
        *,
        client_id: "int | None" = None,
        recalculate: bool = False,
        now_serial: "float | None" = None,
    ) -> "Workbook":
        """Open a replica that exchanges Yrs updates.

        An omitted ``client_id`` is generated. Explicit IDs must be unique
        among peers because Yrs cannot detect duplicates after authoring.
        """
        return cls(
            _Workbook.open_collaborative(
                _as_bytes(data),
                client_id=client_id,
                recalculate=recalculate,
                now_serial=now_serial,
            )
        )

    @property
    def client_id(self) -> int:
        return self._inner.client_id

    @property
    def is_collaborative(self) -> bool:
        return self._inner.is_collaborative

    def state_vector(self) -> bytes:
        """This replica's state vector, to hand a peer so it can compute a diff."""
        return self._inner.state_vector()

    def state_as_update(self) -> bytes:
        """The whole document as one update, for a peer joining from nothing."""
        return self._inner.state_as_update()

    def diff(self, state_vector: "bytes | bytearray | memoryview") -> bytes:
        """The update carrying everything the peer's state vector is missing."""
        return self._inner.diff(
            _as_bytes(state_vector, max_length=MAX_COLLABORATION_BYTES)
        )

    def apply_update(
        self,
        update: "bytes | bytearray | memoryview",
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        data = _as_bytes(update, max_length=MAX_COLLABORATION_BYTES)
        return self._inner.apply_update(data, now_serial=now_serial)

    @property
    def can_undo(self) -> bool:
        return self._inner.can_undo

    @property
    def can_redo(self) -> bool:
        return self._inner.can_redo

    def history(self) -> History:
        return self._inner.history()

    def undo(self, *, now_serial: "float | None" = None) -> Mutation:
        return self._commit(lambda: self._inner.undo(now_serial=now_serial), history_step="undo")

    def redo(self, *, now_serial: "float | None" = None) -> Mutation:
        return self._commit(lambda: self._inner.redo(now_serial=now_serial), history_step="redo")

    def set_many(
        self,
        sheet: SheetKey,
        edits: "Mapping[str, object] | Iterable[tuple[str, object]]",
        *,
        now_serial: "float | None" = None,
        protected_sheets: str = "refuse",
    ) -> Mutation:
        """Write many cells as one undo step; ``protected_sheets`` works as in :meth:`set`."""
        pairs = edits.items() if hasattr(edits, "items") else edits
        inputs = [(address, _as_input(value)) for address, value in pairs]
        return self._commit(
            lambda: self._inner.set_many(
                sheet, inputs, now_serial=now_serial, protected_sheets=protected_sheets
            )
        )

    def apply_ops(
        self,
        ops: "Iterable[XlsxOp]",
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        """Apply raw edit ops (rows, columns, sheets, merges, names...) as one undo step.

        Takes the op objects TypeScript's ``applyOps`` takes; see :mod:`betteroffice_xlsx.ops`.
        An op that does not decode raises ``ValueError``, a missing sheet or cell
        :class:`RangeError`, a refused op :class:`OperationError` (also a ``ValueError``), and a
        structural op on a collaborative workbook :class:`CollaborativeStructureError`, each with
        the message TypeScript throws.
        """
        sent = _js_numbers(list(ops))
        transaction = _wire_normalized({"ops": sent})
        return self._commit(
            lambda: self._inner.apply_ops_json(transaction, now_serial=now_serial), ops=sent
        )

    def move_range(
        self,
        sheet: int,
        source: str,
        destination: str,
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        """Move ``source`` (A1) so its top-left lands on ``destination``, rewriting references."""
        args = _wire({"sheet": sheet, "source": source, "destination": destination})
        return self._commit(lambda: self._inner.move_range_json(args, now_serial=now_serial))

    def set_hyperlink(
        self,
        sheet: int,
        hyperlink: WorkbookHyperlink,
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        """Link a range to ``externalTarget`` or an in-workbook ``location``."""
        link = {"range": hyperlink["range"]} if "range" in hyperlink else {}
        link.update(
            external_target=hyperlink.get("externalTarget"),
            location=hyperlink.get("location"),
            tooltip=hyperlink.get("tooltip"),
            display=hyperlink.get("display"),
        )
        op = {"type": "setHyperlink", "sheet": sheet, "hyperlink": link}
        transaction = _wire({"ops": [op]})
        return self._commit(lambda: self._inner.apply_ops_json(transaction, now_serial=now_serial))

    def remove_hyperlink(
        self,
        sheet: int,
        range: CellRange,
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        op = {"type": "removeHyperlink", "sheet": sheet, "range": range}
        transaction = _wire({"ops": [op]})
        return self._commit(lambda: self._inner.apply_ops_json(transaction, now_serial=now_serial))

    def edit_charts(
        self,
        edits: "Iterable[ChartMutation]",
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        """Retitle charts or repoint their series, 1 to 32 edits as one undo step."""
        args = _wire(list(edits))
        return self._commit(lambda: self._inner.edit_charts_json(args, now_serial=now_serial))

    def move_chart(
        self,
        sheet: int,
        chart: str,
        dx: float,
        dy: float,
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        """Slide chart frame ``chart`` (a chart ``id``) by content pixels, clamped to the grid."""
        args = _wire({"sheet": sheet, "chart": chart, "dx": dx, "dy": dy})
        return self._commit(lambda: self._inner.move_chart_json(args, now_serial=now_serial))

    def capture_format(self, sheet: int, range: str) -> CapturedFormat:
        """The formats of an A1 range, for :meth:`apply_format`."""
        return json.loads(self._inner.capture_format_json(_wire({"sheet": sheet, "range": range})))

    def apply_format(
        self,
        sheet: int,
        range: str,
        format: CapturedFormat,
        *,
        now_serial: "float | None" = None,
    ) -> Mutation:
        """Paint a captured format over an A1 range, tiling it."""
        args = _wire({"sheet": sheet, "range": range, "format": format})
        return self._commit(lambda: self._inner.apply_format_json(args, now_serial=now_serial))

    def propose(
        self,
        agent_id: str,
        edits: "Iterable[tuple[SheetKey, str, object]]",
        *,
        note: "str | None" = None,
        now_serial: "float | None" = None,
    ) -> Proposal:
        """Stage edits for a human to accept or reject instead of applying them."""
        return self._inner.propose(
            agent_id,
            [(sheet, address, _as_input(value)) for sheet, address, value in edits],
            note=note,
            now_serial=now_serial,
        )

    def proposals(self) -> "list[Proposal]":
        return self._inner.proposals()

    def list_proposals(self) -> "list[Proposal]":
        """Alias of proposals, named as in the TypeScript API."""
        return self.proposals()

    def accept_proposal(
        self,
        proposal_id: str,
        *,
        force: bool = False,
        now_serial: "float | None" = None,
    ) -> Mutation:
        return self._commit(
            lambda: self._inner.accept_proposal(proposal_id, force=force, now_serial=now_serial)
        )

    def preview_proposal(
        self, proposal_id: str, *, now_serial: "float | None" = None
    ) -> ProposalPreview:
        """What accepting a proposal would change, leaving the workbook as it is."""
        return self._inner.preview_proposal(proposal_id, now_serial=now_serial)

    def render_proposal(
        self,
        proposal_id: str,
        sheet: SheetKey,
        *,
        scale: float = 1.0,
        range: "str | None" = None,
        max_width: "int | None" = None,
        max_height: "int | None" = None,
        now_serial: "float | None" = None,
    ) -> Png:
        """Render a sheet as accepting a proposal would leave it, as `render_sheet` does."""
        return self._inner.render_proposal(
            proposal_id,
            sheet,
            scale=scale,
            range=range,
            max_width=max_width,
            max_height=max_height,
            now_serial=now_serial,
        )

    def reject_proposal(self, proposal_id: str) -> bool:
        return self._inner.reject_proposal(proposal_id)

    def version(self) -> str:
        """The session-scoped version of the committed workbook state.

        Committed edits, peer updates, undo, redo and a recalculation that changes values or
        what an export reports about results move it; the active sheet and proposals do not.
        """
        return self._inner.version()

    def cell(self, sheet: SheetKey, row: int, col: int) -> "dict[str, Any]":
        return json.loads(self._inner.cell_json(sheet, row, col))

    def range_cells(self, sheet: SheetKey, range: str) -> "list[list[dict[str, Any]]]":
        return json.loads(self._inner.range_cells_json(sheet, range))

    def sheet_info(self) -> "dict[str, Any]":
        return json.loads(self._inner.sheet_info_json())

    def sheet_info_for(self, sheet: SheetKey) -> "dict[str, Any]":
        return json.loads(self._inner.sheet_info_for_json(sheet))

    def calculation_status(self) -> "dict[str, Any]":
        return json.loads(self._inner.calculation_status_json())

    def list_defined_names(
        self, request: "dict[str, Any] | None" = None
    ) -> "dict[str, Any]":
        return json.loads(
            self._inner.list_defined_names_json(json.dumps({} if request is None else request))
        )

    def conditional_formats(self, sheet: SheetKey) -> "list[dict[str, Any]]":
        return json.loads(self._inner.conditional_formats_json(sheet))

    def data_validations(
        self, sheet: SheetKey, range: Optional[str] = None
    ) -> "list[dict[str, Any]]":
        """The sheet's data validation rules, or only those on an A1 ``range``."""
        return json.loads(self._inner.data_validations_json(sheet, range))

    def search_text(
        self,
        query: str,
        *,
        case_sensitive: bool = False,
        limit: "int | None" = None,
    ) -> "list[dict[str, Any]]":
        if not query:
            return []
        if limit is not None and (type(limit) is not int or not 0 <= limit <= 0xFFFFFFFF):
            raise RangeError("search limit must be an unsigned 32-bit integer")
        return json.loads(
            self._inner.search_text_json(query, case_sensitive=case_sensitive, limit=limit)
        )

    def selection_formatting(self, sheet: SheetKey, range: str) -> "dict[str, Any]":
        return json.loads(self._inner.selection_formatting_json(sheet, range))

    def merged_range_list(self, sheet: SheetKey, range: str) -> "list[dict[str, Any]]":
        return json.loads(self._inner.merged_range_list_json(sheet, range))

    def visible_merged_ranges(
        self, sheet: SheetKey, viewport: "dict[str, Any]"
    ) -> "list[dict[str, Any]]":
        return json.loads(self._inner.visible_merged_ranges_json(sheet, json.dumps(viewport)))

    def charts(self, sheet: SheetKey) -> "list[dict[str, Any]]":
        return json.loads(self._inner.charts_json(sheet))

    def read_cells(self, request: ReadRequest) -> ReadResult:
        """Cells with the version they were read at; empty ``ranges`` reads the sheet catalog."""
        return json.loads(self._inner.read_cells_json(json.dumps(request)))

    def find_text(self, request: FindRequest) -> FindResult:
        """Literal search over formatted text, one match per cell; case-insensitive by default."""
        return json.loads(self._inner.find_text_json(json.dumps(request)))

    def validate_edits(self, request: EditRequest) -> ValidationResult:
        """Resolve, stage and rehearse a batch like :meth:`apply_edits`, changing nothing."""
        return json.loads(self._inner.validate_edits_json(json.dumps(request)))

    def apply_edits(self, request: EditRequest) -> EditResult:
        """Apply every step as one recalculated change, or refuse with nothing changed.

        Refusals come back as ``{"ok": False, "version", "failure"}``; a malformed request
        raises ``ValueError``.
        """
        args = json.dumps(request)
        return json.loads(self._commit(lambda: self._inner.apply_edits_json(args)))

    def export_structured(
        self,
        *,
        scope: "list[ExportScope] | None" = None,
        include_hidden_sheets: bool = False,
        include_hidden_rows: bool = False,
        include_hidden_columns: bool = False,
        include_defined_names: bool = True,
        include_hidden_names: bool = False,
        max_cells: int = 100_000,
        max_bytes: int = 8_388_608,
    ) -> StructuredResult:
        """Export sparse cells, sheet metadata and diagnostics with the version read at.

        ``max_bytes`` limits the compact UTF-8 JSON including diagnostics.
        Nothing is recalculated: formula results are the stored values. Options it cannot
        honor come back as ``{"ok": False, "version", "failure"}``; malformed ones raise
        ``ValueError``.
        """
        options = _export_options(
            scope,
            include_hidden_sheets,
            include_hidden_rows,
            include_hidden_columns,
            include_defined_names,
            include_hidden_names,
            max_cells,
            max_bytes,
        )
        return json.loads(self._inner.export_structured_json(options))

    def export_markdown(
        self,
        *,
        scope: "list[ExportScope] | None" = None,
        include_hidden_sheets: bool = False,
        include_hidden_rows: bool = False,
        include_hidden_columns: bool = False,
        include_defined_names: bool = True,
        include_hidden_names: bool = False,
        max_cells: int = 100_000,
        max_bytes: int | None = None,
        markdown_options: "MarkdownOptions | None" = None,
    ) -> MarkdownResult:
        """Render the committed workbook as Markdown.

        The smaller of ``max_bytes`` and ``markdown_options["maxBytes"]`` limits the
        UTF-8 Markdown. If neither is set, the limit is 8 MiB.
        """
        options = _export_options(
            scope,
            include_hidden_sheets,
            include_hidden_rows,
            include_hidden_columns,
            include_defined_names,
            include_hidden_names,
            max_cells,
            max_bytes,
        )
        return json.loads(
            self._inner.export_markdown_json(options, json.dumps(markdown_options or {}))
        )

    @property
    def active_sheet(self) -> int:
        return self._inner.active_sheet

    def set_active_sheet(self, sheet: SheetKey) -> None:
        """Select a sheet and persist it as the workbook's active tab."""
        self._inner.set_active_sheet(sheet)

    def merged_ranges(self, sheet: SheetKey, range: str) -> "list[str]":
        return self._inner.merged_ranges(sheet, range)

    def last_calculation(self) -> Calculation:
        return self._inner.last_calculation()

    def set_number_format(
        self,
        sheet: SheetKey,
        range: str,
        format: str,
        *,
        now_serial: "float | None" = None,
        protected_sheets: str = "refuse",
    ) -> Mutation:
        """One of automatic, text, number, percent, scientific, currency, date,
        time, or a custom pattern such as ``#,##0.00``. ``protected_sheets`` works as in
        :meth:`set`."""
        return self._commit(
            lambda: self._inner.set_number_format(
                sheet, range, format, now_serial=now_serial, protected_sheets=protected_sheets
            )
        )

    def set_style(
        self,
        sheet: SheetKey,
        range: str,
        *,
        bold: "bool | None" = None,
        italic: "bool | None" = None,
        underline: "bool | None" = None,
        strikethrough: "bool | None" = None,
        font_family: "str | None" = None,
        font_size: "float | None" = None,
        text_color: "str | None" = None,
        fill_color: "str | None" = None,
        horizontal_alignment: "str | None" = None,
        vertical_alignment: "str | None" = None,
        text_wrapping: "str | None" = None,
        now_serial: "float | None" = None,
        protected_sheets: str = "refuse",
    ) -> Mutation:
        """Patch styling over a range. Omitted arguments are left as they are.
        ``protected_sheets`` works as in :meth:`set`."""
        return self._commit(
            lambda: self._inner.set_style(
                sheet,
                range,
                bold=bold,
                italic=italic,
                underline=underline,
                strikethrough=strikethrough,
                font_family=font_family,
                font_size=font_size,
                text_color=text_color,
                fill_color=fill_color,
                horizontal_alignment=horizontal_alignment,
                vertical_alignment=vertical_alignment,
                text_wrapping=text_wrapping,
                now_serial=now_serial,
                protected_sheets=protected_sheets,
            )
        )

    def __getitem__(self, key: SheetKey) -> Sheet:
        return self.sheet(key)

    def __iter__(self) -> Iterator[Sheet]:
        return (Sheet._bound(self, key) for key in self._current_sheet_keys())

    def __len__(self) -> int:
        return self.sheet_count

    def __repr__(self) -> str:
        return f"Workbook(sheets={self.sheet_count})"


def export_xlsx_structured(
    data: "bytes | bytearray | memoryview", *, options: "ExportOptions | None" = None
) -> StructuredContent:
    """Export ``.xlsx`` bytes as read, without recalculating or reading a clock.

    The same bytes and options always give the same content. Unusable options raise
    ``ValueError``; unreadable bytes raise :class:`ParseError`.
    """
    return json.loads(_export_xlsx_structured_json(_as_bytes(data), json.dumps(options or {})))


def export_xlsx_markdown(
    data: "bytes | bytearray | memoryview",
    *,
    options: "ExportOptions | None" = None,
    markdown_options: "MarkdownOptions | None" = None,
) -> MarkdownContent:
    """Render stored cells as Markdown. The smaller supplied ``maxBytes`` limits UTF-8 output."""
    return json.loads(
        _export_xlsx_markdown_json(
            _as_bytes(data), json.dumps(options or {}), json.dumps(markdown_options or {})
        )
    )


def render_xlsx_markdown(
    content: StructuredContent,
    *,
    max_rows: int = 200,
    max_columns: int = 50,
    max_cells: int = 10_000,
    max_bytes: int = 8_388_608,
    block_markers: bool = True,
) -> MarkdownContent:
    """Render structured content within ``max_bytes`` UTF-8 bytes. Invalid content raises ``ValueError``.

    Set ``block_markers=False`` to omit marker comments and leave ``anchors`` empty.
    """
    options = {
        "maxRows": max_rows,
        "maxColumns": max_columns,
        "maxCells": max_cells,
        "maxBytes": max_bytes,
        "blockMarkers": block_markers,
    }
    return json.loads(
        _render_xlsx_markdown_json(
            json.dumps(content, separators=(",", ":")), json.dumps(options)
        )
    )


def _export_options(
    scope: "list[ExportScope] | None",
    include_hidden_sheets: bool,
    include_hidden_rows: bool,
    include_hidden_columns: bool,
    include_defined_names: bool,
    include_hidden_names: bool,
    max_cells: int,
    max_bytes: int | None,
) -> str:
    options: dict = {
        "includeHiddenSheets": include_hidden_sheets,
        "includeHiddenRows": include_hidden_rows,
        "includeHiddenColumns": include_hidden_columns,
        "includeDefinedNames": include_defined_names,
        "includeHiddenNames": include_hidden_names,
        "maxCells": max_cells,
    }
    if max_bytes is not None:
        options["maxBytes"] = max_bytes
    if scope is not None:
        options["scope"] = list(scope)
    return json.dumps(options)


def _wire(value: object) -> str:
    """JSON as JavaScript's ``JSON.stringify`` writes it, so the engine reads what TypeScript sends.

    Integral floats are written as integers; NaN and infinities raise ``ValueError``.
    """
    return _wire_normalized(_js_numbers(value))


def _wire_normalized(value: object) -> str:
    return json.dumps(value, separators=(",", ":"), ensure_ascii=False, allow_nan=False)


def _js_numbers(value: object) -> object:
    if type(value) is float and value.is_integer() and abs(value) < 1e21:
        return int(value)
    if isinstance(value, dict):
        return {key: _js_numbers(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_js_numbers(item) for item in value]
    return value


def _as_input(value: object) -> str:
    """Coerce a Python value to the string a user would have typed."""
    if value is None:
        return ""
    if value is True:
        return "TRUE"
    if value is False:
        return "FALSE"
    if isinstance(value, str):
        return value
    if isinstance(value, (datetime.date, datetime.time, datetime.timedelta)):
        raise TypeError(
            f"{type(value).__name__} is not supported yet; write the Excel "
            "serial number as a float, or the text you want with str()"
        )
    text = str(value)
    try:
        as_float = float(text)
    except ValueError:
        as_float = None

    if isinstance(value, numbers.Number):
        if as_float is None:
            raise ValueError(
                f"{value!r} serializes to {text!r}, which the engine reads as "
                "text rather than a number; convert it first"
            )
        if not math.isfinite(as_float):
            raise ValueError(
                f"{value!r} is not a finite number and cannot be stored as one; "
                "pass a string if you want the text"
            )
    return text


def _as_bytes(
    data: "bytes | bytearray | memoryview", *, max_length: "int | None" = None
) -> bytes:
    if not isinstance(data, (bytes, bytearray, memoryview)):
        raise TypeError("data must be bytes, bytearray, or memoryview")
    length = memoryview(data).nbytes
    if max_length is not None and length > max_length:
        raise XlsxError(
            f"collaboration payload is {length} bytes, exceeds the "
            f"{max_length}-byte limit"
        )
    return data if isinstance(data, bytes) else bytes(data)
