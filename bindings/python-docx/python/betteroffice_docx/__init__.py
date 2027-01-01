"""Read, edit, lay out, and render DOCX documents on the BetterOffice Rust engine."""

from __future__ import annotations

import os
from typing import Any, TypedDict, Iterator, Mapping, Sequence, Union

from ._betteroffice_docx import (
    decode_font_face,
    font_substitute,
    DisplayList,
    DroppedParagraph,
    DroppedStructure,
    Edit,
    EditError,
    ExportError,
    HeaderFooter,
    KeptParagraph,
    KeptUnchanged,
    Layout,
    LayoutError,
    MAX_PIXMAP_DIM,
    MAX_PIXMAP_PIXELS,
    Page,
    PageChart,
    PageChartSeries,
    PageImage,
    PageParagraph,
    PageTable,
    PageTableCell,
    PageTableRow,
    Pages,
    Paragraph,
    ParseError,
    PdfExport,
    PdfWarning,
    Png,
    RenderError,
    SaveReport,
    Section,
    Structure,
    Table,
    TableCell,
    TableRow,
    TextRun,
    UnsupportedEditError,
    render_docx_markdown,
)
from ._betteroffice_docx import Document as _Document
from ._betteroffice_docx import DocxError, __version__

class PngTarget(TypedDict):
    page: int


__all__ = [
    "PngTarget",
    "decode_font_face",
    "font_substitute",
    "DisplayList",
    "Document",
    "DocxError",
    "DroppedParagraph",
    "DroppedStructure",
    "Edit",
    "EditError",
    "ExportError",
    "HeaderFooter",
    "KeptParagraph",
    "KeptUnchanged",
    "Layout",
    "LayoutError",
    "MAX_PIXMAP_DIM",
    "MAX_PIXMAP_PIXELS",
    "Page",
    "PageChart",
    "PageChartSeries",
    "PageImage",
    "PageParagraph",
    "PageTable",
    "PageTableCell",
    "PageTableRow",
    "Pages",
    "Paragraph",
    "ParagraphKey",
    "ParseError",
    "PdfExport",
    "PdfWarning",
    "Png",
    "RenderError",
    "SaveReport",
    "Section",
    "Structure",
    "TWIPS_PER_INCH",
    "TWIPS_PER_POINT",
    "Table",
    "TableCell",
    "TableRow",
    "TextRun",
    "UnsupportedEditError",
    "__version__",
    "render_docx_markdown",
]

TWIPS_PER_INCH = 1440
TWIPS_PER_POINT = 20

ParagraphKey = Union[int, str]


class Document:
    """A DOCX document.

    Page geometry is in twips; text offsets are UTF-16 code units. Reads return
    values, not live views, so read again after an edit.
    """

    __slots__ = ("_inner",)

    def __init__(self, inner: _Document) -> None:
        self._inner = inner

    @classmethod
    def open(
        cls,
        data: "bytes | bytearray | memoryview",
        *,
        limits: "Mapping[str, int] | None" = None,
    ) -> "Document":
        """Open from bytes. `limits` overrides individual parser bounds."""
        return cls(_Document.open(_as_bytes(data), limits=_as_limits(limits)))

    @classmethod
    def open_path(
        cls,
        path: "str | os.PathLike[str]",
        *,
        limits: "Mapping[str, int] | None" = None,
    ) -> "Document":
        """Open from a filesystem path."""
        return cls(_Document.open_path(os.fspath(path), limits=_as_limits(limits)))

    @property
    def author(self) -> str:
        """Recorded on every edit this document makes."""
        return self._inner.author

    @author.setter
    def author(self, author: str) -> None:
        self._inner.author = author

    @property
    def origin(self) -> str:
        """One of local, agent, remote, or system."""
        return self._inner.origin

    @origin.setter
    def origin(self, origin: str) -> None:
        self._inner.origin = origin

    @property
    def timestamp(self) -> str:
        """The ISO-8601 clock reading edits and saves record.

        The engine has no clock, so this defaults to the epoch and output stays
        byte-reproducible until you set one.
        """
        return self._inner.timestamp

    @timestamp.setter
    def timestamp(self, timestamp: str) -> None:
        self._inner.timestamp = timestamp

    @property
    def paragraph_ids(self) -> "list[str | None]":
        """Body paragraph IDs in document order; missing IDs are ``None``."""
        return self._inner.paragraph_ids

    @property
    def warnings(self) -> "list[str]":
        """Parser diagnostics."""
        return self._inner.warnings

    @property
    def template_variables(self) -> "list[str]":
        """``{{name}}`` placeholders the parser found in body text."""
        return self._inner.template_variables

    @property
    def text(self) -> str:
        """Every body paragraph's text, one per line."""
        return self._inner.text

    def structure(self) -> Structure:
        """How much of each kind the document holds."""
        return self._inner.structure()

    def paragraphs(self) -> "list[Paragraph]":
        """Every body paragraph, table cells and content controls included."""
        return self._inner.paragraphs()

    def tables(self) -> "list[Table]":
        return self._inner.tables()

    def sections(self) -> "list[Section]":
        return self._inner.sections()

    def headers(self) -> "list[HeaderFooter]":
        return self._inner.headers()

    def footers(self) -> "list[HeaderFooter]":
        return self._inner.footers()

    def paragraph(self, paragraph: ParagraphKey) -> Paragraph:
        """One paragraph by ID or by index into the body."""
        return self._inner.paragraph(paragraph)

    def replace_text(self, para_id: str, text: str) -> Edit:
        """Rewrite one paragraph's text, keeping its style and run formatting.

        Raises ``KeyError`` for an unknown ID and ``UnsupportedEditError`` for a
        paragraph the engine cannot rebuild from a single run.
        """
        return self._inner.replace_text(para_id, text)

    def replace_paragraph_text(self, para_id: str, text: str) -> Edit:
        """Alias of ``replace_text``."""
        return self._inner.replace_paragraph_text(para_id, text)

    def replace_text_at(self, index: int, text: str) -> Edit:
        """Replace paragraph ``index``'s text; IndexError out of range, TypeError for a non-int."""
        return self._inner.replace_text_at(index, text)

    def replace_paragraph_text_at(self, index: int, text: str) -> Edit:
        """Alias of ``replace_text_at``."""
        return self._inner.replace_paragraph_text_at(index, text)

    def export_structured(
        self,
        *,
        revision_view: str,
        stories: "Sequence[str] | None" = None,
        include_formatting: bool = True,
        max_blocks: int = 10_000,
        max_bytes: int = 8_388_608,
    ) -> "dict[str, Any]":
        """Export read-only structured content as a camelCase dict.

        ``revision_view`` is accepted, original, or markup; ``stories`` names
        body (the default), headers, footers, footnotes, endnotes, and comments.
        Anchors address this snapshot. Raises ``ExportError`` for unusable
        limits.
        """
        return self._inner.export_structured(
            revision_view=revision_view,
            stories=None if stories is None else list(stories),
            include_formatting=include_formatting,
            max_blocks=max_blocks,
            max_bytes=max_bytes,
        )

    def export_markdown(
        self,
        *,
        revision_view: str,
        stories: "Sequence[str] | None" = None,
        include_formatting: bool = True,
        max_blocks: int = 10_000,
        max_bytes: int = 8_388_608,
        block_markers: bool = True,
    ) -> "dict[str, Any]":
        """``export_structured`` rendered as Markdown with source anchors.

        Set ``block_markers=False`` to omit numbered comments and leave ``anchors`` empty.

        Only direct Markdown export includes the text of text boxes and the state
        of empty checkbox and drop-down fields and empty checkbox controls.

        Returns ``{"markdown", "anchors", "diagnostics", "truncated"}``.
        """
        return self._inner.export_markdown(
            revision_view=revision_view,
            stories=None if stories is None else list(stories),
            include_formatting=include_formatting,
            max_blocks=max_blocks,
            max_bytes=max_bytes,
            block_markers=block_markers,
        )

    def list_content_controls(
        self,
        *,
        stories: "Sequence[str] | None" = None,
        max_controls: int = 10_000,
        max_bytes: int = 8_388_608,
    ) -> "dict[str, Any]":
        """List the document's content controls in document order as a camelCase dict.

        Each control carries its tag, alias, type, lock, placement, anchor and
        current ``value``. ``stories`` defaults to every category. Ids and
        anchors address this snapshot. Raises ``ExportError`` for unusable
        limits or more controls than ``max_controls``.
        """
        return self._inner.list_content_controls(
            stories=None if stories is None else list(stories),
            max_controls=max_controls,
            max_bytes=max_bytes,
        )

    def find_content_controls(
        self,
        query: "Mapping[str, Any]",
        *,
        stories: "Sequence[str] | None" = None,
        max_controls: int = 10_000,
        max_bytes: int = 8_388_608,
    ) -> "dict[str, Any]":
        """The content controls matching ``query`` exactly, case-sensitively.

        ``query`` is ``{"kind": "tag", "tag": ...}``, ``{"kind": "alias",
        "alias": ...}``, ``{"kind": "ooxmlId", "ooxmlId": ...}`` (the authored
        ``w:id``) or ``{"kind": "id", "controlId": ...}``. Every match is
        returned; none and several are both results.
        """
        return self._inner.find_content_controls(
            dict(query),
            stories=None if stories is None else list(stories),
            max_controls=max_controls,
            max_bytes=max_bytes,
        )

    def layout(self, input: "str | Mapping[str, Any]") -> Layout:
        """Paginate a ``{"measured": [...], "options": {...}}`` envelope.

        The envelope supplies measured blocks and their metrics.
        """
        return self._inner.layout(input if isinstance(input, str) else dict(input))

    def register_font(
        self,
        family: str,
        data: "bytes | bytearray | memoryview",
        *,
        bold: bool = False,
        italic: bool = False,
    ) -> int:
        """Register a face for rasterization."""
        return self._inner.register_font(family, _as_bytes(data), bold=bold, italic=italic)

    def register_image(
        self,
        rel_id: str,
        data: "bytes | bytearray | memoryview",
        *,
        scope: str = "body",
        part: "str | None" = None,
    ) -> None:
        """Supply the bytes behind one unresolved relationship id.

        ``scope`` is body, header_footer, footnotes, or endnotes; the
        header_footer scope needs the owning part's relationship id in ``part``.
        """
        self._inner.register_image(rel_id, _as_bytes(data), scope=scope, part=part)

    def read_pages(self, start: int = 0, limit: "int | None" = None) -> Pages:
        """What stands on each page, without drawing it.

        ``start`` is a zero-based page index; past the end it gives no pages and
        the right ``page_count``. ``limit=None`` reads every page from ``start``.
        Every call lays the whole document out once, so read the pages you need
        in one call. A font that is missing is measured with another one, which
        can move page breaks: a ``RuntimeWarning`` names it, unless it is a
        symbol or maths font.
        """
        return self._inner.read_pages(start, limit)

    def render_png(self, target: PngTarget, *, scale: float = 1.0) -> Png:
        return self._inner.render_png(target, scale=scale)

    def export_pdf(
        self,
        *,
        pages: Sequence[int] | None = None,
        title: str | None = None,
        author: str | None = None,
        max_bytes: int | None = None,
        tagged: bool = True,
    ) -> PdfExport:
        return self._inner.export_pdf(
            pages=None if pages is None else list(pages),
            title=title,
            author=author,
            max_bytes=max_bytes,
            tagged=tagged,
        )

    def render_display_list_png(self, display_list: DisplayList, page: int = 0) -> Png:
        """Rasterize one display-list page to deterministic PNG bytes."""
        return self._inner.render_display_list_png(display_list, page)

    def save(
        self,
        *,
        now: "str | None" = None,
        update_modified_date: bool = False,
        modified_by: "str | None" = None,
    ) -> bytes:
        """Serialize back to DOCX bytes, edits included."""
        return self._inner.save(
            now=now, update_modified_date=update_modified_date, modified_by=modified_by
        )

    def save_report(
        self,
        *,
        now: "str | None" = None,
        update_modified_date: bool = False,
        modified_by: "str | None" = None,
    ) -> SaveReport:
        """``save``'s bytes with what the save kept as source bytes or dropped."""
        return self._inner.save_report(
            now=now, update_modified_date=update_modified_date, modified_by=modified_by
        )

    def save_path(
        self,
        path: "str | os.PathLike[str]",
        *,
        now: "str | None" = None,
        update_modified_date: bool = False,
        modified_by: "str | None" = None,
    ) -> None:
        """Serialize to a filesystem path."""
        self._inner.save_path(
            os.fspath(path),
            now=now,
            update_modified_date=update_modified_date,
            modified_by=modified_by,
        )

    def __getitem__(self, paragraph: ParagraphKey) -> Paragraph:
        return self._inner.paragraph(paragraph)

    def __iter__(self) -> Iterator[Paragraph]:
        return iter(self._inner.paragraphs())

    def __len__(self) -> int:
        return len(self._inner)

    def __repr__(self) -> str:
        return repr(self._inner)


def _as_limits(limits: "Mapping[str, int] | None") -> "dict[str, int] | None":
    return None if limits is None else dict(limits)


def _as_bytes(data: "bytes | bytearray | memoryview") -> bytes:
    if not isinstance(data, (bytes, bytearray, memoryview)):
        raise TypeError("data must be bytes, bytearray, or memoryview")
    return data if isinstance(data, bytes) else bytes(data)
