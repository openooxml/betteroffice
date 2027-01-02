import os
from collections.abc import Sequence
from typing import TypedDict, Any, Iterator, Literal, Mapping, final, overload

class PngTarget(TypedDict):
    page: int


__version__: str
MAX_PIXMAP_DIM: int
MAX_PIXMAP_PIXELS: int

def decode_font_face(
    data: bytes, codec: str, *, dict: bytes | None = None, max_output: int | None = None
) -> tuple[bytes, bytes | None]:
    """Decode a font pack face and return font bytes and an optional transformed payload."""
    ...

def font_substitute(family: str) -> tuple[str | None, str] | None:
    """The substitution table entry for an Office family name as (remote family, generic family)."""
    ...

class DocxError(Exception): ...
class ParseError(DocxError): ...
class EditError(DocxError): ...
class UnsupportedEditError(EditError): ...
class LayoutError(DocxError): ...
class RenderError(DocxError): ...
class ExportError(DocxError):
    failure: dict[str, Any]

def render_docx_markdown(
    content: Mapping[str, Any], *, max_bytes: int = ..., block_markers: bool = ...
) -> dict[str, Any]: ...

@final
class TextRun:
    @property
    def text(self) -> str: ...
    @property
    def bold(self) -> bool | None: ...
    @property
    def italic(self) -> bool | None: ...
    @property
    def underline(self) -> str | None: ...
    @property
    def strike(self) -> bool | None: ...
    @property
    def font_size(self) -> float | None:
        """Points, converted from the half-points `w:sz` carries."""
    @property
    def font_family(self) -> str | None: ...
    @property
    def color(self) -> str | None:
        """Explicit RGB. A theme colour reads as `None`."""
    @property
    def style_id(self) -> str | None: ...
    @property
    def highlight(self) -> str | None:
        """The `w:highlight` value as written, `"none"` included."""

@final
class Paragraph:
    @property
    def id(self) -> str | None: ...
    @property
    def style(self) -> str | None: ...
    @property
    def alignment(self) -> str | None: ...
    @property
    def runs(self) -> list[TextRun]: ...
    @property
    def text(self) -> str: ...

@final
class TableCell:
    @property
    def paragraphs(self) -> list[Paragraph]: ...
    @property
    def tables(self) -> list[Table]: ...
    @property
    def text(self) -> str: ...
    @property
    def grid_span(self) -> int | None:
        """Grid columns the cell spans when more than one, from `w:gridSpan`.

        A cell alone in its row of a wider table reads that table's column count."""
    @property
    def v_merge(self) -> str | None:
        """`"restart"` for the first cell of a vertical merge, `"continue"` for the cells below it."""

@final
class TableRow:
    @property
    def cells(self) -> list[TableCell]: ...
    @property
    def text(self) -> str: ...
    def __len__(self) -> int: ...

@final
class Table:
    @property
    def rows(self) -> list[TableRow]: ...
    @property
    def column_widths(self) -> list[float] | None: ...
    @property
    def text(self) -> str: ...
    def __len__(self) -> int: ...

@final
class Section:
    @property
    def id(self) -> str | None: ...
    @property
    def page_width(self) -> float | None: ...
    @property
    def page_height(self) -> float | None: ...
    @property
    def orientation(self) -> str | None: ...
    @property
    def margin_top(self) -> float | None: ...
    @property
    def margin_bottom(self) -> float | None: ...
    @property
    def margin_left(self) -> float | None: ...
    @property
    def margin_right(self) -> float | None: ...
    @property
    def paragraphs(self) -> list[Paragraph]: ...
    @property
    def text(self) -> str: ...

@final
class HeaderFooter:
    @property
    def rel_id(self) -> str: ...
    @property
    def kind(self) -> str:
        """One of default, first, or even."""
    @property
    def paragraphs(self) -> list[Paragraph]: ...
    @property
    def text(self) -> str: ...

@final
class Structure:
    @property
    def body_paragraphs(self) -> int: ...
    @property
    def body_tables(self) -> int: ...
    @property
    def sections(self) -> int: ...
    @property
    def headers(self) -> int: ...
    @property
    def footers(self) -> int: ...
    @property
    def footnotes(self) -> int: ...
    @property
    def endnotes(self) -> int: ...

@final
class Edit:
    @property
    def para_id(self) -> str | None: ...
    @property
    def index(self) -> int | None: ...
    @property
    def story(self) -> str | None: ...
    @property
    def start(self) -> int | None: ...
    @property
    def end(self) -> int | None: ...
    @property
    def new_para_ids(self) -> list[str]: ...
    @property
    def revision_ids(self) -> list[str]: ...

@final
class DisplayList:
    @staticmethod
    def from_json(text: str) -> DisplayList: ...
    @property
    def contract_version(self) -> int | None: ...
    @property
    def json(self) -> str: ...
    @property
    def primitives(self) -> int: ...
    def to_dict(self) -> dict[str, Any]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int:
        """Page count."""

@final
class Layout:
    @property
    def pages(self) -> int: ...
    @property
    def display_list(self) -> DisplayList: ...
    @property
    def json(self) -> str: ...
    def to_dict(self) -> dict[str, Any]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int: ...

@final
class Png:
    @property
    def bytes(self) -> bytes: ...
    @property
    def skipped_images(self) -> int: ...
    @property
    def skipped_effects(self) -> dict[str, int]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int: ...

@final
class PdfWarning:
    @property
    def page(self) -> int | None: ...
    @property
    def kind(self) -> Literal[
        "text_shadow_dropped",
        "effect_dropped",
        "picture_rasterized",
        "image_undecodable",
        "font_substituted",
        "font_collection_index_ignored",
        "font_variation_ignored",
        "font_embedded_whole",
        "link_scheme_rejected",
        "destination_missing",
        "vertical_text_unsupported",
        "op_unsupported",
        "text_unmapped",
        "alt_text_missing",
        "other",
    ]: ...
    @property
    def name(self) -> str | None: ...

@final
class PdfExport:
    @property
    def bytes(self) -> bytes: ...
    @property
    def warnings(self) -> list[PdfWarning]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int: ...

@final
class PageChartSeries:
    @property
    def name(self) -> str | None: ...
    @property
    def categories(self) -> list[str]:
        """The series' own labels, when they differ from the chart's."""
    @property
    def values(self) -> list[float | None]:
        """The numbers cached in the file; None is a blank.

        Shorter than the categories when the last ones are blank.
        """
    @property
    def x_values(self) -> list[float | None]:
        """Scatter and bubble charts only."""
    @property
    def bubble_sizes(self) -> list[float | None]: ...
    @property
    def number_format(self) -> str | None:
        """The format code of the values, such as ``0%``."""

@final
class PageChart:
    @property
    def chart_type(self) -> str: ...
    @property
    def title(self) -> str | None: ...
    @property
    def alt_text(self) -> str | None: ...
    @property
    def categories(self) -> list[str]:
        """The labels of the first series that has any."""
    @property
    def series(self) -> list[PageChartSeries]: ...
    @property
    def omitted_series(self) -> int:
        """Series left out by the reader's limits of 64 plots and 1,024 series; 0 when
        the chart is whole."""
    @property
    def omitted_points(self) -> int:
        """Points left out by the reader's limits of 100,000 a series and 200,000 a
        chart; 0 when the chart is whole."""

@final
class PageImage:
    @property
    def rel_id(self) -> str | None: ...
    @property
    def alt_text(self) -> str | None: ...
    @property
    def width(self) -> float:
        """In points."""
    @property
    def height(self) -> float:
        """In points."""

@final
class PageTableCell:
    @property
    def text(self) -> str:
        """The lines on this page."""
    @property
    def grid_span(self) -> int | None:
        """Columns the cell covers; None is one."""
    @property
    def v_merge(self) -> str | None:
        """``restart`` or ``continue`` in a vertical merge."""
    @property
    def tables(self) -> list[PageTable]: ...

@final
class PageTableRow:
    @property
    def index(self) -> int:
        """Zero-based in the whole table."""
    @property
    def cells(self) -> list[PageTableCell]: ...
    @property
    def repeated_header(self) -> bool:
        """True when a header row is shown again on this page."""
    @property
    def continued_from_previous(self) -> bool:
        """True when it begins on an earlier page, or in an earlier column.
        Always False for a row of a nested table."""
    @property
    def continued_on_next(self) -> bool:
        """True when it goes on over the next page or column. Always
        False for a row of a nested table."""

@final
class PageTable:
    @property
    def rows(self) -> list[PageTableRow]:
        """The rows on this page."""
    @property
    def continued_from_previous(self) -> bool:
        """True when it begins on an earlier page, or in an earlier column."""
    @property
    def continued_on_next(self) -> bool:
        """True when it goes on over the next page or column."""

@final
class PageParagraph:
    @property
    def id(self) -> str | None: ...
    @property
    def text(self) -> str:
        """The lines on this page."""
    @property
    def outline_level(self) -> int | None:
        """0 is the top heading level."""
    @property
    def marker(self) -> str | None:
        """The list number or bullet, which `text` leaves out."""
    @property
    def in_table(self) -> bool: ...
    @property
    def continued_from_previous(self) -> bool:
        """True when it begins on an earlier page; in a table also in an earlier column."""
    @property
    def continued_on_next(self) -> bool:
        """True when it goes on over the next page; in a table also over the next column."""

@final
class Page:
    @property
    def index(self) -> int:
        """Zero-based, as ``render_png`` takes it."""
    @property
    def text(self) -> str:
        """The body in reading order: paragraphs and table rows start a new line, tabs
        stand between cells. An equation reads as its characters in the order they
        are painted, without its structure."""
    @property
    def paragraphs(self) -> list[PageParagraph]:
        """Table cells included, a repeated header row left out."""
    @property
    def tables(self) -> list[PageTable]: ...
    @property
    def images(self) -> list[PageImage]: ...
    @property
    def charts(self) -> list[PageChart]: ...
    @property
    def header(self) -> str: ...
    @property
    def footer(self) -> str: ...
    @property
    def notes(self) -> str:
        """The footnotes and endnotes on this page."""

@final
class Pages:
    @property
    def page_count(self) -> int:
        """Pages of the whole document."""
    @property
    def pages(self) -> list[Page]: ...
    def __len__(self) -> int:
        """Pages read."""
    @overload
    def __getitem__(self, index: int, /) -> Page: ...
    @overload
    def __getitem__(self, index: slice, /) -> tuple[Page, ...]: ...
    def __iter__(self) -> Iterator[Page]: ...

@final
class KeptParagraph:
    @property
    def part(self) -> str: ...
    @property
    def ordinal(self) -> int: ...
    @property
    def para_id(self) -> str | None: ...
    @property
    def text(self) -> str: ...
    @property
    def scope(self) -> str: ...
    @property
    def dropped(self) -> list[str]: ...

@final
class KeptUnchanged:
    @property
    def structure(self) -> int: ...
    @property
    def paragraphs(self) -> list[KeptParagraph]: ...

@final
class DroppedParagraph:
    @property
    def ordinal(self) -> int: ...
    @property
    def para_id(self) -> str: ...
    @property
    def text(self) -> str: ...
    @property
    def dropped(self) -> list[str]: ...

@final
class DroppedStructure:
    @property
    def part(self) -> str: ...
    @property
    def dropped(self) -> list[str]: ...
    @property
    def paragraphs(self) -> list[DroppedParagraph]: ...

@final
class SaveReport:
    @property
    def bytes(self) -> bytes: ...
    @property
    def kept_unchanged(self) -> KeptUnchanged | None: ...
    @property
    def structure_dropped(self) -> list[DroppedStructure] | None:
        """Structure the save dropped from the body, header, footer and note parts it wrote whole,
        part by part, or `None` when none was found. Comment parts, and parts that do not use the
        usual `w:` names, are not checked. Permission ranges count, those of edited paragraphs too.
        When `whole_model_write` is true, text effects such as `w14:textFill`, tracked changes of
        paragraph and section properties, alignment tabs, and what the edits themselves removed do.
        A part that holds fewer foreign elements, XML comments or processing instructions than its
        source is listed too, the last two as `#comment` and `#processing-instruction`."""
    @property
    def whole_model_write(self) -> bool:
        """The save had no session plan and wrote the document's stories from the model: what the
        model does not carry is gone. `structure_dropped` does not name other properties inside
        paragraphs."""

@final
class Document:
    @staticmethod
    def open(data: bytes, *, limits: dict[str, int] | None = ...) -> Document: ...
    @staticmethod
    def open_path(
        path: str | os.PathLike[str], *, limits: dict[str, int] | None = ...
    ) -> Document: ...
    author: str
    origin: str
    timestamp: str
    @property
    def paragraph_ids(self) -> list[str | None]: ...
    @property
    def warnings(self) -> list[str]: ...
    @property
    def template_variables(self) -> list[str]: ...
    @property
    def text(self) -> str: ...
    def structure(self) -> Structure: ...
    def paragraphs(self) -> list[Paragraph]: ...
    def tables(self) -> list[Table]: ...
    def sections(self) -> list[Section]: ...
    def headers(self) -> list[HeaderFooter]: ...
    def footers(self) -> list[HeaderFooter]: ...
    def paragraph(self, paragraph: int | str) -> Paragraph: ...
    def replace_text(self, para_id: str, text: str) -> Edit: ...
    def replace_paragraph_text(self, para_id: str, text: str) -> Edit: ...
    def replace_text_at(self, index: int, text: str) -> Edit: ...
    def replace_paragraph_text_at(self, index: int, text: str) -> Edit: ...
    def export_structured(
        self,
        *,
        revision_view: str,
        stories: list[str] | None = ...,
        include_formatting: bool = ...,
        max_blocks: int = ...,
        max_bytes: int = ...,
    ) -> dict[str, Any]: ...
    def export_markdown(
        self,
        *,
        revision_view: str,
        stories: list[str] | None = ...,
        include_formatting: bool = ...,
        max_blocks: int = ...,
        max_bytes: int = ...,
        block_markers: bool = ...,
    ) -> dict[str, Any]: ...
    def list_content_controls(
        self,
        *,
        stories: list[str] | None = ...,
        max_controls: int = ...,
        max_bytes: int = ...,
    ) -> dict[str, Any]: ...
    def find_content_controls(
        self,
        query: Mapping[str, Any],
        *,
        stories: list[str] | None = ...,
        max_controls: int = ...,
        max_bytes: int = ...,
    ) -> dict[str, Any]: ...
    def layout(self, input: str | Mapping[str, Any]) -> Layout: ...
    def register_font(
        self, family: str, data: bytes, *, bold: bool = ..., italic: bool = ...
    ) -> int: ...
    def register_image(
        self, rel_id: str, data: bytes, *, scope: str = ..., part: str | None = ...
    ) -> None: ...
    def read_pages(self, start: int, limit: int | None) -> Pages: ...
    def render_png(self, target: PngTarget, *, scale: float = ...) -> Png: ...
    def export_pdf(
        self,
        *,
        pages: Sequence[int] | None = ...,
        title: str | None = ...,
        author: str | None = ...,
        max_bytes: int | None = ...,
        tagged: bool = ...,
    ) -> PdfExport: ...
    def render_display_list_png(self, display_list: DisplayList, page: int = ...) -> Png: ...
    def save(
        self,
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> bytes: ...
    def save_report(
        self,
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> SaveReport: ...
    def save_path(
        self,
        path: str | os.PathLike[str],
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> None: ...
    def __len__(self) -> int: ...
    def __getitem__(self, paragraph: int | str) -> Paragraph: ...
