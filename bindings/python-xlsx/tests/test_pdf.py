import io
import json
import os
import re
import zipfile
from contextlib import closing
from pathlib import Path
from typing import Any

import pytest

import betteroffice_xlsx as bo

ROOT = Path(__file__).resolve().parents[3]


@pytest.fixture
def pdfium() -> Any:
    if os.environ.get("BETTEROFFICE_REQUIRE_PDFIUM") == "1":
        import pypdfium2

        return pypdfium2
    return pytest.importorskip("pypdfium2")


@pytest.fixture
def workbook() -> bo.Workbook:
    parts = json.loads((ROOT / "bindings/xlsx-pdf.json").read_text())
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as out:
        for name, xml in parts.items():
            out.writestr(name, xml)
    return bo.Workbook.open(buffer.getvalue())


def _text(pdf: Any, index: int) -> str:
    with closing(pdf[index]) as page, closing(page.get_textpage()) as text:
        return "".join(text.get_text_range().split())


def test_print_fields_colour_and_metadata(workbook: bo.Workbook, pdfium: Any) -> None:
    from pypdfium2.raw import FPDFBitmap_BGR

    exported = workbook.export_pdf(
        sheets=["Data"], title="Sales", author="Ada", file_name="BOOK", date="DEC", time="NOON"
    )
    assert exported.page_sources == [(0, 0), (0, 1)]
    assert b"/FontFile" in exported.bytes
    with closing(pdfium.PdfDocument(exported.bytes)) as pdf:
        assert len(pdf) == 2
        assert pdf.get_metadata_dict()["Title"] == "Sales"
        assert pdf.get_metadata_dict()["Author"] == "Ada"
        for index in range(2):
            text = _text(pdf, index)
            assert ("LABEL" in text) == (index == 0)
            assert "DEC/NOON" in text
            assert f"BOOK/{index + 1}/2" in text
        with closing(pdf[0]) as page:
            with closing(page.render(scale=1, force_bitmap_format=FPDFBitmap_BGR)) as bitmap:
                assert b"\x00\xff\x00" * 10 in bytes(bitmap.buffer)


def test_visible_pages_and_warning(workbook: bo.Workbook, tmp_path: Path) -> None:
    exported = workbook.export_pdf()
    assert isinstance(exported, bo.PdfExport)
    assert exported.page_sources == [(0, 0), (0, 1), (2, 0)]
    assert all(isinstance(item, bo.PdfWarning) for item in exported.warnings)
    warning = next(item for item in exported.warnings if item.kind == "cell_comments_unsupported")
    assert (warning.page, warning.name) == (2, None)
    assert "cell_comments_unsupported" in repr(warning)
    assert exported.bytes.startswith(b"%PDF-")
    assert len(exported) == len(exported.bytes)
    path = tmp_path / "book.pdf"
    exported.write(path)
    assert path.read_bytes() == exported.bytes
    with pytest.raises(FileNotFoundError):
        exported.write(tmp_path / "absent" / "book.pdf")


def test_selection_and_unsaved_edit(workbook: bo.Workbook, pdfium: Any) -> None:
    workbook.set("Last", "A1", "EDITED")
    sheets = (2, "Private", "Last")
    assert workbook.export_pdf(sheets=sheets).page_sources == [(2, 0)]
    selected = workbook.export_pdf(sheets=sheets, include_hidden=True)
    assert selected.page_sources == [(1, 0), (2, 0)]
    with closing(pdfium.PdfDocument(selected.bytes)) as pdf:
        assert len(pdf) == 2
        assert "HIDDEN" in _text(pdf, 0)
        assert "EDITED" in _text(pdf, 1)
    with pytest.raises(bo.OperationError, match="no printable pages"):
        workbook.export_pdf(sheets=[1])


@pytest.mark.parametrize(
    "sheets, error",
    [([], ValueError), (["Unknown"], KeyError), ([-1], IndexError), ([3], IndexError),
     ([True], TypeError), ([0.5], TypeError), ("Data", TypeError), (b"Data", TypeError)],
)
def test_bad_selection(workbook: bo.Workbook, sheets: Any, error: type[Exception]) -> None:
    with pytest.raises(error):
        workbook.export_pdf(sheets=sheets)


@pytest.mark.parametrize(
    "options",
    [{"include_hidden": 1}, {"title": 1}, {"file_name": False}, {"date": 5}, {"time": []},
     {"max_bytes": "64"}, {"max_pages": True}, {"extra": 1}],
)
def test_bad_options(workbook: bo.Workbook, options: dict[str, Any]) -> None:
    with pytest.raises(TypeError):
        workbook.export_pdf(**options)


@pytest.mark.parametrize("name", ["max_bytes", "max_pages"])
def test_pdf_limits_are_integers_in_range(workbook: bo.Workbook, name: str) -> None:
    class IndexOnly:
        def __index__(self) -> int:
            return 100

    for limit in (True, 1.5, "64", IndexOnly()):
        with pytest.raises(TypeError, match=name):
            workbook.export_pdf(**{name: limit})
    for limit in (-1, 2**64):
        with pytest.raises(ValueError, match=name):
            workbook.export_pdf(**{name: limit})


def test_limits(workbook: bo.Workbook) -> None:
    with pytest.raises(ValueError, match="PDF field"):
        workbook.export_pdf(title="X" * 65_537)
    with pytest.raises(bo.OperationError, match="workbook limit 2 pages"):
        workbook.export_pdf(max_pages=2)
    with pytest.raises(bo.RenderError, match="output limit"):
        workbook.export_pdf(max_bytes=64)
    assert len(workbook.export_pdf(max_pages=3, max_bytes=10_000_000).page_sources) == 3


@pytest.mark.without_font_packs
def test_reports_font_fallback(workbook: bo.Workbook) -> None:
    exported = workbook.export_pdf(sheets=["Last"])
    assert any(w.kind == "font_substituted" and w.page == 0 for w in exported.warnings)


def test_warning_kinds_match_rust() -> None:
    rust = (ROOT / "crates/xlsx-raster/src/pdf/warning.rs").read_text()
    names = rust.split("fn pdf_warning_kind_name(", 1)[1].split("\n}", 1)[0]
    stub = (ROOT / "bindings/python-xlsx/python/betteroffice_xlsx/_betteroffice_xlsx.pyi").read_text()
    warning = stub.split("class PdfWarning:", 1)[1].split("@final", 1)[0]
    assert re.findall(r'=>\s*"([^"]+)"', names) == re.findall(r'"([^"]+)"', warning)
