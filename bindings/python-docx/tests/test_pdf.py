import importlib.util
import json
import os
import re
from contextlib import closing
from pathlib import Path
from typing import Any

import pytest

from betteroffice_docx import Document, ExportError, PdfWarning, RenderError
from conftest import PARTS, R, ROOT, W, _package


@pytest.fixture
def pdfium() -> Any:
    if os.environ.get("BETTEROFFICE_REQUIRE_PDFIUM") == "1":
        import pypdfium2

        return pypdfium2
    return pytest.importorskip("pypdfium2")


@pytest.fixture
def checker(pdfium: Any) -> Any:
    root = Path(__file__).resolve().parents[3]
    path = root / "scripts" / "office-quality" / "check_ooxml_pdf.py"
    spec = importlib.util.spec_from_file_location("check_ooxml_pdf", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


CELL_WORD = "Zebraquill"
LINK_URI = "https://example.com"
PDF_WARNING_KINDS = {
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
}


def _run(text: str) -> str:
    return (
        '<w:r><w:rPr><w:rFonts w:ascii="Carlito" w:hAnsi="Carlito"/></w:rPr>'
        f"<w:t>{text}</w:t></w:r>"
    )


def _cell(text: str) -> str:
    return f"<w:tc><w:p>{_run(text)}</w:p></w:tc>"


def _document(body: str, *, hyperlink: bool = False) -> bytes:
    relationships = (
        f'<Relationship Id="rIdHeader" Type="{R}/header" Target="header1.xml"/>'
    )
    if hyperlink:
        relationships += (
            f'<Relationship Id="rIdLink" Type="{R}/hyperlink" '
            f'Target="{LINK_URI}" TargetMode="External"/>'
        )
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}'
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"'
        ' w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
        "</w:body></w:document>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{relationships}</Relationships>"
    )
    return _package(
        {**PARTS, "word/document.xml": document, "word/_rels/document.xml.rels": rels}
    )


def _known_document() -> bytes:
    table = (
        "<w:tbl><w:tblGrid>"
        '<w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
        f"<w:tr>{_cell('Alpha')}{_cell('Beta')}</w:tr>"
        f"<w:tr>{_cell('Gamma')}{_cell(CELL_WORD)}</w:tr></w:tbl>"
    )
    link = (
        '<w:p><w:hyperlink r:id="rIdLink">'
        f"{_run('Example link')}</w:hyperlink></w:p>"
    )
    second = (
        '<w:p><w:pPr><w:pageBreakBefore/></w:pPr>'
        f"{_run('Second page')}</w:p>"
    )
    return _document(table + link + second, hyperlink=True)


def _open(data: bytes, font_bytes: bytes) -> Document:
    document = Document.open(data)
    document.register_font("Carlito", font_bytes)
    return document


def _page_count(pdfium: Any, data: bytes) -> int:
    with closing(pdfium.PdfDocument(data)) as pdf:
        return len(pdf)


def test_final_empty_paragraph_in_layout_and_pdf(font_bytes: bytes, pdfium: Any) -> None:
    fixture = json.loads((ROOT / "crates/docx-edit/tests/fixtures/page-end.json").read_text())
    for case in fixture["cases"]:
        parts = {**fixture["parts"], "word/footnotes.xml": case["footnotes"]}
        document = _open(_package(parts), font_bytes)
        document.register_font("Calibri", font_bytes)
        assert document.layout(fixture["input"]).pages == case["pages"]
        assert _page_count(pdfium, document.export_pdf().bytes) == case["pages"]


def test_export_pdf_known_answer(
    font_bytes: bytes, pdfium: Any, checker: Any
) -> None:
    document = _open(_known_document(), font_bytes)
    exported = document.export_pdf(title="Known Title", author="Known Author")

    assert exported.bytes.startswith(b"%PDF-")
    assert _page_count(pdfium, exported.bytes) == 2
    with closing(pdfium.PdfDocument(exported.bytes)) as pdf:
        assert pdf.get_metadata_dict()["Title"] == "Known Title"
        assert pdf.get_metadata_dict()["Author"] == "Known Author"
        with closing(pdf[0]) as page:
            with closing(page.get_textpage()) as textpage:
                text = textpage.get_text_range()
                assert CELL_WORD in text
                assert "Example link" in text
            uris = list(checker._link_uris(pdf, page))
            assert uris
            assert set(uris) == {LINK_URI.encode()}
    assert not any(warning.kind == "op_unsupported" for warning in exported.warnings)


def test_export_pdf_page_selection(font_bytes: bytes, pdfium: Any) -> None:
    document = _open(_known_document(), font_bytes)

    assert _page_count(pdfium, document.export_pdf(pages=[1]).bytes) == 1
    assert _page_count(pdfium, document.export_pdf(pages=[1, 1, 0]).bytes) == 2


@pytest.mark.parametrize("pages", [[True], [-1], ["0"]])
def test_export_pdf_rejects_invalid_page_types(
    font_bytes: bytes, pages: list[Any]
) -> None:
    document = _open(_known_document(), font_bytes)

    with pytest.raises(ValueError):
        document.export_pdf(pages=pages)


@pytest.mark.parametrize("pages", [[], [99]])
def test_export_pdf_rejects_bad_page_selection(
    font_bytes: bytes, pages: list[int]
) -> None:
    document = _open(_known_document(), font_bytes)

    with pytest.raises(ExportError) as raised:
        document.export_pdf(pages=pages)
    assert raised.value.failure


def test_export_pdf_max_bytes(font_bytes: bytes) -> None:
    document = _open(_known_document(), font_bytes)

    with pytest.raises(RenderError):
        document.export_pdf(max_bytes=64)
    assert document.export_pdf(max_bytes=10_000_000).bytes.startswith(b"%PDF-")


def test_export_pdf_destination_missing_warning(font_bytes: bytes) -> None:
    body = (
        '<w:p><w:hyperlink w:anchor="nowhere">'
        f"{_run('Missing target')}</w:hyperlink></w:p>"
    )
    document = _open(_document(body), font_bytes)
    exported = document.export_pdf()

    assert isinstance(exported.warnings, list)
    assert all(isinstance(warning, PdfWarning) for warning in exported.warnings)
    assert all(warning.kind in PDF_WARNING_KINDS for warning in exported.warnings)
    missing = [
        warning for warning in exported.warnings if warning.kind == "destination_missing"
    ]
    assert missing
    assert missing[0].name == "nowhere"
    assert "destination_missing" in repr(missing[0])


def test_export_pdf_tags_unless_told_not_to(font_bytes: bytes, pdfium: Any) -> None:
    document = _open(_known_document(), font_bytes)
    tagged = document.export_pdf().bytes
    assert b"/ObjStm" in tagged
    assert document.export_pdf(tagged=True).bytes == tagged
    plain = document.export_pdf(tagged=False).bytes
    assert b"/ObjStm" not in plain
    assert b"/StructTreeRoot" not in plain
    assert _page_count(pdfium, plain) == _page_count(pdfium, tagged)


def test_export_pdf_write_and_len(font_bytes: bytes, tmp_path: Path) -> None:
    document = _open(_known_document(), font_bytes)
    exported = document.export_pdf()

    target = tmp_path / "x.pdf"
    exported.write(target)
    assert target.read_bytes() == exported.bytes
    assert len(exported) == len(exported.bytes)


def test_pdf_warning_kinds_match_stub() -> None:
    stub = (
        Path(__file__).resolve().parents[1]
        / "python"
        / "betteroffice_docx"
        / "_betteroffice_docx.pyi"
    ).read_text(encoding="utf-8")
    warning_stub = stub.split("class PdfWarning:", 1)[1].split("@final", 1)[0]
    literal = re.search(r"Literal\[(.*?)\]", warning_stub, re.DOTALL)
    assert literal is not None
    assert set(re.findall(r'"([^"]+)"', literal.group(1))) == PDF_WARNING_KINDS
    assert len(re.findall(r'"([^"]+)"', literal.group(1))) == 15


def test_pdf_warning_kind_rust_names_match_stub() -> None:
    lib = (
        Path(__file__).resolve().parents[3]
        / "crates"
        / "docx-layout"
        / "src"
        / "pdf"
        / "mod.rs"
    ).read_text(encoding="utf-8")
    function = re.search(r"fn pdf_warning_kind_name\(.*?\n\}", lib, re.DOTALL)
    assert function is not None
    rust_kinds = set(re.findall(r'=>\s*"([^"]+)"', function.group(0)))
    stub = (
        Path(__file__).resolve().parents[1]
        / "python"
        / "betteroffice_docx"
        / "_betteroffice_docx.pyi"
    ).read_text(encoding="utf-8")
    warning_stub = stub.split("class PdfWarning:", 1)[1].split("@final", 1)[0]
    literal = re.search(r"Literal\[(.*?)\]", warning_stub, re.DOTALL)
    assert literal is not None
    stub_kinds = set(re.findall(r'"([^"]+)"', literal.group(1)))
    assert rust_kinds == stub_kinds
