import ctypes
import os
import re
from contextlib import closing
from pathlib import Path

import pytest

if os.environ.get("CI"):
    import pypdfium2 as pdfium
else:
    pdfium = pytest.importorskip("pypdfium2")
import pypdfium2.raw as pdfium_raw

from betteroffice_docx import Document, ExportError, PdfWarning, RenderError
from conftest import PARTS, R, W, _package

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


def _page_count(data: bytes) -> int:
    with closing(pdfium.PdfDocument(data)) as pdf:
        return len(pdf)


def _link_uris(data: bytes) -> list[str]:
    uris = []
    with closing(pdfium.PdfDocument(data)) as pdf:
        with closing(pdf[0]) as page:
            for index in range(pdfium_raw.FPDFPage_GetAnnotCount(page.raw)):
                annot = pdfium_raw.FPDFPage_GetAnnot(page.raw, index)
                if not annot:
                    continue
                try:
                    if pdfium_raw.FPDFAnnot_GetSubtype(annot) != pdfium_raw.FPDF_ANNOT_LINK:
                        continue
                    link = pdfium_raw.FPDFAnnot_GetLink(annot)
                    if not link:
                        continue
                    action = pdfium_raw.FPDFLink_GetAction(link)
                    if not action:
                        continue
                    size = pdfium_raw.FPDFAction_GetURIPath(pdf.raw, action, None, 0)
                    if size <= 1:
                        continue
                    buffer = ctypes.create_string_buffer(size)
                    pdfium_raw.FPDFAction_GetURIPath(pdf.raw, action, buffer, size)
                    uris.append(buffer.value.decode("utf-8"))
                finally:
                    pdfium_raw.FPDFPage_CloseAnnot(annot)
    return uris


def test_export_pdf_known_answer(font_bytes: bytes) -> None:
    document = _open(_known_document(), font_bytes)
    exported = document.export_pdf(title="Known Title", author="Known Author")

    assert exported.bytes.startswith(b"%PDF-")
    assert _page_count(exported.bytes) == 2
    with closing(pdfium.PdfDocument(exported.bytes)) as pdf:
        assert pdf.get_metadata_dict()["Title"] == "Known Title"
        assert pdf.get_metadata_dict()["Author"] == "Known Author"
        with closing(pdf[0]) as page:
            with closing(page.get_textpage()) as textpage:
                assert CELL_WORD in textpage.get_text_range()
    assert LINK_URI in _link_uris(exported.bytes)


def test_export_pdf_page_selection(font_bytes: bytes) -> None:
    document = _open(_known_document(), font_bytes)

    assert _page_count(document.export_pdf(pages=[1]).bytes) == 1
    assert _page_count(document.export_pdf(pages=[1, 1, 0]).bytes) == 2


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
    missing = [
        warning for warning in exported.warnings if warning.kind == "destination_missing"
    ]
    assert missing
    assert missing[0].name == "nowhere"
    assert "destination_missing" in repr(missing[0])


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
    assert len(re.findall(r'"([^"]+)"', literal.group(1))) == 14
