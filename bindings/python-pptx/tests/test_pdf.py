import io
import os
import re
import zipfile
from contextlib import closing
from pathlib import Path
from typing import Any

import pytest

from betteroffice_pptx import ExportError, PdfExport, PdfWarning, Presentation, RenderError
from conftest import ROOT


@pytest.fixture
def pdfium() -> Any:
    if os.environ.get("BETTEROFFICE_REQUIRE_PDFIUM") == "1":
        import pypdfium2

        return pypdfium2
    return pytest.importorskip("pypdfium2")


@pytest.fixture
def deck(sample_bytes: bytes, font_bytes: bytes) -> Presentation:
    hidden = (ROOT / "bindings/pptx-pdf-slide.xml").read_bytes()
    buffer = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(sample_bytes)) as source, zipfile.ZipFile(buffer, "w") as out:
        for name in source.namelist():
            out.writestr(name, hidden if name == "ppt/slides/slide2.xml" else source.read(name))
    presentation = Presentation.open(buffer.getvalue())
    presentation.register_font("PDF Test", font_bytes)
    return presentation


def _text(pdfium: Any, exported: PdfExport) -> list[str]:
    pages = []
    with closing(pdfium.PdfDocument(exported.bytes)) as pdf:
        for index in range(len(pdf)):
            with closing(pdf[index]) as page, closing(page.get_textpage()) as text:
                pages.append(text.get_text_range())
    return pages


def test_known_text_metadata_and_warning(deck: Presentation, pdfium: Any, tmp_path: Path) -> None:
    exported = deck.export_pdf(slides=[1], include_hidden=True, title="Review", author="Ada")
    assert isinstance(exported, PdfExport)
    assert exported.bytes.startswith(b"%PDF-")
    assert b"/FontFile" in exported.bytes
    assert "Zebraquill" in _text(pdfium, exported)[0]
    with closing(pdfium.PdfDocument(exported.bytes)) as pdf:
        assert pdf.get_metadata_dict()["Title"] == "Review"
        assert pdf.get_metadata_dict()["Author"] == "Ada"
    assert all(isinstance(item, PdfWarning) for item in exported.warnings)
    missing = next(item for item in exported.warnings if item.kind == "destination_missing")
    assert (missing.page, missing.name) == (1, "next")
    assert "destination_missing" in repr(missing)
    path = tmp_path / "deck.pdf"
    exported.write(path)
    assert path.read_bytes() == exported.bytes
    assert len(exported) == len(exported.bytes)


def test_selection_after_move(deck: Presentation, pdfium: Any) -> None:
    deck.move_slide(1, 0)
    deck.add_text_box(
        1, x=100000, y=100000, width=4000000, height=800000,
        text="Quokka", font_family="PDF Test", font_size=20,
    )
    visible = _text(pdfium, deck.export_pdf())
    assert len(visible) == 2
    assert "Quokka" in visible[0]
    assert all("Zebraquill" not in text for text in visible)
    selected = deck.export_pdf(slides=(1, 0, 1), include_hidden=True)
    pages = _text(pdfium, selected)
    assert len(pages) == 2
    assert "Zebraquill" in pages[0] and "Quokka" in pages[1]
    assert not any(w.kind == "destination_missing" for w in selected.warnings)
    with pytest.raises(ExportError, match="no visible slides"):
        deck.export_pdf(slides=[0])


def test_bundled_fonts_and_picture(sample_bytes: bytes) -> None:
    exported = Presentation.open(sample_bytes).export_pdf(slides=[0])
    assert b"/FontFile" in exported.bytes
    assert b"/Subtype /Image" in exported.bytes


def test_unsaved_picture(deck: Presentation) -> None:
    deck.add_picture(
        1, deck.media_bytes("ppt/media/betteroffice-mark.png"), content_type="image/png",
        x=100000, y=100000, width=400000, height=400000,
    )
    exported = deck.export_pdf(slides=[1], include_hidden=True)
    assert b"/Subtype /Image" in exported.bytes
    assert not any(w.kind == "image_undecodable" for w in exported.warnings)


@pytest.mark.without_font_packs
def test_requires_fonts_like_png(sample_bytes: bytes, font_bytes: bytes) -> None:
    deck = Presentation.open(sample_bytes)
    with pytest.raises(RenderError, match="font"):
        deck.export_pdf(slides=[0])
    deck.register_font("Arial", font_bytes)
    assert b"/FontFile" in deck.export_pdf(slides=[0]).bytes


@pytest.mark.parametrize("slides", [[True], [-1], ["0"], [1.5], [2**32]])
def test_bad_indexes(deck: Presentation, slides: list[Any]) -> None:
    with pytest.raises(ValueError):
        deck.export_pdf(slides=slides)


@pytest.mark.parametrize("slides", [[], [1], [0, 3]])
def test_refused_selection(deck: Presentation, slides: list[int]) -> None:
    with pytest.raises(ExportError) as raised:
        deck.export_pdf(slides=slides)
    assert raised.value.failure["code"] == "invalid-options"


@pytest.mark.parametrize("options", [{"include_hidden": 1}, {"title": 1}, {"max_bytes": "64"}])
def test_bad_options(deck: Presentation, options: dict[str, Any]) -> None:
    with pytest.raises(TypeError):
        deck.export_pdf(**options)


@pytest.mark.parametrize("inner", [False, True])
def test_pdf_argument_types_and_limits(deck: Presentation, inner: bool) -> None:
    class IndexOnly:
        def __index__(self) -> int:
            return 10000000

    export: Any = deck._inner.export_pdf if inner else deck.export_pdf
    for slides in ("", "0", b"\x00", bytearray(b"\x00")):
        with pytest.raises(TypeError, match="slides"):
            export(slides=slides)
    for limit in (True, False, 1.5, "64", IndexOnly()):
        with pytest.raises(TypeError, match="max_bytes"):
            export(max_bytes=limit)
    for limit in (-1, 2**64):
        with pytest.raises(ValueError, match="max_bytes"):
            export(max_bytes=limit)
    assert export(slides=[0], max_bytes=2**64 - 1).bytes.startswith(b"%PDF-")


def test_byte_limit(deck: Presentation) -> None:
    with pytest.raises(RenderError):
        deck.export_pdf(slides=[0], max_bytes=64)
    assert deck.export_pdf(slides=[0], max_bytes=10_000_000).bytes.startswith(b"%PDF-")


def test_warning_kinds_match_rust() -> None:
    rust = (ROOT / "crates/pptx-render/src/pdf.rs").read_text(encoding="utf-8")
    names = rust.split("fn pdf_warning_kind_name(", 1)[1].split("\n}", 1)[0]
    stub = (ROOT / "bindings/python-pptx/python/betteroffice_pptx/_betteroffice_pptx.pyi").read_text()
    warning = stub.split("class PdfWarning:", 1)[1].split("@final", 1)[0]
    assert re.findall(r'=>\s*"([^"]+)"', names) == re.findall(r'"([^"]+)"', warning)
