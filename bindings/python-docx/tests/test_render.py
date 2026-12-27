import json
import math
import struct
import sys
import warnings
import zlib
from collections import UserDict
from pathlib import Path
from types import MappingProxyType
from typing import Any

import pytest

from betteroffice_docx import (
    MAX_PIXMAP_DIM,
    MAX_PIXMAP_PIXELS,
    DisplayList,
    Document,
    RenderError,
)
from conftest import PARTS, R, W, _package

PNG_MAGIC = b"\x89PNG\r\n\x1a\n"
LAYOUT_TESTS = Path(__file__).resolve().parents[3] / "crates" / "docx-layout" / "tests"
FONT_FIXTURES = Path(__file__).resolve().parents[3] / "crates/betteroffice-fonts/tests/fixtures"


def test_missing_paragraph_defaults_render_like_word_spacing(font_bytes: bytes) -> None:
    cases = json.loads(
        (LAYOUT_TESTS.parents[1] / "docx-edit/tests/fixtures/paragraph-defaults/cases.json")
        .read_text(encoding="utf-8")
    )

    def open_document(defaults: str) -> Document:
        parts = PARTS.copy()
        paragraph = (
            '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr>'
            '<w:t>Body</w:t></w:r></w:p>'
        )
        parts["word/document.xml"] = (
            f'<w:document xmlns:w="{W}"><w:body>{paragraph * 35}</w:body></w:document>'
        )
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
            "</Types>",
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.wordprocessingml.styles+xml"/></Types>',
        )
        parts["word/_rels/document.xml.rels"] = parts["word/_rels/document.xml.rels"].replace(
            "</Relationships>",
            f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/></Relationships>',
        )
        parts["word/styles.xml"] = (
            f'<w:styles xmlns:w="{W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
            f'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">{defaults}</w:styles>'
        )
        document = Document.open(_package(parts))
        document.register_font("Calibri", font_bytes)
        return document

    for case in cases:
        document = open_document(case["xml"])
        first = document.render_png({"page": 0}).bytes
        assert first.startswith(PNG_MAGIC)
        if case["after"] in (None, 0):
            with pytest.raises(RenderError):
                document.render_png({"page": 1})
            continue
        assert document.render_png({"page": 1}).bytes.startswith(PNG_MAGIC)
        runs = "<w:rPrDefault><w:rPr><w:sz w:val='22'/></w:rPr></w:rPrDefault>" if (
            "rPrDefault" in case["xml"]
        ) else ""
        reference = (
            f'<w:docDefaults>{runs}<w:pPrDefault><w:pPr><w:spacing w:after="160" '
            'w:line="278" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
        )
        assert first == open_document(reference).render_png({"page": 0}).bytes


def _page(width: int, height: int) -> DisplayList:
    return DisplayList.from_json(
        json.dumps(
            {"pages": [{"pageIndex": 0, "width": width, "height": height, "primitives": []}]}
        )
    )


def test_layout_paginates_a_measured_envelope(
    minimal_bytes: bytes, layout_input: "dict[str, Any]"
) -> None:
    document = Document.open(minimal_bytes)
    layout = document.layout(layout_input)

    assert layout.pages == 1
    assert len(layout) == 1
    assert layout.to_dict()["pageSize"] == {"w": 816.0, "h": 1056.0}
    assert layout.to_dict()["pages"][0]["fragments"]

    display_list = layout.display_list
    assert len(display_list) == 1
    assert display_list.primitives > 0
    page = display_list.to_dict()["pages"][0]
    assert {primitive["kind"] for primitive in page["primitives"]} == {"glyphRun"}


@pytest.mark.without_font_packs
def test_layout_without_font_packs_emits_unshaped_text(
    minimal_bytes: bytes, layout_input: "dict[str, Any]"
) -> None:
    page = Document.open(minimal_bytes).layout(layout_input).display_list.to_dict()["pages"][0]
    assert {primitive["kind"] for primitive in page["primitives"]} == {"text"}


def test_layout_takes_the_envelope_as_json_too(
    minimal_bytes: bytes, layout_input: "dict[str, Any]"
) -> None:
    document = Document.open(minimal_bytes)

    from_text = document.layout(json.dumps(layout_input))
    from_dict = document.layout(layout_input)
    assert from_text.json == from_dict.json
    assert from_text.display_list.json == from_dict.display_list.json


@pytest.mark.parametrize("mapping_type", [UserDict, MappingProxyType])
def test_layout_accepts_non_dict_mappings(
    minimal_bytes: bytes,
    layout_input: "dict[str, Any]",
    mapping_type: Any,
) -> None:
    document = Document.open(minimal_bytes)

    from_mapping = document.layout(mapping_type(layout_input))
    from_dict = document.layout(layout_input)
    assert from_mapping.json == from_dict.json
    assert from_mapping.display_list.json == from_dict.display_list.json


def test_layout_rejects_an_envelope_it_cannot_read(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)

    with pytest.raises(ValueError):
        document.layout({"measured": "not a list"})
    with pytest.raises(ValueError):
        document.layout("{")


def test_a_display_list_survives_a_json_round_trip(
    minimal_bytes: bytes, layout_input: "dict[str, Any]"
) -> None:
    original = Document.open(minimal_bytes).layout(layout_input).display_list
    adopted = DisplayList.from_json(original.json)

    assert adopted.to_dict() == original.to_dict()
    assert (len(adopted), adopted.primitives) == (len(original), original.primitives)

    with pytest.raises(ValueError):
        DisplayList.from_json('{"pages": 3}')


def test_rendering_uses_the_bundled_fonts_without_registration(
    minimal_bytes: bytes, layout_input: "dict[str, Any]"
) -> None:
    document = Document.open(minimal_bytes)
    png = document.render_display_list_png(document.layout(layout_input).display_list, 0)

    assert png.bytes[:8] == PNG_MAGIC
    assert len(png) == len(png.bytes) > 1000


def test_arabic_in_arial_uses_naskh_glyphs(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)

    def glyphs(family: str) -> list[int]:
        envelope = {
            "measured": [{
                "block": {"kind": "paragraph", "id": 1, "pmStart": 0, "pmEnd": 7, "runs": [{
                    "kind": "text", "text": "مرحبا", "pmStart": 1, "pmEnd": 6,
                    "fontFamily": family, "fontSize": 12,
                }]},
                "measure": {"kind": "paragraph", "lines": [], "totalHeight": 0},
            }],
            "options": {"pageSize": {"w": 816, "h": 1056},
                        "margins": {"top": 96, "right": 96, "bottom": 96, "left": 96}},
        }
        page = document.layout(envelope).display_list.to_dict()["pages"][0]
        return [glyph["id"] for item in page["primitives"] if item["kind"] == "glyphRun"
                for glyph in item["glyphs"]]

    naskh = glyphs("Noto Naskh Arabic")
    assert naskh
    assert glyphs("Arial") == naskh


@pytest.mark.without_font_packs
def test_rendering_text_needs_the_family_registered(
    minimal_bytes: bytes, layout_input: "dict[str, Any]", font_bytes: bytes
) -> None:
    document = Document.open(minimal_bytes)
    display_list = document.layout(layout_input).display_list

    with pytest.raises(RenderError) as raised:
        document.render_display_list_png(display_list, 0)
    assert "font chain" in str(raised.value)

    assert document.register_font("Calibri", font_bytes) == 0
    png = document.render_display_list_png(display_list, 0)

    assert png.bytes[:8] == PNG_MAGIC
    assert len(png) == len(png.bytes) > 1000
    assert png.skipped_images == 0


@pytest.mark.without_font_packs
def test_render_png_needs_the_family_registered(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)
    with pytest.raises(RenderError, match="missing font chain"):
        document.render_png({"page": 0})


def test_read_pages_follows_rendered_sections_and_edits(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)
    first = document.read_pages(limit=1)
    assert (first.page_count, len(first)) == (2, 1)
    (heading,) = first
    assert (heading.index, heading.text, heading.header) == (0, "Hello DOCX", "Native header")
    (paragraph,) = heading.paragraphs
    assert (paragraph.id, paragraph.text, paragraph.outline_level) == ("11111111", "Hello DOCX", 0)

    (second,) = document.read_pages(1).pages
    assert second.index == 1
    assert second.text.split("\n") == ["Cell text\tRight", "Plain and italic", "Second section"]
    assert [paragraph.in_table for paragraph in second.paragraphs] == [True, True, False, False]
    (table,) = second.tables
    assert [[cell.text for cell in row.cells] for row in table.rows] == [["Cell text", "Right"]]
    assert document.render_png({"page": second.index}).bytes.startswith(PNG_MAGIC)

    document.replace_text("11111111", "Updated")
    edited = [page.text for page in document.read_pages()]
    assert edited[0] == "Updated"
    assert edited == [page.text for page in Document.open(document.save()).read_pages()]


def test_read_pages_honours_its_window(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)
    whole = document.read_pages()
    assert [page.index for page in whole] == [0, 1]
    assert whole[-1].text == whole.pages[1].text
    assert [page.index for page in whole[1:]] == [1]
    assert [page.index for page in whole.pages] == [0, 1]
    assert repr(whole[0]) == 'Page(index=0, text="Hello DOCX")'
    for index in (2, -3, 1 << 128):
        with pytest.raises(IndexError):
            whole[index]
    for start, limit in ((2, None), (2, 1), (0, 0), (sys.maxsize, sys.maxsize)):
        past = document.read_pages(start, limit)
        assert (past.page_count, past.pages) == (2, [])
    for start, limit in (
        (-1, None),
        (True, None),
        (1.5, None),
        ("0", None),
        (0, -1),
        (0, True),
        (0, 1.5),
    ):
        with pytest.raises(ValueError):
            document.read_pages(start, limit)  # type: ignore[arg-type]


def test_read_pages_warns_once_about_missing_fonts(font_bytes: bytes) -> None:
    parts = PARTS.copy()
    runs = "".join(
        f'<w:r><w:rPr>{style}<w:rFonts w:ascii="{family}" w:hAnsi="{family}"/></w:rPr>'
        "<w:t>Text</w:t></w:r>"
        for family in (
            "Calibri",
            "Imaginary One",
            "Symbolic Serif",
            "Webdings",
            "OpenSymbol",
            "Segoe UI Symbol",
            "Cambria Math",
        )
        for style in ("", "<w:b/>")
    )
    parts["word/document.xml"] = parts["word/document.xml"].replace(
        "<w:t>Second section</w:t></w:r>", f"<w:t>Second section</w:t></w:r>{runs}"
    )
    document = Document.open(_package(parts))
    with pytest.warns(RuntimeWarning) as caught:
        document.read_pages()
    (warning,) = caught
    assert warning.filename == __file__
    assert str(warning.message).startswith("missing fonts: Imaginary One, Symbolic Serif; ")

    for family in ("Imaginary One", "Symbolic Serif"):
        document.register_font(family, font_bytes)
        document.register_font(family, font_bytes, bold=True)
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        document.read_pages()


def test_read_pages_reads_a_field_inside_a_tracked_insertion() -> None:
    def character(kind: str) -> str:
        return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'

    field = (
        f'{character("begin")}<w:r><w:instrText xml:space="preserve"> REF a </w:instrText></w:r>'
        f'{character("separate")}<w:r><w:t>Chapter</w:t></w:r>{character("end")}'
    )
    document = (
        f'<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t xml:space="preserve">See </w:t></w:r>'
        f'<w:ins w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">{field}</w:ins></w:p>'
        "<w:sectPr/></w:body></w:document>"
    )
    (page,) = Document.open(_package({**PARTS, "word/document.xml": document})).read_pages()
    assert page.text == "See Chapter"


def test_read_pages_reads_chart_values_as_numbers(minimal_bytes: bytes) -> None:
    def cache(tag: str, points: "list[str | None]", code: str = "") -> str:
        kind = "num" if code else "str"
        body = "".join(
            f'<c:pt idx="{index}"><c:v>{point}</c:v></c:pt>'
            for index, point in enumerate(points)
            if point is not None
        )
        return (
            f"<c:{tag}><c:{kind}Ref><c:{kind}Cache>{code}"
            f'<c:ptCount val="{len(points)}"/>{body}</c:{kind}Cache></c:{kind}Ref></c:{tag}>'
        )

    parts = PARTS.copy()
    chart = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    parts["word/charts/chart1.xml"] = (
        f'<c:chartSpace xmlns:c="{chart}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>'
        '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Share</c:v></c:tx>'
        + cache("cat", ["Q1", "Q2", "Q3"])
        + cache("val", ["0.5", None, "0.25"], "<c:formatCode>0%</c:formatCode>")
        + '</c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>'
    )
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        "</Types>",
        '<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.'
        'openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
    )
    parts["word/_rels/document.xml.rels"] = parts["word/_rels/document.xml.rels"].replace(
        "</Relationships>",
        f'<Relationship Id="rIdChart" Type="{R}/chart" Target="charts/chart1.xml"/></Relationships>',
    )
    drawing = (
        '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/'
        'wordprocessingDrawing"><wp:extent cx="2743200" cy="1828800"/>'
        '<wp:docPr id="1" name="Chart 1" descr="Share by quarter"/>'
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:graphicData uri="{chart}"><c:chart xmlns:c="{chart}" r:id="rIdChart"/></a:graphicData>'
        "</a:graphic></wp:inline></w:drawing></w:r>"
    )
    parts["word/document.xml"] = parts["word/document.xml"].replace(
        "<w:t>Second section</w:t></w:r>", f"<w:t>Second section</w:t></w:r>{drawing}"
    )
    page = Document.open(_package(parts)).read_pages(1)[0]
    assert page.images == []
    (found,) = page.charts
    assert (found.chart_type, found.alt_text) == ("column", "Share by quarter")
    assert found.categories == ["Q1", "Q2", "Q3"]
    (series,) = found.series
    assert (series.name, series.values, series.number_format) == ("Share", [0.5, None, 0.25], "0%")
    assert (found.omitted_series, found.omitted_points) == (0, 0)


def test_a_rendered_page_can_be_written(
    minimal_bytes: bytes,
    layout_input: "dict[str, Any]",
    font_bytes: bytes,
    tmp_path: Path,
) -> None:
    document = Document.open(minimal_bytes)
    document.register_font("Calibri", font_bytes)
    png = document.render_display_list_png(document.layout(layout_input).display_list)

    target = tmp_path / "page-0.png"
    png.write(target)
    assert target.read_bytes() == png.bytes


def test_rendering_refuses_a_missing_page_and_an_oversized_one(
    minimal_bytes: bytes,
) -> None:
    document = Document.open(minimal_bytes)

    with pytest.raises(RenderError) as missing:
        document.render_display_list_png(_page(64, 32), 4)
    assert "out of range" in str(missing.value)

    with pytest.raises(RenderError) as oversized:
        document.render_display_list_png(_page(MAX_PIXMAP_DIM + 1, 4), 0)
    assert str(MAX_PIXMAP_DIM) in str(oversized.value)


@pytest.mark.parametrize("page", [-1, 1 << 128, "first"])
def test_rendering_rejects_invalid_page_indices(
    minimal_bytes: bytes, page: Any
) -> None:
    document = Document.open(minimal_bytes)

    with pytest.raises(IndexError) as invalid:
        document.render_display_list_png(_page(64, 32), page)
    assert "page index" in str(invalid.value)


def test_rendering_refuses_a_page_over_the_area_budget(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)
    width = math.isqrt(MAX_PIXMAP_PIXELS)
    height = MAX_PIXMAP_PIXELS // width + 1
    assert max(width, height) <= MAX_PIXMAP_DIM

    with pytest.raises(RenderError) as oversized:
        document.render_display_list_png(_page(width, height), 0)
    assert f"{MAX_PIXMAP_PIXELS}-pixel allocation cap" in str(oversized.value)


def test_concurrent_renders_are_consistent(minimal_bytes: bytes) -> None:
    from concurrent.futures import ThreadPoolExecutor

    document = Document.open(minimal_bytes)
    display_list = _page(64, 32)
    with ThreadPoolExecutor(max_workers=4) as pool:
        results = list(pool.map(lambda _: document.render_display_list_png(display_list), range(8)))

    reference = results[0]
    assert all(png.bytes == reference.bytes for png in results)
    assert all(png.skipped_images == reference.skipped_images for png in results)


def test_a_registered_image_resolves_per_part(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)
    red = _solid_png()

    document.register_image("rId9", red)
    document.register_image("rId9", red, scope="header_footer", part="rId7")
    document.register_image("rId9", red, scope="footnotes")

    with pytest.raises(ValueError):
        document.register_image("rId9", red, scope="header_footer")
    with pytest.raises(ValueError):
        document.register_image("rId9", red, scope="elsewhere")
    with pytest.raises(ValueError):
        document.register_image("", red)


def test_an_unresolved_image_is_skipped_rather_than_failing_the_page(
    minimal_bytes: bytes,
) -> None:
    document = Document.open(minimal_bytes)
    display_list = DisplayList.from_json(
        json.dumps(
            {
                "pages": [
                    {
                        "pageIndex": 0,
                        "width": 64,
                        "height": 32,
                        "primitives": [
                            {"kind": "image", "relId": "rId9", "x": 0, "y": 0, "w": 16, "h": 16}
                        ],
                    }
                ]
            }
        )
    )

    assert document.render_display_list_png(display_list, 0).skipped_images == 1

    document.register_image("rId9", _solid_png())
    assert document.render_display_list_png(display_list, 0).skipped_images == 0


def test_registering_a_font_validates_its_bytes(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)

    with pytest.raises(ValueError):
        document.register_font("   ", b"")
    with pytest.raises(ValueError):
        document.register_font("Calibri", b"not a font")


@pytest.mark.without_font_packs
def test_registering_woff2_renders_like_the_ttf(minimal_bytes: bytes) -> None:
    display_list = DisplayList.from_json(json.dumps({
        "pages": [{"pageIndex": 0, "width": 160, "height": 60, "primitives": [{
            "kind": "text", "text": "ABC CBA", "x": 5, "baselineY": 30, "width": 100,
            "font": "24px Calibri", "color": "#000000",
        }]}],
    }))

    def render(suffix: str) -> bytes:
        document = Document.open(minimal_bytes)
        document.register_font("Calibri", (FONT_FIXTURES / f"Synthetic-Regular.{suffix}").read_bytes())
        return document.render_display_list_png(display_list).bytes

    reference = render("ttf")
    assert any(min(pixel) < 200 for pixel in _png_rgb_pixels(reference))
    assert render("woff2") == reference


def test_registering_truncated_woff2_raises_the_sfnt_error(minimal_bytes: bytes) -> None:
    document = Document.open(minimal_bytes)
    corrupt = (FONT_FIXTURES / "Synthetic-Regular.woff2").read_bytes()[:64]
    with pytest.raises(ValueError, match="^font parse error: Invalid sfnt version 0x774F4632$"):
        document.register_font("Calibri", corrupt)


def _solid_png() -> bytes:
    """A 4x4 opaque red PNG."""
    return bytes.fromhex(
        "89504e470d0a1a0a0000000d49484452"
        "00000004000000040802000000269309"
        "29000000104944415478da63f8cfc000"
        "470cc47100ae930ff1385e8c11000000"
        "0049454e44ae426082"
    )


def test_page_targets_scale_and_validate_indexes(minimal_bytes, font_bytes):
    document = Document.open(minimal_bytes)
    document.register_font("Calibri", font_bytes)
    first = document.render_png({"page": 0})
    second = document.render_png({"page": 0}, scale=2.0)
    def size(png):
        return tuple(int.from_bytes(png.bytes[i:i + 4], "big") for i in (16, 20))

    assert size(second) == tuple(value * 2 for value in size(first))
    assert isinstance(first.bytes, bytes)
    with pytest.raises(RenderError):
        document.render_png({"page": 999})
    with pytest.raises(RenderError):
        document.render_png({"page": 0}, scale=0.0)


@pytest.mark.parametrize("target", [None, 0, {}, {"page": -1}, {"page": True}, {"page": "0"}, {"slide": 0}, {"page": 0, "extra": 1}])
def test_rejects_invalid_page_targets(minimal_bytes, target):
    with pytest.raises(ValueError):
        Document.open(minimal_bytes).render_png(target)


def _png_rgb_pixels(png: bytes) -> list[tuple[int, int, int]]:
    width, height, depth, color, compression, filtering, interlace = struct.unpack(
        ">IIBBBBB", png[16:29]
    )
    assert depth == 8 and color in (2, 6)
    assert (compression, filtering, interlace) == (0, 0, 0)
    channels = 4 if color == 6 else 3
    compressed = bytearray()
    offset = 8
    while offset < len(png):
        length = struct.unpack(">I", png[offset:offset + 4])[0]
        if png[offset + 4:offset + 8] == b"IDAT":
            compressed.extend(png[offset + 8:offset + 8 + length])
        offset += length + 12
    data = zlib.decompress(compressed)
    stride = width * channels
    assert len(data) == (stride + 1) * height
    previous = bytearray(stride)
    pixels = []
    for y in range(height):
        start = y * (stride + 1)
        filter_type = data[start]
        assert 0 <= filter_type <= 4
        row = bytearray(data[start + 1:start + 1 + stride])
        for x in range(stride):
            left = row[x - channels] if x >= channels else 0
            above = previous[x]
            upper_left = previous[x - channels] if x >= channels else 0
            prediction = left + above - upper_left
            paeth = min((left, above, upper_left), key=lambda value: abs(prediction - value))
            predictor = (0, left, above, (left + above) // 2, paeth)[filter_type]
            row[x] = (row[x] + predictor) & 255
        pixels.extend(tuple(row[x:x + 3]) for x in range(0, stride, channels))
        previous = row
    return pixels


def test_png_uses_the_document_theme_accent(font_bytes: bytes) -> None:
    fixture = (
        Path(__file__).resolve().parents[3]
        / "crates/docx-edit/tests/fixtures/layout-request/theme-accent.docx"
    )
    document = Document.open(fixture.read_bytes())
    document.register_font("Calibri", font_bytes)
    document.register_font("Calibri", font_bytes, bold=True)
    pixels = _png_rgb_pixels(document.render_png({"page": 0}).bytes)
    assert any(r >= 243 and g <= 12 and b <= 12 for r, g, b in pixels)
    assert not any(
        abs(r - 0x44) <= 12 and abs(g - 0x72) <= 12 and abs(b - 0xC4) <= 12
        for r, g, b in pixels
    )


def _with_table_row_grid(envelope: "dict[str, Any]", value: Any) -> "dict[str, Any]":
    envelope = json.loads(json.dumps(envelope))
    rows = [
        row
        for item in envelope["measured"]
        if item["block"]["kind"] == "table"
        for row in item["block"]["rows"]
    ]
    assert rows
    for row in rows:
        row["gridBefore"] = value
        row["gridAfter"] = value
    return envelope


def test_layout_reads_whole_number_floats_from_a_parsed_model(minimal_bytes: bytes) -> None:
    fixture = LAYOUT_TESTS / "fixtures" / "table-splits-with-repeated-header.input.json"
    envelope = json.loads(fixture.read_text())
    document = Document.open(minimal_bytes)

    as_integer = document.layout(_with_table_row_grid(envelope, 0))
    as_float = document.layout(_with_table_row_grid(envelope, 0.0))
    assert as_float.json == as_integer.json

    with pytest.raises(ValueError, match="gridBefore must be a nonnegative integer, got 0.5"):
        document.layout(_with_table_row_grid(envelope, 0.5))


def test_a_layout_hands_out_one_display_list(
    minimal_bytes: bytes, layout_input: "dict[str, Any]"
) -> None:
    layout = Document.open(minimal_bytes).layout(layout_input)

    first = layout.display_list
    assert layout.display_list is first
    del layout
    assert len(first) == 1


def _layout_envelopes(layout_input: "dict[str, Any]") -> "list[dict[str, Any]]":
    table = LAYOUT_TESTS / "fixtures" / "table-splits-with-repeated-header.input.json"
    return [layout_input, json.loads(table.read_text())]


def test_every_display_list_reader_agrees_on_a_layout(
    minimal_bytes: bytes,
    layout_input: "dict[str, Any]",
    tmp_path: Path,
) -> None:
    document = Document.open(minimal_bytes)
    for index, envelope in enumerate(_layout_envelopes(layout_input)):
        display_list = document.layout(envelope).display_list
        text = display_list.json

        assert display_list.json == text
        assert document.layout(envelope).display_list.json == text
        assert DisplayList.from_json(text).json == text
        assert display_list.to_dict() == json.loads(text)

        target = tmp_path / f"display-list-{index}.json"
        display_list.write(target)
        assert target.read_bytes() == text.encode()

        pages = json.loads(text)["pages"]
        primitives = sum(len(page["primitives"]) for page in pages)
        assert len(display_list) == len(pages) > 0
        assert display_list.primitives == primitives > 0
        assert repr(display_list) == f"DisplayList(pages={len(pages)}, primitives={primitives})"

        png = document.render_display_list_png(display_list, len(pages) - 1)
        assert png.bytes[:8] == PNG_MAGIC


def test_a_display_list_keeps_its_json_for_every_reader(
    minimal_bytes: bytes,
    layout_input: "dict[str, Any]",
    tmp_path: Path,
) -> None:
    overflow = LAYOUT_TESTS / "fixtures" / "multi-page-paragraph-overflow.input.json"
    envelopes = [*_layout_envelopes(layout_input), json.loads(overflow.read_text())]
    document = Document.open(minimal_bytes)
    for index, envelope in enumerate(envelopes):
        layout = document.layout(envelope)
        display_list = layout.display_list
        text = display_list.json

        assert display_list.json == text
        assert display_list.json is text
        assert layout.display_list.json is text
        assert display_list.to_dict() == json.loads(display_list.json)

        target = tmp_path / f"kept-display-list-{index}.json"
        display_list.write(target)
        assert target.read_bytes() == display_list.json.encode()
        assert display_list.json is text


def _mark_kinds(display_list: DisplayList) -> "list[str]":
    return [
        primitive["kind"]
        for page in display_list.to_dict()["pages"]
        for primitive in page["primitives"]
        if primitive["kind"] in ("text", "glyphRun")
        and (primitive.get("structuralRevision") or {}).get("scope") == "pmark"
    ]


@pytest.mark.parametrize(("default_family", "expected"), [(None, "glyphRun"), ("Arial", "text")])
def test_a_tracked_paragraph_mark_keeps_its_kind_once_its_page_is_rendered(
    minimal_bytes: bytes,
    layout_input: "dict[str, Any]",
    default_family: "str | None",
    expected: str,
) -> None:
    envelope = json.loads(json.dumps(layout_input))
    revision = {"revisionId": 1, "author": "Ada", "date": "2026-01-01T00:00:00Z"}
    envelope["measured"][0]["block"]["attrs"]["pPrIns"] = revision
    if default_family is not None:
        for measured in envelope["measured"]:
            measured["block"]["attrs"]["defaultFontFamily"] = default_family
            for run in measured["block"]["runs"]:
                run["fontFamily"] = default_family
    document = Document.open(minimal_bytes)
    first = document.layout(envelope).display_list
    document.render_display_list_png(first, 0)
    second = document.layout(envelope).display_list

    assert (_mark_kinds(first), _mark_kinds(second)) == ([expected], [expected])
