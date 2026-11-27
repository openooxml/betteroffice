from io import BytesIO
from os import environ
from queue import SimpleQueue
from threading import Thread
from zipfile import ZipFile

import pytest

from betteroffice_docx import Document, ParseError
from conftest import PARTS, W, W14, _package


def _nested(shape: str, depth: int) -> bytes:
    body = '<w:p w14:paraId="10000002"><w:r><w:t>Hello</w:t></w:r></w:p>'
    for level in reversed(range(depth)):
        wrapper = ("sdt", "tbl", "txbx")[level % 3] if shape == "mix" else shape
        if wrapper == "sdt":
            body = (
                '<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>'
                f'<w:sdtContent>{body}</w:sdtContent></w:sdt>'
            )
        elif wrapper == "tbl":
            body = (
                '<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>'
                f'<w:tr><w:tc>{body}<w:p/></w:tc></w:tr></w:tbl>'
            )
        else:
            body = (
                '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>'
                f'<wp:docPr id="{level + 1}" name="Text Box"/><a:graphic>'
                '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
                '<wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx>'
                f'<w:txbxContent>{body}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>'
                '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
            )
    return _package({
        **PARTS,
        "word/document.xml": (
            f'<w:document xmlns:w="{W}" xmlns:w14="{W14}" '
            'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            '<w:body><w:p w14:paraId="10000001"><w:r><w:t>Top</w:t></w:r></w:p>'
            f'{body}<w:sectPr/></w:body></w:document>'
        ),
    })


@pytest.mark.parametrize("shape", ["sdt", "tbl", "txbx", "mix"])
def test_deep_nesting_on_a_default_thread(shape, layout_input):
    bound = int(environ.get("BETTEROFFICE_DOCX_TEST_NESTING_DEPTH", "64"))
    failures = SimpleQueue()

    def check():
        try:
            with pytest.raises(ParseError) as error:
                Document.open(_nested(shape, bound + 1))
            assert error.value.code == "nestingDepth"
            assert "resource limit nestingDepth exceeded in word/document.xml" in str(error.value)
            assert "Top" in Document.open(_nested(shape, 1)).text

            for depth in sorted({26, 27, 31, 64, bound}):
                document = Document.open(_nested(shape, depth))
                assert document.layout(layout_input).pages > 0
                document.render_png({"page": 0})
                document.replace_text("10000001", "Edited Top")
                document.replace_text("10000002", "Edited Hello")
                saved = document.save()
                reopened = Document.open(saved)
                assert reopened.paragraph("10000001").text == "Edited Top"
                with ZipFile(BytesIO(saved)) as package:
                    assert b">Edited Hello</w:t>" in package.read("word/document.xml")
        except BaseException as error:
            failures.put(error)

    thread = Thread(target=check)
    thread.start()
    thread.join()
    if not failures.empty():
        raise failures.get()
