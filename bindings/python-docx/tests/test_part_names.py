import io
import zipfile

from betteroffice_docx import Document
from conftest import PARTS, R, W, _package

STYLES = f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>'
TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"


def _with_styles(name: str) -> bytes:
    return _package({
        **PARTS,
        "[Content_Types].xml": PARTS["[Content_Types].xml"].replace("</Types>", f'<Override PartName="/word/{name}" ContentType="{TYPE}"/></Types>'),
        "word/_rels/document.xml.rels": PARTS["word/_rels/document.xml.rels"].replace("</Rel", f'<Relationship Id="rIdStyles" Type="{R}/styles" Target="{name}"/></Rel'),
        f"word/{name}": STYLES,
    })


def test_a_document_reads_and_saves_alike_whatever_its_styles_part_is_named() -> None:
    seen = []
    for name in ("styles.xml", "styles2.xml"):
        document = Document.open(_with_styles(name))
        markdown = document.export_markdown(revision_view="accepted")
        document.replace_text("11111111", "Other title")
        with zipfile.ZipFile(io.BytesIO(document.save())) as saved:
            seen.append((str(markdown), {part: saved.read(part) for part in saved.namelist()}))
    assert seen[1] == seen[0]
    assert seen[0][1]["word/styles.xml"] == STYLES.encode()
