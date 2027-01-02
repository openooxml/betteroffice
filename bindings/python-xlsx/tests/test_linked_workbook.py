import io
import re
import zipfile

import betteroffice_xlsx as bo

WRONG = '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Wrong" sheetId="1" r:id="rId1"/></sheets></workbook>'


def _linked_elsewhere(data: bytes) -> bytes:
    """`data` with its workbook in xl/workbook2.xml, and in xl/workbook.xml one that nothing links."""
    with zipfile.ZipFile(io.BytesIO(data)) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    types = parts["[Content_Types].xml"].decode()
    own = re.search(r'<Override[^>]*PartName="/xl/workbook\.xml"[^>]*/>', types).group(0)
    parts["xl/workbook2.xml"] = parts["xl/workbook.xml"]
    parts["xl/_rels/workbook2.xml.rels"] = parts["xl/_rels/workbook.xml.rels"]
    parts["xl/workbook.xml"] = WRONG.encode()
    parts["[Content_Types].xml"] = types.replace(own, own.replace("workbook.xml", "workbook2.xml") + own).encode()
    parts["_rels/.rels"] = parts["_rels/.rels"].replace(b"xl/workbook.xml", b"xl/workbook2.xml")
    target = io.BytesIO()
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as package:
        for name, content in parts.items():
            package.writestr(name, content)
    return target.getvalue()


def test_the_linked_workbook_opens_whatever_its_name(sample_bytes):
    source = _linked_elsewhere(sample_bytes)
    workbook = bo.Workbook.open(source)
    assert workbook.save() == source
    assert workbook.sheet_names == ["Budget", "Summary", "Styled"]
    workbook["Budget"]["J40"] = "typed"
    saved = workbook.save()
    reopened = bo.Workbook.open(saved)
    assert reopened.sheet_names == ["Budget", "Summary", "Styled"]
    assert reopened["Budget"]["J40"] == "typed"
    with zipfile.ZipFile(io.BytesIO(saved)) as package:
        assert [name for name in package.namelist() if package.read(name) == WRONG.encode()] == ["xl/workbook2.xml"]
