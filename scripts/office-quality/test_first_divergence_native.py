import io
import json
import os
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path

from first_divergence import _first_divergence, first_divergence, status_row

BINARY = os.environ.get('DOCX_NATIVE_LINES')
FONTS = os.environ.get('DOCX_NATIVE_FONTS')
WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
CONTENT_TYPES = 'http://schemas.openxmlformats.org/package/2006/content-types'
DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006'
SECT = ('<w:pgSz w:w="8400" w:h="4600"/>'
        '<w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" '
        'w:header="0" w:footer="0" w:gutter="0"/>')

FLOAT = '''<w:r><w:drawing>
<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1"
           behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
<wp:simplePos x="0" y="0"/>
<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
<wp:extent cx="254000" cy="254000"/><wp:wrapTopAndBottom/>
<wp:docPr id="1" name="Box"/>
<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
<wps:wsp><wps:cNvSpPr/><wps:spPr>
<a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln>
</wps:spPr><wps:bodyPr/></wps:wsp>
</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'''
NUMBERING = f'''<w:numbering xmlns:w="{WORD}">
<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>
<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:suff w:val="space"/>
</w:lvl></w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>'''


def paragraph(index, *, text='Band of type', before=0, props='', prefix='', suffix=''):
    return (f'<w:p><w:pPr><w:spacing w:before="{before}" w:after="0" w:line="400" w:lineRule="exact"/>'
            f'<w:ind w:left="{index * 520}"/>{props}</w:pPr>{prefix}'
            '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'
            f'<w:sz w:val="22"/></w:rPr><w:t>{text}</w:t></w:r>{suffix}</w:p>')


def num_pr(number):
    return f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{number}"/></w:numPr>'


def table(index, height):
    margins = ''.join(f'<w:{side} w:w="0" w:type="dxa"/>' for side in ('top', 'left', 'bottom', 'right'))
    return (f'<w:tbl><w:tblPr><w:tblW w:w="7000" w:type="dxa"/>'
            f'<w:tblCellMar>{margins}</w:tblCellMar></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="7000"/></w:tblGrid>'
            f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="{height}" w:hRule="exact"/></w:trPr>'
            f'<w:tc><w:tcPr><w:tcW w:w="7000" w:type="dxa"/></w:tcPr>{paragraph(index)}</w:tc></w:tr></w:tbl>')


def document(body, *, header=None, footnotes=False):
    sections = SECT
    if header is not None:
        sections = '<w:headerReference w:type="default" r:id="header"/>' + sections
    parts = {
        'document': ('document.main', f'<w:document xmlns:w="{WORD}" xmlns:r="{OFFICE_REL}" '
                     f'xmlns:wp="{DRAWING}/wordprocessingDrawing" xmlns:a="{DRAWING}/main" '
                     'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
                     f'<w:body>{"".join(body)}<w:sectPr>{sections}</w:sectPr></w:body></w:document>'),
        'numbering': ('numbering', NUMBERING),
    }
    if header is not None:
        parts['header'] = ('header', f'<w:hdr xmlns:w="{WORD}">{header}</w:hdr>')
    if footnotes:
        note = paragraph(10, text='Note on this page', prefix='<w:r><w:footnoteRef/></w:r>')
        parts['footnotes'] = ('footnotes', f'<w:footnotes xmlns:w="{WORD}">'
                              f'<w:footnote w:id="1">{note}</w:footnote></w:footnotes>')
    root_rels = (f'<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="doc" '
                 f'Type="{OFFICE_REL}/officeDocument" Target="word/document.xml"/></Relationships>')
    overrides = ''.join(f'<Override PartName="/word/{name}.xml" '
                        f'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>'
                        for name, (kind, _) in parts.items())
    rels = ''.join(f'<Relationship Id="{name}" Type="{OFFICE_REL}/{name}" Target="{name}.xml"/>'
                   for name in parts if name != 'document')
    output = io.BytesIO()
    with zipfile.ZipFile(output, 'w', compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr('[Content_Types].xml', f'<Types xmlns="{CONTENT_TYPES}">'
                        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                        f'{overrides}</Types>')
        archive.writestr('_rels/.rels', root_rels)
        archive.writestr('word/_rels/document.xml.rels', f'<Relationships xmlns="{PACKAGE_REL}">{rels}</Relationships>')
        for name, (_, xml) in parts.items():
            archive.writestr(f'word/{name}.xml', xml)
    return output.getvalue()


def fixture_pairs():
    base = [paragraph(i % 11) for i in range(14)]
    changed = base.copy()
    changed[4] = paragraph(4, before=400)
    yield 'spacing', document(base), document(changed), 1, 1, -20, None

    with_table = base.copy()
    with_table[4], with_table[8] = table(4, 400), table(8, 400)
    changed = with_table.copy()
    changed[4] = table(4, 800)
    yield 'taller table row', document(with_table), document(changed), 2, 1, -20, None

    changed = base.copy()
    changed[8] = paragraph(8, props='<w:pageBreakBefore/>')
    yield 'page break', document(base), document(changed), 1, 10, 0, 3

    with_list = base.copy()
    with_list[8] = paragraph(8, props=num_pr(1))
    changed = with_list[:4] + [paragraph(12, props=num_pr(2))] + with_list[4:]
    yield 'list item', document(with_list), document(changed), 7, 1, -20, None

    kept = base.copy()
    kept[8] = paragraph(8, props='<w:keepLines/>')
    kept[9] = paragraph(9, props='<w:keepNext/>')
    changed = kept.copy()
    changed[8] = paragraph(8, props='<w:keepLines/><w:keepNext/>')
    yield 'keepNext chain', document(kept), document(changed), 8, 10, 0, None

    changed = base.copy()
    changed[3] = paragraph(3, suffix='<w:r><w:footnoteReference w:id="1"/></w:r>')
    yield 'footnote', document(base, footnotes=True), document(changed, footnotes=True), 1, 10, 0, None

    changed = base.copy()
    changed[4] = paragraph(4, prefix=FLOAT)
    yield 'anchored float', document(base), document(changed), 1, 1, -20, None

    header = paragraph(10, text='Page header')
    taller = paragraph(10, text='') + header
    yield 'taller header', document(base, header=header), document(base, header=taller), 1, 10, -20, None

    changed = base.copy()
    changed[7] = paragraph(7, props=f'<w:sectPr><w:type w:val="nextPage"/>{SECT}</w:sectPr>')
    yield 'section break', document(base), document(changed), 1, 10, 0, 4


@unittest.skipUnless(BINARY and FONTS, 'Set DOCX_NATIVE_LINES and DOCX_NATIVE_FONTS')
class NativeFirstDivergenceTest(unittest.TestCase):
    def probe(self, root, name, data):
        source, output = root / f'{name}.docx', root / name
        source.write_bytes(data)
        subprocess.run([BINARY, source, output, FONTS], check=True, timeout=60)
        layout = json.loads((output / 'lines.json').read_text())
        pages = [output / f'page_{index:04d}.png' for index in range(1, len(layout['pages']) + 1)]
        return pages, layout

    def test_errors_are_fixed_messages(self):
        with tempfile.TemporaryDirectory() as output:
            root = Path(output)
            source = root / 'synthetic-canary.docx'
            source.write_bytes(b'synthetic canary')
            result = subprocess.run([BINARY, source, root / 'probe', FONTS], capture_output=True,
                                    timeout=60, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertEqual((result.stdout, result.stderr), ('', 'DOCX line probe failed\n'))

    def test_native_fixtures(self):
        for name, source, reference, category, step_category, step, reverse_category in fixture_pairs():
            with self.subTest(case=name), tempfile.TemporaryDirectory() as output:
                a, a_lines = self.probe(Path(output), 'a', source)
                b, b_lines = self.probe(Path(output), 'b', reference)
                self.assertEqual(first_divergence(a, a, a_lines), status_row(0))
                row = first_divergence(b, a, a_lines)
                self.assertEqual((row['status'], row['page'], row['side'], row['category'], row['step_category']),
                                 (1, 0, 2, category, step_category))
                fine = _first_divergence(b, a, a_lines)
                self.assertTrue(abs(fine['step'] - step) <= 1, 'Unexpected offset jump')
                if reverse_category is not None:
                    reverse = first_divergence(a, b, b_lines)
                    self.assertEqual((reverse['status'], reverse['page'], reverse['side'], reverse['category']),
                                     (1, 0, 1, reverse_category))
                region = {'footnote': 9, 'taller header': 10, 'anchored float': 6}.get(name)
                if region is not None:
                    self.assertTrue(any(line[4] == region for page in b_lines['pages'] for line in page['lines']))


if __name__ == '__main__':
    unittest.main()
