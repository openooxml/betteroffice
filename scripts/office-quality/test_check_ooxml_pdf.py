import json
import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from unittest.mock import MagicMock, Mock, patch

import pypdfium2 as pdfium

from check_ooxml_pdf import check


class CheckOoxmlPdfTests(unittest.TestCase):
    def test_requires_exact_normalized_text_when_words_are_also_expected(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / 'spaced_line.pdf'
            with closing(pdfium.PdfDocument.new()) as document:
                document.new_page(12, 12).close()
                document.save(str(path))
            path.with_suffix('.json').write_text(
                json.dumps({
                    'pages': [[]],
                    'text': ['Row 001 alpha'],
                    'words': [['Row', '001', 'alpha']],
                }),
                encoding='utf-8',
            )
            with patch.object(pdfium.PdfTextPage, 'get_text_range', return_value='Row  001 alpha\r\n'):
                self.assertEqual(check(path), (1, 0))
            for extracted in ['Row001alpha', 'Row alpha 001', 'Row 001 alpha extra']:
                with self.subTest(extracted=extracted):
                    with patch.object(pdfium.PdfTextPage, 'get_text_range', return_value=extracted):
                        with self.assertRaisesRegex(ValueError, 'page 1 text:'):
                            check(path)

    def test_extracts_whole_words_without_requiring_exact_page_text(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / 'table.pdf'
            with closing(pdfium.PdfDocument.new()) as document:
                document.new_page(12, 12).close()
                document.save(str(path))
            path.with_suffix('.json').write_text(
                json.dumps({'pages': [[]], 'words': [['Row', 'Cell']]}),
                encoding='utf-8',
            )
            with patch.object(pdfium.PdfTextPage, 'get_text_range', return_value='Row\r\nCell extra'):
                self.assertEqual(check(path), (1, 0))
            for extracted in ['R\r\now Cell', 'R ow Cell', 'Arrow Cell']:
                with self.subTest(extracted=extracted):
                    with patch.object(pdfium.PdfTextPage, 'get_text_range', return_value=extracted):
                        with self.assertRaisesRegex(ValueError, r"missing \['Row'\]"):
                            check(path)

    def test_native_similarity_passes_and_fails_at_the_floor(self):
        bitmap = Mock(
            width=2,
            height=2,
            stride=8,
            buffer=bytes([
                0, 0, 255, 255, 0, 0, 17, 99,
                0, 255, 0, 255, 255, 255, 92, 42,
            ]),
        )
        page = Mock()
        page.render.return_value = bitmap
        document = MagicMock()
        document.__len__.return_value = 1
        document.__getitem__.return_value = page
        with tempfile.TemporaryDirectory() as temporary, patch(
            'check_ooxml_pdf.pdfium.PdfDocument', return_value=document
        ):
            path = Path(temporary) / 'gradient.pdf'
            native = 'gradient.native.ppm'
            path.with_name(native).write_bytes(b'P6\n2 2\n255\n' + bytes([
                10, 10, 0, 0, 0, 255,
                0, 255, 0, 255, 255, 255,
            ]))
            fixture = {'pages': [[]], 'native': native, 'floor': 0.91}
            sidecar = path.with_suffix('.json')
            sidecar.write_text(json.dumps(fixture), encoding='utf-8')
            self.assertEqual(check(path), (1, 0))

            fixture['floor'] = 0.92
            sidecar.write_text(json.dumps(fixture), encoding='utf-8')
            with self.assertRaisesRegex(ValueError, r'score 0\.916667 is below floor 0\.92'):
                check(path)

    def test_rejects_invalid_ink_minimum(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / 'blank.pdf'
            with closing(pdfium.PdfDocument.new()) as document:
                document.new_page(12, 12).close()
                document.save(str(path))
            for minimum in [0, -1, float('nan')]:
                with self.subTest(minimum=minimum):
                    path.with_suffix('.json').write_text(
                        json.dumps({'pages': [[]], 'ink': [[[0, 0, 12, 12, minimum]]]}),
                        encoding='utf-8',
                    )
                    with self.assertRaisesRegex(ValueError, 'min_dark must be at least 1'):
                        check(path)
