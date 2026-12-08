import json
import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from unittest.mock import patch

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
