import json
import tempfile
import unittest
from contextlib import closing
from ctypes import POINTER, cast
from pathlib import Path
from unittest.mock import MagicMock, Mock, patch

import pypdfium2 as pdfium
from pypdfium2 import raw

from check_ooxml_pdf import check


class CheckOoxmlPdfTests(unittest.TestCase):
    def test_checks_link_count_and_uri_for_each_page(self):
        navigation = [cast(address, raw.FPDF_LINK) for address in (1, 2)]

        def enumerate_link(_page, _position, link):
            if not navigation:
                return 0
            cast(link, POINTER(raw.FPDF_LINK))[0] = navigation.pop(0)
            return 1

        uri = b"https://example.test/\0"

        def get_uri(_document, _action, buffer, _length):
            if buffer is not None:
                buffer.raw = uri
            return len(uri)

        document = self.mock_document(1)
        with patch.object(raw, 'FPDFLink_Enumerate', side_effect=enumerate_link), patch.object(
            raw, 'FPDFLink_GetAction', side_effect=[None, Mock()]
        ), patch.object(raw, 'FPDFAction_GetType', return_value=raw.PDFACTION_URI), patch.object(
            raw, 'FPDFAction_GetURIPath', side_effect=get_uri
        ):
            self.check_navigation(document, {'links': [[None, 'https://example.test/']]})
        with patch.object(raw, 'FPDFLink_Enumerate', return_value=0):
            with self.assertRaisesRegex(ValueError, 'page 1 links:'):
                self.check_navigation(document, {'links': [['https://example.test/']]})

    def test_checks_outline_titles_in_toc_order(self):
        document = self.mock_document(1)
        titles = ['Intro', '章', 'End']
        document.get_toc.return_value = [Mock(get_title=Mock(return_value=title)) for title in titles]
        self.check_navigation(document, {'outline': titles})
        with self.assertRaisesRegex(ValueError, 'outline:'):
            self.check_navigation(document, {'outline': list(reversed(titles))})

    def test_checks_unicode_page_labels_via_pdfium(self):
        document = self.mock_document(2)
        labels = ['1', '付録']

        def get_label(handle, index, buffer, length):
            self.assertIs(handle, document.raw)
            label = (labels[index] + '\0').encode('utf-16-le')
            self.assertEqual(length, len(label) if buffer is not None else 0)
            if buffer is not None:
                buffer.raw = label
            return len(label)

        with patch.object(raw, 'FPDF_GetPageLabel', side_effect=get_label):
            self.check_navigation(document, {'page_labels': labels})
            with self.assertRaisesRegex(ValueError, 'page 2 label:'):
                self.check_navigation(document, {'page_labels': ['1', 'Appendix']})

    def mock_document(self, pages):
        document = MagicMock()
        document.__len__.return_value = pages
        document.__getitem__.return_value = Mock()
        return document

    def check_navigation(self, document, expectations):
        with tempfile.TemporaryDirectory() as temporary, patch(
            'check_ooxml_pdf.pdfium.PdfDocument', return_value=document
        ):
            path = Path(temporary) / 'navigation.pdf'
            fixture = {'pages': [[] for _ in range(len(document))], **expectations}
            path.with_suffix('.json').write_text(json.dumps(fixture), encoding='utf-8')
            self.assertEqual(check(path), (len(document), 0))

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
