import contextlib
import io
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest import mock

import compare_pdf_raster


class ArgumentTests(unittest.TestCase):
    def test_directory_must_exist(self):
        with self.assertRaises(SystemExit):
            compare_pdf_raster.main(['/no/such/directory', '--floor', '0.9'])

    def test_directory_must_be_a_directory(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'file.pdf'
            path.write_bytes(b'%PDF-')
            with self.assertRaises(SystemExit):
                compare_pdf_raster.main([str(path), '--floor', '0.9'])

    def test_directory_must_contain_pdfs(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(SystemExit):
                compare_pdf_raster.main([directory, '--floor', '0.9'])

    def test_floor_is_required(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(SystemExit):
                compare_pdf_raster.main([directory])

    def test_floor_must_be_finite_and_in_ssim_range(self):
        with tempfile.TemporaryDirectory() as directory:
            for floor in ['nan', 'inf', '-inf', '1.01', '-1.01', '0', '-0.5']:
                with self.subTest(floor=floor):
                    stderr = io.StringIO()
                    with self.assertRaises(SystemExit), contextlib.redirect_stderr(stderr):
                        compare_pdf_raster.main([directory, f'--floor={floor}'])
                    self.assertIn('--floor must be in (0, 1]', stderr.getvalue())

    def test_floor_must_be_a_number(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(SystemExit):
                compare_pdf_raster.main([directory, '--floor', 'high'])


class ComparePdfTests(unittest.TestCase):
    def run_compare(self, directory, natives, rendered_count, pages):
        fake = types.ModuleType('compare')
        fake.Pages = lambda *args, **kwargs: None
        fake.compare = lambda *args, **kwargs: {'pages': pages}
        work = Path(directory) / 'work'
        work.mkdir()
        natives = [Path(path) for path in natives]
        with mock.patch.dict(sys.modules, {'compare': fake}), mock.patch.object(
            compare_pdf_raster, 'render_pdf',
            lambda pdf, out: [out / f'page_{i + 1:04d}.png' for i in range(rendered_count)],
        ):
            return compare_pdf_raster.compare_pdf(
                Path(directory) / 'doc.pdf', natives, work)

    def make_natives(self, directory, count):
        paths = []
        for index in range(count):
            path = Path(directory) / f'native{index}.png'
            path.write_bytes(b'png')
            paths.append(path)
        return paths

    def test_page_count_mismatch_fails(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(ValueError):
                self.run_compare(
                    directory, self.make_natives(directory, 2), 1, [{'ssim': 1.0}])

    def test_zero_pages_fails(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(ValueError):
                self.run_compare(directory, [], 0, [])

    def test_missing_ssim_is_not_fabricated(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(ValueError):
                self.run_compare(
                    directory, self.make_natives(directory, 1), 1, [{'ssim': None}])

    def test_compared_page_count_mismatch_fails(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(ValueError):
                self.run_compare(
                    directory, self.make_natives(directory, 2), 2, [{'ssim': 1.0}])


if __name__ == '__main__':
    unittest.main()
