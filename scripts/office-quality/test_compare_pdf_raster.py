import tempfile
import unittest
from pathlib import Path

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
            for floor in ['nan', 'inf', '-inf', '1.01', '-1.01']:
                with self.subTest(floor=floor):
                    with self.assertRaises(SystemExit):
                        compare_pdf_raster.main([directory, '--floor', floor])

    def test_floor_must_be_a_number(self):
        with tempfile.TemporaryDirectory() as directory:
            with self.assertRaises(SystemExit):
                compare_pdf_raster.main([directory, '--floor', 'high'])


if __name__ == '__main__':
    unittest.main()
