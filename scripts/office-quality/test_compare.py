import json
from pathlib import Path
import tempfile
import unittest

import numpy as np
from PIL import Image, UnidentifiedImageError
from skimage.metrics import structural_similarity

from compare import Pages, compare


class ComparisonTests(unittest.TestCase):
    def test_gaps_in_page_names_are_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            self.pages(root, 'pages', 2)
            (root / 'pages/page_0002.png').rename(root / 'pages/page_0003.png')
            with self.assertRaisesRegex(ValueError, 'contiguous'):
                Pages(root / 'pages', 150)

    def pages(self, root, name, count, size=(32, 32), metadata=None):
        directory = root / name
        directory.mkdir()
        for index in range(count):
            Image.new('RGB', size, 'white').save(directory / f'page_{index + 1:04d}.png')
        if metadata:
            (directory / 'result.json').write_text(json.dumps(metadata))
        return Pages(directory, 150)

    def test_missing_and_extra_pages_reduce_the_score(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            one = self.pages(root, 'one', 1)
            two = self.pages(root, 'two', 2)
            for index, (reference, actual) in enumerate([(one, two), (two, one)]):
                report = compare(reference, actual, root / f'diff-{index}')
                self.assertEqual(report['common_page_ssim'], 1.0)
                self.assertEqual(report['penalized_ssim'], 0.5)
                self.assertTrue((root / f'diff-{index}/index.html').exists())

    def test_mixed_orientation_and_missing_or_extra_pages(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            mixed = self.pages(root, 'mixed', 2, (32, 48))
            portrait = self.pages(root, 'portrait', 3, (32, 48))
            Image.new('RGB', (48, 32), 'white').save(mixed.paths[1])
            Image.new('RGB', (48, 32), 'white').save(portrait.paths[2])
            for index, (reference, actual) in enumerate([(mixed, portrait), (portrait, mixed)]):
                output = root / f'diff-{index}'
                report = compare(reference, actual, output)
                self.assertEqual((report['reference_pages'], report['actual_pages']), (len(reference), len(actual)))
                self.assertEqual([row['ssim'] for row in report['pages']], [1.0, 0.0, None])
                self.assertEqual(report['common_page_ssim'], 0.5)
                self.assertEqual(report['penalized_ssim'], 1 / 3)
                for kind, pages in [('reference', reference), ('actual', actual)]:
                    with Image.open(output / f'page_0002.{kind}.png') as captured:
                        self.assertEqual(captured.size, pages.page(1).size)
                self.assertFalse((output / 'page_0002.diff.png').exists())
                self.assertNotIn('page_0002.diff.png', (output / 'index.html').read_text())
                self.assertTrue((output / 'page_0003.diff.png').exists())

    def test_all_size_mismatches_are_scored_unless_resized(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            reference = self.pages(root, 'reference', 2, (32, 48))
            actual = self.pages(root, 'actual', 2, (48, 32))
            report = compare(reference, actual, root / 'strict', gallery=False)
            self.assertEqual([row['ssim'] for row in report['pages']], [0.0, 0.0])
            self.assertEqual(report['common_page_ssim'], 0.0)
            self.assertEqual(report['penalized_ssim'], 0.0)
            self.assertEqual(json.loads((root / 'strict/score.json').read_text())['penalized_ssim'], 0.0)
            report = compare(reference, actual, root / 'resized', resize=True)
            self.assertEqual(report['penalized_ssim'], 1.0)
            self.assertEqual(report['pages'][0]['actual_size'], (48, 32))
            self.assertTrue((root / 'resized/page_0001.diff.png').exists())

    def test_undersized_pages_fail_before_size_mismatch_scoring(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            tiny = self.pages(root, 'tiny', 1, (2, 32))
            valid = self.pages(root, 'valid', 1)
            for reference, actual, resize in [(tiny, valid, False), (valid, tiny, False), (tiny, valid, True)]:
                with self.subTest(reference_size=reference.page(0).size, resize=resize):
                    with self.assertRaisesRegex(ValueError, 'SSIM needs images at least 3 pixels wide and high'):
                        compare(reference, actual, root / 'diff', resize=resize)
            self.assertEqual(compare(valid, tiny, root / 'resized', resize=True)['penalized_ssim'], 1.0)

    def test_matching_extents_keep_exact_scores_and_one_pixel_edges_are_adjusted(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            reference = self.pages(root, 'reference', 1, (32, 48))
            actual = self.pages(root, 'actual', 1, (32, 48))
            off_by_one = self.pages(root, 'off-by-one', 1, (31, 49))
            adjusted = Image.new('RGB', (32, 48), 'white')
            adjusted.putpixel((30, 47), (0, 0, 0))
            adjusted.save(actual.paths[0])
            raw = Image.new('RGB', (31, 49), 'white')
            raw.putpixel((30, 47), (0, 0, 0))
            raw.putpixel((30, 48), (0, 0, 0))
            raw.save(off_by_one.paths[0])
            legacy = float(structural_similarity(np.asarray(reference.page(0).convert('L')),
                                                 np.asarray(adjusted.convert('L')), data_range=255, win_size=7))
            self.assertEqual(compare(reference, actual, root / 'matching'), dict(
                reference_pages=1, actual_pages=1, common_page_ssim=legacy, penalized_ssim=legacy,
                source_verified=False, resized=False, reference={}, actual={}, pages=[
                    dict(page=1, ssim=legacy, reference_size=[32, 48], actual_size=(32, 48))]))
            report = compare(reference, off_by_one, root / 'adjusted')
            self.assertEqual(report['penalized_ssim'], legacy)
            self.assertEqual(report['pages'][0]['actual_size'], (31, 49))
            with Image.open(root / 'adjusted/page_0001.actual.png') as captured:
                self.assertEqual(captured.tobytes(), adjusted.tobytes())

    def test_missing_empty_or_corrupt_references_are_rejected_and_an_empty_render_scores_zero(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            valid = self.pages(root, 'valid', 1)
            empty = self.pages(root, 'empty', 0)
            for reference in [empty, Pages(root / 'missing', 150)]:
                with self.assertRaisesRegex(ValueError, 'reference has no pages'):
                    compare(reference, valid, root / 'diff')
            corrupt = root / 'corrupt.pdf'
            corrupt.write_bytes(b'not a PDF')
            with self.assertRaisesRegex(ValueError, 'unreadable PDF'):
                Pages(corrupt, 150)
            report = compare(valid, empty, root / 'diff', gallery=False)
            self.assertEqual((report['penalized_ssim'], report['actual_pages']), (0.0, 0))

    def test_unreadable_pngs_fail_even_after_a_size_mismatch(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            valid = self.pages(root, 'valid', 2, (32, 48))
            corrupt = self.pages(root, 'corrupt', 2, (48, 32))
            corrupt.paths[1].write_bytes(b'not a PNG')
            for reference, actual in [(valid, corrupt), (corrupt, valid)]:
                with self.assertRaises(UnidentifiedImageError):
                    compare(reference, actual, root / 'diff', gallery=False)

    def test_scores_without_gallery_are_identical_and_report_progress(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            reference = self.pages(root, 'reference', 1)
            actual = self.pages(root, 'actual', 2)
            progress = []
            normal = compare(reference, actual, root / 'normal')
            compact = compare(reference, actual, root / 'compact', gallery=False,
                              progress=lambda page, total: progress.append((page, total)))
            self.assertEqual(normal, compact)
            self.assertEqual(progress, [(1, 2), (2, 2)])
            self.assertEqual([path.name for path in (root / 'compact').iterdir()], ['score.json'])

    def test_mismatched_sources_and_incomplete_renders_are_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            reference = self.pages(root, 'reference', 1, metadata={'status': 'ok', 'sha256': 'a'})
            actual = self.pages(root, 'actual', 1, metadata={'status': 'ok', 'sha256': 'b'})
            with self.assertRaisesRegex(ValueError, 'different source'):
                compare(reference, actual, root / 'diff')
            with self.assertRaisesRegex(ValueError, 'did not complete'):
                self.pages(root, 'failed', 1, metadata={'status': 'timeout'})


if __name__ == '__main__':
    unittest.main()
