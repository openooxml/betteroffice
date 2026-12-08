import argparse
import math
import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

PAGE_NAME = re.compile(r'^(?P<stem>.+)\.page(?P<page>[1-9][0-9]*)\.png$')


def build_parser():
    parser = argparse.ArgumentParser(
        description='Compare each exported PDF page with its native raster PNG.')
    parser.add_argument('directory', type=Path)
    parser.add_argument('--floor', type=float, required=True)
    return parser


def render_pdf(pdf_path, directory):
    import pypdfium2 as pdfium

    document = pdfium.PdfDocument(str(pdf_path))
    try:
        pages = []
        for index in range(len(document)):
            page = document[index]
            try:
                bitmap = page.render(scale=1, fill_color=(255, 255, 255, 255))
                try:
                    image = bitmap.to_pil().convert('RGB')
                finally:
                    bitmap.close()
                path = directory / f'page_{index + 1:04d}.png'
                image.save(path)
                pages.append(path)
            finally:
                page.close()
        return pages
    finally:
        document.close()


def compare_pdf(pdf_path, natives, work):
    from compare import Pages, compare

    if not natives:
        raise ValueError('no pages to compare')
    reference = work / 'reference'
    actual = work / 'actual'
    reference.mkdir()
    actual.mkdir()
    for index, native in enumerate(natives):
        target = reference / f'page_{index + 1:04d}.png'
        target.write_bytes(native.read_bytes())
    rendered = render_pdf(pdf_path, actual)
    if len(rendered) != len(natives):
        raise ValueError(
            f'PDF has {len(rendered)} pages, native has {len(natives)}')
    report = compare(Pages(reference, 72), Pages(actual, 72), work / 'diff', gallery=False)
    scores = []
    for row in report['pages']:
        if row['ssim'] is None:
            raise ValueError('missing SSIM score for a compared page')
        scores.append(row['ssim'])
    if len(scores) != len(natives):
        raise ValueError(
            f'compared {len(scores)} pages, native has {len(natives)}')
    if not scores:
        raise ValueError('no pages to compare')
    return scores


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    if not args.directory.is_dir():
        parser.error('directory must exist and be a directory')
    if not math.isfinite(args.floor) or not 0.0 < args.floor <= 1.0:
        parser.error('--floor must be in (0, 1]')
    pdfs = sorted(args.directory.glob('*.pdf'))
    if not pdfs:
        parser.error('directory contains no .pdf files')
    natives_by_stem = {}
    for path in args.directory.glob('*.page*.png'):
        match = PAGE_NAME.match(path.name)
        if match:
            natives_by_stem.setdefault(match.group('stem'), []).append(
                (int(match.group('page')), path))
    scores = []
    for pdf_path in pdfs:
        natives = [path for _, path in sorted(natives_by_stem.get(pdf_path.stem, []))]
        numbers = [number for number, _ in sorted(natives_by_stem.get(pdf_path.stem, []))]
        if numbers != list(range(1, len(numbers) + 1)):
            print(f'{pdf_path.stem}: native pages must be contiguous starting at page1')
            return 1
        if not natives:
            print(f'{pdf_path.stem}: no native raster pages')
            return 1
        with tempfile.TemporaryDirectory() as directory:
            try:
                page_scores = compare_pdf(pdf_path, natives, Path(directory))
            except Exception as error:
                print(f'{pdf_path.stem}: {error}')
                return 1
        if len(page_scores) != len(natives):
            print(f'{pdf_path.stem}: PDF has {len(page_scores)} pages, native has {len(natives)}')
            return 1
        for index, score in enumerate(page_scores):
            print(f'{pdf_path.stem} page {index + 1}: {score:.4f}')
            scores.append(score)
    if not scores:
        parser.error('no pages to compare')
    print(f'minimum: {min(scores):.4f}')
    return 1 if min(scores) < args.floor else 0


if __name__ == '__main__':
    raise SystemExit(main())
