"""Render synthetic OOXML PDF fixtures at 72 dpi and check their color probes."""

import argparse
from contextlib import closing
import json
from pathlib import Path

import pypdfium2 as pdfium
from pypdfium2.raw import FPDFBitmap_BGR


def check(pdf_path):
    """Check the page count and top-left pixel coordinates for one fixture."""
    expected_pages = json.loads(pdf_path.with_suffix(".json").read_text(encoding="utf-8"))["pages"]
    checked = 0
    with closing(pdfium.PdfDocument(str(pdf_path))) as document:
        if len(document) != len(expected_pages):
            raise ValueError(f"expected {len(expected_pages)} pages, got {len(document)}")
        for index, probes in enumerate(expected_pages):
            with closing(document[index]) as page:
                bitmap = page.render(scale=1, force_bitmap_format=FPDFBitmap_BGR)
                with closing(bitmap):
                    for x, y, expected in probes:
                        if not (0 <= x < bitmap.width and 0 <= y < bitmap.height):
                            raise ValueError(f"page {index + 1} probe ({x}, {y}) is outside the bitmap")
                        offset = y * bitmap.stride + x * 3
                        actual = tuple(bytes(bitmap.buffer[offset:offset + 3])[::-1])
                        if any(abs(a - b) > 6 for a, b in zip(actual, expected, strict=True)):
                            raise ValueError(f"page {index + 1} at ({x}, {y}): expected {expected}, got {actual}")
                        checked += 1
    return len(expected_pages), checked


def main():
    """Check all fixture pairs in the supplied directory."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    args = parser.parse_args()
    if not args.directory.is_dir():
        parser.error(f"not a directory: {args.directory}")
    names = {path.stem for path in args.directory.iterdir() if path.suffix in {".pdf", ".json"}}
    if not names:
        parser.error(f"no PDF fixtures in {args.directory}")

    failed = False
    for name in sorted(names):
        pdf_path = args.directory / f"{name}.pdf"
        try:
            pages, probes = check(pdf_path)
        except (OSError, KeyError, TypeError, ValueError, pdfium.PdfiumError) as error:
            print(f"{pdf_path.name}: FAIL {error}")
            failed = True
        else:
            print(f"{pdf_path.name}: OK ({pages} pages, {probes} probes)")
    return int(failed)


if __name__ == "__main__":
    raise SystemExit(main())
