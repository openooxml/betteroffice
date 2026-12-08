"""Check color probes, ink at 72 dpi, and extracted text in synthetic OOXML PDFs."""

import argparse
from collections import Counter
from contextlib import closing
import json
from pathlib import Path
import re

import pypdfium2 as pdfium
from pypdfium2.raw import FPDFBitmap_BGR


def _check_native(bitmap, native_path, floor):
    ppm = native_path.read_bytes()
    header = re.match(rb"P6\s+([0-9]+)\s+([0-9]+)\s+255\s", ppm)
    if header is None:
        raise ValueError("expected a P6 PPM header with maxval 255")
    native_size = int(header[1]), int(header[2])
    size = bitmap.width, bitmap.height
    if native_size != size:
        raise ValueError(f"native image size {native_size} differs from PDF bitmap size {size}")
    row_bytes = bitmap.width * 3
    native = bytearray(ppm[header.end():])
    if len(native) != row_bytes * bitmap.height:
        raise ValueError("native PPM raster length does not match its dimensions")
    native[0::3], native[2::3] = native[2::3], native[0::3]
    difference = sum(
        abs(actual - expected)
        for y in range(bitmap.height)
        for actual, expected in zip(
            bitmap.buffer[y * bitmap.stride:y * bitmap.stride + row_bytes],
            native[y * row_bytes:(y + 1) * row_bytes],
            strict=True,
        )
    )
    score = 1 - difference / (len(native) * 255)
    if score < floor:
        raise ValueError(f"native similarity score {score:.6f} is below floor {floor}")


def check(pdf_path):
    """Check the page count, pixels at top-left coordinates, ink, and text."""
    fixture = json.loads(pdf_path.with_suffix(".json").read_text(encoding="utf-8"))
    expected_pages = fixture["pages"]
    expected_text = fixture.get("text")
    if "text" in fixture and (
        not isinstance(expected_text, list) or len(expected_text) != len(expected_pages)
    ):
        raise ValueError(f"expected text for each of {len(expected_pages)} pages")
    expected_words = fixture.get("words")
    if "words" in fixture and (
        not isinstance(expected_words, list) or len(expected_words) != len(expected_pages)
    ):
        raise ValueError(f"expected word lists for each of {len(expected_pages)} pages")
    expected_ink = fixture.get("ink", [[] for _ in expected_pages])
    if not isinstance(expected_ink, list) or len(expected_ink) != len(expected_pages):
        raise ValueError(f"expected ink boxes for each of {len(expected_pages)} pages")
    native = None
    if "native" in fixture:
        if len(expected_pages) != 1:
            raise ValueError("expected exactly one page for the native comparison")
        floor = fixture["floor"]
        if type(floor) not in (int, float) or not (0 <= floor <= 1):
            raise ValueError("native similarity floor must be between 0 and 1")
        native = pdf_path.parent / fixture["native"], floor
    checked = 0
    with closing(pdfium.PdfDocument(str(pdf_path))) as document:
        if len(document) != len(expected_pages):
            raise ValueError(f"expected {len(expected_pages)} pages, got {len(document)}")
        for index, probes in enumerate(expected_pages):
            with closing(document[index]) as page:
                if expected_text is not None or expected_words is not None:
                    with closing(page.get_textpage()) as textpage:
                        actual_words = textpage.get_text_range().split()
                if expected_text is not None:
                    actual_text = " ".join(actual_words)
                    expected = expected_text[index]
                    if not isinstance(expected, str) or actual_text != " ".join(expected.split()):
                        raise ValueError(f"page {index + 1} text: expected {expected!r}, got {actual_text!r}")
                if expected_words is not None:
                    expected = expected_words[index]
                    if not isinstance(expected, list) or any(
                        not isinstance(word, str) or word.split() != [word] for word in expected
                    ):
                        raise ValueError(f"page {index + 1} words: expected a list of words")
                    missing = list((Counter(expected) - Counter(actual_words)).elements())
                    if missing:
                        raise ValueError(f"page {index + 1} words: missing {missing!r} in {actual_words!r}")
                bitmap = page.render(scale=1, force_bitmap_format=FPDFBitmap_BGR)
                with closing(bitmap):
                    if native is not None:
                        _check_native(bitmap, *native)
                    for x, y, expected in probes:
                        if not (0 <= x < bitmap.width and 0 <= y < bitmap.height):
                            raise ValueError(f"page {index + 1} probe ({x}, {y}) is outside the bitmap")
                        offset = y * bitmap.stride + x * 3
                        actual = tuple(bytes(bitmap.buffer[offset:offset + 3])[::-1])
                        if any(abs(a - b) > 6 for a, b in zip(actual, expected, strict=True)):
                            raise ValueError(f"page {index + 1} at ({x}, {y}): expected {expected}, got {actual}")
                        checked += 1
                    for x0, y0, x1, y1, min_dark in expected_ink[index]:
                        box = (x0, y0, x1, y1)
                        if not (0 <= x0 < x1 <= bitmap.width and 0 <= y0 < y1 <= bitmap.height):
                            raise ValueError(f"page {index + 1} ink box {box} is outside the bitmap or empty")
                        if type(min_dark) not in (int, float) or not (1 <= min_dark < float("inf")):
                            raise ValueError(f"page {index + 1} ink box {box}: min_dark must be at least 1 and finite")
                        dark = 0
                        for y in range(y0, y1):
                            for x in range(x0, x1):
                                offset = y * bitmap.stride + x * 3
                                dark += max(bitmap.buffer[offset:offset + 3]) < 128
                        if dark < min_dark:
                            raise ValueError(f"page {index + 1} ink box {box}: expected at least {min_dark} dark pixels, got {dark}")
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
