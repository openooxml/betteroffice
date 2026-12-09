import argparse
import time
from dataclasses import dataclass
from functools import lru_cache

import numpy as np
from PIL import Image, ImageDraw
from scipy.ndimage import gaussian_filter1d, label

PIXELS_PER_POINT = 150 / 72
MAX_HEIGHT = int(40 * PIXELS_PER_POINT)
BINS = 96
MIN_SIMILARITY = 0.84
MAX_OFFSET = 150 * PIXELS_PER_POINT
START_BANDS = 3
MAX_REPEATED = 5
SAME_PLACE = 3 * PIXELS_PER_POINT
ROW_FIELDS = ('status', 'page', 'side', 'category', 'script', 'offset_bucket',
              'step_category', 'step_bucket')
NON_BODY = (9, 10)


@dataclass
class Band:
    top: int
    bottom: int
    left: int
    right: int
    descriptor: np.ndarray
    category: int = 0
    script: int = 0


def gray_page(page):
    if not isinstance(page, Image.Image):
        with Image.open(page) as image:
            return gray_page(image)
    if 'A' in page.getbands() or 'transparency' in page.info:
        white = Image.new('RGBA', page.size, 'white')
        page = Image.alpha_composite(white, page.convert('RGBA'))
    return np.asarray(page.convert('L'), dtype=np.int16)


def ink_bands(page):
    gray = gray_page(page)
    ink = np.abs(np.diff(gray, axis=1, prepend=gray[:, :1])) >= 32
    runs, _ = label(ink, structure=[[0, 1, 0], [0, 1, 0], [0, 1, 0]])
    borders = np.bincount(runs.ravel()) > MAX_HEIGHT
    borders[0] = False
    ink &= ~borders[runs]
    rows = np.flatnonzero(ink.sum(axis=1) >= 3)
    if not rows.size:
        return []
    bins = np.arange(ink.shape[1]) * BINS // ink.shape[1]
    bands = []
    for group in np.split(rows, np.flatnonzero(np.diff(rows) > 2) + 1):
        top, bottom = int(group[0]), int(group[-1]) + 1
        if not 3 <= bottom - top <= MAX_HEIGHT:
            continue
        projection = ink[top:bottom].sum(axis=0)
        if projection.sum() < 12:
            continue
        descriptor = gaussian_filter1d(np.bincount(bins, projection, minlength=BINS), 1.0)
        descriptor /= np.linalg.norm(descriptor)
        columns = np.flatnonzero(projection)
        bands.append(Band(top, bottom, int(columns[0]), int(columns[-1]) + 1, descriptor))
    return bands


def annotate(bands, page):
    for band in bands:
        middle = (band.top + band.bottom) / 2
        overlaps = (
            (top, bottom, left, right, category, script)
            for top, bottom, left, right, category, script, _ in page['lines']
            if top <= band.bottom and bottom >= band.top and left <= band.right and right >= band.left
        )
        line = min(overlaps, key=lambda line: (
            abs(middle - (line[0] + line[1]) / 2),
            -(min(band.right, line[3]) - max(band.left, line[2])),
        ), default=None)
        if line is not None:
            band.category, band.script = line[4:]


def align(reference, ours):
    if not reference or not ours:
        return []
    similarity = np.stack([band.descriptor for band in reference]) @ np.stack(
        [band.descriptor for band in ours]).T
    distance = np.abs(np.subtract.outer([band.top for band in reference], [band.top for band in ours]))
    weights = np.where((similarity >= MIN_SIMILARITY) & (distance <= MAX_OFFSET),
                       similarity - 0.2 * distance / MAX_OFFSET, 0)
    scores = np.zeros((len(reference) + 1, len(ours) + 1))
    for i in range(len(reference) - 1, -1, -1):
        matches = np.where(weights[i] > 0, scores[i + 1, 1:] + weights[i], 0)
        scores[i, :-1] = np.maximum.accumulate(np.maximum(scores[i + 1, :-1], matches)[::-1])[::-1]
    pairs = []
    i = j = 0
    while i < len(reference) and j < len(ours):
        score = weights[i, j]
        if score > 0 and scores[i, j] == scores[i + 1, j + 1] + score:
            pairs.append((i, j))
            i, j = i + 1, j + 1
        elif scores[i, j] == scores[i, j + 1]:
            j += 1
        else:
            i += 1
    return pairs


def pair_repeats(reference, ours, matches):
    """Pair headers and footers by place: a page total reads differently when the counts differ."""
    free = set(range(len(reference))) - {i for i, _ in matches}
    paired = {j for _, j in matches}
    for j, band in enumerate(ours):
        if band.category == 10 and j not in paired:
            i = min(free, key=lambda i: abs(reference[i].top - band.top), default=None)
            if i is not None and abs(reference[i].top - band.top) <= SAME_PLACE:
                free.remove(i)
                matches.append((i, j))
    return sorted(matches)


def read_pair(reference_pages, our_pages, layout, page):
    reference = ink_bands(reference_pages[page]) if page < len(reference_pages) else []
    ours = ink_bands(our_pages[page]) if page < len(our_pages) else []
    if ours:
        annotate(ours, layout[page])
    matches = pair_repeats(reference, ours, align(reference, ours))
    reference_non_body = {i for i, j in matches if ours[j].category in NON_BODY}
    return (reference, ours,
            [i for i in range(len(reference)) if i not in reference_non_body],
            [j for j, band in enumerate(ours) if band.category not in NON_BODY],
            [(i, j) for i, j in matches if i not in reference_non_body],
            bool(ours) and header_moved(reference, ours, matches, next(
                (j for j, band in enumerate(ours) if band.category not in NON_BODY), len(ours))))


def start_similarity(reference, ours):
    pairs = list(zip(reference[:START_BANDS], ours[:START_BANDS]))
    return float(np.mean([a.descriptor @ b.descriptor for a, b in pairs])) if pairs else 0.0


def continuation(tail, following, other):
    """How well the tail, then its next page, fits the start of the other side's next page, past repeated table rows."""
    best = (0.0, 0, 0)
    repeated = True
    for m in range(min(MAX_REPEATED + 1, len(other))):
        repeated = repeated and (not m or start_similarity(following[m - 1:m], other[m - 1:m]) >= MIN_SIMILARITY)
        if m >= START_BANDS and not repeated:
            break
        rest = following[m:] if repeated else following
        same = start_similarity(rest, other[m:])
        for k, band in enumerate(tail):
            if band.descriptor @ other[m].descriptor < MIN_SIMILARITY:
                continue
            sequence = tail[k:k + START_BANDS] + rest[:START_BANDS]
            score = start_similarity(sequence, other[m:])
            if score > same + 0.03 and (not m or min(len(sequence), len(other) - m) > 1):
                best = max(best, (score, -k, -m))
    return best


def header_moved(reference, ours, matches, first):
    partners = {j: i for i, j in matches}
    header = [j for j in range(first) if ours[j].category == 10]
    return any(j not in partners or
               abs(ours[j].top - reference[partners[j]].top) >= PIXELS_PER_POINT for j in header)


def measure_offsets(reference, ours, matches, moved_header):
    previous, last = 0, -1
    step = step_category = None
    for index, (i, j) in enumerate(matches):
        offset = (ours[j].top - reference[i].top) / PIXELS_PER_POINT
        jump = offset - previous
        if step is None or abs(jump) > abs(step):
            step = jump
            between = next((k for k in range(last + 1, j) if ours[k].category not in NON_BODY), j)
            step_category = 10 if index == 0 and moved_header else ours[between].category
        previous, last = offset, j
    return (previous if matches else None), step_category, step


def comparable(matched, possible):
    return matched >= min(2, possible) and matched >= 0.6 * possible


def _first_divergence(reference_pages, our_pages, lines, deadline=None):
    if not len(reference_pages):
        raise ValueError('Empty reference')
    layout = lines['pages']
    if len(layout) != len(our_pages):
        raise ValueError('Inconsistent probe output')

    def check_time():
        if deadline is not None and time.monotonic() > deadline:
            raise TimeoutError

    @lru_cache(maxsize=2)
    def read(page):
        check_time()
        return read_pair(reference_pages, our_pages, layout, page)

    def has_ink(page):
        check_time()
        return bool(ink_bands(page))

    matched = possible = 0
    reference_ink = our_ink = False
    result = dict(status=0)
    for page in range(max(len(reference_pages), len(our_pages))):
        reference, ours, word_body, our_body, matches, moved_header = read(page)
        reference_ink |= bool(reference)
        our_ink |= bool(ours)
        matched += len(matches)
        possible += min(len(word_body), len(our_body))
        last_word, last_ours = matches[-1] if matches else (-1, -1)
        word_tail = [reference[i] for i in word_body if i > last_word]
        our_tail = [ours[j] for j in our_body if j > last_ours]
        exhausted = page >= min(len(reference_pages), len(our_pages))
        last_page = page + 1 == len(reference_pages) == len(our_pages)
        if last_page or not (word_tail or our_tail or exhausted):
            continue
        if not exhausted and (not possible or not comparable(matched, possible)):
            if word_tail and our_tail:
                continue
            result = dict(status=4)
            break
        next_reference, next_ours, next_word_body, next_our_body, *_ = read(page + 1)
        reference_ink |= bool(next_reference)
        our_ink |= bool(next_ours)
        next_word = [next_reference[i] for i in next_word_body]
        next_own = [next_ours[j] for j in next_our_body]
        same = start_similarity(next_word, next_own)
        to_ours, to_word = continuation(word_tail, next_word, next_own), continuation(our_tail, next_own, next_word)
        best = max(to_ours, to_word)
        confirmed = best[0] >= MIN_SIMILARITY
        if not (exhausted or confirmed) and same >= MIN_SIMILARITY:
            continue
        if exhausted:
            side = 1 if page >= len(our_pages) else 2
        elif confirmed:
            side = 1 if to_ours > to_word else 2
        else:
            side = 1 if len(word_tail) >= len(our_tail) else 2
        _, k, m = best
        if side == 1:
            moved = next_own[-m] if confirmed else None
        else:
            moved = our_tail[-k if confirmed else 0] if our_tail else None
        offset, step_category, step = measure_offsets(reference, ours, matches, moved_header)
        result = dict(status=1 if confirmed else 2, page=page, side=side,
                      category=moved.category if moved else 0, script=moved.script if moved else 0,
                      offset=offset, step_category=step_category, step=step)
        break
    if not reference_ink and our_ink and not any(map(has_ink, reference_pages)):
        raise ValueError('Empty reference')
    if result['status'] == 0 and (not comparable(matched, possible) or
                                  not possible and (reference_ink or our_ink)):
        result = dict(status=4)
    return result


def bucket(points):
    if points is None:
        return None
    magnitude = abs(points)
    return sum(magnitude >= edge for edge in (2, 6, 14)) + (magnitude > 30)


def status_row(status):
    return dict.fromkeys(ROW_FIELDS) | dict(status=status)


def first_divergence(reference_pages, our_pages, lines, scored_pages=None, deadline=None):
    fine = _first_divergence(reference_pages, our_pages, lines, deadline)
    row = status_row(fine['status'])
    for key in ('page', 'side', 'category', 'script', 'step_category'):
        row[key] = fine.get(key)
    row['offset_bucket'] = bucket(fine.get('offset'))
    row['step_bucket'] = bucket(fine.get('step'))
    if scored_pages is not None and len(our_pages) != scored_pages:
        row['status'] = 3
    return row


def _synthetic_page(rows, marks=None, shift=0):
    image = Image.new('L', (550, 420), 255)
    draw = ImageDraw.Draw(image)
    lines = []
    for index, shape in enumerate(rows):
        y = 30 + 22 * index + shift
        x = 35 + 46 * shape
        for dx in (0, 7, 17, 26):
            draw.rectangle((x + dx, y, x + dx + 3, y + 8), fill=0)
        lines.append([y, y + 9, x, x + 30, (marks or {}).get(index, 1), 1, index])
    return image, dict(width_px=image.width, height_px=image.height, lines=lines)


def _self_test():
    def compare(reference, ours):
        return first_divergence([page[0] for page in reference], [page[0] for page in ours],
                                {'pages': [page[1] for page in ours]})

    common = _synthetic_page([0, 1, 2, 3])
    long = _synthetic_page([1, 2, 3, 4])
    short = _synthetic_page([1, 2, 3])
    continued = _synthetic_page([4, 5, 6])
    rest = _synthetic_page([5, 6])
    left, right = [common, long, rest], [common, short, continued]
    if compare(left, left) != status_row(0):
        raise AssertionError('Identical pages')
    for side, (ref, ours) in enumerate(((left, right), (right, left)), 1):
        expected = dict(status=1, page=1, side=side, category=1, script=1,
                        offset_bucket=0, step_category=1, step_bucket=0)
        if compare(ref, ours) != expected:
            raise AssertionError('Moved band')
    if compare([_synthetic_page([3, 2, 1, 0])], [common]) != status_row(4):
        raise AssertionError('Shuffled bands')
    for ref in ([], [_synthetic_page([])]):
        try:
            compare(ref, [common])
        except ValueError:
            continue
        raise AssertionError('Empty reference')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--self-test', action='store_true', required=True)
    parser.parse_args()
    _self_test()
