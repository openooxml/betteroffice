import unittest

from PIL import Image, ImageDraw

from first_divergence import (_first_divergence, _self_test, _synthetic_page, align,
                              bucket, first_divergence, ink_bands, status_row)


def compare(reference, ours, scorer=first_divergence, **options):
    return scorer([page[0] for page in reference], [page[0] for page in ours],
                  {'pages': [page[1] for page in ours]}, **options)


class FirstDivergenceTest(unittest.TestCase):
    def test_self_test(self):
        _self_test()

    def test_table_rules_and_shading_image_block_and_specks(self):
        original, _ = _synthetic_page([0, 1, 2, 3])
        decorated = Image.new('L', original.size, 255)
        draw = ImageDraw.Draw(decorated)
        draw.rectangle((12, 14, 470, 160), fill=210, outline=0, width=2)
        draw.line((16, 48, 235, 48), fill=0, width=2)
        for x in (296, 350, 409):
            draw.line((x, 14, x, 160), fill=0, width=3)
        decorated.paste(0, mask=original.point(lambda gray: 255 if gray == 0 else 0))
        for y in range(195, 309):
            for x in range(100 + (y % 2), 300, 6):
                draw.line((x, y, x + 2, y), fill=0)
        draw.point((35, 360), fill=0)
        draw.rectangle((44, 380, 46, 381), fill=0)
        reference, ours = ink_bands(original), ink_bands(decorated)
        self.assertEqual(len(ours), 4)
        self.assertEqual(align(reference, ours), [(0, 0), (1, 1), (2, 2), (3, 3)])

    def test_repeated_bands_align_in_order_with_vertical_offsets(self):
        reference, _ = _synthetic_page([2, 2, 2, 5])
        ours, _ = _synthetic_page([2, 2, 5], shift=7)
        self.assertEqual(align(ink_bands(reference), ink_bands(ours)), [(0, 0), (1, 1), (3, 2)])

    def test_headers_footers_and_notes_are_not_trailing_body(self):
        long = _synthetic_page([0, 1, 2, 3, 4, 5, 6], {0: 10, 5: 9, 6: 10})
        short = _synthetic_page([0, 1, 2, 3, 5, 6], {0: 10, 4: 9, 5: 10})
        after_long = _synthetic_page([0, 7, 8, 6], {0: 10, 3: 10})
        after_short = _synthetic_page([0, 4, 7, 8, 6], {0: 10, 1: 8, 4: 10})
        self.assertEqual(compare([long, after_long], [long, after_long]), status_row(0))
        self.assertEqual(compare([long, after_long], [short, after_short]), dict(
            status=1, page=0, side=1, category=8, script=1, offset_bucket=0,
            step_category=1, step_bucket=0))
        self.assertEqual(compare([short, after_short], [long, after_long])['side'], 2)

    def test_step_bucket_records_largest_jump_and_current_line(self):
        reference = _synthetic_page([0, 1, 2, 3, 4, 5])
        image, lines = _synthetic_page([0, 1, 2, 3, 4], {2: 2}, shift=5)
        box = (0, 70, image.width, 145)
        tail = image.crop(box)
        image.paste(255, box)
        image.paste(tail, (0, 88))
        for line in lines['lines'][2:]:
            line[0] += 18
            line[1] += 18
        ours = (image, lines)
        next_ours = _synthetic_page([5, 6, 7], {0: 7})
        row = compare([reference], [ours, next_ours])
        self.assertEqual(row, dict(status=1, page=0, side=1, category=7, script=1, offset_bucket=2,
                                   step_category=2, step_bucket=2))
        fine = compare([reference], [ours, next_ours], scorer=_first_divergence)
        self.assertTrue(abs(fine['step'] - 18 * 72 / 150) < 0.01)

    def test_one_side_runs_out_including_a_blank_page(self):
        page, blank = _synthetic_page([0, 1, 2]), _synthetic_page([])
        for ref, ours, side in (([page, blank], [page], 1), ([page], [page, blank], 2)):
            row = compare(ref, ours)
            self.assertEqual((row['status'], row['page'], row['side']), (2, 1, side))
            self.assertIsNone(row['offset_bucket'])

    def test_page_count_override_retains_details(self):
        long, short = _synthetic_page([0, 1, 2, 3]), _synthetic_page([0, 1, 2])
        self.assertEqual(compare([short], [long]), status_row(0))
        moved = _synthetic_page([3, 4, 5])
        result = compare([short, moved], [long])
        self.assertEqual((result['status'], result['page'], result['side']), (1, 0, 2))
        self.assertEqual(compare([short, moved], [long], scored_pages=2), result | {'status': 3})
        self.assertEqual(compare([long], [long], scored_pages=2), status_row(3))

    def test_different_last_lines_are_no_break_when_the_next_pages_start_alike(self):
        follow = _synthetic_page([2, 4, 6])
        self.assertEqual(compare([_synthetic_page([0, 1, 2, 3, 5]), follow],
                                 [_synthetic_page([0, 1, 2, 3, 7]), follow]), status_row(0))
        self.assertEqual(compare([_synthetic_page([0, 1, 3, 2]), follow],
                                 [_synthetic_page([0, 1, 3]), follow]), status_row(0))

    def test_lines_far_apart_do_not_match(self):
        near, far = _synthetic_page([0]), _synthetic_page([0], shift=330)
        self.assertEqual(align(ink_bands(near[0]), ink_bands(far[0])), [])

    def test_header_and_footer_with_another_page_total_are_not_body(self):
        pages = [[0, 1, 2, 3, 9], [0, 4, 5, 6, 9]]
        ours = [_synthetic_page(rows, {0: 10, 4: 10}) for rows in pages]
        reference = [_synthetic_page([8, *rows[1:4], 7]) for rows in pages]
        self.assertEqual(compare(reference, ours), status_row(0))

    def test_repeated_table_header_does_not_hide_a_moved_row(self):
        long, short = _synthetic_page([0, 1, 2, 3, 4]), _synthetic_page([0, 1, 2, 3])
        follow, moved = _synthetic_page([0, 1, 2, 5, 6, 7]), _synthetic_page([0, 1, 2, 4, 5, 6, 7], {3: 2})
        row = compare([long, follow], [short, moved])
        self.assertEqual((row['status'], row['page'], row['side'], row['category']), (1, 0, 1, 2))

    def test_table_header_repeated_on_one_side_only(self):
        long, short = _synthetic_page([0, 1, 2, 3, 4]), _synthetic_page([0, 1, 2, 3])
        follow, moved = _synthetic_page([5, 6, 7]), _synthetic_page([0, 4, 5, 6, 7], {1: 2})
        row = compare([long, follow], [short, moved])
        self.assertEqual((row['status'], row['page'], row['side'], row['category']), (1, 0, 1, 2))

    def test_a_note_in_the_place_of_a_moved_line_does_not_hide_it(self):
        row = compare([_synthetic_page([0, 1, 2, 3, 4]), _synthetic_page([5, 6, 7])],
                      [_synthetic_page([0, 1, 2, 3, 9], {4: 9}), _synthetic_page([4, 5, 6, 7])])
        self.assertEqual((row['status'], row['page'], row['side']), (1, 0, 1))

    def test_a_page_without_lines_on_one_side_is_not_comparable(self):
        blank, body = _synthetic_page([]), _synthetic_page([0, 1, 2])
        self.assertEqual(compare([body], [blank]), status_row(4))
        self.assertEqual(compare([blank, body], [body, body]), status_row(4))

    def test_deadline(self):
        page = _synthetic_page([0, 1, 2])
        with self.assertRaises(TimeoutError):
            compare([page], [page], deadline=0)

    def test_stops_loading_after_confirmation(self):
        long, short = _synthetic_page([0, 1, 2, 3]), _synthetic_page([0, 1, 2])
        follow, moved = _synthetic_page([4, 5]), _synthetic_page([3, 4, 5])
        unreadable = (object(), {})
        row = compare([long, follow, unreadable], [short, moved, unreadable])
        self.assertEqual((row['status'], row['page']), (1, 0))

    def test_empty_reference_can_have_blank_leading_pages(self):
        blank, body = _synthetic_page([]), _synthetic_page([0, 1, 2])
        self.assertEqual(compare([blank, body], [blank, body]), status_row(0))
        with self.assertRaisesRegex(ValueError, 'Empty reference'):
            compare([blank, blank], [blank, body])

    def test_bucket_edges_and_exact_public_keys(self):
        cases = [(0, 0), (1.999, 0), (2, 1), (5.999, 1), (6, 2), (13.999, 2),
                 (14, 3), (30, 3), (30.001, 4)]
        for points, expected in cases:
            self.assertEqual(bucket(points), expected)
            self.assertEqual(bucket(-points), expected)
        self.assertIsNone(bucket(None))
        page = _synthetic_page([0, 2])
        result = compare([page], [page])
        self.assertEqual(set(result), {'status', 'page', 'side', 'category', 'script',
                                       'offset_bucket', 'step_category', 'step_bucket'})
        self.assertTrue(all(type(value) is int or value is None for value in result.values()))


if __name__ == '__main__':
    unittest.main()
