import { expect, test } from 'bun:test';
import { capturePageExtent, extentMatches, validatePageBounds } from './page-bounds';
import { MAX_LOCAL_REFERENCE_PAGES } from './reference.mjs';

const a4 = { width_pt: 595.25, height_pt: 842, width_px: 1241, height_px: 1755 };
const letter = { width_pt: 612, height_pt: 792, width_px: 1275, height_px: 1650 };
const profile = (pages = [a4]) => ({ kind: 'office-page-bounds', pages });

test('raises the page limit only for explicit local profiles', () => {
  const long = profile(Array.from({ length: MAX_LOCAL_REFERENCE_PAGES }, () => a4));
  expect(() => validatePageBounds(long)).toThrow('Invalid Office page bounds profile');
  expect(validatePageBounds(long, MAX_LOCAL_REFERENCE_PAGES)?.pages).toHaveLength(5000);
  expect(() => validatePageBounds(profile([...long.pages, a4]), MAX_LOCAL_REFERENCE_PAGES))
    .toThrow('Invalid Office page bounds profile');
});

test('uses the recorded PDF extent for one-pixel A4 canvas differences', () => {
  const bounds = validatePageBounds(profile());
  expect(capturePageExtent(bounds, 0, 1240, 1754)).toEqual({
    page: 1,
    raw: { width_px: 1240, height_px: 1754 },
    output: { width_px: 1241, height_px: 1755 },
    adjustment: 'office-page-bounds',
  });
  expect(capturePageExtent(bounds, 0, 1242, 1756).output).toEqual({
    width_px: 1241,
    height_px: 1755,
  });
});

test('leaves matching Letter pages and captures without a profile unchanged', () => {
  for (const bounds of [validatePageBounds(profile([letter])), null]) {
    const extent = capturePageExtent(bounds, 0, 1275, 1650);
    expect(extent.output).toEqual(extent.raw);
    expect(extent.adjustment).toBe('none');
  }
  expect(validatePageBounds(undefined)).toBeNull();
  expect(validatePageBounds(null)).toBeNull();
});

test('preserves extra actual pages at native size', () => {
  const extent = capturePageExtent(validatePageBounds(profile()), 1, 2550, 1650);
  expect(extent).toEqual({
    page: 2,
    raw: { width_px: 2550, height_px: 1650 },
    output: { width_px: 2550, height_px: 1650 },
    adjustment: 'none',
  });
});

test('supports long DOCX references and preserves pages beyond the reference limit', () => {
  for (const count of [101, 179, 182, 250]) {
    const bounds = validatePageBounds(profile(Array.from({ length: count }, () => a4)));
    expect(bounds?.pages).toHaveLength(count);
    expect(capturePageExtent(bounds, count - 1, 1240, 1754).output).toEqual({
      width_px: 1241,
      height_px: 1755,
    });
    expect(capturePageExtent(bounds, count, 1275, 1650)).toMatchObject({
      page: count + 1,
      output: { width_px: 1275, height_px: 1650 },
      adjustment: 'none',
    });
  }
});

test('preserves native bounds for larger geometry differences on either axis', () => {
  const bounds = validatePageBounds(profile());
  for (const [width, height] of [
    [1239, 1755],
    [1243, 1755],
    [1241, 1753],
    [1241, 1757],
    [1755, 1241],
  ]) {
    expect(capturePageExtent(bounds, 0, width, height)).toEqual({
      page: 1,
      raw: { width_px: width, height_px: height },
      output: { width_px: width, height_px: height },
      adjustment: 'none',
    });
  }
});

test('validates physical sizes and exact 150-DPI raster extents', () => {
  for (const page of [
    { ...a4, width_pt: NaN },
    { ...a4, height_pt: Infinity },
    { ...a4, width_pt: 0 },
    { ...a4, height_pt: -1 },
    { ...a4, width_pt: 10000 },
    { ...a4, width_px: 0 },
    { ...a4, height_px: 1755.5 },
    { ...a4, width_px: 8193 },
    { ...a4, width_px: 1240 },
    { ...a4, height_px: 1754 },
    { ...letter, width_px: 1224, height_px: 1584 },
  ]) {
    expect(() => validatePageBounds(profile([page]))).toThrow('150 DPI');
  }
  const fractional = { width_pt: 600.01, height_pt: 800.01, width_px: 1251, height_px: 1667 };
  expect(validatePageBounds(profile([fractional]))?.pages).toEqual([fractional]);
});

test('rejects unknown or malformed profiles and excessive page counts', () => {
  for (const value of [
    false,
    'office-page-bounds',
    {},
    { kind: 'other', pages: [a4] },
    { kind: 'office-page-bounds', pages: null },
    profile([]),
    profile(Array.from({ length: 251 }, () => a4)),
  ]) {
    expect(() => validatePageBounds(value)).toThrow('Invalid Office page bounds profile');
  }
  expect(() => validatePageBounds({ kind: 'office-page-bounds', pages: [null] })).toThrow(
    '150 DPI'
  );
  expect(validatePageBounds(profile(Array.from({ length: 100 }, () => a4)))?.pages).toHaveLength(100);
});

test('rejects invalid page indices and native canvas dimensions', () => {
  for (const [index, width, height] of [
    [-1, 1275, 1650],
    [0.5, 1275, 1650],
    [0, 0, 1650],
    [0, 1275, Infinity],
  ]) {
    expect(() => capturePageExtent(null, index, width, height)).toThrow('native canvas');
  }
});

test('uses the reference bounds at the same index in a mixed-orientation capture', () => {
  const landscape = { width_pt: 842, height_pt: 595.25, width_px: 1755, height_px: 1241 };
  const bounds = validatePageBounds(profile([a4, landscape]));
  expect(capturePageExtent(bounds, 0, 1240, 1755).adjustment).toBe('office-page-bounds');
  expect(capturePageExtent(bounds, 1, 1240, 1755)).toMatchObject({
    page: 2,
    output: { width_px: 1240, height_px: 1755 },
    adjustment: 'none',
  });
});

test('matches canvas extents within one pixel of the recorded page', () => {
  const bounds = validatePageBounds(profile([a4, letter]));
  expect(extentMatches(bounds, 0, 1240, 1756)).toBe(true);
  expect(extentMatches(bounds, 1, 1241, 1755)).toBe(false);
  expect(extentMatches(bounds, 2, 10, 10)).toBe(true);
  expect(extentMatches(null, 0, 10, 10)).toBe(true);
});
