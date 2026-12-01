import { expect, test } from 'bun:test';
import type { DocxEchoGlyphSet } from './residentCommandProtocol';
import { echoAutoSpace, echoRound3, indexEchoGlyphSet, leadingWordWidth, outlineBounds, placeEchoFaceGlyphs, placeEchoGlyphs, widenF32 } from './residentEchoGlyphs';

function glyphSet(overrides: Partial<DocxEchoGlyphSet> = {}): DocxEchoGlyphSet {
  const alphabet = 'AVabx ';
  return { key: 'k', fontId: 1, alphabet, horizontal: Math.fround(Math.fround(960 / 72) / 2048),
    glyphIds: [...alphabet].map((char) => char.charCodeAt(0)), advances: [1366, 1366, 1139, 1139, 1024, 569],
    kerning: [[0, 1, -152]], unsafePairs: [[2, 4]], outlines: {}, ...overrides };
}

test('echo placement sums f32 advances in f64 and rounds pens as the engine does', () => {
  const glyphs = indexEchoGlyphSet(glyphSet());
  const origin = 1417 / 15;
  const h = glyphs.set.horizontal;
  const advances = [Math.fround((1366 - 152) * h), Math.fround(1366 * h), Math.fround(1139 * h)].map(widenF32);
  const placed = placeEchoGlyphs(glyphs, 'AVa', '', origin)!;
  expect(placed.advances).toEqual(advances);
  expect(placed.glyphIds).toEqual([65, 86, 97]);
  expect(placed.xs).toEqual([echoRound3(origin), echoRound3(origin + advances[0]!),
    echoRound3(origin + advances[0]! + advances[1]!)]);
  expect(placed.end).toBe(origin + advances[0]! + advances[1]! + advances[2]!);
});

test('echo placement scales by the exact f32 the shortest JSON decimal stands for', () => {
  const glyphs = indexEchoGlyphSet(glyphSet({ horizontal: 0.0065104165 }));
  expect(glyphs.horizontal).toBe(Math.fround(0.0065104165));
  expect(glyphs.horizontal).not.toBe(0.0065104165);
  expect(placeEchoGlyphs(glyphs, 'a', '', 0)!.advances).toEqual([widenF32(Math.fround(1139 * Math.fround(0.0065104165)))]);
});

test('echo placement kerns the line end with the character after the line', () => {
  const glyphs = indexEchoGlyphSet(glyphSet());
  expect(placeEchoGlyphs(glyphs, 'A', 'V', 0)!.advances).toEqual([widenF32(Math.fround(1214 * glyphs.horizontal))]);
  expect(placeEchoGlyphs(glyphs, 'A', '', 0)!.advances).toEqual([widenF32(Math.fround(1366 * glyphs.horizontal))]);
});

test('echo placement declines characters and pairs the glyph set cannot place', () => {
  const glyphs = indexEchoGlyphSet(glyphSet());
  expect(placeEchoGlyphs(glyphs, 'ab', '', 0)).toBeDefined();
  expect(placeEchoGlyphs(glyphs, 'aZ', '', 0)).toBeUndefined();
  expect(placeEchoGlyphs(glyphs, 'ax', '', 0)).toBeUndefined();
  expect(placeEchoGlyphs(glyphs, 'a', 'x', 0)).toBeUndefined();
  expect(placeEchoGlyphs(glyphs, 'a', 'é', 0)).toBeUndefined();
  expect(placeEchoGlyphs(indexEchoGlyphSet(glyphSet({ glyphIds: [65, 86, 0, 98, 120, 32] })), 'a', '', 0)).toBeUndefined();
});

test('echo placement declines kerning that moves a later glyph outside the original ink band', () => {
  const glyphs = indexEchoGlyphSet(glyphSet({ horizontal: 0.01, advances: [1000, 1000, 1000, 1000, 1000, 1000],
    kerning: [[3, 4, -3000]], unsafePairs: [] }));
  expect(placeEchoGlyphs(glyphs, 'ab', '', 96)?.xs).toEqual([96, 106]);
  expect(placeEchoGlyphs(glyphs, 'abx', '', 96)).toBeUndefined();
});

test('f32 widths widen to the shortest decimal that names them, as layout widens them', () => {
  expect(widenF32(Math.fround(0.1))).toBe(0.1);
  expect(widenF32(Math.fround(7.415365))).toBe(7.415365);
  expect(widenF32(10)).toBe(10);
  for (const units of [569, 1024, 1139, 1479]) {
    const value = Math.fround(units * Math.fround(Math.fround(960 / 72) / 2048));
    expect(Math.fround(widenF32(value))).toBe(value);
  }
});

test('echo rounding rounds halves away from zero and never yields negative zero', () => {
  expect(echoRound3(0.0625)).toBe(0.063);
  expect(echoRound3(-0.0625)).toBe(-0.063);
  expect(Object.is(echoRound3(-0.0001), 0)).toBe(true);
});

test('leading word width stops at the first character a break can follow', () => {
  expect(leadingWordWidth('ab1 cd', [1, 2, 4, 8, 16, 32])).toBe(7);
  // Hangul breaks between any two syllables; a leading mark moves at least itself
  expect(leadingWordWidth('가나다', [3, 5, 7])).toBe(3);
  expect(leadingWordWidth('-ab', [1, 2, 4])).toBe(1);
  expect(leadingWordWidth('ab가', [1, 2, 4])).toBe(3);
  // a leading space hangs past the line above, so nothing is sure to stay
  expect(leadingWordWidth(' ab', [1, 2, 4])).toBe(0);
  expect(leadingWordWidth('', [])).toBe(0);
});

test('outline bounds cover every point and control point', () => {
  expect(outlineBounds(JSON.stringify({ upem: 1000, cmds: [{ t: 'M', x: 10, y: -20 },
    { t: 'Q', cx: 50, cy: 800, x: 90, y: 0 }, { t: 'Z' }] })))
    .toEqual({ upem: 1000, xMin: 10, xMax: 90, yMin: -20, yMax: 800 });
  expect(outlineBounds(JSON.stringify({ upem: 1000, cmds: [] }))).toBeUndefined();
});

test('mixed-font placement declines letter spacing that moves the pen left, as single-font placement does', () => {
  const latin = indexEchoGlyphSet(glyphSet());
  const line = (letterSpacing: number) => ({ sets: [latin], charFaces: [0, 0, 0], size: 13, letterSpacing: Math.fround(letterSpacing) });
  const narrow = widenF32(Math.fround(1139 * latin.set.horizontal));
  expect(placeEchoFaceGlyphs(line(-1), 'aab', '', 10)!.end).toBeLessThan(10 + 3 * narrow);
  expect(placeEchoFaceGlyphs(line(-narrow - 1), 'aab', '', 10)).toBeUndefined();
});

test('echo auto-spacing skips fullwidth punctuation and matches the engine for letters, digits and currency', () => {
  for (const punctuation of '（：［｛') {
    expect(echoAutoSpace(punctuation, 'a', 12)).toBe(0);
    expect(echoAutoSpace('1', punctuation, 12)).toBe(0);
  }
  for (const eastAsian of 'Ａａ１￦') {
    expect(echoAutoSpace(eastAsian, 'a', 12)).toBe(3);
    expect(echoAutoSpace('1', eastAsian, 12)).toBe(3);
  }
});
