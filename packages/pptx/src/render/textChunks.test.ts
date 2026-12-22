import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import type { PositionedTextRun } from '../types';
import { fittedPieceDecisions } from './textChunks';

const fixture = JSON.parse(readFileSync(
  new URL('../../../../crates/pptx-raster/tests/fixtures/piece-decisions.json', import.meta.url), 'utf8',
)) as { cases: Array<{ run: PositionedTextRun; decisions: Array<[number, number, number]> | null }> };

const glyphAt = (cluster: number, x: number) => ({ glyphId: cluster + 1, cluster, x, advance: 8, xOffset: 0, yOffset: 0 });

function runBetweenLetters(middle: string, middleSpan: number, onePiece = false): PositionedTextRun {
  const glyphs = [glyphAt(0, 40)];
  for (let index = 0; index < middle.length; index++) glyphs.push(glyphAt(index + 1, onePiece ? 50 + index * 8 : 50 + index * middleSpan));
  const end = onePiece ? 50 + middleSpan : 50 + middle.length * middleSpan;
  glyphs.push(glyphAt(middle.length + 1, end));
  return {
    text: `a${middle}b`, start: 0, end: middle.length + 2, x: 40, width: end + 8 - 40, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000', glyphs,
  } as PositionedTextRun;
}

const CENTERED_CHARS = ['1', '.', ',', ':', ';', '!', '|', "'", '"', '\u2018', '\u2019', '\u201c', '\u201d'];

test('fits the pieces of random runs exactly as the native engine does', () => {
  expect(fixture.cases.length).toBeGreaterThan(300);
  for (const { run, decisions } of fixture.cases) {
    const canvas = fittedPieceDecisions(run, (text) => text.length * 8);
    expect([run.text, canvas?.map(({ start, scale, shift }) => [start, scale, shift]) ?? null]).toEqual([run.text, decisions]);
  }
});

test('a run whose only departure is its JSON decimal rounding is not fitted', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const run = {
    text: 'aTo', start: 0, end: 3, x: 2040, width: 30.3798828125, fontId: 1, fontFamily: 'Corbel', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 2040, 10), glyph(1, 2050, 10.3798828125), glyph(2, 2060.38, 10)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(run, (text) => text.length * 8)).toBeNull();
  run.glyphs[1].x = 2051;
  run.glyphs[2].x = 2061.3798828125;
  expect(fittedPieceDecisions(run, (text) => text.length * 8)?.map(({ start }) => start)).toEqual([0, 1]);
});

test('a glyph inside a cluster never departs, and rounding at large x is not a departure', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const run = {
    text: 'ab', start: 0, end: 2, x: Math.fround(1039.4), width: Math.fround(24.78), fontId: 1, fontFamily: 'Corbel', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, Math.fround(1039.4), Math.fround(8.39)), glyph(0, Math.fround(1047.7902), Math.fround(8.39)), glyph(1, Math.fround(1056.1801), Math.fround(8.39))],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(run, (text) => text.length * 8)).toBeNull();
});

test('a run whose clusters run backwards is not fitted', () => {
  const glyph = (cluster: number, x: number) => ({ glyphId: cluster + 1, cluster, x, advance: 8, xOffset: 0, yOffset: 0 });
  const run = {
    text: '\u05d0\u05d1\u05d2', start: 0, end: 3, x: 40, width: 27, fontId: 1, fontFamily: 'Corbel', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000', glyphs: [glyph(2, 40), glyph(1, 49), glyph(0, 58)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(run, (text) => text.length * 8)).toBeNull();
});

test('a piece laid out on stored widths stretches up to 1.45, past the word-fit limit of 1.33', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const run = (span: number) => ({
    text: 'ab', start: 0, end: 2, x: 40, width: span + 8, fontId: 1, fontFamily: 'Corbel', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 40 + span, 8)],
  } as PositionedTextRun);
  const [wide] = fittedPieceDecisions(run(11.2), (text) => text.length * 8)!;
  expect(wide!.scale).toBeCloseTo(1.4, 5);
  const [tooWide] = fittedPieceDecisions(run(12), (text) => text.length * 8)!;
  expect(tooWide!.scale).toBe(1);
});

test('a piece wider than its stored width narrows to half before it is left to overlap', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const run = (span: number) => ({
    text: 'Al', start: 0, end: 2, x: 40, width: span + 8, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 14.54), glyph(1, 40 + span, 8)],
  } as PositionedTextRun);
  const measure = (text: string) => text === 'A' ? 14.54 : 8;
  expect(fittedPieceDecisions(run(10.72), measure)![0]!.scale).toBeCloseTo(0.737, 3);
  expect(fittedPieceDecisions(run(7), measure)![0]!.scale).toBe(1);
});

test('letters are stretched, and a 1 and a full stop are centered in a wider slot', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const run = {
    text: 'il1.a', start: 0, end: 5, x: 40, width: 50, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 50, 8), glyph(2, 60, 8), glyph(3, 70, 8), glyph(4, 80, 8)],
  } as PositionedTextRun;
  const pieces = fittedPieceDecisions(run, (text) => text.length * 8)!;
  expect(pieces.map(({ start, scale, shift }) => ({ start, scale: Number(scale.toFixed(6)), shift: Number(shift.toFixed(6)) }))).toEqual([
    { start: 0, scale: 1.25, shift: 0 }, { start: 1, scale: 1.25, shift: 0 }, { start: 2, scale: 1, shift: 1 },
    { start: 3, scale: 1, shift: 1 }, { start: 4, scale: 1.25, shift: 0 },
  ]);
});

test('a piece ending in a space keeps its width where the same letter without it narrows', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const withSpace = {
    text: 'aI  b', start: 0, end: 5, x: 40, width: 34, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 50, 8), glyph(2, 58, 0), glyph(3, 58.5, 0), glyph(4, 66, 8)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(withSpace, (text) => text.length * 8)).toEqual([
    { start: 0, scale: 1.25, shift: 0 }, { start: 1, scale: 1, shift: 0 },
    { start: 3, scale: 0.9375, shift: 0 }, { start: 4, scale: 1, shift: 0 },
  ]);
  const withoutSpace = {
    text: 'aIb', start: 0, end: 3, x: 40, width: 22.25, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 50, 8), glyph(2, 54.25, 8)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(withoutSpace, (text) => text.length * 8)).toEqual([
    { start: 0, scale: 1.25, shift: 0 }, { start: 1, scale: 0.53125, shift: 0 }, { start: 2, scale: 1, shift: 0 },
  ]);
});

test('a two-character piece keeps its width where a single character narrows at the same ratio', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const pair = {
    text: 'axWb', start: 0, end: 4, x: 40, width: 29.04, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 50, 8), glyph(2, 58, 8), glyph(3, 61.04, 8)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(pair, (text) => text.length * 8)).toEqual([
    { start: 0, scale: 1.25, shift: 0 }, { start: 1, scale: 1, shift: 0 }, { start: 3, scale: 1, shift: 0 },
  ]);
  const single = {
    text: 'aWb', start: 0, end: 3, x: 40, width: 23.52, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 50, 8), glyph(2, 55.52, 8)],
  } as PositionedTextRun;
  const pieces = fittedPieceDecisions(single, (text) => text.length * 8)!;
  expect(pieces.map(({ start }) => start)).toEqual([0, 1, 2]);
  expect(pieces[0]!.scale).toBe(1.25);
  expect(pieces[1]!.scale).toBeCloseTo(0.69, 5);
  expect(pieces[2]!.scale).toBe(1);
});

test('a piece of several centered characters is stretched, and a lone 1 is centered', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const several = {
    text: '1|a', start: 0, end: 3, x: 40, width: 30, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 48, 8), glyph(2, 62, 8)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(several, (text) => text.length * 8)).toEqual([
    { start: 0, scale: 1.375, shift: 0 }, { start: 2, scale: 1, shift: 0 },
  ]);
  const lone = {
    text: '1a', start: 0, end: 2, x: 40, width: 19, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000',
    glyphs: [glyph(0, 40, 8), glyph(1, 51, 8)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(lone, (text) => text.length * 8)).toEqual([
    { start: 0, scale: 1, shift: 1.5 }, { start: 1, scale: 1, shift: 0 },
  ]);
});

test('the last piece keeps its width where a middle piece narrows to 0.6', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const run = {
    text: 'aa', start: 0, end: 2, x: 40, width: 12, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000', glyphs: [glyph(0, 40, 8), glyph(1, 46, 8)],
  } as PositionedTextRun;
  expect(fittedPieceDecisions(run, (text) => text.length * 10)).toEqual([
    { start: 0, scale: 0.6, shift: 0 }, { start: 1, scale: 1, shift: 0 },
  ]);
});

test('centered single pieces stay whole below three quarters of their width, and letters narrow to the slot', () => {
  const measure = (text: string) => text.length * 8;
  for (const ratio of [0.5, 0.6, 0.7, 0.74]) {
    for (const character of CENTERED_CHARS) {
      const pieces = fittedPieceDecisions(runBetweenLetters(character, ratio * 8), measure)!;
      expect(pieces.map(({ start }) => start)).toEqual([0, 1, 2]);
      expect(pieces[1]!.scale).toBe(1);
    }
    for (const character of ['W', 'm', 'i', 'l']) {
      const pieces = fittedPieceDecisions(runBetweenLetters(character, ratio * 8), measure)!;
      expect(pieces[1]!.scale).toBeCloseTo(ratio, 5);
    }
    const dots = fittedPieceDecisions(runBetweenLetters('...', ratio * 8), measure)!;
    expect(dots.map(({ start, scale }) => [start, scale])).toEqual([[0, 1.25], [1, 1], [2, 1], [3, 1], [4, 1]]);
    const ones = fittedPieceDecisions(runBetweenLetters('11', ratio * 16, true), measure)!;
    expect(ones.map(({ start, scale }) => [start, scale])).toEqual([[0, 1.25], [1, 1], [3, 1]]);
  }
});

test('centered single pieces are centered in a wider slot, and i and l are stretched', () => {
  const measure = (text: string) => text.length * 8;
  for (const character of CENTERED_CHARS) {
    const pieces = fittedPieceDecisions(runBetweenLetters(character, 10), measure)!;
    expect(pieces[1]).toEqual({ start: 1, scale: 1, shift: 1 });
  }
  for (const character of ['i', 'l']) {
    const pieces = fittedPieceDecisions(runBetweenLetters(character, 10), measure)!;
    expect(pieces[1]).toEqual({ start: 1, scale: 1.25, shift: 0 });
  }
});

test('a 1 keeps its own width in a wider slot', () => {
  const glyph = (cluster: number, x: number, advance: number) => ({ glyphId: cluster + 1, cluster, x, advance, xOffset: 0, yOffset: 0 });
  const run = (next: number, width: number) => ({
    text: '1a', start: 0, end: 2, x: 40, width, fontId: 1, fontFamily: 'Franklin Gothic Book', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000', glyphs: [glyph(0, 40, 8), glyph(1, next, 8)],
  } as PositionedTextRun);
  const wide = fittedPieceDecisions(run(52, 20), (text) => text === '1' ? 10 : text === '0' ? 9 : text.length * 8)!;
  expect(wide.map(({ start, scale, shift }) => ({ start, scale, shift }))).toEqual([
    { start: 0, scale: 1, shift: 1 }, { start: 1, scale: 1, shift: 0 },
  ]);
  const narrow = fittedPieceDecisions(run(46, 14), (text) => text === '1' ? 5 : text === '0' ? 10 : text.length * 8)!;
  expect(narrow.map(({ start, scale, shift }) => ({ start, scale, shift }))).toEqual([
    { start: 0, scale: 1, shift: 0.5 }, { start: 1, scale: 1, shift: 0 },
  ]);
});
