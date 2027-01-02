import type { DisplayList, TextCmd } from '@betteroffice/xlsx';
import { expect, test } from 'bun:test';
import { paintedText, readsRightToLeft, retyped } from './cellReadingOrder';

const cell = { x: 100, y: 20, w: 80, h: 20 };
const painted = (text: string, more: Partial<TextCmd> = {}): TextCmd =>
  ({ op: 'text', text, x: 102, y: 35, fontSize: 11, color: '#000000', align: 'left', ...more });
const hebrew = painted('שלום abc!', { align: 'right', x: 178, rtl: true });

test('typed text reads as its first character does where the cell has no order of its own', () => {
  for (const before of [undefined, painted('plain'), hebrew, painted('1 שלום')]) {
    for (const text of ['שלום abc!', ' שלום', 'مرحبا 12', '\u061c-1!', '\ufdfc 12', '\u060b 12']) expect(readsRightToLeft(text, before)).toBe(true);
    for (const text of ['', 'abc שלום', '1 שלום', '١٢ שלום', '(שלום)', '="שלום"', '-5.5']) expect(readsRightToLeft(text, before)).toBe(false);
  }
});

test('the order a cell sets stays while another text is typed', () => {
  for (const before of ['abc', 'שלום abc!', '']) {
    const leftToRight = painted(before, { readingOrder: 'ltr' });
    for (const text of ['שלום abc!', 'abc', 'مرحبا']) expect(readsRightToLeft(text, leftToRight)).toBe(false);
    const rightToLeft = painted(before, { readingOrder: 'rtl' });
    for (const text of ['שלום', 'abc שלום!']) expect(readsRightToLeft(text, rightToLeft)).toBe(true);
    for (const text of ['abc!', '-5.5']) expect(readsRightToLeft(text, rightToLeft)).toBe(false);
  }
});

test('a retyped cell takes the side of its new text, unless it has one', () => {
  const place = (command: TextCmd) => [command.align ?? 'left', command.x, command.rtl];
  expect(place(retyped(hebrew, 'Total!', cell))).toEqual(['left', 102, false]);
  expect(place(retyped(painted('Total!'), 'שלום abc!', cell))).toEqual(['right', 178, true]);
  expect(place(retyped(hebrew, '1 שלום', cell))).toEqual(['right', 178, false]);
  expect(place(retyped(painted('Total!', { align: 'right', x: 178 }), 'abc', cell))).toEqual(['right', 178, false]);
  expect(place(retyped({ ...hebrew, align: 'left', x: 102 }, 'abc', cell))).toEqual(['left', 102, false]);
  expect(place(retyped(painted('abc', { explicitAlign: true }), 'שלום', cell))).toEqual(['left', 102, true]);
  expect(place(retyped({ ...hebrew, explicitAlign: true }, 'abc', cell))).toEqual(['right', 178, false]);
  expect(place(retyped({ ...hebrew, align: 'center', x: 140 }, 'abc', cell))).toEqual(['center', 140, false]);
  expect(place(retyped(painted('Total!', { rotationDeg: 45, x: 140 }), 'שלום', cell))).toEqual(['left', 140, true]);
  const styled = { ...hebrew, runs: [{ start: 0, end: 4, bold: true, bidiLevel: 1 }] };
  expect(retyped(styled, 'Total!', cell).runs).toBeUndefined();
});

test('the text of a cell is the one anchored in it', () => {
  const beside = painted('a neighbour that runs over the cell', { x: 2, clip: { x: 0, y: 20, w: 180, h: 20 } });
  const list = { commands: [beside, { ...hebrew, ghost: true }, hebrew] } as unknown as DisplayList;
  expect(paintedText(list, cell)).toBe(hebrew);
  expect(paintedText(list, { ...cell, x: 200 })).toBeUndefined();
  expect(paintedText(null, cell)).toBeUndefined();
  // Large letters at the top of a low row have their baseline in the row below.
  const above = painted('abc', { y: 25, clip: { x: 100, y: 0, w: 80, h: 20 } });
  const own = painted('abc', { clip: { x: 0, y: 20, w: 180, h: 20 } });
  expect(paintedText({ commands: [above, own] } as unknown as DisplayList, cell)).toBe(own);
});
