import { expect, test } from 'bun:test';
import { cellScriptFamilies, cellScriptFontKey, type CellScriptFamilies } from '@betteroffice/shared/office-session/xlsxScriptFonts';
import { fontString } from './fontString';

test('keeps the original cell font stack for CJK punctuation', () => {
  const style = { fontFamily: 'Calibri', bold: false, italic: false };
  const families = new Map([
    [cellScriptFontKey({ ...style, script: 'cjk-sc' }), 'Noto Sans SC'],
    [cellScriptFontKey({ ...style, script: 'hebrew' }), 'Noto Sans Hebrew'],
  ]);
  const resolve: CellScriptFamilies = (cmd) => cellScriptFamilies(cmd, families);
  const cell = { op: 'text', x: 0, y: 0, color: '#000000', fontSize: 12, ...style } as const;
  for (const text of ['。', '（注）']) {
    expect(fontString({ ...cell, text }, resolve)).toBe('16px "Calibri", sans-serif');
  }
  expect(fontString({ ...cell, text: 'שלום。' }, resolve)).toBe('16px "Calibri", "Noto Sans Hebrew", sans-serif');
});

test('adds Noto Naskh Arabic to the Arial font stack for Arabic text', () => {
  const style = { fontFamily: 'Arial', bold: false, italic: false };
  const families = new Map([[cellScriptFontKey({ ...style, script: 'arabic' }), 'Noto Naskh Arabic']]);
  const cell = { op: 'text', x: 0, y: 0, color: '#000000', fontSize: 12, text: 'مرحبا', ...style } as const;
  expect(fontString(cell, (cmd) => cellScriptFamilies(cmd, families))).toBe('16px "Arial", "Noto Naskh Arabic", sans-serif');
});
