import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { delocalizeFormula, initWasm, localizeFormula } from '../index';
import type { XlsxReadResult } from '../edits';
import { createTestWorkbookSession, numbersWorkbook } from '../session/testHelpers';
import type { FormulaLanguageOptions } from './formulaLanguage';
import { openWorkbook, type WorkbookHandle } from './loader';

beforeAll(async () => {
  await initWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, './generated/xlsx_wasm_bg.wasm'))));
});

test('translates formulas to and from Dutch', () => {
  const english = '=IF(A1>1.5,SUM({1,2;3,4}),"SUM(1,5)")&#N/A';
  const dutch = '=ALS(A1>1,5;SOM({1\\2;3\\4});"SUM(1,5)")&#N/B';
  expect(localizeFormula(english, 'nl-NL')).toBe(dutch);
  expect(delocalizeFormula(dutch, 'nl-NL')).toBe(english);
});

test('leaves unfinished formulas and other languages alone', () => {
  expect(delocalizeFormula('=SOM(A1;', 'nl')).toBe('=SOM(A1;');
  expect(localizeFormula('=SUM(A1,', 'nl')).toBe('=SUM(A1,');
  expect(localizeFormula('=SUM(A1,1.5)', 'en-US')).toBe('=SUM(A1,1.5)');
});

const counted = async () => {
  const book = openWorkbook(await numbersWorkbook(3));
  book.editCell(0, 0, 3, '=COUNTIF(A1:A3,">0,5")');
  const saved = book.save();
  book.dispose();
  return saved;
};
const read = { ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'D1' } }] };
const shown = (result: XlsxReadResult) => result.ok && result.ranges[0].cells[0][0].displayText;

test('reads conditions in the language formulas are shown in from the first calculation on', async () => {
  const bytes = await counted();
  const count = (book: WorkbookHandle) => {
    try { return shown(book.readCells(read)); } finally { book.dispose(); }
  };
  expect(count(openWorkbook(bytes))).toBe('0');
  const calculation = { nowSerial: 45000, randSeed: 7 };
  const ways: FormulaLanguageOptions[] = [{}, { calculation }, { recalculate: 'stale' },
    { recalculate: 'stale', calculation }, { collaborative: true, clientId: 7 }];
  for (const options of ways) {
    options.formulaLocale = 'nl';
    expect(count(openWorkbook(bytes, options))).toBe('2');
    options.formulaLocale = 'de';
    expect(count(openWorkbook(bytes, options))).toBe('0');
  }
  const language: FormulaLanguageOptions = { formulaLocale: 'nl' };
  const viewport = { width: 800, height: 600, zoom: 1, dpr: 1, requestGeneration: 1,
    formatConventions: { decimal: '.', group: ',', formulaLocale: 'nl' } };
  for (const options of [language, { initialViewport: viewport }]) {
    const session = await createTestWorkbookSession(bytes, undefined, options);
    try {
      expect(shown(await session.call.readCells(read))).toBe('2');
      expect(session.state.dirty).toBe(false);
      expect(Buffer.from(await session.save()).equals(bytes)).toBe(true);
    } finally { await session.dispose(); }
  }
});
