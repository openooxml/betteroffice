import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { delocalizeFormula, initWasm, localizeFormula } from '../index';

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
