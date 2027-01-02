import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { linkedElsewhere } from './__fixtures__/linkedWorkbook';
import { initWasm, openWorkbook } from './loader';

const source = new Uint8Array(readFileSync(resolve(import.meta.dir, '../../test-fixtures/sample.xlsx')));

beforeAll(() => initWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, './generated/xlsx_wasm_bg.wasm')))));

test('the workbook that the package links opens whatever its name, and an unlinked one does not', async () => {
  const linked = await linkedElsewhere(source);
  const edited = [source, linked].map((bytes) => {
    const handle = openWorkbook(bytes);
    try {
      const untouched = handle.save();
      handle.editCell(0, 30, 1, 'typed');
      return { untouched, sheets: handle.sheetInfo(), saved: handle.save() };
    } finally {
      handle.dispose();
    }
  });
  expect(edited[1]!.untouched).toEqual(linked);
  expect(edited[1]!.sheets).toEqual(edited[0]!.sheets);
  const [usual, other] = edited.map(({ saved }) => {
    const handle = openWorkbook(saved);
    try {
      return { sheets: handle.sheetInfo(), typed: handle.cell(0, 30, 1).input };
    } finally {
      handle.dispose();
    }
  });
  expect(other).toEqual(usual!);
  expect(other!.typed).toBe('typed');
});
