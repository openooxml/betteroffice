import { expect, test } from 'bun:test';
import { openXlsx } from '../src/xlsx';
import { linkedElsewhere } from '../../xlsx/src/wasm/__fixtures__/linkedWorkbook';
import { implicitFontWorkbook } from './format-fixtures';

test('a workbook whose main part has another name reads, takes an edit and saves like any other', async () => {
  const usual = await implicitFontWorkbook();
  const seen: { sheets: string[]; cells: string[][] }[] = [];
  for (const bytes of [usual, await linkedElsewhere(usual)]) {
    const book = await openXlsx(bytes);
    try {
      const sheets = book.outline().items.map(sheet => sheet.name);
      book.writeRanges({ version: book.overview().version, edits: [{ sheet: 'sheet:0', range: 'D9', values: [['typed']] }] });
      const reopened = await openXlsx(await book.export());
      try {
        seen.push({ sheets, cells: reopened.readCells({ sheet: 'sheet:0', range: 'A1:D9' }).cells.map(cell => [cell.a1, cell.displayText]) });
      } finally {
        reopened.close();
      }
    } finally {
      book.close();
    }
  }
  expect(seen[1]).toEqual(seen[0]!);
  expect(seen[0]!.sheets).not.toContain('Wrong');
});
