import { expect, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import { openXlsx } from '../src/xlsx';
import { implicitFontWorkbook } from './format-fixtures';

test('XLSX sort moves date cells by their stored numbers', async () => {
  const zip = await JSZip.loadAsync(await implicitFontWorkbook());
  const styles = await zip.file('xl/styles.xml')!.async('string');
  zip.file('xl/styles.xml', styles.replace('$#,##0.00', 'm/d/yyyy h:mm'));
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  zip.file('xl/worksheets/sheet1.xml', sheet.replace('<v>120</v>', '<v>46387</v>').replace('<v>250</v>', '<v>46387.604166666664</v>'));
  const book = await openXlsx(await zip.generateAsync({ type: 'uint8array' }));
  try {
    const dates = () => book.handle.rangeCells(0, 'B2:B4').map(row => row[0].input);
    expect(dates()).toEqual(['46387', '46387.604166666664', '80']);
    const validate = spyOn(book.handle, 'validateEdits');
    const sorted = book.sortRange({ version: book.handle.version(), sheet: 'Sales', range: 'A2:C4', keys: [{ column: 'B', order: 'asc' }] });
    expect(sorted.applied).toBe(true);
    const [step] = validate.mock.calls[0][0].steps;
    expect(step.op === 'setCellInputs' && step.inputs.map(row => row[1])).toEqual(['46387', '46387.604166666664', '80']);
    expect(dates()).toEqual(['80', '46387', '46387.604166666664']);
  } finally {
    book.close();
  }
});
