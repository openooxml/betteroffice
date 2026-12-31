import { expect, test } from 'bun:test';
import JSZip from 'jszip';
import { openXlsx } from '../src/xlsx';
import { implicitFontWorkbook } from './format-fixtures';

const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PIXEL = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

test('XLSX sort leaves rows with a picture in a cell and moves the ones beside them', async () => {
  const zip = await JSZip.loadAsync(await implicitFontWorkbook());
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  const cell = '<c r="C2" s="1"><v>50</v></c>';
  expect(sheet).toContain(cell);
  zip.file('xl/worksheets/sheet1.xml', sheet.replace(cell, '<c r="C2" s="1" t="e" vm="1"><v>#VALUE!</v></c>'));
  zip.file('xl/metadata.xml', '<metadata><metadataTypes><metadataType name="XLRICHVALUE"/></metadataTypes><futureMetadata name="XLRICHVALUE"><bk><extLst><ext><rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>');
  zip.file('xl/richData/rdrichvalue.xml', '<rvData><rv s="0"><v>0</v><v>5</v></rv></rvData>');
  zip.file('xl/richData/rdrichvaluestructure.xml', '<rvStructures><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>');
  zip.file('xl/richData/richValueRel.xml', `<richValueRels xmlns:r="${RELATIONS}"><rel r:id="rId1"/></richValueRels>`);
  zip.file('xl/richData/_rels/richValueRel.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RELATIONS}/image" Target="../media/image1.png"/></Relationships>`);
  zip.file('xl/media/image1.png', PIXEL, { base64: true });
  const book = await openXlsx(await zip.generateAsync({ type: 'uint8array' }));
  try {
    const names = () => book.handle.rangeCells(0, 'A2:A4').map(([cell]) => cell.input);
    const before = names();
    const sort = (range: string, order: 'asc' | 'desc') => book.sortRange({ version: book.handle.version(), sheet: 'Sales', range, keys: [{ column: 'A', order }] });
    const moves = [...before].sort()[0] === before[0] ? 'desc' : 'asc';
    expect(() => sort('A2:C4', moves)).toThrow('Cells with pictures stay where they are.');
    expect(names()).toEqual(before);
    expect(sort('A2:B4', moves).applied).toBe(true);
    expect(names()).not.toEqual(before);
    ['1', '3', '2'].forEach((input, row) => book.handle.editCell(0, row + 1, 0, input));
    expect(sort('A2:C4', 'asc').applied).toBe(true);
    expect(names()).toEqual(['1', '2', '3']);
    expect(book.handle.rangeCells(0, 'C2')[0][0].isPicture).toBe(true);
    const saved = await JSZip.loadAsync(await book.export());
    expect(await saved.file('xl/worksheets/sheet1.xml')!.async('string')).toMatch(/<c r="C2"[^>]* vm="1"/);
  } finally {
    book.close();
  }
});
