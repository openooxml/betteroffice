import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { beforeAll, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { initWasm, openWorkbook } from '@betteroffice/xlsx-native';
import type { XlsxPdfOptions } from '../native-extras-types';

const raw = require('./index.js') as typeof import('./index.js');
let bytes: Uint8Array;

beforeAll(async () => {
  await initWasm();
  const zip = new JSZip();
  const parts: Record<string, string> = JSON.parse(readFileSync(new URL('../xlsx-pdf.json', import.meta.url), 'utf8'));
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml);
  bytes = await zip.generateAsync({ type: 'uint8array' });
});

function readPages(bytes: Uint8Array) {
  const pdf = Buffer.from(bytes).toString('latin1');
  expect(pdf.startsWith('%PDF-')).toBe(true);
  expect(pdf.trimEnd().endsWith('%%EOF')).toBe(true);
  const codes = new Map<string, string>();
  for (const [, code, unicode] of pdf.matchAll(/<([0-9a-f]{4})> <([0-9a-f]{4})>/gi)) {
    codes.set(code.toUpperCase(), String.fromCharCode(parseInt(unicode, 16)));
  }
  return [...pdf.matchAll(/\/Contents (\d+) 0 R/g)].map(([, id]) => {
    const stream = pdf.split('\n' + id + ' 0 obj\n')[1].split('\nstream\n')[1].split('\nendstream')[0];
    const operators = inflateSync(Buffer.from(stream, 'latin1')).toString('ascii');
    const text = [...operators.matchAll(/<([0-9A-F]{4})>/g)].map(([, code]) => codes.get(code)).join('');
    return { operators, text };
  });
}

test('native XLSX prints conditional colour, cell text and page numbers in the footer', async () => {
  const book = openWorkbook(bytes);
  try {
    const options: XlsxPdfOptions = {
      sheets: [0], title: 'Sales', author: 'Ada', fileName: 'BOOK', date: 'DEC', time: 'NOON',
    };
    const result = await book.exportPdf!(JSON.stringify(options));
    expect(Buffer.isBuffer(result.bytes)).toBe(true);
    expect(result.pageSources).toEqual([{ sheet: 0, page: 0 }, { sheet: 0, page: 1 }]);
    const pdf = Buffer.from(result.bytes).toString('latin1');
    expect(pdf).toContain('/Title (Sales)');
    expect(pdf).toContain('/Author (Ada)');
    expect(pdf).toContain('/FontFile');
    const pages = readPages(result.bytes);
    expect(pages).toHaveLength(2);
    expect(pages[0].operators).toContain('0 1 0 rg');
    expect(pages[0].text).toContain('LABEL');
    expect(pages[1].text).not.toContain('LABEL');
    for (const [index, page] of pages.entries()) {
      expect(page.text).toContain('BOOK/' + (index + 1) + '/2');
      expect(page.text).toContain('DEC/NOON');
    }
  } finally {
    book.dispose();
  }
});

test('native XLSX prints the edited sheets in workbook order and indexes warnings in PDF order', async () => {
  const book = openWorkbook(bytes);
  const pdf = (options: XlsxPdfOptions) => book.exportPdf!(JSON.stringify(options));
  try {
    book.editCell(2, 0, 0, 'EDITED');
    const visible = await pdf({});
    expect(visible.pageSources).toEqual([{ sheet: 0, page: 0 }, { sheet: 0, page: 1 }, { sheet: 2, page: 0 }]);
    expect(visible.warnings).toContainEqual({ page: 2, kind: 'cell_comments_unsupported', name: null });
    const sheets = [2, 1, 2];
    expect((await pdf({ sheets })).pageSources).toEqual([{ sheet: 2, page: 0 }]);
    const both = await pdf({ sheets, includeHidden: true });
    expect(both.pageSources).toEqual([{ sheet: 1, page: 0 }, { sheet: 2, page: 0 }]);
    expect(both.warnings).toContainEqual({ page: 1, kind: 'cell_comments_unsupported', name: null });
    const pages = readPages(both.bytes);
    expect(pages).toHaveLength(2);
    expect(pages[0].text).toContain('HIDDEN');
    expect(pages[1].text).toContain('EDITED');
  } finally {
    book.dispose();
  }
  await expect(pdf({})).rejects.toThrow('disposed');
});

test('native XLSX rejects bad PDF options and limits without losing the workbook', () => {
  const document = raw.XlsxDocument.open(bytes);
  try {
    const pdf = (json: string) => document.exportPdf(json);
    for (const json of ['{', 'null', '[]', '{"sheets":null}', '{"includeHidden":1}', '{"title":false}',
      '{"author":null}', '{"fileName":0}', '{"date":true}', '{"time":[]}', '{"maxBytes":-1}',
      '{"maxPages":null}', '{"maxPages":1.5}', '{"extra":true}', JSON.stringify({ title: 'X'.repeat(65_537) })]) {
      expect(() => pdf(json)).toThrow('pdf-invalid:');
    }
    for (const sheets of [[], [1], [3], [-1], [true], ['0'], [0.5], [2 ** 32]]) {
      expect(() => pdf(JSON.stringify({ sheets }))).toThrow('pdf-invalid:');
    }
    expect(() => pdf('{"maxPages":2}')).toThrow('pdf-resource-limit:');
    expect(() => pdf('{"maxBytes":64}')).toThrow('pdf-resource-limit:');
    expect(readPages(pdf('{"maxPages":3,"maxBytes":10000000}').bytes)).toHaveLength(3);
  } finally {
    document.free();
  }
  expect(() => document.exportPdf('{')).toThrow('XlsxDocument was freed');
});

test('native XLSX reports the per-page glyph limit as a resource limit', async () => {
  const zip = await JSZip.loadAsync(bytes);
  const rows = Array.from({ length: 8 }, (_, i) =>
    `<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is><t>${'W'.repeat(32767)}</t></is></c><c r="B${i + 1}"><v>1</v></c></row>`,
  );
  zip.file('xl/worksheets/sheet1.xml',
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.join('')}</sheetData></worksheet>`);
  const document = raw.XlsxDocument.open(await zip.generateAsync({ type: 'uint8array' }));
  try {
    expect(() => document.exportPdf('{"sheets":[0],"maxPages":1}'))
      .toThrow(/pdf-resource-limit:.*PDF glyph limit exceeded/);
  } finally {
    document.free();
  }
});

test('native XLSX rejects a selected chart sheet before laying out earlier sheets', async () => {
  const zip = await JSZip.loadAsync(bytes);
  const path = 'xl/_rels/workbook.xml.rels';
  const rels = await zip.file(path)!.async('string');
  zip.file(path, rels.replace('worksheet" Target="worksheets/sheet3.xml', 'chartsheet" Target="worksheets/sheet3.xml'));
  zip.file('xl/worksheets/sheet3.xml', '<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>');
  const document = raw.XlsxDocument.open(await zip.generateAsync({ type: 'uint8array' }));
  try {
    expect(() => document.exportPdf('{"sheets":[0,2],"maxPages":1}'))
      .toThrow(/pdf-invalid:.*selected sheet is not a worksheet/);
  } finally {
    document.free();
  }
});

test('XLSX PDF warning kinds match the Python stub', () => {
  const stub = readFileSync(new URL('../python-xlsx/python/betteroffice_xlsx/_betteroffice_xlsx.pyi', import.meta.url), 'utf8');
  const warning = stub.split('class PdfWarning:')[1].split('@final')[0];
  const names = [...warning.matchAll(/"([^"]+)"/g)].map(([, name]) => name);
  for (const [file, marker] of [
    ['../native-extras-types.ts', 'interface XlsxPdfWarning'],
    ['../../packages/xlsx/src/wasm/loader.ts', 'exportPdf?('],
  ]) {
    const source = readFileSync(new URL(file, import.meta.url), 'utf8');
    const kind = source.split(marker)[1].split('kind:')[1].split(';')[0];
    expect([...kind.matchAll(/'([^']+)'/g)].map(([, name]) => name)).toEqual(names);
  }
});
