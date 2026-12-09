import { expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { parseCompactNumbered } from '../../../scripts/office-quality/numbered-data.mjs';
import { numberedFixture } from './fixtures/numbered';
import { numberedDocumentIdentity, selectNumberedDocument, selectNumberedRows } from './large';
import { sitemap } from './site';

const columns = {
  similarity: [0.85, null, 0.60, 0.85],
  pages: [10, null, 2, 1],
  reference_pages: [1, null, 11, 12],
  timing_ms: [100, null, 15, 11],
  status: ['scored', 'render/capture', 'scored', 'scored'],
};

test('document names and IDs use the full format count with at least four digits', () => {
  expect(numberedDocumentIdentity('docx', 999, 412)).toEqual({ name: 'DOCX 0412', id: 'docx-0412' });
  expect(numberedDocumentIdentity('xlsx', 9_999, 3297)).toEqual({ name: 'XLSX 3297', id: 'xlsx-3297' });
  expect(numberedDocumentIdentity('pptx', 10_000, 412)).toEqual({ name: 'PPTX 00412', id: 'pptx-00412' });
});

test('a document hash finds its original values even when the row is filtered out', () => {
  const visible = selectNumberedRows(columns, { key: 'n', direction: 'ascending', status: 'render/capture' });
  expect(visible.map(({ n }) => n)).toEqual([2]);
  expect(selectNumberedDocument('docx', columns, '#docx-0003')).toEqual({
    id: 'docx-0003',
    name: 'DOCX 0003',
    row: { n: 3, similarity: 0.60, pages: 2, reference_pages: 11, timing_ms: 15, status: 'scored' },
  });
  for (const hash of ['', '#pptx-0003', '#docx-3', '#docx-0000', '#docx-0005', '#docx-0003<img>']) {
    expect(selectNumberedDocument('docx', columns, hash)).toBeNull();
  }
});

test('the large-set page sorts all six columns and filters by values without renumbering', () => {
  const rows = (options: Parameters<typeof selectNumberedRows>[1]) => selectNumberedRows(columns, options).map(({ n }) => n);
  expect(rows({ key: 'n', direction: 'descending' })).toEqual([4, 3, 2, 1]);
  expect(rows({ key: 'similarity', direction: 'descending' })).toEqual([1, 4, 3, 2]);
  expect(rows({ key: 'pages', direction: 'ascending' })).toEqual([4, 3, 1, 2]);
  expect(rows({ key: 'reference_pages', direction: 'descending' })).toEqual([4, 3, 1, 2]);
  expect(rows({ key: 'timing_ms', direction: 'ascending' })).toEqual([4, 3, 1, 2]);
  expect(rows({ key: 'status', direction: 'ascending' })).toEqual([2, 1, 3, 4]);
  expect(rows({ key: 'n', direction: 'ascending', status: 'render/capture' })).toEqual([2]);
  expect(rows({ key: 'n', direction: 'ascending', status: 'scored', min: 0.6, max: 0.6 })).toEqual([3]);
  expect(rows({ key: 'n', direction: 'ascending', min: 0.6 })).toEqual([1, 3, 4]);
  expect(rows({ key: 'n', direction: 'ascending', max: 0.6 })).toEqual([3]);
});

test('schema 2 preserves the numbered page anchors, filters and BetterOffice row values', () => {
  const { formats } = parseCompactNumbered(JSON.stringify(numberedFixture));
  const workbook = selectNumberedDocument('xlsx', formats.xlsx, '#xlsx-0008');
  expect(workbook).toMatchObject({ name: 'XLSX 0008', row: { n: 8, pages: 1, status: 'scored' } });
  const failures = selectNumberedRows(formats.docx, { key: 'n', direction: 'ascending', status: 'render/capture' });
  expect(failures.map(({ n }) => n)).toEqual([17, 34]);
});

test('the private aggregate and numbered page is built and discoverable from the index', async () => {
  const [page, index, manifest] = await Promise.all([
    readFile(new URL('./large.html', import.meta.url), 'utf8'),
    readFile(new URL('./index.html', import.meta.url), 'utf8'),
    readFile(new URL('../package.json', import.meta.url), 'utf8'),
  ]);
  expect(page).toContain('<title>Large set: numbers only</title>');
  expect(page).toContain('<link rel="canonical" href="https://benchmarks.betteroffice.dev/large" />');
  expect(page).toMatch(/Documents of the large set are listed by number; their contents are not published\.[\s\S]*id="large-documents"/);
  expect(page).not.toMatch(/<img\b|\bdownload\b|href="\/compare|type="search"/);
  expect(index).toContain('Large set: numbered per-document results');
  expect(index).toMatch(/href="\/compare">compare<\/a>/);
  const build = JSON.parse(manifest).scripts.build;
  expect(build).toContain('src/large.ts');
  expect(build).toContain('src/large.html');
  expect(sitemap('2026-10-27')).toContain('<loc>https://benchmarks.betteroffice.dev/large</loc>');
});
