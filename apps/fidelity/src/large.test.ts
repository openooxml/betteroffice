import { expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { largeImagePair, numberedDocumentIdentity, selectNumberedDocument, selectNumberedRows } from './large';
import { validateCompactNumbered } from '../../../scripts/office-quality/numbered-data.mjs';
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

test('the private aggregate and numbered page is built and discoverable from the index', async () => {
  const [page, index, manifest] = await Promise.all([
    readFile(new URL('./large.html', import.meta.url), 'utf8'),
    readFile(new URL('./index.html', import.meta.url), 'utf8'),
    readFile(new URL('../package.json', import.meta.url), 'utf8'),
  ]);
  expect(page).toContain('<title>Large-set documents · BetterOffice Benchmarks</title>');
  expect(page).toContain('<link rel="canonical" href="https://benchmarks.betteroffice.dev/large" />');
  expect(page).toContain('id="large-documents"');
  expect(page).not.toMatch(/<img\b|\bdownload\b|href="\/compare|type="search"/);
  expect(index).toContain('href="/large"');
  const build = JSON.parse(manifest).scripts.build;
  expect(build).toContain('src/large.ts');
  expect(build).toContain('src/large.html');
  expect(sitemap('2026-10-27')).not.toContain('<loc>https://benchmarks.betteroffice.dev/large</loc>');
});

test('only manifest-listed ranks and paired pages get compare URLs', () => {
  const commit = 'a'.repeat(40);
  const token = 'b'.repeat(32);
  const numbered = {
    schema: 1, commit, run_url: 'https://github.com/openooxml/betteroffice/actions/runs/10/attempts/1',
    formats: { docx: columns, pptx: columns, xlsx: columns },
  };
  const withImages = { ...numbered, images: { docx: { 3: { token, pages: 2 } } } };
  const parsed = validateCompactNumbered(withImages);
  const prefix = `/large/${commit}/10-1/docx/${token}/page_0002`;
  expect(largeImagePair(parsed, 'docx', 3, 2)).toEqual({ ours: `${prefix}.ours.png`, ref: `${prefix}.ref.png` });
  const rerun = validateCompactNumbered({ ...withImages, run_url: numbered.run_url.replace('/attempts/1', '/attempts/2') });
  expect(largeImagePair(rerun, 'docx', 3, 2)?.ours).toBe(`${prefix.replace('/10-1/', '/10-2/')}.ours.png`);
  expect(largeImagePair(parsed, 'docx', 1, 1)).toBeNull();
  expect(largeImagePair(parsed, 'docx', 3, 3)).toBeNull();
  expect(largeImagePair(parsed, 'pptx', 3, 1)).toBeNull();
  expect(largeImagePair(validateCompactNumbered(numbered), 'docx', 3, 1)).toBeNull();
  for (const images of [
    { docx: { 3: { token, pages: 3 } } },
    { docx: { 3: { token, pages: 1, title: 'CANARY' } } },
    { docx: { 9: { token, pages: 1 } } },
    { docx: { 3: { token: 'CANARY.docx', pages: 1 } } },
  ]) expect(() => validateCompactNumbered({ ...numbered, images })).toThrow('Invalid large-set-numbered.json');
});

test('single-image comparison modes remove the other image from layout regardless of page aspect', async () => {
  const styles = await readFile(new URL('./styles.css', import.meta.url), 'utf8');
  expect(styles).toMatch(/\.large-compare-sheet\[data-mode='BetterOffice'\] img:first-child,\s*\.large-compare-sheet\[data-mode='Office'\] img \+ img\s*\{\s*display: none;/);
  expect(styles).not.toContain(".large-compare-sheet[data-mode='Office']:hover");
});
