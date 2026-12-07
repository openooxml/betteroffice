import { expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { selectNumberedRows } from './large';
import { sitemap } from './site';

const columns = {
  similarity: [0.85, null, 0.60, 0.85],
  pages: [10, null, 2, 1],
  reference_pages: [1, null, 11, 12],
  timing_ms: [100, null, 15, 11],
  status: ['scored', 'render/capture', 'scored', 'scored'],
};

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
  expect(page).toContain('<title>Large set: numbers only</title>');
  expect(page).toContain('<link rel="canonical" href="https://benchmarks.betteroffice.dev/large" />');
  expect(page).not.toMatch(/<img\b|\bdownload\b|href="\/compare|type="search"/);
  expect(index).toContain('Public set: per-document results and renders');
  const build = JSON.parse(manifest).scripts.build;
  expect(build).toContain('src/large.ts');
  expect(build).toContain('src/large.html');
  expect(sitemap('2026-10-27')).toContain('<loc>https://benchmarks.betteroffice.dev/large</loc>');
});
