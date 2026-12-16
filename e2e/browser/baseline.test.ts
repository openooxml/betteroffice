import { expect, test } from 'bun:test';
import { existsSync } from 'node:fs';
import { resolve } from 'node:path';

import {
  baselineFiles,
  baselineGrep,
  baselinePatterns,
  loadBaseline,
  missingBaselineIds,
  type Report,
} from './baseline';
import { browserFiles } from './shards';

const manifest = loadBaseline();
const rootDir = import.meta.dirname;

function report(file: string, title: string, statuses: string[]): Report {
  return {
    config: { rootDir },
    suites: [
      {
        file: file.replace('e2e/browser/', ''),
        specs: [
          {
            title,
            tests: [{ results: statuses.map((status) => ({ status })) }],
          },
        ],
      },
    ],
  };
}

test('the baseline manifest names twelve distinct ids across the four formats', () => {
  expect(manifest.tests).toHaveLength(12);
  expect(new Set(manifest.tests.map((entry) => entry.id)).size).toBe(12);
  expect([...new Set(manifest.tests.map((entry) => entry.format))].sort()).toEqual([
    'docx',
    'pptx',
    'vsdx',
    'xlsx',
  ]);
});

test('every baseline id points at an existing browser test file and a selecting pattern', () => {
  const files = browserFiles();
  for (const entry of manifest.tests) {
    expect(existsSync(resolve(rootDir, '../..', entry.file)), entry.file).toBe(true);
    if (!entry.file.endsWith('-native-pixels.browser.ts'))
      expect(files).toContain(entry.file);
    expect(entry.title.length).toBeGreaterThan(0);
  }
  const patterns = baselinePatterns();
  expect(baselineFiles()).toEqual([...new Set(manifest.tests.map((entry) => entry.file))].sort());
  for (const file of baselineFiles())
    expect(
      patterns.some((pattern) => pattern.test(resolve(rootDir, '../..', file))),
      file,
    ).toBe(true);
  const grep = baselineGrep();
  for (const entry of manifest.tests) expect(grep.test(entry.title)).toBe(true);
});

test('the check passes only when every manifest id has a passing result', () => {
  const first = manifest.tests[0];
  const onlyFirst = report(first.file, first.title, ['passed']);
  expect(missingBaselineIds(onlyFirst)).toEqual(
    manifest.tests.slice(1).map((entry) => entry.id),
  );
});

test('failed, skipped and empty results do not count as passing', () => {
  const first = manifest.tests[0];
  for (const statuses of [['failed'], ['passed', 'failed'], ['skipped'], []])
    expect(missingBaselineIds(report(first.file, first.title, statuses))).toContain(
      first.id,
    );
});

test('ids are matched on file and exact title, not on a prefix', () => {
  const first = manifest.tests[0];
  expect(
    missingBaselineIds(report(first.file, first.title + ' (renamed)', ['passed'])),
  ).toContain(first.id);
  expect(
    missingBaselineIds(report('other.browser.ts', first.title, ['passed'])),
  ).toContain(first.id);
});
