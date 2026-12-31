import { describe, expect, test } from 'bun:test';
import { combine, formatTable, parseLcov, percent, summarize } from './coverage-domain-packages';

const LCOV = [
  'TN:',
  'SF:packages/docx/src/a.ts',
  'FNF:2',
  'FNH:1',
  'DA:1,1',
  'DA:2,0',
  'LF:4',
  'LH:3',
  'end_of_record',
  'TN:',
  'SF:packages/docx/src/b.ts',
  'FNF:0',
  'FNH:0',
  'LF:6',
  'LH:6',
  'end_of_record',
  '',
].join('\n');

describe('parseLcov', () => {
  test('reads lines and functions per record', () => {
    expect(parseLcov(LCOV)).toEqual([
      { path: 'packages/docx/src/a.ts', lines: 4, hitLines: 3, functions: 2, hitFunctions: 1 },
      { path: 'packages/docx/src/b.ts', lines: 6, hitLines: 6, functions: 0, hitFunctions: 0 },
    ]);
  });

  test('ignores records without an end marker and stray lines', () => {
    const truncated = 'TN:\nSF:packages/xlsx/src/a.ts\nLF:4\nLH:4\n';
    expect(parseLcov(truncated)).toEqual([]);
  });
});

describe('summarize and combine', () => {
  const files = parseLcov(LCOV);

  test('totals the records', () => {
    expect(summarize(files)).toEqual({ files: 2, lines: 10, hitLines: 9, functions: 2, hitFunctions: 1 });
  });

  test('combines package summaries', () => {
    const one = summarize(files.slice(0, 1));
    const two = summarize(files.slice(1));
    expect(combine([one, two])).toEqual(summarize(files));
  });

  test('empty input sums to zero', () => {
    expect(summarize([])).toEqual({ files: 0, lines: 0, hitLines: 0, functions: 0, hitFunctions: 0 });
    expect(percent(0, 0)).toBe('-');
  });
});

describe('formatTable', () => {
  test('renders a row per package plus a total', () => {
    const rows = [
      { name: 'packages/docx/src', summary: { files: 2, lines: 10, hitLines: 9, functions: 2, hitFunctions: 1 } },
      { name: 'total', summary: { files: 2, lines: 10, hitLines: 9, functions: 2, hitFunctions: 1 } },
    ];
    const table = formatTable(rows).split('\n');
    expect(table).toHaveLength(3);
    expect(table[0]).toContain('lines');
    expect(table[1]).toContain('90.0% (9/10)');
    expect(table[1]).toContain('50.0% (1/2)');
    expect(percent(1, 3)).toBe('33.3%');
  });
});
