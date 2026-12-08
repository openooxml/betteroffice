import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { validateLargeSetRecalc } from './large-set-recalc';

const read = (file: string) => JSON.parse(readFileSync(new URL(`../../../scripts/office-quality/${file}`, import.meta.url), 'utf8'));
const aggregate = read('large-set.json');
const block = read('large-set-recalc.json');

test('accepts the unkeyed workbook rows and exact aggregate totals', () => {
  const rows = validateLargeSetRecalc(block, aggregate);
  expect(rows).toEqual(block.workbooks);
  expect(rows).toHaveLength(667);
  expect(rows.reduce((total, row) => total + row.cells, 0)).not.toBe(block.totals.cells_compared);
});

test('requires the recalc block to match the aggregate commit, cohort, and both engines', () => {
  for (const [change, reason] of [
    [{ schema: 2 }, 'metadata'],
    [{ commit: 'a'.repeat(40) }, 'commit'],
    [{ workbooks: block.workbooks.slice(1) }, 'cohort'],
    [{ totals: { ...block.totals, workbooks: 666 } }, 'totals'],
    [{ totals: { ...block.totals, cells_compared: block.totals.cells_compared + 1 } }, 'totals'],
    [{ totals: { ...block.totals, betteroffice_correct: block.totals.betteroffice_correct - 1 } }, 'totals'],
    [{ totals: { ...block.totals, libreoffice_correct: block.totals.libreoffice_correct - 1 } }, 'totals'],
    [{ totals: { ...block.totals, betteroffice_fully_correct: 644 } }, 'totals'],
    [{ totals: { ...block.totals, libreoffice_fully_correct: 503 } }, 'totals'],
  ] as const) {
    expect(() => validateLargeSetRecalc({ ...block, ...change }, aggregate)).toThrow(reason);
  }
  const stale = structuredClone(aggregate);
  stale.formats.xlsx.recalc.source_commit = 'b'.repeat(40);
  expect(() => validateLargeSetRecalc(block, stale)).toThrow('commit');
  stale.formats.xlsx.recalc.source_commit = aggregate.commit;
  stale.formats.xlsx.recalc.cohort -= 1;
  expect(() => validateLargeSetRecalc(block, stale)).toThrow('cohort');
});

test('rejects unknown keys and invalid workbook counts', () => {
  expect(() => validateLargeSetRecalc({ ...block, extra: true }, aggregate)).toThrow('metadata');
  expect(() => validateLargeSetRecalc({ ...block, totals: { ...block.totals, extra: true } }, aggregate)).toThrow('totals');
  const [first, ...others] = block.workbooks;
  for (const change of [
    { id: 'private-id' }, { name: 'private-name' }, { href: '/private' },
    { cells: 10.5 }, { betteroffice_correct: -1 }, { libreoffice_correct: first.cells + 1 },
  ]) {
    expect(() => validateLargeSetRecalc({ ...block, workbooks: [{ ...first, ...change }, ...others] }, aggregate)).toThrow('workbook rows');
  }
  const changed = { ...first, libreoffice_correct: first.cells - 1 };
  expect(() => validateLargeSetRecalc({ ...block, workbooks: [changed, ...others] }, aggregate)).toThrow('fully matching');
});
