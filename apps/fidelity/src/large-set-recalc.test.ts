import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { validateLargeSetRecalc } from './large-set-recalc';

const read = (file: string) => JSON.parse(readFileSync(new URL(`../../../scripts/office-quality/${file}`, import.meta.url), 'utf8'));
const aggregate = read('large-set.json');
const block = read('large-set-recalc.json');

test('accepts the checked-in workbook accuracy and timing rows', () => {
  const { workbooks: rows, timing } = validateLargeSetRecalc(block, aggregate);
  expect(rows).toEqual(block.workbooks);
  expect(rows).toHaveLength(block.totals.workbooks);
  expect(rows.reduce((total, row) => total + row.cells, 0)).not.toBe(block.totals.cells_compared);
  expect(timing).toEqual(block.timing);
  expect(timing).toHaveLength(block.totals.timing_workbooks);
});

const workbooks = [
  { cells: 2, betteroffice_correct: 2, libreoffice_correct: 1 },
  { cells: 2, betteroffice_correct: 1, libreoffice_correct: 2 },
  { cells: 1, betteroffice_correct: 1, libreoffice_correct: 1 },
];
const smallBlock = {
  schema: 1, commit: 'a'.repeat(40), measured: '2026-03-10', source: 'test', match_rule: 'test', rounding: 'test',
  totals: {
    workbooks: 3, cells_compared: 5, betteroffice_correct: 4, libreoffice_correct: 4,
    betteroffice_fully_correct: 2, libreoffice_fully_correct: 2,
  },
  workbooks,
};
const smallRecalc = {
  source_commit: smallBlock.commit, cohort: 3, time: { common: 2 },
  commit: { total: 5, correct: 4, fully_matching: 2 },
  libreoffice: { total: 5, correct: 4, fully_matching: 2 },
};
const smallAggregate = { commit: smallBlock.commit, formats: { xlsx: { recalc: smallRecalc } } };
const timing = [{ betteroffice_ms: 1, libreoffice_ms: 20 }, { betteroffice_ms: 4, libreoffice_ms: 11 }];
const timedBlock = {
  ...smallBlock,
  timing_method: 'test timing run',
  totals: { ...smallBlock.totals, timing_workbooks: 2, betteroffice_median_ms: 1, libreoffice_median_ms: 11 },
  timing,
};

test('rejects path separators and document extensions in all recalc metadata', () => {
  for (const field of ['measured', 'source', 'match_rule', 'rounding', 'timing_method']) {
    for (const value of ['folder/file', 'folder\\file', 'file.DOCX', 'file.XLSX', 'file.PpTx', 'file.PDF', 'file.XLS', 'file.CSV']) {
      expect(() => validateLargeSetRecalc({ ...timedBlock, [field]: value }, smallAggregate)).toThrow('metadata');
    }
  }
});

test('requires a YYYY-MM-DD measurement date', () => {
  for (const measured of ['2026-3-10', '2026-03-10\n', '2026-03-10T00:00:00Z']) {
    expect(() => validateLargeSetRecalc({ ...smallBlock, measured }, smallAggregate)).toThrow('metadata');
  }
});

test('accepts workbook counts from the aggregate and the block totals', () => {
  expect(validateLargeSetRecalc(smallBlock, smallAggregate)).toEqual({ workbooks });
  const mismatched = { ...smallBlock, totals: { ...smallBlock.totals, workbooks: 2 } };
  expect(() => validateLargeSetRecalc(mismatched, smallAggregate)).toThrow('totals');
});

test('validates unkeyed timing pairs against the separate timing cohort', () => {
  expect(validateLargeSetRecalc(timedBlock, smallAggregate)).toEqual({ workbooks, timing });
  for (const invalid of [
    null, [], [timing[0]],
    [timing[0], { ...timing[1], betteroffice_ms: 0 }],
    [timing[0], { ...timing[1], betteroffice_ms: 5e-324 }],
    [timing[0], { ...timing[1], libreoffice_ms: -10 }],
    [timing[0], { ...timing[1], libreoffice_ms: 11.5 }],
    [timing[0], { ...timing[1], libreoffice_ms: Infinity }],
    [timing[0], { ...timing[1], workbook: 'private-id' }],
  ]) expect(() => validateLargeSetRecalc({ ...timedBlock, timing: invalid }, smallAggregate)).toThrow(/ timing$/);
  for (const time of [undefined, { common: 1 }]) {
    const report = { ...smallAggregate, formats: { xlsx: { recalc: { ...smallRecalc, time } } } };
    expect(() => validateLargeSetRecalc(timedBlock, report)).toThrow('timing');
  }
});

test('requires timing metadata and exact totals for the sample', () => {
  for (const invalid of [{ ...smallBlock, timing }, { ...timedBlock, timing_method: 1 }, { ...timedBlock, timing_method: '' }]) {
    expect(() => validateLargeSetRecalc(invalid, smallAggregate)).toThrow('metadata');
  }
  for (const totals of [smallBlock.totals, { ...timedBlock.totals, extra: true }]) {
    expect(() => validateLargeSetRecalc({ ...timedBlock, totals }, smallAggregate)).toThrow('totals');
  }
  expect(() => validateLargeSetRecalc({ ...smallBlock, totals: timedBlock.totals }, smallAggregate)).toThrow('totals');

  const { totals } = timedBlock;
  expect(() => validateLargeSetRecalc({ ...timedBlock, totals: { ...totals, timing_workbooks: 1 } }, smallAggregate)).toThrow('timing');
  for (const change of [{ betteroffice_median_ms: 4 }, { libreoffice_median_ms: 20 }]) {
    expect(() => validateLargeSetRecalc({ ...timedBlock, totals: { ...totals, ...change } }, smallAggregate)).toThrow('timing medians');
  }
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
