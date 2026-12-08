import { expect, test } from 'bun:test';
import { parseCompactNumbered } from '../../../scripts/office-quality/numbered-data.mjs';
import { aggregateFixture, numberedFixture } from './fixtures/numbered';
import { largeSummary } from './large-summary';

const commit = 'abcdef01'.repeat(5);
const runUrl = 'https://github.com/openooxml/betteroffice/actions/runs/42';
const format = {
  samples: 2,
  libreoffice_version: '26.2.3',
  reference_versions: ['16.114'],
  fidelity: {
    commit: { ssim: 0.9, scored: 1, total: 2, exact_pages: 0, paged: 1, page_error: 1 },
    libreoffice: { ssim: 0.8, scored: 2, total: 2, exact_pages: 1, paged: 2, page_error: 2 },
  },
  roundtrip: {
    commit: { parsed: 2, total: 2 },
    libreoffice: { parsed: 1, total: 2 },
    published: { parsed: 0, total: 2 },
  },
};
const slides = {
  ...format,
  timing: {
    timed_by_every_engine: 1,
    channels: {
      commit: { successful: 1, mean_ms: 10 },
      libreoffice: { successful: 2, mean_ms: 20 },
      published: { successful: 2, mean_ms: 99 },
    },
  },
};
const workbook = {
  ...format,
  recalc: {
    cohort: 2,
    match_rule: 'numbers-to-15-significant-digits-and-exact-text-booleans-errors',
    time: {
      common: 1, sample_size: 2, method: 'sequential-paired-sample-v1', seed: 'test',
      channels: { commit: { failures: 0 }, libreoffice: { failures: 1 } }, ratio_to_libreoffice: null,
    },
    commit: { correct: 7, total: 8, fully_matching: 1, mean_ms: 15 },
    libreoffice: { correct: 6, total: 8, fully_matching: 0, mean_ms: 30 },
  },
};
const aggregate = {
  schema_version: 1, commit, run_date: '2026-03-09', run_url: runUrl, run_attempt: '1',
  formats: { docx: slides, pptx: slides, xlsx: workbook },
  documents: [{ id: 'private-source-id', name: 'internal-deck.pptx', path: '/private/internal-deck.pptx', title: 'Private presentation' }],
};
const columns = {
  status: ['scored', 'other'], similarity: [0.9, null], pages: [4, null],
  reference_pages: [3, null], timing_ms: [10, null],
};
const imageToken = 'a'.repeat(32);
const numbered = parseCompactNumbered(JSON.stringify({
  schema: 1, commit, run_url: `${runUrl}/attempts/1`,
  formats: { docx: columns, pptx: columns, xlsx: columns },
  images: { pptx: { 1: { token: imageToken, pages: 1 } } },
}));

test('projects aggregate measurements into the displayed dashboard channels', () => {
  const summary = largeSummary(aggregate, numbered);
  const { docx, pptx, xlsx } = summary.formats;
  expect(summary.commit).toBe(commit);
  expect(summary.versions).toEqual({ docx: 'abcdef01', pptx: 'abcdef01', xlsx: 'abcdef01' });
  expect(summary.libreoffice).toBe('26.2.3');
  expect(summary.largeSet).toEqual({
    runDate: '2026-03-09',
    recalcMatchRule: 'Numbers match to 15 significant digits. Text, booleans and errors must match exactly.',
  });
  expect(docx.reference).toEqual({ engine: 'Microsoft Word', versions: ['16.114'], os: [] });
  expect(docx.fidelity.published).toEqual({ mean: 0.9, scored: 1, total: 2, exact: 0, paged: 1, pageError: 1 });
  expect(docx.fidelity.libreoffice?.mean).toBe(0.8);
  expect(docx.parsing?.published).toEqual({ parsed: 2, total: 2 });
  expect(docx.parsing?.libreoffice).toEqual({ parsed: 1, total: 2 });
  expect(pptx.render).toEqual({
    common: 1,
    engines: {
      commit: { successful: 0, meanMs: null },
      published: { successful: 1, meanMs: 10 },
      libreoffice: { successful: 2, meanMs: 20 },
    },
  });
  expect(xlsx.calculation).toEqual({
    workbooks: 2, common: 1,
    engines: {
      commit: { correct: 0, total: 0, perfect: 0, meanMs: null },
      published: { correct: 7, total: 8, perfect: 1, meanMs: 15 },
      libreoffice: { correct: 6, total: 8, perfect: 0, meanMs: 30 },
    },
  });
});

test('serializes only numbered labels and the published row metrics', () => {
  const summary = largeSummary(aggregate, numbered);
  for (const { format, rows } of Object.values(summary.formats)) {
    expect(rows.map(({ id }) => id)).toEqual([`${format.toUpperCase()} 0001`, `${format.toUpperCase()} 0002`]);
    expect(rows[0]).toEqual({
      id: `${format.toUpperCase()} 0001`, anchor: `${format}-0001`, format, referencePages: 3,
      ssim: { commit: null, published: 0.9, libreoffice: null },
      pages: { commit: null, published: 4, libreoffice: null },
      renderMs: { commit: null, published: 10, libreoffice: null },
      status: { commit: null, published: 'scored', libreoffice: null },
      recalc: { commit: null, published: null, libreoffice: null },
      parsed: { commit: null, published: null, libreoffice: null },
    });
    expect(rows[1]?.ssim.published).toBeNull();
  }
  const serialized = JSON.stringify(summary);
  for (const value of [...Object.values(aggregate.documents[0]!), imageToken])
    expect(serialized).not.toContain(value);
});

test('projects schema 2 visual comparison scores, page counts, status and render timings', () => {
  const { formats } = largeSummary(aggregateFixture, parseCompactNumbered(JSON.stringify(numberedFixture)));
  expect(formats.docx.rows[1]).toMatchObject({
    id: 'DOCX 0002', anchor: 'docx-0002',
    ssim: { published: 0.975, libreoffice: 0.902 },
    pages: { published: 2, libreoffice: 3 },
    status: { published: 'scored', libreoffice: 'scored' },
    renderMs: { published: 23, libreoffice: 54 },
  });
  expect(formats.docx.rows[12]).toMatchObject({ ssim: { libreoffice: null }, status: { libreoffice: 'render/compare' } });
  expect(formats.pptx.rows[1]?.renderMs.libreoffice).toBe(54);
  expect(formats.xlsx.rows[1]?.ssim.libreoffice).toBe(0.902);
  expect(formats.xlsx.rows[1]?.renderMs.libreoffice).toBeNull();
});

test('uses aggregate render means when there are no sequential timings', () => {
  const { formats } = largeSummary(aggregateFixture, numberedFixture);
  for (const format of ['docx', 'pptx'] as const) {
    const means = aggregateFixture.formats[format].render_ms;
    expect(formats[format].render?.engines).toMatchObject({
      published: { meanMs: means.commit },
      libreoffice: { meanMs: means.libreoffice },
    });
    const paired = numberedFixture.formats[format].timing_ms.filter((ms) => ms !== null).length;
    expect(formats[format].render?.common).toBe(paired);
  }
});

test('uses the sequential XLSX timing cohort when both timing sources are present', () => {
  const timing = { ...slides.timing, timed_by_every_engine: 2 };
  const recalc = {
    ...workbook.recalc,
    time: undefined,
    commit: { ...workbook.recalc.commit, mean_ms: undefined },
    libreoffice: { ...workbook.recalc.libreoffice, mean_ms: null },
  };
  const report = { ...aggregate, formats: { ...aggregate.formats, xlsx: { ...workbook, recalc, timing } } };
  const { calculation } = largeSummary(report, numbered).formats.xlsx;
  expect(calculation).toMatchObject({
    common: 2, engines: { published: { meanMs: 10 }, libreoffice: { meanMs: 20 } },
  });
  const separate = { ...report, formats: { ...report.formats, xlsx: { ...workbook, timing } } };
  expect(largeSummary(separate, numbered).formats.xlsx.calculation).toMatchObject({
    common: 2, engines: { published: { meanMs: 10 }, libreoffice: { meanMs: 20 } },
  });
});

test('keeps missing XLSX timing means and counts in the selected cohort', () => {
  const timing = {
    channels: { ...slides.timing.channels, libreoffice: { successful: 0, mean_ms: null } },
  };
  const report = { ...aggregate, formats: { ...aggregate.formats, xlsx: { ...workbook, timing } } };
  expect(largeSummary(report, numbered).formats.xlsx.calculation).toMatchObject({
    common: 0, engines: { published: { meanMs: 10 }, libreoffice: { meanMs: null } },
  });
});

test('uses the aggregate workbook count when there is no explicit recalc cohort', () => {
  const recalc = { ...workbook.recalc, cohort: undefined, workbooks: 3 };
  const report = { ...aggregate, formats: { ...aggregate.formats, xlsx: { ...workbook, recalc } } };
  const { calculation } = largeSummary(report, numbered).formats.xlsx;
  expect(calculation).toMatchObject({ workbooks: 3, common: 1 });
  expect(calculation?.accuracyRows).toBeUndefined();
});

test('keeps the formula squares anonymous and their headline metrics exact', () => {
  const workbooks = [
    { cells: 100, betteroffice_correct: 100, libreoffice_correct: 90 },
    { cells: 1, betteroffice_correct: 1, libreoffice_correct: 1 },
  ];
  const recalc = {
    ...workbook.recalc, source_commit: commit,
    commit: { ...workbook.recalc.commit, total: 101, correct: 101, fully_matching: 2 },
    libreoffice: { ...workbook.recalc.libreoffice, total: 101, correct: 91, fully_matching: 1 },
  };
  const report = { ...aggregate, formats: { ...aggregate.formats, xlsx: { ...workbook, recalc } } };
  const block = {
    schema: 1, commit, measured: '2026-03-10', source: 'source-metadata', match_rule: 'test', rounding: 'test',
    totals: {
      workbooks: 2, cells_compared: 101, betteroffice_correct: 101, libreoffice_correct: 91,
      betteroffice_fully_correct: 2, libreoffice_fully_correct: 1,
    },
    workbooks,
  };
  const summary = largeSummary(report, numbered, block);
  const xlsx = summary.formats.xlsx;
  expect(xlsx.calculation).toMatchObject({
    workbooks: 2, common: 1,
    engines: {
      published: { correct: 101, total: 101, perfect: 2, meanMs: 15 },
      libreoffice: { correct: 91, total: 101, perfect: 1, meanMs: 30 },
    },
  });
  expect(xlsx.calculation?.accuracyRows).toEqual(workbooks);
  expect(xlsx.rows.map(({ id }) => id)).toEqual(['XLSX 0001', 'XLSX 0002']);
  expect(xlsx.rows.every((row) => row.recalc.published === null && row.recalc.libreoffice === null)).toBe(true);
  expect(JSON.stringify(summary)).not.toMatch(/source-metadata|private-source-id|internal-deck|Private presentation/);
  expect(xlsx.calculation?.timingRows).toBeUndefined();
  const timing = [{ betteroffice_ms: 2, libreoffice_ms: 13 }];
  const timedBlock = {
    ...block,
    timing_method: 'test timing run',
    totals: { ...block.totals, timing_workbooks: 1, betteroffice_median_ms: 2, libreoffice_median_ms: 13 },
    timing,
  };
  expect(largeSummary(report, numbered, timedBlock).formats.xlsx.calculation).toMatchObject({
    timingRows: timing,
    engines: { published: { meanMs: 15 }, libreoffice: { meanMs: 30 } },
  });
});
