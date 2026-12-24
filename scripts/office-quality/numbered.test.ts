import { spawnSync } from 'node:child_process';
import { createHmac } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { expect, test } from 'bun:test';
import { compactNumbered, DETAIL, numberReport, numberedSummary, numberedToken, validateNumberedRow, writeNumbered } from './numbered.mjs';
import { validateFirstDivergence, validateFirstDivergenceRow } from './first-divergence.mjs';
import { assertNumberedMatchesAggregate, parseCompactNumbered, roundSimilarity } from './numbered-data.mjs';
import { aggregateReport, FORMATS, renderLargeSection, renderSection, reportComparison, workflowRun } from './readme.mjs';
import { METHOD, ROUNDS, SAMPLE_SIZE, summarizeTiming } from './timing.mjs';

const marker = 'CANARY-7f3a';
const commit = 'd'.repeat(40);
const date = '2026-11-17';
const credential = 'synthetic-private-read-credential';
const dedicated = 'synthetic-dedicated-numberingkey';
const shortKey = dedicated.slice(1);
const derive = (secret: string) => createHmac('sha256', secret).update('betteroffice-benchmark-numbering-v1').digest('hex');
const github = {
  GITHUB_SERVER_URL: 'https://github.com', GITHUB_REPOSITORY: 'openooxml/betteroffice',
  GITHUB_RUN_ID: '123', GITHUB_RUN_ATTEMPT: '2',
};
const run = workflowRun(github);
const row = { n: 1, similarity: 0.1234, status: 'scored', pages: 2, reference_pages: 3, timing_ms: 20 };

const numberedInput = {
  schema: 1, commit, run_url: `${run.runUrl}/attempts/2`,
  formats: {
    docx: [
      { ...row, similarity: 0.03125, timing_ms: 20.5 },
      { ...row, n: 2, similarity: null, status: 'render/capture', timing_ms: null },
    ],
    pptx: [{ ...row, similarity: -0.03125, timing_ms: 0.25 }],
    xlsx: [],
  },
};

test('compacts ranked rows into synchronized columns with rounded numbers', () => {
  const compact = compactNumbered(numberedInput);
  expect(compact).toEqual({ schema: 1, commit, run_url: numberedInput.run_url, formats: {
    docx: { similarity: [0.0313, null], pages: [2, 2], reference_pages: [3, 3], timing_ms: [21, null], status: ['scored', 'render/capture'] },
    pptx: { similarity: [-0.0312], pages: [2], reference_pages: [3], timing_ms: [0], status: ['scored'] },
    xlsx: { similarity: [], pages: [], reference_pages: [], timing_ms: [], status: [] },
  } });
  expect(parseCompactNumbered(JSON.stringify(compact))).toEqual(compact);
  for (const rows of [[...numberedInput.formats.docx].reverse(), [{ ...row, name: marker }]])
    expect(() => compactNumbered({ ...numberedInput, formats: { ...numberedInput.formats, docx: rows } })).toThrow();
});

test('rejects invalid compact metadata, extra fields, and malformed or misaligned columns', () => {
  const compact = compactNumbered(numberedInput);
  for (const candidate of [
    { ...compact, schema: 2 }, { ...compact, commit: marker }, { ...compact, extra: marker },
    { ...compact, run_url: run.runUrl }, { ...compact, run_url: `${compact.run_url}?file=${marker}` },
    { ...compact, formats: { ...compact.formats, pdf: compact.formats.docx } },
    { ...compact, formats: { docx: compact.formats.docx } },
    ...[
      { names: [marker, marker] }, { status: ['scored', marker] }, { status: ['scored', 'scored'] },
      { pages: [2] }, { pages: [-1, null] }, { reference_pages: [2.5, 2] }, { timing_ms: [2.5, null] },
      { similarity: [0.12345, null] }, { similarity: [1.01, null] }, { similarity: ['0.1', null] },
    ].map((fields) => ({ ...compact, formats: { ...compact.formats, docx: { ...compact.formats.docx, ...fields } } })),
  ]) expect(() => parseCompactNumbered(JSON.stringify(candidate))).toThrow('Invalid large-set-numbered.json');
  expect(() => parseCompactNumbered('{')).toThrow('Invalid large-set-numbered.json');
});

test('matches both run URL spellings and rejects conflicting attempts and format counts', () => {
  const compact = compactNumbered(numberedInput);
  const entry = (samples: number, scored: number) => ({ samples, fidelity: { commit: { scored } } });
  const formats = { docx: entry(2, 1), pptx: entry(1, 1), xlsx: entry(0, 0) };
  const aggregate = { commit, formats, run_url: compact.run_url };
  expect(() => assertNumberedMatchesAggregate(compact, { ...aggregate, run_url: run.runUrl, run_attempt: '2' })).not.toThrow();
  expect(() => assertNumberedMatchesAggregate(compact, aggregate)).not.toThrow();
  expect(() => assertNumberedMatchesAggregate(compact, { ...aggregate, run_attempt: '1' })).toThrow('run or attempt');
  expect(() => assertNumberedMatchesAggregate(compact, { ...aggregate, formats: { ...formats, docx: entry(3, 1) } })).toThrow('docx sample count');
  expect(() => assertNumberedMatchesAggregate(compact, { ...aggregate, formats: { ...formats, docx: entry(2, 2) } })).toThrow('docx scored count');
});

test('the committed compact data matches the aggregate commit, run attempt and format sample and scored counts', async () => {
  const [stored, source] = await Promise.all([
    readFile(new URL('./large-set-numbered.json', import.meta.url), 'utf8'),
    readFile(new URL('./large-set.json', import.meta.url), 'utf8'),
  ]);
  const compact = parseCompactNumbered(stored);
  const aggregate = JSON.parse(source);
  expect(stored.replace(/\n$/, '')).toBe(JSON.stringify(compact));
  expect(() => assertNumberedMatchesAggregate(compact, aggregate)).not.toThrow();
  for (const format of FORMATS) {
    const columns = compact.formats[format];
    for (const column of Object.values(columns))
      expect(column).toHaveLength(aggregate.formats[format].samples);
    expect(columns.status.filter((status) => status === 'scored')).toHaveLength(aggregate.formats[format].fidelity.commit.scored);
  }
});

function fixture() {
  const document = (format: string, index: number, comparison: object) => ({
    id: `${marker}-${format}-${index}`, format,
    path: `private/${marker}.${format}`, metadata: { name: `${marker}.${format}` },
    metadata_url: `https://private.example/${marker}/metadata.json`, source_sha256: 'a'.repeat(64),
    comparisons: [{ channel: 'commit', renderer_source_commit: commit, ...comparison }],
  });
  const score = {
    source_verified: true, reference: { status: 'ok', sha256: 'a'.repeat(64) },
    actual: { status: 'ok', sha256: 'a'.repeat(64) }, penalized_ssim: 0.12344,
  };
  const docs = Array.from({ length: 12 }, (_, index) => document('docx', index, {
    ...score, penalized_ssim: score.penalized_ssim + index / 100, actual_pages: index + 2, reference_pages: index + 3,
  }));
  const samples = [...docs,
    document('docx', 12, { status: 'failed', stage: 'capture', error: `${marker} failed to open` }),
    document('pptx', 0, score), document('xlsx', 0, score)];
  const timed = { status: 'ok', elapsed_ms: [10, 20, 33] };
  const timingSamples = [
    { id: docs[0].id, timings: { published: timed, commit: timed, libreoffice: timed } },
    { id: docs[1].id, timings: { published: timed, commit: timed, libreoffice: { status: 'failed', error: marker } } },
  ];
  const timing = { method: METHOD, rounds: ROUNDS, sample_size: SAMPLE_SIZE, runner: { processors: 2 },
    samples: timingSamples, summary: summarizeTiming('docx', timingSamples) };
  return { commit, versions: { docx: '0.1.0', pptx: '0.1.0', xlsx: '0.1.0' }, samples,
    timing_benchmark: { docx: timing }, run_kind: 'private' };
}

test('schema 2 LibreOffice scores match a measured aggregate', () => {
  const report: any = fixture();
  const aggregate = { ...aggregateReport(report), run_url: run.runUrl, run_attempt: run.runAttempt };
  const docx = aggregate.formats.docx;
  expect(docx.fidelity.libreoffice).toBeNull();
  const version = '26.2.3';
  report.docx_benchmark = { libreoffice_version: version };
  const sample = report.samples[0];
  sample.comparisons.push({ ...sample.comparisons[0], channel: 'libreoffice', version });
  const compact = compactNumbered(numberReport(report, dedicated, run));
  expect(() => assertNumberedMatchesAggregate(compact, aggregate)).toThrow('docx LibreOffice scored count');
  docx.fidelity.libreoffice = { scored: 1 };
  expect(() => assertNumberedMatchesAggregate(compact, aggregate)).not.toThrow();
  docx.fidelity.libreoffice.scored = 2;
  expect(() => assertNumberedMatchesAggregate(compact, aggregate)).toThrow('docx LibreOffice scored count');
});

test('schema 2 requires null LibreOffice values when fidelity is unmeasured', () => {
  const report: any = fixture();
  const aggregate = { ...aggregateReport(report), run_url: run.runUrl, run_attempt: run.runAttempt };
  const version = '26.2.3';
  report.pptx_benchmark = { libreoffice_version: version };
  report.samples.find((sample: any) => sample.format === 'pptx').comparisons.push({
    channel: 'libreoffice', version, status: 'failed', stage: 'capture', error: marker,
  });
  const compact = compactNumbered(numberReport(report, dedicated, run));
  if (compact.schema !== 2) throw new Error('Expected schema 2');
  for (const libreoffice of [null, undefined]) {
    aggregate.formats.pptx.fidelity.libreoffice = libreoffice;
    for (const values of [
      {}, { libreoffice_status: [null], libreoffice_pages: [1] }, { libreoffice_status: [null], libreoffice_timing_ms: [20] },
    ]) {
      const formats = { ...compact.formats, pptx: { ...compact.formats.pptx, ...values } };
      expect(() => assertNumberedMatchesAggregate({ ...compact, formats }, aggregate)).toThrow('pptx LibreOffice values without fidelity');
    }
  }
  aggregate.formats.pptx.fidelity.libreoffice = { scored: 0 };
  expect(() => assertNumberedMatchesAggregate(compact, aggregate)).not.toThrow();
});

test('validates exactly the numbered columns and formats', () => {
  expect(validateNumberedRow(row)).toEqual(row);
  expect(validateNumberedRow({ ...row, similarity: null, status: 'render/capture' }).status).toBe('render/capture');
  expect(validateNumberedRow({ ...row, similarity: null, status: 'other', pages: null, reference_pages: null, timing_ms: null }).status).toBe('other');
  for (const fields of [
    { name: 'Quarterly Report.docx' }, { path: 'a/b.docx' }, { extra: null },
    { status: 'a/b.docx' }, { status: 'failed: Quarterly Report.docx' }, { status: 'render/missing' }, { status: 'render/capture' },
    { status: '6e017984-4960-4bdb-9158-c47db7866104' }, { status: 'a'.repeat(40) }, { status: 'private-folder-id' },
    { n: 0 }, { n: 1.5 }, { n: '1' }, { similarity: 0.12345 }, { similarity: Infinity }, { similarity: null },
    { similarity: '0.1234' }, { pages: 1.5 }, { reference_pages: '3' },
    { timing_ms: Infinity }, { timing_ms: '20' }, { timing_ms: 0 }, { timing_ms: -1 },
  ]) expect(() => validateNumberedRow({ ...row, ...fields })).toThrow('Invalid numbered row');
  const { n, ...missing } = row;
  expect(() => validateNumberedRow(missing)).toThrow('Invalid numbered row');
});

test('rejects hidden properties, accessors and serialization hooks', () => {
  const toJSON = () => ({ marker });
  const getter = Object.defineProperty({ ...row }, 'pages', { get: () => { throw new Error(marker); } });
  for (const candidate of [
    Object.defineProperty({ ...row }, 'extra', { value: marker }),
    { ...row, [Symbol('extra')]: marker },
    Object.defineProperty({ ...row }, 'toJSON', { value: toJSON }),
    Object.assign(Object.create({ toJSON }), row),
    getter,
  ]) expect(() => validateNumberedRow(candidate)).toThrow('Invalid numbered row');
});

test('ranks by format and HMAC, independent of input order, and uses the commit and paired timing values', () => {
  const report = fixture();
  const numbered = numberReport(report, dedicated, run, 'full');
  expect(numbered).toEqual({ schema: 2, commit, run_url: `${run.runUrl}/attempts/2`, formats: numbered.formats });
  const rows = numbered.formats.docx;
  const ranked = report.samples.filter((sample) => sample.format === 'docx').map((sample) => ({
    id: sample.id, rank: createHmac('sha256', dedicated).update(`docx\0${sample.id}`).digest('hex'),
  })).sort((a, b) => a.rank.localeCompare(b.rank));
  expect(rows.map((entry) => entry.n)).toEqual(ranked.map((_, index) => index + 1));
  const at = (index: number) => rows[ranked.findIndex(({ id }) => id === report.samples[index].id)];
  expect(at(0)).toMatchObject({ ...row, n: at(0).n, timing_ms: report.timing_benchmark.docx.summary.channels.commit.mean_ms,
    libreoffice_timing_ms: null });
  expect(at(1).timing_ms).toBeNull();
  expect(at(2).timing_ms).toBeNull();
  const failureRank = at(12).n;
  expect(at(12)).toMatchObject({ n: failureRank, similarity: null, status: 'render/capture', pages: null, reference_pages: null, timing_ms: null });
  for (const format of FORMATS.slice(1)) expect(numbered.formats[format]).toMatchObject([
    { n: 1, similarity: 0.1234, status: 'scored', pages: null, reference_pages: null, timing_ms: null },
  ]);
  report.samples.reverse();
  report.timing_benchmark.docx.samples.reverse();
  expect(numberReport(report, dedicated, run, 'full')).toEqual(numbered);
  expect(numberReport(report, 'another-key', run, 'full').formats.docx).not.toEqual(rows);
  report.samples.find((sample) => sample.id === `${marker}-docx-12`)!.comparisons[0] = {
    channel: 'commit', renderer_source_commit: commit, status: 'failed', stage: marker, error: marker,
  } as any;
  expect(numberReport(report, dedicated, run).formats.docx[failureRank - 1].status).toBe('other');
});

test('schema 2 preserves every schema 1 document number and image token', () => {
  const report = fixture();
  const schemaTwo = numberReport(report, dedicated, run, 'full');
  expect(schemaTwo.schema).toBe(2);
  for (const format of FORMATS) {
    const schemaOne = report.samples.filter((sample) => sample.format === format).map((sample) => {
      const comparison = reportComparison(sample, 'commit', commit);
      return {
        id: sample.id,
        similarity: comparison.status === 'failed' ? null : Number(comparison.penalized_ssim.toFixed(4)),
        digest: createHmac('sha256', dedicated).update(`${format}\0${sample.id}`).digest('hex'),
      };
    }).sort((a, b) => a.digest.localeCompare(b.digest));
    const idsBySimilarity = new Map(schemaOne.map(({ similarity, id }) => [similarity, id]));
    expect(idsBySimilarity.size).toBe(schemaOne.length);
    const actual = schemaTwo.formats[format].map(({ similarity, n }) => {
      const id = idsBySimilarity.get(similarity);
      if (id === undefined) throw new Error('Unrecognized fixture similarity');
      return { id, n, token: numberedToken(dedicated, format, id) };
    });
    expect(actual).toEqual(schemaOne.map(({ id, digest }, index) => ({ id, n: index + 1, token: digest.slice(0, 32) })));
  }
});

test('schema 2 preserves schema 1 reference pages when only LibreOffice scores', () => {
  const report: any = fixture();
  const version = '26.2.3';
  report.docx_benchmark = { libreoffice_version: version };
  const failed = report.samples[12];
  failed.comparisons.push({ ...report.samples[0].comparisons[0], channel: 'libreoffice', version });
  const result = numberReport(report, dedicated, run, 'full').formats.docx.find((row) => row.libreoffice_status === 'scored');
  expect(result).toMatchObject({ status: 'render/capture', reference_pages: null, libreoffice_pages: 2 });
});

test('schema 2 exports only LibreOffice visual results alongside the schema 1 columns', () => {
  const report: any = fixture();
  const version = '26.2.3';
  report.docx_benchmark = { libreoffice_version: version };
  report.pptx_benchmark = { libreoffice_version: version };
  report.xlsx_fidelity_benchmark = { libreoffice_version: version };
  const doc = report.samples[0];
  const presentation = report.samples.find((sample: any) => sample.format === 'pptx');
  const workbook = report.samples.find((sample: any) => sample.format === 'xlsx');
  for (const sample of [doc, workbook]) {
    sample.comparisons.push({ ...sample.comparisons[0], channel: 'libreoffice', version,
      penalized_ssim: 0.71256, actual_pages: 7, reference_pages: 3 });
  }
  presentation.comparisons.push({ channel: 'libreoffice', version, status: 'failed', stage: 'capture', error: marker });
  presentation.native_timings = {
    published: { status: 'ok', elapsed_ms: [10] },
    commit: { status: 'ok', elapsed_ms: [10, 20] },
    libreoffice: { status: 'ok', elapsed_ms: [20, 40] },
  };
  workbook.calculations = {
    commit: { status: 'ok', correct: 7, total: 8, elapsed_ms: [10, 30] },
    libreoffice: { status: 'failed', correct: 0, total: 8, error: marker },
  };
  const compact = compactNumbered(numberReport(report, dedicated, run));
  if (compact.schema !== 2) throw new Error('Expected schema 2');
  const { docx, pptx, xlsx } = compact.formats;
  const rank = docx.libreoffice_status.indexOf('scored');
  expect(docx.libreoffice_similarity[rank]).toBe(0.7126);
  expect(docx.libreoffice_pages[rank]).toBe(7);
  expect(docx.libreoffice_timing_ms[rank]).toBe(21);
  expect(pptx).toMatchObject({ libreoffice_status: ['render/capture'], libreoffice_similarity: [null],
    libreoffice_timing_ms: [30], timing_ms: [null] });
  expect(xlsx).toEqual({
    similarity: [0.1234], status: ['scored'], pages: [null], reference_pages: [null], timing_ms: [null],
    libreoffice_similarity: [0.7126], libreoffice_status: ['scored'], libreoffice_pages: [7], libreoffice_timing_ms: [null],
  });
  expect(parseCompactNumbered(JSON.stringify(compact))).toEqual(compact);
  expect(JSON.stringify(compact)).not.toContain(marker);
  const removed = {
    recalc_status: ['ok'], recalc_correct: [7], recalc_total: [8], recalc_ms: [20],
    libreoffice_recalc_status: ['failed'], libreoffice_recalc_correct: [0], libreoffice_recalc_total: [8], libreoffice_recalc_ms: [null],
  };
  for (const invalid of [
    { libreoffice_status: [marker] }, { libreoffice_similarity: [null] }, { extra: [marker] },
    removed, ...Object.entries(removed).map(([key, value]) => ({ [key]: value })),
  ]) expect(() => parseCompactNumbered(JSON.stringify({
    ...compact, formats: { ...compact.formats, xlsx: { ...xlsx, ...invalid } },
  }))).toThrow('Invalid large-set-numbered.json');
});

test('coarse results round similarity and omit page counts with the same schema and ranks', () => {
  const report = fixture();
  const full = numberReport(report, dedicated, run, 'full');
  const coarse = numberReport(report, dedicated, run, 'coarse');
  const formats = Object.fromEntries(FORMATS.map((format) => {
    const rows = full.formats[format].map((entry) => ({ ...entry, pages: null, reference_pages: null,
      similarity: entry.similarity === null ? null : Number(entry.similarity.toFixed(2)) }));
    return [format, rows];
  }));
  expect(coarse).toEqual({ ...full, formats });
  expect(numberReport(report, dedicated, run)).toEqual(DETAIL === 'coarse' ? coarse : full);
});

test('invalid page counts become null while zero remains a count', () => {
  const report = fixture();
  const comparison = report.samples.find((sample) => sample.format === 'xlsx')!.comparisons[0];
  for (const invalid of [-1, 1.5, '2', Infinity, Number.MAX_SAFE_INTEGER + 1]) {
    Object.assign(comparison, { actual_pages: invalid, reference_pages: invalid });
    expect(numberReport(report, dedicated, run, 'full').formats.xlsx[0]).toMatchObject({ pages: null, reference_pages: null });
  }
  Object.assign(comparison, { actual_pages: 0, reference_pages: 0 });
  expect(numberReport(report, dedicated, run, 'full').formats.xlsx[0]).toMatchObject({ pages: 0, reference_pages: 0 });
});

const divergence = { status: 1, page: 0, side: 2, category: 2, script: 1,
  offset_bucket: 0, step_category: 10, step_bucket: 2 };

test('first divergence validates exact numeric rows and synchronized columns', () => {
  expect(validateFirstDivergenceRow(divergence)).toEqual(divergence);
  for (const fields of [
    { status: '1' }, { status: 0 }, { status: 6 }, { page: -1 }, { side: 0 },
    { category: 11 }, { script: 1.5 }, { step_bucket: 5 }, { offset_bucket: NaN },
    { step_category: null }, { offset: 1.5 }, { name: marker },
  ]) expect(() => validateFirstDivergenceRow({ ...divergence, ...fields })).toThrow();
  const missing = Object.fromEntries(Object.entries(divergence).filter(([field]) => field !== 'side'));
  expect(() => validateFirstDivergenceRow(missing)).toThrow();
  const docx = Object.fromEntries(Object.entries(divergence).map(([field, value]) => [field, [null, value]]));
  const data = { schema: 1, commit, run_url: numberedInput.run_url, docx };
  expect(validateFirstDivergence(data)).toEqual(data);
  for (const fields of [
    { page: [0, 0] }, { page: [null, '0'] }, { page: [null, 1.5] }, { status: [1] },
    { category: [null, 11] }, { step: [null, 1] }, { side: [, 2] },
  ]) expect(() => validateFirstDivergence({ ...data, docx: { ...docx, ...fields } })).toThrow();
  expect(() => validateFirstDivergence({ ...data, extra: marker })).toThrow();
});

test('writes first divergence in numbered order without changing the existing exports', async () => {
  const root = await mkdtemp(join(tmpdir(), 'benchmarks-first-divergence-'));
  try {
    const report: any = fixture();
    const sample = report.samples[0];
    const version = '26.2.3';
    report.source_sha = commit;
    report.docx_benchmark = { libreoffice_version: version, published_version: report.versions.docx,
      builds: { commit: { source_sha: commit } } };
    for (const doc of report.samples.filter((row: any) => row.format === 'docx'))
      doc.native_timings = Object.fromEntries(['published', 'commit', 'libreoffice']
        .map((channel) => [channel, { status: 'failed', error: 'timing unavailable' }]));
    sample.comparisons.push({ ...sample.comparisons[0], channel: 'libreoffice', version, penalized_ssim: 0.9 });
    const environment = { ...github, BENCHMARK_NUMBERING_KEY: dedicated,
      QUALITY_REPORT: join(root, 'report.json'), QUALITY_AGGREGATE: join(root, 'aggregate.json') };
    const sink = { write() {} };
    await writeFile(environment.QUALITY_AGGREGATE, JSON.stringify(aggregateReport(report)));
    const write = async (name: string) => {
      await writeFile(environment.QUALITY_REPORT, JSON.stringify(report));
      const output = join(root, name);
      expect(await writeNumbered({ ...environment, QUALITY_OUTPUT: output }, { stdout: sink, stderr: sink })).toBe(0);
      return output;
    };
    const before = await write('before');
    expect((await readdir(before)).filter((name) => name.startsWith('first-divergence.'))).toEqual([]);
    sample.first_divergence = divergence;
    const after = await write('after');
    for (const name of ['numbered.json', 'large-set-numbered.json'])
      expect(await readFile(join(after, name), 'utf8')).toBe(await readFile(join(before, name), 'utf8'));
    const artifact = await readFile(join(after, 'first-divergence.json'), 'utf8');
    const data = validateFirstDivergence(JSON.parse(artifact));
    const numbered = numberReport(report, dedicated, run);
    const index = numbered.formats.docx.findIndex((row) => row.pages === 2);
    expect(index).toBeGreaterThanOrEqual(0);
    expect(data.docx.status).toEqual(numbered.formats.docx.map((_, n) => n === index ? 1 : null));
    expect(data.docx.category[index]).toBe(2);
    expect(artifact).not.toContain(marker);
    const summary = await readFile(join(after, 'first-divergence.md'), 'utf8');
    expect(summary).toContain('| Confirmed | 1 |');
    expect(summary.split('| Table row | 0 | 0 | 1 | 0 | 0 | 0 |')).toHaveLength(3);
    expect(summary).not.toContain(marker);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('the numbered CLI keeps archived run metadata and omits document identifiers from logs and files', async () => {
  const root = await mkdtemp(join(tmpdir(), 'benchmarks-numbered-cli-'));
  try {
    const report = fixture();
    const privateStrings = report.samples.flatMap(({ id, path, metadata }) => [id, path, metadata.name]);
    const aggregate = { ...aggregateReport(report), run_kind: 'private',
      run_url: 'https://github.com/openooxml/betteroffice/actions/runs/456', run_attempt: '7' };
    const QUALITY_REPORT = join(root, 'report.json');
    const QUALITY_AGGREGATE = join(root, 'aggregate.json');
    const QUALITY_OUTPUT = join(root, 'numbered');
    await writeFile(QUALITY_REPORT, JSON.stringify(report));
    await writeFile(QUALITY_AGGREGATE, JSON.stringify(aggregate));
    const invoke = (output: string) => spawnSync(process.execPath, [join(import.meta.dir, 'numbered.mjs')], {
      encoding: 'utf8', env: { ...github, GITHUB_SHA: 'a'.repeat(40), QUALITY_RENUMBER_RUN: '456',
        BENCHMARK_NUMBERING_KEY: dedicated, QUALITY_REPORT, QUALITY_AGGREGATE, QUALITY_OUTPUT: output },
    });
    const child = invoke(QUALITY_OUTPUT);
    expect([child.status, child.stdout, child.stderr]).toEqual([0, 'numbered rows written\n', '']);
    const files = (await readdir(QUALITY_OUTPUT)).sort();
    expect(files).toEqual(['docx.md', 'large-set-numbered.json', 'numbered.json', 'pptx.md', 'xlsx.md']);
    const artifacts = await Promise.all(files.map(async (file) => {
      const artifact = await readFile(join(QUALITY_OUTPUT, file), 'utf8');
      if (file.endsWith('.json')) expect(JSON.parse(artifact)).toMatchObject({
        schema: 2, commit, run_url: `${aggregate.run_url}/attempts/${aggregate.run_attempt}`,
      });
      return artifact;
    }));

    for (const exposed of [child.stdout, child.stderr, ...artifacts])
      for (const input of privateStrings) expect(exposed).not.toContain(input);

    await writeFile(QUALITY_AGGREGATE, JSON.stringify({ ...aggregate, commit: 'a'.repeat(40) }));
    const mismatch = invoke(join(root, 'mismatch'));
    expect([mismatch.status, mismatch.stdout, mismatch.stderr]).toEqual([1, '', 'numbered rows failed\n']);
    expect(await readdir(root)).not.toContain('mismatch');
    for (const input of privateStrings) {
      expect(mismatch.stdout).not.toContain(input);
      expect(mismatch.stderr).not.toContain(input);
    }
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('the numbered and README writers expose no private inputs or key material, including on failure', async () => {
  const root = await mkdtemp(join(tmpdir(), 'benchmarks-numbered-'));
  try {
    const report = fixture();
    const pptxSimilarity = -0.03125;
    Object.assign(report.samples.find((sample) => sample.format === 'pptx')!.comparisons[0], { penalized_ssim: pptxSimilarity });
    const aggregate = { ...aggregateReport(report), run_kind: 'private' };
    const reportPath = join(root, 'report.json');
    const aggregatePath = join(root, 'aggregate.json');
    const otherCredential = 'other-private-read-credential';
    const leaks = [marker, credential, dedicated, shortKey, derive(credential), otherCredential, derive(otherCredential)];
    const safe = (output: string) => {
      for (const [index, leak] of leaks.entries()) expect({ index, leaked: output.includes(leak) }).toEqual({ index, leaked: false });
    };
    const invoke = async (directory: string, env: Record<string, string>) => {
      const output = join(root, directory);
      let stdout = '';
      let stderr = '';
      const code = await writeNumbered({ ...github, QUALITY_REPORT: reportPath, QUALITY_AGGREGATE: aggregatePath,
        QUALITY_OUTPUT: output, ...env }, { stdout: { write: (text: string) => { stdout += text; } },
        stderr: { write: (text: string) => { stderr += text; } } });
      safe(stdout + stderr);
      return { code, stdout, stderr, output };
    };
    const skipped = await invoke('skipped', { BENCHMARK_NUMBERING_KEY: '', PRIVATE_R2_READ_SECRET: '' });
    expect([skipped.code, skipped.stdout, skipped.stderr]).toEqual([0, 'numbered rows skipped: no numbering key\n', '']);
    expect(await readdir(root)).toEqual([]);

    await writeFile(reportPath, JSON.stringify(report));
    await writeFile(aggregatePath, JSON.stringify(aggregate));
    const short = await invoke('short', { BENCHMARK_NUMBERING_KEY: `  ${shortKey}  `, PRIVATE_R2_READ_SECRET: credential });
    expect([short.code, short.stdout, short.stderr]).toEqual([0, 'numbered rows skipped: numbering key too short\n', '']);
    expect((await readdir(root)).sort()).toEqual(['aggregate.json', 'report.json']);

    const outputs = [];
    for (const [directory, env] of [
      ['derived', { PRIVATE_R2_READ_SECRET: credential }],
      ['explicit-derived', { BENCHMARK_NUMBERING_KEY: derive(credential) }],
      ['other-credential', { PRIVATE_R2_READ_SECRET: otherCredential }],
      ['dedicated', { BENCHMARK_NUMBERING_KEY: dedicated }],
      ['both', { PRIVATE_R2_READ_SECRET: credential, BENCHMARK_NUMBERING_KEY: `  ${dedicated}\n` }],
      ['blank', { PRIVATE_R2_READ_SECRET: credential, BENCHMARK_NUMBERING_KEY: '  \t\n' }],
    ] as const) {
      const result = await invoke(directory, env);
      expect([result.code, result.stdout, result.stderr]).toEqual([0, 'numbered rows written\n', '']);
      expect((await readdir(result.output)).sort()).toEqual(['docx.md', 'large-set-numbered.json', 'numbered.json', 'pptx.md', 'xlsx.md']);
      const json = await readFile(join(result.output, 'numbered.json'), 'utf8');
      const compact = await readFile(join(result.output, 'large-set-numbered.json'), 'utf8');
      safe(json);
      safe(compact);
      const ranked = JSON.parse(json);
      expect(ranked.formats.pptx[0].similarity).toBe(-0.0313);
      const compactData = parseCompactNumbered(compact);
      expect(compactData.formats.pptx.similarity).toEqual([roundSimilarity(pptxSimilarity)]);
      const rounded = compactNumbered(ranked);
      rounded.formats.pptx.similarity = [roundSimilarity(pptxSimilarity)];
      expect(compact).toBe(JSON.stringify(rounded) + '\n');
      outputs.push(ranked);
      for (const format of FORMATS) {
        const fragment = await readFile(join(result.output, `${format}.md`), 'utf8');
        safe(fragment);
        expect(fragment).toContain('| # | similarity | status | pages / reference | timing ms |');
        if (format === 'pptx') expect(fragment).toContain('| 1 | -0.0313 | scored | — / — | — |');
      }
    }
    const [derived, explicit, other, onlyDedicated, both, blank] = outputs;
    expect(derived.formats.docx).toHaveLength(13);
    expect(derived).toEqual(explicit);
    expect(other).not.toEqual(derived);
    expect(both).toEqual(onlyDedicated);
    expect(both).not.toEqual(derived);
    expect(blank).toEqual(derived);

    const archivedRun = { runUrl: run.runUrl.replace('/123', '/456'), runAttempt: '7' };
    const sectionPath = join(root, 'section.md');
    await writeFile(sectionPath, renderSection(report, { privateCorpus: true, date, ...archivedRun }));
    const archiveEnv = { QUALITY_RENUMBER_RUN: '456', BENCHMARK_NUMBERING_KEY: dedicated };
    const archived = await invoke('archived', archiveEnv);
    expect(archived.code).toBe(0);
    const regenerated = parseCompactNumbered(await readFile(join(archived.output, 'large-set-numbered.json'), 'utf8'));
    expect(regenerated).toMatchObject({ schema: 2, commit, run_url: `${archivedRun.runUrl}/attempts/7` });
    const original = parseCompactNumbered(await readFile(join(root, 'dedicated', 'large-set-numbered.json'), 'utf8'));
    expect(regenerated.formats).toEqual(original.formats);

    await writeFile(sectionPath, renderSection(report, { privateCorpus: true, date, ...run }));
    expect((await invoke('wrong-archive', archiveEnv)).code).toBe(1);
    expect(await readdir(root)).not.toContain('wrong-archive');
    await writeFile(aggregatePath, JSON.stringify({ ...aggregate, run_url: archivedRun.runUrl, run_attempt: archivedRun.runAttempt }));
    const recorded = await invoke('recorded', archiveEnv);
    expect(recorded.code).toBe(0);
    expect(parseCompactNumbered(await readFile(join(recorded.output, 'large-set-numbered.json'), 'utf8'))).toEqual(regenerated);
    await writeFile(aggregatePath, JSON.stringify(aggregate));

    const readmePath = join(root, 'README.md');
    const storedPath = join(root, 'large-set.json');
    await writeFile(readmePath, renderSection(report));
    const writeReadme = (compactPath: string) => spawnSync(process.execPath, [join(import.meta.dir, 'readme.mjs'), '--as', 'large', aggregatePath,
      '--date', date, '--run-url', run.runUrl, '--run-attempt', run.runAttempt, readmePath], {
      encoding: 'utf8', env: { QUALITY_PRIVATE: 'true', QUALITY_LARGE_SET_SUMMARY: storedPath, QUALITY_LARGE_SET_NUMBERED: compactPath },
    });
    const mismatchPath = join(root, 'mismatch.json');
    await writeFile(mismatchPath, JSON.stringify({ ...compactNumbered(derived), commit: 'a'.repeat(40) }));
    expect(writeReadme(mismatchPath).status).toBe(1);
    expect(await readFile(readmePath, 'utf8')).toBe(renderSection(report));
    expect(await readdir(root)).not.toContain('large-set.json');
    const writer = writeReadme(join(root, 'derived', 'large-set-numbered.json'));
    safe(writer.stdout + writer.stderr);
    expect(writer.status).toBe(0);
    const readme = await readFile(readmePath, 'utf8');
    const stored = await readFile(storedPath, 'utf8');
    for (const output of [readme, stored, renderSection(report, { privateCorpus: true, date, ...run })]) safe(output);
    expect(readme).toBe(renderLargeSection(JSON.parse(stored), { readme }));
    expect(readme).toContain(`\n*Generated by the [Benchmarks action](.github/workflows/visual-fidelity.yml), run [${github.GITHUB_RUN_ID}](${run.runUrl}), on a corpus of 13 DOCX, 1 XLSX and 1 PPTX files. Better visualizations and per-document results are on the [benchmarks site](https://benchmarks.betteroffice.dev).*\n`);

    const before = (await readdir(root)).sort();
    const oversizedName = `${marker}-${credential}-${dedicated}-${'x'.repeat(4096)}`;
    const renameFailure = await invoke(oversizedName, { BENCHMARK_NUMBERING_KEY: dedicated });
    expect([renameFailure.code, renameFailure.stdout, renameFailure.stderr]).toEqual([1, '', 'numbered rows failed\n']);
    expect((await readdir(root)).sort()).toEqual(before);

    const errorEnvironments: Record<string, string>[] = [{ PRIVATE_R2_READ_SECRET: credential }, { BENCHMARK_NUMBERING_KEY: dedicated }];
    for (const env of errorEnvironments) {
      const bad = JSON.parse(JSON.stringify(report));
      bad.samples[0].comparisons[0].penalized_ssim = `private/${marker}-${credential}-${dedicated}-${derive(credential)}.docx`;
      await writeFile(reportPath, JSON.stringify(bad));
      const failed = await invoke('failed', env);
      expect([failed.code, failed.stdout, failed.stderr]).toEqual([1, '', 'numbered rows failed\n']);
      expect(await readdir(root)).not.toContain('failed');
    }
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('the byte budget omits a multibyte row and includes the artifact pointer', () => {
  const failed = { ...row, status: 'render/capture', similarity: null, pages: null, reference_pages: null, timing_ms: null };
  const rows = [failed, { ...failed, n: 2 }];
  const aggregate = { fidelity: { commit: { ssim: null, scored: 0, total: rows.length } } };
  const pointer = '\nSee the `visual-fidelity-numbered` artifact for all rows.\n';
  const allRows = numberedSummary('docx', rows, aggregate);
  const budget = Buffer.byteLength(allRows + pointer) - 1;
  expect((allRows + pointer).length).toBeLessThan(budget);
  const summary = numberedSummary('docx', rows, aggregate, budget);
  expect(summary).toBe(numberedSummary('docx', [failed], aggregate) + pointer);
  expect(Buffer.byteLength(summary)).toBeLessThan(budget);
});

test('six thousand rows fit the summary budget with an artifact pointer for the omitted rows', () => {
  const rows = Array.from({ length: 6000 }, (_, index) => ({ ...row, n: index + 1 }));
  const aggregate = { fidelity: { commit: { ssim: row.similarity, scored: rows.length, total: rows.length } } };
  for (const format of FORMATS) {
    const summary = numberedSummary(format, rows, aggregate);
    expect(Buffer.byteLength(summary)).toBeLessThan(900 * 1024);
    expect(summary).toContain('Commit SSIM 0.1234 · 6000/6000 scored');
    expect(summary).toContain('| 1 | 0.1234 | scored | 2 / 3 | 20 |');
    expect(summary).not.toContain('| 6000 |');
    expect(summary.endsWith('See the `visual-fidelity-numbered` artifact for all rows.\n')).toBe(true);
  }
});
