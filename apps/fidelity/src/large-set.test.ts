import { expect, spyOn, test } from 'bun:test';
import { access, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { parseLargeSet } from '@betteroffice/shared/large-set';
import { readLargeSetFile } from '@betteroffice/shared/large-set-file';
import { BEGIN, END, renderLargeSection } from '../../../scripts/office-quality/readme.mjs';
import { aggregateFixture, numberedFixture } from './fixtures/numbered';
import { renderLargeSet } from './large-set';
import { buildLargeSetHeadline, writeLargeSet } from './large-set-build';

const commit = 'abcdef01'.repeat(5);
const runUrl = 'https://github.com/openooxml/betteroffice/actions/runs/9876';
const score = (ssim: number, scored: number, total: number, exact_pages: number, page_error: number) =>
  ({ ssim, scored, total, exact_pages, paged: total, page_error });
const sides = <T>(commit: T, libreoffice: T, published: T) => ({ commit, libreoffice, published });
const timing = (commit: number, libreoffice: number, published: number) => ({
  rounds: 3, sample: 1, timed_by_every_engine: 1,
  channels: sides({ mean_ms: commit, successful: 1 }, { mean_ms: libreoffice, successful: 1 }, { mean_ms: published, successful: 1 }),
});
const recalc = (correct: number, mean_ms: number) => ({ correct, total: 16, workbooks: 1, fully_matching: 0, mean_ms });
const docx = {
  samples: 12,
  published_version: '0.1.0',
  libreoffice_version: '26.2.3',
  reference_versions: ['16.70', '16.71'],
  fidelity: sides(score(0.8421, 10, 12, 8, 5), score(0.7254, 9, 12, 7, 11), score(0.65, 8, 12, 6, 15)),
  timing: timing(106, 204, 304),
};
const xlsx = {
  samples: 6,
  published_version: '0.1.0',
  libreoffice_version: '26.2.3',
  reference_versions: ['16.72'],
  fidelity: sides(score(0.6458, 5, 6, 5, 0), score(0.5578, 4, 6, 4, 0), score(0.48, 4, 6, 4, 0)),
  recalc: { ...sides(recalc(14, 27), recalc(10, 43), recalc(12, 65)), source_commit: commit },
  timing: timing(27, 43, 65),
};
const pptx = {
  samples: 3,
  published_version: '0.1.0',
  libreoffice_version: '26.2.3',
  reference_versions: ['16.73'],
  fidelity: sides(score(0.9, 3, 3, 3, 0), score(0.8, 3, 3, 2, 1), score(0.7, 3, 3, 1, 2)),
};
const formats = { docx, pptx, xlsx };
const fixture = {
  schema_version: 1, commit, source_sha: null, run_kind: 'private', run_url: runUrl, run_attempt: '3',
  run_date: '2026-03-09', formats,
};
const readmePath = new URL('../../../README.md', import.meta.url);
const aggregate = JSON.parse(await readFile(new URL('../../../scripts/office-quality/large-set.json', import.meta.url), 'utf8'));
const readme = await readFile(readmePath, 'utf8');
const summary = () => buildLargeSetHeadline(aggregate, readme);

test('deploys schema 2 rows and rejects mismatched LibreOffice coverage', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'large-set-v2-'));
  try {
    const source = join(dir, 'large-set.json');
    const target = join(dir, 'dist', 'large-set.json');
    const scope = join(dir, 'scope.json');
    const numbered = join(dir, 'large-set-numbered.json');
    await writeFile(scope, JSON.stringify({ mode: 'none', allow: {}, max_width_px: null }));
    await writeFile(numbered, JSON.stringify(numberedFixture));
    await writeFile(source, JSON.stringify(aggregateFixture));
    await writeLargeSet(source, target, scope);
    expect(JSON.parse(await readFile(join(dir, 'dist', 'large-set-numbered.json'), 'utf8'))).toEqual(numberedFixture);

    const mismatch = structuredClone(aggregateFixture);
    mismatch.formats.pptx.fidelity.libreoffice.scored -= 1;
    await writeFile(source, JSON.stringify(mismatch));
    await expect(writeLargeSet(source, target, scope)).rejects.toThrow('pptx LibreOffice scored count');
    await expect(access(target)).rejects.toMatchObject({ code: 'ENOENT' });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('builds without stale recalc rows and rejects a malformed same-commit block', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'large-set-recalc-'));
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = join(dir, 'large-set.json');
    const recalcPath = join(dir, 'large-set-recalc.json');
    const target = join(dir, 'dist', 'large-set.json');
    const summaryPath = join(dir, 'dist', 'large-summary.json');
    const previousCommit = 'b'.repeat(40);
    const calculation = {
      source_commit: previousCommit, cohort: 1,
      commit: { ...recalc(16, 20), fully_matching: 1 }, libreoffice: recalc(12, 40),
    };
    const report = {
      ...aggregateFixture,
      formats: { ...aggregateFixture.formats, xlsx: { ...aggregateFixture.formats.xlsx, recalc: calculation } },
    };
    const block = {
      schema: 1, commit: previousCommit, measured: '2026-03-10', source: 'test', match_rule: 'test', rounding: 'test',
      totals: {
        workbooks: 1, cells_compared: 16, betteroffice_correct: 16, libreoffice_correct: 12,
        betteroffice_fully_correct: 1, libreoffice_fully_correct: 0,
      },
      workbooks: [{ cells: 16, betteroffice_correct: 16, libreoffice_correct: 12 }],
    };
    await writeFile(source, JSON.stringify(report));
    await writeFile(join(dir, 'large-set-numbered.json'), JSON.stringify(numberedFixture));
    await writeLargeSet(source, target);
    const baseline = await readFile(summaryPath, 'utf8');
    expect(JSON.parse(baseline).formats.xlsx.calculation.workbooks).toBe(1);

    await writeFile(recalcPath, JSON.stringify(block));
    await writeLargeSet(source, target);
    expect(await readFile(summaryPath, 'utf8')).toBe(baseline);
    expect(warning).toHaveBeenCalledTimes(1);
    expect(warning.mock.calls[0]?.join(' ')).toMatch(/^[^\n]*large-set-recalc\.json[^\n]*commit[^\n]*$/);

    calculation.source_commit = report.commit;
    await writeFile(source, JSON.stringify(report));
    await writeFile(recalcPath, JSON.stringify({ ...block, commit: report.commit, workbooks: [] }));
    await expect(writeLargeSet(source, target)).rejects.toThrow('cohort');
    expect(warning).toHaveBeenCalledTimes(1);
    await expect(access(summaryPath)).rejects.toMatchObject({ code: 'ENOENT' });
  } finally {
    warning.mockRestore();
    await rm(dir, { recursive: true, force: true });
  }
});

test('renders counts, Office references and benchmark links on both large-set views', () => {
  const headline = buildLargeSetHeadline(fixture, '');
  const index = renderLargeSet(headline);
  const details = renderLargeSet(headline, false);
  for (const html of [index, details]) {
    expect(html).toContain('Documents of this set are private. They are shown as numbers only.');
    expect(html).toMatch(/<h3[^>]*>DOCX · 12 documents<\/h3>/);
    expect(html).toMatch(/<h3[^>]*>PPTX · 3 documents<\/h3>/);
    expect(html).toMatch(/<h3[^>]*>XLSX · 6 documents<\/h3>/);
    expect(html).toMatch(/<p[^>]*>Microsoft Office 16\.70, 16\.71<\/p>/);
    expect(html).toMatch(/<p[^>]*>Microsoft Office 16\.73<\/p>/);
    expect(html).toMatch(/<p[^>]*>Microsoft Office 16\.72<\/p>/);
    expect(html).toContain(`href="https://github.com/openooxml/betteroffice/commit/${commit}">abcdef01</a>`);
    expect(html).toContain(`href="${runUrl}/attempts/3">Run 9876</a>`);
  }
  expect(index).toContain('<a href="/large"');
  expect(details).toMatch(/<h2[^>]*>Aggregate results<\/h2>/);
  expect(details).not.toContain('href="/large"');
});

test('renders the README rows when the aggregate includes recalculation metrics', () => {
  const html = renderLargeSet(buildLargeSetHeadline(fixture, readme));
  const rows = [...html.matchAll(/<th scope="row"[^>]*>([^<]+)<\/th><td[^>]*>([^<]+)<\/td><td[^>]*>([^<]+)<\/td>/g)]
    .map(([, label, ours, theirs]) => [label, ours, theirs]);
  expect(rows).toEqual([
    ['Exact page counts', '8/12', '7/12'],
    ['Absolute page error', '5', '11'],
    ['SSIM', '0.8421', '0.7254'],
    ['Scored/total', '10/12', '9/12'],
    ['Render time (avg)', '106 ms', '204 ms'],
    ['Parse success', '—', '—'],
    ['SSIM', '0.9000', '0.8000'],
    ['Scored/total', '3/3', '3/3'],
    ['Render time (avg)', '—', '—'],
    ['Parse success', '—', '—'],
    ['SSIM', '0.6458', '0.5578'],
    ['Scored/total', '5/6', '4/6'],
    ['Recalc accuracy', '87.50%', '62.50%'],
    ['Recalc time (avg)', '27 ms', '43 ms'],
    ['Parse success', '—', '—'],
  ]);
});

test('renders the visible text of every README table cell from the committed aggregate', () => {
  const html = renderLargeSet(summary());
  const cells = (source: string) => [...source.matchAll(/<table\b[^>]*>([\s\S]*?)<\/table>/g)]
    .map(([, table]) => [...table!.matchAll(/<(th|td)\b[^>]*>([\s\S]*?)<\/\1>/g)]
      .map(([, , cell]) => cell!.replace(/<[^>]+>/g, '').replaceAll('&nbsp;', '\u00a0')));
  const expected = cells(renderLargeSection(aggregate, { readme }));
  expect(expected).toHaveLength(3);
  expect(cells(html)).toEqual(expected);
  expect(html).toContain('<a href="/large"');
  expect(html).toContain('Large set: numbers only');
  expect(html).toContain(`href="${aggregate.run_url}/attempts/${aggregate.run_attempt}"`);
});

test('renders XLSX recalculation accuracy and time from the committed aggregate', () => {
  const html = renderLargeSet(buildLargeSetHeadline(aggregate, readme));
  const section = renderLargeSection(aggregate, { readme });
  for (const [label, ours, theirs] of [
    ['Recalc accuracy', '99.96%', '96.71%'],
    ['Recalc time (avg)', '274 ms', '1103 ms'],
  ]) {
    expect(section).toContain(`<tr><td>${label}</td><td align="right">${ours}</td><td align="right">${theirs}</td></tr>`);
    expect(html).toContain(`>${label}</th><td class="py-2">${ours}</td><td class="py-2">${theirs}</td>`);
  }
});

test('renders only the README commit link in recalculation labels', () => {
  const source = '1234abcd'.repeat(5);
  const { timing, ...untimed } = xlsx;
  const input = { ...fixture, formats: { ...formats, xlsx: { ...untimed, recalc: { ...xlsx.recalc, source_commit: source } } } };
  const headline = buildLargeSetHeadline(input, readme);
  const section = renderLargeSection(input, { readme });
  const html = renderLargeSet(headline);
  const qualifier = ` (at <a href="https://github.com/openooxml/betteroffice/commit/${source}">1234abcd</a>)`;
  for (const metric of ['Recalc accuracy', 'Recalc time (avg)']) {
    expect(section).toContain(`<td>${metric}${qualifier}</td>`);
    expect(html).toContain(`>${metric}${qualifier}</th>`);
  }

  const rows = headline.tables.find(({ format }) => format === 'xlsx')!.rows;
  const accuracy = `Recalc accuracy${qualifier}`;
  const time = `Recalc time (avg)${qualifier}`;
  rows.find(([label]) => label === accuracy)![0] = `${accuracy}<script>alert(1)</script>`;
  rows.find(([label]) => label === time)![0] = time.replace('github.com', 'example.test');
  const injected = renderLargeSet(headline);
  expect(injected).toContain(`>Recalc accuracy${qualifier}&lt;script&gt;alert(1)&lt;/script&gt;</th>`);
  expect(injected).toContain(`>Recalc time (avg) (at &lt;a href=&quot;https://example.test/openooxml/betteroffice/commit/${source}&quot;&gt;1234abcd&lt;/a&gt;)</th>`);
});

test('renders the visible text of a carried README recalc row', () => {
  const carriedRow = '<tr><td>Recalc time (avg, public set)</td><td align="right">64&nbsp;ms</td><td align="right">405&nbsp;ms</td></tr>';
  const previous = [BEGIN, '### XLSX', '<table>', carriedRow, '</table>', END].join('\n');
  const { recalc, timing, ...untimed } = xlsx;
  const input = { ...fixture, formats: { ...formats, xlsx: untimed } };
  expect(renderLargeSection(input, { readme: previous })).toContain(carriedRow);
  const html = renderLargeSet(buildLargeSetHeadline(input, previous));
  expect(html).toMatch(/>Recalc time \(avg, public set\)<\/th><td[^>]*>64\u00a0ms<\/td><td[^>]*>405\u00a0ms<\/td>/);
  expect(html).not.toContain('&amp;nbsp;');
});

test('renders nothing for absent or invalid serialized summaries', () => {
  const valid = summary();
  const [first, ...others] = valid.formats;
  for (const value of [
    null,
    undefined,
    {},
    { ...valid, formats: [first] },
    { ...valid, tables: [] },
    { ...valid, tables: [{ headings: ['a', 'b', 'c'], rows: [[1, 2, 3]] }, ...valid.tables.slice(1)] },
    { ...valid, runUrl: 'javascript:alert(1)' },
    { ...valid, runId: '123' },
    { ...valid, commitUrl: `https://example.test/commit/${commit}` },
    ...[{ fidelity: null }, { samples: '12' }, { libreoffice: 'private.docx' }, { referenceVersions: ['<script>'] }]
      .map((fields) => ({ ...valid, formats: [{ ...first, ...fields }, ...others] })),
  ]) expect(renderLargeSet(value)).toBe('');
});

test('requires DOCX, PPTX and XLSX aggregates', () => {
  expect(parseLargeSet({ ...fixture, formats: { docx } })).toBeNull();
});

test('rejects file names as Microsoft Office versions', () => {
  expect(parseLargeSet({ ...fixture, formats: { ...formats, docx: { ...docx, reference_versions: ['private.docx'] } } })).toBeNull();
});

test('rejects invalid LibreOffice versions', () => {
  expect(parseLargeSet({ ...fixture, formats: { ...formats, docx: { ...docx, libreoffice_version: '26.2-beta' } } })).toBeNull();
});

test('validates timing even when XLSX has no recalculation row', () => {
  for (const timing of [[], { channels: { ...xlsx.timing.channels, published: { mean_ms: '65' } } }]) {
    expect(parseLargeSet({ ...fixture, formats: { ...formats, xlsx: { ...xlsx, recalc: undefined, timing } } })).toBeNull();
  }
});

test('validates recalculation even for DOCX', () => {
  expect(parseLargeSet({ ...fixture, formats: { ...formats, docx: { ...docx, recalc: { ...xlsx.recalc, published: { correct: '12', total: 16 } } } } })).toBeNull();
});

test('validates fidelity for the published release even when it is hidden', () => {
  for (const published of [[], { ...xlsx.fidelity.published, page_error: '0' }]) {
    const fidelity = { ...xlsx.fidelity, published };
    expect(parseLargeSet({ ...fixture, formats: { ...formats, xlsx: { ...xlsx, fidelity } } })).toBeNull();
  }
});

test('requires a run URL when a run attempt is supplied', () => {
  expect(parseLargeSet({ ...fixture, run_url: undefined })).toBeNull();
});

test('uses the README placeholder for missing LibreOffice scores', () => {
  const versionMissing = { ...fixture, formats: { ...formats, xlsx: { ...xlsx, libreoffice_version: null } } };
  const parsed = parseLargeSet(versionMissing)?.formats.find(({ format }) => format === 'xlsx');
  expect([parsed?.fidelity.libreoffice, parsed?.recalc?.libreoffice, parsed?.meanMs?.libreoffice]).toEqual([null, null, null]);
  const entry = {
    ...xlsx,
    libreoffice_version: null,
    fidelity: { ...xlsx.fidelity, libreoffice: null },
    recalc: { ...xlsx.recalc, libreoffice: { ...xlsx.recalc.libreoffice, correct: 0, total: 0, mean_ms: null } },
    timing: { ...xlsx.timing, channels: { ...xlsx.timing.channels, libreoffice: { mean_ms: null, successful: 0 } } },
  };
  const html = renderLargeSet(buildLargeSetHeadline({ ...fixture, formats: { ...formats, xlsx: entry } }, ''));
  expect(html).toContain('LibreOffice (—)');
  expect(html).toMatch(/>SSIM<\/th><td[^>]*>[^<]+<\/td><td[^>]*>—<\/td>/);
  const table = html.slice(html.indexOf('XLSX · 6 documents'));
  const missing = [...table.matchAll(/>([^<]+)<\/th><td[^>]*>[^<]+<\/td><td[^>]*>—<\/td>/g)].map(([, label]) => label);
  expect(missing).toEqual(['SSIM', 'Scored/total', 'Recalc accuracy', 'Recalc time (avg)', 'Parse success']);
});

test('formats means that round to zero without a minus sign', () => {
  const docx = aggregate.formats.docx;
  const entry = {
    ...docx,
    fidelity: { ...docx.fidelity, commit: { ...docx.fidelity.commit, ssim: -0.00001 } },
    timing: { ...docx.timing, channels: { ...docx.timing.channels, commit: { ...docx.timing.channels.commit, mean_ms: -0.01 } } },
  };
  const html = renderLargeSet(buildLargeSetHeadline({ ...aggregate, formats: { ...aggregate.formats, docx: entry } }, readme));
  expect(html).toContain('>0.0000<');
  expect(html).toContain('>0 ms<');
  expect(html).not.toMatch(/>-0(?:\.0000| ms)</);
});

test('builds the site headline and reads the web aggregate through their validators', async () => {
  const manifest = await readFile(new URL('../package.json', import.meta.url), 'utf8');
  const build = JSON.parse(manifest).scripts.build;
  expect(build).toContain('bun src/large-set-build.ts');
  expect(build).not.toMatch(/\bcp\b[^&;\n]*\blarge-set\.json\b/);
  const nextConfig = await readFile(new URL('../../web/next.config.ts', import.meta.url), 'utf8');
  expect(nextConfig).toMatch(/BETTEROFFICE_LARGE_SET: readLargeSetFile\(/);
});

test('publishes only validated aggregate and compact data and clears stale outputs on validation failure or absent aggregates', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'large-set-'));
  const source = join(dir, 'large-set.json');
  const numberedPath = join(dir, 'large-set-numbered.json');
  const output = join(dir, 'dist');
  const target = join(output, 'large-set.json');
  const numberedTarget = join(output, 'large-set-numbered.json');
  const summaryTarget = join(output, 'large-summary.json');
  const numbered = {
    schema: 1, commit: aggregate.commit, run_url: `${aggregate.run_url}/attempts/${aggregate.run_attempt}`,
    formats: Object.fromEntries(Object.entries<{ samples: number; fidelity: { commit: { scored: number } } }>(aggregate.formats)
      .map(([format, { samples, fidelity }]) => [format, {
        similarity: Array(samples).fill(null).fill(0.5, 0, fidelity.commit.scored),
        pages: Array(samples).fill(null), reference_pages: Array(samples).fill(null), timing_ms: Array(samples).fill(null),
        status: Array(samples).fill('other').fill('scored', 0, fidelity.commit.scored),
      }])),
  };
  try {
    const report = { ...aggregate, extra: 'CANARY-SECRET', documents: [{ id: 'SOURCE-DOCUMENT-ID', name: 'CANARY-SECRET.docx' }] };
    const scoredMismatch = structuredClone(report);
    const xlsxCommit = scoredMismatch.formats.xlsx.fidelity.commit;
    xlsxCommit.scored = xlsxCommit.scored === 0 ? 1 : xlsxCommit.scored - 1;
    await mkdir(output);
    for (const [candidate, message, candidateReport = report] of [
      [undefined, 'Missing large-set-numbered.json'],
      ['{', 'Invalid large-set-numbered.json'],
      [{ ...numbered, extra: 'CANARY-SECRET' }, 'Invalid large-set-numbered.json'],
      [{ ...numbered, commit: 'a'.repeat(40) }, 'commit'],
      [{ ...numbered, run_url: 'https://github.com/openooxml/betteroffice/actions/runs/9/attempts/1' }, 'run'],
      [{ ...numbered, run_url: `${aggregate.run_url}/attempts/${BigInt(aggregate.run_attempt) + 1n}` }, 'run'],
      [{ ...numbered, formats: { ...numbered.formats, docx: { similarity: [], pages: [], reference_pages: [], timing_ms: [], status: [] } } }, 'sample count'],
      [numbered, 'xlsx scored count', scoredMismatch],
    ] as const) {
      await writeFile(source, JSON.stringify(candidateReport));
      if (candidate !== undefined) await writeFile(numberedPath, typeof candidate === 'string' ? candidate : JSON.stringify(candidate));
      await writeFile(target, 'stale');
      await writeFile(numberedTarget, 'stale');
      await writeFile(summaryTarget, 'stale');
      await expect(writeLargeSet(source, target)).rejects.toThrow(message);
      await expect(access(target)).rejects.toMatchObject({ code: 'ENOENT' });
      await expect(access(numberedTarget)).rejects.toMatchObject({ code: 'ENOENT' });
      await expect(access(summaryTarget)).rejects.toMatchObject({ code: 'ENOENT' });
    }
    await writeFile(source, JSON.stringify(report));
    await writeFile(numberedPath, JSON.stringify(numbered, null, 2));
    const inlined = readLargeSetFile(source);
    expect(inlined).toBe(JSON.stringify(parseLargeSet(aggregate)));
    await writeLargeSet(source, target);
    const deployed = await readFile(target, 'utf8');
    const deployedNumbered = await readFile(numberedTarget, 'utf8');
    const deployedSummary = await readFile(summaryTarget, 'utf8');
    expect(deployed).toBe(JSON.stringify(summary()));
    expect(JSON.parse(deployed)).toEqual({ ...JSON.parse(inlined), tables: summary().tables });
    expect(deployedNumbered).toBe(JSON.stringify(numbered) + '\n');
    expect(deployedSummary).not.toMatch(/SOURCE-DOCUMENT-ID|CANARY-SECRET/);
    expect(JSON.parse(deployedSummary).formats.docx.rows[0]).toMatchObject({ id: 'DOCX 0001', anchor: 'docx-0001' });
    for (const output of [inlined, deployed, deployedNumbered])
      expect(output).not.toMatch(/CANARY-SECRET|"documents"|"extra"|"published"/);
    expect(renderLargeSet(JSON.parse(deployed))).toContain(`DOCX · ${aggregate.formats.docx.samples.toLocaleString('en-US')} documents`);

    const scope = join(dir, 'large-images-scope.json');
    const kept = { token: 'a'.repeat(32), pages: 1 };
    const withdrawn = { token: 'b'.repeat(32), pages: 1 };
    const withImages = structuredClone(numbered);
    for (const column of ['pages', 'reference_pages'] as const) withImages.formats.docx![column].fill(1, 0, 2);
    await writeFile(numberedPath, JSON.stringify({ ...withImages, images: { docx: { 1: kept, 2: withdrawn } } }));
    for (const [mode, allow, images] of [
      ['all', {}, { docx: { 1: kept, 2: withdrawn } }],
      ['allow-list', { docx: [kept.token] }, { docx: { 1: kept } }],
      ['none', {}, undefined],
    ] as const) {
      await writeFile(scope, JSON.stringify({ mode, allow, max_width_px: null }));
      await writeLargeSet(source, target, scope);
      expect(JSON.parse(await readFile(numberedTarget, 'utf8')).images).toEqual(images);
    }

    for (const invalid of ['{', JSON.stringify({ ...aggregate, formats: { docx: aggregate.formats.docx } })]) {
      await writeFile(target, deployed);
      await writeFile(numberedTarget, deployedNumbered);
      await writeFile(summaryTarget, deployedSummary);
      await writeFile(source, invalid);
      expect(readLargeSetFile(source)).toBe('');
      await expect(writeLargeSet(source, target)).rejects.toThrow('Invalid large-set.json');
      expect(await access(target).then(() => true, () => false)).toBe(false);
      expect(await access(numberedTarget).then(() => true, () => false)).toBe(false);
      expect(await access(summaryTarget).then(() => true, () => false)).toBe(false);
    }

    await writeFile(target, deployed);
    await writeFile(numberedTarget, deployedNumbered);
    await writeFile(summaryTarget, deployedSummary);
    await rm(source);
    expect(readLargeSetFile(source)).toBe('');
    await writeLargeSet(source, target);
    expect(await access(target).then(() => true, () => false)).toBe(false);
    expect(await access(numberedTarget).then(() => true, () => false)).toBe(false);
    expect(await access(summaryTarget).then(() => true, () => false)).toBe(false);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('stacks the three tables below lg and spaces the value columns', async () => {
  const html = renderLargeSet(summary());
  const styles = await readFile(new URL('styles.css', import.meta.url), 'utf8');
  expect(html).toContain('class="grid grid-cols-1 gap-px border border-line-soft bg-line-soft"');
  expect(styles).toMatch(/#large-set > \.grid\s*\{\s*@variant lg\s*\{\s*grid-template-columns: repeat\(3, minmax\(0, 1fr\)\)/);
  expect(styles).toMatch(/#large-set :is\(th, td\):not\(:first-child\)\s*\{\s*padding-left:/);
});
