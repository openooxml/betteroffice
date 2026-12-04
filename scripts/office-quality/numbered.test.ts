import { spawnSync } from 'node:child_process';
import { createHmac } from 'node:crypto';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { expect, test } from 'bun:test';
import { numberReport, numberedSummary, validateNumberedRow, writeNumbered } from './numbered.mjs';
import { aggregateReport, FORMATS, renderLargeSection, renderSection, workflowRun } from './readme.mjs';
import { METHOD, ROUNDS, SAMPLE_SIZE, summarizeTiming } from './timing.mjs';

const marker = 'CANARY-7f3a';
const commit = 'd'.repeat(40);
const date = '2026-11-17';
const credential = 'synthetic-private-read-credential';
const dedicated = 'synthetic-dedicated-numbering-key';
const derive = (secret: string) => createHmac('sha256', secret).update('betteroffice-benchmark-numbering-v1').digest('hex');
const github = {
  GITHUB_SERVER_URL: 'https://github.com', GITHUB_REPOSITORY: 'openooxml/betteroffice',
  GITHUB_RUN_ID: '123', GITHUB_RUN_ATTEMPT: '2',
};
const run = workflowRun(github);
const row = { n: 1, similarity: 0.1234, status: 'scored', pages: 2, reference_pages: 3, timing_ms: 20 };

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

test('validates exactly the numbered columns and formats', () => {
  expect(validateNumberedRow(row)).toEqual(row);
  expect(validateNumberedRow({ ...row, similarity: null, status: 'render/capture' }).status).toBe('render/capture');
  expect(validateNumberedRow({ ...row, similarity: null, status: 'other', pages: null, reference_pages: null, timing_ms: null }).status).toBe('other');
  for (const fields of [
    { name: 'Quarterly Report.docx' }, { path: 'a/b.docx' }, { extra: null },
    { status: 'a/b.docx' }, { status: 'failed: Quarterly Report.docx' }, { status: 'render/missing' },
    { status: '6e017984-4960-4bdb-9158-c47db7866104' }, { status: 'a'.repeat(40) }, { status: 'private-folder-id' },
    { n: 0 }, { n: 1.5 }, { n: '1' }, { similarity: 0.12345 }, { similarity: Infinity }, { similarity: null },
    { pages: 1.5 }, { reference_pages: '3' }, { timing_ms: Infinity },
  ]) expect(() => validateNumberedRow({ ...row, ...fields })).toThrow('Invalid numbered row');
  const { n, ...missing } = row;
  expect(() => validateNumberedRow(missing)).toThrow('Invalid numbered row');
});

test('ranks by format and HMAC, independent of input order, and uses the commit and paired timing values', () => {
  const report = fixture();
  const numbered = numberReport(report, dedicated, run);
  expect(numbered).toEqual({ schema: 1, commit, run_url: `${run.runUrl}/attempts/2`, formats: numbered.formats });
  const rows = numbered.formats.docx;
  const ranked = report.samples.filter((sample) => sample.format === 'docx').map((sample) => ({
    id: sample.id, rank: createHmac('sha256', dedicated).update(`docx\0${sample.id}`).digest('hex'),
  })).sort((a, b) => a.rank.localeCompare(b.rank));
  expect(rows.map((entry) => entry.n)).toEqual(ranked.map((_, index) => index + 1));
  const at = (index: number) => rows[ranked.findIndex(({ id }) => id === report.samples[index].id)];
  expect(at(0)).toEqual({ ...row, n: at(0).n, timing_ms: report.timing_benchmark.docx.summary.channels.commit.mean_ms });
  expect(at(1).timing_ms).toBeNull();
  expect(at(2).timing_ms).toBeNull();
  const failureRank = at(12).n;
  expect(at(12)).toEqual({ n: failureRank, similarity: null, status: 'render/capture', pages: null, reference_pages: null, timing_ms: null });
  for (const format of ['pptx', 'xlsx']) expect(numbered.formats[format]).toEqual([
    { n: 1, similarity: 0.1234, status: 'scored', pages: null, reference_pages: null, timing_ms: null },
  ]);
  report.samples.reverse();
  report.timing_benchmark.docx.samples.reverse();
  expect(numberReport(report, dedicated, run)).toEqual(numbered);
  expect(numberReport(report, 'another-key', run).formats.docx).not.toEqual(rows);
  report.samples.find((sample) => sample.id === `${marker}-docx-12`)!.comparisons[0] = {
    channel: 'commit', renderer_source_commit: commit, status: 'failed', stage: marker, error: marker,
  } as any;
  expect(numberReport(report, dedicated, run).formats.docx[failureRank - 1].status).toBe('other');
});

test('the numbered and README writers expose no private inputs or key material, including on failure', async () => {
  const root = await mkdtemp(join(tmpdir(), 'benchmarks-numbered-'));
  try {
    const report = fixture();
    const aggregate = { ...aggregateReport(report), run_kind: 'private' };
    const reportPath = join(root, 'report.json');
    const aggregatePath = join(root, 'aggregate.json');
    const otherCredential = 'other-private-read-credential';
    const leaks = [marker, credential, dedicated, derive(credential), otherCredential, derive(otherCredential)];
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
    const outputs = [];
    for (const [directory, env] of [
      ['derived', { PRIVATE_R2_READ_SECRET: credential }],
      ['explicit-derived', { BENCHMARK_NUMBERING_KEY: derive(credential) }],
      ['other-credential', { PRIVATE_R2_READ_SECRET: otherCredential }],
      ['dedicated', { BENCHMARK_NUMBERING_KEY: dedicated }],
      ['both', { PRIVATE_R2_READ_SECRET: credential, BENCHMARK_NUMBERING_KEY: dedicated }],
    ] as const) {
      const result = await invoke(directory, env);
      expect([result.code, result.stdout, result.stderr]).toEqual([0, 'numbered rows written\n', '']);
      expect((await readdir(result.output)).sort()).toEqual(['docx.md', 'numbered.json', 'pptx.md', 'xlsx.md']);
      const json = await readFile(join(result.output, 'numbered.json'), 'utf8');
      safe(json);
      outputs.push(JSON.parse(json));
      for (const format of FORMATS) {
        const fragment = await readFile(join(result.output, `${format}.md`), 'utf8');
        safe(fragment);
        expect(fragment).toContain('| # | similarity | status | pages / reference | timing ms |');
      }
    }
    const [derived, explicit, other, onlyDedicated, both] = outputs;
    expect(derived.formats.docx).toHaveLength(13);
    expect(derived).toEqual(explicit);
    expect(other).not.toEqual(derived);
    expect(both).toEqual(onlyDedicated);
    expect(both).not.toEqual(derived);

    const readmePath = join(root, 'README.md');
    const storedPath = join(root, 'large-set.json');
    await writeFile(readmePath, renderSection(report));
    const writer = spawnSync(process.execPath, [join(import.meta.dir, 'readme.mjs'), '--as', 'large', aggregatePath,
      '--date', date, '--run-url', run.runUrl, '--run-attempt', run.runAttempt, readmePath], {
      encoding: 'utf8', env: { QUALITY_PRIVATE: 'true', QUALITY_LARGE_SET_SUMMARY: storedPath },
    });
    safe(writer.stdout + writer.stderr);
    expect(writer.status).toBe(0);
    const readme = await readFile(readmePath, 'utf8');
    const stored = await readFile(storedPath, 'utf8');
    for (const output of [readme, stored, renderSection(report, { privateCorpus: true, date, ...run })]) safe(output);
    expect(readme).toContain(renderLargeSection(JSON.parse(stored)));
    expect(readme).toContain(`by [run 123](${run.runUrl}/attempts/2)`);

    const errorEnvironments: Record<string, string>[] = [{ PRIVATE_R2_READ_SECRET: credential }, { BENCHMARK_NUMBERING_KEY: dedicated }];
    for (const env of errorEnvironments) {
      const bad = JSON.parse(JSON.stringify(report));
      bad.samples[0].comparisons[0].actual_pages = `private/${marker}-${credential}-${dedicated}-${derive(credential)}.docx`;
      await writeFile(reportPath, JSON.stringify(bad));
      const failed = await invoke('failed', env);
      expect([failed.code, failed.stdout, failed.stderr]).toEqual([1, '', 'numbered rows failed\n']);
      expect(await readdir(root)).not.toContain('failed');
    }
  } finally {
    await rm(root, { recursive: true, force: true });
  }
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
