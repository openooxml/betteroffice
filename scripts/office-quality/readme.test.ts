import { spawnSync } from 'node:child_process';
import { mkdir, mkdtemp, readFile, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { expect, test } from 'bun:test';
import { parseLargeSet } from '@betteroffice/shared/large-set';
import { mergeReports } from './merge.mjs';
import { parseCompactNumbered } from './numbered-data.mjs';
import { compactNumbered, numberReport } from './numbered.mjs';
import { aggregateReport, renderLargeSection, renderSection, updateReadme } from './readme.mjs';

const row = (label: string, published: string, current: string) =>
  `<tr><td>${label}</td><td align="right">${published}</td><td align="right">${current}</td></tr>`;

const commit = 'a'.repeat(40);
function report() {
  const comparison = {
    source_verified: true,
    reference: { status: 'ok', sha256: 'source' },
    actual: { status: 'ok', sha256: 'source' },
    penalized_ssim: 0.8,
  };
  return {
    commit,
    versions: { docx: '0.1.0', pptx: '0.0.4', xlsx: '0.1.0' },
    samples: [
      {
        id: 'demo',
        format: 'docx',
        metadata_url: 'https://corpus.betteroffice.dev/demo/metadata.json',
        comparisons: [
          { ...comparison, channel: 'published', version: '0.1.0' },
          { ...comparison, channel: 'commit', renderer_source_commit: commit },
        ],
      },
    ],
  };
}

test('generates every format and never reuses scores for a different release or commit', () => {
  const input = report();
  expect(renderSection(input)).toContain('0.8000');
  input.versions.docx = '0.2.0';
  input.commit = 'b'.repeat(40);
  const section = renderSection(input);
  expect(section).not.toContain('0.8000');
  expect(section).toContain('### PPTX');
  expect(section).toContain('pptx/v/0.0.4"');
  expect(section).toContain('xlsx/v/0.1.0"');
  expect(section).toContain(row('SSIM', '—', '—'));
  expect(section).toContain(row('Scored/total', '0/1', '0/1'));
});

test('reports DOCX page agreement apart from SSIM, and only where pages are known', () => {
  const input = report();
  const paged = (reference: number, actual: number, id: string) => ({
    id,
    format: 'docx',
    metadata_url: `https://corpus.betteroffice.dev/${id}/metadata.json`,
    comparisons: [
      {
        source_verified: true,
        reference: { status: 'ok', sha256: 'source' },
        actual: { status: 'ok', sha256: 'source' },
        penalized_ssim: 0.8,
        reference_pages: reference,
        actual_pages: actual,
        channel: 'commit',
        renderer_source_commit: commit,
      },
    ],
  });
  // two exact, one two pages short, one page over: 2/4 exact, error 3
  input.samples = [paged(4, 4, 'a'), paged(9, 9, 'b'), paged(5, 3, 'c'), paged(2, 3, 'd')] as any;
  const section = renderSection(input);
  expect(section).toContain(row('Exact page counts', '—', '2/4'));
  expect(section).toContain(row('Absolute page error', '—', '3'));
  // a comparison without page counts contributes to SSIM but not to page agreement
  input.samples = [paged(4, 4, 'a'), report().samples[0]] as any;
  const mixed = renderSection(input);
  expect(mixed).toContain(row('Exact page counts', '—', '1/1'));
});

test('refuses a README without generated markers and leaves every section in it untouched', async () => {
  const readme =
    '# Project\n\n## Packages\n\n### DOCX\n\nPackage list.\n\n## Development\n\nCommands.\n\n## Visual fidelity\n\nOld text.\n\n## Contributing\n\nPolicy.\n';
  expect(() => updateReadme(readme, renderSection(report()))).toThrow('README has no generated block');
  const dir = await mkdtemp(join(tmpdir(), 'readme-no-markers-'));
  try {
    const path = join(dir, 'README.md');
    await writeFile(path, readme);
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(merged(report())));
    refused(cli(['--as', 'large', '--date', DATE, 'aggregate.json', 'README.md'], dir, true), 'README has no generated block');
    expect(await readFile(path, 'utf8')).toBe(readme);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('refuses failed or mismatched render records', () => {
  const input = report();
  input.samples[0].comparisons[0].actual.sha256 = 'wrong';
  expect(() => renderSection(input)).toThrow('mismatched');
});

test('keeps each format tied to its own published version and comparison', () => {
  const input = report();
  for (const [format, version, score] of [
    ['pptx', '0.0.4', 0.91],
    ['xlsx', '0.1.0', 0.87],
  ] as const) {
    input.samples.push({
      id: format,
      format,
      metadata_url: `https://corpus.betteroffice.dev/${format}/metadata.json`,
      comparisons: input.samples[0].comparisons.map((comparison) => ({
        ...comparison,
        version,
        penalized_ssim: score,
      })),
    });
  }
  const section = renderSection(input);
  const pptx = section.slice(section.indexOf('### PPTX'), section.indexOf('### XLSX'));
  expect(pptx).toContain(row('SSIM', '0.9100', '0.9100'));
  expect(pptx).toContain(row('Scored/total', '1/1', '1/1'));
  const xlsx = section.slice(section.indexOf('### XLSX'));
  expect(xlsx).toContain(row('SSIM', '0.8700', '0.8700'));
  expect(xlsx).toContain(row('Scored/total', '1/1', '1/1'));
  expect(section).toContain(row('SSIM', '0.8000', '0.8000'));
});

test('all failures show no score and cannot carry an invented zero', () => {
  const input = report();
  const failure = {
    channel: 'published',
    version: '0.1.0',
    status: 'failed',
    stage: 'capture',
    error: 'Could not render',
  };
  const failedReport = {
    ...input,
    samples: [{ ...input.samples[0], comparisons: [failure] }],
  };
  const section = renderSection(failedReport);
  expect(section).not.toContain('0.0000');
  expect(section).toContain(row('SSIM', '—', '—'));
  expect(section).toContain(row('Exact page counts', '—', '—'));
  expect(section).not.toContain('Could not render');
  expect(() =>
    renderSection({
      ...failedReport,
      samples: [
        { ...input.samples[0], comparisons: [{ ...failure, penalized_ssim: 0 }] },
      ],
    })
  ).toThrow('Invalid failed comparison');
});

test('omits failure diagnostics from the README', () => {
  const input = report();
  const failedReport = {
    ...input,
    samples: [
      {
        ...input.samples[0],
        comparisons: [
          {
            channel: 'published',
            version: '0.1.0',
            status: 'failed',
            stage: 'capture',
            error:
              '<script>alert(1)</script>|[link](https://example.com/private)\nextra row',
          },
        ],
      },
    ],
  };
  const section = renderSection(failedReport);
  expect(section).not.toContain('<script>');
  expect(section).not.toContain('https://example.com');
  expect(section).not.toContain('extra row');
  expect(section).not.toContain('Failed or missing');
  expect(section).not.toContain('<td>Sample</td>');
});

test('duplicate and invalid successful comparisons cannot be published', () => {
  const input = report();
  input.samples[0].comparisons.push(input.samples[0].comparisons[0]);
  expect(() => renderSection(input)).toThrow('Duplicate');
  for (const changed of [
    { source_verified: false },
    { actual: { status: 'error', sha256: 'source' } },
    { reference: { status: 'ok' }, actual: { status: 'ok' } },
    { penalized_ssim: NaN },
    { penalized_ssim: 2 },
    { resized: true },
  ]) {
    const invalid = report();
    Object.assign(invalid.samples[0].comparisons[0], changed);
    expect(() => renderSection(invalid)).toThrow('mismatched');
  }
});

test('the section embeds the benchmark chart flush left, over collapsed data, with the numbers as alt text', () => {
  const section = renderSection(report());
  for (const name of ['benchmarks']) {
    expect(section).toContain(`<source media="(prefers-color-scheme: dark)" srcset="https://betteroffice.dev/api/charts/${name}.svg?theme=dark">`);
    expect(section).toContain(`<img src="https://betteroffice.dev/api/charts/${name}.svg" alt="`);
  }
  expect(section).toContain('width="100%">');
  expect(section).not.toContain('<p align="center">');
  expect(section.indexOf('<picture>')).toBeLessThan(section.indexOf('<details>\n<summary>Data</summary>'));
  expect(section.indexOf('<summary>Data</summary>')).toBeLessThan(section.indexOf('### DOCX'));
  expect(section.indexOf('### XLSX')).toBeLessThan(section.indexOf('</details>'));
  expect(section).not.toContain('perf.svg');
  expect(section.lastIndexOf('</details>')).toBeLessThan(section.indexOf('For how scores'));
  expect(section.startsWith('<!-- BEGIN GENERATED VISUAL FIDELITY -->')).toBe(true);
});

test('the aggregate carries per-format counts and means and nothing that names a document', () => {
  const input = report();
  input.samples.push({
    ...input.samples[0],
    id: 'second',
    metadata_url: 'https://corpus.betteroffice.dev/second/metadata.json',
    comparisons: input.samples[0].comparisons.map((entry) => ({ ...entry, penalized_ssim: 0.6, reference_pages: 2, actual_pages: 3 })),
  });
  const aggregate = aggregateReport(input);
  expect(aggregate.schema_version).toBe(1);
  expect(aggregate.commit).toBe(commit);
  expect(aggregate.formats.docx).toEqual({
    samples: 2,
    published_version: '0.1.0',
    libreoffice_version: null,
    fidelity: {
      published: { ssim: 0.7, scored: 2, total: 2, exact_pages: 0, paged: 1, page_error: 1 },
      commit: { ssim: 0.7, scored: 2, total: 2, exact_pages: 0, paged: 1, page_error: 1 },
      libreoffice: null,
    },
    failures: [],
  });
  expect(aggregate.formats.pptx.samples).toBe(0);
  expect(aggregate.formats.pptx.fidelity.commit).toEqual({ ssim: null, scored: 0, total: 0, exact_pages: 0, paged: 0, page_error: 0 });
  const text = JSON.stringify(aggregate);
  for (const leak of ['demo', 'second', 'metadata', 'corpus.betteroffice.dev', 'sha256'])
    expect(text.includes(leak) && leak).toBe(false);
});

test('the aggregate refuses the same invalid reports the README refuses', () => {
  const input = report();
  input.commit = 'short';
  expect(() => aggregateReport(input)).toThrow('Expected a full commit SHA');
});

test('the aggregate counts failures by area, channel and stage without their messages', () => {
  const input = report();
  input.samples[0].comparisons[1] = {
    channel: 'commit', renderer_source_commit: commit, status: 'failed', stage: 'capture',
    error: 'navigation to https://corpus.betteroffice.dev/demo/source.docx failed',
  } as any;
  const aggregate = aggregateReport(input);
  expect(aggregate.formats.docx.failures).toEqual([{ area: 'render', channel: 'commit', stage: 'capture', count: 1 }]);
  const text = JSON.stringify(aggregate);
  for (const leak of ['demo', 'navigation', 'corpus.betteroffice.dev']) expect(text.includes(leak) && leak).toBe(false);
});

test('a private run headline lists no document', () => {
  const input = report();
  const shown = renderSection(input, { privateCorpus: true });
  expect(shown).toContain('aggregates only; documents are not public');
  for (const sample of input.samples) expect(shown).not.toContain(sample.id);
  expect(renderSection(input)).toContain('https://benchmarks.betteroffice.dev');
});

const three = (label: string, ...cells: string[]) =>
  `<tr><td>${label}</td>${cells.map((cell) => `<td align="right">${cell}</td>`).join('')}</tr>`;

test('reports PPTX slide agreement like DOCX pages, and no page rows for XLSX print ranges', () => {
  const input = report();
  const comparison = (channel: string, reference: number, actual: number) => ({
    source_verified: true, reference: { status: 'ok', sha256: 'source' }, actual: { status: 'ok', sha256: 'source' },
    penalized_ssim: 0.9, reference_pages: reference, actual_pages: actual, channel,
    ...(channel === 'commit' ? { renderer_source_commit: commit } : { version: channel === 'published' ? '0.0.4' : '0.1.0' }),
  });
  input.samples = [
    { id: 'p1', format: 'pptx', comparisons: [comparison('published', 12, 12), comparison('commit', 12, 12)] },
    { id: 'p2', format: 'pptx', comparisons: [comparison('published', 5, 7), comparison('commit', 5, 5)] },
    { id: 'x1', format: 'xlsx', comparisons: [comparison('published', 2, 2), comparison('commit', 2, 2)] },
  ] as any;
  const section = renderSection(input);
  const pptx = section.slice(section.indexOf('### PPTX'), section.indexOf('### XLSX'));
  expect(pptx).toContain(row('Exact page counts', '1/2', '2/2'));
  expect(pptx).toContain(row('Absolute page error', '2', '0'));
  const xlsx = section.slice(section.indexOf('### XLSX'));
  expect(xlsx).not.toContain('Exact page counts');
  expect(xlsx).not.toContain('Absolute page error');
});

test('the corpus line is generated from document and page counts, aggregates only', () => {
  const input: any = { ...report(), corpus: { docx: { documents: 1776, pages: 20204 }, pptx: { documents: 656, pages: 12477 }, xlsx: { documents: 3297, pages: 5384 } } };
  const section = renderSection(input, { privateCorpus: true });
  expect(section).toContain('Corpus: 1,776 DOCX documents (20,204 pages), 656 PPTX presentations (12,477 slides) and 3,297 XLSX workbooks (5,384 printed pages), each with a Microsoft Office reference.');
  expect(section).toContain('XLSX is compared per Excel print range, one range per page, so its page counts always match and are not reported.');
  const visual = renderSection(input);
  expect(visual.indexOf('Corpus: ')).toBeLessThan(visual.indexOf('<picture>'));
  expect(section).not.toContain('<picture>');
  expect(renderSection(report())).not.toContain('Corpus: ');
  expect(aggregateReport(input).formats.pptx.corpus).toEqual({ documents: 656, pages: 12477 });
  expect(() => renderSection({ ...input, corpus: { docx: { documents: 2, pages: 1 } } })).toThrow('Invalid corpus summary');
});

const sourceSha = 'c'.repeat(40);
const lo = '26.2.3.2';
function calculated(fully: Record<string, boolean>) {
  const result = (ok: boolean, ms: number) => ({ status: 'ok', correct: ok ? 4 : 3, total: 4, elapsed_ms: Array(5).fill(ms) });
  return { published: result(fully.published, 10), commit: result(fully.commit, 10), libreoffice: result(fully.libreoffice, 30) };
}
function xlsxReport() {
  const input: any = report();
  input.source_sha = sourceSha;
  input.xlsx_benchmark = {
    libreoffice_version: lo, published_version: '0.1.0', builds: { commit: { source_sha: sourceSha } },
    reference_coverage: { total: 4, measured: 2, no_formulas: ['n'], missing_reference: ['m'] },
  };
  input.samples.push(
    { id: 'w1', format: 'xlsx', comparisons: [], calculations: calculated({ published: true, commit: true, libreoffice: false }) },
    { id: 'w2', format: 'xlsx', comparisons: [], calculations: calculated({ published: false, commit: true, libreoffice: true }) },
  );
  return input;
}

test('the recalc note and the aggregate carry per-channel fully matching workbooks, generated from the data', () => {
  const section = renderSection(xlsxReport());
  expect(section).toContain(`Recalc rows: 2 workbooks with formulas (8 formula results), each recalculated from cleared caches and compared with the values Excel saved. Workbooks fully matching: BetterOffice 0.1.0 1/2, BetterOffice at ${commit.slice(0, 8)} 2/2, LibreOffice ${lo} 1/2. 1 further workbook has no Excel calculation reference and is not counted.`);
  expect(section).toContain(three('Recalc accuracy', '87.50%', '100.00%', '87.50%'));
  expect(section).not.toContain('Recalc workbooks fully matching');
  const recalc = aggregateReport(xlsxReport()).formats.xlsx.recalc;
  expect(recalc.commit).toEqual({ correct: 8, total: 8, workbooks: 2, fully_matching: 2, mean_ms: null });
  expect(recalc.libreoffice.fully_matching).toBe(1);
  expect(JSON.stringify(recalc)).not.toContain('w1');
});

function timed(mean: Record<string, number>) {
  const channel = (value: number) => ({ successful: 2, mean_ms: value, median_ms: value, round_means_ms: [value, value, value], round_spread: 0 });
  return {
    method: 'sequential-paired-sample-v1', rounds: 3, sample_size: 200, runner: { processors: 4 },
    summary: { format: 'xlsx', total: 2, common: 2,
      channels: { published: channel(mean.published), commit: channel(mean.commit), libreoffice: channel(mean.libreoffice) },
      ratio_to_libreoffice: { published: { geometric_mean: 0.5, ci95: [0.4, 0.6] }, commit: { geometric_mean: 0.5, ci95: [0.4, 0.6] } } },
    samples: [{ id: 'w1' }],
  };
}

test('private runs show time rows only from the sequential timing job, as the mean per document', () => {
  expect(renderSection(xlsxReport())).toContain('<td>Recalc time (avg)</td>');
  const untimed = renderSection(xlsxReport(), { privateCorpus: true });
  expect(untimed).not.toContain('Recalc time (avg)');
  expect(untimed).not.toContain('Render time (avg)');
  expect(untimed).not.toContain('average time per file');
  expect(untimed).not.toContain('Times: ');
  const input = xlsxReport();
  input.timing_benchmark = { xlsx: timed({ published: 120.4, commit: 99.6, libreoffice: 410 }) };
  const shown = renderSection(input, { privateCorpus: true });
  expect(shown).toContain(three('Recalc time (avg)', '120 ms', '100 ms', '410 ms'));
  expect(shown).not.toContain('<picture>');
  expect(shown).toContain(`Times: mean per document over a seeded sample of up to 200 documents per format. A document counts only when every engine timed it in every round: XLSX 2 of 2 sampled (timed per engine: BetterOffice 0.1.0 2, BetterOffice at ${commit.slice(0, 8)} 2, LibreOffice 2). They run one after another on one machine per format`);
  expect(shown).not.toContain('w1');
  const timing = aggregateReport(input).formats.xlsx.timing;
  expect(timing.channels.commit).toEqual({ successful: 2, mean_ms: 100, median_ms: 100, round_means_ms: [100, 100, 100], round_spread: 0 });
  expect(timing.ratio_to_libreoffice.commit).toEqual({ geometric_mean: 0.5, ci95: [0.4, 0.6] });
  expect(JSON.stringify(timing)).not.toContain('w1');
});

test('the timing note states how many timed documents had notes whose layout did not converge', () => {
  const input = xlsxReport();
  const docx = timed({ published: 300, commit: 200, libreoffice: 500 });
  docx.summary = { ...docx.summary, format: 'docx', notes_not_converged: 1 } as any;
  input.timing_benchmark = { docx };
  const shown = renderSection(input, { privateCorpus: true });
  expect(shown).toContain(`DOCX 2 of 2 sampled (timed per engine: BetterOffice 0.1.0 2, BetterOffice at ${commit.slice(0, 8)} 2, LibreOffice 2, 1 of them with notes whose layout did not converge, timed as the product renders them)`);
  expect(aggregateReport(input).formats.docx.timing.notes_not_converged).toBe(1);
});

function fontsReport() {
  const input = report();
  const published = { package: '@betteroffice/fonts@0.4.2', cjk: '@betteroffice/fonts-cjk@0.4.2', copy: 'local release copy' };
  const workspace = { package: '@betteroffice/fonts@0.5.0', copy: 'workspace', base_latin: 4 };
  const second = {
    ...input.samples[0],
    id: 'second',
    metadata_url: 'https://corpus.betteroffice.dev/second/metadata.json',
    comparisons: input.samples[0].comparisons.map((entry) => ({ ...entry })),
  };
  input.samples.push(second);
  const [first] = input.samples;
  Object.assign(first.comparisons[0], { fonts: { ...published, advertised: 90, loaded_faces: ['Carlito-Regular.ttf', 'Caladea-Bold.ttf'], failed_faces: { 'NotoSansJP-Regular.otf': 'http 404' } } });
  Object.assign(second.comparisons[0], { fonts: { ...published, advertised: 90, loaded_faces: ['Carlito-Regular.ttf', 'NotoSansJP-Regular.otf'], failed_faces: { 'Gelasio-Bold.ttf': 'blocked', 'Inter-Regular.ttf': 'error' } } });
  Object.assign(first.comparisons[1], { fonts: { ...workspace, advertised: 120, loaded_faces: ['Carlito-Regular.ttf.zst'], failed_faces: {} } });
  Object.assign(second.comparisons[1], { fonts: { ...workspace, advertised: 120, loaded_faces: ['Carlito-Regular.ttf.zst', 'Caladea-Bold.ttf.zst'], failed_faces: {} } });
  return input;
}

const noFontCounts = (section: string) => {
  for (const text of ['did not load', 'M = ', 'by reason', 'not measured', 'nothing was measured', 'unattributed', 'face loads'])
    expect(section.includes(text) && text).toBe(false);
};

test('the section names each arm font source only, without face counts', () => {
  const section = renderSection(fontsReport());
  expect(section).toContain('\n- Published fonts: @betteroffice/fonts@0.4.2 and @betteroffice/fonts-cjk@0.4.2 (local release copy)\n');
  expect(section).toContain('\n- Commit fonts: @betteroffice/fonts@0.5.0 (workspace)\n');
  noFontCounts(section);
  expect(renderSection(report())).not.toContain('fonts:');
});

test('PPTX and XLSX arms name their font source only', () => {
  const input = report();
  input.samples.push({
    ...input.samples[0],
    id: 'deck',
    format: 'pptx',
    comparisons: [
      { ...input.samples[0].comparisons[0], version: '0.0.4', fonts: { package: '@betteroffice/fonts@0.4.2', cjk: '@betteroffice/fonts-cjk@0.4.2', copy: 'local release copy' } },
      { ...input.samples[0].comparisons[1], fonts: { package: '@betteroffice/fonts@0.5.0', copy: 'workspace' } },
    ],
  } as any);
  const section = renderSection(input);
  expect(section).toContain('\n- Published fonts: @betteroffice/fonts@0.4.2 and @betteroffice/fonts-cjk@0.4.2 (local release copy)\n');
  expect(section).toContain('\n- Commit fonts: @betteroffice/fonts@0.5.0 (workspace)\n');
  noFontCounts(section);
});

test('the aggregate counts advertised, loaded and failed faces per arm by reason, without names', () => {
  const { fonts } = aggregateReport(fontsReport()).formats.docx;
  expect(fonts).toEqual({
    published: {
      sources: ['@betteroffice/fonts@0.4.2 and @betteroffice/fonts-cjk@0.4.2 (local release copy)'],
      captures: 2,
      missing: 0,
      advertised: 90,
      base_latin: 0,
      requested: 5,
      loaded: 2,
      failed: 3,
      reasons: { 'http 404': 1, blocked: 1, error: 1 },
      unattributed: { loaded: 0, failed: 0 },
      not_measured: { timed_out: 0, errored: 0 },
    },
    commit: {
      sources: ['@betteroffice/fonts@0.5.0 (workspace)'],
      captures: 2,
      missing: 0,
      advertised: 120,
      base_latin: 4,
      requested: 2,
      loaded: 2,
      failed: 0,
      reasons: {},
      unattributed: { loaded: 0, failed: 0 },
      not_measured: { timed_out: 0, errored: 0 },
    },
  });
  const text = JSON.stringify(aggregateReport(fontsReport()));
  for (const leak of ['Carlito', 'Gelasio', 'NotoSansJP', 'second', 'demo'])
    expect(text.includes(leak) && leak).toBe(false);
  expect(aggregateReport(report()).formats.docx.fonts).toBeUndefined();
});

test('the aggregate counts a roundtrip stage or a font reason outside the fixed sets as other', async () => {
  const { fontArmLine, fontSummary } = await import('./readme.mjs');
  const input = fontsReport();
  Object.assign(input.samples[0], { roundtrip: { published: { parse: { status: 'ok' }, roundtrip: { status: 'failed', stage: '/tmp/x/y.ttf', error: 'failed' } } } });
  (input.samples[1] as any).comparisons[0].fonts.failed_faces['Inter-Regular.ttf'] = 'host-a /tmp/x/y.ttf';
  const aggregate = aggregateReport(input);
  expect(aggregate.formats.docx.fonts.published.reasons).toEqual({ 'http 404': 1, blocked: 1, other: 1 });
  expect(aggregate.formats.docx.failures).toEqual([{ area: 'roundtrip', channel: 'published', stage: 'other', count: 1 }]);
  const text = JSON.stringify([aggregate, renderSection(input), fontArmLine('published', fontSummary(input.samples, 'published'))]);
  for (const leak of ['host-a', '/tmp/x/y.ttf']) expect(text.includes(leak) && leak).toBe(false);
});

test('a font count that is not a non-negative integer fails naming the job and the field, never the value', () => {
  for (const [field, value] of [['unattributed.loaded', 'host-a'], ['unattributed.failed', -3], ['advertised', 1e20], ['advertised', -3]] as const) {
    const input = fontsReport();
    const fonts = (input.samples[1] as any).comparisons[0].fonts;
    if (field === 'advertised') fonts.advertised = value;
    else fonts.unattributed = { loaded: 0, failed: 0, [field.split('.')[1]]: value };
    let message = '';
    try {
      aggregateReport(input);
    } catch (error) {
      message = (error as Error).message;
    }
    expect(message).toContain('docx measure job');
    expect(message).toContain(`fonts.${field}`);
    expect(message.includes(String(value)) && String(value)).toBe(false);
  }
});

test('the arm line states how many advertised faces did not load and why', async () => {
  const { fontArmLine, fontSummary } = await import('./readme.mjs');
  const { samples } = fontsReport();
  expect(fontArmLine('published', fontSummary(samples, 'published'))).toBe(
    "published arm: 3 of 5 faces did not load (M = faces the documents requested that the arm's provider offers, base latin: none in this release), by reason: blocked 1, error 1, http 404 1; sliced faces are observed only through their whole-face fallback at open; a chunk that fails or times out after open paints blank glyphs and is not observed"
  );
  expect(fontArmLine('commit', fontSummary(samples, 'commit'))).toBe(
    "commit arm: 0 of 2 faces did not load (M = faces the documents requested that the arm's provider offers, base latin included), by reason: none; sliced faces are observed only through their whole-face fallback at open; a chunk that fails or times out after open paints blank glyphs and is not observed"
  );
});

const VISUAL_BEGIN = '<!-- BEGIN GENERATED VISUAL FIDELITY -->';
const VISUAL_END = '<!-- END GENERATED VISUAL FIDELITY -->';
const LARGE_BEGIN = '<!-- BEGIN GENERATED LARGE SET -->';
const LARGE_END = '<!-- END GENERATED LARGE SET -->';
const DATE = '2026-11-17';
const RUN = 'https://github.com/openooxml/betteroffice/actions/runs/44216627357';
const GENERATED_BY = '*Generated by the [Benchmarks action](.github/workflows/visual-fidelity.yml)';
const SITE_INTRO = 'Better visualizations and per-document results are on the [benchmarks site](https://benchmarks.betteroffice.dev).';
const largeIntro = (corpus: string, runUrl?: string) => {
  const run = runUrl ? `, run [${runUrl.split('/').at(-1)}](${runUrl})` : '';
  return `${GENERATED_BY}${run}, on a corpus of ${corpus} files. ${SITE_INTRO}*`;
};
const span = (text: string, begin: string, end: string) => text.slice(text.indexOf(begin), text.indexOf(end) + end.length);
const shell = (blocks: string) => `# Project\n\n## Packages\n\nList.\n\n## Fonts\n\nFonts.\n\n${blocks}\n\n## Evals\n\nEvals.\n`;

function assertFreshLargeSet(readme: string, stored: string) {
  const section = renderLargeSection(JSON.parse(stored), { readme });
  expect(updateReadme(readme, section)).toBe(readme);
}

test('the repository README is reproduced byte for byte from the committed aggregate', async () => {
  const readme = await readFile(new URL('../../README.md', import.meta.url), 'utf8');
  const stored = JSON.parse(await readFile(new URL('large-set.json', import.meta.url), 'utf8'));
  const section = renderLargeSection(stored);
  expect(updateReadme(readme, section)).toBe(readme);
  expect(readme).not.toContain(LARGE_BEGIN);
  expect(readme).not.toContain(LARGE_END);
});

function later() {
  const input = report();
  input.commit = 'b'.repeat(40);
  (input.samples[0].comparisons[1] as any).renderer_source_commit = input.commit;
  return input;
}

test('a private run replaces the visual fidelity block and removes the old large set block', () => {
  const visual = renderSection(report());
  const legacy = `${LARGE_BEGIN}\nold large set\n${LARGE_END}`;
  const section = renderLargeSection(merged(later()), { date: DATE });
  expect(updateReadme(shell(`${visual}\n\n${legacy}`), section)).toBe(shell(section));
  expect(updateReadme(shell(`${legacy}\n\n${visual}`), section)).toBe(shell(section));
});

test('removing the legacy block leaves one blank line between paragraphs', () => {
  const visual = renderSection(report());
  const legacy = `${LARGE_BEGIN}\nold large set\n${LARGE_END}`;
  const section = renderLargeSection(merged(later()), { date: DATE });
  for (const lines of [(text: string) => text, crlf]) {
    for (const gap of ['\n', '\n\n\n', '\n \t\n']) {
      const readme = shell(`${visual}\n\nBefore.${gap}${legacy}${gap}After.`);
      expect(updateReadme(lines(readme), section)).toBe(lines(shell(`${section}\n\nBefore.\n\nAfter.`)));
    }
  }
});

test('refuses a README that has only the legacy large set markers', () => {
  const legacy = renderSection(report(), { privateCorpus: true, date: DATE });
  const section = renderLargeSection(merged(later()), { date: DATE });
  expect(() => updateReadme(shell(legacy), section)).toThrow('README has no generated block');
});

test('a second private run replaces the visual fidelity block in place', () => {
  const first = renderLargeSection(merged(report()), { date: DATE, runUrl: 'https://github.com/openooxml/betteroffice/actions/runs/1' });
  const second = renderLargeSection(merged(later()), { date: '2026-11-18', runUrl: RUN });
  const firstReadme = updateReadme(shell(renderSection(report())), first);
  expect(firstReadme).toBe(shell(first));
  expect(updateReadme(firstReadme, second)).toBe(shell(second));
  expect(second.split('\n').filter((line) => line.startsWith(GENERATED_BY))).toEqual([largeIntro('1 DOCX, 0 XLSX and 0 PPTX', RUN)]);
});

test('refuses a README with a repeated or broken pair of either kind', () => {
  const visual = renderSection(report());
  const large = renderSection(report(), { privateCorpus: true, date: DATE });
  expect(() => updateReadme(shell(`${visual}\n\n${large}\n\n${large}`), visual)).toThrow('Broken generated markers');
  expect(() => updateReadme(shell(`${LARGE_BEGIN}\n${visual}`), visual)).toThrow('Broken generated markers');
});

test('the large set section carries one generated line and aggregates only, with no ids or chart', () => {
  const input: any = report();
  input.samples.push({
    id: 'hidden-name', format: 'pptx', metadata_url: 'https://corpus.betteroffice.dev/hidden-name/metadata.json',
    comparisons: [{ channel: 'commit', renderer_source_commit: commit, status: 'failed', stage: 'capture',
      error: 'navigation to https://corpus.betteroffice.dev/hidden-name/source.pptx failed' }],
  });
  const section = renderSection(input, { privateCorpus: true, date: DATE });
  expect(section.startsWith(LARGE_BEGIN)).toBe(true);
  expect(section.endsWith(LARGE_END)).toBe(true);
  expect(section).toContain('\n## Benchmarks: large set\n');
  expect(section.split('\n').filter((line) => line.startsWith('*Generated'))).toEqual([
    `*Generated by the [Benchmarks action](.github/workflows/visual-fidelity.yml) from 1 DOCX, 1 PPTX and 0 XLSX documents at <a href="https://github.com/openooxml/betteroffice/commit/${commit}">${commit.slice(0, 8)}</a> on ${DATE}; aggregates only; documents are not public.*`,
  ]);
  for (const leak of ['demo', 'hidden-name', 'metadata', 'navigation', 'api/charts', '<picture>', 'GENERATED VISUAL FIDELITY'])
    expect(section.includes(leak) && leak).toBe(false);
  expect(() => renderSection(input, { privateCorpus: true, date: '17.11.2026' })).toThrow('Invalid date');
});

const script = join(import.meta.dir, 'readme.mjs');
const cli = (args: string[], cwd: string, privateRun: boolean, env: Record<string, string> = {}) =>
  spawnSync(process.execPath, [script, ...args], { cwd, encoding: 'utf8', env: { ...process.env, ...env, QUALITY_PRIVATE: privateRun ? 'true' : 'false' } });
const refused = (result: { status: number | null; stderr: string }, text: string) =>
  expect({ refused: result.status !== 0, stderr: result.stderr }).toEqual({ refused: true, stderr: expect.stringContaining(text) });

const largeRenderer = async () => ((await import('./readme.mjs')) as any).renderLargeSection;

test('the CLI writes the benchmark section from aggregate.json and rejects a symlink destination', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-cli-'));
  try {
    const aggregate = merged(fullReport());
    const section = renderLargeSection(aggregate, { date: DATE });
    const legacy = renderSection(report(), { privateCorpus: true, date: DATE });
    const path = join(dir, 'README.md');
    await writeFile(path, shell(`${renderSection(report())}\n\n${legacy}`));
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(aggregate));
    ok(cli(['--as', 'large', '--date', DATE, 'aggregate.json', 'README.md'], dir, true));
    expect(await readFile(path, 'utf8')).toBe(shell(section));
    await symlink('README.md', join(dir, 'link.md'));
    refused(cli(['--as', 'large', '--date', DATE, 'aggregate.json', 'link.md'], dir, true), 'must be a regular file');
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('--public is refused in either run kind and the README is unchanged', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-no-public-option-'));
  try {
    const visual = renderSection(report());
    const stale = `${VISUAL_BEGIN}\n## Benchmarks\n\n${GENERATED_BY}.*\n\nOlder private numbers.\n\n${VISUAL_END}`;
    const path = join(dir, 'README.md');
    await writeFile(path, shell(stale));
    await writeFile(join(dir, 'main.md'), shell(visual));
    await writeFile(join(dir, 'aggregate.json'), `${JSON.stringify(merged(later()), null, 2)}\n`);
    refused(cli(['--as', 'small', 'aggregate.json', 'README.md'], dir, false), 'usage: readme.mjs');
    for (const privateRun of [false, true])
      refused(cli(['--as', 'large', '--public', 'main.md', '--date', DATE, 'aggregate.json', 'README.md'], dir, privateRun), '--public');
    expect(await readFile(path, 'utf8')).toBe(shell(stale));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

function fullReport() {
  const input: any = xlsxReport();
  input.corpus = { docx: { documents: 1776, pages: 20204 }, xlsx: { documents: 3297, pages: 5384 } };
  input.xlsx_fidelity_benchmark = { libreoffice_version: lo, source_sha: sourceSha };
  input.roundtrip_benchmark = { xlsx: { libreoffice_version: lo, published_version: '0.1.0', builds: { commit: { source_sha: sourceSha } } } };
  const scored = (penalized_ssim: number) => ({ source_verified: true, reference: { status: 'ok', sha256: 'source' }, actual: { status: 'ok', sha256: 'source' }, penalized_ssim });
  const parsed = { parse: { status: 'ok' }, roundtrip: { status: 'failed', error: 'changed parts' } };
  const unreadable = { parse: { status: 'failed', error: 'unreadable' }, roundtrip: { status: 'failed', error: 'unreadable' } };
  input.samples.filter((sample: any) => sample.format === 'xlsx').forEach((sample: any, index: number) => {
    sample.comparisons = [
      { ...scored(0.91 + index / 100), channel: 'published', version: '0.1.0' },
      { ...scored(0.95), channel: 'commit', renderer_source_commit: commit },
      { ...scored(0.85005), channel: 'libreoffice', version: lo },
    ];
    sample.roundtrip = { published: parsed, commit: parsed, libreoffice: index ? unreadable : parsed };
  });
  const docx = timed({ published: 300.5, commit: 199.49, libreoffice: 500 });
  docx.summary = { ...docx.summary, format: 'docx', notes_not_converged: 1 } as any;
  input.timing_benchmark = { docx, xlsx: timed({ published: 120.4, commit: 99.6, libreoffice: 410 }) };
  return input;
}

const written = (input: any) => JSON.parse(`${JSON.stringify(aggregateReport(input), null, 2)}\n`);
const merged = (input: any) => ({ ...written(input), run_kind: 'private' });

test('the large set shows sorted, distinct Office reference versions from the frozen plan', () => {
  const input = report();
  const formats = ['docx', 'pptx', 'xlsx'] as const;
  const hash = 'e'.repeat(64);
  const planSamples = [
    ['docx', '16.112.3'], ['docx', '16.111.1'], ['docx', '16.112.3'], ['docx', undefined], ['docx', '12345'],
    ['pptx', '16.109.2'], ['xlsx', '26.2'],
  ].map(([format, version], index) => ({
    id: `synthetic-${index}`, format,
    metadata: {
      format, source: { sha256: hash }, reference_pages: [{}],
      reference: { status: 'ok', dpi: 150, sha256: hash, pages: 1, version },
    },
  }));
  const identity = { commit, source_sha: 'b'.repeat(40), versions: input.versions, react_version: '1.0.0' };
  const reports = formats.map((format) => ({
    ...identity, format,
    samples: planSamples.filter((sample) => sample.format === format).map(({ id }) => ({
      id, format, source_sha256: hash,
      comparisons: input.samples[0].comparisons.map((result) => ({
        ...result,
        ...(result.channel === 'published' ? { version: input.versions[format] } : {}),
        reference: { status: 'ok', sha256: hash }, actual: { status: 'ok', sha256: hash },
        reference_pages: 1, actual_pages: 1,
      })),
    })),
  }));
  const combined = mergeReports({ ...identity, schema_version: 1, formats, samples: planSamples }, reports);
  const aggregate = written(combined);
  expect(aggregate.formats.docx.reference_versions).toEqual(['16.111.1', '16.112.3']);
  const summary = renderSection(combined, { privateCorpus: true, date: DATE });
  for (const reference of ['Word 16.111.1, 16.112.3', 'PowerPoint 16.109.2', 'Excel 26.2'])
    expect(summary).toContain(`Reference: ${reference}`);
  expect(JSON.stringify(aggregate)).not.toContain('synthetic-');
  expect(renderLargeSection({ ...aggregate, run_date: DATE })).not.toContain('Reference:');
  for (const format of formats) delete aggregate.formats[format].reference_versions;
  const legacy = renderLargeSection(aggregate, { date: DATE });
  expect(legacy).not.toContain('Reference:');
  expect(legacy).not.toContain('undefined');
});

test('regenerating the benchmark section repairs a one-character edit', () => {
  const stored = JSON.stringify({ ...merged(fullReport()), run_date: DATE });
  const section = renderLargeSection(JSON.parse(stored));
  const readme = shell(section);
  assertFreshLargeSet(readme, stored);
  expect(updateReadme(readme.replace('## Benchmarks', '## Benchmark'), section)).toBe(readme);
});

test.each(['Recalc time (avg, public set)', 'Recalc time (avg) (public set)'])(
  'the README carries forward %s and the public recalculation accuracy and note verbatim',
  (label) => {
    const accuracy = `  ${row('Recalc accuracy (public set)', '98.00%', '81.00%')}  `;
    const timing = row(label, '60 ms', '400 ms');
    const reference = 'Recalc accuracy and time are from the public set (4 workbooks) at <a href="https://github.com/openooxml/betteroffice/commit/bbbbbbbb">bbbbbbbb</a>.';
    const previous = renderLargeSection(merged(report()), { date: DATE });
    const readme = shell(previous.replace(/(### XLSX[\s\S]+?)(<tr><td>Parse success)/, `$1${accuracy}\n${timing}\n$2`)
      .replace('\n\n</details>', `\n\n${reference}\n\n</details>`));
    const section = renderLargeSection(merged(later()), { date: DATE, readme });
    expect(section).toContain(`${accuracy}\n${timing}\n${row('Parse success', '—', '—')}`);
    expect(section).toContain(`</table>\n\n${reference}\n\n</details>`);
    expect(section).toContain('XLSX Recalc accuracy (public set) 98.00% vs 81.00%');
    expect(section).toContain(`XLSX ${label} 60 ms vs 400 ms`);
    for (const source of ['', shell(previous)])
      expect(renderLargeSection(merged(later()), { date: DATE, readme: source })).not.toContain('Recalc');
  },
);

test('the README carries forward commit-qualified recalculation rows verbatim when there is no summary', () => {
  const source = 'abcd1234'.repeat(5);
  const qualifier = ` (at <a href="https://github.com/openooxml/betteroffice/commit/${source}">abcd1234</a>)`;
  const accuracy = `  ${row(`Recalc accuracy${qualifier}`, '98.00%', '81.00%')}  `;
  const timing = `  ${row(`Recalc time (avg)${qualifier}`, '60 ms', '400 ms')}  `;
  const previous = renderLargeSection(merged(report()), { date: DATE });
  const readme = shell(previous.replace(/(### XLSX[\s\S]+?)(<tr><td>Parse success)/, `$1${accuracy}\n${timing}\n$2`));
  const section = renderLargeSection(merged(later()), { date: DATE, readme });
  const alt = section.match(/ alt="([^"]*)" width="100%">/)?.[1];
  expect(section).toContain(`${accuracy}\n${timing}\n${row('Parse success', '—', '—')}`);
  expect(alt).toContain('XLSX Recalc accuracy (at abcd1234) 98.00% vs 81.00%');
  expect(alt).toContain('XLSX Recalc time (avg) (at abcd1234) 60 ms vs 400 ms');
  expect(alt).not.toContain('<');
});

test('the README shows unqualified XLSX recalculation rows from the aggregate and omits the public note and published release', () => {
  const aggregate = merged(fullReport());
  delete aggregate.formats.xlsx.recalc_missing_reference;
  aggregate.formats.xlsx.published_version = '9.8.7';
  aggregate.formats.xlsx.fidelity.published.ssim = 0.1234;
  const previous = renderLargeSection(merged(report()), { date: DATE });
  const readme = shell(previous.replace(/(### XLSX[\s\S]+?)(<tr><td>Parse success)/,
    `$1${row('Recalc accuracy (public set)', '99.60%', '85.87%')}\n${row('Recalc time (avg, public set)', '64 ms', '405 ms')}\n$2`)
    .replace('\n\n</details>', '\n\nRecalc accuracy and time are from the public set (208 workbooks) at 3a49caad.\n\n</details>'));
  const section = renderLargeSection(aggregate, { date: DATE, readme });
  expect(section).toContain(row('Recalc accuracy', '100.00%', '87.50%'));
  expect(section).toContain(row('Recalc time (avg)', '100 ms', '410 ms'));
  expect(section).toContain('XLSX Recalc accuracy 100.00% vs 87.50%');
  expect(section).toContain('XLSX Recalc time (avg) 100 ms vs 410 ms');
  for (const absent of ['(public set)', ', public set)', 'Recalc accuracy and time are from', 'Recalc rows:', '3a49caad', '99.60%', '405 ms', '9.8.7', '0.1234', '120 ms', 'npmjs.com', 'Corpus:', 'Reference:', 'Times:', ' fonts:'])
    expect(section.includes(absent) && absent).toBe(false);
  for (const heading of section.matchAll(/<tr><th.*<\/tr>/g))
    expect(heading[0].match(/<th width="230"/g)).toHaveLength(2);
});

test.each([
  ['run commit', commit, '', ''],
  ['earlier commit', 'abcd1234'.repeat(5),
    ` (at <a href="https://github.com/openooxml/betteroffice/commit/${'abcd1234'.repeat(5)}">abcd1234</a>)`,
    ' (at abcd1234)'],
])('the README uses recalculation summary times measured at the %s when there is no XLSX timing report', (_, source_commit, qualifier, plain) => {
  const aggregate = { ...merged(xlsxReport()), run_date: DATE };
  const { recalc, timing } = aggregate.formats.xlsx;
  expect(timing).toBeUndefined();
  Object.assign(recalc, { source_commit });
  recalc.commit.mean_ms = 100;
  recalc.libreoffice.mean_ms = 410;
  const section = renderLargeSection(aggregate);
  const alt = section.match(/ alt="([^"]*)" width="100%">/)?.[1];
  expect(section.match(/BetterOffice \(<a href="[^"]+">aaaaaaaa<\/a>\)/g)).toHaveLength(3);
  const accuracy = row(`Recalc accuracy${qualifier}`, '100.00%', '87.50%');
  const time = row(`Recalc time (avg)${qualifier}`, '100 ms', '410 ms');
  expect(section).toContain(`${accuracy}\n${time}`);
  expect(alt).toContain(`XLSX Recalc accuracy${plain} 100.00% vs 87.50%`);
  expect(alt).toContain(`XLSX Recalc time (avg)${plain} 100 ms vs 410 ms`);
});

const committedLargeSet = async () => JSON.parse(await readFile(new URL('large-set.json', import.meta.url), 'utf8'));

function expectRecalcTimeRejected(aggregate: unknown, field = '') {
  expect(() => renderLargeSection(aggregate)).toThrow(`Invalid large-set.json.formats.xlsx.recalc.time${field}`);
  expect(parseLargeSet(aggregate)).toBeNull();
}

function expectRecalcTimeAccepted(aggregate: unknown) {
  expect(() => renderLargeSection(aggregate)).not.toThrow();
  expect(parseLargeSet(aggregate)).not.toBeNull();
}

test('the recalculation timing summary rejects workbook details', async () => {
  const aggregate = await committedLargeSet();
  aggregate.formats.xlsx.recalc.time.channels.commit.samples = [{ id: 'synthetic-1' }];
  expectRecalcTimeRejected(aggregate, '.channels.commit: unexpected field');
});

test('the recalculation timing seed must be a plain name', async () => {
  const aggregate = await committedLargeSet();
  const { run_date: date, ...undated } = aggregate;
  const { time } = aggregate.formats.xlsx.recalc;
  for (const seed of ['a', `1${'-'.repeat(63)}`]) {
    time.seed = seed;
    expectRecalcTimeAccepted(aggregate);
  }
  for (const seed of ['private/workbook.xlsx', 'seed\nprivate', 'seed\n', 'Seed', '-seed', 'a'.repeat(65)]) {
    time.seed = seed;
    expectRecalcTimeRejected(aggregate, '.seed');
    expect(() => renderLargeSection(undated, { date })).toThrow('Invalid large-set.json.formats.xlsx.recalc.time.seed');
  }
});

test.each(['commit', 'libreoffice', 'published'])('recalculation timing bounds the %s round means', async (engine) => {
  const aggregate = await committedLargeSet();
  const { time } = aggregate.formats.xlsx.recalc;
  const side = time.channels[engine] ??= { failures: 0 };
  side.round_means_ms = Array(time.rounds).fill(1);
  expectRecalcTimeAccepted(aggregate);
  side.round_means_ms.push(1);
  const field = `.channels.${engine}.round_means_ms`;
  expectRecalcTimeRejected(aggregate, field);

  delete time.rounds;
  side.round_means_ms = Array(10).fill(1);
  expectRecalcTimeAccepted(aggregate);
  side.round_means_ms.push(1);
  expectRecalcTimeRejected(aggregate, field);
});

test('an empty recalculation timing summary is rejected', async () => {
  const aggregate = await committedLargeSet();
  aggregate.formats.xlsx.recalc.time = {};
  expectRecalcTimeRejected(aggregate);
});

test('a published recalculation timing channel requires the same fields as the other channels', async () => {
  const aggregate = await committedLargeSet();
  const { channels } = aggregate.formats.xlsx.recalc.time;
  channels.published = { ...channels.commit };
  expectRecalcTimeAccepted(aggregate);
  delete channels.published.failures;
  expectRecalcTimeRejected(aggregate, '.channels.published.failures');
});

test('a recalculation timing ratio can be null when there are no common timings', async () => {
  const aggregate = await committedLargeSet();
  const { time } = aggregate.formats.xlsx.recalc;
  time.common = 0;
  time.ratio_to_libreoffice = null;
  expectRecalcTimeAccepted(aggregate);
});

test('the large set summary rejects document rows, file names, sample IDs and paths', () => {
  const cases = [
    { samples: [{ id: 'synthetic-1' }] },
    { failures: [{ area: 'render', count: 1, file: 'synthetic.docx' }] },
    { failures: [{ area: 'render', count: 1, stage: 'synthetic-1' }] },
    { reference_versions: ['references/synthetic.docx'] },
    { reference_versions: ['12345'] },
    { timing: { channels: { commit: { details: [{ id: 'synthetic-1' }] } } } },
  ];
  for (const fields of cases) {
    const aggregate = { ...merged(fullReport()), run_date: DATE };
    Object.assign(aggregate.formats.docx, fields);
    expect(() => renderLargeSection(aggregate)).toThrow('Invalid large-set.json.formats.docx');
  }
});

test('the large set summary accepts any non-empty recalculation method and match rule', () => {
  const aggregate = { ...merged(xlsxReport()), run_date: DATE };
  const section = renderLargeSection(aggregate);
  const { recalc } = aggregate.formats.xlsx;
  Object.assign(recalc, { method: 'xlsx-uncached-recalculation-v1', match_rule: 'absolute and relative numeric tolerances' });
  expect(renderLargeSection(aggregate)).toBe(section);
  for (const field of ['method', 'match_rule']) {
    const original = recalc[field];
    for (const invalid of ['', 1]) {
      recalc[field] = invalid;
      expect(() => renderLargeSection(aggregate)).toThrow(`Invalid large-set.json.formats.xlsx.recalc.${field}`);
    }
    recalc[field] = original;
  }
});

test('the large set writer saves the commit and run attempt in a reproducible summary', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-summary-'));
  try {
    const path = join(dir, 'README.md');
    const runUrl = 'https://github.com/openooxml/betteroffice/actions/runs/123';
    await writeFile(path, shell(renderSection(report())));
    const input = fullReport();
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify({ ...merged(input), run_url: RUN }));
    const numbered = compactNumbered(numberReport({ ...input, timing_benchmark: undefined }, 'synthetic-key', { runUrl, runAttempt: '2' }));
    expect(numbered.schema).toBe(2);
    const numberedText = JSON.stringify(numbered);
    await writeFile(join(dir, 'large-set-numbered.json'), numberedText);
    ok(cli(['--as', 'large', 'aggregate.json', '--run-url', runUrl, '--run-attempt', '2', '--date', DATE, 'README.md'], dir, true, {
      QUALITY_LARGE_SET_SUMMARY: 'large-set.json',
      QUALITY_LARGE_SET_NUMBERED: 'large-set-numbered.json',
    }));
    const readme = await readFile(path, 'utf8');
    const stored = await readFile(join(dir, 'large-set.json'), 'utf8');
    assertFreshLargeSet(readme, stored);
    const aggregate = JSON.parse(stored);
    expect(aggregate.run_date).toBe(DATE);
    expect(aggregate.run_url).toBe(runUrl);
    expect(aggregate.run_attempt).toBe('2');
    expect(aggregate.commit).toBe(commit);
    expect(stored).toBe(`${JSON.stringify(aggregate, null, 2)}\n`);
    for (const object of [aggregate, aggregate.formats.docx, aggregate.formats.docx.timing.channels]) {
      const keys = Object.keys(object);
      expect(keys).toEqual([...keys].sort());
    }
    expect(readme).toContain(`\n${largeIntro('1 DOCX, 2 XLSX and 0 PPTX', runUrl)}\n`);
    expect(aggregate.formats.xlsx.recalc.published).toBeDefined();
    expect(await readFile(join(dir, 'large-set-numbered.json'), 'utf8')).toBe(numberedText);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('the numbered writer validates both schemas', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-numbered-'));
  try {
    const report = fullReport();
    report.samples.find((sample: any) => sample.id === 'w1').comparisons[1].penalized_ssim = 0.9;
    const run = { runUrl: RUN, runAttempt: '2' };
    const aggregate = { ...merged(report), run_url: run.runUrl, run_attempt: run.runAttempt };
    const aggregateText = JSON.stringify(aggregate);
    const readme = shell(renderSection(report));
    const aggregatePath = join(dir, 'large-set.json');
    const readmePath = join(dir, 'README.md');
    const numberedPath = join(dir, 'large-set-numbered.json');
    await writeFile(aggregatePath, aggregateText);
    await writeFile(readmePath, readme);
    const compact = compactNumbered(numberReport({ ...report, timing_benchmark: undefined }, 'synthetic-key', run));
    const check = () => cli(['--as', 'numbered', 'large-set.json', 'large-set-numbered.json'], dir, true);
    await writeFile(numberedPath, JSON.stringify(compact));
    ok(check());
    const formats = Object.fromEntries(Object.entries(compact.formats).map(([format, columns]) => {
      const { similarity, pages, reference_pages, timing_ms, status } = columns;
      return [format, { similarity, pages, reference_pages, timing_ms, status }];
    }));
    const schemaOne = { ...compact, schema: 1, formats };
    await writeFile(numberedPath, JSON.stringify(schemaOne));
    ok(check());
    await writeFile(numberedPath, JSON.stringify({ ...compact, formats }));
    refused(check(), 'Invalid large-set-numbered.json');

    expect(await readFile(aggregatePath, 'utf8')).toBe(aggregateText);
    expect(await readFile(readmePath, 'utf8')).toBe(readme);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('the numbered writer checks the committed columns when run from another directory', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-numbered-cwd-'));
  try {
    const stored = parseCompactNumbered(await readFile(new URL('./large-set-numbered.json', import.meta.url), 'utf8'));
    const formats = Object.fromEntries(Object.entries(stored.formats).map(([format, columns]) => {
      const empty = () => columns.status.map(() => null);
      return [format, { ...columns, libreoffice_similarity: empty(), libreoffice_pages: empty(),
        libreoffice_status: empty(), libreoffice_timing_ms: empty() }] as const;
    }));
    const compact = { schema: 2, commit: stored.commit, run_url: stored.run_url, formats };
    const aggregate = { commit: compact.commit, run_url: compact.run_url, formats: Object.fromEntries(
      Object.entries(formats).map(([format, { status }]) => [format, {
        samples: status.length, fidelity: { commit: { scored: status.filter((value) => value === 'scored').length } },
      }]),
    ) };
    const aggregatePath = join(dir, 'large-set.json');
    const numberedPath = join(dir, 'large-set-numbered.json');
    const check = () => cli(['--as', 'numbered', 'large-set.json', 'large-set-numbered.json'], dir, true);
    await writeFile(aggregatePath, JSON.stringify(aggregate));
    await writeFile(numberedPath, JSON.stringify(compact));
    ok(check());

    const pages = formats.docx.reference_pages;
    pages[0] = (pages[0] ?? 0) + 1;
    await writeFile(numberedPath, JSON.stringify(compact));
    refused(check(), 'would change docx.reference_pages for the same run');

    const run_url = `${compact.run_url}0`;
    await writeFile(aggregatePath, JSON.stringify({ ...aggregate, run_url }));
    await writeFile(numberedPath, JSON.stringify({ ...compact, run_url }));
    ok(check());
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('the large set CLI refuses either output path on its own before writing', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-summary-'));
  try {
    const readme = shell(renderSection(report()));
    await writeFile(join(dir, 'README.md'), readme);
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(merged(fullReport())));
    await writeFile(join(dir, 'large-set.json'), 'old aggregate');
    await writeFile(join(dir, 'large-set-numbered.json'), 'old numbered data');
    for (const [summary, numbered] of [['large-set.json', ''], ['', 'large-set-numbered.json']]) {
      refused(cli(['--as', 'large', 'aggregate.json', '--date', DATE, 'README.md'], dir, true, {
        QUALITY_LARGE_SET_SUMMARY: summary, QUALITY_LARGE_SET_NUMBERED: numbered,
      }), 'QUALITY_LARGE_SET_SUMMARY and QUALITY_LARGE_SET_NUMBERED must be set together');
      expect(await readFile(join(dir, 'README.md'), 'utf8')).toBe(readme);
      expect(await readFile(join(dir, 'large-set.json'), 'utf8')).toBe('old aggregate');
      expect(await readFile(join(dir, 'large-set-numbered.json'), 'utf8')).toBe('old numbered data');
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test.each(['carried', 'replaced'])('the committed recalculation summary is %s in the README and saved aggregate', async (mode) => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-carry-recalc-'));
  try {
    const readme = await readFile(new URL('../../README.md', import.meta.url), 'utf8');
    const committed = await readFile(new URL('large-set.json', import.meta.url), 'utf8');
    const checkedOut = join(dir, 'scripts', 'office-quality');
    await mkdir(checkedOut, { recursive: true });
    await writeFile(join(checkedOut, 'large-set.json'), committed);
    await writeFile(join(dir, 'README.md'), readme);
    const date = '2026-12-08';
    const replace = mode === 'replaced';
    const input = replace ? xlsxReport() : later();
    const run = { runUrl: RUN, runAttempt: '1' };
    const aggregate = { ...merged(input), run_url: run.runUrl, run_attempt: run.runAttempt };
    const oldRecalc = JSON.parse(committed).formats.xlsx.recalc;
    if (replace) Object.assign(aggregate.formats.xlsx.recalc, { measured: date, source_commit: aggregate.commit });
    else expect(aggregate.formats.xlsx.recalc).toBeUndefined();
    const expected = replace ? aggregate.formats.xlsx.recalc : oldRecalc;
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(aggregate));
    const numbered = compactNumbered(numberReport(input, 'synthetic-key', run));
    await writeFile(join(dir, 'large-set-numbered.json'), JSON.stringify(numbered));

    ok(cli(['--as', 'large', 'aggregate.json', '--date', date, 'README.md'], dir, true, {
      QUALITY_LARGE_SET_SUMMARY: 'large-set.json',
      QUALITY_LARGE_SET_NUMBERED: 'large-set-numbered.json',
    }));

    const updated = await readFile(join(dir, 'README.md'), 'utf8');
    const saved = JSON.parse(await readFile(join(dir, 'large-set.json'), 'utf8'));
    expect(saved.commit).toBe(aggregate.commit);
    expect(saved.run_date).toBe(date);
    expect(saved.formats.xlsx.recalc).toEqual(expected);
    expect(saved.formats.xlsx.recalc.source_commit).toBe(replace ? aggregate.commit : oldRecalc.source_commit);
    expect(saved.formats.xlsx.recalc.measured).toBe(replace ? date : oldRecalc.measured);
    const accuracy = ({ correct, total }: { correct: number; total: number }) =>
      total ? `${(100 * correct / total).toFixed(2)}%` : '—';
    const [betterOffice, libreOffice] = replace ? ['100.00%', '87.50%'] : [accuracy(oldRecalc.commit), accuracy(oldRecalc.libreoffice)];
    const source = oldRecalc.source_commit;
    const short = source.slice(0, 8);
    const qualifier = replace ? '' : ` (at <a href="https://github.com/openooxml/betteroffice/commit/${source}">${short}</a>)`;
    const plain = replace ? '' : ` (at ${short})`;
    expect(updated).toContain(row(`Recalc accuracy${qualifier}`, betterOffice, libreOffice));
    expect(updated).toContain(`XLSX Recalc accuracy${plain} ${betterOffice} vs ${libreOffice}`);
    expect(updated.includes('Recalc time')).toBe([expected.commit, expected.libreoffice].some(({ mean_ms }) => mean_ms != null));
    expect(updated).not.toContain('Recalc accuracy (public set)');
    expect(updateReadme(updated, renderLargeSection(saved))).toBe(updated);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('the generated README intro is one italic paragraph with or without a run URL', () => {
  const aggregate = { ...merged(fullReport()), run_date: DATE };
  for (const runUrl of [undefined, RUN]) {
    const section = renderLargeSection(runUrl === undefined ? aggregate : { ...aggregate, run_url: runUrl });
    expect(section.split('\n\n').filter((paragraph) => paragraph.includes(GENERATED_BY) || paragraph.includes(SITE_INTRO)))
      .toEqual([largeIntro('1 DOCX, 2 XLSX and 0 PPTX', runUrl)]);
  }
  for (const section of [renderSection(report()), renderSection(report(), { privateCorpus: true, date: DATE })])
    expect(section.split('\n').filter((line) => line === SITE_INTRO)).toEqual([SITE_INTRO]);
});

test('the generated README intro uses the fidelity table totals as plain digits', () => {
  const aggregate = schemaOneAggregate();
  aggregate.formats.docx.fidelity.commit.total = 1200;
  aggregate.formats.docx.fidelity.libreoffice.total = 1200;
  const section = renderLargeSection(aggregate, { date: DATE });
  expect(section).toContain(`\n\n${largeIntro('1200 DOCX, 6 XLSX and 4 PPTX')}\n\n`);
  expect(section).toContain(row('Scored/total', '5/1200', '5/1200'));
});

test('the README refuses an aggregate with a missing format', () => {
  const aggregate = merged(report());
  delete aggregate.formats.xlsx;
  expect(() => renderLargeSection(aggregate, { date: DATE })).toThrow('schema version 1');
});

test('the stored large set run attempt and commit accept only digits and a full SHA', () => {
  const aggregate = { ...merged(fullReport()), run_date: DATE, run_url: RUN };
  for (const run_attempt of [2, '', '2 or 3', '2\n', '2/3'])
    expect(() => renderLargeSection({ ...aggregate, run_attempt })).toThrow('Invalid large-set.json.run_attempt');
  for (const commit of ['a'.repeat(39), 'g'.repeat(40), 'a'.repeat(40) + '\n'])
    expect(() => renderLargeSection({ ...aggregate, commit })).toThrow('Invalid large-set.json.commit');
});

test('the large set summary writer rejects timing and missing reference overrides', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-summary-'));
  try {
    const path = join(dir, 'README.md');
    const readme = shell(renderSection(report()));
    await writeFile(path, readme);
    const input = fullReport();
    const run = { runUrl: RUN, runAttempt: '1' };
    const aggregate = { ...merged(input), run_url: run.runUrl, run_attempt: run.runAttempt };
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(aggregate));
    const numbered = compactNumbered(numberReport({ ...input, timing_benchmark: undefined }, 'synthetic-key', run));
    await writeFile(join(dir, 'large-set-numbered.json'), JSON.stringify(numbered));
    for (const flag of ['--timing-sample-size=200', '--missing-reference=1']) {
      refused(cli(['--as', 'large', 'aggregate.json', '--date', DATE, flag, 'README.md'], dir, true, {
        QUALITY_LARGE_SET_SUMMARY: 'large-set.json',
        QUALITY_LARGE_SET_NUMBERED: 'large-set-numbered.json',
      }), `${flag.split('=')[0]} cannot be used with QUALITY_LARGE_SET_SUMMARY`);
    }
    expect(await readFile(path, 'utf8')).toBe(readme);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('the same report provides the release arm for the private summary and two engine columns for the README', () => {
  const input = fullReport();
  const summary = renderSection(input, { privateCorpus: true, date: DATE });
  const aggregate = written(input);
  const section = renderLargeSection(aggregate, { date: DATE });
  expect(aggregate.formats.xlsx.fidelity.published.ssim).toBe(0.915);
  for (const text of ['Corpus: 1,776 DOCX documents', '1 further workbook has no Excel calculation reference', 'up to 200 documents', '1 of them with notes', '<td align="right">0.9150</td>'])
    expect(summary).toContain(text);
  expect(section).toContain(row('SSIM', '0.9500', aggregate.formats.xlsx.fidelity.libreoffice.ssim.toFixed(4)));
  expect(section).not.toContain('0.9150');
  expect(() => renderLargeSection(aggregate, { date: '17.11.2026' })).toThrow('Invalid date');
});

test('schema-1 aggregates can omit timing sample size and recalculation reference coverage', () => {
  const aggregate = written(fullReport());
  const section = renderLargeSection(aggregate, { date: DATE });
  delete aggregate.formats.docx.timing.sample_size;
  delete aggregate.formats.xlsx.recalc_missing_reference;
  expect(renderLargeSection(aggregate, { date: DATE })).toBe(section);
  expect(() => renderLargeSection({ ...aggregate, schema_version: 2 }, { date: DATE })).toThrow('schema version 1');
});

test('--as large renders the block from the run artifact aggregate.json and refuses a report.json', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-aggregate-'));
  try {
    const visual = renderSection(report());
    const stored = fullReport();
    const path = join(dir, 'README.md');
    await writeFile(path, shell(visual));
    await writeFile(join(dir, 'report.json'), JSON.stringify({ ...stored, run_kind: 'private' }));
    await writeFile(join(dir, 'aggregate.json'), `${JSON.stringify(aggregateReport(stored), null, 2)}\n`);
    for (const privateRun of [false, true])
      refused(cli(['--as', 'large', '--date', DATE, 'report.json', 'README.md'], dir, privateRun), 'only from an aggregate.json');
    expect(await readFile(path, 'utf8')).toBe(shell(visual));
    expect(cli(['--as', 'large', '--date', DATE, 'aggregate.json', 'README.md'], dir, false).status).toBe(0);
    expect(await readFile(path, 'utf8')).toBe(shell(renderLargeSection(written(stored), { date: DATE })));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('--as large takes the timing sample size and missing reference count as arguments for an aggregate.json without them', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-old-aggregate-'));
  try {
    const visual = renderSection(report());
    const stored = fullReport();
    const expected = shell(renderLargeSection(written(stored), { date: DATE }));
    const old = written(stored);
    for (const format of ['docx', 'xlsx']) delete old.formats[format].timing.sample_size;
    delete old.formats.xlsx.recalc_missing_reference;
    await writeFile(join(dir, 'old.json'), `${JSON.stringify(old, null, 2)}\n`);
    await writeFile(join(dir, 'new.json'), `${JSON.stringify(aggregateReport(stored), null, 2)}\n`);
    const path = join(dir, 'README.md');
    const run = (args: string[]) => cli(['--as', 'large', '--date', DATE, ...args, 'README.md'], dir, false);

    await writeFile(path, shell(visual));
    ok(run(['old.json']));
    expect(await readFile(path, 'utf8')).toBe(expected);
    expect(run(['--timing-sample-size', '200', '--missing-reference', '1', 'old.json']).status).toBe(0);
    expect(await readFile(path, 'utf8')).toBe(expected);

    for (const args of [['--timing-sample-size', '199'], ['--missing-reference', '2']]) {
      await writeFile(path, shell(visual));
      refused(run([...args, 'new.json']), args[0]);
      expect(await readFile(path, 'utf8')).toBe(shell(visual));
    }
    for (const args of [['--timing-sample-size', '200'], ['--missing-reference', '1'], ['--timing-sample-size', '200', '--missing-reference', '1']]) {
      await writeFile(path, shell(visual));
      expect(run([...args, 'new.json']).status).toBe(0);
      expect(await readFile(path, 'utf8')).toBe(expected);
    }

    await writeFile(path, shell(visual));
    for (const value of ['-1', '1.5', 'abc', '', '1e2', ' 1'])
      for (const [name, other] of [['--timing-sample-size', ['--missing-reference=1']], ['--missing-reference', ['--timing-sample-size=200']]] as const)
        refused(run([`${name}=${value}`, ...other, 'old.json']), name);
    expect(await readFile(path, 'utf8')).toBe(shell(visual));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('the CLI adds a run link when given a run URL and writes the same bytes on retry', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-run-link-'));
  try {
    const aggregate = merged(report());
    const date = '2026-01-02';
    const section = renderLargeSection(aggregate, { date });
    const corpus = '1 DOCX, 0 XLSX and 0 PPTX';
    const expected = shell(section.replace(largeIntro(corpus), largeIntro(corpus, RUN)));
    const path = join(dir, 'README.md');
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(aggregate));
    await writeFile(path, shell(renderSection(report())));
    const args = ['--as', 'large', 'aggregate.json', 'README.md'];
    ok(cli([...args, '--date', date], dir, true));
    expect(await readFile(path, 'utf8')).toBe(shell(section));
    for (let attempt = 0; attempt < 2; attempt++) {
      ok(cli([...args, '--date', date, '--run-url', RUN], dir, true));
      expect(await readFile(path, 'utf8')).toBe(expected);
    }
    refused(cli([...args, '--date', '2026-1-2', '--run-url', RUN], dir, true), 'Invalid date');
    expect(await readFile(path, 'utf8')).toBe(expected);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('--as large links the GitHub Actions run and refuses invalid run URLs', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-repair-link-'));
  try {
    const visual = renderSection(report());
    const stored = fullReport();
    const expected = shell(renderLargeSection(written(stored), { date: DATE, runUrl: RUN }));
    await writeFile(join(dir, 'aggregate.json'), `${JSON.stringify(aggregateReport(stored), null, 2)}\n`);
    const path = join(dir, 'README.md');
    await writeFile(path, shell(visual));
    expect(cli(['--as', 'large', '--date', DATE, '--run-url', RUN, 'aggregate.json', 'README.md'], dir, false).status).toBe(0);
    expect(await readFile(path, 'utf8')).toBe(expected);
    await writeFile(path, shell(visual));
    for (const url of [
      '',
      'http://github.com/openooxml/betteroffice/actions/runs/44216627357',
      'https://github.com/openooxml/betteroffice/actions/runs/',
      'https://github.com/openooxml/betteroffice/actions/runs/44216627357/job/1',
      `${RUN}/attempts/2`,
      'https://github.com/openooxml/betteroffice/actions/runs/abc',
      'https://github.com/openooxml/betteroffice/pull/1',
      'https://github.com.example.com/openooxml/betteroffice/actions/runs/1',
      'https://example.com/openooxml/betteroffice/actions/runs/1',
      'https://github.com/openooxml/betteroffice/actions/runs/1"><img src=x>',
      ` ${RUN}`,
      `${RUN}\n`,
    ])
      refused(cli(['--as', 'large', '--date', DATE, `--run-url=${url}`, 'aggregate.json', 'README.md'], dir, false), '--run-url must be');
    expect(await readFile(path, 'utf8')).toBe(shell(visual));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('updateReadme refuses a section that carries markers other than its own outer pair', () => {
  const visual = renderSection(report());
  const large = renderSection(report(), { privateCorpus: true, date: DATE });
  const readme = shell(`${visual}\n\n${large}`);
  for (const section of [
    `${LARGE_BEGIN}\n${visual}\n${LARGE_END}`,
    large.replace('<details>', `${LARGE_END}\n\n${LARGE_BEGIN}\n<details>`),
    visual.replace('<details>', `${LARGE_BEGIN}\nOther block.\n${LARGE_END}\n\n<details>`),
    visual.replace('<details>', `${VISUAL_END}\n\n${VISUAL_BEGIN}\n<details>`),
    `${VISUAL_BEGIN}\n${large}\n${VISUAL_END}`,
  ])
    expect(() => updateReadme(readme, section)).toThrow('Invalid generated section');
});

test('the private writer refuses a README without its visual fidelity markers', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-unmarked-'));
  try {
    const readme = shell(renderSection(report(), { privateCorpus: true, date: DATE }));
    const path = join(dir, 'README.md');
    await writeFile(path, readme);
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(merged(report())));
    refused(cli(['--as', 'large', '--date', DATE, 'aggregate.json', 'README.md'], dir, true), 'README has no generated block');
    expect(await readFile(path, 'utf8')).toBe(readme);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

const STORED_PATH = '/private/acme.bin';
const assign = (target: any, path: string, value: unknown) => {
  const keys = path.split('.');
  keys.slice(0, -1).reduce((node, key) => node[key], target)[keys.at(-1)!] = value;
};
const refusesNaming = (render: () => unknown, field: string, value: unknown) => {
  let message = '';
  try {
    render();
  } catch (error) {
    message = String((error as Error)?.message ?? error);
  }
  expect({ field, named: message.includes(field), leaked: typeof value === 'string' && message.includes(value) })
    .toEqual({ field, named: true, leaked: false });
};

test('the large set renderers refuse a stored count, round or font label that is not valid, naming the field and not the value', async () => {
  const { renderLargeSection } = (await import('./readme.mjs')) as any;
  const fields: [string, string, unknown][] = [
    ['docx', 'samples', STORED_PATH],
    ['docx', 'fidelity.published.scored', STORED_PATH],
    ['docx', 'fidelity.published.scored', -1],
    ['docx', 'fidelity.published.total', STORED_PATH],
    ['docx', 'fidelity.commit.exact_pages', STORED_PATH],
    ['docx', 'fidelity.commit.paged', STORED_PATH],
    ['docx', 'fidelity.commit.page_error', STORED_PATH],
    ['docx', 'timing.rounds', STORED_PATH],
    ['docx', 'timing.rounds', 2.5],
    ['docx', 'timing.sample', STORED_PATH],
    ['docx', 'timing.timed_by_every_engine', STORED_PATH],
    ['docx', 'timing.notes_not_converged', STORED_PATH],
    ['docx', 'timing.channels.commit.successful', STORED_PATH],
    ['docx', 'timing.channels.commit.mean_ms', STORED_PATH],
    ['xlsx', 'timing.rounds', STORED_PATH],
    ['xlsx', 'recalc.source_commit', STORED_PATH],
    ['xlsx', 'recalc.commit.workbooks', STORED_PATH],
    ['xlsx', 'recalc.commit.correct', STORED_PATH],
    ['xlsx', 'recalc.commit.total', STORED_PATH],
    ['xlsx', 'recalc.commit.fully_matching', STORED_PATH],
    ['xlsx', 'roundtrip.commit.parsed', STORED_PATH],
    ['xlsx', 'roundtrip.commit.total', STORED_PATH],
  ];
  for (const [format, path, value] of fields) {
    const aggregate = written(fullReport());
    assign(aggregate, `formats.${format}.${path}`, value);
    refusesNaming(() => renderLargeSection(aggregate, { date: DATE }), `${format} ${path}`, value);
  }
  for (const label of [`${STORED_PATH} (workspace)`, `@betteroffice/fonts@0.5.0 (${STORED_PATH})`, `@betteroffice/fonts@0.4.2 and ${STORED_PATH} (local release copy)`]) {
    const aggregate = written(fontsReport());
    aggregate.formats.docx.fonts.published.sources = [label];
    refusesNaming(() => renderLargeSection(aggregate, { date: DATE }), 'docx fonts.published.sources', STORED_PATH);
  }
  for (const path of ['rounds', 'sample_size', 'summary.total', 'summary.common', 'summary.channels.commit.successful', 'summary.channels.commit.mean_ms']) {
    const input = fullReport();
    assign(input.timing_benchmark.docx, path, STORED_PATH);
    refusesNaming(() => renderSection(input, { privateCorpus: true, date: DATE }), `timing_benchmark.docx.${path}`, STORED_PATH);
  }
  for (const key of ['package', 'cjk', 'copy']) {
    const input: any = fontsReport();
    input.samples[0].comparisons[0].fonts[key] = STORED_PATH;
    refusesNaming(() => renderSection(input, { privateCorpus: true, date: DATE }), `fonts.${key}`, STORED_PATH);
  }
});

test('--as public is refused for a report or an aggregate in either run kind, and the README is unchanged', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-no-public-positional-'));
  try {
    const visual = renderSection(report());
    const path = join(dir, 'README.md');
    await writeFile(path, shell(visual));
    await writeFile(join(dir, 'report.json'), JSON.stringify(later()));
    await writeFile(join(dir, 'tagged.json'), JSON.stringify({ ...later(), run_kind: 'public' }));
    await writeFile(join(dir, 'aggregate.json'), `${JSON.stringify({ ...written(later()), run_kind: 'public' }, null, 2)}\n`);
    for (const privateRun of [false, true])
      for (const file of ['report.json', 'tagged.json', 'aggregate.json'])
        refused(cli(['--as', 'public', file, 'README.md'], dir, privateRun), 'usage: readme.mjs');
    expect(await readFile(path, 'utf8')).toBe(shell(visual));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('the positional CLI refuses a call without --as and leaves the README unchanged', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-positional-as-'));
  try {
    const visual = renderSection(report());
    const path = join(dir, 'README.md');
    await writeFile(path, shell(visual));
    await writeFile(join(dir, 'report.json'), JSON.stringify(later()));
    await writeFile(join(dir, 'aggregate.json'), `${JSON.stringify(aggregateReport(fullReport()), null, 2)}\n`);
    for (const privateRun of [false, true])
      for (const args of [['report.json'], ['report.json', 'README.md'], ['--date', DATE, 'aggregate.json', 'README.md']])
        refused(cli(args, dir, privateRun), 'the positional command requires --as large');
    expect(await readFile(path, 'utf8')).toBe(shell(visual));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

const crlf = (text: string) => text.replace(/\r?\n/g, '\r\n');

test('the writer preserves CRLF when removing a legacy block and replacing the visual fidelity block', () => {
  const visual = renderSection(report());
  const legacy = renderSection(report(), { privateCorpus: true, date: DATE });
  const next = renderLargeSection(merged(later()), { date: DATE });
  const updated = updateReadme(crlf(shell(`${visual}\n\n${legacy}`)), next);
  expect(updated).toBe(crlf(shell(next)));
  expect(updateReadme(updated, next)).toBe(updated);
});

test('--timing-sample-size below a format sampled count is refused', async () => {
  const { renderLargeSection } = (await import('./readme.mjs')) as any;
  const aggregate = written(fullReport());
  for (const format of ['docx', 'xlsx']) delete aggregate.formats[format].timing.sample_size;
  expect([aggregate.formats.docx.timing.sample, aggregate.formats.xlsx.timing.sample]).toEqual([2, 2]);
  for (const size of [0, 1])
    expect(() => renderLargeSection(aggregate, { date: DATE, timingSampleSize: size })).toThrow('--timing-sample-size');
  expect(renderLargeSection(aggregate, { date: DATE, timingSampleSize: 200 })).toBe(renderLargeSection(written(fullReport()), { date: DATE }));
});

test('a mean just below zero renders 0.0000 on the report and aggregate paths', () => {
  const input = report();
  for (const comparison of input.samples[0].comparisons) comparison.penalized_ssim = -0.00001;
  expect(renderSection(input)).toContain(row('SSIM', '0.0000', '0.0000'));
  expect(renderLargeSection(written(input), { date: DATE })).toContain(row('SSIM', '0.0000', '—'));
});

test('--run-url refuses dot segments', () => {
  const aggregate = merged(report());
  for (const url of [
    'https://github.com/openooxml/../actions/runs/1',
    'https://github.com/openooxml/./actions/runs/1',
    'https://github.com/../betteroffice/actions/runs/1',
    'https://github.com/./betteroffice/actions/runs/1',
    'https://github.com/openooxml/.../actions/runs/1',
    'https://github.com/openooxml/tmp/../betteroffice/actions/runs/1',
    'https://github.com/openooxml/./betteroffice/actions/runs/1',
  ])
    expect(() => renderLargeSection(aggregate, { date: DATE, runUrl: url })).toThrow('--run-url must be');
});

test('the website reads all three formats from the unified benchmark block', async () => {
  const { parseFidelity } = await import('../../apps/web/lib/fidelity.ts');
  const previous = renderSection(report());
  const section = renderLargeSection(merged(fullReport()), { date: DATE, runUrl: RUN });
  const readme = updateReadme(shell(previous), section);
  const formats = parseFidelity(readme);
  expect(formats.map((format) => format.format)).toEqual(['docx', 'pptx', 'xlsx']);
  expect(formats).toEqual(parseFidelity(section));
  const config = await readFile(join(import.meta.dir, '..', '..', 'apps', 'web', 'next.config.ts'), 'utf8');
  const pattern = config.match(/README\.match\(\/(.+?)\/\)/)![1];
  expect(readme.match(new RegExp(pattern))?.[0]).toBe(section);
});

const messageOf = (render: () => unknown) => {
  try {
    render();
    return '';
  } catch (error) {
    return String((error as Error)?.message ?? error);
  }
};

test('the large set block takes only an aggregate that fits its schema, naming the field and never the value', async () => {
  const renderLargeSection = await largeRenderer();
  const cases: [string, (aggregate: any) => void][] = [
    ['commit', (aggregate) => { aggregate.commit = [aggregate.commit]; }],
    ['formats', (aggregate) => { aggregate.formats[STORED_PATH] = aggregate.formats.docx; }],
    ['docx published_version', (aggregate) => { aggregate.formats.docx.published_version = ['0.1.0']; }],
    ['docx published_version', (aggregate) => { aggregate.formats.docx.published_version = { toString: () => STORED_PATH }; }],
    ['xlsx libreoffice_version', (aggregate) => { aggregate.formats.xlsx.libreoffice_version = [lo]; }],
    ['docx corpus.documents', (aggregate) => { aggregate.formats.docx.corpus.documents = { length: STORED_PATH }; }],
    ['docx corpus.pages', (aggregate) => { aggregate.formats.docx.corpus.pages = STORED_PATH; }],
    ['docx fidelity.published.scored', (aggregate) => { aggregate.formats.docx.fidelity.published.scored = { length: STORED_PATH }; }],
    ['docx fidelity.published.ssim', (aggregate) => { aggregate.formats.docx.fidelity.published.ssim = Infinity; }],
    ['docx timing.channels.commit.mean_ms', (aggregate) => { aggregate.formats.docx.timing.channels.commit.mean_ms = Number.NaN; }],
    ['xlsx recalc_missing_reference', (aggregate) => { aggregate.formats.xlsx.recalc_missing_reference = { length: STORED_PATH }; }],
  ];
  for (const [field, change] of cases) {
    const aggregate = merged(fullReport());
    change(aggregate);
    refusesNaming(() => renderLargeSection(aggregate, { date: DATE }), field, STORED_PATH);
  }
  for (const label of [
    '@betteroffice/fonts@0.5.0+acme-payroll (workspace)',
    '@betteroffice/fonts@0.5.0-acme-payroll (workspace)',
    '@betteroffice/fonts@0.4.2 and @betteroffice/fonts-cjk@0.4.2+acme-payroll (local release copy)',
  ]) {
    const aggregate = merged(fontsReport());
    aggregate.formats.docx.fonts.published.sources = [label];
    refusesNaming(() => renderLargeSection(aggregate, { date: DATE }), 'docx fonts.published.sources', 'acme-payroll');
  }
  expect(renderLargeSection(merged(fontsReport()), { date: DATE })).not.toContain(' fonts:');
});

test('a version that is not a string is refused by name on the report path', () => {
  for (const value of [['0.1.0'], { toString: () => '0.1.0' }]) {
    const input: any = report();
    input.versions.docx = value;
    refusesNaming(() => renderSection(input), 'docx version', STORED_PATH);
  }
});

test('a timing sample size below the documents sampled is refused on the report and the aggregate path alike, naming the field and no number', async () => {
  const renderLargeSection = await largeRenderer();
  const input = fullReport();
  input.timing_benchmark.docx.sample_size = 1;
  const aggregate = merged(fullReport());
  aggregate.formats.docx.timing.sample_size = 1;
  const shown = (text: string, field: string) => ({ field, named: text.includes(field), number: /\d/.test(text) });
  expect([
    shown(messageOf(() => renderSection(input, { privateCorpus: true, date: DATE })), 'timing_benchmark.docx.sample_size'),
    shown(messageOf(() => renderLargeSection(aggregate, { date: DATE })), 'docx timing.sample_size'),
  ]).toEqual([
    { field: 'timing_benchmark.docx.sample_size', named: true, number: false },
    { field: 'docx timing.sample_size', named: true, number: false },
  ]);
});

test('refuses a README whose marker shares its line with other text', async () => {
  const visual = renderSection(report());
  const large = renderSection(report(), { privateCorpus: true, date: DATE });
  const next = renderSection(later());
  const cases: [string, string][] = [
    [shell(`See ${visual}\n\n${large}`), next],
    [shell(`${visual} (generated)\n\n${large}`), next],
    [shell(`${visual}\n\nSee ${large}`), next],
    [shell(`${visual}\n\n${large} end`), next],
    [shell(visual).replace(VISUAL_BEGIN, `${VISUAL_BEGIN}<p>`), next],
  ];
  expect(cases.map(([readme, section]) => messageOf(() => updateReadme(readme, section))))
    .toEqual(cases.map(() => 'Broken generated markers'));
  const dir = await mkdtemp(join(tmpdir(), 'readme-inline-marker-'));
  try {
    const path = join(dir, 'README.md');
    await writeFile(path, cases[0][0]);
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(merged(later())));
    refused(cli(['--as', 'large', '--date', DATE, 'aggregate.json', 'README.md'], dir, true), 'Broken generated markers');
    expect(await readFile(path, 'utf8')).toBe(cases[0][0]);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('refuses a README with a marker twice or an end marker before its begin marker', () => {
  const visual = renderSection(report());
  const large = renderSection(report(), { privateCorpus: true, date: DATE });
  const next = renderSection(later());
  const cases: [string, string][] = [
    [shell(`${visual}\n\n${large}\n\n\`\`\`html\n${VISUAL_BEGIN}\n\`\`\``), next],
    [shell(`${visual}\n\n${large}\n\n${LARGE_END}`), next],
    [shell(`${visual}\n\n${visual}`), next],
    [shell(`${VISUAL_END}\n\nText.\n\n${VISUAL_BEGIN}\n\n${large}`), next],
    [shell(`${visual}\n\n${LARGE_END}\n\nText.\n\n${LARGE_BEGIN}`), next],
  ];
  expect(cases.map(([readme, section]) => messageOf(() => updateReadme(readme, section))))
    .toEqual(cases.map(() => 'Broken generated markers'));
});

const ok = (result: { status: number | null; stderr: string }) =>
  expect({ status: result.status, stderr: result.status ? result.stderr : '' }).toEqual({ status: 0, stderr: '' });
test('a README with invalid UTF-8 is refused and left byte-identical', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-invalid-utf8-'));
  try {
    const valid = shell(renderSection(report()));
    const path = join(dir, 'README.md');
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(merged(fullReport())));
    for (const original of [
      Buffer.concat([Buffer.from(valid), Buffer.from([0x46, 0x6f, 0xff, 0x6f, 0x0a])]),
      Buffer.concat([Buffer.from('# P '), Buffer.from([0xe2, 0x82]), Buffer.from(`\n\n${valid}`)]),
    ]) {
      await writeFile(path, original);
      refused(cli(['--as', 'large', '--date', DATE, 'aggregate.json', 'README.md'], dir, true), 'is not valid UTF-8');
      expect(await readFile(path)).toEqual(original);
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('a write preserves surrounding README bytes across LF and CRLF, including trailing whitespace', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-outside-bytes-'));
  try {
    const path = join(dir, 'README.md');
    const aggregate = merged(fullReport());
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(aggregate));
    const legacy = renderSection(report(), { privateCorpus: true, date: DATE });
    const section = renderLargeSection(aggregate, { date: DATE, runUrl: RUN });
    const before = '\uFEFF# Projekt é 😀\n\n## Packages\n\n';
    const between = '\n\nZwischen ü';
    const after = '\n\n## Evals\n\nEnde ß \t ';
    for (const lines of [(text: string) => text, crlf]) {
      await writeFile(path, lines(`${before}${renderSection(report())}${between}\n\n${legacy}${after}`));
      ok(cli(['--as', 'large', 'aggregate.json', '--date', DATE, '--run-url', RUN, 'README.md'], dir, true));
      expect(await readFile(path)).toEqual(Buffer.from(lines(`${before}${section}${between}${after}`)));
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

const EARLIER = '2026-11-01';

test('end to end: a private run replaces a single benchmark section on its first write', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-e2e-first-private-'));
  try {
    const visual = renderSection(report());
    const aggregate = merged(fullReport());
    const path = join(dir, 'README.md');
    await writeFile(path, shell(visual));
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(aggregate));
    ok(cli(['--as', 'large', '--date', DATE, '--run-url', RUN, 'aggregate.json', 'README.md'], dir, true));
    expect(await readFile(path, 'utf8')).toBe(shell(renderLargeSection(aggregate, { date: DATE, runUrl: RUN })));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

const SCHEMA_ONE_COMMIT = 'd'.repeat(40);

function schemaOneAggregate() {
  const side = (ssim: number, scored: number, total: number, exact_pages: number, paged: number, page_error: number) =>
    ({ ssim, scored, total, exact_pages, paged, page_error });
  const kept = (total: number, parsed: number, preserved: number) => ({ parsed, preserved, total });
  const timed = (sample: number, [published, commit, libreoffice]: number[]) => ({
    method: 'sequential-paired-sample-v1',
    sample,
    timed_by_every_engine: sample,
    rounds: 3,
    processors: 4,
    channels: Object.fromEntries(Object.entries({ published, commit, libreoffice }).map(([channel, mean]) =>
      [channel, { successful: sample, mean_ms: mean, median_ms: mean, round_means_ms: [mean, mean, mean], round_spread: 0.0125 }])),
    ratio_to_libreoffice: { published: { geometric_mean: 0.42, ci95: [0.4, 0.44] }, commit: { geometric_mean: 0.39, ci95: [0.37, 0.41] } },
  });
  return {
    schema_version: 1,
    commit: SCHEMA_ONE_COMMIT,
    source_sha: 'e'.repeat(40),
    formats: {
      docx: {
        samples: 5,
        published_version: '0.1.0',
        libreoffice_version: lo,
        fidelity: { published: side(0.8123, 5, 5, 4, 5, 1), commit: side(0.8345, 5, 5, 5, 5, 0), libreoffice: side(0.7012, 5, 5, 3, 5, 2) },
        corpus: { documents: 5, pages: 9 },
        render_ms: { published: 410, commit: 380, libreoffice: 900 },
        roundtrip: { published: kept(5, 5, 4), commit: kept(5, 5, 5), libreoffice: kept(5, 4, 3) },
        timing: timed(3, [400, 370, 880]),
        failures: [],
      },
      pptx: {
        samples: 4,
        published_version: '0.0.4',
        libreoffice_version: lo,
        fidelity: { published: side(0.7811, 4, 4, 3, 4, 1), commit: side(0.7922, 4, 4, 4, 4, 0), libreoffice: side(0.6633, 3, 4, 2, 3, 3) },
        corpus: { documents: 4, pages: 30 },
        render_ms: { published: 520, commit: 500, libreoffice: 1300 },
        roundtrip: { published: kept(4, 4, 4), commit: kept(4, 4, 4), libreoffice: kept(4, 4, 2) },
        timing: timed(3, [510, 490, 1250]),
        failures: [{ area: 'render', channel: 'libreoffice', stage: 'capture', count: 1 }],
      },
      xlsx: {
        samples: 6,
        published_version: '0.1.0',
        libreoffice_version: lo,
        fidelity: { published: side(0.9012, 6, 6, 6, 6, 0), commit: side(0.9134, 6, 6, 6, 6, 0), libreoffice: side(0.8456, 6, 6, 6, 6, 0) },
        corpus: { documents: 6, pages: 8 },
        recalc: {
          published: { correct: 95, total: 100, workbooks: 4, fully_matching: 3, mean_ms: 60 },
          commit: { correct: 98, total: 100, workbooks: 4, fully_matching: 4, mean_ms: 55 },
          libreoffice: { correct: 90, total: 100, workbooks: 4, fully_matching: 2, mean_ms: 400 },
        },
        roundtrip: { published: kept(6, 6, 5), commit: kept(6, 6, 6), libreoffice: kept(6, 5, 4) },
        timing: timed(2, [64, 58, 405]),
        failures: [],
      },
    },
  };
}

test('the README qualifies carried recalculation accuracy and uses unqualified timing from the current run', () => {
  const aggregate = schemaOneAggregate();
  aggregate.commit = 'b'.repeat(40);
  const source = 'abcd1234'.repeat(5);
  Object.assign(aggregate.formats.xlsx.recalc, { source_commit: source });
  const qualifier = ` (at <a href="https://github.com/openooxml/betteroffice/commit/${source}">abcd1234</a>)`;
  const section = renderLargeSection(aggregate, { date: DATE });
  const alt = section.match(/ alt="([^"]*)" width="100%">/)?.[1];
  expect(section).toContain(row(`Recalc accuracy${qualifier}`, '98.00%', '90.00%'));
  expect(section).toContain(row('Recalc time (avg)', '58 ms', '405 ms'));
  expect(alt).toContain('XLSX Recalc accuracy (at abcd1234) 98.00% vs 90.00%');
  expect(alt).toContain('XLSX Recalc time (avg) 58 ms vs 405 ms');
  expect(alt).not.toContain('<');
});

test('the README uses aggregate render and recalculation means when sequential timing is absent', () => {
  const aggregate = schemaOneAggregate();
  const formats = Object.fromEntries(Object.entries(aggregate.formats).map(([format, { timing, ...entry }]) => [format, entry]));
  const section = renderLargeSection({ ...aggregate, formats }, { date: DATE });
  const docx = section.slice(section.indexOf('### DOCX'), section.indexOf('### PPTX'));
  const pptx = section.slice(section.indexOf('### PPTX'), section.indexOf('### XLSX'));
  const xlsx = section.slice(section.indexOf('### XLSX'));
  expect(docx).toContain(row('Render time (avg)', '380 ms', '900 ms'));
  expect(pptx).toContain(row('Render time (avg)', '500 ms', '1300 ms'));
  expect(xlsx).toContain(row('Recalc time (avg)', '55 ms', '400 ms'));
});

test.each(['omitted', 'null'])('the README shows recalculation accuracy when both means are %s', (means) => {
  const aggregate = { ...merged(xlsxReport()), run_date: DATE };
  const { recalc } = aggregate.formats.xlsx;
  delete recalc.published;
  if (means === 'omitted') {
    delete recalc.commit.mean_ms;
    delete recalc.libreoffice.mean_ms;
  }
  const section = renderLargeSection(aggregate);
  expect(section).toContain(row('Recalc accuracy', '100.00%', '87.50%'));
  expect(section).toContain('XLSX Recalc accuracy 100.00% vs 87.50%');
  expect(section).not.toContain('Recalc time');
});

test('the methodology documents the preferred README timing source and both fallbacks', async () => {
  const methodology = await readFile(new URL('README.md', import.meta.url), 'utf8');
  expect(methodology).toMatch(/`Render time \(avg\)`[^.\n]*`Recalc time \(avg\)`[^.\n]*`timing\.channels\[engine\]\.mean_ms`/);
  expect(methodology).toMatch(/render time uses `render_ms\[engine\]` and recalculation time uses `recalc\[engine\]\.mean_ms`/);
});

test('end to end: a repair from a legacy schema-1 aggregate replaces both old blocks with one benchmark section', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'readme-e2e-schema-one-'));
  try {
    const visual = renderSection(report());
    const legacy = renderSection(report(), { privateCorpus: true, date: EARLIER });
    const path = join(dir, 'README.md');
    await writeFile(path, shell(`${visual}\n\n${legacy}`));
    await writeFile(join(dir, 'aggregate.json'), JSON.stringify(schemaOneAggregate()));
    ok(cli(['--as', 'large', '--timing-sample-size', '200', '--missing-reference', '2', '--date', DATE, '--run-url', RUN, 'aggregate.json', 'README.md'], dir, false));
    const updated = await readFile(path, 'utf8');
    const section = span(updated, VISUAL_BEGIN, VISUAL_END);
    expect(updated).toBe(shell(section));
    const short = SCHEMA_ONE_COMMIT.slice(0, 8);
    expect(section).toContain(`<a href="https://github.com/openooxml/betteroffice/commit/${SCHEMA_ONE_COMMIT}">${short}</a>`);
    expect(section).toContain(`\n${largeIntro('5 DOCX, 6 XLSX and 4 PPTX', RUN)}\n`);
    const docx = section.slice(section.indexOf('### DOCX'), section.indexOf('### PPTX'));
    const xlsx = section.slice(section.indexOf('### XLSX'));
    for (const text of [row('SSIM', '0.8345', '0.7012'), row('Exact page counts', '5/5', '3/5'), row('Render time (avg)', '370 ms', '880 ms'), row('Parse success', '100.00%', '80.00%')])
      expect(docx).toContain(text);
    expect(xlsx).toContain(row('Recalc accuracy', '98.00%', '90.00%'));
    expect(xlsx).toContain(row('Recalc time (avg)', '58 ms', '405 ms'));
    for (const absent of [LARGE_BEGIN, LARGE_END, 'Corpus:', 'Times:', 'Recalc rows:', '0.8123'])
      expect(section).not.toContain(absent);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
