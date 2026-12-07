import { expect, test } from 'bun:test';
import { access, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { parseLargeSet } from '../../../shared/large-set';
import { readLargeSetFile } from '../../../shared/large-set-file';
import { renderLargeSet } from './large-set';
import { writeLargeSet } from './large-set-build';

const commit = 'abcdef01'.repeat(5);
const runUrl = 'https://github.com/openooxml/betteroffice/actions/runs/9876';
const score = (ssim: number, scored: number, total: number, exact_pages: number, page_error: number) =>
  ({ ssim, scored, total, exact_pages, paged: total, page_error });
const sides = <T>(commit: T, libreoffice: T, published: T) => ({ commit, libreoffice, published });
const docx = {
  samples: 12,
  libreoffice_version: '26.2.3',
  reference_versions: ['16.70', '16.71'],
  fidelity: sides(score(0.8421, 10, 12, 8, 5), score(0.7254, 9, 12, 7, 11), score(0.65, 8, 12, 6, 15)),
  timing: { channels: sides({ mean_ms: 106 }, { mean_ms: 204 }, { mean_ms: 304 }) },
};
const xlsx = {
  samples: 6,
  libreoffice_version: '26.2.3',
  reference_versions: ['16.72'],
  fidelity: sides(score(0.6458, 5, 6, 5, 0), score(0.5578, 4, 6, 4, 0), score(0.48, 4, 6, 4, 0)),
  recalc: sides({ correct: 14, total: 16 }, { correct: 10, total: 16 }, { correct: 12, total: 16 }),
  timing: { channels: sides({ mean_ms: 27 }, { mean_ms: 43 }, { mean_ms: 65 }) },
};
const pptx = {
  samples: 3,
  libreoffice_version: '26.2.3',
  fidelity: sides(score(0.9, 3, 3, 3, 0), score(0.8, 3, 3, 2, 1), score(0.7, 3, 3, 1, 2)),
};
const formats = { docx, pptx, xlsx };
const fixture = {
  schema_version: 1, commit, source_sha: null, run_kind: 'private', run_url: runUrl, run_attempt: '3',
  run_date: '2026-03-09', formats,
};
const summary = (value: unknown = fixture) => JSON.parse(JSON.stringify(parseLargeSet(value)));

test('renders both engines’ aggregate metrics, Office references, and benchmark links', () => {
  const html = renderLargeSet(summary());
  expect(html).toContain('Documents of this set are private; they are shown as numbers only.');
  expect(html).toContain('DOCX · 12 documents');
  expect(html).toContain('PPTX · 3 documents');
  expect(html).toContain('XLSX · 6 documents');
  expect(html).toContain('Microsoft Office 16.70, 16.71');
  expect(html).toContain('Microsoft Office 16.72');
  expect(html).toContain(`href="https://github.com/openooxml/betteroffice/commit/${commit}">abcdef01</a>`);
  expect(html).toContain(`href="${runUrl}/attempts/3">Run 9876</a>`);
  const rows = [...html.matchAll(/<th scope="row"[^>]*>([^<]+)<\/th><td[^>]*>([^<]+)<\/td><td[^>]*>([^<]+)<\/td>/g)]
    .map(([, label, ours, theirs]) => [label, ours, theirs]);
  expect(rows).toEqual([
    ['SSIM', '0.8421', '0.7254'],
    ['Scored/total', '10/12', '9/12'],
    ['Exact page counts', '8/12', '7/12'],
    ['Absolute page error', '5', '11'],
    ['Render time (avg)', '106 ms', '204 ms'],
    ['SSIM', '0.9000', '0.8000'],
    ['Scored/total', '3/3', '3/3'],
    ['Exact page counts', '3/3', '2/3'],
    ['Absolute page error', '0', '1'],
    ['SSIM', '0.6458', '0.5578'],
    ['Scored/total', '5/6', '4/6'],
    ['Recalc accuracy', '87.50%', '62.50%'],
    ['Recalc time (avg)', '27 ms', '43 ms'],
  ]);
});

test('renders XLSX recalculation accuracy and time from the committed aggregate', async () => {
  const stored = JSON.parse(await readFile(new URL('../../../scripts/office-quality/large-set.json', import.meta.url), 'utf8'));
  const html = renderLargeSet(summary(stored));
  expect(html).toMatch(/<th scope="row"[^>]*>Recalc accuracy<\/th><td[^>]*>99\.96%<\/td><td[^>]*>96\.71%<\/td>/);
  expect(html).toMatch(/<th scope="row"[^>]*>Recalc time \(avg\)<\/th><td[^>]*>274 ms<\/td><td[^>]*>1103 ms<\/td>/);
});

test('renders nothing for absent or invalid serialized summaries', () => {
  const valid = summary();
  const [first, ...others] = valid.formats;
  for (const value of [
    null,
    undefined,
    {},
    { ...valid, formats: [first] },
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

test('renders missing LibreOffice values across the table when its version is absent', () => {
  const html = renderLargeSet(summary({ ...fixture, formats: { ...formats, xlsx: { ...xlsx, libreoffice_version: null } } }));
  const table = html.slice(html.indexOf('XLSX · 6 documents'));
  expect(table.match(/>—<\/td>/g)).toHaveLength(4);
});

test('formats means that round to zero without a minus sign', () => {
  const entry = {
    ...docx,
    fidelity: { ...docx.fidelity, commit: { ...docx.fidelity.commit, ssim: -0.00001 } },
    timing: { channels: { ...docx.timing.channels, commit: { mean_ms: -0.01 } } },
  };
  const html = renderLargeSet(summary({ ...fixture, formats: { ...formats, docx: entry } }));
  expect(html).toContain('>0.0000<');
  expect(html).toContain('>0 ms<');
  expect(html).not.toMatch(/>-0(?:\.0000| ms)</);
});

test('publishes only the parsed summary and removes stale output for invalid or absent input', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'large-set-'));
  const source = join(dir, 'source.json');
  const target = join(dir, 'dist', 'large-set.json');
  try {
    const report = { ...fixture, extra: 'CANARY-SECRET', documents: [{ name: 'CANARY-SECRET.docx' }] };
    const manifest = await readFile(new URL('../package.json', import.meta.url), 'utf8');
    const build = JSON.parse(manifest).scripts.build;
    expect(build).toContain('bun src/large-set-build.ts');
    expect(build).not.toContain('cp ../../scripts/office-quality/large-set.json');
    const nextConfig = await readFile(new URL('../../web/next.config.ts', import.meta.url), 'utf8');
    expect(nextConfig).toMatch(/BETTEROFFICE_LARGE_SET: readLargeSetFile\(/);
    await writeFile(source, JSON.stringify(report));
    const inlined = readLargeSetFile(source);
    await writeLargeSet(source, target);
    const deployed = await readFile(target, 'utf8');
    expect(inlined).toBe(JSON.stringify(parseLargeSet(fixture)));
    expect(deployed).toBe(inlined);
    expect(deployed).not.toMatch(/CANARY-SECRET|"documents"|"published"/);
    expect(renderLargeSet(JSON.parse(deployed))).toContain('DOCX · 12 documents');

    await writeFile(source, JSON.stringify({ ...fixture, formats: { docx } }));
    expect(readLargeSetFile(source)).toBe('');
    await writeLargeSet(source, target);
    expect(await access(target).then(() => true, () => false)).toBe(false);

    await writeFile(target, deployed);
    await rm(source);
    expect(readLargeSetFile(source)).toBe('');
    await writeLargeSet(source, target);
    expect(await access(target).then(() => true, () => false)).toBe(false);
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
