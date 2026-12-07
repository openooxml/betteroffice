import { expect, test } from 'bun:test';
import { access, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { parseLargeSet } from '../../../shared/large-set';
import { renderLargeSection } from '../../../scripts/office-quality/readme.mjs';
import { renderLargeSet } from './large-set';
import { buildLargeSetHeadline, writeLargeSet } from './large-set-build';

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
const readmePath = new URL('../../../README.md', import.meta.url);
const aggregate = JSON.parse(await readFile(new URL('../../../scripts/office-quality/large-set.json', import.meta.url), 'utf8'));
const readme = await readFile(readmePath, 'utf8');
const summary = () => buildLargeSetHeadline(aggregate, readme);

test('renders every README table cell verbatim from the committed aggregate', () => {
  const html = renderLargeSet(summary());
  const cells = (source: string) => [...source.matchAll(/<table\b[^>]*>([\s\S]*?)<\/table>/g)]
    .map(([, table]) => [...table!.matchAll(/<(th|td)\b[^>]*>([\s\S]*?)<\/\1>/g)]
      .map(([, , cell]) => cell!.replace(/<[^>]+>/g, '')));
  const expected = cells(renderLargeSection(aggregate, { readme }));
  expect(expected).toHaveLength(3);
  expect(cells(html)).toEqual(expected);
  expect(html).toContain('<a href="/large"');
  expect(html).toContain('Large set: numbers only');
  expect(html).toContain(`href="${aggregate.run_url}/attempts/${aggregate.run_attempt}"`);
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
  const entry = aggregate.formats.xlsx;
  const formats = { ...aggregate.formats, xlsx: { ...entry, libreoffice_version: null, fidelity: { ...entry.fidelity, libreoffice: null } } };
  const html = renderLargeSet(buildLargeSetHeadline({ ...aggregate, formats }, readme));
  expect(html).toContain('LibreOffice (—)');
  expect(html).toMatch(/>SSIM<\/th><td[^>]*>[^<]+<\/td><td[^>]*>—<\/td>/);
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

test('publishes a matching aggregate and compact pair, rejecting missing, invalid or mismatched numbered data', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'large-set-'));
  const source = join(dir, 'large-set.json');
  const numberedPath = join(dir, 'large-set-numbered.json');
  const target = join(dir, 'dist', 'large-set.json');
  const numberedTarget = join(dir, 'dist', 'large-set-numbered.json');
  const numbered = {
    schema: 1, commit: aggregate.commit, run_url: `${aggregate.run_url}/attempts/${aggregate.run_attempt}`,
    formats: Object.fromEntries(Object.entries<{ samples: number }>(aggregate.formats).map(([format, { samples }]) => [format, {
      similarity: Array(samples).fill(0.5), pages: Array(samples).fill(null), reference_pages: Array(samples).fill(null),
      timing_ms: Array(samples).fill(null), status: Array(samples).fill('scored'),
    }])),
  };
  try {
    await writeFile(source, JSON.stringify(aggregate));
    await expect(writeLargeSet(source, target)).rejects.toThrow('Missing large-set-numbered.json');
    for (const [candidate, message] of [
      [{ ...numbered, extra: 'CANARY-SECRET' }, 'Invalid large-set-numbered.json'],
      [{ ...numbered, commit: 'a'.repeat(40) }, 'commit'],
      [{ ...numbered, run_url: 'https://github.com/openooxml/betteroffice/actions/runs/9/attempts/1' }, 'run'],
      [{ ...numbered, run_url: `${aggregate.run_url}/attempts/${BigInt(aggregate.run_attempt) + 1n}` }, 'run'],
      [{ ...numbered, formats: { ...numbered.formats, docx: { similarity: [], pages: [], reference_pages: [], timing_ms: [], status: [] } } }, 'sample count'],
    ] as const) {
      await writeFile(numberedPath, JSON.stringify(candidate));
      await expect(writeLargeSet(source, target)).rejects.toThrow(message);
      expect(await access(target).then(() => true, () => false)).toBe(false);
    }
    await writeFile(numberedPath, JSON.stringify(numbered, null, 2));
    await writeLargeSet(source, target);
    const deployed = await readFile(target, 'utf8');
    expect(deployed).toBe(JSON.stringify(summary()));
    expect(deployed).not.toMatch(/"documents"|"published"/);
    expect(await readFile(numberedTarget, 'utf8')).toBe(JSON.stringify(numbered) + '\n');

    await rm(source);
    await writeLargeSet(source, target);
    expect(await access(target).then(() => true, () => false)).toBe(false);
    expect(await access(numberedTarget).then(() => true, () => false)).toBe(false);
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
