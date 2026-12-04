import { expect, test } from 'bun:test';
import { renderLargeSet } from './large-set';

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
const fixture = {
  schema_version: 1, commit, source_sha: null, run_kind: 'private', run_url: runUrl, run_attempt: '3',
  run_date: '2026-03-09', formats: { docx, xlsx },
};

test('renders both engines’ aggregate metrics, Office references, and benchmark links', () => {
  const html = renderLargeSet(fixture);
  expect(html).toContain('Documents of this set are private; they are shown as numbers only.');
  expect(html).toContain('DOCX · 12 documents');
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
    ['SSIM', '0.6458', '0.5578'],
    ['Scored/total', '5/6', '4/6'],
    ['Recalc accuracy', '87.50%', '62.50%'],
    ['Recalc time (avg)', '27 ms', '43 ms'],
  ]);
});

test('renders nothing for absent data or invalid aggregate fields', () => {
  for (const value of [
    null,
    undefined,
    {},
    { ...fixture, formats: {} },
    { ...fixture, run_url: 'javascript:alert(1)' },
    { ...fixture, formats: { docx: { ...docx, fidelity: null } } },
    { ...fixture, formats: { docx: { ...docx, samples: undefined } } },
    { ...fixture, formats: { docx: { ...docx, reference_versions: [16.70] } } },
  ]) expect(renderLargeSet(value)).toBe('');
});

test('escapes markup in displayed version strings', () => {
  const script = '<script>alert("x&y")</script>';
  const html = renderLargeSet({ ...fixture, formats: { docx: { ...docx, reference_versions: [script] } } });
  expect(html).toContain('Microsoft Office &lt;script&gt;alert(&quot;x&amp;y&quot;)&lt;/script&gt;');
  expect(html).not.toContain('<script>');
});
