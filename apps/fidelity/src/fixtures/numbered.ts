import type { CompactNumbered, VisualColumns } from '../../../../scripts/office-quality/numbered-data.mjs';

const commit = 'abcdef01'.repeat(5);
const runUrl = 'https://github.com/openooxml/betteroffice/actions/runs/42';
const column = <T>(length: number, value: (index: number) => T) => Array.from({ length }, (_, index) => value(index));
const rounded = (value: number) => Number(value.toFixed(4));

function visual(length: number, timed = true): VisualColumns {
  const scored = (index: number) => index % 17 !== 16;
  const officeScored = (index: number) => index % 13 !== 12;
  return {
    similarity: column(length, (index) => scored(index) ? rounded(0.98 - index / 200) : null),
    libreoffice_similarity: column(length, (index) => officeScored(index) ? rounded(0.91 - index / 125) : null),
    reference_pages: column(length, (index) => index % 7 + 1),
    pages: column(length, (index) => scored(index) ? index % 7 + 1 + Number(index % 6 === 5) : null),
    libreoffice_pages: column(length, (index) => officeScored(index) ? index % 7 + 1 + index % 3 : null),
    timing_ms: column(length, (index) => timed && index % 4 !== 3 ? 20 + index * 3 : null),
    libreoffice_timing_ms: column(length, (index) => timed && index % 4 !== 3 ? 50 + index * 4 : null),
    status: column(length, (index) => scored(index) ? 'scored' : 'render/capture'),
    libreoffice_status: column(length, (index) => officeScored(index) ? 'scored' : 'render/compare'),
  };
}

const docx = visual(40);
const pptx = visual(20);
const xlsx = visual(30, false);

export const numberedFixture = {
  schema: 2, commit, run_url: `${runUrl}/attempts/1`,
  formats: { docx, pptx, xlsx },
} satisfies CompactNumbered;

const sum = (values: (number | null)[]) => values.reduce<number>((total, value) => total + (value ?? 0), 0);
const average = (values: (number | null)[]) => sum(values) / values.filter((value) => value !== null).length;

function aggregateVisual(columns: VisualColumns) {
  const samples = columns.status.length;
  const fidelity = (scores: (number | null)[], pages: (number | null)[]) => {
    const offsets = pages.flatMap((page, index) => page === null ? [] : [Math.abs(page - columns.reference_pages[index]!)]);
    return {
      ssim: rounded(average(scores)), scored: scores.filter((score) => score !== null).length, total: samples,
      exact_pages: offsets.filter((offset) => offset === 0).length, paged: offsets.length, page_error: sum(offsets),
    };
  };
  const ours = fidelity(columns.similarity, columns.pages);
  const parsed = (count: number) => ({ parsed: count, preserved: 0, total: samples });
  return {
    samples, published_version: '0.1.0', libreoffice_version: '26.2.3', reference_versions: ['16.114'],
    fidelity: { commit: ours, published: ours, libreoffice: fidelity(columns.libreoffice_similarity, columns.libreoffice_pages) },
    roundtrip: { commit: parsed(samples), published: parsed(samples), libreoffice: parsed(samples - 1) },
  };
}

const renderTimes = (columns: VisualColumns) => {
  const ours = Math.round(average(columns.timing_ms));
  return { commit: ours, published: ours, libreoffice: Math.round(average(columns.libreoffice_timing_ms)) };
};
export const aggregateFixture = {
  schema_version: 1, commit, run_kind: 'private', run_url: runUrl, run_attempt: '1', run_date: '2026-03-09',
  formats: {
    docx: { ...aggregateVisual(docx), render_ms: renderTimes(docx) },
    pptx: { ...aggregateVisual(pptx), render_ms: renderTimes(pptx) },
    xlsx: aggregateVisual(xlsx),
  },
};
