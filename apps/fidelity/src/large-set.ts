import { parseLargeSetSummary } from '../../../shared/large-set';

const escape = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&#39;');
const escapeCell = (value: string) => escape(value.replaceAll('&nbsp;', '\u00a0'));
const recalcLabelWithCommit = /^Recalc (?:accuracy|time \(avg\)) \(at <a href="https:\/\/github\.com\/openooxml\/betteroffice\/commit\/([0-9a-f]{8})[0-9a-f]{32}">\1<\/a>\)/;

function renderLabel(label: string): string {
  const linkedLabel = label.match(recalcLabelWithCommit)?.[0];
  return linkedLabel ? linkedLabel + escapeCell(label.slice(linkedLabel.length)) : escapeCell(label);
}

type HeadlineTable = { format: string; headings: [string, string]; rows: [string, string, string][] };

function strings(value: unknown, length: number): value is string[] {
  return Array.isArray(value) && value.length === length && value.every((cell) => typeof cell === 'string');
}

function headlineTable(value: unknown): value is HeadlineTable {
  return !!value && typeof value === 'object' && 'format' in value && typeof value.format === 'string' &&
    'headings' in value && strings(value.headings, 2) && 'rows' in value && Array.isArray(value.rows) &&
    value.rows.every((row) => strings(row, 3));
}

export function renderLargeSet(value: unknown, linkToDetails = true): string {
  const summary = parseLargeSetSummary(value);
  if (!summary || !value || typeof value !== 'object' || !('tables' in value)) return '';
  const tables = value.tables;
  if (!Array.isArray(tables) || tables.length !== summary.formats.length || !tables.every(headlineTable) ||
      !tables.every((table, index) => table.format === summary.formats[index]?.format)) return '';

  const commit = `<a class="font-mono text-ink underline" href="${escape(summary.commitUrl)}">${escape(summary.commit)}</a>`;
  const run = summary.runUrl && summary.runId
    ? ` · <a class="text-ink underline" href="${escape(summary.runUrl)}">Run ${escape(summary.runId)}</a>`
    : '';
  const cards = summary.formats.map(({ format, samples, referenceVersions }, index) => {
    const table = tables[index]!;
    const reference = referenceVersions?.length
      ? `<p class="mt-1 text-sm text-ink">Microsoft Office ${escape(referenceVersions.join(', '))}</p>`
      : '';
    const metrics = table.rows.map(([label, ours, theirs]) =>
      `<tr class="border-t border-line-soft"><th scope="row" class="py-2 text-left font-normal">${renderLabel(label)}</th><td class="py-2">${escapeCell(ours)}</td><td class="py-2">${escapeCell(theirs)}</td></tr>`).join('');
    return `<article class="min-w-0 bg-bg p-7 max-sm:p-6">
      <h3 class="text-[15px] font-[560] tracking-[-0.01em]">${escape(format.toUpperCase())} · ${samples.toLocaleString('en-US')} documents</h3>
      ${reference}
      <table class="mt-4 w-full text-right text-[13px] tabular-nums">
        <thead><tr><th scope="col" aria-label="Metric" class="pb-2 text-left"></th>${table.headings.map((heading) => `<th scope="col" class="pb-2">${escapeCell(heading)}</th>`).join('')}</tr></thead>
        <tbody>${metrics}</tbody>
      </table>
    </article>`;
  }).join('');

  const heading = linkToDetails
    ? 'Large-set results'
    : 'Aggregate results';
  return `<section class="wrap rule py-[clamp(3.5rem,7vw,6rem)]" id="large-set">
    <header class="mb-6">
      <h2 class="text-[clamp(1.75rem,3.4vw,2.75rem)] leading-[0.95] font-[560] tracking-[-0.045em]">${heading}</h2>
      <p class="mt-2 max-w-[760px] text-sm text-ink">Documents are listed by number.${linkToDetails ? ' <a href="/large" class="underline decoration-faint underline-offset-4 hover:decoration-fg">Per-document results</a>' : ''}</p>
      <p class="mt-2 text-sm text-ink">Commit ${commit} · ${escape(summary.runDate)}${run}</p>
    </header>
    <div class="grid grid-cols-1 gap-px border border-line-soft bg-line-soft">${cards}</div>
  </section>`;
}
