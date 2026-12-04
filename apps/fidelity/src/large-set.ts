import { largeSetRows, parseLargeSetSummary } from '../../../shared/large-set';

const escape = (value: string) => value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&#39;');

export function renderLargeSet(value: unknown): string {
  const summary = parseLargeSetSummary(value);
  if (!summary) return '';

  const commit = `<a class="font-mono text-ink underline" href="${escape(summary.commitUrl)}">${escape(summary.commit)}</a>`;
  const run = summary.runUrl && summary.runId
    ? ` · <a class="text-ink underline" href="${escape(summary.runUrl)}">Run ${escape(summary.runId)}</a>`
    : '';
  const tables = summary.formats.map((entry) => {
    const { format, samples, libreoffice, referenceVersions } = entry;
    const reference = referenceVersions?.length
      ? `<p class="mt-1 text-sm text-ink">Microsoft Office ${escape(referenceVersions.join(', '))}</p>`
      : '';
    const baseline = libreoffice ? `LibreOffice ${escape(libreoffice)}` : 'LibreOffice';
    const metrics = largeSetRows(entry).map(({ label, ours, theirs }) =>
      `<tr class="border-t border-line-soft"><th scope="row" class="py-2 text-left font-normal">${escape(label)}</th><td class="py-2">${escape(ours)}</td><td class="py-2">${escape(theirs)}</td></tr>`).join('');
    return `<article class="min-w-0 bg-bg p-7 max-sm:p-6">
      <h3 class="text-[15px] font-[560] tracking-[-0.01em]">${escape(format.toUpperCase())} · ${samples.toLocaleString('en-US')} documents</h3>
      ${reference}
      <table class="mt-4 w-full text-right text-[13px] tabular-nums">
        <thead><tr><th scope="col" class="pb-2 text-left">Metric</th><th scope="col" class="pb-2">BetterOffice</th><th scope="col" class="pb-2">${baseline}</th></tr></thead>
        <tbody>${metrics}</tbody>
      </table>
    </article>`;
  }).join('');

  return `<section class="wrap rule py-[clamp(3.5rem,7vw,6rem)]" id="large-set">
    <header class="mb-6">
      <h2 class="text-[clamp(1.75rem,3.4vw,2.75rem)] leading-[0.95] font-[560] tracking-[-0.045em]">Large set</h2>
      <p class="mt-2 max-w-[760px] text-sm text-ink">Documents of this set are private; they are shown as numbers only.</p>
      <p class="mt-2 text-sm text-ink">Commit ${commit} · ${escape(summary.runDate)}${run}</p>
    </header>
    <div class="grid grid-cols-1 gap-px border border-line-soft bg-line-soft">${tables}</div>
  </section>`;
}
