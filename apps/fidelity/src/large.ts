import { parseCompactNumbered, type NumberedColumns } from '../../../scripts/office-quality/numbered-data.mjs';
import { parseLargeSetSummary } from '../../../shared/large-set';
import { h } from './charts';
import { renderLargeSet } from './large-set';

type NumberedRow = { n: number } & { [Key in keyof NumberedColumns]: NumberedColumns[Key][number] };
type Sort = { key: keyof NumberedRow; direction: 'ascending' | 'descending' };
type Filters = { status?: string; min?: number; max?: number };

const columns = [
  ['n', 'Number'],
  ['similarity', 'Similarity'],
  ['pages', 'Pages'],
  ['reference_pages', 'Reference pages'],
  ['timing_ms', 'Timing (ms)'],
  ['status', 'Status'],
] as const;

export function selectNumberedRows(data: NumberedColumns, { key, direction, status, min, max }: Sort & Filters): NumberedRow[] {
  const rows = data.status.map((status, index) => ({
    n: index + 1,
    similarity: data.similarity[index] ?? null,
    pages: data.pages[index] ?? null,
    reference_pages: data.reference_pages[index] ?? null,
    timing_ms: data.timing_ms[index] ?? null,
    status,
  })).filter((row) =>
    (!status || row.status === status) &&
    (min === undefined || (row.similarity !== null && row.similarity >= min)) &&
    (max === undefined || (row.similarity !== null && row.similarity <= max)));
  return rows.sort((a, b) => {
    const first = a[key];
    const second = b[key];
    if (first === second) return a.n - b.n;
    if (first === null) return 1;
    if (second === null) return -1;
    const order = first < second ? -1 : 1;
    return direction === 'ascending' ? order : -order;
  });
}

function documentTable(format: string, data: NumberedColumns): HTMLElement {
  const control = 'border border-line bg-bg px-2 py-1 text-fg';
  const heading = h('h2', { id: `numbered-${format}`, class: 'mb-4 text-2xl font-semibold' }, format.toUpperCase());
  const status = h('select', { class: control }, h('option', { value: '' }, 'All statuses'),
    ...[...new Set(data.status)].sort().map((value) => h('option', { value }, value)));
  const range = () => h('input', { type: 'number', min: '-1', max: '1', step: 'any', class: `${control} w-24` });
  const min = range();
  const max = range();
  const label = (name: string, input: HTMLElement) => h('label', { class: 'grid gap-1 text-ink' }, name, input);
  const count = h('p', { class: 'my-2 text-sm text-ink', role: 'status' });
  const body = h('tbody');
  let sort: Sort = { key: 'n', direction: 'ascending' };
  const headers = columns.map(([key, name]) => {
    const indicator = h('span', { class: 'ml-1', 'aria-hidden': 'true' });
    const button = h('button', { type: 'button', class: 'cursor-pointer whitespace-nowrap font-semibold hover:underline' }, name, indicator);
    button.addEventListener('click', () => {
      sort = { key, direction: sort.key === key && sort.direction === 'ascending' ? 'descending' : 'ascending' };
      update();
    });
    return { key, indicator, cell: h('th', { scope: 'col', class: 'px-3 py-2' }, button) };
  });

  function update() {
    const lower = min.value === '' ? undefined : min.valueAsNumber;
    const upper = max.value === '' ? undefined : max.valueAsNumber;
    const rows = selectNumberedRows(data, { ...sort, status: status.value, min: lower, max: upper });
    for (const { key, indicator, cell } of headers) {
      if (key === sort.key) cell.setAttribute('aria-sort', sort.direction);
      else cell.removeAttribute('aria-sort');
      indicator.textContent = key === sort.key ? (sort.direction === 'ascending' ? '↑' : '↓') : '';
    }
    count.textContent = `${rows.length.toLocaleString('en-US')} of ${data.status.length.toLocaleString('en-US')} documents`;
    const fragment = document.createDocumentFragment();
    for (const row of rows) {
      fragment.append(h('tr', { class: 'border-t border-line-soft' }, ...columns.map(([key]) => {
        const value = row[key];
        const text = key === 'similarity' ? row.similarity?.toFixed(4) : value;
        return h('td', { class: 'whitespace-nowrap px-3 py-2' }, String(text ?? '—'));
      })));
    }
    body.replaceChildren(fragment);
  }

  status.addEventListener('change', update);
  min.addEventListener('input', update);
  max.addEventListener('input', update);
  update();
  const table = h('table', {
    class: 'w-full text-right text-sm tabular-nums',
    'aria-labelledby': heading.id,
  }, h('thead', { class: 'bg-surface' }, h('tr', {}, ...headers.map(({ cell }) => cell))), body);
  return h('section', { class: 'wrap rule py-8' }, heading,
    h('div', { class: 'flex flex-wrap gap-3 text-sm' }, label('Status', status), label('Min similarity', min), label('Max similarity', max)),
    count, h('div', { class: 'overflow-x-auto border border-line-soft' }, table));
}

async function load(url: string): Promise<Response> {
  const response = await fetch(url);
  if (!response.ok) throw new Error('Large-set data is unavailable');
  return response;
}

async function boot() {
  const message = document.getElementById('large-message')!;
  try {
    const [headlineResponse, numberedResponse] = await Promise.all([load('/large-set.json'), load('/large-set-numbered.json')]);
    const [headline, text] = await Promise.all([headlineResponse.json(), numberedResponse.text()]);
    const aggregate = parseLargeSetSummary(headline);
    const html = renderLargeSet(headline, false);
    const numbered = parseCompactNumbered(text);
    if (!aggregate || !html || !aggregate.commitUrl.endsWith(`/${numbered.commit}`) || aggregate.runUrl !== numbered.run_url ||
        aggregate.formats.some(({ format, samples }) => numbered.formats[format].status.length !== samples))
      throw new Error('Large-set data does not match');

    document.getElementById('large-headline')!.innerHTML = html;
    document.getElementById('large-documents')!.replaceChildren(
      ...aggregate.formats.map(({ format }) => documentTable(format, numbered.formats[format])),
    );
    message.hidden = true;
  } catch {
    message.textContent = 'Large-set results are unavailable.';
  }
}

if (typeof document !== 'undefined') void boot();
