import { numberedRunKey, parseCompactNumbered, type CompactNumbered, type NumberedColumns, type NumberedFormat } from '../../../scripts/office-quality/numbered-data.mjs';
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

function numberedRow(data: NumberedColumns, index: number, status: string): NumberedRow {
  return {
    n: index + 1,
    similarity: data.similarity[index] ?? null,
    pages: data.pages[index] ?? null,
    reference_pages: data.reference_pages[index] ?? null,
    timing_ms: data.timing_ms[index] ?? null,
    status,
  };
}

export function numberedDocumentIdentity(format: string, count: number, n: number) {
  const number = String(n).padStart(Math.max(4, String(count).length), '0');
  return { name: `${format.toUpperCase()} ${number}`, id: `${format.toLowerCase()}-${number}` };
}

export function selectNumberedDocument(format: string, data: NumberedColumns, hash: string) {
  const prefix = `#${format.toLowerCase()}-`;
  if (!hash.startsWith(prefix)) return null;
  const n = Number(hash.slice(prefix.length));
  if (!Number.isInteger(n) || n < 1 || n > data.status.length) return null;
  const identity = numberedDocumentIdentity(format, data.status.length, n);
  const status = data.status[n - 1];
  if (hash !== `#${identity.id}` || status === undefined) return null;
  return { ...identity, row: numberedRow(data, n - 1, status) };
}

function displayValue(row: NumberedRow, key: keyof NumberedRow): string {
  return String((key === 'similarity' ? row.similarity?.toFixed(4) : row[key]) ?? '—');
}

export function largeImagePair(numbered: CompactNumbered, format: NumberedFormat, n: number, page: number) {
  const image = numbered.images?.[format]?.[n];
  const run = numberedRunKey(numbered.run_url);
  if (!run || !image || !Number.isSafeInteger(page) || page < 1 || page > image.pages) return null;
  const stem = `/large/${numbered.commit}/${run}/${format}/${image.token}/page_${String(page).padStart(4, '0')}`;
  return { ours: `${stem}.ours.png`, ref: `${stem}.ref.png` };
}

function compareImages(numbered: CompactNumbered, format: NumberedFormat, n: number, pages: number): HTMLElement {
  const button = (label: string) => h('button', {
    type: 'button', class: 'cursor-pointer border border-line px-2 py-1 aria-pressed:bg-fg aria-pressed:text-bg disabled:opacity-50',
  }, label);
  const previous = button('Previous page');
  const next = button('Next page');
  const position = h('span', { 'aria-live': 'polite' });
  const modes = ['Office', 'BetterOffice', 'Difference'] as const;
  const toggles = modes.map(button);
  const sheet = h('div', { class: 'large-compare-sheet mt-3 max-w-3xl', 'data-mode': modes[0] });
  const reference = h('img', { alt: 'Microsoft Office reference page' });
  const ours = h('img', { alt: 'BetterOffice rendered page' });
  const message = h('p', { class: 'mt-2 text-ink', role: 'status' });
  let page = 1;
  function draw() {
    const pair = largeImagePair(numbered, format, n, page);
    if (!pair) return;
    message.textContent = '';
    reference.src = pair.ref;
    ours.src = pair.ours;
    position.textContent = `Page ${page} of ${pages}`;
    previous.disabled = page === 1;
    next.disabled = page === pages;
  }
  const showError = () => { message.textContent = 'A page image could not be loaded.'; };
  reference.addEventListener('error', showError);
  ours.addEventListener('error', showError);
  previous.addEventListener('click', () => { page -= 1; draw(); });
  next.addEventListener('click', () => { page += 1; draw(); });
  toggles.forEach((toggle, index) => {
    toggle.ariaPressed = String(index === 0);
    toggle.addEventListener('click', () => {
      sheet.dataset.mode = modes[index];
      toggles.forEach((item) => { item.ariaPressed = String(item === toggle); });
    });
  });
  sheet.append(reference, ours);
  draw();
  return h('div', { class: 'p-3 text-left' },
    h('div', { class: 'flex flex-wrap items-center gap-2' }, ...toggles, previous, position, next),
    sheet, message);
}

export function selectNumberedRows(data: NumberedColumns, { key, direction, status, min, max }: Sort & Filters): NumberedRow[] {
  const rows = data.status.map((status, index) => numberedRow(data, index, status)).filter((row) =>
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

function documentTable(format: NumberedFormat, numbered: CompactNumbered): HTMLElement {
  const data = numbered.formats[format];
  const control = 'border border-line bg-bg px-2 py-1 text-fg';
  const heading = h('h2', { id: `numbered-${format}`, class: 'mb-4 text-2xl font-semibold' }, format.toUpperCase());
  const status = h('select', { class: control }, h('option', { value: '' }, 'All statuses'),
    ...[...new Set(data.status)].sort().map((value) => h('option', { value }, value)));
  const range = () => h('input', { type: 'number', min: '-1', max: '1', step: 'any', class: `${control} w-24` });
  const min = range();
  const max = range();
  const label = (name: string, input: HTMLElement) => h('label', { class: 'grid gap-1 text-ink' }, name, input);
  const count = h('p', { class: 'my-2 text-sm text-ink', role: 'status' });
  const detail = h('div');
  const body = h('tbody');
  let sort: Sort = { key: 'n', direction: 'ascending' };
  let selectedId: string | undefined;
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
      const { id, name } = numberedDocumentIdentity(format, data.status.length, row.n);
      const className = id === selectedId ? 'border-t border-line-soft bg-acc-soft' : 'border-t border-line-soft';
      const cells = columns.map(([key]) =>
        h('td', { class: 'whitespace-nowrap px-3 py-2' }, key === 'n' ? name : displayValue(row, key)));
      const line = h('tr', { id, class: className }, ...cells);
      fragment.append(line);
      const image = numbered.images?.[format]?.[row.n];
      if (!image) continue;
      const compare = h('button', {
        type: 'button', class: 'ml-2 cursor-pointer text-ink underline', 'aria-expanded': 'false',
        'aria-label': `Compare pages for ${name}`, 'aria-controls': `${id}-compare`,
      }, 'Compare');
      const preview = h('td', { colspan: columns.length });
      const expansion = h('tr', { id: `${id}-compare`, class: 'border-t border-line-soft bg-surface' }, preview);
      expansion.hidden = true;
      compare.addEventListener('click', () => {
        expansion.hidden = !expansion.hidden;
        compare.ariaExpanded = String(!expansion.hidden);
        if (expansion.hidden) preview.replaceChildren();
        else preview.replaceChildren(compareImages(numbered, format, row.n, image.pages));
      });
      cells[0]?.append(compare);
      fragment.append(expansion);
    }
    body.replaceChildren(fragment);
  }

  function updateDetail() {
    if (selectedId) document.getElementById(selectedId)?.classList.remove('bg-acc-soft');
    const selected = selectNumberedDocument(format, data, window.location.hash);
    selectedId = selected?.id;
    if (!selected) {
      detail.replaceChildren();
      return;
    }
    document.getElementById(selected.id)?.classList.add('bg-acc-soft');
    const metrics = columns.slice(1).map(([key, name]) =>
      h('div', {}, h('dt', { class: 'text-ink' }, name), h('dd', {}, displayValue(selected.row, key))));
    detail.replaceChildren(h('article', { class: 'mb-4 border border-line-soft bg-surface p-4' },
      h('h3', { class: 'mb-2 font-semibold' }, selected.name),
      h('dl', { class: 'flex flex-wrap gap-x-6 gap-y-2 text-sm tabular-nums' }, ...metrics)));
  }

  status.addEventListener('change', update);
  min.addEventListener('input', update);
  max.addEventListener('input', update);
  window.addEventListener('hashchange', updateDetail);
  updateDetail();
  update();
  const table = h('table', {
    class: 'w-full text-right text-sm tabular-nums',
    'aria-labelledby': heading.id,
  }, h('thead', { class: 'bg-surface' }, h('tr', {}, ...headers.map(({ cell }) => cell))), body);
  return h('section', { class: 'wrap rule py-8' }, heading,
    h('div', { class: 'flex flex-wrap gap-3 text-sm' }, label('Status', status), label('Min similarity', min), label('Max similarity', max)),
    count, detail, h('div', { class: 'overflow-x-auto border border-line-soft' }, table));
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
      ...aggregate.formats.map(({ format }) => documentTable(format, numbered)),
    );
    message.hidden = true;
  } catch {
    message.textContent = 'Large-set results are unavailable.';
  }
}

if (typeof document !== 'undefined') void boot();
