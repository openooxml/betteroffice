import { FORMATS, type NumberedFormat as Format } from '../../../scripts/office-quality/numbered-data.mjs';
import { SWATCH, cdf, duration, h, mount, s, spectrum, tipCard, waffle } from './charts';
import { renderLargeSet } from './large-set';
import { FRAME_MS, type Latency, e2eUrl, parseLatestE2e, percentile, summarizeLatency } from './latency';
import { sameOrigin } from './origin';

const REPO = 'https://github.com/openooxml/betteroffice';

const params = new URL(window.location.href).searchParams;
const find = (id: string) => document.getElementById(id) as HTMLElement;
const plural = (count: number, [one, many]: [string, string]) => `${count.toLocaleString('en-US')} ${count === 1 ? one : many}`;
const thousands = (value: number) => value.toLocaleString('en-US');
const short = (sha: string) => sha.slice(0, 8);

const median = (values: number[]) => percentile([...values].sort((left, right) => left - right), 50);
const ratio = (part: number, whole: number) => (whole > 0 ? part / whole : 0);

const SECTION = 'wrap rule py-[clamp(3.5rem,7vw,6rem)]';
const PANELS = 'grid grid-cols-1 gap-px border border-line-soft bg-line-soft md:grid-cols-2';
const STRIP = 'grid grid-cols-1 gap-px border border-line-soft bg-line-soft md:grid-cols-2 lg:grid-cols-4';
const BOX = 'min-w-0 bg-bg p-7 max-sm:p-6';

const MONO = 'font-mono leading-[normal]';
const LABEL = 'font-mono text-[0.6875rem] uppercase tracking-[0.14em] text-dim';

/** Overrides may only name this origin, so a shared link cannot pass off someone else's numbers. */
const local = (name: string) => sameOrigin(params.get(name), window.location.href);

function when(iso: string | null): string {
  if (!iso) return '';
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return '';
  const days = Math.round((Date.now() - date.getTime()) / 86_400_000);
  const relative = new Intl.RelativeTimeFormat('en', { numeric: 'auto' }).format(-days, 'day');
  return `${date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' })} · ${relative}`;
}

function lineSample(cls: string): SVGSVGElement {
  return s(
    'svg',
    { width: 22, height: 8, viewBox: '0 0 22 8', class: 'cdf flex-none', 'aria-hidden': 'true' },
    s('line', { x1: 0, x2: 22, y1: 4, y2: 4, class: `line ${cls}` })
  );
}

function legendItem(cls: string, label: string, sub: string, sample: Node | null = null): HTMLElement {
  return h(
    'li',
    { class: 'flex items-center gap-[7px]' },
    sample ?? h('i', { class: `${SWATCH} ${cls}` }),
    label,
    h('span', { class: `${MONO} text-[11px] text-dim` }, sub)
  );
}

function count(value: number, digits: number): HTMLElement {
  return h('span', {}, value.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits }));
}

interface KpiBar {
  cls: string;
  label: string;
  text: string;
  share: number;
}

/** A square bar filled to a 0 to 1 share; `null` draws the empty track. */
function track(share: number): HTMLElement {
  return h(
    'i',
    { class: 'block h-1.5 overflow-hidden bg-line-soft' },
    h('i', {
      class: 'block h-full w-(--w) bg-series',
      style: `--w:${(Math.max(0, Math.min(1, share)) * 100).toFixed(2)}%`,
    })
  );
}

function kpi(
  label: string,
  value: HTMLElement,
  bars: KpiBar[],
  { note, compact = false }: { note?: string; compact?: boolean } = {}
) {
  return h(
    'article',
    { class: 'min-w-0 bg-bg p-7 max-sm:p-6' },
    h('div', { class: LABEL }, label),
    h(
      'div',
      {
        class: `mt-2.5 mb-4.5 leading-none font-[560] tracking-[-0.04em] whitespace-nowrap tabular-nums ${
          compact ? 'text-[34px]' : 'text-[38px] md:text-[44px]'
        }`,
      },
      value
    ),
    h(
      'div',
      { class: 'grid gap-1.25' },
      ...bars.map((bar) =>
        h(
          'div',
          { class: `grid grid-cols-[78px_minmax(0,1fr)_66px] items-center gap-2.5 ${MONO} text-[11px] text-dim ${bar.cls}` },
          h('span', { class: 'truncate' }, bar.label),
          track(bar.share),
          h('b', { class: 'text-right font-medium text-ink' }, bar.text)
        )
      )
    ),
    note ? h('p', { class: 'mt-3.5 text-[12px] text-dim' }, note) : null
  );
}

function unit(text: string): HTMLElement {
  return h('span', { class: 'ml-0.5 text-[0.5em] font-medium tracking-normal text-dim' }, text);
}

function formatLabel(format: Format, color = 'text-dim'): HTMLElement {
  return h('span', { class: `${MONO} text-[11px] font-medium tracking-[0.06em] ${color}` }, format.toUpperCase());
}

function head(title: string, meta: string): HTMLElement {
  return h(
    'header',
    { class: 'mb-6' },
    h('h2', { class: 'text-[clamp(1.75rem,3.4vw,2.75rem)] leading-[0.95] font-[560] tracking-[-0.045em]' }, title),
    h('p', { class: 'mt-2 max-w-[760px] text-sm text-ink' }, meta)
  );
}

function caption(title: string, text: string, aside: HTMLElement | null): HTMLElement {
  return h(
    'figcaption',
    { class: 'mb-4.5 flex flex-col items-start justify-between gap-2.5 md:flex-row md:gap-6' },
    h(
      'div',
      {},
      h('h3', { class: 'text-[15px] font-[560] tracking-[-0.01em]' }, title),
      h('p', { class: 'mt-1 max-w-[640px] text-sm text-ink' }, text)
    ),
    aside
  );
}

function panel(title: string, text: string, stat: HTMLElement, body: HTMLElement) {
  return h('figure', { class: BOX }, caption(title, text, stat), body);
}

function empty(message: string, href: string, label: string): HTMLElement {
  return h(
    'div',
    { class: `grid justify-items-start gap-2 text-ink ${BOX}` },
    h('p', {}, message),
    h('a', { class: 'text-[13px] underline', href }, label)
  );
}

function stat(value: string, note: string, trend: '' | 'up' | 'down' = ''): HTMLElement {
  const tone = trend === 'up' ? 'text-acc' : trend === 'down' ? 'text-fg' : 'text-dim';
  return h(
    'div',
    { class: 'flex-none md:text-right' },
    h('b', { class: 'block text-[28px] leading-[1.1] font-[560] tracking-[-0.04em] tabular-nums' }, value),
    h('span', { class: `text-[12px] ${tone}` }, note)
  );
}

function chart(build: (width: number) => Element, label: string): HTMLElement {
  const container = h('div', { class: 'min-w-0' });
  queueMicrotask(() =>
    mount(container, (width) => {
      const node = build(width);
      node.setAttribute('aria-label', label);
      return node;
    })
  );
  return container;
}

interface Line {
  cls: string;
  label: string;
  values: number[];
}

function lines(series: Line[], options: { noun: string; frame?: number; height?: number; lineLegend?: boolean }): HTMLElement {
  return h(
    'div',
    {},
    h(
      'ul',
      { class: 'mb-3.5 flex flex-wrap gap-x-[18px] gap-y-1.5 text-[13px]' },
      ...series.map((entry) =>
        legendItem(entry.cls, entry.label, `median ${duration(median(entry.values))}`, options.lineLegend ? lineSample(entry.cls) : null)
      )
    ),
    chart(
      (width) => cdf(series, width, options),
      `Share of ${options.noun} finished within a given time. ${series
        .map((entry) => `${entry.label}: median ${duration(median(entry.values))}`)
        .join('. ')}.`
    )
  );
}

/** A percentage that never rounds a partial share up to 100. */
function percentage(part: number, whole: number, digits = 2): number | null {
  if (!whole) return null;
  const value = Number(((100 * part) / whole).toFixed(digits));
  return part < whole && value >= 100 ? Number((100 - 10 ** -digits).toFixed(digits)) : value;
}

/** For headline figures, where a near-total share must not read as 100%. */
const headlineText = (part: number, whole: number, digits = 2): string => {
  const value = percentage(part, whole, digits);
  return value === null ? '—' : `${value.toFixed(digits)}%`;
};

function latencySection(latency: Latency | null, published: boolean): HTMLElement {
  const header = head(
    'Editing latency',
    latency?.ops
      ? `SDK calls timed by the end-to-end suite on main at ${short(latency.commit)}, in WASM and Python.`
      : 'SDK calls timed by the end-to-end suite on main, in WASM and Python.'
  );
  if (!latency?.ops)
    return h(
      'section',
      { class: SECTION, id: 'latency' },
      header,
      empty(
        'Editing latency appears here once a green end-to-end run on main publishes its timings.',
        `${REPO}/actions/workflows/e2e.yml`,
        'End-to-end workflow ↗'
      )
    );
  const present = FORMATS.filter((format) => latency.formats[format]);
  const tiles = h(
    'div',
    { class: `mb-4 ${STRIP}` },
    kpi(
      'Scenarios passed',
      h('span', {}, count(latency.passed, 0), unit(` / ${latency.cases}`)),
      present.map((format) => ({
        cls: `f-${format}`,
        label: format.toUpperCase(),
        text: `${latency.formats[format]!.passed}/${latency.formats[format]!.cases.length}`,
        share: latency.formats[format]!.passed / Math.max(1, latency.formats[format]!.cases.length),
      })),
      {
        note: `${plural(latency.multiEditor, ['case', 'cases'])} with several editors, ${latency.crossSdk} across Python and WASM`,
        compact: true,
      }
    ),
    kpi(
      'Timed SDK calls',
      count(latency.ops, 0),
      present.map((format) => ({
        cls: `f-${format}`,
        label: format.toUpperCase(),
        text: thousands(latency.formats[format]!.ops),
        share: ratio(latency.formats[format]!.ops, Math.max(...present.map((key) => latency.formats[key]!.ops))),
      })),
      { compact: true }
    ),
    kpi(
      'Median call',
      h('span', {}, count(latency.p50, latency.p50 < 10 ? 2 : 0), unit(' ms')),
      present.map((format) => ({
        cls: `f-${format}`,
        label: format.toUpperCase(),
        text: duration(latency.formats[format]!.p50),
        share: ratio(latency.formats[format]!.p50, Math.max(...present.map((key) => latency.formats[key]!.p50))),
      })),
      { note: `Across all ${thousands(latency.ops)} calls`, compact: true }
    ),
    kpi(
      '95th percentile call',
      h('span', {}, count(latency.p95, latency.p95 < 10 ? 1 : 0), unit(' ms')),
      present.map((format) => ({
        cls: `f-${format}`,
        label: format.toUpperCase(),
        text: duration(latency.formats[format]!.p95),
        share: ratio(latency.formats[format]!.p95, Math.max(...present.map((key) => latency.formats[key]!.p95))),
      })),
      { note: `Across all ${thousands(latency.ops)} calls`, compact: true }
    )
  );

  let selected: Format = present[0]!;
  let release: (() => void) | null = null;
  const switcher = h('div', {
    class: 'inline-flex flex-none border border-line bg-bg p-0.75',
    role: 'tablist',
  });
  const plot = h('div', { class: 'min-w-0' });
  const draw = () => {
    for (const button of switcher.querySelectorAll('button'))
      button.setAttribute('aria-selected', String(button.dataset.format === selected));
    const groups = [...latency.formats[selected]!.groups]
      .filter((group) => group.count >= 5)
      .slice(0, 14)
      .sort((left, right) => left.p50 - right.p50);
    const container = h('div', {});
    plot.replaceChildren(container);
    release?.();
    release = mount(container, (width) => {
      const node = spectrum(groups, width, { cls: `f-${selected}`, frame: FRAME_MS });
      node.setAttribute(
        'aria-label',
        `${selected.toUpperCase()} latency by operation. ${groups.map((group) => `${group.name}: median ${duration(group.p50)}`).join(', ')}.`
      );
      return node;
    });
  };
  for (const format of present) {
    const button = h(
      'button',
      {
        type: 'button',
        role: 'tab',
        'data-format': format,
        class: 'cursor-pointer border border-transparent px-3 py-1.25 font-mono text-xs leading-[normal] text-dim hover:text-fg aria-selected:border-fg aria-selected:bg-fg aria-selected:text-bg',
      },
      format.toUpperCase()
    );
    button.addEventListener('click', () => {
      selected = format;
      draw();
    });
    switcher.append(button);
  }
  queueMicrotask(draw);

  const operations = h(
    'figure',
    { class: `${BOX} col-span-full` },
    caption('Latency by operation', 'Median call and 95th percentile per operation, grouped by verb.', switcher),
    plot
  );

  const all = panel(
    'Call latency',
    'Share of SDK calls finished within a given time.',
    stat(headlineText(latency.withinFrame, latency.ops, 1), 'inside one 60 Hz frame', 'up'),
    lines(
      present.map((format) => ({ cls: `f-${format}`, label: format.toUpperCase(), values: latency.formats[format]!.values })),
      { frame: FRAME_MS, noun: 'calls', height: 260, lineLegend: true }
    )
  );

  const cases = h('div', { class: 'grid gap-3.5' });
  for (const format of present) {
    const entry = latency.formats[format]!;
    const byKey = new Map(entry.cases.map((item) => [`${item.scenario}/${item.sample}`, item]));
    cases.append(
      h(
        'div',
        {
          class:
            'grid grid-cols-[44px_minmax(0,1fr)_52px] items-center gap-3.5 [&_.waffle]:grid-cols-[repeat(auto-fill,16px)]',
        },
        formatLabel(format, `text-series f-${format}`),
        waffle(
          entry.cases.map((item) => ({
            id: `${format}:${item.scenario}/${item.sample}`,
            state: item.status === 'passed' ? 'exact' : 'far',
            describe: () =>
              tipCard(
                item.scenario,
                [
                  ['muted', 'document', item.sample],
                  ['muted', 'actors', item.participants.join(', ') || '—'],
                  [`f-${format}`, 'calls', `${item.opCount} in ${duration(byKey.get(`${item.scenario}/${item.sample}`)!.totalMs)}`],
                ],
                item.description
              ),
          })),
          Math.min(entry.cases.length, 13)
        ),
        h('b', { class: `text-right ${MONO} text-[12px] font-medium text-ink` }, `${entry.passed}/${entry.cases.length}`)
      )
    );
  }
  const machine = latency.environment;
  const scenarios = panel(
    'Scenarios',
    'One square per scenario and document. Hover for details.',
    stat(`${latency.passed}/${latency.cases}`, 'passed', latency.passed === latency.cases ? 'up' : 'down'),
    h(
      'div',
      {},
      cases,
      h(
        'p',
        { class: 'mt-5 text-[12px] leading-[1.6] text-dim' },
        `Recorded ${when(latency.recordedAt)} at `,
        h('a', { class: 'font-mono text-ink underline', href: `${REPO}/commit/${latency.commit}` }, short(latency.commit)),
        machine ? ` on ${published ? 'a GitHub-hosted runner, ' : ''}${machine.cpu}, ${machine.cpus} vCPU. ` : '. ',
        'These are observations from one run, not controlled benchmark trials.'
      )
    )
  );

  return h('section', { class: SECTION, id: 'latency' }, header, tiles, h('div', { class: PANELS }, operations, all, scenarios));
}

async function json(url: string): Promise<unknown> {
  const response = await fetch(url);
  if (!response.ok) throw new Error(`${response.status} ${url}`);
  return response.json();
}

async function endToEnd(): Promise<Latency | null> {
  try {
    const override = local('e2e');
    if (override)
      return summarizeLatency(await Promise.all(FORMATS.map((format) => json(`${override.replace(/\/$/, '')}/${format}.json`))));
    const latest = parseLatestE2e(await json('/e2e/latest.json'));
    return summarizeLatency(await Promise.all(latest.formats.map((format) => json(e2eUrl(latest.sha, format)))));
  } catch {
    return null;
  }
}

async function loadHeadline(): Promise<void> {
  const message = find('large-message');
  try {
    const html = renderLargeSet(await json('/large-set.json'));
    if (!html) throw new Error('Invalid large-set headline');
    find('large-headline').innerHTML = html;
    message.hidden = true;
  } catch {
    message.textContent = 'Large-set results are unavailable.';
  }
}

void loadHeadline();
void endToEnd().then((latency) => find('latency').replaceWith(latencySection(latency, !local('e2e'))));
