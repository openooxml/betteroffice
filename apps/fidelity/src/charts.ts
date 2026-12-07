const NS = 'http://www.w3.org/2000/svg';

type Attrs = Record<string, string | number | undefined>;
type Child = Node | string | null | undefined | false;

export function s<K extends keyof SVGElementTagNameMap>(
  tag: K,
  attrs: Attrs = {},
  ...children: Child[]
): SVGElementTagNameMap[K] {
  const node = document.createElementNS(NS, tag);
  for (const [key, value] of Object.entries(attrs))
    if (value !== undefined) node.setAttribute(key, String(value));
  node.append(...children.filter((child): child is Node | string => !!child));
  return node;
}

export function h<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  attrs: Attrs = {},
  ...children: Child[]
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(attrs))
    if (value !== undefined) node.setAttribute(key, String(value));
  node.append(...children.filter((child): child is Node | string => !!child));
  return node;
}

export const linear =
  (d0: number, d1: number, r0: number, r1: number) =>
  (value: number): number =>
    r0 + ((value - d0) / (d1 - d0 || 1)) * (r1 - r0);

export const logarithmic = (d0: number, d1: number, r0: number, r1: number) => {
  const scale = linear(Math.log10(d0), Math.log10(d1), r0, r1);
  return (value: number): number => scale(Math.log10(Math.max(value, d0)));
};

/** 1-3-10 ticks: dense enough to read a log axis, sparse enough to label. */
export function logTicks(d0: number, d1: number): number[] {
  const ticks: number[] = [];
  const steps = Math.log10(d1 / d0) > 4 ? [1] : [1, 3];
  for (let exponent = Math.floor(Math.log10(d0)); exponent <= Math.ceil(Math.log10(d1)); exponent += 1)
    for (const step of steps) {
      const value = step * 10 ** exponent;
      if (value >= d0 * 0.999 && value <= d1 * 1.001) ticks.push(value);
    }
  return ticks;
}

export function duration(ms: number): string {
  if (ms >= 1000) return `${+(ms / 1000).toFixed(ms >= 10_000 ? 0 : 1)} s`;
  if (ms >= 10) return `${Math.round(ms)} ms`;
  if (ms >= 1) return `${+ms.toFixed(1)} ms`;
  if (ms >= 0.1) return `${+ms.toFixed(2)} ms`;
  return `${Math.round(ms * 1000)} µs`;
}

const round = (value: number): number => +value.toPrecision(3);

/** The nearest 1-3-10 step at or below, and at or above, a value. */
const floorStep = (value: number) => {
  const base = 10 ** Math.floor(Math.log10(value));
  return value >= 3 * base ? 3 * base : base;
};
const ceilStep = (value: number) => {
  const base = 10 ** Math.floor(Math.log10(value));
  return value <= base ? base : value <= 3 * base ? 3 * base : 10 * base;
};
const tick = (ms: number): string =>
  ms >= 1000 ? `${round(ms / 1000)} s` : ms >= 1 ? `${round(ms)} ms` : `${round(ms * 1000)} µs`;

/** The series-coloured dot of legends and tooltips. */
export const SWATCH = 'inline-block size-2 flex-none bg-series';

let tipNode: HTMLElement | null = null;

export function tip(content: Node | null, x = 0, y = 0): void {
  tipNode ??= document.getElementById('tip');
  if (!tipNode) return;
  if (!content) {
    tipNode.hidden = true;
    return;
  }
  tipNode.replaceChildren(content);
  tipNode.hidden = false;
  const box = tipNode.getBoundingClientRect();
  let left = x + 16;
  let top = y + 16;
  if (left + box.width > window.innerWidth - 8) left = Math.max(8, x - box.width - 16);
  if (top + box.height > window.innerHeight - 8) top = Math.max(8, y - box.height - 16);
  tipNode.style.transform = `translate(${Math.round(left)}px, ${Math.round(top)}px)`;
}

export function tipCard(title: string, rows: [cls: string, label: string, value: string][], foot?: string) {
  return h(
    'div',
    {},
    h('div', { class: 'mb-1.5 font-mono text-[12px] leading-[normal] font-semibold wrap-anywhere' }, title),
    ...rows.map(([cls, label, value]) =>
      h(
        'div',
        { class: 'grid grid-cols-[8px_minmax(0,1fr)_auto] items-center gap-[9px] leading-[1.75] text-ink' },
        h('i', { class: `${SWATCH} ${cls}` }),
        h('span', {}, label),
        h('b', { class: 'font-mono text-[12px] leading-[normal] font-medium text-fg' }, value)
      )
    ),
    foot ? h('div', { class: 'mt-[7px] border-t border-line pt-[7px] text-[11.5px] leading-[1.45] text-dim' }, foot) : null
  );
}

/** Re-renders a chart whenever its container changes width; the result stops watching. */
export function mount(container: HTMLElement, build: (width: number) => Element): () => void {
  let width = -1;
  const draw = () => {
    const next = Math.floor(container.clientWidth);
    if (next === width || next <= 0) return;
    width = next;
    container.replaceChildren(build(next));
  };
  const observer = new ResizeObserver(draw);
  observer.observe(container);
  draw();
  return () => observer.disconnect();
}

export interface CdfSeries {
  cls: string;
  label: string;
  values: number[];
}

/** Share of items at or below each value, on a log axis. */
export function cdf(
  series: CdfSeries[],
  width: number,
  options: { height?: number; frame?: number; noun: string }
): SVGSVGElement {
  const height = options.height ?? 250;
  const margin = { top: 14, right: 16, bottom: 30, left: 40 };
  const values = series.flatMap((entry) => entry.values).filter((value) => value > 0);
  if (!values.length)
    return s(
      'svg',
      { width, height: 60, viewBox: `0 0 ${width} 60`, class: 'chart cdf', role: 'img' },
      s('text', { x: 0, y: 30, class: 'axis' }, `No timed ${options.noun}`)
    );
  const d0 = floorStep(Math.min(...values));
  const d1 = ceilStep(Math.max(...values));
  const x = logarithmic(d0, d1, margin.left, width - margin.right);
  const y = linear(0, 1, height - margin.bottom, margin.top);
  const svg = s('svg', { width, height, viewBox: `0 0 ${width} ${height}`, class: 'chart cdf', role: 'img' });
  const grid = s('g', { class: 'grid' });
  const ticks = logTicks(d0, d1);
  const every = width < 420 && ticks.length > 6 ? 2 : 1;
  ticks.forEach((value, index) => {
    const major = Math.abs(Math.log10(value) % 1) < 1e-9;
    grid.append(s('line', { x1: x(value), x2: x(value), y1: margin.top, y2: height - margin.bottom, class: major ? 'major' : '' }));
    if (index % every === 0)
      grid.append(s('text', { x: x(value), y: height - 10, class: 'axis', 'text-anchor': 'middle' }, tick(value)));
  });
  for (const share of [0, 0.25, 0.5, 0.75, 1]) {
    grid.append(s('line', { x1: margin.left, x2: width - margin.right, y1: y(share), y2: y(share), class: share === 0 ? 'major' : '' }));
    grid.append(s('text', { x: margin.left - 8, y: y(share) + 3.5, class: 'axis', 'text-anchor': 'end' }, `${share * 100}%`));
  }
  svg.append(grid);
  if (options.frame) {
    const fx = x(options.frame);
    svg.append(
      s('line', { x1: fx, x2: fx, y1: margin.top - 4, y2: height - margin.bottom, class: 'frame' }),
      s(
        'text',
        { x: fx + 6, y: height - margin.bottom - 8, class: 'frame-label' },
        width < 480 ? '16.7 ms' : '16.7 ms · one 60 Hz frame'
      )
    );
  }
  const sorted = series.map((entry) => [...entry.values].sort((left, right) => left - right));
  series.forEach((entry, index) => {
    const list = sorted[index]!;
    if (!list.length) return;
    const n = list.length;
    let d = `M${x(list[0]!)},${y(0)}`;
    list.forEach((value, rank) => {
      d += `H${x(value).toFixed(1)}V${y((rank + 1) / n).toFixed(1)}`;
    });
    d += `H${width - margin.right}`;
    const area = `${d}V${y(0)}H${x(list[0]!)}Z`;
    const median = list[Math.ceil(n / 2) - 1]!;
    svg.append(
      s('path', { d: area, class: `area ${entry.cls}` }),
      s('path', { d, class: `line ${entry.cls}` }),
      s('circle', { cx: x(median), cy: y(0.5), r: 3.5, class: `median ${entry.cls}` })
    );
  });
  const guide = s('line', { y1: margin.top, y2: height - margin.bottom, class: 'guide', visibility: 'hidden' });
  svg.append(guide);
  const inverse = (px: number) =>
    10 ** (Math.log10(d0) + ((px - margin.left) / (width - margin.right - margin.left)) * (Math.log10(d1) - Math.log10(d0)));
  svg.addEventListener('pointermove', (event) => {
    const box = svg.getBoundingClientRect();
    const px = Math.min(Math.max(event.clientX - box.left, margin.left), width - margin.right);
    const at = inverse(px);
    guide.setAttribute('x1', String(px));
    guide.setAttribute('x2', String(px));
    guide.setAttribute('visibility', 'visible');
    tip(
      tipCard(
        `≤ ${duration(at)}`,
        series.map((entry, index) => {
          const list = sorted[index]!;
          let count = 0;
          while (count < list.length && list[count]! <= at) count += 1;
          return [entry.cls, entry.label, `${Math.round((100 * count) / Math.max(1, list.length))}%`];
        }),
        `share of ${options.noun}`
      ),
      event.clientX,
      event.clientY
    );
  });
  svg.addEventListener('pointerleave', () => {
    guide.setAttribute('visibility', 'hidden');
    tip(null);
  });
  return svg;
}

export interface SpectrumRow {
  name: string;
  count: number;
  p50: number;
  p95: number;
  max: number;
}

/** Median dot and median-to-p95 bar per operation, on a shared log axis. */
export function spectrum(rows: SpectrumRow[], width: number, options: { cls: string; frame: number }): SVGSVGElement {
  const narrow = width < 560;
  const labelWidth = narrow ? 0 : Math.min(210, width * 0.3);
  const rowHeight = narrow ? 38 : 27;
  const margin = { top: 24, right: narrow ? 12 : 74, bottom: 26, left: labelWidth + 12 };
  const height = margin.top + rows.length * rowHeight + margin.bottom;
  const d0 = 0.01;
  const d1 = 1000;
  const x = logarithmic(d0, d1, margin.left, width - margin.right);
  const svg = s('svg', { width, height, viewBox: `0 0 ${width} ${height}`, class: `chart spectrum ${options.cls}`, role: 'img' });
  const grid = s('g', { class: 'grid' });
  for (const value of [0.01, 0.1, 1, 10, 100, 1000]) {
    grid.append(s('line', { x1: x(value), x2: x(value), y1: margin.top - 6, y2: height - margin.bottom, class: 'major' }));
    grid.append(s('text', { x: x(value), y: height - 8, class: 'axis', 'text-anchor': 'middle' }, tick(value)));
  }
  svg.append(grid);
  const fx = x(options.frame);
  svg.append(
    s('rect', { x: fx, y: margin.top - 6, width: width - margin.right - fx, height: rows.length * rowHeight + 6, class: 'over-frame' }),
    s('line', { x1: fx, x2: fx, y1: margin.top - 14, y2: height - margin.bottom, class: 'frame' }),
    s('text', { x: fx + 6, y: margin.top - 8, class: 'frame-label' }, 'one frame')
  );
  rows.forEach((row, index) => {
    const top = margin.top + index * rowHeight;
    const cy = top + (narrow ? 26 : rowHeight / 2);
    const group = s('g', { class: 'op' });
    group.append(s('rect', { x: 0, y: top, width, height: rowHeight, class: 'hit' }));
    group.append(
      s(
        'text',
        { x: narrow ? margin.left : 0, y: narrow ? top + 11 : cy + 4, class: 'op-name' },
        row.name,
        s('tspan', { class: 'op-count', dx: 6 }, `×${row.count}`)
      )
    );
    const from = x(row.p50);
    const to = Math.max(from + 2, x(row.p95));
    group.append(
      s('rect', { x: from, y: cy - 3, width: to - from, height: 6, rx: 3, class: 'range' }),
      s('circle', { cx: from, cy, r: 4.2, class: 'p50' })
    );
    if (!narrow)
      group.append(s('text', { x: width - 4, y: cy + 4, class: 'op-value', 'text-anchor': 'end' }, duration(row.p50)));
    group.addEventListener('pointermove', (event) =>
      tip(
        tipCard(
          row.name,
          [
            [options.cls, 'median', duration(row.p50)],
            ['muted', 'p95', duration(row.p95)],
            ['muted', 'slowest', duration(row.max)],
          ],
          `${row.count.toLocaleString('en-US')} timed calls`
        ),
        event.clientX,
        event.clientY
      )
    );
    group.addEventListener('pointerleave', () => tip(null));
    svg.append(group);
  });
  return svg;
}

export interface WaffleCell {
  id: string;
  state: string;
  describe: () => Node;
}

/** One square per item; hovering an item lights the same item in sibling waffles. */
export function waffle(cells: WaffleCell[], columns: number): HTMLElement {
  const grid = h('div', { class: 'waffle', style: `--columns:${columns}` });
  cells.forEach((cell) => {
    grid.append(h('i', { class: `cell s-${cell.state}`, 'data-id': cell.id }));
  });
  const byId = new Map(cells.map((cell) => [cell.id, cell]));
  grid.addEventListener('pointermove', (event) => {
    const target = (event.target as HTMLElement).closest<HTMLElement>('.cell');
    const panel = grid.closest('figure') ?? grid;
    for (const lit of panel.querySelectorAll('.cell.lit')) lit.classList.remove('lit');
    if (!target?.dataset.id) return tip(null);
    for (const same of panel.querySelectorAll(`.cell[data-id="${CSS.escape(target.dataset.id)}"]`))
      same.classList.add('lit');
    tip(byId.get(target.dataset.id)!.describe(), event.clientX, event.clientY);
  });
  grid.addEventListener('pointerleave', () => {
    for (const lit of (grid.closest('figure') ?? grid).querySelectorAll('.cell.lit')) lit.classList.remove('lit');
    tip(null);
  });
  return grid;
}
