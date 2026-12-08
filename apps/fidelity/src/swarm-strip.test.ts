import { afterAll, beforeAll, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { beeswarm, linear, s, type SwarmPoint, type SwarmSeries } from './charts';

const browser = new Window();
const globals = { document: browser.document, window: browser };
const descriptors = new Map<string, PropertyDescriptor | undefined>();

beforeAll(() => {
  for (const [key, value] of Object.entries(globals)) {
    descriptors.set(key, Object.getOwnPropertyDescriptor(globalThis, key));
    Object.defineProperty(globalThis, key, { configurable: true, writable: true, value });
  }
});

afterAll(() => {
  for (const [key, descriptor] of descriptors) {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor);
    else Reflect.deleteProperty(globalThis, key);
  }
  return browser.close();
});

const series: SwarmSeries[] = [
  { key: 'first', cls: 'c-ours', label: 'BetterOffice', sub: 'current' },
  { key: 'second', cls: 'c-libreoffice', label: 'LibreOffice', sub: 'reference', hollow: true },
];
const options: Parameters<typeof beeswarm>[3] = {
  format: (value) => value.toFixed(3),
  onPick: () => {},
  describe: (id) => document.createTextNode(id),
};

function pointsFor(count: number): SwarmPoint[] {
  const score = (index: number) => index === 0 ? 0.1 : 0.5 + index / (2 * (count - 1));
  return Array.from({ length: count }, (_, index) => ({
    id: `doc-${String(index).padStart(4, '0')}`,
    values: { first: score(index), second: score(count - index - 1) },
  }));
}

for (const { width, row, header, radius } of [
  { width: 1060, row: 80, header: 0, radius: 2 },
  { width: 420, row: 127, header: 18, radius: 1.6 },
]) {
  test(`3300 documents have one stable strip dot per series at width ${width}`, () => {
    const points = pointsFor(3300);
    const svg = beeswarm(points, series, width, options);
    expect(svg.outerHTML).toBe(beeswarm(points, series, width, options).outerHTML);
    expect(Number(svg.getAttribute('height'))).toBe(34 + series.length * row);
    expect(Number(svg.style.getPropertyValue('--swarm-fill-opacity'))).toBeCloseTo(0.35 * (width / 1060) ** 0.45);
    expect(svg.querySelector('.grid .lane')).not.toBeNull();
    expect(svg.querySelector('.grid .axis')?.textContent).toBe('<0.45');
    expect(Array.from(svg.querySelectorAll('.dots, .mean, .mean-label'), (node) => node.classList.item(0)))
      .toEqual(['dots', 'dots', 'mean', 'mean-label', 'mean', 'mean-label']);

    const left = header ? 10 : 158;
    const scale = linear(0.45, 1, left + 24, width - 14);
    const offsets = series.map(({ key, cls }, index) => {
      const top = 6 + index * row;
      const center = top + header + (row - header) / 2;
      const dots = Array.from(svg.querySelectorAll(`.dots.${cls} .dot`));
      expect(dots).toHaveLength(points.length);
      expect(dots.every((dot) => Number(dot.getAttribute('r')) === radius)).toBe(true);
      const yByX = new Map(dots.map((dot) => [dot.getAttribute('cx'), Number(dot.getAttribute('cy'))]));
      expect(yByX.size).toBe(points.length);
      const ys = points.map(({ values }) => {
        const score = values[key]!;
        return yByX.get((score < 0.45 ? left + 8 : scale(score)).toFixed(1)) ?? NaN;
      });
      expect(ys.every((y) => y - radius >= top + header && y + radius <= top + row)).toBe(true);
      return ys.map((y) => Math.round((y - center) * 10));
    });
    expect(offsets[0]).toEqual(offsets[1]);
    expect(new Set(offsets[0]).size).toBeGreaterThan(1);
  });
}

test('overlapping strip dots pick the first id in order and focus both series', () => {
  const points = pointsFor(650).reverse().map(({ id }) => ({ id, values: { first: 0.8, second: 0.95 } }));
  const picked: string[] = [];
  const described: string[] = [];
  const svg = beeswarm(points, series, 1060, {
    ...options,
    onPick: (id) => picked.push(id),
    describe: (id) => {
      described.push(id);
      return options.describe(id);
    },
  });
  const idsByY = new Map<number, string[]>();
  const dots = Array.from(svg.querySelectorAll('.dots.c-ours .dot'));
  dots.forEach((dot, index) => {
    const y = Number(dot.getAttribute('cy'));
    const ids = idsByY.get(y) ?? [];
    ids.push(points[index]!.id);
    idsByY.set(y, ids);
  });
  const [y, ids] = [...idsByY].find(([, ids]) => ids.length > 1)!;
  const winner = ids.sort()[0]!;
  const box = svg.getBoundingClientRect();
  const clientX = box.left + Number(dots[0]!.getAttribute('cx'));
  const clientY = box.top + y;

  svg.dispatchEvent(new browser.PointerEvent('pointermove', { clientX, clientY }));
  expect(described).toEqual([winner]);
  expect(svg.querySelectorAll('.focus .ring')).toHaveLength(2);
  expect(svg.querySelector('.focus .trace')).not.toBeNull();
  expect(svg.style.cursor).toBe('pointer');
  svg.dispatchEvent(new browser.MouseEvent('click', { clientX, clientY }));
  expect(picked).toEqual([winner]);
  svg.dispatchEvent(new browser.PointerEvent('pointermove', { clientX: clientX - 13, clientY }));
  expect(described).toEqual([winner]);
  expect(svg.querySelectorAll('.focus .ring')).toHaveLength(0);
  expect(svg.style.cursor).toBe('default');
});

function originalDodge(points: { value: number; x: number }[], radius: number) {
  const distance = 2 * radius + 0.9;
  const placed: { value: number; x: number; y: number }[] = [];
  let start = 0;
  for (const point of [...points].sort((left, right) => left.x - right.x)) {
    while (start < placed.length && point.x - placed[start]!.x > distance) start += 1;
    const near = placed.slice(start);
    const candidates = [0];
    for (const other of near) {
      const dy = Math.sqrt(Math.max(0, distance ** 2 - (point.x - other.x) ** 2));
      candidates.push(other.y + dy, other.y - dy);
    }
    const flip = placed.length % 2 ? 1 : -1;
    candidates.sort((left, right) => Math.abs(left) - Math.abs(right) || flip * (left - right));
    const y =
      candidates.find((candidate) =>
        near.every((other) => (point.x - other.x) ** 2 + (candidate - other.y) ** 2 >= distance ** 2 - 1e-6)
      ) ?? 0;
    placed.push({ ...point, y });
  }
  return placed;
}

function originalSvg(points: SwarmPoint[], width: number): string {
  const narrow = width < 560;
  const left = narrow ? 10 : 158;
  const all = points
    .flatMap(({ values }) => series.map(({ key }) => values[key]))
    .filter((value): value is number => typeof value === 'number')
    .sort((a, b) => a - b);
  const low = Math.max(0, Math.floor(((all[Math.floor(all.length * 0.01)] ?? 0.5) - 0.01) * 20) / 20);
  const clipped = all.length > 0 && all[0]! < low;
  const lane = clipped ? 24 : 0;
  const scale = linear(low, 1, left + lane, width - 14);
  const x = (value: number) => value < low ? left + 8 : scale(value);
  const radius = narrow ? 2.3 : points.length > 150 ? 2.9 : 3.4;
  const swarms = series.map(({ key }) =>
    originalDodge(
      points.flatMap(({ values }) => {
        const value = values[key];
        return typeof value === 'number' ? [{ value, x: x(value) }] : [];
      }),
      radius
    )
  );
  const spread = Math.max(8, ...swarms.flat().map((dot) => Math.abs(dot.y)));
  const header = narrow ? 18 : 0;
  const row = Math.max(narrow ? 34 : 46, 2 * (spread + radius) + 14) + header;
  const top = 6;
  const bottom = top + series.length * row;
  const height = bottom + 28;
  const svg = s('svg', { width, height, viewBox: `0 0 ${width} ${height}`, class: 'chart swarm', role: 'img' });
  const grid = s('g', { class: 'grid' });
  if (clipped) grid.append(
    s('line', { x1: left + lane - 6, x2: left + lane - 6, y1: top, y2: bottom, class: 'lane' }),
    s('text', { x: left + 8, y: bottom + 18, class: 'axis', 'text-anchor': 'middle' }, `<${low.toFixed(2)}`)
  );
  for (let value = low; value <= 1.0001; value += 0.05) {
    const major = Math.abs((value * 10) % 1) < 1e-6 || Math.abs((value * 10) % 1) > 1 - 1e-6;
    const px = x(value);
    grid.append(s('line', { x1: px, x2: px, y1: top, y2: bottom, class: major ? 'major' : '' }));
    if ((major || !narrow) && !(clipped && value === low))
      grid.append(s('text', { x: px, y: bottom + 18, class: 'axis', 'text-anchor': 'middle' }, value.toFixed(2)));
  }
  svg.append(grid);
  const layer = s('g');
  series.forEach((entry, index) => {
    const band = top + index * row;
    const cy = band + header + (row - header) / 2;
    if (index % 2 === 0)
      svg.insertBefore(s('rect', { x: 0, y: band, width, height: row, class: 'band' }), grid);
    const dots = swarms[index]!;
    const mean = dots.length ? dots.reduce((sum, dot) => sum + dot.value, 0) / dots.length : null;
    svg.append(s(
      'text',
      { x: narrow ? left : 0, y: narrow ? band + 12 : cy - 4, class: `series-label ${entry.cls}` },
      entry.label,
      s('tspan', { class: 'series-sub', dx: narrow ? 6 : 0, x: narrow ? undefined : 0, dy: narrow ? 0 : 15 }, entry.sub)
    ));
    if (mean !== null) {
      const mx = x(mean);
      layer.append(
        s('line', { x1: mx, x2: mx, y1: band + header + 3, y2: band + row - 3, class: `mean ${entry.cls}` }),
        s('text', { x: mx + 5, y: band + header + 11, class: `mean-label ${entry.cls}` }, `μ ${options.format(mean)}`)
      );
    }
    layer.append(s('g', { class: `dots ${entry.cls}${entry.hollow ? ' hollow' : ''}` },
      ...dots.map((dot) => s('circle', { cx: dot.x.toFixed(1), cy: (cy + dot.y).toFixed(1), r: radius, class: 'dot' }))
    ));
  });
  svg.append(layer, s('g', { class: 'focus' }));
  return svg.outerHTML;
}

test('300 points per series retain the original SVG at desktop and narrow widths', () => {
  const points = pointsFor(300);
  expect(beeswarm(points, series, 1060, options).outerHTML).toBe(originalSvg(points, 1060));
  const sparse = [...points, { id: 'unscored', values: { first: null, second: null } }];
  expect(beeswarm(sparse, series, 420, options).outerHTML).toBe(originalSvg(sparse, 420));
});
