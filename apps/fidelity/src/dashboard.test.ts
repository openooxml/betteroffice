import { afterAll, beforeAll, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { aggregateFixture, numberedFixture } from './fixtures/numbered';
import { largeSummary } from './large-summary';

const browser = new Window({ url: 'https://benchmarks.betteroffice.dev/' });
const { document } = browser;
const accuracyRows = [{ cells: 1, betteroffice_correct: 1, libreoffice_correct: 1 }];
const timingRows = [
  { betteroffice_ms: 80, libreoffice_ms: 210 },
  { betteroffice_ms: 12, libreoffice_ms: 120 },
  { betteroffice_ms: 20, libreoffice_ms: 90 },
];

beforeAll(async () => {
  const numbered = structuredClone(numberedFixture);
  numbered.formats.pptx.timing_ms.fill(null);
  numbered.formats.pptx.libreoffice_timing_ms.fill(null);
  numbered.formats.pptx.timing_ms.splice(0, 5, 0, 1000, 20, 40, null);
  numbered.formats.pptx.libreoffice_timing_ms.splice(0, 5, 1000, 0, 90, 110, 160);
  const engine = { successful: 4, mean_ms: 50 };
  const xlsxEngine = { workbooks: 1, correct: 1, total: 1, fully_matching: 1, mean_ms: 10 };
  const report = {
    ...aggregateFixture,
    formats: {
      ...aggregateFixture.formats,
      pptx: {
        ...aggregateFixture.formats.pptx,
        timing: { timed_by_every_engine: 4, channels: { commit: engine, published: engine, libreoffice: engine } },
      },
      xlsx: {
        ...aggregateFixture.formats.xlsx,
        recalc: {
          cohort: 1,
          commit: xlsxEngine,
          libreoffice: { ...xlsxEngine, mean_ms: 25 },
          time: {
            common: 3, sample_size: 3, method: 'sequential-paired-sample-v1', seed: 'test',
            channels: { commit: { failures: 0 }, libreoffice: { failures: 0 } }, ratio_to_libreoffice: null,
          },
        },
      },
    },
  };
  const summary = largeSummary(report, { ...numbered, schema: 1 });
  summary.formats.pptx = largeSummary(report, numbered).formats.pptx;
  Object.assign(summary.formats.xlsx.calculation!, { accuracyRows, timingRows });

  document.body.innerHTML = ['facts', 'kpis', 'scoreboard', 'formats', 'latency', 'method']
    .map((id) => `<div id="${id}"></div>`).join('');
  Object.defineProperty(browser.HTMLElement.prototype, 'clientWidth', { configurable: true, get: () => 600 });

  let onRendered!: () => void;
  const rendered = new Promise<void>((resolve) => { onRendered = resolve; });
  const globals = {
    window: browser,
    document,
    ResizeObserver: class { observe() {} unobserve() {} disconnect() {} },
    fetch(path: string) {
      if (path === '/large-summary.json') return Promise.resolve(Response.json(summary));
      if (path === './large-set.json') onRendered();
      return Promise.resolve(new Response(null, { status: 404 }));
    },
  };
  const descriptors = new Map(Object.keys(globals).map((key) => [key, Object.getOwnPropertyDescriptor(globalThis, key)]));
  for (const [key, value] of Object.entries(globals)) {
    Object.defineProperty(globalThis, key, { configurable: true, writable: true, value });
  }
  try {
    await import('./dashboard');
    await rendered;
  } finally {
    for (const [key, descriptor] of descriptors) {
      if (descriptor) Object.defineProperty(globalThis, key, descriptor);
      else Reflect.deleteProperty(globalThis, key);
    }
  }
});

afterAll(() => browser.close());

function panel(title: string) {
  const heading = Array.from(document.querySelectorAll('figure figcaption h3')).find((node) => node.textContent === title);
  expect(heading).toBeDefined();
  return heading!.closest('figure')!;
}

test('anonymous formula waffles use only the column style and do not navigate on click', () => {
  const waffles = panel('Formula accuracy').querySelectorAll('.waffle');
  expect(waffles).toHaveLength(2);
  for (const waffle of waffles) {
    expect(waffle.getAttribute('style')).toMatch(/^--columns:\s*6;?$/);
    waffle.querySelector('.cell')!.dispatchEvent(new browser.MouseEvent('click', { bubbles: true }));
  }
  expect(browser.location.pathname).toBe('/');
});

test('schema 1 pagination keeps one waffle in the two-column grid', () => {
  const waffles = panel('Page count').querySelectorAll('.waffle');
  expect(waffles).toHaveLength(1);
  expect(waffles[0]!.parentElement?.parentElement?.className).toBe('grid grid-cols-2 gap-3.5 md:gap-7');
});

test('render time CDFs exclude both halves of any zero or incomplete pair', () => {
  const time = panel('Slide render time');
  expect(time.textContent).toContain('median 20 ms');
  expect(time.textContent).toContain('median 90 ms');
  for (const engine of ['c-ours', 'c-libreoffice']) {
    const steps = time.querySelector(`.cdf .line.${engine}`)?.getAttribute('d')?.match(/V/g);
    expect(steps).toHaveLength(2);
  }
});

test('separate workbook timings supply both recalculation CDFs and their medians', () => {
  const time = panel('Recalculation time');
  expect(time.querySelector('figcaption p')?.textContent).toContain('The chart uses a separate timing run at the same commit.');
  expect(time.querySelector('figcaption b')?.textContent).toBe('2.5×');
  expect(time.textContent).toContain('median 20 ms');
  expect(time.textContent).toContain('median 120 ms');
  for (const engine of ['c-ours', 'c-libreoffice']) {
    const steps = time.querySelector(`.cdf .line.${engine}`)?.getAttribute('d')?.match(/V/g);
    expect(steps).toHaveLength(timingRows.length);
    expect(time.querySelector(`.cdf .median.${engine}`)).not.toBeNull();
  }
});
