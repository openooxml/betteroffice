import { test, expect, type Browser, type Page } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';

const root = resolve(import.meta.dirname, '../..');
const PAGES = 18;
const FORCE_VISIBLE = '.paged-editor__page, .canvas-page, canvas[data-page-id] { content-visibility: visible !important; }';
const SETTLE = '[data-docx-caret], [data-testid="caret"] { visibility: hidden !important; } * { caret-color: transparent !important; }';
const CLICK_WINDOW_MS = 500;
const CLICK_WINDOW_MARGIN_MS = 250;
/** The in-thread editor shows two pages beside the view and builds two more at idle time. */
const PAGES_BUILT_BESIDE_VIEW = 4;
/** Built pages further from the view than this go back to their empty form, at idle time too. */
const PAGES_KEPT_BESIDE_VIEW = 11;
type Rect = { x: number; y: number; width: number; height: number };

async function longDocument(): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await readFile(resolve(root, 'apps/demo/public/betteroffice-demo.docx')));
  const body = Array.from({ length: PAGES }, (_, index) => {
    const number = String(index + 1).padStart(2, '0');
    const heading = `<w:p><w:pPr>${index ? '<w:pageBreakBefore/>' : ''}</w:pPr><w:r><w:t>Visibility page ${number}</w:t></w:r></w:p>`;
    return heading + Array.from({ length: 20 }, (_, line) =>
      `<w:p><w:r><w:t xml:space="preserve">Marker${number} line ${line + 1} keeps the quick brown fox jumping over the lazy dog.</w:t></w:r></w:p>`).join('');
  }).join('');
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(browser: Browser, worker: boolean) {
  const context = await browser.newContext({ viewport: { width: 1440, height: 2000 } });
  const page = await context.newPage();
  await page.goto(`/?format=docx&peerless=${worker ? 1 : 0}`);
  await page.locator('input[type=file]').last().setInputFiles({
    name: 'visibility.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    buffer: await longDocument(),
  });
  await expect(page.locator('canvas[data-page-index="1"]')).toBeAttached({ timeout: 60_000 });
  await expect(page.getByRole('status').filter({ hasText: /^\d+ of \d+$/ })).toHaveText(`1 of ${PAGES}`, { timeout: 60_000 });
  await expect(page.locator('.notice, [data-testid$="-error"]')).toHaveCount(0);
  if (worker) await expect(page.locator('[data-docx-worker-editor]')).toHaveAttribute('aria-busy', 'false');
  await page.addStyleTag({ content: SETTLE });
  let height = -1;
  await expect.poll(async () => {
    const next = await page.evaluate(() => {
      let scroller = document.querySelector('.canvas-page[data-page-index]')!.parentElement;
      while (scroller && !/(auto|scroll)/.test(getComputedStyle(scroller).overflowY)) scroller = scroller.parentElement;
      return scroller?.scrollHeight ?? 0;
    });
    const stable = next === height;
    height = next;
    return stable;
  }, { timeout: 30_000, intervals: [1_000] }).toBe(true);
  await page.waitForTimeout(1_000);
  return { context, page };
}

const frames = (page: Page) => page.evaluate(() => new Promise<void>((done) =>
  requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(done, 300)))));

async function forceVisible(page: Page, on: boolean) {
  await page.evaluate(([css, on]) => {
    document.getElementById('force-visible')?.remove();
    if (!on) return;
    const style = document.createElement('style');
    style.id = 'force-visible';
    style.textContent = css;
    document.head.append(style);
  }, [FORCE_VISIBLE, on] as const);
  await frames(page);
}

/** Scrolls until the given page is mounted, puts its top `offset` px below the scroller's top and waits for its raster. */
async function scrollToPage(page: Page, index: number, offset = 40) {
  await page.evaluate(async ([index, offset]) => {
    const find = () => document.querySelector(`.canvas-page[data-page-index="${index}"]`);
    let scroller = document.querySelector('.canvas-page[data-page-index]')!.parentElement;
    while (scroller && !/(auto|scroll)/.test(getComputedStyle(scroller).overflowY)) scroller = scroller.parentElement;
    const element = scroller ?? document.scrollingElement!;
    const frame = () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(done, 100))));
    for (let attempt = 0; attempt < 200 && !find(); attempt++) {
      const mounted = Array.from(document.querySelectorAll<HTMLElement>('.canvas-page[data-page-index]')).map((page) => Number(page.dataset.pageIndex));
      element.scrollTop += (Math.max(...mounted) < index ? 1 : -1) * element.clientHeight * 0.8;
      await frame();
    }
    const target = find();
    if (!target) throw new Error(`Page ${index + 1} never mounted`);
    element.scrollTop += target.getBoundingClientRect().top - element.getBoundingClientRect().top - offset;
  }, [index, offset] as const);
  await expect.poll(() => page.evaluate((index) => {
    const canvas = document.querySelector<HTMLCanvasElement>(`canvas[data-page-index="${index}"]`);
    return !!canvas && canvas.width > 0;
  }, index), { timeout: 30_000 }).toBe(true);
  await frames(page);
}

async function state(page: Page, worker: boolean) {
  const readLayout = () => page.evaluate(() => {
    const pages = Array.from(document.querySelectorAll<HTMLElement>('.canvas-page[data-page-index]'));
    let scroller = pages[0]?.parentElement ?? null;
    while (scroller && !/(auto|scroll)/.test(getComputedStyle(scroller).overflowY)) scroller = scroller.parentElement;
    const round = (value: number) => Math.round(value * 100) / 100;
    return {
      scrollHeight: scroller?.scrollHeight ?? 0,
      scrollTop: scroller?.scrollTop ?? 0,
      pages: pages.map((element) => {
        const rect = element.getBoundingClientRect();
        return [element.dataset.pageIndex, round(rect.left), round(rect.top), round(rect.width), round(rect.height)].join(':');
      }),
    };
  });
  const root = page.locator(worker ? '[data-docx-worker-editor]' : '.editor-stage').first();
  const clip = await page.evaluate(() => {
    let scroller = document.querySelector('.canvas-page[data-page-index]')!.parentElement;
    while (scroller && !/(auto|scroll)/.test(getComputedStyle(scroller).overflowY)) scroller = scroller.parentElement;
    const rect = (scroller ?? document.documentElement).getBoundingClientRect();
    return { x: rect.x, y: rect.y, width: Math.min(rect.width, innerWidth - rect.x), height: Math.min(rect.height, innerHeight - rect.y) };
  });
  const readUncoveredPages = () => worker ? root.evaluate((editor, count) => {
    const covered = new Set(Array.from(editor.querySelectorAll<HTMLElement>('.canvas-page[data-page-index]:has([data-page-chrome-built]), [data-docx-unbuilt-page]'))
      .filter((element) => !element.dataset.pageIndex || editor.querySelector(`canvas[data-page-index="${element.dataset.pageIndex}"]`))
      .map((element) => Number(element.dataset.pageIndex ?? element.dataset.docxUnbuiltPage)));
    for (const element of editor.querySelectorAll<HTMLElement>('[data-docx-unbuilt-range]')) {
      const [from, to] = element.dataset.docxUnbuiltRange!.split('-');
      for (let index = Number(from) - 1; index < Number(to); index++) covered.add(index);
    }
    return Array.from({ length: count }, (_, index) => index).filter((index) => !covered.has(index));
  }, PAGES) : root.evaluate((editor, { top, bottom, built, kept }) => {
    const pages = Array.from(editor.querySelectorAll<HTMLElement>('.canvas-page[data-page-index]'));
    const inView = pages.map((element) => element.getBoundingClientRect()).map((box) => box.bottom > top && box.top < bottom);
    const first = inView.indexOf(true), last = inView.lastIndexOf(true);
    return pages.flatMap((element, index) => {
      const away = Math.max(first - index, index - last);
      const ready = element.querySelector('.canvas-page-mirror[data-page-chrome-built]') !== null;
      return away <= built && !ready || away > kept && ready ? [index] : [];
    });
  }, { top: clip.y, bottom: clip.y + clip.height, built: PAGES_BUILT_BESIDE_VIEW, kept: PAGES_KEPT_BESIDE_VIEW });
  const readPendingRanges = () => root.locator('[data-docx-unbuilt-pending]').count();
  const readTree = async () => ({
    layout: await readLayout(),
    text: await page.evaluate(() => Array.from(document.querySelectorAll<HTMLElement>('.canvas-page[data-page-index]'))
      .map((element) => `${element.dataset.pageIndex}:${element.textContent ?? ''}`)),
    aria: await root.ariaSnapshot(),
    uncovered: await readUncoveredPages(),
    pending: worker ? await readPendingRanges() : 0,
  });
  await expect.poll(readUncoveredPages, { timeout: 30_000 }).toEqual([]);
  if (worker) await expect.poll(readPendingRanges, { timeout: 30_000 }).toBe(0);
  let tree = await readTree();
  for (let attempt = 0; attempt < 40; attempt++) {
    await page.waitForTimeout(500);
    const next = await readTree();
    if (next.uncovered.length === 0 && next.pending === 0 && JSON.stringify(next) === JSON.stringify(tree)) break;
    tree = next;
  }
  const { layout, uncovered, pending, ...rest } = tree;
  expect(uncovered, 'uncovered page indexes').toEqual([]);
  if (worker) expect(pending, 'pending worker page ranges').toBe(0);
  return { ...layout, ...rest, pixels: await settledShot(page, clip) };
}

/** A screenshot of the document area once two consecutive captures agree. */
async function settledShot(page: Page, clip: Rect): Promise<string> {
  let previous = '';
  for (let attempt = 0; attempt < 20; attempt++) {
    const shot = (await page.screenshot({ clip })).toString('base64');
    if (shot === previous) return shot;
    previous = shot;
    await page.waitForTimeout(250);
  }
  throw new Error('Document area never settled');
}

const selectionRects = (page: Page, find = false) => page.evaluate((find) => {
  const host = document.querySelector('[data-docx-pages-host]')!.getBoundingClientRect();
  return Array.from(document.querySelectorAll<HTMLElement>('[data-docx-pages-host] div[aria-hidden="true"]'))
    .filter((element) => (find ? /255, 150, 0|255, 220, 0/ : /59, 130, 246|255, 150, 0|255, 220, 0/).test(element.style.background))
    .map((element) => {
      const rect = element.getBoundingClientRect();
      return { x: Math.round(rect.x - host.x), y: Math.round(rect.y - host.y), width: Math.round(rect.width), height: Math.round(rect.height) };
    });
}, find);

/** Runs `gesture`, then returns the selection once it differs from the one before, reaches the line at `y` (or shows a find match) and holds still. */
async function selectionAfter(page: Page, until: { y: number } | { find: true }, gesture: () => Promise<unknown>): Promise<Rect[]> {
  const find = 'find' in until;
  const before = JSON.stringify(await selectionRects(page, find));
  await gesture();
  let previous = '';
  let rects: Rect[] = [];
  await expect.poll(async () => {
    rects = await selectionRects(page, find);
    const key = JSON.stringify(rects);
    const reached = !('y' in until) || await page.locator('[data-docx-pages-host]').boundingBox()
      .then((host) => rects.some((rect) => Math.abs(until.y - host!.y - rect.y - rect.height / 2) <= rect.height * 1.5));
    const stable = rects.length > 0 && key !== before && reached && key === previous;
    previous = key;
    return stable;
  }, { timeout: 15_000, intervals: [300] }).toBe(true);
  return rects;
}

async function canvasBox(page: Page, index: number) {
  return (await page.locator(`[data-docx-worker-editor] canvas[data-page-index="${index}"]`).boundingBox())!;
}

/** Double click, triple click, a drag across a page boundary and a find on pages that started outside the viewport. */
async function interactions(page: Page) {
  const input = page.locator('[data-docx-worker-editor] .paged-editor__input');
  await scrollToPage(page, 11);
  let box = await canvasBox(page, 11);
  const word = await selectionAfter(page, { y: box.y + 300 }, () => page.mouse.dblclick(box.x + 200, box.y + 300));
  await selectionAfter(page, { y: box.y + 400 }, () => page.mouse.dblclick(box.x + 200, box.y + 400));
  await page.waitForTimeout(CLICK_WINDOW_MS + CLICK_WINDOW_MARGIN_MS);
  const paragraph = await selectionAfter(page, { y: box.y + 400 }, () => page.mouse.click(box.x + 200, box.y + 400, { clickCount: 3 }));
  await scrollToPage(page, 12, 1200);
  const upper = await canvasBox(page, 11), lower = await canvasBox(page, 12);
  const drag = await selectionAfter(page, { y: lower.y + 220 }, async () => {
    await page.mouse.move(upper.x + 150, upper.y + 300);
    await page.mouse.down();
    await page.mouse.move(lower.x + 300, lower.y + 220, { steps: 12 });
    await page.mouse.up();
  });
  const dragPages = await page.evaluate((rects) => {
    const host = document.querySelector('[data-docx-pages-host]')!.getBoundingClientRect();
    return [...new Set(rects.flatMap((rect) => Array.from(document.querySelectorAll<HTMLElement>('.canvas-page[data-page-index]'))
      .filter((element) => {
        const box = element.getBoundingClientRect();
        const y = host.y + rect.y + rect.height / 2;
        return y >= box.top && y <= box.bottom;
      }).map((element) => Number(element.dataset.pageIndex))))].sort((a, b) => a - b);
  }, drag);
  box = await canvasBox(page, 12);
  await page.mouse.click(box.x + 150, box.y + 150);
  await input.press('ControlOrMeta+f');
  const dialog = page.getByTestId('find-replace-dialog');
  const found = await selectionAfter(page, { find: true }, async () => {
    await dialog.getByRole('textbox', { name: 'Find text', exact: true }).fill('Marker16 line 3 ');
    await expect(dialog.locator('.docx-find-replace-dialog-status')).toHaveText('1 of 1 matches');
  });
  await dialog.getByRole('button', { name: 'Close dialog', exact: true }).click();
  await scrollToPage(page, 0);
  await page.mouse.click((await canvasBox(page, 0)).x + 150, (await canvasBox(page, 0)).y + 150);
  return { word, paragraph, drag, dragPages, found };
}

for (const worker of [true, false]) {
  test(`docx ${worker ? 'worker' : 'in-thread'} editor: skipped pages keep layout, accessibility tree and pixels`, async ({ browser }) => {
    test.setTimeout(180_000);
    const { context, page } = await open(browser, worker);
    try {
      if (worker) {
        expect(await page.locator('.paged-editor__page').evaluateAll((pages) =>
          pages.every((element) => getComputedStyle(element).contentVisibility === 'auto'))).toBe(true);
      }
      for (const index of [0, 8, PAGES - 1]) {
        await scrollToPage(page, index);
        const skipped = await state(page, worker);
        await forceVisible(page, true);
        const shown = await state(page, worker);
        await forceVisible(page, false);
        expect(skipped.scrollHeight).toBe(shown.scrollHeight);
        expect(skipped.scrollTop).toBe(shown.scrollTop);
        expect(skipped.pages).toEqual(shown.pages);
        expect(skipped.aria).toBe(shown.aria);
        expect(skipped.text).toEqual(shown.text);
        expect(skipped.text.join(' '), 'page text in the document tree').toContain(`Marker${String(index + 1).padStart(2, '0')} line 1 `);
        expect(skipped.pixels === shown.pixels, `pixels at page ${index + 1}`).toBe(true);
      }
    } finally {
      await context.close();
    }
  });

  test(`docx ${worker ? 'worker' : 'in-thread'} editor: scrolling never jumps as pages enter the viewport`, async ({ browser }) => {
    test.setTimeout(180_000);
    const { context, page } = await open(browser, worker);
    try {
      const steps = await page.evaluate(async () => {
        const first = document.querySelector<HTMLElement>('.canvas-page[data-page-index="0"]')!;
        let scroller = first.parentElement;
        while (scroller && !/(auto|scroll)/.test(getComputedStyle(scroller).overflowY)) scroller = scroller.parentElement;
        const element = scroller!;
        const anchor = () => first.getBoundingClientRect().top - element.getBoundingClientRect().top + element.scrollTop;
        const frame = () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done)));
        const trace: { scrollTop: number; anchor: number; scrollHeight: number }[] = [];
        for (let step = 0; step < 60; step++) {
          element.scrollTop += 300;
          await frame();
          trace.push({ scrollTop: element.scrollTop, anchor: anchor(), scrollHeight: element.scrollHeight });
        }
        return trace;
      });
      const clamp = steps[0]!.scrollHeight;
      for (const [index, step] of steps.entries()) {
        expect(Math.abs(step.anchor - steps[0]!.anchor), `step ${index}`).toBeLessThan(0.01);
        expect(step.scrollHeight, `step ${index}`).toBe(clamp);
        if (index > 0 && steps[index - 1]!.scrollTop < step.scrollHeight - 1100) {
          expect(Math.abs(step.scrollTop - steps[index - 1]!.scrollTop - 300), `step ${index}`).toBeLessThan(1);
        }
      }
    } finally {
      await context.close();
    }
  });
}

test('docx worker editor: selection and find on skipped pages match fully painted pages', async ({ browser }) => {
  test.setTimeout(240_000);
  const { context, page } = await open(browser, true);
  try {
    const skipped = await interactions(page);
    await forceVisible(page, true);
    const shown = await interactions(page);
    expect(skipped.dragPages, 'drag spans the page boundary').toEqual([11, 12]);
    expect(shown.dragPages, 'drag spans the page boundary').toEqual([11, 12]);
    for (const key of ['word', 'paragraph', 'drag', 'found'] as const) {
      expect(skipped[key].length, key).toBeGreaterThan(0);
      expect(skipped[key], key).toEqual(shown[key]);
    }
  } finally {
    await context.close();
  }
});

for (const worker of [false, true]) {
  test(`docx ${worker ? 'worker' : 'in-thread'} editor: the first caret placement leaves a reader scrolling during open where they are`, async ({ browser }) => {
    test.setTimeout(120_000);
    const context = await browser.newContext({ viewport: { width: 1440, height: 2000 } });
    const page = await context.newPage();
    try {
      await page.goto(`/?format=docx&peerless=${worker ? 1 : 0}`);
      let wheeling = true;
      const wheel = (async () => {
        await page.mouse.move(720, 1200);
        while (wheeling) {
          await page.mouse.wheel(0, 40);
          await page.waitForTimeout(16);
        }
      })();
      await page.evaluate(() => {
        const trace: number[] = [];
        (window as unknown as { scrollTrace: number[] }).scrollTrace = trace;
        const tick = () => {
          let scroller = document.querySelector('.canvas-page[data-page-index="0"], .paged-editor__page')?.parentElement ?? null;
          while (scroller && !/(auto|scroll)/.test(getComputedStyle(scroller).overflowY)) scroller = scroller.parentElement;
          if (scroller && scroller.scrollHeight > scroller.clientHeight + 2000 && trace.length < 200) trace.push(scroller.scrollTop);
          requestAnimationFrame(tick);
        };
        requestAnimationFrame(tick);
      });
      await page.locator('input[type=file]').last().setInputFiles({
        name: 'visibility.docx',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        buffer: await longDocument(),
      });
      await expect.poll(() => page.evaluate(() => (window as unknown as { scrollTrace: number[] }).scrollTrace.length),
        { timeout: 60_000 }).toBeGreaterThanOrEqual(60);
      wheeling = false;
      await wheel;
      const trace = await page.evaluate(() => (window as unknown as { scrollTrace: number[] }).scrollTrace);
      expect(trace.filter((top, index) => index > 0 && top < trace[index - 1]!)).toEqual([]);
    } finally {
      await context.close();
    }
  });
}

async function restoreDuringOpen(browser: Browser) {
  const context = await browser.newContext({ viewport: { width: 1440, height: 2000 } });
  const page = await context.newPage();
  try {
    await page.goto('/?format=docx&peerless=0');
    await page.evaluate(() => {
      const state = { restored: false, placedAtRestore: true, trace: [] as number[] };
      (window as unknown as { restore: typeof state }).restore = state;
      const placed = () => !!document.querySelector('[data-testid=yrs-input][data-caret-placed]');
      const tick = () => {
        let scroller = document.querySelector('.canvas-page[data-page-index="0"], .paged-editor__page')?.parentElement ?? null;
        while (scroller && !/(auto|scroll)/.test(getComputedStyle(scroller).overflowY)) scroller = scroller.parentElement;
        if (scroller && !state.restored && scroller.scrollHeight > scroller.clientHeight + 2400) {
          state.placedAtRestore = placed();
          scroller.scrollTop = 2000;
          state.restored = true;
        } else if (scroller && state.restored && state.trace.length < 20_000) {
          state.trace.push(scroller.scrollTop);
        }
        requestAnimationFrame(tick);
      };
      requestAnimationFrame(tick);
    });
    await page.locator('input[type=file]').last().setInputFiles({
      name: 'visibility.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: await longDocument(),
    });
    await expect(page.locator('[data-testid=yrs-input][data-caret-placed]')).toBeAttached({ timeout: 60_000 });
    const placed = await page.evaluate(() => (window as unknown as { restore: { trace: number[] } }).restore.trace.length);
    await expect.poll(() => page.evaluate(() => (window as unknown as { restore: { trace: number[] } }).restore.trace.length),
      { timeout: 60_000 }).toBeGreaterThanOrEqual(placed + 60);
    return await page.evaluate(() => (window as unknown as { restore: { placedAtRestore: boolean; trace: number[] } }).restore);
  } finally {
    await context.close();
  }
}

test('docx in-thread editor: a scroll position the host restores during open survives the first caret placement', async ({ browser }) => {
  test.setTimeout(420_000);
  let raced = false;
  for (let attempt = 0; attempt < 6 && !raced; attempt++) {
    const { placedAtRestore, trace } = await restoreDuringOpen(browser);
    expect(trace.filter((top) => Math.abs(top - 2000) >= 1), `attempt ${attempt + 1}`).toEqual([]);
    raced = !placedAtRestore;
  }
  expect(raced, 'a restore landed before the first caret placement').toBe(true);
});
