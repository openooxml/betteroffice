import { test, expect, type Page } from 'playwright/test';

type Rect = { x: number; y: number; width: number; height: number };
type PageRect = Rect & { pageIndex: number };

interface ZoomRead {
  ok: boolean;
  code: string | null;
  layoutId: string | null;
  zoom: number | null;
  rect: PageRect | null;
  pageRect: Rect | null;
}

type Reads = Record<'held' | 'evented' | 'fresh', ZoomRead>;
type Normalized = { x: number; y: number; width: number; height: number };

interface ZoomGeometryApi {
  ready(): boolean;
  whenLayoutComplete(): Promise<number>;
  read(which: 'held' | 'evented' | 'fresh'): Promise<ZoomRead>;
  setZoom(zoom: number): void;
  setWidth(px: number): void;
  setHidden(hidden: boolean): void;
  editText(): Promise<unknown>;
  events(): { type: string; layoutId: string | null; layoutZoom: number | null; geometryPresent: boolean | null; viewportNull: boolean | null }[];
}

async function operate<R, A = undefined>(page: Page, operation: (arg: A) => Promise<R>, arg?: A): Promise<R> {
  const holder = await page.evaluateHandle<{ run(arg: unknown): Promise<R>; promise?: Promise<R> }>(
    `({ run: ${operation} })`
  );
  try {
    const result = await holder.evaluateHandle((holder, arg) => (holder.promise = holder.run(arg)), arg);
    try {
      return (await result.jsonValue()) as R;
    } finally {
      await result.dispose();
    }
  } finally {
    await holder.dispose();
  }
}

function readAll(page: Page): Promise<Reads> {
  return operate(page, async () => {
    const api = (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry;
    return {
      held: await api.read('held'),
      evented: await api.read('evented'),
      fresh: await api.read('fresh'),
    };
  });
}

function normalized(read: ZoomRead): Normalized | null {
  if (!read.rect || !read.pageRect || !read.zoom) return null;
  return {
    x: (read.rect.x - read.pageRect.x) / read.zoom,
    y: (read.rect.y - read.pageRect.y) / read.zoom,
    width: read.rect.width / read.zoom,
    height: read.rect.height / read.zoom,
  };
}

function closeTo(actual: Normalized | null, expected: Normalized | null) {
  if (!actual || !expected) return false;
  return (['x', 'y', 'width', 'height'] as const).every((key) => Math.abs(actual[key] - expected[key]) <= 1.5);
}

function settled(reads: Reads, zoom: number, baseline: Normalized | null) {
  return (['held', 'evented', 'fresh'] as const).every((which) => {
    const read = reads[which];
    return read.ok && read.zoom === zoom && normalized(read) !== null &&
      (baseline === null || closeTo(normalized(read), baseline));
  });
}

async function open(page: Page, route: string) {
  await page.goto(route === 'in-thread'
    ? '/docx-zoom-geometry.html?engine=in-thread'
    : route === 'legacy-sync'
      ? '/docx-zoom-geometry.html?engine=legacy-sync'
      : '/docx-zoom-geometry.html');
  await expect(page.locator('canvas[data-page-index="0"]')).toBeVisible({ timeout: 120_000 });
  await expect.poll(() => page.evaluate(() =>
    (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.ready()
  ), { timeout: 60_000 }).toBe(true);
  await page.evaluate(async () => {
    const api = (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry;
    await document.fonts.ready;
    await api.whenLayoutComplete();
    await document.fonts.ready;
  });
}

async function pollReads(page: Page, zoom: number, baseline: Normalized | null): Promise<Reads> {
  const deadline = Date.now() + 10_000;
  let reads = await readAll(page);
  while (!settled(reads, zoom, baseline) && Date.now() < deadline) {
    await page.waitForTimeout(100);
    reads = await readAll(page);
  }
  return reads;
}

async function eventMark(page: Page): Promise<number> {
  return page.evaluate(() =>
    (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.events().length);
}

async function lastLayoutId(page: Page): Promise<string | null> {
  const events = await page.evaluate(() =>
    (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.events());
  return events.filter((event) => event.type === 'layout-change').at(-1)?.layoutId ?? null;
}

async function waitForNewLayout(page: Page, route: string, previous: string | null) {
  const deadline = Date.now() + 10_000;
  let current = await lastLayoutId(page);
  while (current === previous && Date.now() < deadline) {
    await page.waitForTimeout(100);
    current = await lastLayoutId(page);
  }
  expect(current, `${route} edit layout id`).not.toBe(previous);
}

async function nullViewportsSince(page: Page, since: number): Promise<number> {
  const events = await page.evaluate(() =>
    (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.events());
  return events.slice(since).filter((event) => event.type === 'viewport-change' && event.viewportNull === true).length;
}

async function frames(page: Page, count: number) {
  await page.evaluate(async (total) => {
    for (let i = 0; i < total; i++) {
      await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
    }
  }, count);
}

async function assertStep(page: Page, route: string, step: string, zoom: number, baseline: Normalized, since = 0, noNullViewports = false) {
  const reads = await pollReads(page, zoom, baseline);
  const nullViewports = await nullViewportsSince(page, since);
  console.log(`ZG ${route} ${step} held=${reads.held.ok ? 'ok' : reads.held.code ?? 'null'} evented=${reads.evented.ok ? 'ok' : reads.evented.code ?? 'null'} fresh=${reads.fresh.ok ? 'ok' : reads.fresh.code ?? 'null'} nullViewports=${nullViewports}`);
  if (noNullViewports) expect(nullViewports, `${route} ${step} nullViewports`).toBe(0);
  for (const which of ['held', 'evented', 'fresh'] as const) {
    const read = reads[which];
    expect(read.ok, `${route} ${step} ${which}`).toBe(true);
    expect(read.zoom, `${route} ${step} ${which} zoom`).toBe(zoom);
    const value = normalized(read);
    expect(value, `${route} ${step} ${which} normalized`).not.toBeNull();
    for (const key of ['x', 'y', 'width', 'height'] as const) {
      expect(Math.abs(value![key] - baseline[key]), `${route} ${step} ${which} ${key}`).toBeLessThanOrEqual(1.5);
    }
  }
  return reads;
}

async function baselineAtZoomOne(page: Page, route: string) {
  const initial = await pollReads(page, 1, null);
  const base = normalized(initial.held) ?? normalized(initial.fresh);
  if (!base) throw new Error(`${route}: no baseline geometry at zoom 1`);
  const checked = await pollReads(page, 1, base);
  const nullViewports = await nullViewportsSince(page, 0);
  console.log(`ZG ${route} baseline held=${checked.held.ok ? 'ok' : checked.held.code ?? 'null'} evented=${checked.evented.ok ? 'ok' : checked.evented.code ?? 'null'} fresh=${checked.fresh.ok ? 'ok' : checked.fresh.code ?? 'null'} nullViewports=${nullViewports}`);
  for (const which of ['held', 'evented', 'fresh'] as const) {
    expect(checked[which].ok, `${route} baseline ${which}`).toBe(true);
    expect(checked[which].zoom, `${route} baseline ${which} zoom`).toBe(1);
    expect(closeTo(normalized(checked[which]), base), `${route} baseline ${which} normalized`).toBe(true);
  }
  return base;
}

async function setZoom(page: Page, zoom: number) {
  await page.evaluate((value) =>
    (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.setZoom(value), zoom);
}

for (const route of ['in-thread', 'worker', 'legacy-sync'] as const) {
  test(`held geometry survives zoom 1 to 1.5 (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const since = await eventMark(page);
    await setZoom(page, 1.5);
    await assertStep(page, route, 'zoom-1-to-1.5', 1.5, baseline, since, route !== 'worker');
  });

  test(`held geometry survives zoom there and back (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const since = await eventMark(page);
    await setZoom(page, 1.5);
    await frames(page, 1);
    await setZoom(page, 1);
    await assertStep(page, route, 'there-and-back', 1, baseline, since, route !== 'worker');
  });
}

for (const route of ['in-thread', 'worker'] as const) {
  test(`held geometry survives zoom 1.5 to 0.75 (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const firstSince = await eventMark(page);
    await setZoom(page, 1.5);
    await assertStep(page, route, 'zoom-to-1.5-first', 1.5, baseline, firstSince, route === 'in-thread');
    const secondSince = await eventMark(page);
    await setZoom(page, 0.75);
    await assertStep(page, route, 'zoom-1.5-to-0.75', 0.75, baseline, secondSince, route === 'in-thread');
  });

  test(`held geometry survives two zooms in one tick (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const since = await eventMark(page);
    await page.evaluate(() => {
      const api = (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry;
      api.setZoom(1.5);
      api.setZoom(0.9);
    });
    await assertStep(page, route, 'two-zooms-one-tick', 0.9, baseline, since, route === 'in-thread');
  });

  test(`held geometry survives a container width change (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const beforePageRect = (await readAll(page)).held.pageRect;
    const since = await eventMark(page);
    await page.evaluate(() =>
      (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.setWidth(680));
    await frames(page, 2);
    const reads = await assertStep(page, route, 'width-change', 1, baseline, since);
    const afterPageRect = reads.held.pageRect;
    expect(beforePageRect !== null && afterPageRect !== null &&
      (afterPageRect.x !== beforePageRect.x || afterPageRect.width !== beforePageRect.width),
      `${route} width-change pageRect`).toBe(true);
  });

  test(`held geometry survives hidden and shown (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const since = await eventMark(page);
    await page.evaluate(() =>
      (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.setHidden(true));
    await page.waitForTimeout(300);
    await page.evaluate(() =>
      (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.setHidden(false));
    await frames(page, 2);
    await assertStep(page, route, 'hidden-shown', 1, baseline, since);
  });

  test(`held geometry survives hidden then zoom then shown (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const since = await eventMark(page);
    await page.evaluate(() => {
      const api = (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry;
      api.setHidden(true);
      api.setZoom(1.5);
    });
    await page.waitForTimeout(300);
    await page.evaluate(() =>
      (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.setHidden(false));
    await assertStep(page, route, 'hidden-zoom-shown', 1.5, baseline, since);
  });

  test(`held geometry survives scroll to the last page and back then zoom (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const since = await eventMark(page);
    await page.evaluate(() => {
      const scroller = document.querySelector<HTMLElement>('.docx-editor__scroll-container');
      if (scroller) scroller.scrollTop = scroller.scrollHeight;
    });
    await page.waitForTimeout(500);
    await page.evaluate(() => {
      const scroller = document.querySelector<HTMLElement>('.docx-editor__scroll-container');
      if (scroller) scroller.scrollTop = 0;
    });
    await page.waitForTimeout(300);
    await setZoom(page, 1.5);
    await assertStep(page, route, 'scroll-last-back-zoom', 1.5, baseline, since);
  });

  test(`held geometry survives an edit (${route})`, async ({ page }) => {
    await open(page, route);
    const baseline = await baselineAtZoomOne(page, route);
    const since = await eventMark(page);
    const layoutBefore = await lastLayoutId(page);
    const edited = await operate(page, async () =>
      (window as unknown as { __zoomGeometry: ZoomGeometryApi }).__zoomGeometry.editText()) as { ok?: unknown; applied?: unknown };
    expect(edited.ok, `${route} edit ok`).toBe(true);
    expect(edited.applied, `${route} edit applied`).toBe(true);
    await waitForNewLayout(page, route, layoutBefore);
    await assertStep(page, route, 'edit', 1, baseline, since);
  });
}
