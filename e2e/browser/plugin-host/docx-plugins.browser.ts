import { test, expect, type Page } from 'playwright/test';
import { selectionClock } from './selection-clock';
import JSZip from 'jszip';
import { placeFloating } from '@betteroffice/shared/plugin-host/floatingPlacement';

type ProbeRect = { x: number; y: number; width: number; height: number };
type ProbeEvent = { type: string; focused?: boolean; source?: string; viewport?: ProbeRect | null };
type ProbeAnchor = { ok: true; rects: ProbeRect[] } | { ok: false; failure: { code: string } };
interface DocxProbe {
  editor: {
    readParagraphs(request: unknown): Promise<{ ok: true; version: string; paragraphs: { paraId: string; text: string }[] } | { ok: false }>;
    readSelectionInfo(): Promise<{ selectedText?: string } | null>;
    flushPendingInput(): Promise<void>;
  };
  geometry: {
    readAnchorGeometries(targets: unknown[]): Promise<ProbeAnchor[]>;
    getAnchorGeometry(target: unknown): ProbeAnchor;
  };
}

let peerless = false;

async function open(page: Page, query = peerless ? '/?peerless=1' : '/') {
  await page.goto(query);
  await expect(page.locator('canvas[data-page-index="0"]')).toBeVisible({ timeout: 120_000 });
  await expect(page.locator('[data-probe-page="0"]')).toBeAttached({ timeout: 60_000 });
  if (await page.locator('.canvas-pages__column').count() === 0) return;
  await expect(page.locator('[data-testid="probe-card"]').first()).toBeVisible({ timeout: 60_000 });
  await expect.poll(() => page.evaluate(() => {
    const column = document.querySelector<HTMLElement>('.canvas-pages__column')!;
    return !!column.style.transform && column.getAnimations().length === 0;
  }), { timeout: 10_000 }).toBe(true);
}

// Chromium's inspector holds an awaited promise weakly: a GC after it settles but before the reply
// fails the call ("Promise was collected", reported as a navigation). The holder keeps it reachable.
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

async function offsets(page: Page) {
  return page.evaluate(() => {
    const canvas = document.querySelector('canvas[data-page-index="0"]')?.getBoundingClientRect();
    const box = document.querySelector('[data-probe-page="0"]')?.getBoundingClientRect();
    if (!canvas || !box) return [Infinity];
    return [
      box.left - canvas.left,
      box.top - canvas.top,
      box.width - canvas.width,
      box.height - canvas.height,
    ].map((value) => Math.abs(value));
  });
}

for (const engine of ['legacy', 'worker'] as const) {
  test(`a plugin panel gesture clears formatting (${engine})`, async ({ page }) => {
    await page.goto(engine === 'worker' ? '/?peerless=1' : '/?engine=legacy');
    await expect(page.locator('canvas[data-page-index="0"]')).toBeVisible({ timeout: 120_000 });
    await expect(page.locator('[data-probe-page="0"]')).toBeAttached({ timeout: 60_000 });
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Gesture text</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>');
    const bytes = [...await zip.generateAsync({ type: 'uint8array' })];
    type GestureProbe = { __probe: {
      mutation: unknown;
      nestedMutations: unknown[];
      nativeClick: boolean | null;
      runMutation(): Promise<unknown>;
      editor: {
        loadDocumentBuffer(buffer: ArrayBuffer): Promise<void>;
        readParagraphs(request: { view: 'accepted' }): Promise<{ version: string }>;
        commands: { getState(id: string): { active?: boolean | 'mixed' } };
      };
    } };
    await operate(page, (data) => (window as unknown as GestureProbe).__probe.editor
      .loadDocumentBuffer(Uint8Array.from(data).buffer), bytes);
    const input = page.locator(engine === 'worker' ? '.paged-editor__input' : '[data-testid="yrs-input"]');
    await input.focus();
    await input.press('ControlOrMeta+Home');
    await input.press('ControlOrMeta+Shift+ArrowRight');
    const state = () => operate(page, async () => {
      const editor = (window as unknown as GestureProbe).__probe.editor;
      return { version: (await editor.readParagraphs({ view: 'accepted' })).version,
        bold: editor.commands.getState('bold').active };
    });
    await expect.poll(async () => (await state()).bold).toBe(true);
    const before = await state();
    await expect(page.getByTestId('probe-mutation')).toHaveAttribute('data-version', before.version);
    await page.getByTestId('probe-mutation').click();
    await expect.poll(() => page.evaluate(() =>
      (window as unknown as GestureProbe).__probe.mutation)).toMatchObject({ ok: true, status: 'executed' });
    expect(await page.evaluate(() => (window as unknown as GestureProbe).__probe.nativeClick)).toBe(true);
    await expect.poll(async () => (await state()).bold).toBe(false);
    expect((await state()).version).not.toBe(before.version);
    const after = await state();
    expect(await operate(page, () => (window as unknown as GestureProbe).__probe.runMutation()))
      .toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
    expect(await state()).toEqual(after);
    await page.getByTestId('probe-nested-mutations').click();
    await expect.poll(() => page.evaluate(() =>
      (window as unknown as GestureProbe).__probe.nestedMutations)).toMatchObject([
      { ok: false, failure: { code: 'unsupported-policy' } },
      { ok: false, failure: { code: 'unsupported-policy' } },
    ]);
    expect(await state()).toEqual(after);
    await page.getByTestId('probe-timer-mutation').click();
    await expect.poll(() => page.evaluate(() =>
      (window as unknown as GestureProbe).__probe.mutation)).toMatchObject({
      ok: false, failure: { code: 'unsupported-policy' },
    });
    expect(await state()).toEqual(after);
  });
}

for (const mode of ['hybrid', 'peerless'] as const) {
  test.describe(mode, () => {
    test.beforeEach(() => { peerless = mode === 'peerless'; });
test('double-click settles once, preserves the word and anchors to its painted box', async ({ page }) => {
  await open(page);
  const word = await operate(page, async () => {
    const probe = (window as unknown as { __probe: DocxProbe }).__probe;
    const read = await probe.editor.readParagraphs({ story: 'body', view: 'accepted' });
    if (!read.ok) throw new Error('Paragraph read failed');
    const paragraph = read.paragraphs.find((value) => /[A-Za-z]{3,}/.test(value.text))!;
    const match = /[A-Za-z]{3,}/.exec(paragraph.text)!;
    const [result] = await probe.geometry.readAnchorGeometries([{ kind: 'range', version: read.version,
      range: { story: 'body', view: 'accepted', start: { paraId: paragraph.paraId, offset: match.index },
        end: { paraId: paragraph.paraId, offset: match.index + match[0].length } } }]);
    if (!result?.ok || !result.rects[0]) throw new Error('Word has no painted box');
    const rect = result.rects[0];
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    return { text: match[0], x: layer.left + rect.x, y: layer.top + rect.y, width: rect.width, height: rect.height };
  });
  await page.waitForTimeout(400);
  await page.evaluate(() => { (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events = []; });
  await page.mouse.dblclick(word.x + word.width / 2, word.y + word.height / 2);
  const events = () => page.evaluate(() => (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events
    .filter((event) => event.type === 'selection-settle'));
  await expect.poll(async () => (await events()).length).toBe(1);
  await page.waitForTimeout(400);
  expect(await events()).toMatchObject([{ source: 'pointer' }]);
  expect(await events()).toHaveLength(1);
  const selected = await operate(page, async () => {
    const probe = (window as unknown as { __probe: DocxProbe }).__probe;
    return (await probe.editor.readSelectionInfo())?.selectedText;
  });
  expect(selected?.trim()).toBe(word.text);
  const rects = await page.evaluate(() => {
    const geometry = (window as unknown as { __probe: DocxProbe }).__probe.geometry;
    const result = geometry.getAnchorGeometry({ kind: 'selection' });
    if (!result.ok) throw new Error(result.failure.code);
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    return result.rects.map((rect) => ({ x: layer.left + rect.x, y: layer.top + rect.y, width: rect.width, height: rect.height }));
  });
  expect(rects.some((rect) => rect.x <= word.x + 1.5 && rect.y <= word.y + 1.5 &&
    rect.x + rect.width >= word.x + word.width - 1.5 && rect.y + rect.height >= word.y + word.height - 1.5)).toBe(true);
  const highlight = page.locator('[data-testid^="selection-rect-"], [data-docx-worker-editor] div[aria-hidden="true"][style*="rgba(59, 130, 246, 0.25)"]').first();
  await expect(highlight).toBeVisible();
  const painted = (await highlight.boundingBox())!;
  expect(rects.some((rect) => rect.x <= painted.x + 1.5 && rect.y <= painted.y + 1.5 &&
    rect.x + rect.width >= painted.x + painted.width - 1.5 && rect.y + rect.height >= painted.y + painted.height - 1.5)).toBe(true);
});

test('an in-thread range anchor matches the painted word from open through settle and relayout', async ({ page }) => {
  await open(page);
  const word = await operate(page, async () => {
    const probe = (window as unknown as { __probe: DocxProbe & { events: ProbeEvent[] } }).__probe;
    const editor = (window as unknown as LooseProbe).__probe.editor;
    const read = await probe.editor.readParagraphs({ story: 'body', view: 'accepted' });
    if (!read.ok) throw new Error('Paragraph read failed');
    const paragraph = read.paragraphs.find(value => /[A-Za-z]{3,}/.test(value.text))!;
    const match = /[A-Za-z]{3,}/.exec(paragraph.text)!;
    const target = { kind: 'range', version: read.version,
      range: { story: 'body', view: 'accepted', start: { paraId: paragraph.paraId, offset: match.index },
        end: { paraId: paragraph.paraId, offset: match.index + match[0].length } } };
    const sample = async (label: string) => {
      type Answer = Awaited<ReturnType<typeof probe.geometry.readAnchorGeometries>>[number] | undefined;
      const deadline = performance.now() + 5_000;
      let waitedFrames = 0;
      let result: Answer;
      for (;;) {
        [result] = await probe.geometry.readAnchorGeometries([target]);
        if (result?.ok || result?.failure.code !== 'layout-unavailable' || performance.now() > deadline) break;
        waitedFrames += 1;
        await new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
      }
      if (!result?.ok || !result.rects[0]) {
        throw new Error(`${label}: word has no painted box (${result && !result.ok ? result.failure.code : 'no rect'})`);
      }
      const { layoutId, version } = result as typeof result & { layoutId: string; version: string };
      return { label, rect: result.rects[0], layoutId, version, waitedFrames,
        layoutEvents: probe.events.filter(event => event.type === 'layout-change').length };
    };
    const t0 = await sample('t0-open');
    await document.fonts.ready;
    await editor.whenLayoutComplete({ timeoutMs: 60_000 });
    const t1 = await sample('t1-settled');
    for (const zoom of [1.5, 1]) {
      editor.setZoom(zoom);
      await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
      await editor.whenLayoutComplete({ timeoutMs: 60_000 });
    }
    const t2 = await sample('t2-relayout');
    return { text: match[0], reads: [t0, t1, t2] };
  });
  const point = await page.evaluate(rect => {
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    return { x: layer.left + rect.x, y: layer.top + rect.y + rect.height / 2, width: rect.width };
  }, word.reads[2]!.rect);
  await page.mouse.move(point.x + 0.1, point.y);
  await page.mouse.down();
  await page.mouse.move(point.x + point.width - 0.1, point.y, { steps: 8 });
  await page.mouse.up();
  const selected = await operate(page, async () => {
    const { editor } = (window as unknown as { __probe: DocxProbe }).__probe;
    await editor.flushPendingInput();
    return (await editor.readSelectionInfo())?.selectedText;
  });
  const highlight = page.locator('[data-testid^="selection-rect-"], [data-docx-worker-editor] div[aria-hidden="true"][style*="rgba(59, 130, 246, 0.25)"]').first();
  await highlight.waitFor({ state: 'visible' });
  const painted = await highlight.evaluate(element => {
    const rect = element.getBoundingClientRect();
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    return { x: rect.left - layer.left, y: rect.top - layer.top, width: rect.width, height: rect.height };
  });
  const coordinates = ['x', 'y', 'width', 'height'] as const;
  const distance = (a: ProbeRect, b: ProbeRect) => Math.max(...coordinates.map(key => Math.abs(a[key] - b[key])));
  console.log('ANCHOR-WAIT ' + JSON.stringify(word.reads.map(read => ({ label: read.label, waitedFrames: read.waitedFrames }))));
  for (const read of word.reads) expect(read.waitedFrames, `${read.label} waited on a superseded context`).toBeLessThanOrEqual(6);
  expect(distance(word.reads[0]!.rect, painted), JSON.stringify(word.reads)).toBeLessThanOrEqual(1);
  expect(selected).toBe(word.text);
  for (const read of word.reads.slice(1)) {
    expect(distance(read.rect, painted), read.label).toBeLessThanOrEqual(1);
  }
  for (let index = 1; index < word.reads.length; index += 1) {
    const previous = word.reads[index - 1]!;
    const next = word.reads[index]!;
    expect(distance(previous.rect, next.rect), `${previous.label} -> ${next.label}`).toBeLessThanOrEqual(1);
    if (coordinates.some(key => previous.rect[key] !== next.rect[key])) {
      expect(next.layoutId !== previous.layoutId || next.version !== previous.version,
        JSON.stringify({ previous, next })).toBe(true);
      expect(next.layoutEvents, JSON.stringify({ previous, next })).toBeGreaterThan(previous.layoutEvents);
    }
  }
});

test('T22: triple click then shift-arrow each settle once with current selection geometry', async ({ page }) => {
  await page.addInitScript({ content: `window.__selectionClock = (${selectionClock.toString()})();` });
  await open(page);
  const tick = (ms: number) => page.evaluate(async value => {
    await (window as unknown as { __selectionClock: { tick(ms: number): Promise<void> } }).__selectionClock.tick(value);
  }, ms);
  await tick(350);
  await page.evaluate(() => { (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events = []; });
  const position = await operate(page, async () => {
    const probe = (window as unknown as { __probe: DocxProbe }).__probe;
    const read = await probe.editor.readParagraphs({ story: 'body', view: 'accepted' });
    if (!read.ok) throw new Error('Paragraph read failed');
    const paragraph = read.paragraphs.find(candidate => candidate.text.length > 4)!;
    const [result] = await probe.geometry.readAnchorGeometries([{ kind: 'range', version: read.version,
      range: { story: 'body', view: 'accepted', start: { paraId: paragraph.paraId, offset: 0 }, end: { paraId: paragraph.paraId, offset: 4 } } }]);
    if (!result?.ok || !result.rects[0]) throw new Error('No text box');
    const box = result.rects[0];
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    return { x: layer.left + box.x + box.width / 2, y: layer.top + box.y + box.height / 2 };
  });
  await page.mouse.click(position.x, position.y, { clickCount: 3 });
  const events = () => page.evaluate(() => (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events.filter(event => event.type === 'selection-settle'));
  const ready = () => operate(page, async () => {
    const probe = (window as unknown as { __probe: DocxProbe }).__probe;
    await probe.editor.flushPendingInput();
    const [anchor] = await probe.geometry.readAnchorGeometries([{ kind: 'selection' }]);
    return { anchor, text: (await probe.editor.readSelectionInfo())?.selectedText };
  });
  const triple = await ready();
  expect(triple.anchor).toMatchObject({ ok: true });
  expect(triple.text!.length).toBeGreaterThan(4);
  await tick(349);
  expect(await events()).toHaveLength(0);
  await tick(1);
  await expect.poll(async () => (await events()).length).toBe(1);
  expect(await events()).toMatchObject([{ source: 'pointer' }]);
  await page.evaluate(() => { (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events = []; });
  await page.keyboard.press('Shift+ArrowLeft');
  const extended = await ready();
  expect(extended.text).not.toBe(triple.text);
  expect(extended.anchor).toMatchObject({ ok: true });
  await tick(349);
  expect(await events()).toHaveLength(0);
  await tick(1);
  await expect.poll(async () => (await events()).length).toBe(1);
  expect(await events()).toMatchObject([{ source: 'keyboard' }]);
  await tick(700);
  expect(await events()).toHaveLength(1);
});

test('document focus excludes the plugin panel', async ({ page }) => {
  await open(page);
  const events = () => page.evaluate(() =>
    (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events
      .filter((event) => event.type === 'focus-change'));
  await page.getByTestId('probe-input').click();
  await page.evaluate(() => {
    (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events = [];
  });
  await page.locator('.canvas-page[data-page-index="0"]').click({ position: { x: 100, y: 100 } });
  await expect.poll(async () => (await events()).at(-1)?.focused).toBe(true);
  await page.getByTestId('probe-input').click();
  await expect.poll(async () => (await events()).at(-1)?.focused).toBe(false);
  expect((await events()).map((event) => event.focused)).toEqual([true, false]);
});

test('scrolling moves the viewport in overlay pixels', async ({ page }) => {
  await open(page);
  const viewport = () => page.evaluate(() =>
    (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events
      .filter((event) => event.type === 'viewport-change' && event.viewport !== null).at(-1));
  await expect.poll(viewport).toMatchObject({ type: 'viewport-change' });
  const before = (await viewport())!;
  if (before.type !== 'viewport-change') throw new Error('Missing viewport');
  const scroller = page.locator('.docx-editor__scroll-container');
  await scroller.evaluate((element) => element.scrollBy(0, 180));
  await expect.poll(async () => {
    const next = await viewport();
    return next?.type === 'viewport-change' ? next.viewport?.y : null;
  }).toBeGreaterThan(before.viewport!.y);
});

test('managed overlays land on the rendered pages at every zoom', async ({ page }) => {
  await open(page);
  await expect(page.getByTestId('probe-card')).toBeVisible();
  for (const zoom of [0.5, 1, 2]) {
    await page.evaluate(
      (value) =>
        (
          window as unknown as { __probe: { editor: { setZoom(zoom: number): void } } }
        ).__probe.editor.setZoom(value),
      zoom
    );
    await expect
      .poll(async () => Math.max(...(await offsets(page))), { timeout: 30_000 })
      .toBeLessThan(1.5);
    const width = await page.evaluate(
      () => document.querySelector('[data-probe-page="0"]')!.getBoundingClientRect().width
    );
    expect(width).toBeGreaterThan(100 * zoom);
  }
});

test('after an edit, overlays and sidebar cards follow the new version; cards keep their state', async ({
  page,
}) => {
  await open(page);
  const card = page.getByTestId('probe-card');
  await expect(card).toBeVisible();
  await card.click();
  await expect(card).toHaveAttribute('data-clicks', '1');
  const before = await card.getAttribute('data-version');
  await page.getByTestId('probe-append').click();
  await expect(card).not.toHaveAttribute('data-version', before!);
  const version = await operate(page, async () => {
    const editor = (
      window as unknown as {
        __probe: {
          editor: { readParagraphs(request: { view: 'accepted' }): Promise<{ version: string }> };
        };
      }
    ).__probe.editor;
    return (await editor.readParagraphs({ view: 'accepted' })).version;
  });
  await expect(card).toHaveAttribute('data-version', version);
  await expect(card).toHaveAttribute('data-clicks', '1');
  await expect
    .poll(async () => Math.max(...(await offsets(page))), { timeout: 30_000 })
    .toBeLessThan(1.5);
});

test('navigation scrolls the paragraph into view and reports success', async ({ page }) => {
  await open(page);
  const scroller = page.locator('.docx-editor__scroll-container');
  const before = await scroller.evaluate((element) => element.scrollTop);
  await page.getByTestId('probe-navigate').click();
  await expect
    .poll(() =>
      page.evaluate(
        () => (window as unknown as { __probe: { navigation: unknown } }).__probe.navigation
      )
    )
    .toEqual({ ok: true });
  await expect
    .poll(() => scroller.evaluate((element) => element.scrollTop))
    .toBeGreaterThan(before);
});

test('navigation keeps the selection unless focus is requested', async ({ page }) => {
  await open(page);
  const paragraphs = () => operate(page, async () =>
    (await (window as unknown as LooseProbe).__probe.editor.readParagraphs({ view: 'accepted' })).paragraphs);
  const text = async (paraId: string) => (await paragraphs()).find(paragraph => paragraph.paraId === paraId)?.text;
  const navigate = async (id: string) => {
    await page.evaluate(() => { (window as unknown as { __probe: { navigation: unknown } }).__probe.navigation = null; });
    await page.getByTestId(id).click();
    await expect.poll(() => page.evaluate(() => (window as unknown as { __probe: { navigation: unknown } }).__probe.navigation)).toEqual({ ok: true });
  };
  const before = await paragraphs();
  const origin = before[0]!;
  const destination = before.filter(paragraph => paragraph.text.trim()).at(-1)!;
  expect(destination.paraId).not.toBe(origin.paraId);
  await page.evaluate(() => (window as unknown as LooseProbe).__probe.editor.focus());
  await page.keyboard.press('ControlOrMeta+Home');
  await navigate('probe-navigate');
  await page.evaluate(() => (window as unknown as LooseProbe).__probe.editor.focus());
  await page.keyboard.type('Q7');
  await expect.poll(() => text(origin.paraId)).toBe(`Q7${origin.text}`);
  expect(await text(destination.paraId)).toBe(destination.text);
  await navigate('probe-navigate-focus');
  await page.keyboard.type('R8');
  await expect.poll(() => text(destination.paraId)).toBe(`R8${destination.text}`);
  expect(await text(origin.paraId)).toBe(`Q7${origin.text}`);
});

test('navigation builds and reaches a paragraph on an unresident page', async ({ page }) => {
  await open(page);
  const filled = await operate(page, async () => {
    const { editor } = (window as unknown as LooseProbe).__probe;
    const read = await editor.readParagraphs({ view: 'accepted' });
    return editor.applyEdits({ expectVersion: read.version, steps: [{ op: 'insertParagraphs',
      target: { story: 'body', paraId: read.paragraphs.at(-1)!.paraId }, at: 'end',
      paragraphs: Array.from({ length: 100 }, (_, index) => ({ text: `Paragraph ${index + 1} needs a later resident page.` })) }] });
  });
  expect(filled).toMatchObject({ ok: true, applied: true });
  // Wait for the probe plugin's async document-change read to update its panel state.
  await expect(page.getByTestId('probe-card')).toHaveAttribute('data-version', (filled as { version: string }).version);
  await page.getByTestId('probe-navigate').click();
  await expect.poll(() => page.evaluate(() => (window as unknown as { __probe: { navigation: unknown } }).__probe.navigation)).toEqual({ ok: true });
  await expect.poll(() => page.locator('.docx-editor__scroll-container').evaluate(element => element.scrollTop)).toBeGreaterThan(1000);
});

test('dock tabs work by keyboard, and narrow docks open panels as drawers', async ({ page }) => {
  await open(page);
  const dock = page.getByTestId('plugin-dock-right');
  const probeTab = dock.getByRole('tab', { name: 'Probe' });
  const secondTab = dock.getByRole('tab', { name: 'Second' });
  await probeTab.focus();
  await page.keyboard.press('ArrowRight');
  await expect(secondTab).toBeFocused();
  await expect(secondTab).toHaveAttribute('aria-selected', 'true');
  await expect(page.getByTestId('second-panel')).toBeVisible();
  const collapse = dock.getByRole('button', { name: 'Collapse Second' });
  await collapse.focus();
  await page.keyboard.press('Enter');
  await expect(page.getByTestId('second-panel')).toBeHidden();
  await page.keyboard.press('Enter');
  await expect(page.getByTestId('second-panel')).toBeVisible();

  await page.setViewportSize({ width: 520, height: 900 });
  await expect(page.getByTestId('second-panel')).toBeHidden();
  await secondTab.focus();
  await page.keyboard.press('Enter');
  const drawer = page.getByTestId('plugin-drawer-right');
  await expect(drawer).toBeVisible();
  await expect(drawer).toBeFocused();
  await expect(page.getByTestId('second-panel')).toBeVisible();
  const box = (await drawer.boundingBox())!;
  expect(box.x).toBeGreaterThanOrEqual(0);
  await page.keyboard.press('Escape');
  await expect(drawer).toBeHidden();
  await expect(secondTab).toBeFocused();
});

test('plugin toolbar commands work by pointer, shortcut and the keyboard overflow menu', async ({
  page,
}) => {
  await page.setViewportSize({ width: 1600, height: 1000 });
  await open(page);
  const marks = () =>
    page.evaluate(() => (window as unknown as { __probe: { marks: number } }).__probe.marks);
  const bar = page.getByTestId('formatting-bar');
  await bar.getByRole('button', { name: 'Probe mark' }).click();
  await expect.poll(marks).toBe(1);

  await page
    .locator('.canvas-page')
    .first()
    .click({ position: { x: 150, y: 150 } });
  await expect(page.locator(peerless ? '.paged-editor__input' : '[data-testid=yrs-input]')).toBeFocused();
  await page.keyboard.press('ControlOrMeta+Alt+Shift+P');
  await expect.poll(marks).toBe(2);

  await page.setViewportSize({ width: 360, height: 800 });
  const more = bar.getByTestId('toolbar-more');
  await expect(more).toBeVisible();
  await more.focus();
  await page.keyboard.press('ArrowDown');
  const menu = page.getByRole('menu', { name: 'More actions' });
  await expect(menu).toBeVisible();
  await page.keyboard.press('End');
  await expect(page.locator(':focus')).toHaveAttribute('data-label', 'Probe mark');
  await page.keyboard.press('Enter');
  await expect(menu).toBeHidden();
  await expect(more).toBeFocused();
  await expect.poll(marks).toBe(3);
});

test('the gesture wrapper adds no box around a sidebar card and keeps its size and scrolling', async ({ page }) => {
  await open(page);
  await expect(page.getByTestId('probe-card')).toBeVisible();
  const layout = await page.getByTestId('probe-card').evaluate((button) => {
    const wrapper = button.closest<HTMLElement>('[data-plugin-activation]')!;
    const slot = wrapper.parentElement!;
    const card = wrapper.firstElementChild as HTMLElement;
    card.style.width = '100%';
    card.style.boxSizing = 'border-box';
    card.style.maxHeight = '40px';
    card.style.overflow = 'auto';
    const tall = document.createElement('div');
    tall.style.height = '400px';
    card.appendChild(tall);
    card.scrollTop = 120;
    return {
      display: getComputedStyle(wrapper).display,
      boxes: wrapper.getClientRects().length,
      cardWidth: card.getBoundingClientRect().width,
      slotWidth: slot.getBoundingClientRect().width,
      cardHeight: card.getBoundingClientRect().height,
      scrollTop: card.scrollTop,
    };
  });
  expect(layout.display).toBe('contents');
  expect(layout.boxes).toBe(0);
  expect(layout.cardWidth).toBeCloseTo(layout.slotWidth, 1);
  expect(layout.cardHeight).toBeLessThanOrEqual(40);
  expect(layout.scrollTop).toBe(120);
});

test('sidebar cards make room for comments and start afresh after replacement', async ({
  page,
}) => {
  await open(page);
  const card = page.getByTestId('probe-card');
  await expect(card).toBeVisible();
  await operate(page, async (worker) => {
    const editor = (
      window as unknown as {
        __probe: {
          editor: {
            readParagraphs(request: {
              view: 'accepted';
            }): Promise<{ paragraphs: { paraId: string; text: string }[] }>;
            addComment(options: { paraId: string; text: string; author: string }): number | null;
            insertComment(options: { paraId: string; text: string; author: string }): Promise<number | null>;
          };
        };
      }
    ).__probe.editor;
    const read = await editor.readParagraphs({ view: 'accepted' });
    const first = read.paragraphs.find((paragraph) => paragraph.text.trim().length > 0)!;
    const options = { paraId: first.paraId, text: 'Collision note', author: 'Probe' };
    if (worker) await editor.insertComment(options);
    else editor.addComment(options);
  }, peerless);
  const comment = page.locator('.docx-unified-sidebar').getByText('Collision note');
  await expect(comment).toBeVisible();
  await expect
    .poll(async () => {
      const a = await card.boundingBox();
      const b = await comment.boundingBox();
      if (!a || !b) return false;
      return a.y + a.height <= b.y || b.y + b.height <= a.y;
    })
    .toBe(true);

  await card.click();
  await expect(card).toHaveAttribute('data-expanded', 'true');
  await expect(card).toHaveAttribute('data-clicks', '1');
  const before = await card.getAttribute('data-version');
  await operate(page, () =>
    (window as unknown as { __probe: { reload(): Promise<void> } }).__probe.reload()
  );
  await expect(card).toBeVisible({ timeout: 60_000 });
  await expect(card).not.toHaveAttribute('data-version', before!);
  await expect(card).toHaveAttribute('data-expanded', 'false');
  await expect(card).toHaveAttribute('data-clicks', '0');
});

interface PointHit {
  position: number;
  pageIndex: number;
  region: string;
  version: string;
  layoutId?: string;
  target: {
    kind: 'range';
    story: string;
    start: { paraId: string; offset: number };
    end: { paraId: string; offset: number };
    view: 'accepted';
  };
}

interface LooseProbe {
  __probe: {
    editor: {
      setZoom(zoom: number): void;
      focus(): void;
      readParagraphs(request: {
        story?: string;
        view: 'accepted';
      }): Promise<{ version: string; paragraphs: { paraId: string; text: string }[] }>;
      applyEdits(request: { expectVersion: string; steps: unknown[] }): Promise<unknown>;
      whenLayoutComplete(options?: { timeoutMs?: number }): Promise<number>;
      getPositionAtPoint(clientX: number, clientY: number): PointHit | null;
      readPositionAtPoint(clientX: number, clientY: number): Promise<PointHit | null>;
      readSelectionInfo(): Promise<{ paraId: string; before: string } | null>;
      getEditorRef(): {
        getYrsSession(): { selection(): { head: unknown } | null };
        displayPositionToYrsLoc(hit: PointHit): unknown;
      };
    };
    geometry: {
      layout: { version: string; pageCount: number };
      getPositionAtPoint(clientX: number, clientY: number): PointHit | null;
      readPositionAtPoint(clientX: number, clientY: number): Promise<PointHit | null>;
      readAnchorGeometries(
        targets: unknown[]
      ): Promise<({ ok: true; rects: (ProbeRect & { pageIndex: number })[] } | { ok: false })[]>;
    };
  };
}

test('page overlays stay on the previous layout while an edit lays out, then follow the new one', async ({
  page,
}) => {
  await open(page);
  const added = page.locator(`[data-probe-page="${await page.evaluate(() => (window as unknown as LooseProbe).__probe.geometry.layout.pageCount)}"]`);
  await expect(added).not.toBeAttached();
  const version = await operate(page, async () => {
    const { editor } = (window as unknown as LooseProbe).__probe;
    const read = await editor.readParagraphs({ view: 'accepted' });
    const gaps = { count: 0 };
    const observer = new MutationObserver(() => {
      if (!document.querySelector('[data-probe-page="0"]')) gaps.count += 1;
    });
    observer.observe(document.body, { childList: true, subtree: true });
    Object.assign(window, {
      __gaps: gaps,
      __gapObserver: observer,
      __probePage: document.querySelector('[data-probe-page="0"]'),
    });
    const paragraphs = Array.from({ length: 80 }, (_, index) => ({
      text: `Filler paragraph ${index + 1} moves the document onto a second page.`,
    }));
    const applied = (await editor.applyEdits({
      expectVersion: read.version,
      steps: [
        {
          op: 'insertParagraphs',
          target: { story: 'body', paraId: read.paragraphs.at(-1)!.paraId },
          at: 'end',
          paragraphs,
        },
      ],
    })) as { version: string };
    await editor.whenLayoutComplete({ timeoutMs: 60_000 });
    return applied.version;
  });
  await expect(added).toBeAttached({ timeout: 60_000 });
  await expect.poll(() => page.evaluate(() => (window as unknown as LooseProbe).__probe.geometry.layout.version), { timeout: 30_000 }).toBe(version);
  const after = await page.evaluate(() => {
    const { __gaps, __gapObserver, __probe, __probePage } = window as unknown as LooseProbe & {
      __gaps: { count: number };
      __gapObserver: MutationObserver;
      __probePage: Element | null;
    };
    __gapObserver.disconnect();
    return {
      gaps: __gaps.count,
      same: document.querySelector('[data-probe-page="0"]') === __probePage,
      version: __probe.geometry.layout.version,
    };
  });
  expect(after).toEqual({ gaps: 0, same: true, version });
  await expect
    .poll(async () => Math.max(...(await offsets(page))), { timeout: 30_000 })
    .toBeLessThan(1.5);
});

test('a drop point on page 2 resolves like a caret click and inserts there at every zoom', async ({
  page,
}) => {
  await open(page);
  const filled = await operate(page, async () => {
    const { editor } = (window as unknown as LooseProbe).__probe;
    const read = await editor.readParagraphs({ view: 'accepted' });
    const paragraphs = Array.from({ length: 80 }, (_, index) => ({
      text: `Filler paragraph ${index + 1} moves the drop target onto the second page.`,
    }));
    return editor.applyEdits({
      expectVersion: read.version,
      steps: [
        {
          op: 'insertParagraphs',
          target: { story: 'body', paraId: read.paragraphs.at(-1)!.paraId },
          at: 'end',
          paragraphs,
        },
      ],
    });
  });
  expect(filled).toMatchObject({ ok: true, applied: true });
  const second = page.locator('canvas[data-page-index="1"]');
  await expect(second).toBeAttached({ timeout: 60_000 });
  for (const zoom of [0.75, 1.5]) {
    await page.evaluate(
      (value) => (window as unknown as LooseProbe).__probe.editor.setZoom(value),
      zoom
    );
    await expect
      .poll(async () => Math.max(...(await offsets(page))), { timeout: 30_000 })
      .toBeLessThan(1.5);
    await second.scrollIntoViewIfNeeded();
    await expect(second).toBeInViewport();
    const query = await operate(page, async (worker) => {
      const { editor } = (window as unknown as LooseProbe).__probe;
      const surface = document.querySelector('.canvas-page[data-page-index="1"]')!;
      const painted = document.querySelector('canvas[data-page-index="1"]')!;
      const canvas = painted.getBoundingClientRect();
      const session = worker ? null : editor.getEditorRef().getYrsSession();
      const selection = JSON.stringify(worker ? await editor.readSelectionInfo() : session!.selection());
      const active = document.activeElement;
      let found: { x: number; y: number; hit: PointHit } | null = null;
      for (let fy = 0.1; fy < 0.9 && !found; fy += 0.01) {
        for (let fx = 0.15; fx < 0.8 && !found; fx += 0.02) {
          const x = Math.trunc(canvas.left + canvas.width * fx);
          const y = Math.trunc(canvas.top + canvas.height * fy);
          if (y < 0 || y > window.innerHeight) continue;
          if (![surface, painted].includes(document.elementFromPoint(x, y)!)) continue;
          const hit = worker ? await editor.readPositionAtPoint(x, y) : editor.getPositionAtPoint(x, y);
          if (hit?.region === 'body' && hit.pageIndex === 1 && hit.target.start.offset > 4) {
            found = { x, y, hit };
          }
        }
      }
      return {
        found,
        loc: found && (worker ? { paraId: found.hit.target.start.paraId, offset: found.hit.target.start.offset } : editor.getEditorRef().displayPositionToYrsLoc(found.hit)),
        plugin: found && await (async () => {
          const current = (window as unknown as LooseProbe).__probe.geometry;
          return worker ? current.readPositionAtPoint(found!.x, found!.y) : current.getPositionAtPoint(found!.x, found!.y);
        })(),
        outside: worker ? await editor.readPositionAtPoint(canvas.left - 12, canvas.top + canvas.height / 2) : editor.getPositionAtPoint(canvas.left - 12, canvas.top + canvas.height / 2),
        unchanged:
          JSON.stringify(worker ? await editor.readSelectionInfo() : session!.selection()) === selection && document.activeElement === active,
      };
    }, peerless);
    expect(query.found).not.toBeNull();
    const { x, y, hit } = query.found!;
    expect(query.outside).toBeNull();
    expect(query.unchanged).toBe(true);
    expect(query.plugin).toEqual({ ...hit, layoutId: expect.any(String) });

    const fractional = await operate(page, async ({ worker, hit }: { worker: boolean; hit: PointHit }) => {
      const { editor, geometry } = (window as unknown as LooseProbe).__probe;
      const read = await editor.readParagraphs({ story: hit.target.story, view: 'accepted' });
      const paragraph = read.paragraphs.find((value) => value.paraId === hit.target.start.paraId);
      if (!paragraph) throw new Error(`Paragraph not found for paraId ${hit.target.start.paraId} in story ${hit.target.story}`);
      const targets = Array.from({ length: paragraph.text.length }, (_, offset) => ({
        kind: 'range',
        version: read.version,
        range: {
          story: hit.target.story,
          view: 'accepted',
          start: { paraId: paragraph.paraId, offset },
          end: { paraId: paragraph.paraId, offset: offset + 1 },
        },
      }));
      const results = await geometry.readAnchorGeometries(targets);
      const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
      let glyph: { offset: number; mid: number; y: number } | null = null;
      for (let index = 0; index < results.length && !glyph; index += 1) {
        const offset = (hit.target.start.offset + index) % results.length;
        if (paragraph.text[offset] === ' ') continue;
        const result = results[offset]!;
        if (!result.ok) continue;
        const rect = result.rects.find((value) => value.pageIndex === 1 && value.width >= 4);
        if (rect) glyph = { offset, mid: layer.left + rect.x + rect.width / 2, y: layer.top + rect.y + rect.height / 2 };
      }
      if (!glyph) throw new Error('No glyph with a 4px advance on page 2');
      const found = glyph;
      const at = async (pointX: number) => {
        const point = worker ? await editor.readPositionAtPoint(pointX, found.y) : editor.getPositionAtPoint(pointX, found.y);
        return point ? { paraId: point.target.start.paraId, offset: point.target.start.offset } : null;
      };
      return { glyph: found, left: await at(found.mid - 0.25), right: await at(found.mid + 0.25) };
    }, { worker: peerless, hit });
    expect(fractional.left).toEqual({ paraId: hit.target.start.paraId, offset: fractional.glyph.offset });
    expect(fractional.right).toEqual({ paraId: hit.target.start.paraId, offset: fractional.glyph.offset + 1 });

    await page.mouse.click(x, y);
    await expect
      .poll(() =>
        operate(page, async (worker) => {
          const { editor } = (window as unknown as LooseProbe).__probe;
          if (!worker) return editor.getEditorRef().getYrsSession().selection()?.head ?? null;
          const info = await editor.readSelectionInfo();
          return info ? { paraId: info.paraId, offset: info.before.length } : null;
        }, peerless)
      )
      .toEqual(query.loc);

    const inserted = await operate(page, async ({ target, version }: PointHit) => {
      const { editor } = (window as unknown as LooseProbe).__probe;
      const text = async (): Promise<string> => {
        const read = await editor.readParagraphs({ story: target.story, view: 'accepted' });
        return read.paragraphs.find((paragraph) => paragraph.paraId === target.start.paraId)!
          .text;
      };
      const before = await text();
      const steps = [{ op: 'insertText', target, at: 'start', text: '†' }];
      const applied = await editor.applyEdits({ expectVersion: version, steps });
      const stale = await editor.applyEdits({ expectVersion: version, steps });
      return { before, after: await text(), applied, stale };
    }, hit);
    const offset = hit.target.start.offset;
    expect(inserted.applied).toMatchObject({ ok: true, applied: true });
    expect(inserted.stale).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
    expect(inserted.after).toBe(
      `${inserted.before.slice(0, offset)}†${inserted.before.slice(offset)}`
    );
  }
});

test('a header anchor has a rect in the header band of every page at 100% and 150% zoom', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 1600 });
  await page.goto(`/?doc=repeated-header${peerless ? '&peerless=1' : ''}`);
  await expect(page.locator('canvas[data-page-index="2"]')).toBeVisible({ timeout: 120_000 });
  for (const zoom of [1, 1.5]) {
    await page.evaluate(
      (value) => (window as unknown as LooseProbe).__probe.editor.setZoom(value),
      zoom
    );
    await expect
      .poll(
        () =>
          page.evaluate((scale) =>
            Array.from(document.querySelectorAll<HTMLElement>('[data-probe-header-rect]'), (element) => {
              const pageIndex = Number(element.dataset.probeHeaderRect);
              const rect = element.getBoundingClientRect();
              const canvas = document
                .querySelector(`canvas[data-page-index="${pageIndex}"]`)
                ?.getBoundingClientRect();
              const top = canvas ? (rect.top - canvas.top) / scale : -1;
              const left = canvas ? (rect.left - canvas.left) / scale : -1;
              return {
                pageIndex,
                inHeaderBand: rect.width > 0 && top >= 0 && top + rect.height / scale <= 72 && left > 96,
              };
            }), zoom),
        { timeout: 30_000 }
      )
      .toEqual([0, 1, 2].map((pageIndex) => ({ pageIndex, inHeaderBand: true })));
  }
});

  });
}

test('a selection placement follows the selection to a new zoom on the in-thread editor', async ({ page }) => {
  peerless = false;
  const messages: string[] = [];
  page.on('console', (message) => messages.push(message.text()));
  await open(page, '/?engine=in-thread');
  const word = await operate(page, async () => {
    const probe = (window as unknown as { __probe: DocxProbe }).__probe;
    const read = await probe.editor.readParagraphs({ story: 'body', view: 'accepted' });
    if (!read.ok) throw new Error('Paragraph read failed');
    const paragraph = read.paragraphs.find((value) => /[A-Za-z]{3,}/.test(value.text))!;
    const match = /[A-Za-z]{3,}/.exec(paragraph.text)!;
    const [result] = await probe.geometry.readAnchorGeometries([{ kind: 'range', version: read.version,
      range: { story: 'body', view: 'accepted', start: { paraId: paragraph.paraId, offset: match.index },
        end: { paraId: paragraph.paraId, offset: match.index + match[0].length } } }]);
    if (!result?.ok || !result.rects[0]) throw new Error('Word has no painted box');
    const rect = result.rects[0];
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    return { x: layer.left + rect.x, y: layer.top + rect.y, width: rect.width, height: rect.height };
  });
  await page.mouse.dblclick(word.x + word.width / 2, word.y + word.height / 2);
  const sample = () => page.evaluate(() => {
    type Rect = { x: number; y: number; width: number; height: number };
    type Answer = { ok: true; rects: (Rect & { pageIndex: number })[]; anchor: Rect & { pageIndex: number }; pageRect: Rect } | { ok: false };
    const probe = (window as unknown as { __probe: { geometry: { viewport: Rect; layout: { zoom: number }; getAnchorGeometry(target: unknown): Answer } } }).__probe;
    const element = document.querySelector<HTMLElement>('[data-testid="probe-placement"]');
    const result = probe.geometry.getAnchorGeometry({ kind: 'selection' });
    if (!element || !result.ok) return null;
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    const box = element.getBoundingClientRect();
    const rects = result.rects.filter((rect) => rect.pageIndex === result.anchor.pageIndex);
    const x = Math.min(...rects.map((rect) => rect.x));
    const y = Math.min(...rects.map((rect) => rect.y));
    return {
      zoom: probe.geometry.layout.zoom,
      kept: element.dataset.kept,
      placed: { x: box.left - layer.left, y: box.top - layer.top },
      anchor: { x, y, width: Math.max(...rects.map((rect) => rect.x + rect.width)) - x,
        height: Math.max(...rects.map((rect) => rect.y + rect.height)) - y },
      page: result.pageRect,
      viewport: probe.geometry.viewport,
    };
  });
  const offBy = (read: NonNullable<Awaited<ReturnType<typeof sample>>>) => {
    const expected = placeFloating({ anchor: read.anchor, page: read.page, viewport: read.viewport, size: { width: 120, height: 30 } });
    return Math.max(Math.abs(read.placed.x - expected.x), Math.abs(read.placed.y - expected.y));
  };
  await expect.poll(async () => { const read = await sample(); return read && read.zoom === 1 && read.kept === 'false' ? offBy(read) : Infinity; })
    .toBeLessThanOrEqual(1);
  const before = (await sample())!;
  await page.evaluate(() => (window as unknown as { __probe: { editor: { setZoom(zoom: number): void } } }).__probe.editor.setZoom(1.5));
  await expect.poll(async () => { const read = await sample(); return read && read.zoom === 1.5 && read.kept === 'false' ? offBy(read) : Infinity; },
    { timeout: 30_000 }).toBeLessThanOrEqual(1);
  const after = (await sample())!;
  expect(Math.abs(after.anchor.width - before.anchor.width * 1.5), JSON.stringify({ before, after })).toBeLessThanOrEqual(1);
  expect(messages.filter((text) => text.includes('hybrid synchronous API'))).toEqual([]);
});

type FocusProbe = { focus: { result: unknown; background(): unknown } };

async function selectFirstWord(page: Page) {
  const input = page.locator('[data-docx-worker-editor] .paged-editor__input');
  await input.focus();
  await input.press('ControlOrMeta+Home');
  await input.press('ControlOrMeta+Shift+ArrowRight');
  return input;
}

test('a worker plugin sees the document input lose focus to the context menu, a toolbar menu and Find', async ({ page }) => {
  peerless = true;
  await open(page, '/?peerless=1&focus=1');
  const probe = page.getByTestId('focus-probe');
  const input = await selectFirstWord(page);
  await expect(probe).toHaveAttribute('data-input-focused', 'true');

  await input.dispatchEvent('contextmenu', { button: 2, clientX: 400, clientY: 300 });
  await expect(page.getByRole('menu')).toBeVisible();
  await expect(probe).toHaveAttribute('data-input-focused', 'false');
  await page.keyboard.press('Escape');
  await expect(page.getByRole('menu')).toHaveCount(0);

  await input.focus();
  await expect(probe).toHaveAttribute('data-input-focused', 'true');
  await page.getByRole('button', { name: 'Line spacing', exact: true }).focus();
  await page.keyboard.press('ArrowDown');
  await expect(page.getByRole('menu')).toBeVisible();
  await expect(probe).toHaveAttribute('data-input-focused', 'false');
  await page.keyboard.press('Escape');
  await expect(page.getByRole('menu')).toHaveCount(0);

  await input.focus();
  await expect(probe).toHaveAttribute('data-input-focused', 'true');
  await input.press('ControlOrMeta+f');
  await expect(page.getByTestId('find-replace-dialog')).toBeVisible();
  await expect(probe).toHaveAttribute('data-input-focused', 'false');
});

test('a worker plugin returns focus to the document from its own UI and keeps the selection', async ({ page }) => {
  peerless = true;
  const selected = () => operate(page, async () =>
    (await (window as unknown as { __probe: DocxProbe }).__probe.editor.readSelectionInfo())?.selectedText);
  await open(page, '/?peerless=1&focus=1');
  const probe = page.getByTestId('focus-probe');
  const input = await selectFirstWord(page);
  const word = await selected();
  expect(word?.trim().length).toBeGreaterThan(0);

  const button = page.getByTestId('focus-probe-button');
  await button.focus();
  await expect(probe).toHaveAttribute('data-input-focused', 'false');
  await button.press('Enter');
  await expect(input).toBeFocused();
  expect(await page.evaluate(() => (window as unknown as { __probe: FocusProbe }).__probe.focus.result)).toEqual({ ok: true });
  await expect(probe).toHaveAttribute('data-input-focused', 'true');
  expect(await selected()).toBe(word);

  await page.getByTestId('probe-input').focus();
  expect(await page.evaluate(() => (window as unknown as { __probe: FocusProbe }).__probe.focus.background()))
    .toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
  await expect(page.getByTestId('probe-input')).toBeFocused();
});
