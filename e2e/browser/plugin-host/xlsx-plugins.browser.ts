import { test, expect, type Page } from 'playwright/test';
import JSZip from 'jszip';
import { pinnedEvaluate } from '../pinned-evaluate';
import { renderedBox } from '../rendered-box';
import { selectionClock } from './selection-clock';

type ProbeRect = { x: number; y: number; width: number; height: number };

interface ProbeGeometry {
  getCellRect(target: unknown): ProbeRect | null;
  getRangeRect(target: unknown): ProbeRect | null;
  getAnchorGeometry(target: unknown): unknown;
  readAnchorGeometries(targets: unknown[]): Promise<unknown[]>;
}

interface ProbeContext {
  geometry: ProbeGeometry | null;
  snapshot: { version: string };
  read: {
    version(): Promise<{ ok: boolean; version: string }>;
    readCells(request: unknown): Promise<{ ranges?: { cells: { displayText: string }[][] }[] }>;
  };
  edits: { applyEdits(request: unknown): Promise<unknown> } | null;
  navigation: {
    selectCells(target: unknown, options: { expectVersion: string }): Promise<unknown>;
    scrollToCell(target: unknown, options: { expectVersion: string; align: 'start' }): Promise<unknown>;
  };
}

interface Probe {
  editor: { commands: {
    execute(id: string, args: unknown): Promise<unknown>;
    getState(id: string): { active?: boolean | 'mixed' };
  } } | null;
  mutation: unknown;
  runMutation(): Promise<unknown>;
  act<T>(action: (context: ProbeContext) => Promise<T>): Promise<T>;
  navigation: unknown;
  selection: { sheetId: string; cells: { focus: { row: number; col: number } } | null } | null;
  marks: number;
  mainThreadEngines: number;
}

const probe = (page: Page) =>
  page.evaluate(() => {
    const value = (window as unknown as { __probe: Probe }).__probe;
    return { navigation: value.navigation, selection: value.selection, marks: value.marks };
  });

async function open(page: Page, engine: 'legacy' | 'worker', workbook?: Buffer) {
  if (workbook) {
    await page.route((url) => url.pathname === '/synthetic.xlsx', (route) => route.fulfill({
      body: workbook, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }));
  }
  await page.goto(`/xlsx.html?engine=${engine}${workbook ? '&workbook=/synthetic.xlsx' : ''}`);
  await expect(page.getByTestId('xlsx-scroll').locator('canvas')).toBeVisible({
    timeout: 120_000,
  });
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  await expect(page.locator('[data-probe-cell="0:0"]')).toBeAttached({ timeout: 60_000 });
}

async function select(page: Page, row: number, col: number) {
  const results = await pinnedEvaluate(page,
    ([r, c]) =>
      (window as unknown as { __probe: Probe }).__probe.act(async (context) => {
        const expectVersion = context.snapshot.version;
        return [
          await context.navigation.selectCells(
            { sheetId: 'sheet:0', selection: { anchor: { row: r, col: c }, focus: { row: r, col: c } } },
            { expectVersion }
          ),
          await context.navigation.scrollToCell({ sheetId: 'sheet:0', row: r, col: c }, { expectVersion, align: 'start' }),
        ];
      }),
    [row, col] as const
  );
  expect(results).toEqual([{ ok: true }, { ok: true }]);
}

async function zoom(page: Page, scale: number) {
  await pinnedEvaluate(page,
    (value) =>
      (window as unknown as { __probe: Probe }).__probe.editor!.commands.execute('zoom', {
        scale: value,
      }),
    scale
  );
}

/** How far the overlay's box for the selection is from the editor's own selection box. */
async function misalignment(page: Page): Promise<number> {
  return page.evaluate(() => {
    const cell = document.querySelector('[data-probe-cell]')?.getBoundingClientRect();
    const native = document
      .querySelector('[data-testid="xlsx-selection"]')
      ?.getBoundingClientRect();
    if (!cell || !native) return Number.POSITIVE_INFINITY;
    return Math.max(
      Math.abs(cell.left - native.left),
      Math.abs(cell.top - native.top),
      Math.abs(cell.width - native.width),
      Math.abs(cell.height - native.height)
    );
  });
}

type ProbeEvent = { type: string; focused?: boolean; source?: string };

for (const engine of ['legacy', 'worker'] as const) {
  test.describe(`xlsx plugins (${engine})`, () => {
    test.afterEach(async ({ page }) => {
      const count = await page.evaluate(
        () => (window as unknown as { __probe: Probe }).__probe.mainThreadEngines
      );
      if (engine === 'worker') expect(count).toBe(0);
      else expect(count).toBeGreaterThan(0);
    });
test('dragging A1:C3 settles once and anchors to getRangeRect', async ({ page }) => {
  await open(page, engine);
  const points = await pinnedEvaluate(page, () => (window as unknown as { __probe: Probe }).__probe.act(async (context) => {
    const geometry = context.geometry!;
    const start = geometry.getCellRect({ sheetId: 'sheet:0', row: 0, col: 0 })!;
    const end = geometry.getCellRect({ sheetId: 'sheet:0', row: 2, col: 2 })!;
    const layer = document.querySelector('[data-testid="plugin-overlays"]')!.getBoundingClientRect();
    return { start: { x: layer.left + start.x + 1, y: layer.top + start.y + start.height / 2 },
      end: { x: layer.left + end.x + end.width / 2, y: layer.top + end.y + end.height / 2 } };
  }));
  await page.waitForTimeout(400);
  await page.evaluate(() => { (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events = []; });
  await page.mouse.move(points.start.x, points.start.y);
  await page.mouse.down();
  await page.mouse.move(points.end.x, points.end.y, { steps: 8 });
  expect(await page.evaluate(() => (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events
    .filter((event) => event.type === 'selection-settle'))).toHaveLength(0);
  await page.mouse.up();
  const events = () => page.evaluate(() => (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events
    .filter((event) => event.type === 'selection-settle'));
  await expect.poll(async () => (await events()).length).toBe(1);
  await page.waitForTimeout(400);
  expect(await events()).toHaveLength(1);
  expect(await events()).toMatchObject([{ source: 'pointer', selection: { cells: {
    anchor: { row: 0, col: 0 }, focus: { row: 2, col: 2 },
  } } }]);
  const geometry = await pinnedEvaluate(page, () => (window as unknown as { __probe: Probe }).__probe.act(async (context) => ({
    selected: context.geometry!.getAnchorGeometry({ kind: 'selection' }),
    range: context.geometry!.getRangeRect({ sheetId: 'sheet:0', range: { top: 0, left: 0, bottom: 2, right: 2 } }),
    read: await context.geometry!.readAnchorGeometries([{ kind: 'selection' }]),
  })));
  expect(geometry.range).not.toBeNull();
  expect(geometry.selected).toMatchObject({ ok: true, rects: [geometry.range], anchor: geometry.range });
  expect(geometry.read).toEqual([geometry.selected]);
});

test('T22: shift-arrow settles once with the painted range anchor', async ({ page }) => {
  await page.addInitScript({ content: `window.__selectionClock = (${selectionClock.toString()})();` });
  await open(page, engine);
  const tick = (ms: number) => page.evaluate(async value => {
    await (window as unknown as { __selectionClock: { tick(ms: number): Promise<void> } }).__selectionClock.tick(value);
  }, ms);
  await tick(350);
  await page.evaluate(() => { (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events = []; });
  await page.getByTestId('xlsx-scroll').focus();
  await page.keyboard.press('Shift+ArrowDown');
  await expect.poll(async () => (await probe(page)).selection?.cells?.focus).toEqual({ row: 1, col: 0 });
  await expect(page.getByTestId('xlsx-selection')).toBeVisible();
  const events = () => page.evaluate(() => (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events.filter(event => event.type === 'selection-settle'));
  await tick(349);
  expect(await events()).toHaveLength(0);
  await tick(1);
  await expect.poll(async () => (await events()).length).toBe(1);
  expect(await events()).toMatchObject([{ source: 'keyboard', selection: { cells: { focus: { row: 1, col: 0 } } } }]);
  const anchor = await pinnedEvaluate(page, () => (window as unknown as { __probe: Probe }).__probe.act(async context => ({
    selection: await context.geometry!.readAnchorGeometries([{ kind: 'selection' }]),
    range: context.geometry!.getRangeRect({ sheetId: 'sheet:0', range: { top: 0, left: 0, bottom: 1, right: 0 } }),
  })));
  expect(anchor.range).not.toBeNull();
  expect(anchor.selection).toMatchObject([{ ok: true, rects: [anchor.range], anchor: anchor.range }]);
  await tick(700);
  expect(await events()).toHaveLength(1);
});

test('xlsx: a plugin panel gesture admits a granted built-in mutation', async ({ page }) => {
  await open(page, engine);
  await select(page, 2, 1);
  const state = () => pinnedEvaluate(page, async () => {
    const probe = (window as unknown as { __probe: Probe }).__probe;
    const version = await probe.act((context) => context.read.version());
    return { version: version.version, bold: probe.editor!.commands.getState('bold').active };
  });
  const before = await state();
  await expect(page.getByTestId('probe-mutation')).toHaveAttribute('data-version', before.version);
  await page.getByTestId('probe-mutation').click();
  await expect.poll(() => page.evaluate(() =>
    (window as unknown as { __probe: Probe }).__probe.mutation)).toMatchObject({ ok: true, status: 'executed' });
  await expect.poll(async () => (await state()).bold).toBe(before.bold !== true);
  expect((await state()).version).not.toBe(before.version);
  const after = await state();
  expect(await pinnedEvaluate(page, () =>
    (window as unknown as { __probe: Probe }).__probe.runMutation())).toMatchObject({
    ok: false, failure: { code: 'unsupported-policy' },
  });
  expect(await state()).toEqual(after);
  await page.getByTestId('probe-timer-mutation').click();
  await expect.poll(() => page.evaluate(() =>
    (window as unknown as { __probe: Probe }).__probe.mutation)).toMatchObject({
    ok: false, failure: { code: 'unsupported-policy' },
  });
  expect(await state()).toEqual(after);
});

test('document focus excludes the plugin panel', async ({ page }) => {
  await open(page, engine);
  const events = () => page.evaluate(() =>
    (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events
      .filter((event) => event.type === 'focus-change'));
  await page.getByTestId('probe-input').click();
  await page.evaluate(() => {
    (window as unknown as { __probe: { events: ProbeEvent[] } }).__probe.events = [];
  });
  await page.getByTestId('xlsx-scroll').locator('canvas').first().click({ position: { x: 100, y: 100 } });
  await expect.poll(async () => (await events()).at(-1)?.focused).toBe(true);
  await page.getByTestId('probe-input').click();
  await expect.poll(async () => (await events()).at(-1)?.focused).toBe(false);
  expect((await events()).map((event) => event.focused)).toEqual([true, false]);
});

test('xlsx: overlays land on the painted cells at every zoom, scrolled and in frozen panes', async ({
  page,
}) => {
  await open(page, engine);
  await select(page, 6, 3);
  for (const scale of [0.5, 1, 2] as const) {
    await zoom(page, scale);
    await expect(page.locator(`[data-probe-cell="6:3"][data-zoom="${scale}"]`)).toBeAttached();
    await expect.poll(() => misalignment(page), { timeout: 30_000 }).toBeLessThan(1.5);
  }
  await zoom(page, 1);
  await select(page, 30, 3);
  await expect(page.locator('[data-probe-cell="30:3"]')).toBeAttached();
  await expect.poll(() => misalignment(page), { timeout: 30_000 }).toBeLessThan(1.5);
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.evaluate((element) => element.scrollBy(0, -40));
  await expect.poll(() => misalignment(page), { timeout: 30_000 }).toBeLessThan(1.5);
  expect(await scroll.evaluate((element) => element.scrollTop)).toBeGreaterThan(0);
  const corner = await renderedBox(page.getByTestId('overlay-input'));
  const canvas = (await scroll.locator('canvas').boundingBox())!;
  expect(Math.abs(corner.x - (canvas.x + 4))).toBeLessThan(1.5);
  expect(Math.abs(corner.y - (canvas.y + 2))).toBeLessThan(1.5);
});

test('xlsx: overlays leave the pointer to the grid beneath them', async ({ page }) => {
  await open(page, engine);
  const box = await renderedBox(page.locator('[data-probe-target]'));
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('C5');
});

test('xlsx: navigation selects on another sheet and keeps focus in the panel', async ({ page }) => {
  await open(page, engine);
  await page.getByTestId('probe-navigate').focus();
  await page.keyboard.press('Enter');
  await expect.poll(async () => (await probe(page)).navigation).toEqual({ ok: true });
  await expect(page.getByTestId('probe-navigate')).toBeFocused();
  await expect(page.getByTestId('xlsx-sheet-tabs').getByRole('tab', { selected: true })).toHaveText(
    'Summary'
  );
  await expect(page.locator('[data-probe-cell="1:1"][data-probe-sheet="sheet:1"]')).toBeAttached();
  await expect.poll(() => misalignment(page), { timeout: 30_000 }).toBeLessThan(1.5);
  await expect
    .poll(async () => (await probe(page)).selection?.cells?.focus)
    .toEqual({ row: 1, col: 1 });
});

test('xlsx: dock tabs work by keyboard, and narrow docks open panels as drawers', async ({
  page,
}) => {
  await open(page, engine);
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

test('xlsx: plugin toolbar commands work by pointer, shortcut and the overflow menu', async ({
  page,
}) => {
  await page.setViewportSize({ width: 1920, height: 1000 });
  await open(page, engine);
  const marks = async () => (await probe(page)).marks;
  const rail = page.getByTestId('xlsx-formatting-toolbar');
  await rail.getByRole('button', { name: 'Probe mark' }).click();
  await expect.poll(marks).toBe(1);

  await page.getByTestId('xlsx-scroll').focus();
  await page.keyboard.press('ControlOrMeta+Shift+K');
  await expect.poll(marks).toBe(2);

  await page.setViewportSize({ width: 480, height: 800 });
  const more = rail.getByTestId('xlsx-toolbar-more');
  await expect(more).toBeVisible();
  await more.focus();
  await page.keyboard.press('ArrowDown');
  const menu = page.getByRole('menu', { name: 'More toolbar items' });
  await expect(menu).toBeVisible();
  await page.keyboard.press('End');
  await expect(page.locator(':focus')).toHaveAttribute('data-label', 'Probe mark');
  await page.keyboard.press('Enter');
  await expect(menu).toBeHidden();
  await expect.poll(marks).toBe(3);
});

test('xlsx: plugin text fields keep their keys; built-in shortcuts in plugin chrome act on the editor', async ({
  page,
}) => {
  await page.setViewportSize({ width: 1920, height: 1000 });
  await open(page, engine);
  const b3 = () =>
    pinnedEvaluate(page, () =>
      (window as unknown as { __probe: Probe }).__probe.act(async (context) => {
        const read = await context.read.readCells({
          ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3' } }],
        });
        return read.ranges?.[0]?.cells[0]?.[0]?.displayText;
      })
    );
  const edited = await pinnedEvaluate(page, () =>
    (window as unknown as { __probe: Probe }).__probe.act(async (context) =>
      context.edits!.applyEdits({
        expectVersion: (await context.read.version()).version,
        steps: [
          {
            op: 'setCellInputs',
            target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3' } },
            inputs: [['Edited']],
          },
        ],
      })
    )
  );
  expect(edited).toMatchObject({ ok: true });
  await select(page, 2, 1);
  const version = () =>
    pinnedEvaluate(page, () =>
      (window as unknown as { __probe: Probe }).__probe.act((context) => context.read.version())
    );
  const before = await version();
  expect(before.ok).toBe(true);

  for (const id of ['overlay-input', 'probe-input', 'portal-input']) {
    const field = page.getByTestId(id);
    await field.click();
    await page.keyboard.type('xyz');
    await page.keyboard.press('Backspace');
    await page.keyboard.press('Delete');
    await page.keyboard.press('Enter');
    await expect(field).toHaveValue('xy');
    await page.keyboard.press('ControlOrMeta+Z');
    await page.keyboard.press('ControlOrMeta+V');
    await expect(page.getByTestId('xlsx-cell-editor')).toHaveCount(0);
  }
  expect(await version()).toEqual(before);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B3');

  await page.getByTestId('probe-navigate').focus();
  await page.keyboard.press('ControlOrMeta+Z');
  await expect.poll(b3).not.toBe('Edited');
  await page.getByTestId('plugin-dock-right').getByRole('tab', { name: 'Probe' }).focus();
  await page.keyboard.press('ControlOrMeta+Shift+Z');
  await expect.poll(b3).toBe('Edited');
  await page
    .getByTestId('xlsx-formatting-toolbar')
    .getByRole('button', { name: 'Probe mark' })
    .focus();
  await page.keyboard.press('ControlOrMeta+Z');
  await expect.poll(b3).not.toBe('Edited');

  await page.getByTestId('probe-navigate').focus();
  await page.keyboard.press('ControlOrMeta+Shift+K');
  await expect.poll(async () => (await probe(page)).marks).toBe(1);
});

  });
}

const spreadsheetMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelationships = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** A workbook whose sheets each hold only A1, with an optional frozen pane. */
async function sparseWorkbook(sheets: { name: string; pane?: string }[]) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
    <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
    ${sheets.map((_, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}
  </Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${packageRelationships}"><Relationship Id="rId1" Type="${officeRelationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `<workbook xmlns="${spreadsheetMain}" xmlns:r="${officeRelationships}"><bookViews><workbookView activeTab="0"/></bookViews><sheets>
    ${sheets.map((sheet, index) => `<sheet name="${sheet.name}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')}
  </sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${packageRelationships}">
    ${sheets.map((_, index) => `<Relationship Id="rId${index + 1}" Type="${officeRelationships}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('')}
    <Relationship Id="styles" Type="${officeRelationships}/styles" Target="styles.xml"/>
  </Relationships>`);
  zip.file('xl/styles.xml', `<styleSheet xmlns="${spreadsheetMain}">
    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
    <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
    <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
    <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
    <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  </styleSheet>`);
  sheets.forEach((sheet, index) => {
    zip.file(`xl/worksheets/sheet${index + 1}.xml`, `<worksheet xmlns="${spreadsheetMain}" xmlns:r="${officeRelationships}">
      ${sheet.pane ? `<sheetViews><sheetView workbookViewId="0">${sheet.pane}</sheetView></sheetViews>` : ''}
      <sheetFormatPr defaultRowHeight="15"/>
      <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${sheet.name} origin</t></is></c></row></sheetData></worksheet>`);
  });
  return zip.generateAsync({ type: 'nodebuffer' });
}

/**
 * Whether the cell lies wholly inside the scrolled body: below and right of the
 * header strips and of `frozen` leading rows and columns, inside the client box.
 */
function cellInBody(page: Page, sheetId: string, row: number, col: number, frozen = { rows: 0, cols: 0 },
  flushBottom = false) {
  return pinnedEvaluate(page, ([sheetId, row, col, frozen, flushBottom]) =>
    (window as unknown as { __probe: Probe }).__probe.act(async (context) => {
      const rect = context.geometry?.getCellRect({ sheetId, row, col });
      const corner = frozen.rows || frozen.cols ? context.geometry?.getCellRect({
        sheetId, row: Math.max(0, frozen.rows - 1), col: Math.max(0, frozen.cols - 1) }) : null;
      const layer = document.querySelector('[data-testid="plugin-overlays"]')?.getBoundingClientRect();
      const element = document.querySelector('[data-testid="xlsx-scroll"]')!;
      const box = element.getBoundingClientRect();
      const columns = document.querySelector('[data-testid="xlsx-column-headers"]')?.getBoundingClientRect();
      const rows = document.querySelector('[data-testid="xlsx-row-headers"]')?.getBoundingClientRect();
      if (!rect || !layer || rect.width <= 0 || rect.height <= 0 || (frozen.rows || frozen.cols) && !corner) return false;
      const top = Math.max(box.top, columns?.bottom ?? box.top, frozen.rows && corner ? layer.top + corner.y + corner.height : box.top);
      const left = Math.max(box.left, rows?.right ?? box.left, frozen.cols && corner ? layer.left + corner.x + corner.width : box.left);
      const bottom = box.top + element.clientTop + element.clientHeight;
      const right = box.left + element.clientLeft + element.clientWidth;
      const cellBottom = layer.top + rect.y + rect.height;
      return layer.top + rect.y >= top - 1 && layer.left + rect.x >= left - 1 && cellBottom <= bottom + 1 &&
        layer.left + rect.x + rect.width <= right + 1 && (!flushBottom || cellBottom >= bottom - 1);
    }), [sheetId, row, col, frozen, flushBottom] as const);
}

async function scrollTo(page: Page, sheetId: string, row: number, col: number) {
  expect(await pinnedEvaluate(page, ([sheetId, row, col]) =>
    (window as unknown as { __probe: Probe }).__probe.act((context) =>
      context.navigation.scrollToCell({ sheetId, row, col }, { expectVersion: context.snapshot.version, align: 'start' })),
  [sheetId, row, col] as const)).toEqual({ ok: true });
}

test('xlsx plugins (worker): scrollToCell on another sheet at 200% zoom brings the cell on screen', async ({ page }) => {
  await open(page, 'worker', await sparseWorkbook([{ name: 'Origin' }, { name: 'Sparse' }]));
  await zoom(page, 2);
  await expect(page.locator('canvas[data-worker-zoom]').first()).toHaveAttribute('data-worker-zoom', '2');
  await scrollTo(page, 'sheet:1', 499, 0);
  await expect(page.getByTestId('xlsx-sheet-tabs').getByRole('tab', { selected: true })).toHaveText('Sparse');
  await expect.poll(() => cellInBody(page, 'sheet:1', 499, 0), { timeout: 30_000 }).toBe(true);
});

for (const axis of ['row', 'column'] as const) {
  test(`xlsx plugins (worker): scrollToCell start on a short sheet keeps the cell clear of a frozen ${axis}`, async ({ page }) => {
    const pane = axis === 'row'
      ? '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
      : '<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"/>';
    await open(page, 'worker', await sparseWorkbook([{ name: 'Short', pane }]));
    const [row, col] = axis === 'row' ? [1, 0] : [0, 1];
    await scrollTo(page, 'sheet:0', row, col);
    const scroll = page.getByTestId('xlsx-scroll');
    expect(await scroll.evaluate((element) => [element.scrollLeft, element.scrollTop])).toEqual([0, 0]);
    await expect.poll(() => cellInBody(page, 'sheet:0', row, col, axis === 'row' ? { rows: 1, cols: 0 } : { rows: 0, cols: 1 }),
      { timeout: 30_000 }).toBe(true);
  });
}

test('xlsx plugins (worker): scrollToCell start on the last row leaves no blank band below it after a resize', async ({ page }) => {
  await open(page, 'worker', await sparseWorkbook([{ name: 'Sparse' }]));
  await scrollTo(page, 'sheet:0', 1_048_575, 0);
  await expect.poll(() => cellInBody(page, 'sheet:0', 1_048_575, 0), { timeout: 30_000 }).toBe(true);
  const viewport = page.viewportSize()!;
  await page.setViewportSize({ width: viewport.width, height: viewport.height - 300 });
  const scroll = page.getByTestId('xlsx-scroll');
  await expect.poll(() => scroll.evaluate((element) => {
    element.scrollTop = element.scrollHeight;
    return element.scrollTop > 0;
  })).toBe(true);
  await expect.poll(() => cellInBody(page, 'sheet:0', 1_048_575, 0, undefined, true), { timeout: 30_000 }).toBe(true);
});
