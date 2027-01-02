import { expect, test, type Page } from 'playwright/test';
import type { ClientMessage, HostMessage } from '@betteroffice/shared/office-session/protocol';
import { pinnedEvaluate } from '../pinned-evaluate';
import { sheetKeyboard } from '../xlsx-keyboard';

type CommandStatus = { seq: number; status: string; reason?: string; committed?: boolean };
type WorkbookCommand = { kind: string; seq: number; payload: { toolbar?: { id: string } } };
type WorkbookWireAck = { statuses: CommandStatus[] };
type HostCommands = { commands: { execute(id: string, args: unknown): Promise<{ ok: boolean }> } };

const XLSX_MAX_ROWS = 1_048_576;

type Cell = { row: number; col: number };
type HostCommand = 'bold' | 'merge';

declare global {
  interface Window {
    __xlsxTypingLoss: {
      selectionSeq: number;
      format: CommandStatus | null;
      holdSelection?: boolean;
      releaseSelection?: () => number;
      onRefresh?: (status: CommandStatus) => void;
      hostCommand?: Promise<{ ok: boolean }>;
      busyBatch?: Promise<{ ok: boolean }>;
    };
  }
}

test.use({ launchOptions: { executablePath: process.env.CHROME || undefined } });

async function open(page: Page) {
  await page.route(/\/xlsx-worker-editor-harness\.tsx(?:\?.*)?$/, async (route) => {
    const response = await route.fetch();
    const source = await response.text();
    const peerlessProps = /plugins:\s*\[slotPlugin\]/;
    if (!peerlessProps.test(source)) throw new Error('Could not enable headers in the worker editor harness');
    await route.fulfill({ contentType: 'text/javascript', body: source.replace(peerlessProps, 'showSheetHeaders: true, $&') });
  });
  await page.addInitScript(() => {
    const probe = window.__xlsxTypingLoss = {
      selectionSeq: 0, format: null,
    } as Window['__xlsxTypingLoss'];
    Worker.prototype.postMessage = new Proxy(Worker.prototype.postMessage, {
      apply(post, worker: Worker, args) {
        const message = args[0] as ClientMessage | undefined;
        if (message?.protocol !== 1 || message.kind !== 'call' || message.method !== 'command') {
          return Reflect.apply(post, worker, args);
        }
        const command = message.args[0] as WorkbookCommand;
        const toolbar = command.kind === 'applyOps' ? command.payload.toolbar?.id : undefined;
        const format = toolbar === 'bold' || toolbar === 'merge';
        const refresh = toolbar === 'refreshProposals';
        const select = command.kind === 'select';
        if (format || refresh || select) {
          const onReply = (event: MessageEvent<HostMessage>) => {
            const reply = event.data;
            if (reply?.protocol !== 1 || reply.kind !== 'reply' || reply.id !== message.id) return;
            worker.removeEventListener('message', onReply, true);
            if (!reply.ok) return;
            const status = (reply.value as WorkbookWireAck).statuses.find(({ seq }) => seq === command.seq);
            if (!status) return;
            if (select && (status.status === 'applied' || status.status === 'noop')) probe.selectionSeq = status.seq;
            if (format) probe.format = status;
            if (refresh) probe.onRefresh?.(status);
          };
          worker.addEventListener('message', onReply, true);
        }
        if (select && probe.holdSelection) {
          probe.holdSelection = false;
          probe.releaseSelection = () => {
            probe.releaseSelection = undefined;
            Reflect.apply(post, worker, args);
            return command.seq;
          };
          return;
        }
        return Reflect.apply(post, worker, args);
      },
    });
  });
  await page.goto('/xlsx-worker-editor.html?asyncApi=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('initial');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.mainThreadEngines())).toBe(0);
}

const canvas = (page: Page) => page.locator('[data-paint-source="worker"]');
const grid = (page: Page) => page.getByTestId('xlsx-scroll');
const columnA = (page: Page) => page.getByTestId('xlsx-column-headers').locator('[data-col="0"]');
const a1 = { row: 0, col: 0 };
const b1 = { row: 0, col: 1 };
const b2 = { row: 1, col: 1 };
const lastRowA = { row: XLSX_MAX_ROWS - 1, col: 0 };

async function select(page: Page, gesture: () => Promise<void>, anchor: Cell, focus: Cell = anchor) {
  const previous = await page.evaluate(() => window.__xlsxTypingLoss.selectionSeq);
  await gesture();
  await expect.poll(() => page.evaluate(() => window.__xlsxTypingLoss.selectionSeq)).toBeGreaterThan(previous);
  await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.selection()))
    .toMatchObject({ sheetIndex: 0, cells: { anchor, focus } });
  await grid(page).focus();
  await expect(sheetKeyboard(page)).toHaveCount(1);
}

async function cellCenters(page: Page, cells: [number, number][]) {
  const geometry = await pinnedEvaluate(page, (cells) => window.__xlsxWorkerEditor.peerless!.cellRects(cells), cells);
  expect(geometry).not.toBeNull();
  return geometry!.rects.map(({ x, y, width, height }) => ({ x: x + width / 2, y: y + height / 2 }));
}

async function startHostCommand(page: Page, command: HostCommand) {
  await page.evaluate((command) => {
    const probe = window.__xlsxTypingLoss;
    const editor = window.__xlsxWorkerEditor.peerless!.editor as unknown as HostCommands;
    probe.format = null;
    document.addEventListener('keydown', () => {
      probe.hostCommand = command === 'bold'
        ? editor.commands.execute('bold', null)
        : editor.commands.execute('merge', { value: 'all' });
    }, { capture: true, once: true });
  }, command);
}

async function startBusyBatch(page: Page, round: number) {
  const version = await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.editor.version());
  await page.evaluate(({ version, round }) => {
    const probe = window.__xlsxTypingLoss;
    probe.format = null;
    const count = 20_000;
    const firstRow = 1001;
    probe.busyBatch = window.__xlsxWorkerEditor.peerless!.editor.applyEdits({
      expectVersion: version,
      steps: [{
        op: 'setCellValues',
        target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: `C${firstRow}:C${firstRow + count - 1}` } },
        values: Array.from({ length: count }, (_, row) => [{ kind: 'number', value: round * count + row }]),
      }],
    });
  }, { version, round });
}

async function typeAndCommit(page: Page, value: string) {
  await page.keyboard.type(value, { delay: 30 });
  await page.keyboard.press('Enter');
}

async function expectFormat(page: Page, accepted: boolean) {
  await expect.poll(() => page.evaluate(() => window.__xlsxTypingLoss.format)).toMatchObject(accepted
    ? { status: 'applied', committed: true }
    : { status: 'refused', reason: 'limit-exceeded' });
}

async function readCells(page: Page, range: string) {
  return pinnedEvaluate(page, (range) => window.__xlsxWorkerEditor.peerless!.cells(0, range), range);
}

async function expectInput(page: Page, value: string) {
  await expect.poll(() => readCells(page, 'A1')).toEqual([[value]]);
}

for (const { name, accepted, rounds } of [
  { name: 'refused-host', accepted: false, rounds: 10 },
  { name: 'accepted-host', accepted: true, rounds: 10 },
  { name: 'busy-worker-smoke', accepted: false, rounds: 3 },
]) {
  test(`xlsx typing loss: ${name}`, async ({ page }) => {
    await open(page);
    for (let round = 0; round < rounds; round++) {
      const value = `b${String.fromCharCode(97 + round)}`;
      if (accepted) await select(page, () => canvas(page).click({ position: { x: 12, y: 12 } }), a1);
      else await select(page, () => columnA(page).click(), a1, lastRowA);

      if (name === 'busy-worker-smoke') {
        await startBusyBatch(page, round);
        await page.keyboard.press('ControlOrMeta+b');
      } else {
        await startHostCommand(page, 'bold');
      }
      await typeAndCommit(page, value);

      await expectFormat(page, accepted);
      if (name === 'busy-worker-smoke') {
        expect(await pinnedEvaluate(page, () => window.__xlsxTypingLoss.busyBatch!)).toMatchObject({ ok: true });
      } else {
        expect(await pinnedEvaluate(page, () => window.__xlsxTypingLoss.hostCommand!)).toMatchObject({ ok: accepted });
      }
      await expectInput(page, value);
    }
  });
}

test('xlsx typing started with an accepted host merge of a reverse selection', async ({ page }) => {
  await open(page);
  const [from, to] = await cellCenters(page, [[1, 1], [0, 0]]);
  const bounds = (await canvas(page).boundingBox())!;
  await select(page, async () => {
    await page.mouse.move(bounds.x + from.x, bounds.y + from.y);
    await page.mouse.down();
    await page.mouse.move(bounds.x + to.x, bounds.y + to.y);
    await page.mouse.up();
  }, b2, a1);

  await startHostCommand(page, 'merge');
  await typeAndCommit(page, 'be');
  await expectFormat(page, true);
  expect(await pinnedEvaluate(page, () => window.__xlsxTypingLoss.hostCommand!)).toMatchObject({ ok: true });
  const seq = await page.evaluate(() => window.__xlsxTypingLoss.format!.seq);
  await expect.poll(async () => Number(await canvas(page).getAttribute('data-command-coverage'))).toBeGreaterThanOrEqual(seq);
  await expect.poll(() => pinnedEvaluate(page, async () => {
    const [[A1, B1], [A2, B2]] = await window.__xlsxWorkerEditor.peerless!.cells(0, 'A1:B2');
    return {
      A1, B1, A2, B2,
      open: document.querySelector<HTMLInputElement>('[data-testid="xlsx-cell-editor"]')?.value ?? null,
      refused: document.querySelector<HTMLElement>('[data-testid="xlsx-refused-draft"]')?.textContent ?? null,
    };
  })).toEqual({ A1: 'be', B1: '1', A2: '', B2: '', open: null, refused: null });
});

test('xlsx typing stays in B1 when a host merge of columns A and B is refused', async ({ page }) => {
  await open(page);
  const [position] = await cellCenters(page, [[0, 1]]);
  await select(page, () => canvas(page).click({ position }), b1);
  await select(page, () => columnA(page).click({ modifiers: ['Shift'] }), b1, lastRowA);
  const [[originalA1]] = await readCells(page, 'A1');

  await startHostCommand(page, 'merge');
  await typeAndCommit(page, 'be');
  await expectFormat(page, false);
  expect(await pinnedEvaluate(page, () => window.__xlsxTypingLoss.hostCommand!)).toMatchObject({ ok: false });
  await expect.poll(() => readCells(page, 'A1:B1')).toEqual([[originalA1, 'be']]);
});

test('xlsx typing survives 260 proposal refreshes after starting during a pending selection', async ({ page }) => {
  test.setTimeout(60_000);
  await open(page);
  const original = await readCells(page, 'A1');
  await page.evaluate(() => { window.__xlsxTypingLoss.holdSelection = true; });
  await columnA(page).click();
  await page.waitForFunction(() => Boolean(window.__xlsxTypingLoss.releaseSelection));
  await expect(sheetKeyboard(page)).toHaveCount(1);
  await page.keyboard.press('b');
  const input = page.getByTestId('xlsx-cell-editor');
  await expect(input).toHaveValue('b');
  const selectionSeq = await page.evaluate(() => window.__xlsxTypingLoss.releaseSelection!());
  await expect.poll(() => page.evaluate(() => window.__xlsxTypingLoss.selectionSeq)).toBe(selectionSeq);

  const refreshed = await pinnedEvaluate(page, async () => {
    const probe = window.__xlsxTypingLoss;
    const { commands } = window.__xlsxWorkerEditor.peerless!.editor;
    const statuses: CommandStatus[] = [];
    try {
      for (let i = 0; i < 260; i++) {
        const refresh = new Promise<CommandStatus>((resolve) => { probe.onRefresh = resolve; });
        if (!(await commands.execute('proposalsPanel', { open: true })).ok) throw new Error('Could not open proposals');
        statuses.push(await refresh);
        if (!(await commands.execute('proposalsPanel', { open: false })).ok) throw new Error('Could not close proposals');
        await new Promise<void>((resolve) => setTimeout(resolve, 0));
      }
    } finally { probe.onRefresh = undefined; }
    return statuses;
  });
  expect(refreshed.map(({ seq, status }) => ({ seq, status }))).toEqual(
    Array.from({ length: 260 }, (_, index) => ({ seq: selectionSeq + index + 1, status: 'applied' })));
  expect(await readCells(page, 'A1')).toEqual(original);
  await expect(input).toHaveValue('b');
  await expect(input).toBeFocused();
  await page.keyboard.type('e');
  await page.keyboard.press('Enter');
  await expectInput(page, 'be');
});
