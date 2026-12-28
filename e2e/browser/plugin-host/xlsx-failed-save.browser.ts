import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';

const REFUSED = 'The file could not be written';

/** Runs in each worker before its own script: its engine fails to write the file while told to, with an error or a trap. */
function failSaves(refused: string) {
  let fails: 'refused' | 'trap' | null = null;
  new BroadcastChannel('saves-fail').onmessage = ({ data, target }) => {
    if (data === 'heard') return;
    fails = data;
    (target as BroadcastChannel).postMessage('heard');
  };
  const wrap = (instance: WebAssembly.Instance) => {
    const write = instance.exports.xlsxdocument_saveBytes as ((...args: unknown[]) => unknown) | undefined;
    if (write) Object.defineProperty(instance, 'exports', { value: { ...instance.exports,
      xlsxdocument_saveBytes: (...args: unknown[]) => {
        if (fails === 'refused') throw new Error(refused);
        if (fails === 'trap') throw new WebAssembly.RuntimeError('unreachable');
        return write(...args);
      } } });
  };
  const engine = WebAssembly as unknown as Record<string, (...args: unknown[]) =>
    Promise<WebAssembly.Instance | WebAssembly.WebAssemblyInstantiatedSource>>;
  for (const name of ['instantiate', 'instantiateStreaming']) {
    const load = engine[name]!;
    engine[name] = async (...args) => {
      const result = await load.apply(WebAssembly, args);
      wrap('instance' in result ? result.instance : result);
      return result;
    };
  }
}

async function open(page: Page, query: string) {
  await page.addInitScript((before) => {
    const probe = window as unknown as { savesFailWorkers: number };
    probe.savesFailWorkers = 0;
    const script = (source: string) => URL.createObjectURL(new Blob([source], { type: 'text/javascript' }));
    const patch = script(before);
    window.Worker = new Proxy(window.Worker, {
      construct(target, [url, options]) {
        probe.savesFailWorkers += 1;
        return Reflect.construct(target, [
          script(`import ${JSON.stringify(patch)}; import ${JSON.stringify(new URL(url, location.href).href)};`), options,
        ]);
      },
    });
  }, `(${failSaves})(${JSON.stringify(REFUSED)})`);
  await page.goto(`/xlsx-worker-editor.html?${query}`);
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
}

async function savesFail(page: Page, how: 'refused' | 'trap' | null) {
  await page.evaluate((how) => new Promise<void>((resolve) => {
    let left = (window as unknown as { savesFailWorkers: number }).savesFailWorkers;
    const channel = new BroadcastChannel('saves-fail');
    channel.onmessage = ({ data }) => { if (data === 'heard' && --left === 0) { channel.close(); resolve(); } };
    channel.postMessage(how);
  }), how);
}

const errors = (page: Page) => page.evaluate(() => window.__xlsxWorkerEditor.errors);
const saves = (page: Page) => page.evaluate(() => window.__xlsxWorkerEditor.saves.length);
const cells = (page: Page, range: string, index = 0) => pinnedEvaluate(page,
  ({ range, index }) => window.__xlsxWorkerEditor.peerless!.cells(0, range, index), { range, index });

for (const how of ['key', 'button'] as const) {
  test(`a save the engine refuses leaves the workbook open for the ${how}`, async ({ page }) => {
    await open(page, 'asyncApi=1');
    const scroll = page.getByTestId('xlsx-scroll');
    const save = async () => {
      if (how === 'button') return page.getByRole('button', { name: 'Save', exact: true }).first().click();
      await scroll.focus();
      await scroll.press('ControlOrMeta+s');
    };
    const formula = page.getByTestId('xlsx-formula-input');
    await formula.fill('kept');
    await formula.press('Enter');
    await expect.poll(() => cells(page, 'A1')).toEqual([['kept']]);

    await savesFail(page, 'refused');
    await save();
    await expect.poll(() => errors(page)).toEqual([REFUSED]);
    await expect(page.getByTestId('xlsx-error')).toHaveCount(0);
    expect(await saves(page)).toBe(0);
    expect(await cells(page, 'A1')).toEqual([['kept']]);

    await savesFail(page, null);
    await save();
    await expect.poll(() => saves(page)).toBe(1);
    const { default: JSZip } = await import('jszip');
    const zip = await JSZip.loadAsync(new Uint8Array(await page.evaluate(() => window.__xlsxWorkerEditor.saves[0]!)));
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('kept');

    await scroll.focus();
    await scroll.press('ControlOrMeta+z');
    await expect.poll(() => cells(page, 'A1')).toEqual([['initial']]);
    expect(await errors(page)).toEqual([REFUSED]);
  });
}

test('a save in which the engine traps ends the session and tells the host once', async ({ page }) => {
  await open(page, 'asyncApi=1');
  await savesFail(page, 'trap');
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press('ControlOrMeta+s');
  await expect(page.getByTestId('xlsx-error')).toBeVisible();
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.peerless!.failure())).toContain('session failed');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.peerless!.editor.commands.execute('save', null)))
    .toMatchObject({ ok: false });
  expect(await errors(page)).toHaveLength(1);
  expect(await saves(page)).toBe(0);
});

test('edits of another person arrive after a save the engine refuses', async ({ page }) => {
  await open(page, 'collaboration=1');
  const editor = (index: number) => page.locator(`[data-peerless-editor="${index}"]`);
  await savesFail(page, 'refused');
  const scroll = editor(0).getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press('ControlOrMeta+s');
  await expect.poll(() => errors(page)).toEqual([REFUSED]);

  for (const [from, value] of [[1, 'from the other'], [0, 'and back']] as const) {
    const formula = editor(from).getByTestId('xlsx-formula-input');
    await formula.fill(value);
    await formula.press('Enter');
    const both = () => Promise.all([0, 1].map((index) => cells(page, 'A1:A2', index)));
    await expect.poll(async () => (await both()).every((read) => JSON.stringify(read).includes(value))).toBe(true);
  }
  await expect(page.getByTestId('xlsx-error')).toHaveCount(0);
  expect(await errors(page)).toEqual([REFUSED]);
});
