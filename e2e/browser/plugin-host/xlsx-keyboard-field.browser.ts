import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import { sheetKeyboard } from '../xlsx-keyboard';
import type {} from './xlsx-worker-editor-probe';

const cells = (page: Page) =>
  pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'A1:A4', 0));
const editor = (page: Page) => page.getByTestId('xlsx-cell-editor');

async function open(page: Page) {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
}

/** Clicks the middle of a cell, once the sheet stands still: while a frame is on its way it has no places. */
async function click(page: Page, row: number, col: number) {
  const places = () => page.evaluate((at) => window.__xlsxWorkerEditor.peerless!.cellRects([at]), [row, col] as [number, number]);
  let found = null as Awaited<ReturnType<typeof places>>;
  await expect.poll(async () => (found = await places()) !== null).toBe(true);
  const [cell] = found!.rects;
  const sheet = (await page.getByTestId('xlsx-scroll').boundingBox())!;
  await page.mouse.click(sheet.x + cell!.x + cell!.width / 2, sheet.y + cell!.y + cell!.height / 2);
}

/** Clicks A2 as a person does. */
async function press(page: Page) {
  await open(page);
  await click(page, 1, 0);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A2');
  await expect(sheetKeyboard(page)).toHaveCount(1);
}

/** Clicks A2 and returns the browser's own input method commands. */
async function select(page: Page) {
  await press(page);
  const cdp = await page.context().newCDPSession(page);
  const compose = (text: string) =>
    cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
  return { compose, insert: (text: string) => cdp.send('Input.insertText', { text }) };
}

test('a word that begins with an accent is typed straight onto a cell', async ({ page }) => {
  const { compose, insert } = await select(page);
  await compose('´');
  await insert('á');
  await expect(editor(page)).toHaveValue('á');
  await page.keyboard.type('rea');
  await expect(editor(page)).toHaveValue('área');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['área'], [''], ['']]);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A3');
  await page.keyboard.press('ControlOrMeta+z');
  await expect.poll(() => cells(page)).toEqual([['initial'], [''], [''], ['']]);
});

for (const [name, parts, word] of [
  ['Japanese', ['k', 'か', 'かん', 'かんじ', '漢字'], '漢字'],
  ['Chinese', ['n', 'ni', 'ni hao', '你好'], '你好'],
  ['Korean', ['ㅎ', '하', '한'], '한'],
] as const) {
  test(`${name} is composed straight onto a cell, where it will stand`, async ({ page }) => {
    const { compose, insert } = await select(page);
    for (const part of parts) {
      await compose(part);
      await expect(editor(page)).toHaveValue(part);
      await expect(editor(page)).toBeVisible();
    }
    await insert(word);
    await page.keyboard.press('Enter');
    await expect.poll(() => cells(page)).toEqual([['initial'], [word], [''], ['']]);
  });
}

test('Escape gives the cell back what it held, however the word began', async ({ page }) => {
  const { compose, insert } = await select(page);
  await page.keyboard.press('ArrowUp');
  await compose('é');
  await insert('é');
  await page.keyboard.type('poca');
  await page.keyboard.press('Escape');
  await expect(editor(page)).toHaveCount(0);
  await compose('´');
  await compose('');
  await expect(editor(page)).toHaveCount(0);
  await expect(sheetKeyboard(page)).toHaveCount(1);
  await page.keyboard.press('ArrowDown');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A2');
  await expect.poll(() => cells(page)).toEqual([['initial'], [''], [''], ['']]);
});

test('a press on another cell while the first letter is composed keeps the text', async ({ page }) => {
  const { compose } = await select(page);
  await compose('か');
  await click(page, 3, 0);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A4');
  await page.keyboard.type('next');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['か'], [''], ['next']]);
});

test('plain letters, F2, double click, Delete and the shortcuts work from the field', async ({ page }) => {
  await select(page);
  await page.keyboard.type('plain', { delay: 0 });
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['plain'], [''], ['']]);
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('F2');
  await expect(editor(page)).toHaveValue('plain');
  await page.keyboard.type('er');
  await page.keyboard.press('Tab');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['plainer'], [''], ['']]);
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('Delete');
  await expect.poll(() => cells(page)).toEqual([['initial'], [''], [''], ['']]);
  await page.keyboard.press('ControlOrMeta+z');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['plainer'], [''], ['']]);
  await page.keyboard.press('ControlOrMeta+a');
  await expect(page.getByTestId('xlsx-keyboard-field')).toHaveValue('');
  await expect(editor(page)).toHaveCount(0);
});

test('copy and paste act on the cells, not on the field', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await select(page);
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('ControlOrMeta+c');
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe('initial');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ControlOrMeta+v');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['initial'], [''], ['']]);
  await expect(editor(page)).toHaveCount(0);
  await expect(page.getByTestId('xlsx-keyboard-field')).toHaveValue('');
});

test('the keyboard comes back to the sheet from the toolbar', async ({ page }) => {
  await select(page);
  for (let i = 0; i < 3; i++) await page.keyboard.press('F6');
  await expect(sheetKeyboard(page)).toHaveCount(1);
  await page.keyboard.type('x');
  await expect(editor(page)).toHaveValue('x');
});

/** Keeps the worker from answering where a jump ends until it is released. */
async function jumpRight(page: Page) {
  await page.evaluate(() => {
    const held: (() => void)[] = [];
    let holding = true;
    const post = Worker.prototype.postMessage;
    Worker.prototype.postMessage = function (this: Worker, ...args: [unknown, StructuredSerializeOptions?]) {
      const message = args[0] as { kind?: string; method?: string } | undefined;
      if (holding && message?.kind === 'call' && message.method === 'selectionData') { held.push(() => post.apply(this, args)); return; }
      post.apply(this, args);
    } as Worker['postMessage'];
    Object.assign(window, { heldJumps: () => held.length, answerJump: () => { holding = false; held.splice(0).forEach((send) => send()); } });
  });
  await page.keyboard.press('ControlOrMeta+ArrowRight');
  await expect.poll(() => page.evaluate(() => (window as unknown as { heldJumps(): number }).heldJumps())).toBeGreaterThan(0);
  return () => page.evaluate(() => (window as unknown as { answerJump(): void }).answerJump());
}

const typedAfterJump = (page: Page) =>
  pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'A1:B1', 0));

for (const how of ['composed', 'inserted'] as const) {
  test(`a word whose accent is ${how} behind a jump that is not answered yet arrives whole`, async ({ page }) => {
    const { compose, insert } = await select(page);
    await page.keyboard.press('ArrowUp');
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
    const answer = await jumpRight(page);
    await page.keyboard.type('caf');
    if (how === 'composed') await compose('´');
    await insert('é');
    await page.keyboard.type('s');
    await answer();
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B1');
    await expect(editor(page)).toHaveValue('cafés');
    await page.keyboard.press('Enter');
    await expect.poll(() => typedAfterJump(page)).toEqual([['initial', 'cafés']]);
  });
}

test('a word still being composed when a jump is answered shows in the new cell and keeps its place in the order', async ({ page }) => {
  const { compose, insert } = await select(page);
  await page.keyboard.press('ArrowUp');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  const answer = await jumpRight(page);
  await page.keyboard.type('ca');
  await page.keyboard.press('Enter');
  await compose('k');
  await compose('か');
  const field = page.getByTestId('xlsx-keyboard-field');
  await expect(field).toHaveCSS('opacity', '0');
  await answer();
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B2');
  await expect.poll(() => typedAfterJump(page)).toEqual([['initial', 'ca']]);
  await expect(field).toHaveCSS('opacity', '1');
  await expect(field).toHaveValue('か');
  await compose('かん');
  await insert('かん');
  await expect(editor(page)).toHaveValue('かん');
  await page.keyboard.press('Enter');
  await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'B1:B2', 0)))
    .toEqual([['ca'], ['かん']]);
});

test('a press on the cell before while a word is composed behind a jump goes there', async ({ page }) => {
  const { compose } = await select(page);
  await page.keyboard.press('ArrowUp');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  const answer = await jumpRight(page);
  await page.keyboard.type('x');
  await page.keyboard.press('Enter');
  await compose('か');
  await answer();
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B2');
  await click(page, 0, 1);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B1');
  await page.keyboard.type('z');
  await page.keyboard.press('Enter');
  await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'B1:B2', 0)))
    .toEqual([['z'], ['か']]);
});

type Place = { x: number; y: number };
const PRESSES: Record<string, (page: Page, places: Record<'A2' | 'A4', Place>) => Promise<void>> = {
  'another cell': (page, { A2 }) => page.mouse.click(A2.x, A2.y),
  'a link': (page, { A4 }) => page.mouse.click(A4.x, A4.y),
  'a drag': async (page, { A2, A4 }) => {
    await page.mouse.move(A2.x, A2.y);
    await page.mouse.down();
    await page.mouse.move(A4.x, A4.y, { steps: 4 });
    await page.mouse.up();
  },
  'a column header': (page) => page.locator('[data-testid="xlsx-column-headers"] [data-col="2"]').click(),
  'the corner': (page) => page.getByTestId('xlsx-grid-corner').click(),
  'another sheet': (page) => page.getByTestId('xlsx-sheet-tabs').getByRole('tab', { name: 'Other' }).click(),
};

/** Types two letters behind a jump, presses somewhere and types on at once; the jump is answered before the press or after it. */
async function pressAfter(page: Page, second: 'typed' | 'composed', answered: 'before' | 'after', where: string) {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1&headers=1&variant=link');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await page.evaluate(() => {
    const opened: unknown[] = [];
    window.open = (href) => { opened.push(href); return null; };
    Object.assign(window, { openedLinks: opened });
  });
  await click(page, 0, 0);
  const { rects: [A2, A4] } = (await page.evaluate(() => window.__xlsxWorkerEditor.peerless!.cellRects([[1, 0], [3, 0]])))!;
  const sheet = (await page.getByTestId('xlsx-scroll').boundingBox())!;
  const middle = (cell: { x: number; y: number; width: number; height: number }) =>
    ({ x: sheet.x + cell.x + cell.width / 2, y: sheet.y + cell.y + cell.height / 2 });
  const answer = await jumpRight(page);
  await page.keyboard.type('x');
  if (second === 'typed') await page.keyboard.type('é');
  else await (await page.context().newCDPSession(page)).send('Input.imeSetComposition', { text: 'é', selectionStart: 1, selectionEnd: 1 });
  if (answered === 'before') {
    await answer();
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B1');
  }
  await PRESSES[where]!(page, { A2: middle(A2!), A4: middle(A4!) });
  await page.keyboard.type('z');
  await page.keyboard.press('Enter');
  if (answered === 'after') await answer();
  const held = () => pinnedEvaluate(page, async () => {
    const { peerless } = window.__xlsxWorkerEditor;
    return [await peerless!.cells(0, 'A1:C4', 0), await peerless!.cells(1, 'A1:B2', 0)];
  });
  let last = '';
  await expect.poll(async () => {
    const before = last;
    last = JSON.stringify(await held());
    return last === before && /é|"z"/.test(last);
  }, { intervals: [700] }).toBe(true);
  return { cells: await held(), opened: await page.evaluate(() => (window as unknown as { openedLinks: unknown[] }).openedLinks),
    selection: await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.selection(0)) };
}

for (const [answered, places] of [['before', ['the corner', 'another sheet']], ['after', Object.keys(PRESSES)]] as const) {
  for (const where of places) {
    test(`a press on ${where}, the jump answered ${answered} it, does the same whether a letter was typed or is still composed`, async ({ page }) => {
      const typed = await pressAfter(page, 'typed', answered, where);
      if (answered === 'before') expect(typed.cells[0]![0]![1]).toBe('xé');
      expect(typed.opened).toHaveLength(where === 'a link' ? 1 : 0);
      expect(await pressAfter(page, 'composed', answered, where)).toEqual(typed);
    });
  }
}

test('Escape takes back a word begun behind a jump and composed on in the open cell', async ({ page }) => {
  const { compose, insert } = await select(page);
  await page.keyboard.press('ArrowUp');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  const answer = await jumpRight(page);
  await compose('한');
  await insert('한');
  await answer();
  await expect(editor(page)).toHaveValue('한');
  await compose('글');
  await insert('글');
  await expect(editor(page)).toHaveValue('한글');
  await page.keyboard.press('Escape');
  await expect(editor(page)).toHaveCount(0);
  await expect.poll(() => typedAfterJump(page)).toEqual([['initial', '1']]);
});

test('Escape after a cancelled accent behind a jump leaves the new cell as it was', async ({ page }) => {
  const { compose } = await select(page);
  await page.keyboard.press('ArrowUp');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  const answer = await jumpRight(page);
  await page.keyboard.type('c');
  await compose('´');
  await compose('');
  await page.keyboard.press('Escape');
  await answer();
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B1');
  await expect(editor(page)).toHaveCount(0);
  await page.keyboard.press('ArrowDown');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B2');
  await expect.poll(() => typedAfterJump(page)).toEqual([['initial', '1']]);
});

test('an accent inserted over a selection made behind a jump replaces it', async ({ page }) => {
  const { insert } = await select(page);
  await page.keyboard.press('ArrowUp');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  const answer = await jumpRight(page);
  await page.keyboard.type('c');
  await page.keyboard.press('Shift+ArrowLeft');
  await insert('é');
  await answer();
  await expect(editor(page)).toHaveValue('é');
});

test('text the browser inserts without composing opens the cell, in any browser', async ({ page }) => {
  await press(page);
  await page.keyboard.insertText('é');
  await expect(editor(page)).toHaveValue('é');
  await page.keyboard.type('poca');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['época'], [''], ['']]);
});

test('composition events open the cell and leave it writable, in any browser', async ({ page }) => {
  await press(page);
  const field = page.getByTestId('xlsx-keyboard-field').or(editor(page));
  const compose = (type: string, data: string) => field.evaluate((input, [type, data]) => {
    input.dispatchEvent(new CompositionEvent(type!, { data, bubbles: true }));
  }, [type, data]);
  await compose('compositionstart', '');
  await expect(editor(page)).toBeEditable();
  await page.keyboard.insertText('か');
  await page.keyboard.insertText('ん');
  await compose('compositionend', 'かん');
  await expect(editor(page)).toHaveValue('かん');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['かん'], [''], ['']]);
});

test('a workbook that becomes read-only hands the keyboard from the field to the sheet, in any browser', async ({ page }) => {
  await press(page);
  await expect(page.getByTestId('xlsx-keyboard-field')).toBeFocused();
  await page.evaluate(() => window.__xlsxWorkerEditor.setReadOnly(true));
  await expect(page.getByTestId('xlsx-keyboard-field')).toHaveCount(0);
  await expect(page.getByTestId('xlsx-scroll')).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await expect(page.getByTestId('xlsx-live-region')).toContainText('A3');
});
