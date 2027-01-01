import { expect, test, type Page } from 'playwright/test';
import type {} from './docx-peerless-collab-probe';

type Place = 'before its edit is sent' | 'once its edit is sent' | 'between its change and its answer' | 'behind its answer';
/** When the first editor's worker is lost: at which place of the first edit of these kinds. */
interface Loss { at: Place | null; kinds: string[]; lost: string | null; workers: number }
declare global { interface Window { __loss: Loss } }

const CASES: [name: string, act: (page: Page) => Promise<unknown>, kinds: string[], at: Place, arrives: boolean][] = [
  ['a letter', page => page.keyboard.type('x'), ['insertText', 'replaceSelection'], 'before its edit is sent', false],
  ['Enter', page => page.keyboard.press('Enter'), ['paragraphBreak'], 'once its edit is sent', false],
  ['a held Delete over a line end', async page => { for (let press = 0; press < 3; press++) await page.keyboard.press('Delete'); }, ['deleteForward'], 'between its change and its answer', true],
  ['undo', page => page.keyboard.press('ControlOrMeta+z'), ['undo'], 'between its change and its answer', true],
  ['bold', async page => { await page.keyboard.press('Shift+Home'); await page.keyboard.press('ControlOrMeta+b'); }, ['toggleMark'], 'behind its answer', false],
];
const LINES = [' one', 'two', 'three'];

const input = (page: Page, index: number) => page.locator(`[data-editor="${index}"] textarea.paged-editor__input`);
const text = (page: Page, index: number, view: 'accepted' | 'original' = 'accepted') => page.evaluate(([index, view]) => window.__docxPeerlessCollab.text(index, view), [index, view] as const);
const loss = (page: Page) => page.evaluate(() => window.__loss);
const synced = (page: Page) => expect.poll(() => page.evaluate(() => [0, 1].every(index => window.__docxPeerlessCollab.synced(index)))).toBe(true);
async function bothAreEqual(page: Page) {
  await expect.poll(async () => {
    const [first, second] = await page.evaluate(() => Promise.all([0, 1].map(index => window.__docxPeerlessCollab.stateVector(index))));
    return JSON.stringify(first) === JSON.stringify(second);
  }).toBe(true);
  for (const view of ['accepted', 'original'] as const) expect(await text(page, 0, view)).toBe(await text(page, 1, view));
}
async function typeAt(page: Page, index: number, key: 'Home' | 'End', value: string) {
  await input(page, index).focus();
  await page.keyboard.press(`ControlOrMeta+${key}`);
  await page.keyboard.type(value);
}

test.beforeEach(({ page }) => page.addInitScript(() => {
  const loss: Loss = window.__loss = { at: null, kinds: [], lost: null, workers: 0 };
  window.Worker = class extends Worker {
    first = false;
    sent = -1;
    gone = false;
    constructor(url: string | URL, options?: WorkerOptions) {
      super(url, options);
      if (loss.lost) loss.workers++;
      this.addEventListener('message', event => {
        // Nothing a lost worker still sends arrives.
        if (this.gone && event.isTrusted) return event.stopImmediatePropagation();
        if (loss.lost || this.sent < 0 || !event.data?.commandAck?.outcomes?.some(({ seq }: { seq: number }) => seq === this.sent)) return;
        if (loss.at === 'behind its answer') return this.lose();
        event.stopImmediatePropagation();
        this.lose();
        // The change reaches the other person, its answer is lost.
        const { collabUpdates } = event.data;
        if (collabUpdates) this.dispatchEvent(new MessageEvent('message', { data: { id: -1, ok: true, collabUpdates } }));
      });
    }
    lose() {
      loss.lost = loss.at;
      this.gone = true;
      setTimeout(() => {
        // Before its end: in WebKit an ended worker receives no event.
        this.dispatchEvent(new ErrorEvent('error', { message: 'Worker lost', error: new Error('Worker lost') }));
        this.terminate();
      });
    }
    override postMessage(message: any, options?: any) {
      const person = message?.source?.collaboration?.clientId;
      if (message?.type === 'openSource' && person !== undefined) this.first = person % 2 === 0;
      const meant = this.first && loss.at && !loss.lost && this.sent < 0 && message?.type === 'edit' && loss.kinds.includes(message.command.kind);
      if (meant && loss.at === 'before its edit is sent') return this.lose();
      super.postMessage(message, Array.isArray(options) ? { transfer: options } : options);
      if (meant && loss.at === 'once its edit is sent') return this.lose();
      if (meant) this.sent = message.command.seq;
    }
  };
}));

for (const [name, act, kinds, at, arrives] of CASES) test(`a worker lost ${at} (${name}) is told, and the other person keeps the document`, async ({ page }) => {
  await page.goto('/docx-peerless-collab.html');
  await page.waitForFunction(() => '__docxPeerlessCollab' in window);
  await page.evaluate(() => window.__docxPeerlessCollab.ready);
  await synced(page);
  // The first person opens again from here: older than everything typed below.
  await page.evaluate(() => window.__docxPeerlessCollab.checkpoint(0));
  await typeAt(page, 0, 'End', LINES[0]!);
  for (const line of LINES.slice(1)) { await page.keyboard.press('Enter'); await page.keyboard.type(line); }
  await typeAt(page, 1, 'Home', 'B ');
  await bothAreEqual(page);
  const before = await text(page, 1), person = await page.evaluate(() => window.__docxPeerlessCollab.clientId(0));

  await input(page, 0).focus();
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('End');
  await page.evaluate(([at, kinds]) => { Object.assign(window.__loss, { at, kinds }); }, [at, kinds] as const);
  await act(page);
  await expect(page.locator('[data-editor="0"]').getByRole('alert')).toContainText('could not restore your recent changes');
  expect((await loss(page)).lost).toBe(at);
  if (arrives) await expect.poll(() => text(page, 1)).not.toBe(before);
  const kept = await text(page, 1);
  if (!arrives) expect(kept).toBe(before);
  await typeAt(page, 1, 'Home', 'still ');
  await expect.poll(() => text(page, 1)).toBe(`still ${kept}`);
  expect((await loss(page)).workers).toBe(0);

  await page.evaluate(() => window.__docxPeerlessCollab.rejoin(0));
  await synced(page);
  await bothAreEqual(page);
  expect(await text(page, 0)).toBe(`still ${kept}`);
  expect(await page.evaluate(() => window.__docxPeerlessCollab.clientId(0))).not.toBe(person);
  await typeAt(page, 0, 'End', ' again');
  await typeAt(page, 1, 'Home', 'B, ');
  await bothAreEqual(page);
  expect(await text(page, 1)).toBe(`B, still ${kept} again`);
});
