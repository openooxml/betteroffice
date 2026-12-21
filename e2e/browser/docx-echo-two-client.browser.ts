import { expect, test, type Locator, type Page } from 'playwright/test';
import JSZip from 'jszip';
import type { DocxCommandAck, DocxCommandEnvelope, DocxCommandFrame } from '../../packages/docx/src/yrs/residentCommandProtocol';
import type { DocxEngineWorkerRequest, DocxEngineWorkerResponse } from '../../packages/docx/src/yrs/residentEngineWorkerProtocol';
import { documentBytes } from './edfont-document';
import { pinnedEvaluate } from './pinned-evaluate';
import type {} from './plugin-host/docx-peerless-collab-probe';

interface EchoWire {
  commands: Pick<DocxCommandEnvelope, 'kind' | 'seq'>[];
  acks: DocxCommandAck[];
  frames: DocxCommandFrame[];
  hold: boolean;
  release(): void;
}

declare global { interface Window { __docxEchoWire: EchoWire } }

const line = (inserted = '') => `가나${inserted} echo 한국 text`;
const input = (page: Page, index: number) => page.locator(`[data-editor="${index}"] textarea.paged-editor__input`);
const canvas = (page: Page) => page.locator('[data-editor="0"] .canvas-page[data-page-index="0"] canvas');
const pixels = (page: Page) => canvas(page).evaluate(element => (element as HTMLCanvasElement).toDataURL());
const paint = (page: Page) => pinnedEvaluate(page, () => new Promise<void>(resolve => {
  requestAnimationFrame(() => requestAnimationFrame(() => resolve()));
}));

async function installWire(page: Page, workerReadOnly: boolean) {
  await page.addInitScript(workerReadOnly => {
    const replayed = new WeakSet<Event>();
    const held: Array<() => void> = [];
    let left: Worker | undefined;
    const wire: EchoWire = {
      commands: [], acks: [], frames: [], hold: false,
      release() {
        wire.hold = false;
        for (const deliver of held.splice(0)) deliver();
      },
    };
    window.__docxEchoWire = wire;

    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        this.addEventListener('message', (event: MessageEvent<DocxEngineWorkerResponse>) => {
          const message = event.data;
          if (this !== left || !message.ok || replayed.has(event)) return;
          const ack = message.commandAck ?? message.commandInitial;
          const frame = ack?.frame ?? message.commandFrame?.frame;
          if (ack) wire.acks.push(ack);
          if (frame) wire.frames.push(frame);
          if (wire.hold && (message.commandAck || message.commandFrame)) {
            event.stopImmediatePropagation();
            held.push(() => {
              const reply = new MessageEvent('message', { data: message });
              replayed.add(reply);
              this.dispatchEvent(reply);
            });
          } else if (workerReadOnly && ack?.editState?.readOnly) {
            // Keep the host on its editable snapshot until the worker answers the attempted edit.
            ack.editState.readOnly = false;
          }
        }, true);
      }

      postMessage(message: unknown, transfer?: Transferable[] | StructuredSerializeOptions) {
        const request = message as DocxEngineWorkerRequest;
        if (request.type === 'openSource' && request.source.collaboration && !request.source.collaboration.initialUpdate) {
          left = this;
          wire.commands.length = 0;
          wire.acks.length = 0;
          wire.frames.length = 0;
        }
        if (this === left) {
          if (request.type === 'edit') {
            const { kind, seq } = request.command;
            wire.commands.push({ kind, seq });
          }
          if (workerReadOnly && request.type === 'commandInit') {
            message = { ...request, request: { ...request.request, readOnly: true } };
          }
        }
        if (Array.isArray(transfer)) super.postMessage(message, transfer);
        else super.postMessage(message, transfer);
      }
    };
  }, workerReadOnly);
}

async function open(page: Page, workerReadOnly = false) {
  const zip = await JSZip.loadAsync(await documentBytes());
  const xml = await zip.file('word/document.xml')!.async('string');
  const paragraph = (value: string, eastAsia = 'Liberation Sans') => '<w:p><w:r><w:rPr>' +
    `<w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:eastAsia="${eastAsia}"/><w:sz w:val="22"/>` +
    `</w:rPr><w:t xml:space="preserve">${value}</w:t></w:r></w:p>`;
  const body = paragraph('TopMoved') + paragraph(line(), 'Noto Sans KR');
  zip.file('word/document.xml', xml.replace(/<w:body>.*?<w:sectPr>/, `<w:body>${body}<w:sectPr>`));
  const bytes = await zip.generateAsync({ type: 'uint8array' });

  await installWire(page, workerReadOnly);
  await page.goto('/docx-peerless-collab.html?korean');
  await page.waitForFunction(() => '__docxPeerlessCollab' in window);
  await pinnedEvaluate(page, async bytes => {
    await window.__docxPeerlessCollab.ready;
    await window.__docxPeerlessCollab.load(bytes);
  }, Array.from(bytes));
  await expect.poll(() => page.evaluate(() => [0, 1].every(index => window.__docxPeerlessCollab.synced(index)))).toBe(true);
  await expect(canvas(page)).toBeVisible();
  for (const index of [0, 1]) await expect(input(page, index)).toBeEditable();
  await expectText(page, `TopMoved\n${line()}`);
}

async function expectText(page: Page, expected: string) {
  for (const index of [0, 1]) {
    await expect.poll(() => pinnedEvaluate(page, index => window.__docxPeerlessCollab.text(index), index)).toBe(expected);
  }
}

async function placeCaret(page: Page) {
  const local = input(page, 0);
  await local.focus();
  await local.press('ControlOrMeta+End');
  await local.press('Home');
  await local.press('ArrowRight');
  await local.press('ArrowRight');
  await expect.poll(() => page.evaluate(expected => {
    const { commands, frames } = window.__docxEchoWire;
    const frame = frames.at(-1);
    const context = frame?.payload.echoContext;
    const seq = commands.at(-1)?.seq;
    return frame !== undefined && seq !== undefined && frame.coversThroughSeq >= seq && context?.text === expected &&
      context.boundaries.some(boundary => boundary.utf16 === 2 && boundary.grapheme === context.selection.focusGrapheme) &&
      new Set(context.glyphs?.faces?.map(face => face.fontId)).size >= 2 &&
      context.glyphs?.typed?.some(characters => characters.includes('x')) === true;
  }, line())).toBe(true);
  await paint(page);
  return local;
}

async function beforeInput(target: Locator, inputType: string) {
  await target.evaluate((element, inputType) => element.dispatchEvent(new InputEvent('beforeinput', {
    bubbles: true, cancelable: true, inputType,
  })), inputType);
}

async function compose(target: Locator, data: string, start: boolean) {
  await target.evaluate((element, { data, start }) => {
    if (start) element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }));
    (element as HTMLTextAreaElement).value = data;
    element.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data }));
    element.dispatchEvent(new InputEvent('beforeinput', {
      bubbles: true, cancelable: true, inputType: 'insertCompositionText', data, isComposing: true,
    }));
    element.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data, isComposing: true }));
  }, { data, start });
}

async function endComposition(target: Locator, data: string) {
  await target.evaluate((element, data) => element.dispatchEvent(new CompositionEvent('compositionend', {
    bubbles: true, data,
  })), data);
}

async function holdReplies(page: Page) {
  return page.evaluate(() => {
    const wire = window.__docxEchoWire;
    wire.hold = true;
    return wire.commands.length;
  });
}

async function coveringFrame(page: Page, start: number, kind: string, status: 'applied' | 'refused') {
  const result = await page.waitForFunction(({ start, kind, status }) => {
    const { commands, acks, frames } = window.__docxEchoWire;
    const outcomes = acks.flatMap(ack => ack.outcomes);
    const command = commands.slice(start).find(command => (kind === 'remote'
      ? ['applyRemoteUpdate', 'applyRemoteUpdateChunks', 'collabPipe'].includes(command.kind)
      : command.kind === kind) && outcomes.some(outcome => outcome.seq === command.seq && outcome.status === status));
    if (!command) return null;
    const frame = frames.find(candidate => candidate.coversThroughSeq >= command.seq && (kind !== 'remote' ||
      candidate.payload.stagedPresentation?.pages.some(({ page }) => page.pageIndex === 0)));
    return frame && { revision: frame.revision,
      outcome: outcomes.find(outcome => outcome.seq === command.seq && outcome.status === status),
      y: frame.payload.caret.caretRect?.y };
  }, { start, kind, status });
  try {
    return (await result.jsonValue())!;
  } finally {
    await result.dispose();
  }
}

async function stagedPixels(page: Page, revision: number) {
  return page.evaluate(revision => {
    const frame = window.__docxEchoWire.frames.find(frame => frame.revision === revision)!;
    const item = frame.payload.stagedPresentation!.pages.find(({ page }) => page.pageIndex === 0)!;
    const target = document.createElement('canvas');
    target.width = item.bitmap.width;
    target.height = item.bitmap.height;
    target.getContext('2d')!.drawImage(item.bitmap, 0, 0);
    return target.toDataURL();
  }, revision);
}

test.afterEach(async ({ page }) => {
  if (await page.evaluate(() => '__docxPeerlessCollab' in window)) {
    expect(await page.evaluate(() => window.__docxPeerlessCollab.errors)).toEqual([]);
  }
});

for (const mode of ['Latin', 'Hangul'] as const) {
  const latin = mode === 'Latin';
  const typed = latin ? 'x' : '한';

  test(`${mode} input reconciles when a remote paragraph moves its line`, async ({ page }) => {
    await open(page);
    const remote = input(page, 1);
    await remote.focus();
    await remote.press('ControlOrMeta+Home');
    for (let offset = 0; offset < 3; offset++) await remote.press('ArrowRight');
    const local = await placeCaret(page);
    if (!latin) {
      const start = await page.evaluate(() => window.__docxEchoWire.commands.length);
      await compose(local, '하', true);
      await coveringFrame(page, start, 'replaceSelection', 'applied');
      await expect.poll(() => page.evaluate(() => window.__docxPeerlessCollab.painted(0))).toContain(line('하'));
      await expect.poll(() => pinnedEvaluate(page, () => window.__docxPeerlessCollab.text(1))).toBe(`TopMoved\n${line('하')}`);
    }
    const before = await pixels(page);
    const oldY = await page.evaluate(() => window.__docxEchoWire.frames.at(-1)!.payload.caret.caretRect!.y);
    const start = await holdReplies(page);
    if (latin) await local.pressSequentially(typed);
    else await compose(local, typed, false);
    await paint(page);
    const speculative = await pixels(page);
    if (latin) expect(speculative, 'the held keystroke painted on the original line').not.toBe(before);

    await beforeInput(remote, 'insertParagraph');
    await coveringFrame(page, start, 'insertText', 'applied');
    const moved = await coveringFrame(page, start, 'remote', 'applied');
    expect(moved.y).toBeGreaterThan(oldY);
    if (latin) expect(await pixels(page), 'the speculative pixels are still present while the move frame waits').toBe(speculative);
    const authoritative = await stagedPixels(page, moved.revision);
    await page.evaluate(() => window.__docxEchoWire.release());
    if (!latin) await endComposition(local, typed);

    await expectText(page, `Top\nMoved\n${line(typed)}`);
    await expect.poll(() => pixels(page)).toBe(authoritative);
  });

  test(`${mode} input leaves the read-only worker's text and pixels intact`, async ({ page }) => {
    await open(page, true);
    const local = await placeCaret(page);
    const before = await pixels(page);
    const start = await holdReplies(page);
    if (latin) await local.pressSequentially(typed);
    else await compose(local, typed, true);
    const refused = await coveringFrame(page, start, latin ? 'insertText' : 'replaceSelection', 'refused');
    expect(refused.outcome).toMatchObject({ reason: 'read-only', committed: false });
    await paint(page);
    if (latin) expect(await pixels(page), 'the held keystroke painted before the refusal arrived').not.toBe(before);

    await page.evaluate(() => window.__docxEchoWire.release());
    if (!latin) await endComposition(local, typed);
    await paint(page);
    await expectText(page, `TopMoved\n${line()}`);
    await expect.poll(() => pixels(page)).toBe(before);
  });
}
