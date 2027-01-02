import './peerlessTestCapabilities';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, mock, spyOn } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { Suspense } from 'react';
import type { TextBoxPrimitive } from '@betteroffice/pptx';
import type {
  PptxWorkerSession, PresentationCommandClient, PresentationCommandEnvelope, PresentationCommandEvents,
  PresentationCommandMethods,
} from '@betteroffice/pptx/worker';
import { decodeCommandDisplayList } from '@betteroffice/pptx/worker';
import { createSessionHost } from '@betteroffice/shared/office-session/host';
import { createInProcessPair } from '@betteroffice/shared/office-session/testing/inProcessTransport';
import { createPptxWorkerSession } from '../../../pptx/src/session/commandSession';
import { registerPresentationCommandHandlers } from '../../../pptx/src/session/commandHost';
import * as wasm from '../../../pptx/src/wasm/loader';
import { PptxEditor } from '../PptxEditor';
import { peerlessSessionOpener } from './usePeerlessPresentation';
import type { PptxAsyncEditorApi } from './createPeerlessEditorApi';
import type { PptxAsyncEditorProps } from '../PptxEditor';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');
export const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(await readFile(
  new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url))) }] as const;
const restorers: (() => void)[] = [];
let client: PresentationCommandClient;
let recoveryUpdate: ArrayBuffer | undefined;
let commands: PresentationCommandEnvelope[];
let owner: PptxWorkerSession | undefined;
let holding = false;
let unknownNext = false;
let held: (() => void)[] = [];
let firstHeld: ReturnType<typeof deferred<void>>;
let releaseReplies = () => {};
let crashWorker = () => {};
let suspensions = 0;
const suspended = new Promise<void>(() => {});
export let waits: ReturnType<typeof testWaits>;

function Suspend({ active }: { active: boolean }) {
  if (active) { suspensions++; throw suspended; }
  return null;
}

function testWaits() {
  const controller = new AbortController();
  const { signal } = controller;
  function wait<T>(promise: Promise<T>, expected: string, received?: () => unknown) {
    return new Promise<T>((done, reject) => {
      const abort = () => {
        const last = received ? `, received ${JSON.stringify(received())}` : '';
        reject(Object.assign(new Error(`${signal.reason.message} while waiting for ${expected}${last}`), { cause: signal.reason }));
      };
      if (signal.aborted) abort();
      else signal.addEventListener('abort', abort, { once: true });
      promise.then(done, reject).finally(() => signal.removeEventListener('abort', abort));
    });
  }
  return { wait, fail: (error: Error) => controller.abort(error) };
}

export function deferred<T = void>() {
  const { wait } = waits;
  let resolved = false;
  let resolve!: (value: T) => void;
  const promise = new Promise<T>(done => { resolve = value => { resolved = true; done(value); }; });
  return { promise, resolve, wait: (expected: string, received?: () => unknown) =>
    wait(promise, expected, received ?? (() => ({ resolved }))) };
}

let standardDeck: Promise<Uint8Array> | undefined;

export async function deck(small = false): Promise<Uint8Array> {
  if (small) return buildDeck(true);
  return (await (standardDeck ??= buildDeck(false))).slice();
}

const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function slideZip() {
  const zip = new JSZip();
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
  const slide = `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="6000000" cy="2400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${['alpha beta', 'x', 'alpha beta'].map((text) => `<a:p><a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  return { zip, slide };
}

export function singleSlideDeck(edit: (xml: string) => string = xml => xml) {
  const { zip, slide } = slideZip();
  zip.file('ppt/slides/slide1.xml', edit(slide));
  return zip.generateAsync({ type: 'uint8array' });
}

async function buildDeck(small: boolean): Promise<Uint8Array> {
  const { zip, slide } = slideZip();
  const xml = small ? slide.replace('cx="6000000" cy="2400000"', 'cx="40000" cy="40000"') : slide;
  zip.file('ppt/slides/slide1.xml', xml);
  zip.file('ppt/slides/slide2.xml', xml);
  zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace('</Types>',
    '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>'));
  zip.file('ppt/presentation.xml', (await zip.file('ppt/presentation.xml')!.async('string')).replace('</p:sldIdLst>',
    '<p:sldId id="257" r:id="rId2"/></p:sldIdLst>'));
  zip.file('ppt/_rels/presentation.xml.rels', (await zip.file('ppt/_rels/presentation.xml.rels')!.async('string')).replace('</Relationships>',
    `<Relationship Id="rId2" Type="${rel}/slide" Target="slides/slide2.xml"/></Relationships>`));
  return zip.generateAsync({ type: 'uint8array' });
}

beforeAll(async () => {
  await wasm.initWasm(await readFile(new URL('../../../pptx/src/wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
});

beforeEach(() => {
  waits = testWaits();
  const { fail } = waits;
  const originalRect = HTMLElement.prototype.getBoundingClientRect;
  const toolbarRect = spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function (this: HTMLElement) {
    const rect = originalRect.call(this);
    return this.getAttribute('role') === 'toolbar' ? { ...rect.toJSON(), width: 4000 } as DOMRect : rect;
  });
  restorers.push(() => toolbarRect.mockRestore());
  commands = [];
  holding = false; unknownNext = false; held = []; suspensions = 0;

  owner = undefined;
  recoveryUpdate = undefined;
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { configurable: true, value: class {} });
  restorers.push(() => {
    if (worker) Object.defineProperty(globalThis, 'Worker', worker);
    else Reflect.deleteProperty(globalThis, 'Worker');
  });
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation((function (this: HTMLCanvasElement) {
    return new Proxy({ canvas: this, measureText: (text: string) => ({ width: text.length * 10 }) }, {
      get(target, key) { return key in target ? Reflect.get(target, key) : () => {}; },
    }) as unknown as CanvasRenderingContext2D;
  }) as unknown as HTMLCanvasElement['getContext']);
  restorers.push(() => context.mockRestore());
  for (const [property, extent] of [['clientWidth', 1000], ['clientHeight', 580]] as const) {
    const original = Object.getOwnPropertyDescriptor(HTMLElement.prototype, property);
    Object.defineProperty(HTMLElement.prototype, property, { configurable: true,
      get(this: HTMLElement) { return extent; } });
    restorers.push(() => {
      if (original) Object.defineProperty(HTMLElement.prototype, property, original);
      else Reflect.deleteProperty(HTMLElement.prototype, property);
    });
  }
  const opener = spyOn(peerlessSessionOpener, 'open').mockImplementation((bytes, options = {}) => {
    const pair = createInProcessPair();
    const registration = registerPresentationCommandHandlers();
    const command = registration.handlers.command;
    const received = spyOn(registration.handlers, 'command').mockImplementation((context, envelope) => {
      commands.push(envelope);
      return command(context, envelope);
    });
    restorers.push(() => received.mockRestore());
    createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
      handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
    });
    const commandIds = new Set<number>();
    const endpoint = new class extends EventTarget {
      postMessage(message: unknown, transfer?: Transferable[]) {
        const call = message as { kind: string; method: string; id: number };
        if (call.kind === 'call' && (call.method === 'command' || call.method === 'edit')) commandIds.add(call.id);
        pair.client.post(message, transfer);
      }
      terminate() { pair.client.close(); }
    };
    const deliver = (message: unknown) => endpoint.dispatchEvent(new MessageEvent('message', { data: message }));
    crashWorker = () => { endpoint.dispatchEvent(Object.assign(new Event('error'), { message: 'Worker stopped' })); };
    releaseReplies = () => { holding = false; for (const deliver of held.splice(0)) deliver(); };
    const off = pair.client.listen((message) => {
      const reply = message as { kind: string; id: number; value?: { recoveryUpdate?: ArrayBuffer } };
      if (reply.value?.recoveryUpdate) recoveryUpdate = reply.value.recoveryUpdate;
      if (unknownNext && reply.kind === 'reply' && commandIds.has(reply.id)) {
        unknownNext = false;
        deliver({ ...reply, ok: false, error: { name: 'CommandOutcomeUnknown', message: 'Edit outcome is unknown', refusal: { seq: client.state.throughSeq + 1 } } });
        return;
      }
      if (holding && reply.kind === 'reply' && commandIds.has(reply.id)) {
        held.push(() => { deliver(message); });
        firstHeld.resolve();
      } else deliver(message);
    });
    restorers.push(off);
    const session = createPptxWorkerSession(bytes, { readOnly: options.readOnly, observeChanges: options.observeChanges,
      activeSlideIndex: options.activeSlideIndex, collaboration: options.collaboration, clientId: options.clientId, initialUpdate: options.initialUpdate, worker: () => endpoint as unknown as Worker,
      fonts, defaultFonts: options.defaultFonts });
    restorers.push(session.subscribeFailure(fail));
    owner = { ready: session.ready.then((value) => { client = value; return value; }),
      get failure() { return session.failure; },
      subscribeFailure: session.subscribeFailure,
      dispose: async () => { await session.dispose(); registration.dispose(); } };
    return owner;
  });
  restorers.push(() => opener.mockRestore());
});

afterEach(async () => {
  const unhandled: unknown[] = [];
  const onUnhandled = (reason: unknown) => { unhandled.push(reason); };
  process.on('unhandledRejection', onUnhandled);
  try {
    waits.fail(new Error('Test ended'));
    releaseReplies(); cleanup(); await owner?.dispose();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
    expect(unhandled).toEqual([]);
  } finally {
    process.off('unhandledRejection', onUnhandled);
    for (const restore of restorers.splice(0).reverse()) restore();
  }
});
afterAll(async () => {
  if (!ownsDom) return;
  await act(async () => { cleanup(); await new Promise((resolve) => setTimeout(resolve, 0)); });
  await GlobalRegistrator.unregister();
});

export async function whenClient(client: PresentationCommandClient, expected: string, matches: () => boolean) {
  if (matches()) return;
  const matched = deferred();
  const off = client.subscribe(() => { if (matches()) matched.resolve(); });
  try {
    await matched.wait(expected, () => ({ selection: client.state.selection, throughSeq: client.state.throughSeq }));
  } finally { off(); }
}

export async function onMutation(container: HTMLElement, expected: string, matches: () => boolean) {
  let last = matches();
  if (last) return;
  const matched = deferred();
  const observer = new MutationObserver(() => {
    last = matches();
    if (last) matched.resolve();
  });
  observer.observe(container, { childList: true, subtree: true, attributes: true, attributeFilter: ['open'] });
  try { await matched.wait(expected, () => ({ matches: last })); } finally { observer.disconnect(); }
}

export async function open(options: Partial<PptxAsyncEditorProps> = {}, budget: { openMs?: number } = {}) {
  const { wait, fail } = waits;
  const opened = deferred<PptxAsyncEditorApi>();
  const ready = mock((value: PptxAsyncEditorApi) => opened.resolve(value));
  const bytes = options.file instanceof ArrayBuffer ? new Uint8Array(options.file)
    : options.file as Uint8Array | undefined ?? await deck();
  const ui = (readOnly = options.readOnly, suspend = false, overrides?: Partial<PptxAsyncEditorProps>) => <Suspense fallback={<div>Waiting</div>}>
    <PptxEditor fonts={fonts} file={bytes} onReady={ready} {...options} readOnly={readOnly} {...overrides}
      onError={(...args) => {
        fail(args[0]);
        (overrides?.onError ?? options.onError)?.(...args);
      }} />
    <Suspend active={suspend} />
  </Suspense>;
  const mounted = render(ui());
  const view = { ...mounted, ...within(mounted.container) };
  const timer = budget.openMs === undefined ? undefined
    : setTimeout(() => fail(new Error('Command timed out')), budget.openMs);
  const api = await wait(opened.promise.then(async value => {
    await act(async () => {});
    return value;
  }), 'worker editor onReady and commit', () => ({ onReadyCalls: ready.mock.calls.length })).finally(() => clearTimeout(timer));
  expect(ready).toHaveBeenCalledTimes(1);
  const canvas = view.getByTestId('pptx-slide-canvas') as HTMLCanvasElement;
  const list = decodeCommandDisplayList(client.state.frame!);
  const box = list.primitives.find((primitive) => primitive.kind === 'textBox') as TextBoxPrimitive;
  const bounds = spyOn(canvas, 'getBoundingClientRect').mockReturnValue({ x: 0, y: 0, left: 0, top: 0,
    right: list.width, bottom: list.height, width: list.width, height: list.height, toJSON: () => ({}) });
  restorers.push(() => bounds.mockRestore());
  const stage = view.getByRole('application');
  const capturedPointers = new Set<number>();
  Object.defineProperties(stage, {
    setPointerCapture: { configurable: true, value: mock((pointerId: number) => { capturedPointers.add(pointerId); }) },
    releasePointerCapture: { configurable: true, value: mock((pointerId: number) => { capturedPointers.delete(pointerId); }) },
    hasPointerCapture: { configurable: true, value: (pointerId: number) => capturedPointers.has(pointerId) },
  });
  const point = (x = box.x + 1, y = box.y + box.h / 2) =>
    ({ clientX: x, clientY: y, pointerId: 7, isPrimary: true, button: 0, detail: 1 });
  const select = async () => {
    act(() => { fireEvent.pointerDown(canvas, point()); fireEvent.pointerUp(stage, point()); });
    await whenClient(client, `object selection for shape ${box.shapeId}`,
      () => client.state.selection?.kind === 'object' && client.state.selection.shapeId === box.shapeId);
    await onMutation(view.container, 'pptx-shape-selection', () => view.queryByTestId('pptx-shape-selection') !== null);
    expect(view.getAllByTestId(/pptx-resize-/)).toHaveLength(8);
  };
  return { view, stage, canvas, box, point, select, list, bytes, api, ui, client, commands, recoveryUpdate };
}


export async function story(api: PptxAsyncEditorApi) {
  const result = await api.readContent();
  if (!result.ok) throw new Error(result.failure.message);
  return result.stories[0]!;
}

export function type(input: HTMLElement, text: string): void {
  input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: text, bubbles: true, cancelable: true }));
}

export function mockClipboard(writeText: (text: string) => Promise<void>) {
  const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText } });
  restorers.push(() => {
    if (original) Object.defineProperty(navigator, 'clipboard', original);
    else Reflect.deleteProperty(navigator, 'clipboard');
  });
}

export const replyControl = { hold() { holding = true; firstHeld = deferred(); },
  pending() { return firstHeld.wait('a held command reply', () => ({ held: held.length })); },
  count() { return held.length; }, release() { releaseReplies(); }, releaseNext() { held.shift()?.(); } };

export const faultControl = { unknown() { unknownNext = true; }, crash() { crashWorker(); } };
