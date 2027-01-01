import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, jest, mock, spyOn, test } from 'bun:test';
import type {
  DocxCommandAck, DocxCommandEnvelope, DocxCommandFrame, DocxCommandConnection,
} from '@betteroffice/docx/worker';
import {
  applyFrameDeltaOwned, buildMirrorPage, canvasPageLength, displayPageRevision, FRAME_DELTA_VERSION,
  type DecodedFrameDelta, type DisplayPage, type FramePageOperation,
} from '@betteroffice/docx/layout/render';
import type { PeerlessEditSessionBinding, UsePeerlessEditSessionOptions } from '../hooks/usePeerlessEditSession';
import { describeNode, sameNode } from '../__fixtures__/nodeIdentity';
import * as composition from './composition';
import * as display from '@betteroffice/docx/layout/render';
import { installCompositionEventPolyfill } from './compositionEventPolyfill.testing';
import { PeerlessPagedEditor, type PeerlessPagedEditorProps } from './PeerlessPagedEditor';
import { glyphChar, installGlyphPaths, testEchoGlyphLine, testEchoGlyphSet } from './echoGlyphs.testing';
import { fakeIdleScheduler } from '../__fixtures__/fakeIdleScheduler';
import { buildUnbuiltMirrorSection } from './UnbuiltPageMirrors';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const restoreCompositionEvent = installCompositionEventPolyfill();
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');
const restorers: (() => void)[] = [];

function fireTimedPointer(target: Element, type: 'pointerdown' | 'pointerup', point: PointerEventInit, timeStamp: number) {
  const event = new PointerEvent(type, { ...point, bubbles: true, cancelable: true, composed: true });
  Object.defineProperty(event, 'timeStamp', { value: timeStamp });
  fireEvent(target, event);
}

const caretAt = (target: HTMLElement | CSSStyleDeclaration | null | undefined) => {
  const style = target && 'style' in target ? target.style : target;
  const match = /^translate\((-?[\d.]+)px, (-?[\d.]+)px\)$/.exec(style?.transform ?? '');
  return match ? { left: `${match[1]}px`, top: `${match[2]}px` } : undefined;
};
afterEach(() => {
  cleanup();
  for (const restore of restorers.splice(0).reverse()) restore();
});
afterAll(async () => {
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  restoreCompositionEvent();
  if (ownsDom) await GlobalRegistrator.unregister();
});

const identity = { session: 'integration', incarnation: 1, epoch: 1 };
const page = { pageId: '1', pageIndex: 0 };

function frame(revision: number, coverage: number, text = '', rasterScale = 1): DocxCommandFrame {
  const bytes = new ArrayBuffer(88);
  const data = new DataView(bytes);
  new Uint8Array(bytes).set([0x46, 0x44, 0x56, 0x31]);
  data.setUint16(4, 1, true);
  data.setUint16(6, 80, true);
  data.setUint32(8, 88, true);
  data.setUint32(12, 1, true);
  data.setBigUint64(16, 1n, true);
  data.setBigUint64(24, 1n, true);
  data.setBigUint64(32, BigInt(revision), true);
  for (const offset of [56, 60]) data.setUint32(offset, 80, true);
  data.setUint32(64, 4, true);
  data.setUint32(68, 88, true);
  const rect = { x: 0, y: 0, width: 200, height: 40 };
  return { revision, coversThroughSeq: coverage, payload: {
    frame: bytes, layoutRevision: revision, caret: { frameEpoch: revision, caretRect: null },
    stagedPresentation: { frameEpoch: revision, pages: [{ page, frameEpoch: revision,
      bitmap: { width: Math.ceil(200 * rasterScale), height: Math.ceil(40 * rasterScale), close: mock(() => {}) } as unknown as ImageBitmap,
      backgrounds: [{ id: 'background', rect,
        bitmap: { width: 200, height: 40, close: mock(() => {}) } as unknown as ImageBitmap }],
    }] },
    echoContext: { page, frameEpoch: revision, layoutRevision: revision,
      serializedBytes: 900, text, shaping: 'simple-ltr', transform: [1, 0, 0, 1, 0, 0],
      styleRuns: [{ startUtf16: 0, endUtf16: text.length, fontFamily: 'Arial', fontSizePx: 12,
        color: '#000', bold: false, italic: false, underline: false, strike: false,
        transform: [1, 0, 0, 1, 0, 0], baseline: { x: 0, y: 14 } }],
      boundaries: Array.from({ length: text.length + 1 }, (_, utf16) => ({ utf16, grapheme: utf16,
        caret: { x: utf16 * 10, y: 0, width: 1, height: 40 } })),
      selection: { anchorGrapheme: text.length, focusGrapheme: text.length },
      damage: [{ page, rect, backgroundId: 'background', omittedPrimitiveIds: [] }],
      glyphs: testEchoGlyphLine({ device: { x: 0, y: 0, width: 200, height: 40 } }),
    },
    echoGlyphSets: [testEchoGlyphSet],
  } };
}

function pageSizeAtScale(rasterScale: number) {
  const scale = { rasterScale, unitScale: rasterScale };
  return { width: canvasPageLength(200, scale), height: canvasPageLength(40, scale) };
}

async function mount(selection = false, accessible = false, table = false,
  prepare?: UsePeerlessEditSessionOptions['prepareGeometry'], caretX: (revision: number) => number = () => 10,
  props: Partial<PeerlessPagedEditorProps> = {}, multiCell = false) {
  const events: string[] = [];
  restorers.push(installGlyphPaths());
  const canvas = document.createElement('canvas');
  const ctx = {
    save() {}, restore() {}, setTransform() {}, clearRect() {}, putImageData() {},
    getImageData: () => ({ width: canvas.width, height: canvas.height }) as ImageData,
    transform() {}, beginPath() {}, rect() {}, clip() {}, fillRect() {},
    translate() {}, scale() {}, fill: (path: unknown) => { events.push(`echo:${glyphChar(path)}`); },
    drawImage: () => { events.push('pixels'); },
  };
  Object.defineProperty(canvas, 'getContext', { value: () => ctx });
  const position = { story: 'body', paraId: 'worker', offset: 0 };
  const initial: DocxCommandConnection['initial'] = {
    ...identity, version: 0, throughSeq: 0, outcomes: [], selection: { anchor: position, focus: position },
    editState: { readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
      canUndo: false, canRedo: false, hyperlink: null, tableContext: table ? {
        story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 1, columnCount: 2,
        hasMultiCellSelection: multiCell, canSplitCell: false,
      } : null },
    frame: frame(1, 0),
  };
  const commands: DocxCommandEnvelope[] = [];
  const replies: Array<(ack: DocxCommandAck) => void> = [];
  let receive: ((candidate: DocxCommandFrame) => void) | undefined;
  const connection: DocxCommandConnection = {
    initial, requestFullFrame: async () => initial,
    client: {
      failure: undefined, onFailure: () => () => {}, dispose: async () => {},
      onFrame(listener) { receive = listener; return () => { receive = undefined; }; },
      call: {
        checkpoint: async () => ({ state: new Uint8Array(), epoch: 1, version: 0, throughSeq: 0 }),
        edit(command) {
          commands.push(command);
          return new Promise<DocxCommandAck>((resolve) => { replies.push(resolve); });
        },
      },
    },
  };
  const sessionOptions: UsePeerlessEditSessionOptions = {
    source: Uint8Array.of(1), openConnection: async () => connection, canvasForPage: () => canvas,
    prepareGeometry: prepare ?? function (candidate, rasterScale = 1) {
      return { identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
        layoutRevision: candidate.payload.layoutRevision, rasterScale,
        pages: accessible ? Array.from({ length: 20 }, (_, pageIndex) => ({
          page: { pageId: String(pageIndex + 1), pageIndex },
          bounds: { x: 0, y: pageIndex * 64, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0] as const,
          displayPage: { pageIndex, width: 200, height: 40, primitives: [{
            kind: 'text' as const, text: `Readable page ${pageIndex + 1}`, x: 0, baselineY: 14, width: 100, font: '12px Arial', color: '#000',
          }] },
        })) : [{ page, bounds: { x: 0, y: 0, ...pageSizeAtScale(rasterScale) }, transform: [1, 0, 0, 1, 0, 0] }],
        caret: { x: caretX(candidate.revision), y: 0, width: 1, height: 20 },
        selectionRects: selection ? [{ x: 0, y: 0, width: 10, height: 20 }] : [],
      };
    },
  };
  let binding: PeerlessEditSessionBinding | undefined;
  const view = render(<PeerlessPagedEditor {...props} sessionOptions={sessionOptions} onReady={(ready) => { binding = ready; }} />);
  await waitFor(() => { expect(binding).toBeDefined(); });
  return { ...view, binding: binding!, commands, canvas, events, sessionOptions,
    textarea: view.getByRole('textbox', { name: 'Document input' }) as HTMLTextAreaElement,
    async acknowledge(index: number, status: 'applied' | 'refused' | 'noop', extra: Partial<DocxCommandAck> = {}) {
      await waitFor(() => { expect(commands[index]).toBeDefined(); });
      const command = commands[index]!;
      await act(async () => { replies[index]!({ ...initial, frame: undefined, version: index + 1,
        throughSeq: command.seq, outcomes: [{ seq: command.seq, status,
          ...(status === 'refused' ? { reason: 'locked-target' } : {}) }],
        ...extra,
      }); });
    },
    present(candidate: DocxCommandFrame) { act(() => { receive?.(candidate); }); },
  };
}

async function warmupEditor({ primitiveCounts = [0, 0, 0], timers = false } = {}) {
  const scheduler = fakeIdleScheduler();
  restorers.push(() => scheduler.restore());
  const loaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue({} as display.RustDisplayListQueryEngine);
  const hitTestRegions = mock((_pageIndex: number, _x: number, _y: number) => null);
  const queries = spyOn(display, 'createDisplayListQueries').mockImplementation(() => ({
    hitTestRegions, caretRect: () => null, dispose() {},
  }) as unknown as display.DisplayListQueries);
  restorers.push(() => loaded.mockRestore(), () => queries.mockRestore());
  const displayPages: DisplayPage[] = primitiveCounts.map((count, pageIndex) => ({ pageIndex, width: 200, height: 40,
    primitives: Array.from({ length: count }, () => ({ kind: 'rect' as const, x: 0, y: 0, w: 1, h: 1, fill: '#000' })),
  }));
  const editor = await mount(false, false, false, candidate => ({
    identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision, layoutRevision: 1,
    documentVersion: 'v1',
    pages: displayPages.map((displayPage, pageIndex) => ({ page: { pageId: String(pageIndex + 1), pageIndex },
      bounds: { x: 0, y: pageIndex * 64, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0], displayPage })),
    caret: null, selectionRects: [],
  }));
  if (timers) {
    let id = 0;
    const clock = spyOn(performance, 'now').mockImplementation(() => scheduler.now);
    const timeout = spyOn(globalThis, 'setTimeout').mockImplementation(((run: () => void, delay = 0) => {
      scheduler.timers.set(++id, { at: scheduler.now + delay, run });
      return id;
    }) as unknown as typeof setTimeout);
    const clear = spyOn(globalThis, 'clearTimeout').mockImplementation((timer) => { scheduler.timers.delete(timer as unknown as number); });
    restorers.push(() => clock.mockRestore(), () => timeout.mockRestore(), () => clear.mockRestore());
  }
  return { ...editor, scheduler, hitTestRegions, queries,
    changeDocument(change: 'edit' | 'layout' = 'edit') {
      const before = editor.binding.viewStore.getSnapshot().geometry!;
      act(() => editor.binding.viewStore.installFrameGeometry({ ...before, frameEpoch: before.frameEpoch + 1,
        ...(change === 'edit'
          ? { documentVersion: `v${Number(before.documentVersion!.slice(1)) + 1}` }
          : { layoutRevision: before.layoutRevision + 1 }),
        pages: before.pages.map(entry => ({ ...entry, displayPage: { ...entry.displayPage! } })),
      }));
    },
  };
}

test('hit-test warm-up yields when the idle budget ends and skips unchanged query objects', async () => {
  const editor = await warmupEditor();
  let clock = 0;
  const now = spyOn(performance, 'now').mockImplementation(() => clock);
  restorers.push(() => now.mockRestore());
  const timeouts = () => [...editor.scheduler.idleWork.values()].map(({ timeout }) => timeout);
  let remaining = 8;
  editor.hitTestRegions.mockImplementation(() => { remaining = 0; return null; });
  act(() => editor.scheduler.flushIdle({ didTimeout: false, timeRemaining: () => remaining }));
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(1);
  expect(timeouts()).toEqual([1000]);
  clock = 400;
  act(() => editor.scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 0 }));
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(1);
  expect(timeouts()).toEqual([600]);
  clock = 1000;
  act(() => editor.scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 0 }));
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(2);
  editor.hitTestRegions.mockImplementation(() => null);
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(3);
  const store = editor.binding.viewStore;
  let before = store.getSnapshot().geometry!;
  act(() => {
    store.installFrameGeometry({ ...before, frameEpoch: before.frameEpoch + 1,
      pages: before.pages.map(entry => ({ ...entry, bounds: { ...entry.bounds, x: 10 } })) });
  });
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(3);
  expect(editor.queries).toHaveBeenCalledTimes(1);
  before = store.getSnapshot().geometry!;
  act(() => {
    store.installFrameGeometry({ ...before, frameEpoch: before.frameEpoch + 1,
      pages: before.pages.map(entry => ({ ...entry, displayPage: { ...entry.displayPage! } })) });
  });
  for (let flush = 0; flush < 3; flush++) act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(6);
  expect(editor.queries).toHaveBeenCalledTimes(2);
});

test('hit-test warm-up waits until 500 ms after the last keystroke', async () => {
  const editor = await warmupEditor();
  let now = 1000;
  let id = 0;
  const timers = new Map<number, { at: number; run: () => void }>();
  const clock = spyOn(performance, 'now').mockImplementation(() => now);
  const timeout = spyOn(globalThis, 'setTimeout').mockImplementation(((run: () => void, delay = 0) => {
    timers.set(++id, { at: now + delay, run });
    return id;
  }) as unknown as typeof setTimeout);
  const clear = spyOn(globalThis, 'clearTimeout').mockImplementation((timer) => { timers.delete(timer as unknown as number); });
  restorers.push(() => clock.mockRestore(), () => timeout.mockRestore(), () => clear.mockRestore());
  const advance = (ms: number) => act(() => {
    now += ms;
    for (const [timer, work] of [...timers]) if (work.at <= now && timers.delete(timer)) work.run();
  });
  act(() => fireEvent.keyDown(document, { key: 'a' }));
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).not.toHaveBeenCalled();
  advance(300);
  act(() => fireEvent.keyDown(document, { key: 'b' }));
  advance(499);
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).not.toHaveBeenCalled();
  advance(1);
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(1);
});

for (const [focusTarget, change] of [['input', 'edit'], ['root', 'edit'], ['input', 'layout']] as const) {
  test(`hit-test warm-up waits for 2 s after a document ${change} with the ${focusTarget} focused`, async () => {
    const editor = await warmupEditor({ timers: true });
    const { scheduler } = editor;
    const root = editor.container.querySelector<HTMLElement>('[data-docx-worker-editor]')!;
    root.tabIndex = 0;
    await act(async () => { (focusTarget === 'input' ? editor.textarea : root).focus(); });
    editor.changeDocument(change);
    act(() => scheduler.flushIdle());
    expect(editor.hitTestRegions).not.toHaveBeenCalled();
    expect([...scheduler.timers.values()].map(({ at }) => at)).toEqual([2000]);
    for (const at of [1001, 1999]) {
      scheduler.now = at;
      act(() => {
        scheduler.flushDueTimers();
        scheduler.flushIdle({ didTimeout: true, timeRemaining: () => 40 });
      });
      expect(editor.hitTestRegions).not.toHaveBeenCalled();
      expect([...scheduler.timers.values()].map(({ at }) => at)).toEqual([2000]);
    }
    scheduler.now = 2000;
    act(() => scheduler.flushDueTimers());
    expect(scheduler.timers.size).toBe(0);
    expect([...scheduler.idleWork.values()].map(({ timeout }) => timeout)).toEqual([1000]);
    act(() => scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 0 }));
    expect(editor.hitTestRegions).not.toHaveBeenCalled();
    for (let flush = 0; flush < 3; flush++) act(() => scheduler.flushIdle());
    expect(editor.hitTestRegions).toHaveBeenCalledTimes(3);
    expect(scheduler.idleWork.size).toBe(0);
  });
}

test('hit-test warm-up resumes on blur and does not guard blurred document changes', async () => {
  const editor = await warmupEditor({ timers: true });
  const { scheduler } = editor;
  await act(async () => { editor.textarea.focus(); });
  editor.changeDocument();
  expect([...scheduler.timers.values()].map(({ at }) => at)).toEqual([2000]);
  scheduler.now = 250;
  await act(async () => { editor.textarea.blur(); });
  expect(scheduler.timers.size).toBe(0);
  act(() => scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 5 }));
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(1);
  editor.changeDocument();
  expect(scheduler.timers.size).toBe(0);
  for (let flush = 0; flush < 3; flush++) act(() => scheduler.flushIdle());
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(4);
});

test('hit-test warm-up restarts the document quiet window and cancels its timer on scroll and cleanup', async () => {
  const editor = await warmupEditor({ timers: true });
  const { scheduler } = editor;
  await act(async () => { editor.textarea.focus(); });
  editor.changeDocument();
  scheduler.now = 1000;
  editor.changeDocument();
  expect([...scheduler.timers.values()].map(({ at }) => at)).toEqual([3000]);
  act(() => fireEvent.scroll(window));
  expect([...scheduler.timers.values()].map(({ at }) => at)).toEqual([1150]);
  scheduler.now = 1150;
  act(() => scheduler.flushDueTimers());
  expect([...scheduler.timers.values()].map(({ at }) => at)).toEqual([3000]);
  editor.unmount();
  expect(scheduler.timers.size).toBe(0);
  expect(scheduler.idleWork.size).toBe(0);
  scheduler.now = 3000;
  act(() => { scheduler.flushDueTimers(); scheduler.flushIdle(); });
  expect(editor.hitTestRegions).not.toHaveBeenCalled();
});

test('hit-test warm-up waits for a larger idle slice before a large page unless overdue', async () => {
  const editor = await warmupEditor({ primitiveCounts: [2001, 2000, 2001], timers: true });
  const { scheduler } = editor;
  editor.changeDocument();
  act(() => scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 5 }));
  expect(editor.hitTestRegions).not.toHaveBeenCalled();
  expect(editor.queries).not.toHaveBeenCalled();
  act(() => scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 15 }));
  expect(editor.hitTestRegions.mock.calls.map(([pageIndex]) => pageIndex)).toEqual([0]);
  act(() => scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 5 }));
  expect(editor.hitTestRegions.mock.calls.map(([pageIndex]) => pageIndex)).toEqual([0, 1]);
  act(() => scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 5 }));
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(2);
  scheduler.now = 1000;
  act(() => scheduler.flushIdle({ didTimeout: false, timeRemaining: () => 0 }));
  expect(editor.hitTestRegions.mock.calls.map(([pageIndex]) => pageIndex)).toEqual([0, 1, 2]);
  expect(scheduler.idleWork.size).toBe(0);
});

test('hit-test warm-up pauses until 150 ms after the last scroll', async () => {
  const editor = await warmupEditor();
  let now = 0;
  let id = 0;
  const timers = new Map<number, { at: number; run: () => void }>();
  const timeout = spyOn(globalThis, 'setTimeout').mockImplementation(((run: () => void, delay = 0) => {
    timers.set(++id, { at: now + delay, run });
    return id;
  }) as unknown as typeof setTimeout);
  const clear = spyOn(globalThis, 'clearTimeout').mockImplementation((timer) => { timers.delete(timer as unknown as number); });
  restorers.push(() => timeout.mockRestore(), () => clear.mockRestore());
  const advance = (ms: number) => act(() => {
    now += ms;
    for (const [timer, work] of [...timers]) if (work.at <= now && timers.delete(timer)) work.run();
  });
  act(() => fireEvent.scroll(window));
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).not.toHaveBeenCalled();
  advance(149);
  act(() => fireEvent.scroll(window));
  advance(149);
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).not.toHaveBeenCalled();
  advance(1);
  for (let flush = 0; flush < 3; flush++) act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(3);
  editor.unmount();
  advance(150);
  act(() => editor.scheduler.flushIdle());
  expect(editor.hitTestRegions).toHaveBeenCalledTimes(3);
});

test('a page canvas shows its backing pixels unfiltered', async () => {
  const editor = await mount();
  await waitFor(() => { expect(editor.container.querySelector('canvas[data-page-id=\"1\"]')).toBe(editor.canvas); });
  expect(editor.canvas.style.getPropertyValue('image-rendering')).toBe('pixelated');
});

test('a page canvas lets the browser skip painting it outside the view', async () => {
  const editor = await mount();
  await waitFor(() => { expect(editor.container.querySelector('canvas[data-page-id="1"]')).toBe(editor.canvas); });
  expect(editor.canvas.style.contentVisibility).toBe('auto');
});

test('a rescaled page canvas uses browser filtering until its matching bitmap arrives', async () => {
  const editor = await mount();
  const imageRendering = () => editor.canvas.style.getPropertyValue('image-rendering');
  expect(imageRendering()).toBe('pixelated');
  const zoom = 1.333;
  const sessionOptions: UsePeerlessEditSessionOptions = { ...editor.sessionOptions,
    rescaleGeometry: (geometry, rasterScale) => ({ ...geometry, rasterScale, pages: geometry.pages.map((item) => ({
      ...item, bounds: { ...item.bounds, ...pageSizeAtScale(rasterScale) },
    })) }),
  };
  editor.rerender(<PeerlessPagedEditor zoom={zoom} sessionOptions={sessionOptions} />);

  const rasterScale = zoom * (window.devicePixelRatio || 1);
  expect(editor.binding.viewStore.getSnapshot().geometry?.rasterScale).toBe(rasterScale);
  expect(editor.canvas.width).toBe(200);
  expect(imageRendering()).toBe('');
  // the stale bitmap is stretched to the new page box, so it stays under the caret and selection
  const ratio = window.devicePixelRatio || 1;
  const boxWidth = `${Math.ceil(200 * rasterScale) / ratio}px`;
  await waitFor(() => { expect(editor.canvas.style.width).toBe(boxWidth); });

  editor.present(frame(2, 0, '', rasterScale));
  expect(editor.canvas.width).toBe(Math.ceil(200 * rasterScale));
  expect(editor.canvas.height).toBe(Math.ceil(40 * rasterScale));
  expect(imageRendering()).toBe('pixelated');
  await waitFor(() => {
    expect(editor.canvas.style.width).toBe(`${editor.canvas.width / ratio}px`);
    expect(editor.canvas.style.height).toBe(`${editor.canvas.height / ratio}px`);
  });
});

test('a page canvas uses browser filtering during visual viewport pinch zoom', async () => {
  const originalViewport = Object.getOwnPropertyDescriptor(window, 'visualViewport');
  const viewport = Object.assign(new EventTarget(), { scale: 1 });
  const addListener = spyOn(viewport, 'addEventListener');
  const removeListener = spyOn(viewport, 'removeEventListener');
  Object.defineProperty(window, 'visualViewport', { configurable: true, value: viewport });
  restorers.push(() => {
    if (originalViewport) Object.defineProperty(window, 'visualViewport', originalViewport);
    else Reflect.deleteProperty(window, 'visualViewport');
    addListener.mockRestore();
    removeListener.mockRestore();
  });
  const editor = await mount();
  const imageRendering = () => editor.canvas.style.getPropertyValue('image-rendering');
  expect(imageRendering()).toBe('pixelated');

  viewport.scale = 1.5;
  act(() => { viewport.dispatchEvent(new Event('resize')); });
  expect(imageRendering()).toBe('');

  viewport.scale = 1;
  act(() => { viewport.dispatchEvent(new Event('resize')); });
  expect(imageRendering()).toBe('pixelated');
  const listener = addListener.mock.calls.find(([type]) => type === 'resize')?.[1];
  expect(listener).toBeDefined();
  editor.unmount();
  expect(removeListener).toHaveBeenCalledWith('resize', listener);
});

test('peerless accessibility exposes retained offscreen pages without allocating their canvases', async () => {
  const editor = await mount(false, true);
  await waitFor(() => expect(editor.getByText('Readable page 13')).toBeTruthy());
  expect(editor.container.querySelector('canvas[data-page-id=\"13\"]')).toBeNull();
  expect(editor.getByRole('status').getAttribute('aria-live')).toBe('polite');
});

test('a page whose positions changed in place rebuilds its accessibility mirror', async () => {
  const displayPage: DisplayPage = { pageIndex: 0, width: 200, height: 40, positionSpan: [1, 9], primitives: [{
    kind: 'text', text: 'Shifted page', x: 0, baselineY: 14, width: 100, font: '12px Arial', color: '#000', docStart: 1, docEnd: 9,
  }] };
  const delta = (frameEpoch: number, operations: FramePageOperation[]): DecodedFrameDelta => ({
    protocolVersion: FRAME_DELTA_VERSION, full: frameEpoch === 1, docEpoch: frameEpoch, layoutEpoch: frameEpoch, frameEpoch,
    baseFrameEpoch: frameEpoch - 1, pageCount: 1, bytes: new Uint8Array(), operations });
  let retained = applyFrameDeltaOwned(null, delta(1, [{ kind: 'upsert', pageId: 1n, pageIndex: 0, fingerprint: 1n,
    primitiveIds: new BigUint64Array([1n]), page: displayPage }]));
  const editor = await mount(false, false, false, (candidate) => {
    if (candidate.revision > retained.frameEpoch) {
      retained = applyFrameDeltaOwned(retained, delta(candidate.revision,
        [{ kind: 'shift-range', pageIndex: 0, pageId: 1n, count: 1, delta: 2, salt: 3n }]));
    }
    return { identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
      layoutRevision: candidate.payload.layoutRevision, caret: null, selectionRects: [],
      pages: [{ page, bounds: { x: 0, y: 0, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0],
        displayPage: retained.pages[0]!.page }] };
  });
  const stamped = (root: Element | null | undefined) => [...root?.querySelectorAll<HTMLElement>('[data-doc-start]') ?? []]
    .map((el) => [el.dataset.docStart, el.dataset.docEnd]);
  const mirror = () => editor.container.querySelector('[data-page-id="1"] .canvas-page-mirror');
  await waitFor(() => expect(stamped(mirror())).toContainEqual(['1', '9']));
  editor.present(frame(2, 0));
  expect(retained.pages[0]!.page).toBe(displayPage);
  expect(displayPageRevision(displayPage)).toBe(1);
  const fresh = stamped(buildMirrorPage(displayPage));
  expect(fresh).toContainEqual(['3', '11']);
  expect(fresh).not.toContainEqual(['1', '9']);
  await waitFor(() => expect(stamped(mirror())).toEqual(fresh), { timeout: 5_000 });
}, 15_000);

function preedit(textarea: HTMLTextAreaElement, type: 'compositionstart' | 'compositionupdate' | 'compositionend', data = '') {
  const event = type === 'compositionstart' ? fireEvent.compositionStart
    : type === 'compositionupdate' ? fireEvent.compositionUpdate : fireEvent.compositionEnd;
  event(textarea, { data });
}

function overlays(container: HTMLElement) {
  return [...container.querySelectorAll<HTMLElement>('[aria-hidden="true"]')]
    .map((element) => `${element.dataset.testid ?? element.tagName}:${element.textContent}`);
}

function beforeinput(textarea: HTMLTextAreaElement, inputType: string, data: string) {
  act(() => { textarea.dispatchEvent(new InputEvent('beforeinput', {
    bubbles: true, cancelable: true, inputType, data,
  })); });
}

test('table_typing_queues_behind_the_worker_inflight_window', async () => {
  const editor = await mount(false, false, true);
  beforeinput(editor.textarea, 'insertText', 'X');
  fireEvent.keyDown(editor.textarea, { key: 'Tab', code: 'Tab' });
  fireEvent.keyUp(editor.textarea, { key: 'Tab', code: 'Tab' });
  beforeinput(editor.textarea, 'insertText', 'Y');
  fireEvent.keyDown(editor.textarea, { key: 'Shift', code: 'ShiftLeft', shiftKey: true });
  fireEvent.keyDown(editor.textarea, { key: 'Tab', code: 'Tab', shiftKey: true });
  fireEvent.keyUp(editor.textarea, { key: 'Tab', code: 'Tab', shiftKey: true });
  fireEvent.keyUp(editor.textarea, { key: 'Shift', code: 'ShiftLeft' });
  beforeinput(editor.textarea, 'insertText', 'Z');
  await waitFor(() => expect(editor.commands).toHaveLength(4));
  expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(5);
  expect(editor.commands.map(({ kind }) => kind)).toEqual(['insertText', 'navigateCell', 'insertText', 'navigateCell']);
  await editor.acknowledge(0, 'applied');
  await waitFor(() => expect(editor.commands).toHaveLength(5));
  expect(editor.commands[4]!.payload).toEqual({ text: 'Z' });
  for (let index = 1; index < editor.commands.length; index += 1) {
    expect(editor.commands[index]!.afterSeq).toBe(editor.commands[index - 1]!.seq);
    await editor.acknowledge(index, 'applied');
  }
  await editor.binding.session.flush();
  expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(0);
});

test('refused_ime_retains_recoverable_draft', async () => {
  const editor = await mount();
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '日本語');
  fireEvent.input(editor.textarea, { inputType: 'insertCompositionText', isComposing: true,
    target: { value: '日本語' } });
  expect(editor.commands).toEqual([]);
  preedit(editor.textarea, 'compositionend', '日本語');
  await editor.acknowledge(0, 'refused');
  expect(editor.commands.map((command) => command.kind)).toEqual(['replaceSelection']);
  expect(editor.binding.admission.getSnapshot().compositionSlot).toBeNull();
  const recovered = editor.queryByRole('textbox', { name: 'Recoverable document text' }) as HTMLTextAreaElement | null;
  expect(recovered?.value).toBe('日本語');
  expect(recovered?.readOnly).toBe(true);
  expect(editor.textarea.value).toBe('');
});

test('a_refused_composition_step_keeps_the_composed_text_recoverable', async () => {
  // A collaborator's edit deleted or split what the step before typed; the worker refuses the step without writing.
  const editor = await mount();
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', 'ㅎ');
  await waitFor(() => { expect(editor.commands).toHaveLength(1); });
  preedit(editor.textarea, 'compositionupdate', '한');
  await waitFor(() => { expect(editor.commands).toHaveLength(2); });
  preedit(editor.textarea, 'compositionend', '한');
  await editor.acknowledge(0, 'applied');
  const step = editor.commands[1]!;
  await editor.acknowledge(1, 'refused', { outcomes: [{ seq: step.seq, status: 'refused', reason: 'replaced-text-mismatch' }] });
  expect(editor.commands).toHaveLength(2);
  await waitFor(() => {
    const recovered = editor.queryByRole('textbox', { name: 'Recoverable document text' }) as HTMLTextAreaElement | null;
    expect(recovered?.value).toBe('한');
  });
  expect(editor.binding.admission.getSnapshot().compositionSlot).toBeNull();
});

test('composition_steps_are_typed_into_the_document_and_the_caret_shows_once_a_frame_covers_them', async () => {
  const editor = await mount();
  const caret = () => editor.container.querySelector<HTMLElement>('[data-docx-caret]');
  expect(caret()).not.toBeNull();
  preedit(editor.textarea, 'compositionstart');
  expect(caret()).toBeNull();
  preedit(editor.textarea, 'compositionupdate', 'ㅎ');
  await waitFor(() => { expect(editor.commands).toHaveLength(1); });
  preedit(editor.textarea, 'compositionupdate', '한');
  await waitFor(() => { expect(editor.commands).toHaveLength(2); });
  expect(editor.commands.map(({ kind, payload }) => [kind, payload]) as unknown[]).toEqual([
    ['replaceSelection', { text: 'ㅎ', selection: {
      anchor: { story: 'body', paraId: 'worker', offset: 0 }, focus: { story: 'body', paraId: 'worker', offset: 0 },
    } }],
    ['insertText', { text: '한', replaceBefore: 'ㅎ' }],
  ]);
  expect(editor.commands[1]!.afterSeq).toBe(editor.commands[0]!.seq);
  expect(editor.commands[0]!.inputTime).toBeDefined();
  expect(editor.commands[1]!.inputTime).toBe(editor.commands[0]!.inputTime);
  expect(editor.queryByTestId('docx-preedit')).toBeNull();
  expect(caret()).toBeNull();
  await editor.acknowledge(0, 'applied');
  editor.present(frame(2, editor.commands[0]!.seq));
  expect(caretAt(caret())?.left).toBe('10px');
  preedit(editor.textarea, 'compositionend', '한');
  await editor.acknowledge(1, 'applied');
  expect(editor.commands).toHaveLength(2);
  expect(editor.binding.admission.getSnapshot().compositionSlot).toBeNull();
  expect(editor.queryByRole('textbox', { name: 'Recoverable document text' })).toBeNull();
});

for (const backward of [false, true]) {
  test(`range_composition_types_its_first_step_over_the_selection_${backward ? 'backward' : 'forward'}`, async () => {
    const editor = await mount(true, false, false, candidate => ({
      identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
      layoutRevision: candidate.payload.layoutRevision,
      pages: [{ page, bounds: { x: 0, y: 0, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0] }],
      caret: null, selectionFocus: { x: backward ? 10 : 30, y: 0, width: 1, height: 20 },
      selectionRects: [{ x: 10, y: 0, width: 20, height: 20 }],
    }));
    const start = { story: 'body', paraId: 'worker', offset: 1 };
    const end = { story: 'body', paraId: 'worker', offset: 3 };
    const selection = backward ? { anchor: end, focus: start } : { anchor: start, focus: end };
    fireEvent.keyDown(editor.textarea, { key: backward ? 'ArrowLeft' : 'ArrowRight', code: backward ? 'ArrowLeft' : 'ArrowRight', shiftKey: true });
    await editor.acknowledge(0, 'applied', { selection });
    editor.present(frame(2, editor.commands[0]!.seq));
    expect(editor.binding.viewStore.getSnapshot().workerSelection).toEqual(selection);
    preedit(editor.textarea, 'compositionstart');
    preedit(editor.textarea, 'compositionupdate', 'あ');
    await waitFor(() => { expect(editor.commands).toHaveLength(2); });
    expect(editor.commands[1]!.kind).toBe('replaceSelection');
    expect(editor.commands[1]!.payload).toEqual({ text: 'あ', selection });
    expect(editor.queryByTestId('docx-preedit')).toBeNull();
    preedit(editor.textarea, 'compositionend', 'あ');
    await editor.acknowledge(1, 'applied');
    expect(editor.commands).toHaveLength(2);
  });
}

test('a_collapsed_selection_in_a_header_or_note_shows_the_caret_at_its_focus', async () => {
  let selected = false;
  const editor = await mount(true, false, false, candidate => ({
    identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
    layoutRevision: candidate.payload.layoutRevision,
    pages: [0, 1].map(pageIndex => ({ page: { pageId: String(pageIndex + 1), pageIndex },
      bounds: { x: 0, y: pageIndex * 64, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0] })),
    caret: null, selectionFocus: { x: 30, y: 64, width: 1, height: 20 },
    selectionRects: selected ? [{ x: 0, y: 64, width: 30, height: 20 }] : [],
  }));
  const editState = editor.binding.viewStore.getSnapshot().editState!;
  const cases = [
    { story: 'hf:rId1', page: 1, left: '30px' },
    { story: 'hf:rId1', page: 0 },
    { story: 'hf:rId1', page: 1, anchor: 0 },
    { story: 'hf:rId1', page: 1, selected: true },
    { story: 'fn:2', page: 0, left: '30px' },
    { story: 'body', page: 1 },
    { story: 'body:cell', page: 1 },
  ];
  for (const [turn, { story, page: opened, anchor = 1, left, ...shown }] of cases.entries()) {
    fireEvent.keyDown(editor.textarea, { key: 'ArrowRight', code: 'ArrowRight' });
    await waitFor(() => { expect(editor.commands).toHaveLength(turn + 1); });
    await editor.acknowledge(turn, 'applied', {
      selection: { anchor: { story, paraId: 'worker', offset: anchor }, focus: { story, paraId: 'worker', offset: 1 } },
      editState: { ...editState, activePart: { kind: 'header', section: 'final', page: opened, story } },
    });
    selected = shown.selected ?? false;
    editor.present(frame(turn + 2, editor.commands[turn]!.seq));
    expect(caretAt(editor.container.querySelector<HTMLElement>('[data-docx-caret]'))?.left, JSON.stringify(cases[turn])).toBe(left);
  }
});

test('synthetic_composition_payload_commits_and_recovers_through_paged_editor', async () => {
  const editor = await mount();
  fireEvent.compositionStart(editor.textarea);
  fireEvent.compositionUpdate(editor.textarea, { data: 'あ' });
  expect(editor.textarea.value).toBe('');
  fireEvent.compositionEnd(editor.textarea, { data: 'あ' });
  beforeinput(editor.textarea, 'insertFromComposition', 'あ');
  fireEvent.input(editor.textarea, { inputType: 'insertFromComposition', target: { value: 'あ' } });
  await waitFor(() => { expect(editor.commands).toHaveLength(1); });
  expect(editor.commands[0]!.kind).toBe('replaceSelection');
  expect(editor.commands[0]!.payload).toEqual({ text: 'あ', selection: {
    anchor: { story: 'body', paraId: 'worker', offset: 0 },
    focus: { story: 'body', paraId: 'worker', offset: 0 },
  } });
  await editor.acknowledge(0, 'refused');
  expect((editor.getByRole('textbox', { name: 'Recoverable document text' }) as HTMLTextAreaElement).value).toBe('あ');
  beforeinput(editor.textarea, 'insertText', 'あ');
  fireEvent.input(editor.textarea, { inputType: 'insertText', target: { value: 'あ' } });
  await waitFor(() => { expect(editor.commands).toHaveLength(2); });
  expect(editor.commands[1]!.kind).toBe('insertText');
});

test('delayed_composition_refusal_retains_draft_and_types_the_next_composition_after_its_predecessor', async () => {
  const editor = await mount(true);
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '先');
  preedit(editor.textarea, 'compositionend', '先');
  await waitFor(() => { expect(editor.commands).toHaveLength(1); });
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '未確定');
  fireEvent.input(editor.textarea, { inputType: 'insertCompositionText', isComposing: true,
    target: { value: '未確定' } });
  expect(overlays(editor.container)).toEqual([]);
  await editor.acknowledge(0, 'refused');
  expect((editor.getByRole('textbox', { name: 'Recoverable document text' }) as HTMLTextAreaElement).value).toBe('先');
  editor.present(frame(2, editor.commands[0]!.seq));
  expect(editor.binding.viewStore.getSnapshot().geometry?.frameEpoch).toBe(2);
  expect(editor.binding.admission.getSnapshot().compositionSlot).not.toBeNull();
  expect(editor.textarea.value).toBe('未確定');
  expect(editor.commands).toHaveLength(2);
  expect(editor.commands[1]).toMatchObject({ kind: 'replaceSelection', payload: { text: '未確定' }, afterSeq: editor.commands[0]!.seq });
  expect(overlays(editor.container)).toEqual([]);
});

test('composition_after_an_unpresented_commit_types_after_it_and_shows_the_caret_once_a_frame_covers_it', async () => {
  const editor = await mount(false, false, false, undefined, (revision) => revision === 1 ? 10 : 30);
  const caret = () => editor.container.querySelector<HTMLElement>('[data-docx-caret]');
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '先');
  preedit(editor.textarea, 'compositionend', '先');
  await waitFor(() => { expect(editor.commands).toHaveLength(1); });
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '未');
  await waitFor(() => { expect(editor.commands).toHaveLength(2); });
  expect(editor.commands[1]).toMatchObject({ kind: 'replaceSelection', payload: { text: '未' }, afterSeq: editor.commands[0]!.seq });
  expect(editor.queryByTestId('docx-preedit')).toBeNull();
  expect(caret()).toBeNull();
  await editor.acknowledge(0, 'applied');
  await editor.acknowledge(1, 'applied');
  expect(caret()).toBeNull();
  editor.present(frame(2, editor.commands[1]!.seq));
  expect(caretAt(caret())?.left).toBe('30px');
});

test('composition_after_typing_held_behind_an_inflight_insert_types_after_it', async () => {
  const editor = await mount(false, false, false, undefined, (revision) => revision === 1 ? 10 : 30);
  const caret = () => editor.container.querySelector<HTMLElement>('[data-docx-caret]');
  beforeinput(editor.textarea, 'insertText', 'x');
  await waitFor(() => { expect(editor.commands).toHaveLength(1); });
  beforeinput(editor.textarea, 'insertText', 'y');
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '未');
  expect(editor.commands).toHaveLength(1);
  await editor.acknowledge(0, 'applied');
  await waitFor(() => { expect(editor.commands).toHaveLength(3); });
  expect(editor.commands[1]!.payload).toEqual({ text: 'y' });
  expect(editor.commands[2]).toMatchObject({ kind: 'replaceSelection', payload: { text: '未' }, afterSeq: editor.commands[1]!.seq });
  expect(editor.queryByTestId('docx-preedit')).toBeNull();
  expect(caret()).toBeNull();
  await editor.acknowledge(1, 'applied');
  await editor.acknowledge(2, 'applied');
  editor.present(frame(2, editor.commands[2]!.seq));
  expect(caretAt(caret())?.left).toBe('30px');
});

test('recoverable_drafts_remain_until_individually_dismissed', async () => {
  const editor = await mount();
  for (const [index, text] of ['先', '後'].entries()) {
    preedit(editor.textarea, 'compositionstart');
    preedit(editor.textarea, 'compositionupdate', text);
    preedit(editor.textarea, 'compositionend', text);
    await editor.acknowledge(index, 'refused');
  }
  const drafts = () => editor.queryAllByRole('textbox', { name: 'Recoverable document text' })
    .map((draft) => (draft as HTMLTextAreaElement).value);
  expect(drafts()).toEqual(['先', '後']);
  expect(editor.queryAllByRole('button', { name: 'Dismiss draft' })).toHaveLength(2);
  fireEvent.click(editor.getAllByRole('button', { name: 'Dismiss draft' })[0]!);
  expect(drafts()).toEqual(['後']);
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '新');
  preedit(editor.textarea, 'compositionend', '新');
  await editor.acknowledge(2, 'refused');
  expect(drafts()).toEqual(['後', '新']);
  fireEvent.click(editor.getAllByRole('button', { name: 'Dismiss draft' })[1]!);
  expect(drafts()).toEqual(['後']);
  fireEvent.click(editor.getByRole('button', { name: 'Dismiss draft' }));
  expect(drafts()).toEqual([]);
  expect(editor.commands).toHaveLength(3);
});

test('composition_steps_then_commit_without_retyping_through_paged_editor', async () => {
  const begin = spyOn(composition, 'beginComposition');
  const update = spyOn(composition, 'updateComposition');
  const end = spyOn(composition, 'endComposition');
  restorers.push(() => begin.mockRestore(), () => update.mockRestore(), () => end.mockRestore());
  const editor = await mount();
  beforeinput(editor.textarea, 'insertText', 'x');
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', 'に');
  preedit(editor.textarea, 'compositionupdate', '日本語');
  fireEvent.input(editor.textarea, { inputType: 'insertCompositionText', isComposing: true,
    target: { value: '日本語' } });
  await waitFor(() => { expect(editor.commands).toHaveLength(3); });
  preedit(editor.textarea, 'compositionend', '日本語');
  beforeinput(editor.textarea, 'insertFromComposition', '日本語');
  fireEvent.input(editor.textarea, { inputType: 'insertFromComposition', target: { value: '日本語' } });
  fireEvent.blur(editor.textarea);
  for (let index = 0; index < 3; index += 1) await editor.acknowledge(index, 'applied');
  expect(editor.commands.map(({ kind, payload }) => [kind, payload]) as unknown[]).toEqual([
    ['insertText', { text: 'x' }], ['replaceSelection', { text: 'に' }], ['insertText', { text: '日本語', replaceBefore: 'に' }],
  ]);
  expect(editor.commands[1]!.afterSeq).toBe(editor.commands[0]!.seq);
  expect(editor.commands[2]!.afterSeq).toBe(editor.commands[1]!.seq);
  expect(begin).toHaveBeenCalledTimes(1);
  expect(update).toHaveBeenCalled();
  expect(end).toHaveBeenCalledTimes(1);
  expect(editor.queryByRole('textbox', { name: 'Recoverable document text' })).toBeNull();
});

test('worker_frame_installs_through_frame_presentation_and_retires_echo', async () => {
  const editor = await mount();
  const reconcile = spyOn(editor.binding.echoPainter, 'reconcile');
  restorers.push(() => reconcile.mockRestore());
  beforeinput(editor.textarea, 'insertText', 'x');
  const ticket = editor.binding.admission.getSnapshot().tail!;
  expect(editor.events).toContain('echo:x');
  await editor.acknowledge(0, 'applied');
  expect(reconcile).not.toHaveBeenCalled();
  expect(editor.binding.viewStore.getSnapshot().presentedThroughSeq).toBe(0);
  preedit(editor.textarea, 'compositionstart');
  preedit(editor.textarea, 'compositionupdate', '未確定');
  fireEvent.input(editor.textarea, { inputType: 'insertCompositionText', isComposing: true,
    target: { value: '未確定' } });
  const candidate = frame(2, ticket.seq!, 'x');
  editor.events.length = 0;
  editor.present(candidate);
  expect(editor.events[0]).toBe('pixels');
  expect(reconcile).toHaveBeenCalledTimes(1);
  expect(reconcile.mock.calls[0]![0]).toBe(candidate);
  expect(reconcile.mock.calls[0]![1].map((entry) => entry.ticket)).toEqual([ticket]);
  expect(reconcile.mock.calls[0]![2]).toEqual([]);
  expect(await ticket.presented).toBe('presented');
  expect(editor.binding.viewStore.getSnapshot().geometry?.frameEpoch).toBe(2);
  expect(editor.container.querySelector('canvas[data-page-id=\"1\"]')).toBe(editor.canvas);
  expect(editor.textarea.value).toBe('未確定');
  await waitFor(() => { expect(editor.commands).toHaveLength(2); });
  expect(editor.commands[1]).toMatchObject({ kind: 'replaceSelection', payload: { text: '未確定' } });
  expect(overlays(editor.container)).toEqual([]);
});

test('worker caret blinks on the hybrid interval only while the input is focused', async () => {
  const editor = await mount(false, false, false, undefined, (revision) => revision * 10);
  jest.useFakeTimers();
  restorers.push(() => jest.useRealTimers());
  const caret = () => {
    const overlays = editor.container.querySelectorAll<HTMLElement>('[aria-hidden="true"]');
    expect(overlays).toHaveLength(1);
    return overlays[0]!.style;
  };
  const tick = (ms: number) => act(() => { jest.advanceTimersByTime(ms); });
  expect(caret().opacity).toBe('0');
  act(() => { editor.textarea.focus(); });
  expect(caret().opacity).toBe('1');
  tick(529);
  expect(caret().opacity).toBe('1');
  tick(1);
  expect(caret().opacity).toBe('0');
  tick(530);
  expect(caret().opacity).toBe('1');
  tick(530);
  expect(caret().opacity).toBe('0');
  editor.present(frame(2, 0));
  expect(caretAt(caret())?.left).toBe('20px');
  expect([caret().left, caret().top, caret().willChange]).toEqual(['0px', '0px', 'transform']);
  expect(caret().opacity).toBe('1');
  tick(529);
  expect(caret().opacity).toBe('1');
  tick(1);
  expect(caret().opacity).toBe('0');
  tick(530);
  expect(caret().opacity).toBe('1');
  act(() => { editor.textarea.blur(); });
  expect(caret().opacity).toBe('0');
  tick(530 * 3);
  expect(caret().opacity).toBe('0');
  act(() => { editor.textarea.focus(); });
  expect(caret().opacity).toBe('1');
});

function pointerHost(container: HTMLElement) {
  const host = container.querySelector<HTMLElement>('[data-docx-pages-host]')!;
  const capture = mock(() => {});
  const release = mock(() => {});
  Object.defineProperties(host, {
    getBoundingClientRect: { configurable: true, value: () => ({ x: 0, y: 0, left: 0, top: 0, right: 200, bottom: 40, width: 200, height: 40 }) },
    setPointerCapture: { value: capture },
    hasPointerCapture: { value: () => true },
    releasePointerCapture: { value: release },
  });
  return { host, capture, release };
}

async function pictureEditor(floating = false, editable = true, selected = false, withDropPages = false, dropDirection?: 'rtl' | 'bidiLevel') {
  const move = mock(() => {});
  const resize = mock(() => {});
  const state = { selected, editable, collaborative: false, nested: false, rotation: 0 };
  const displayPage: DisplayPage = { pageIndex: 0, width: 200, height: 40, primitives: [] };
  const nextDisplayPage: DisplayPage = { ...displayPage, pageIndex: 1, primitives: dropDirection ? [{
    kind: 'text', text: 'שלום', x: 80, baselineY: 20, width: 40, font: '12px Arial', color: '#000', docStart: 10, docEnd: 20,
    ...(dropDirection === 'rtl' ? { rtl: true } : { bidiLevel: 1 }),
  }] : [] };
  const box = (revision: number) => ({ pageId: '1', pageIndex: 0, x: revision * 10, y: 5, width: 40, height: 20 });
  const editor = await mount(false, false, false, candidate => ({
    identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
    layoutRevision: candidate.payload.layoutRevision, documentVersion: `v${candidate.revision}`,
    pages: [{ page, bounds: { x: 30, y: 1200, width: 200, height: 40 }, transform: [1, 0, 0, 1, 30, 1200],
      ...(withDropPages ? { displayPage } : {}) },
    ...(withDropPages ? [{ page: { pageId: 'next', pageIndex: 1 }, bounds: { x: 30, y: 1300, width: 200, height: 40 },
      transform: [1, 0, 0, 1, 30, 1300] as const, displayPage: nextDisplayPage }] : [])],
    caret: null, selectionRects: [],
    objects: { version: `v${candidate.revision}`, frameEpoch: candidate.revision, layoutRevision: candidate.payload.layoutRevision,
      // An image-only paragraph also reports an empty-line marker rect: selection rects never decide the handles.
      selection: state.selected ? [box(candidate.revision), { pageId: '1', pageIndex: 0, x: 0, y: 5, width: 4, height: 20 }] : [],
      unbuiltPages: [], objects: [{ handle: 'sticky-image', kind: 'image', story: 'body', floating, nested: state.nested,
        rotation: state.rotation, noChangeAspect: true, ...(state.selected ? { selected: true } : {}), rects: [box(candidate.revision)] }] },
  }), undefined, { zoom: 2, pictures: { canMove: () => state.editable, canMoveInline: () => state.editable && !state.collaborative, move, resize } });
  const { host, capture, release } = pointerHost(editor.container);
  Object.defineProperty(host, 'getBoundingClientRect', { configurable: true, value: () => ({ left: 0, top: 0, width: 460, height: 2480 }) });
  const point = { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, buttons: 1, clientX: 100, clientY: 2420 };
  const overlay = () => host.querySelector<HTMLElement>('.canvas-image-selection-overlay');
  return { ...editor, host, capture, release, point, overlay, move, resize, state };
}

test('collaborative inline picture presses select without arming a drag', async () => {
  const native = {} as display.RustDisplayListQueryEngine;
  const getLoaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue(native);
  const hitTest = mock(() => ({ region: 'body', pos: 12 }));
  const queries = spyOn(display, 'createDisplayListQueries').mockReturnValue({ hitTestRegions: hitTest,
    caretRect: () => ({ pageIndex: 0, x: 80, y: 6, width: 0, height: 18 }),
    rangeRectsOnPages: () => [{ pageIndex: 0, x: 80, y: 6, width: 10, height: 18 }], dispose() {},
  } as unknown as display.DisplayListQueries);
  restorers.push(() => getLoaded.mockRestore(), () => queries.mockRestore());
  const editor = await pictureEditor(false, true, false, true);
  editor.state.collaborative = true;
  fireEvent.pointerDown(editor.host, editor.point);
  await waitFor(() => expect(editor.commands[0]?.kind).toBe('selectPoint'));
  await editor.acknowledge(0, 'noop');
  await waitFor(() => expect(editor.commands[1]?.kind).toBe('select'));
  fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 260, clientY: 2630 });
  expect(editor.host.querySelector('.paged-editor__picture-drop-caret') === null).toBe(true);
  fireEvent.pointerUp(editor.host, { ...editor.point, buttons: 0 });
  expect(editor.move).not.toHaveBeenCalled();
});

test('the mark for a picture dropped into turned text lies across its line', async () => {
  const getLoaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue({} as display.RustDisplayListQueryEngine);
  const queries = spyOn(display, 'createDisplayListQueries').mockReturnValue({
    hitTestRegions: () => ({ region: 'body', pos: 12 }),
    caretRect: () => ({ pageIndex: 1, x: 80, y: 6, width: 18, height: 9 }),
    rangeRectsOnPages: () => [{ pageIndex: 1, x: 80, y: 6, width: 18, height: 7, rotationDeg: -90 }], dispose() {},
  } as unknown as display.DisplayListQueries);
  restorers.push(() => getLoaded.mockRestore(), () => queries.mockRestore());
  const editor = await pictureEditor(false, true, false, true);
  fireEvent.pointerDown(editor.host, editor.point);
  editor.present(frame(7, 0));
  fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 260, clientY: 2630 });
  const mark = editor.host.querySelector<HTMLElement>('.paged-editor__picture-drop-caret');
  expect([mark?.style.width, mark?.style.height]).toEqual(['18px', '1px']);
});

for (const end of ['drop', 'escape', 'escape-no-hit', 'cancel', 'lost-capture', 'no-hit', 'click', 'read-only'] as const) {
  test(`inline picture drag uses a current cross-page drop caret and handles ${end}`, async () => {
    const native = {} as display.RustDisplayListQueryEngine;
    const hitTestRegions = mock((): display.DisplayListRegionHit | null => ({ region: 'body', pos: 12 }));
    const getLoaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue(native);
    const queries = spyOn(display, 'createDisplayListQueries').mockReturnValue({ hitTestRegions,
      caretRect: () => ({ pageIndex: 0, x: 80, y: 6, width: 0, height: 18 }),
      rangeRectsOnPages: () => [{ pageIndex: 0, x: 80, y: 6, width: 10, height: 18 }], dispose() {},
    } as unknown as display.DisplayListQueries);
    restorers.push(() => getLoaded.mockRestore(), () => queries.mockRestore());
    const editor = await pictureEditor(false, true, false, true);
    fireEvent.pointerDown(editor.host, editor.point);
    expect(editor.capture).toHaveBeenCalledWith(1);
    editor.present(frame(7, 0));
    const target = end === 'click' ? editor.point : { ...editor.point, clientX: 260, clientY: 2630 };
    fireEvent.pointerMove(editor.host, target);
    const caret = () => editor.host.querySelector<HTMLElement>('.paged-editor__picture-drop-caret');
    expect(editor.host.querySelector('.paged-editor__picture-drag-preview')).toBeNull();
    if (end === 'click') expect(caret()).toBeNull();
    else {
      expect(caret()?.style.left).toBe('110px');
      expect(caret()?.style.top).toBe('1306px');
      expect(caret()?.style.width).toBe('1px');
      expect(caret()?.style.height).toBe('18px');
    }
    if (end === 'no-hit' || end === 'escape-no-hit') {
      hitTestRegions.mockReturnValue(null);
      fireEvent.pointerMove(editor.host, target);
      expect(caret()).toBeNull();
    }
    if (end === 'escape' || end === 'escape-no-hit') {
      fireEvent.keyDown(document, { key: 'Escape' });
      expect(caret()).toBeNull();
      expect(editor.release).toHaveBeenCalledWith(1);
      hitTestRegions.mockReturnValue({ region: 'body', pos: 12 });
      fireEvent.pointerMove(editor.host, { ...target, clientX: 280 });
    }
    if (end === 'cancel') fireEvent.pointerCancel(editor.host, target);
    if (end === 'lost-capture') fireEvent.lostPointerCapture(editor.host, target);
    if (end === 'read-only') editor.state.editable = false;
    if (end === 'drop') editor.present(frame(8, 0));
    fireEvent.pointerUp(editor.host, { ...target, buttons: 0 });
    expect(caret()).toBeNull();
    expect(editor.commands.map(command => command.kind)).not.toContain('extendSelection');
    if (end === 'drop') {
      expect(hitTestRegions).toHaveBeenLastCalledWith(1, 100, 15);
      expect(editor.move).toHaveBeenCalledWith({ kind: 'moveEmbed', payload: {
        handle: 'sticky-image', expectVersion: 'v1', drop: {
          page: { pageId: 'next', pageIndex: 1 }, x: 100, y: 15, frameEpoch: 8, layoutRevision: 8,
          clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
        },
      } });
    } else expect(editor.move).not.toHaveBeenCalled();
  });
}

for (const direction of ['rtl', 'bidiLevel'] as const) {
  test(`an inline picture drop into ${direction} text reaches the worker without a provisional caret`, async () => {
    const native = {} as display.RustDisplayListQueryEngine;
    const hitTestRegions = mock((): display.DisplayListRegionHit | null => ({ region: 'body', pos: 12 }));
    const getLoaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue(native);
    const queries = spyOn(display, 'createDisplayListQueries').mockReturnValue({ hitTestRegions,
      caretRect: () => ({ pageIndex: 0, x: 80, y: 6, width: 0, height: 18 }),
      rangeRectsOnPages: () => [{ pageIndex: 1, x: 80, y: 6, width: 10, height: 18 }], dispose() {},
    } as unknown as display.DisplayListQueries);
    restorers.push(() => getLoaded.mockRestore(), () => queries.mockRestore());
    const editor = await pictureEditor(false, true, false, true, direction);
    fireEvent.pointerDown(editor.host, editor.point);
    editor.present(frame(7, 0));
    const target = { ...editor.point, clientX: 260, clientY: 2630 };
    fireEvent.pointerMove(editor.host, target);
    expect(editor.host.querySelector('.paged-editor__picture-drop-caret')).toBeNull();
    fireEvent.pointerUp(editor.host, { ...target, buttons: 0 });
    expect(hitTestRegions).toHaveBeenLastCalledWith(1, 100, 15);
    expect(editor.move).toHaveBeenCalledWith({ kind: 'moveEmbed', payload: {
      handle: 'sticky-image', expectVersion: 'v1', drop: {
        page: { pageId: 'next', pageIndex: 1 }, x: 100, y: 15, frameEpoch: 7, layoutRevision: 7,
        clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
      },
    } });
  });
}

test('a picture press places the caret, then selects the picture by handle, and the handles follow the worker selection', async () => {
  const editor = await pictureEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  // The picture selection is fenced behind the caret placement.
  await waitFor(() => expect(editor.commands[0]?.kind).toBe('selectPoint'));
  const fenced = editor.commands.length < 2;
  if (fenced) await editor.acknowledge(0, 'noop');
  await waitFor(() => expect(editor.commands.map(({ kind }) => kind)).toEqual(['selectPoint', 'select']));
  expect(editor.commands[1]!.payload).toEqual({ object: { handle: 'sticky-image', expectVersion: 'v1' } });
  expect(editor.overlay()).toBeNull();
  if (!fenced) await editor.acknowledge(0, 'noop');
  await editor.acknowledge(1, 'noop');
  editor.state.selected = true;
  editor.present(frame(2, editor.commands[1]!.seq));
  await waitFor(() => expect(editor.overlay()?.querySelectorAll('[data-handle]').length).toBe(8));
  expect(editor.overlay()?.style.left).toBe('50px');
  expect(editor.overlay()?.style.top).toBe('1205px');
  editor.state.selected = false;
  editor.present(frame(3, editor.commands[1]!.seq));
  await waitFor(() => expect(editor.overlay()).toBeNull());
});

test('a Shift press on a picture extends the selection through the ordinary path', async () => {
  const editor = await pictureEditor();
  fireEvent.pointerDown(editor.host, { ...editor.point, shiftKey: true });
  await waitFor(() => expect(editor.commands.length).toBeGreaterThan(0));
  expect(editor.commands.map(({ kind }) => kind)).not.toContain('select');
  expect(editor.commands[0]!.payload).toMatchObject({ modifiers: { shift: true } });
  fireEvent.pointerMove(editor.host, { ...editor.point, shiftKey: true, clientX: 140 });
  await waitFor(() => expect(editor.commands.at(-1)?.kind).toBe('extendSelection'));
  expect(editor.commands.map(({ kind }) => kind)).not.toContain('select');
  expect(editor.move).not.toHaveBeenCalled();
});

test('Escape typed in the editor on a selected picture puts the caret after it, and Escape elsewhere is left alone', async () => {
  const editor = await pictureEditor(false, true, true);
  await waitFor(() => expect(editor.overlay()).not.toBeNull());
  fireEvent.keyDown(document, { key: 'Escape' });
  expect(editor.commands).toHaveLength(0);
  fireEvent.keyDown(editor.textarea, { key: 'Escape' });
  await waitFor(() => expect(editor.commands.map(({ kind }) => kind)).toEqual(['navigate']));
  expect(editor.commands[0]!.payload).toEqual({ unit: 'character', direction: 'forward', extend: false });
});

test('Escape typed in the editor before a picture press is selected still leaves the picture', async () => {
  const editor = await pictureEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  fireEvent.pointerUp(editor.host, editor.point);
  fireEvent.keyDown(editor.textarea, { key: 'Escape' });
  await waitFor(() => expect(editor.commands[0]?.kind).toBe('selectPoint'));
  const fenced = editor.commands.length < 2;
  if (fenced) await editor.acknowledge(0, 'noop');
  await waitFor(() => expect(editor.commands.slice(0, 2).map(({ kind }) => kind)).toEqual(['selectPoint', 'select']));
  expect(editor.overlay()).toBeNull();
  if (!fenced) await editor.acknowledge(0, 'noop');
  await editor.acknowledge(1, 'noop');
  await waitFor(() => expect(editor.commands.map(({ kind }) => kind)).toEqual(['selectPoint', 'select', 'navigate']));
  expect(editor.commands[2]!.payload).toEqual({ unit: 'character', direction: 'forward', extend: false });
});

for (const end of ['drop', 'escape', 'cancel', 'lost-capture'] as const) {
  test(`picture handle captures only a resize and handles ${end}`, async () => {
    const editor = await pictureEditor(true, true, true);
    await waitFor(() => expect(editor.overlay()).not.toBeNull());
    const handle = editor.overlay()!.querySelector<HTMLDivElement>('[data-handle="nw"]')!;
    const capture = mock(() => {});
    Object.defineProperties(handle, { setPointerCapture: { value: capture }, hasPointerCapture: { value: () => true }, releasePointerCapture: { value: mock(() => {}) } });
    fireEvent.pointerDown(handle, editor.point);
    expect(capture).toHaveBeenCalledWith(1);
    fireEvent.pointerMove(handle, { ...editor.point, clientX: 80, clientY: 2416 });
    const preview = editor.host.querySelector<HTMLElement>('.paged-editor__picture-resize-preview');
    expect(preview?.style.left).toBe('30px');
    expect(preview?.style.top).toBe('1200px');
    expect(preview?.style.width).toBe('50px');
    expect(preview?.style.height).toBe('25px');
    expect(editor.host.querySelector('.paged-editor__picture-drag-preview')).toBeNull();
    if (end === 'escape') fireEvent.keyDown(document, { key: 'Escape' });
    if (end === 'cancel') fireEvent.pointerCancel(handle, editor.point);
    if (end === 'lost-capture') fireEvent.lostPointerCapture(handle, editor.point);
    fireEvent.pointerUp(handle, { ...editor.point, clientX: 80, clientY: 2416, buttons: 0 });
    expect(editor.host.querySelector('.paged-editor__picture-resize-preview')).toBeNull();
    expect(editor.move).not.toHaveBeenCalled();
    expect(editor.commands).toHaveLength(0);
    if (end === 'drop') expect(editor.resize).toHaveBeenCalledWith({ kind: 'resizeObject', payload: {
      handle: 'sticky-image', expectVersion: 'v1', widthEmu: 50 * 9525, heightEmu: 25 * 9525, hOffsetEmu: 0, vOffsetEmu: 0,
    } });
    else expect(editor.resize).not.toHaveBeenCalled();
  });
}

for (const change of ['scroll', 'ancestor zoom'] as const) {
  test(`picture resize tracks current page coordinates after ${change}`, async () => {
    const editor = await pictureEditor(true, true, true);
    await waitFor(() => expect(editor.overlay()).not.toBeNull());
    let top = 0;
    let scale = 2;
    Object.defineProperty(editor.host, 'getBoundingClientRect', { value: () => ({ left: 0, top, width: 230 * scale, height: 1240 * scale }) });
    const handle = editor.overlay()!.querySelector<HTMLDivElement>('[data-handle="se"]')!;
    Object.defineProperties(handle, { setPointerCapture: { value() {} }, hasPointerCapture: { value: () => true }, releasePointerCapture: { value() {} } });
    const start = { ...editor.point, clientX: 160, clientY: 2450 };
    fireEvent.pointerDown(handle, start);
    if (change === 'scroll') top = -100;
    else scale = 3;
    const end = { ...start, clientX: 100 * scale, clientY: top + 1235 * scale };
    fireEvent.pointerMove(handle, end);
    const preview = editor.host.querySelector<HTMLElement>('.paged-editor__picture-resize-preview');
    expect(preview?.style.width).toBe('60px');
    expect(preview?.style.height).toBe('30px');
    fireEvent.pointerUp(handle, { ...end, buttons: 0 });
    expect(editor.resize).toHaveBeenCalledWith({ kind: 'resizeObject', payload: {
      handle: 'sticky-image', expectVersion: 'v1', widthEmu: 60 * 9525, heightEmu: 30 * 9525,
    } });
  });
}

test('a selected nested picture has no handles and keeps the ordinary selection path', async () => {
  const editor = await pictureEditor(true, true, true);
  editor.state.nested = true;
  editor.present(frame(2, 0));
  await waitFor(() => expect(editor.overlay()).toBeNull());
  fireEvent.pointerDown(editor.host, editor.point);
  await waitFor(() => expect(editor.commands[0]?.kind).toBe('selectPoint'));
  fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 120 });
  fireEvent.pointerUp(editor.host, { ...editor.point, clientX: 120, buttons: 0 });
  expect(editor.commands.map(({ kind }) => kind)).not.toContain('select');
  expect(editor.move).not.toHaveBeenCalled();
  expect(editor.resize).not.toHaveBeenCalled();
});

test('a resize rechecks editing permission immediately before drop', async () => {
  const editor = await pictureEditor(true, true, true);
  await waitFor(() => expect(editor.overlay()).not.toBeNull());
  const handle = editor.overlay()!.querySelector<HTMLDivElement>('[data-handle="e"]')!;
  Object.defineProperties(handle, { setPointerCapture: { value() {} }, hasPointerCapture: { value: () => true }, releasePointerCapture: { value() {} } });
  fireEvent.pointerDown(handle, editor.point);
  fireEvent.pointerMove(handle, { ...editor.point, clientX: 140 });
  editor.state.editable = false;
  fireEvent.pointerUp(handle, { ...editor.point, clientX: 140, buttons: 0 });
  expect(editor.resize).not.toHaveBeenCalled();
});

test('a selected floating picture body still drags', async () => {
  const editor = await pictureEditor(true, true, true);
  await waitFor(() => expect(editor.overlay()).not.toBeNull());
  fireEvent.pointerDown(editor.host, editor.point);
  fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 120 });
  fireEvent.pointerUp(editor.host, { ...editor.point, clientX: 120, buttons: 0 });
  expect(editor.move).toHaveBeenCalledWith({ kind: 'moveObject', payload: {
    handle: 'sticky-image', expectVersion: 'v1', hOffsetEmu: 20 * 9525, vOffsetEmu: 5 * 9525,
  } });
  expect(editor.resize).not.toHaveBeenCalled();
});

test('read-only picture presses do not show resize handles', async () => {
  const editor = await pictureEditor(false, false);
  fireEvent.pointerDown(editor.host, editor.point);
  expect(editor.overlay()).toBeNull();
});

async function provisionalEditor(region: display.DisplayListRegionHit['region'] = 'body', loaded = true) {
  const native = {} as display.RustDisplayListQueryEngine;
  const hitTestRegions = mock(() => ({ region, pos: 12 }));
  const caretRect = mock(() => ({ pageIndex: 0, x: 47, y: 6, width: 0, height: 18 }));
  const dispose = mock(() => {});
  const getLoaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue(loaded ? native : null);
  let resolveEngine!: (engine: display.RustDisplayListQueryEngine) => void;
  const loading = new Promise<display.RustDisplayListQueryEngine>((resolve) => { resolveEngine = resolve; });
  const load = spyOn(display, 'loadRustDisplayListQueryEngine').mockReturnValue(loading);
  const queries = spyOn(display, 'createDisplayListQueries').mockReturnValue({ hitTestRegions, caretRect, dispose } as unknown as display.DisplayListQueries);
  restorers.push(() => getLoaded.mockRestore(), () => load.mockRestore(), () => queries.mockRestore());
  const displayPage: DisplayPage = { pageIndex: 0, width: 200, height: 40, primitives: [] };
  const editor = await mount(false, false, false, candidate => ({
    identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
    layoutRevision: candidate.payload.layoutRevision,
    pages: [{ page, bounds: { x: 30, y: 1200, width: 200, height: 40 },
      transform: [1, 0, 0, 1, 30, 1200], displayPage }],
    caret: { x: 95, y: 1208, width: 1, height: 21 }, selectionRects: [],
  }), undefined, { zoom: 2 });
  const { host } = pointerHost(editor.container);
  const point = { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, buttons: 1,
    detail: 1, clientX: 160, clientY: 2420 };
  const caret = () => host.querySelector<HTMLElement>('[aria-hidden="true"]');
  return { ...editor, host, point, caret, hitTestRegions, caretRect, queries, dispose, load, native, displayPage,
    async finishEngineLoad() {
      await act(async () => {
        getLoaded.mockReturnValue(native);
        resolveEngine(native);
        await loading;
      });
    },
  };
}

test('mount requests the query engine before input and the first click uses it after loading', async () => {
  const editor = await provisionalEditor('body', false);
  expect(editor.load).toHaveBeenCalledTimes(1);
  expect(editor.commands).toHaveLength(0);
  expect(editor.queries).not.toHaveBeenCalled();
  await editor.finishEngineLoad();
  fireEvent.pointerDown(editor.host, editor.point);
  expect(caretAt(editor.caret())?.left).toBe('77px');
  expect(caretAt(editor.caret())?.top).toBe('1206px');
  expect(editor.queries).toHaveBeenCalledWith({ pages: [editor.displayPage] }, editor.native);
  expect(editor.load).toHaveBeenCalledTimes(1);
});

test('a cross-paragraph click ack updates toolbar and formatting before its frame', async () => {
  const editor = await provisionalEditor();
  const before = editor.binding.viewStore.getSnapshot();
  const at = { story: 'body', paraId: 'another-paragraph', offset: 2 };
  const editState: NonNullable<DocxCommandAck['editState']> = {
    ...before.editState!,
    toolbar: {
      paraId: at.paraId, bold: true, italic: false, underline: false, strike: false, superscript: false, subscript: false,
      fontFamily: 'Arial', fontSize: 24, color: null, highlight: null, styleId: null, alignment: null,
      paragraphProperties: {}, hasSelection: false, isMultiParagraph: false, inTable: false,
      isSingleEmbed: false, embedKind: null, isImage: false, inInsertion: false, inDeletion: false,
    },
    effectiveFormatting: {
      bold: true, italic: false, underline: false, strike: false, superscript: false, subscript: false,
      fontFamily: 'Arial', fontSizePt: 12, color: null, highlight: null, styleId: null, alignment: null,
    },
  };
  fireEvent.pointerDown(editor.host, editor.point);
  await editor.acknowledge(0, 'noop', { version: 0, selection: { anchor: at, focus: at }, editState });
  const after = editor.binding.viewStore.getSnapshot();
  expect(after.workerSelection?.focus).toEqual(at);
  expect(after.editState).toEqual(editState);
  expect(after.version).toBe(before.version);
  expect(after.presentedThroughSeq).toBe(before.presentedThroughSeq);
  expect(after.geometry).toBe(before.geometry);
  expect(after.provisionalCaret).not.toBeNull();
});

for (const detail of [0, 1]) {
  test(`pointerdown detail ${detail} paints a provisional caret synchronously at the presented body hit rect`, async () => {
    const editor = await provisionalEditor();
    const before = editor.binding.viewStore.getSnapshot();
    fireEvent.pointerDown(editor.host, { ...editor.point, detail });
    expect(caretAt(editor.caret())?.left).toBe('77px');
    expect(caretAt(editor.caret())?.top).toBe('1206px');
    expect(editor.caret()?.style.height).toBe('18px');
    expect(editor.caret()?.style.opacity).toBe('1');
    expect(editor.binding.viewStore.getSnapshot().geometry).toBe(before.geometry);
    expect(editor.binding.viewStore.getSnapshot().workerSelection).toEqual(before.workerSelection);
    expect(editor.queries).toHaveBeenCalledWith({ pages: [editor.displayPage] }, editor.native);
    expect(editor.hitTestRegions).toHaveBeenCalledWith(0, 50, 10);
    expect(editor.caretRect).toHaveBeenCalledWith(12);
    expect(editor.dispose).not.toHaveBeenCalled();
    expect(editor.load).not.toHaveBeenCalled();
    await waitFor(() => expect(editor.commands).toHaveLength(1));
    expect(editor.binding.viewStore.getSnapshot().provisionalCaret?.throughSeq).toBe(editor.commands[0]!.seq);
    expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: {
      page, x: 50, y: 10, frameEpoch: 1, layoutRevision: 1, clickCount: 1,
      modifiers: { shift: false, alt: false, ctrl: false, meta: false },
    } });
  });
}

test('repeated clicks on a presented page reuse its queries until unmount', async () => {
  const editor = await provisionalEditor();
  for (let click = 0; click < 8; click++) {
    fireEvent.pointerDown(editor.host, { ...editor.point, clientX: 160 + click * 6 });
    fireEvent.pointerUp(editor.host, { ...editor.point, clientX: 160 + click * 6, buttons: 0 });
    await editor.acknowledge(click, 'noop', { version: 0 });
    editor.present(frame(click + 2, editor.commands[click]!.seq));
    await waitFor(() => expect(editor.binding.viewStore.getSnapshot().geometry?.frameEpoch).toBe(click + 2));
  }
  expect(editor.caretRect).toHaveBeenCalledTimes(8);
  expect(editor.queries).toHaveBeenCalledTimes(1);
  expect(editor.dispose).not.toHaveBeenCalled();
  editor.unmount();
  expect(editor.dispose).toHaveBeenCalledTimes(1);
});

test('consecutive detail-zero presses exclude double and triple clicks from the provisional caret', async () => {
  const editor = await provisionalEditor();
  let timeStamp = 100;
  const press = () => {
    const down = new PointerEvent('pointerdown', { ...editor.point, detail: 0, bubbles: true, cancelable: true });
    Object.defineProperty(down, 'timeStamp', { value: timeStamp });
    timeStamp += 100;
    fireEvent(editor.host, down);
    fireEvent.pointerUp(editor.host, { ...editor.point, detail: 0 });
  };
  press();
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).not.toBeNull();
  await waitFor(() => expect(editor.commands).toHaveLength(1));
  await editor.acknowledge(0, 'applied');
  editor.present(frame(2, editor.commands[0]!.seq));
  await waitFor(() => expect(editor.binding.viewStore.getSnapshot().geometry?.frameEpoch).toBe(2));
  editor.caretRect.mockClear();
  press();
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBeNull();
  expect(editor.caretRect).not.toHaveBeenCalled();
  await waitFor(() => expect(editor.commands).toHaveLength(2));
  expect(editor.commands[1]).toMatchObject({ payload: { clickCount: 2 } });
  await editor.acknowledge(1, 'applied');
  editor.present(frame(3, editor.commands[1]!.seq));
  await waitFor(() => expect(editor.binding.viewStore.getSnapshot().geometry?.frameEpoch).toBe(3));
  press();
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBeNull();
  expect(editor.caretRect).not.toHaveBeenCalled();
  await waitFor(() => expect(editor.commands).toHaveLength(3));
  expect(editor.commands[2]).toMatchObject({ payload: { clickCount: 3 } });
});

test('a covering frame replaces the provisional caret with its authoritative caret', async () => {
  const editor = await provisionalEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  expect(caretAt(editor.caret())?.left).toBe('77px');
  await editor.acknowledge(0, 'applied', { version: 0 });
  expect(caretAt(editor.caret())?.left).toBe('77px');
  editor.present(frame(2, editor.commands[0]!.seq));
  await waitFor(() => expect(caretAt(editor.caret())?.left).toBe('95px'));
  expect(caretAt(editor.caret())?.top).toBe('1208px');
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBeNull();
});

for (const excluded of ['shift-click', 'non-body hit', 'stale geometry', 'pending input', 'unloaded engine', 'double-click', 'triple-click', 'nonprimary press', 'secondary button', 'read-only', 'composition', 'modified click']) {
  test(`provisional caret does not engage for ${excluded}`, async () => {
    const editor = await provisionalEditor(excluded === 'non-body hit' ? 'header' : 'body', excluded !== 'unloaded engine');
    const queryCount = editor.queries.mock.calls.length;
    if (excluded === 'stale geometry') {
      act(() => editor.binding.viewStore.acceptWorkerState(identity, {
        epoch: 1, version: 1, throughSeq: 1, presentedThroughSeq: 0,
        selection: undefined, editState: undefined,
      }));
    }
    if (excluded === 'read-only') act(() => { editor.binding.admission.setReadOnly(true); });
    if (excluded === 'composition') preedit(editor.textarea, 'compositionstart');
    if (excluded === 'pending input') beforeinput(editor.textarea, 'insertText', 'x');
    fireEvent.pointerDown(editor.host, { ...editor.point, shiftKey: excluded === 'shift-click',
      isPrimary: excluded !== 'nonprimary press', button: excluded === 'secondary button' ? 2 : 0,
      ctrlKey: excluded === 'modified click', detail: excluded === 'double-click' ? 2 : excluded === 'triple-click' ? 3 : 0 });
    expect(editor.binding.viewStore.getSnapshot().provisionalCaret ?? null).toBeNull();
    expect(caretAt(editor.caret())?.left).not.toBe('77px');
    expect(editor.caretRect).not.toHaveBeenCalled();
    if (excluded !== 'non-body hit') expect(editor.queries).toHaveBeenCalledTimes(queryCount);
    expect(editor.load).toHaveBeenCalledTimes(excluded === 'unloaded engine' ? 1 : 0);
  });
}

test('a navigate intent drops the provisional caret before another frame', async () => {
  const editor = await provisionalEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  expect(caretAt(editor.caret())?.left).toBe('77px');
  await editor.acknowledge(0, 'applied');
  fireEvent.keyDown(editor.textarea, { key: 'ArrowRight', code: 'ArrowRight' });
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBeNull();
  expect(editor.caret()).toBeNull();
  await waitFor(() => expect(editor.commands[1]?.kind).toBe('navigate'));
});

test('composition start drops the provisional caret', async () => {
  const editor = await provisionalEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  expect(caretAt(editor.caret())?.left).toBe('77px');
  preedit(editor.textarea, 'compositionstart');
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBeNull();
  expect(editor.caret()).toBeNull();
});

test('typing waits for the click frame before echo paints the predicted caret', async () => {
  const editor = await provisionalEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  expect(caretAt(editor.caret())?.left).toBe('77px');
  beforeinput(editor.textarea, 'insertText', 'x');
  expect(editor.events).not.toContain('echo:x');
  expect(caretAt(editor.caret())?.left).toBe('77px');
  await editor.acknowledge(0, 'applied');
  await editor.acknowledge(1, 'applied');
  const setCaret = spyOn(editor.binding.viewStore, 'setProvisionalCaret');
  restorers.push(() => setCaret.mockRestore());
  editor.present(frame(2, editor.commands[0]!.seq));
  await waitFor(() => expect(editor.events).toContain('echo:x'));
  const predicted = { source: 'echo' as const, throughSeq: editor.commands[1]!.seq, pageIndex: 0,
    rect: { x: 40, y: 1200, width: 1, height: 40 } };
  expect(setCaret).toHaveBeenCalledWith(predicted);
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toEqual(predicted);
  expect(caretAt(editor.caret())?.left).toBe('40px');
  expect(caretAt(editor.caret())?.top).toBe('1200px');
});

test('typing paints the predicted caret before any acknowledgement and holds it until covering geometry', async () => {
  const editor = await mount(false, false, false, undefined, (revision) => revision === 1 ? 0 : 10);
  const caret = () => editor.container.querySelector<HTMLElement>('[aria-hidden="true"]');
  expect(caretAt(caret())?.left).toBe('0px');
  beforeinput(editor.textarea, 'insertText', 'x');
  expect(editor.events).toContain('echo:x');
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret?.source).toBe('echo');
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret?.rect).toEqual({ x: 10, y: 0, width: 1, height: 40 });
  expect(caretAt(caret())?.left).toBe('10px');
  await editor.acknowledge(0, 'applied');
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).not.toBeNull();
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret?.throughSeq).toBe(editor.commands[0]!.seq);
  expect(caret()).not.toBeNull();
  expect(caretAt(caret())?.left).toBe('10px');
  editor.present(frame(2, editor.commands[0]!.seq, 'x'));
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBeNull();
  expect(caretAt(caret())?.left).toBe('10px');
});

test('typing a predicted key moves only the caret without republishing the editor snapshot', async () => {
  const editor = await mount(false, false, false, undefined, () => 0);
  const caret = () => editor.container.querySelector<HTMLElement>('[aria-hidden="true"]');
  expect(caretAt(caret())?.left).toBe('0px');
  let renders = 0;
  const off = editor.binding.viewStore.subscribe(() => { renders += 1; });
  try {
    beforeinput(editor.textarea, 'insertText', 'x');
    expect(editor.events).toContain('echo:x');
    expect(editor.binding.viewStore.getSnapshot().provisionalCaret?.source).toBe('echo');
    expect(caretAt(caret())?.left).toBe('10px');
    expect(renders).toBe(0);
  } finally { off(); }
});

test('an echo clear does not remove a click caret the painter did not publish', async () => {
  const editor = await provisionalEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  expect(caretAt(editor.caret())?.left).toBe('77px');
  beforeinput(editor.textarea, 'insertText', 'x');
  await editor.acknowledge(0, 'applied');
  await editor.acknowledge(1, 'applied');
  editor.present(frame(2, editor.commands[0]!.seq));
  await waitFor(() => expect(editor.events).toContain('echo:x'));
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret?.source).toBe('echo');
  let clickSeq = 999;
  const click = { source: 'click' as const, get throughSeq() { return clickSeq; }, pageIndex: 0,
    rect: { x: 77, y: 1206, width: 1, height: 18 } };
  act(() => { editor.binding.viewStore.setProvisionalCaret(click); });
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBe(click);
  act(() => { editor.binding.echoPainter.disable('unsupported'); });
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret).toBe(click);
  clickSeq = 1000;
  expect(editor.binding.viewStore.getSnapshot().provisionalCaret?.throughSeq).toBe(1000);
});

test('touch presses allow native panning without selecting or focusing the input', async () => {
  const editor = await mount();
  const { host, capture } = pointerHost(editor.container);
  const surface = editor.container.querySelector<HTMLElement>('.canvas-page[data-page-id="1"]')!;
  expect(host.style.touchAction).toBe('manipulation');
  expect(surface.style.touchAction).toBe('manipulation');
  const down = new PointerEvent('pointerdown', { pointerId: 1, pointerType: 'touch', isPrimary: true,
    button: 0, buttons: 1, clientX: 50, clientY: 10, bubbles: true, cancelable: true });
  fireEvent(surface, down);
  expect(down.defaultPrevented).toBe(false);
  expect(capture).not.toHaveBeenCalled();
  expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(0);
  expect(document.activeElement).not.toBe(editor.textarea);
});

test('a touch tap places the caret on release and keeps the document input focused', async () => {
  const editor = await mount();
  const { host } = pointerHost(editor.container);
  const point = { pointerId: 1, pointerType: 'touch', isPrimary: true, button: 0, clientX: 50, clientY: 10 };
  fireEvent.pointerDown(host, { ...point, buttons: 1 });
  expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(0);
  fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 52 });
  fireEvent.pointerUp(host, { ...point, clientX: 52 });
  await waitFor(() => expect(editor.commands).toHaveLength(1));
  expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: { page, x: 52, y: 10, clickCount: 1 } });
  const mouse = new MouseEvent('mousedown', { button: 0, bubbles: true, cancelable: true });
  fireEvent(host, mouse);
  expect(mouse.defaultPrevented).toBe(true);
  expect(document.activeElement).toBe(editor.textarea);
});

for (const end of ['up', 'cancel', 'lost-capture'] as const) {
  test(`a touch long press extends selection until pointer ${end}`, async () => {
    const editor = await mount();
    const { host, capture, release } = pointerHost(editor.container);
    jest.useFakeTimers();
    restorers.push(() => jest.useRealTimers());
    const point = { pointerId: 1, pointerType: 'touch', isPrimary: true, button: 0, clientX: 50, clientY: 10 };
    fireEvent.pointerDown(host, { ...point, buttons: 1 });
    fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 57 });
    act(() => { jest.advanceTimersByTime(499); });
    expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(0);
    expect(capture).not.toHaveBeenCalled();
    expect(host.style.touchAction).toBe('manipulation');
    act(() => { jest.advanceTimersByTime(1); });
    expect(capture).toHaveBeenCalledWith(1);
    expect(host.style.touchAction).toBe('none');
    const move = new Event('touchmove', { bubbles: true, cancelable: true });
    fireEvent(host, move);
    expect(move.defaultPrevented).toBe(true);
    fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 80 });
    if (end === 'up') fireEvent.pointerUp(host, { ...point, clientX: 80 });
    else if (end === 'cancel') fireEvent.pointerCancel(host, point);
    else fireEvent.lostPointerCapture(host, point);
    expect(release).toHaveBeenCalledWith(1);
    expect(host.style.touchAction).toBe('manipulation');
    fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 90 });
    jest.useRealTimers();
    await waitFor(() => expect(editor.commands).toHaveLength(2));
    expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: { page, x: 50, y: 10 } });
    expect(editor.commands[1]).toMatchObject({ kind: 'extendSelection', payload: { page, x: 80, y: 10 } });
  });
}

test('a touch long press keeps selecting when capture transfers from the canvas to the host', async () => {
  const editor = await mount();
  const { host, capture, release } = pointerHost(editor.container);
  jest.useFakeTimers();
  restorers.push(() => jest.useRealTimers());
  const point = { pointerId: 1, pointerType: 'touch', isPrimary: true, button: 0, clientX: 50, clientY: 10 };
  // a touch lands on the page box: the page bitmap sits in a layer that takes no pointer events
  const pageBox = editor.container.querySelector<HTMLElement>('.canvas-page[data-page-id="1"]')!;
  fireEvent.pointerDown(pageBox, { ...point, buttons: 1 });
  act(() => { jest.advanceTimersByTime(500); });
  expect(capture).toHaveBeenCalledWith(1);
  fireEvent.lostPointerCapture(pageBox, { ...point, bubbles: true });
  expect(release).not.toHaveBeenCalled();
  expect(host.style.touchAction).toBe('none');
  fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 80 });
  fireEvent.pointerUp(host, { ...point, clientX: 80 });
  expect(release).toHaveBeenCalledWith(1);
  expect(host.style.touchAction).toBe('manipulation');
  fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 90 });
  jest.useRealTimers();
  await waitFor(() => expect(editor.commands).toHaveLength(2));
  expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: { page, x: 50, y: 10 } });
  expect(editor.commands[1]).toMatchObject({ kind: 'extendSelection', payload: { page, x: 80, y: 10 } });
});

test('a touch swipe cancels long press and keeps native scrolling', async () => {
  const editor = await mount();
  const { host, capture } = pointerHost(editor.container);
  jest.useFakeTimers();
  restorers.push(() => jest.useRealTimers());
  const point = { pointerId: 1, pointerType: 'touch', isPrimary: true, button: 0, clientX: 50, clientY: 10 };
  fireEvent.pointerDown(host, { ...point, buttons: 1 });
  fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 80 });
  act(() => { jest.advanceTimersByTime(500); });
  const move = new Event('touchmove', { bubbles: true, cancelable: true });
  fireEvent(host, move);
  expect(move.defaultPrevented).toBe(false);
  fireEvent.pointerUp(host, { ...point, clientX: 80 });
  expect(capture).not.toHaveBeenCalled();
  expect(host.style.touchAction).toBe('manipulation');
  expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(0);
  expect(editor.commands).toEqual([]);
});

test('touch taps seven pixels apart select a word then a paragraph', async () => {
  const editor = await mount();
  const { host } = pointerHost(editor.container);
  for (const [index, clientX] of [50, 57, 64].entries()) {
    const point = { pointerId: 1, pointerType: 'touch', isPrimary: true, button: 0, clientX, clientY: 10 };
    const timeStamp = (index + 1) * 100;
    fireTimedPointer(host, 'pointerdown', { ...point, buttons: 1 }, timeStamp);
    fireTimedPointer(host, 'pointerup', point, timeStamp);
  }
  await waitFor(() => expect(editor.commands).toHaveLength(3));
  expect(editor.commands).toMatchObject([
    { kind: 'selectPoint', payload: { clickCount: 1 } },
    { kind: 'selectPoint', payload: { clickCount: 2 } },
    { kind: 'selectPoint', payload: { clickCount: 3 } },
  ]);
});

for (const end of ['move', 'release-away', 'cancel', 'lost-capture'] as const) {
  test(`a touch ${end} does not place the caret or extend selection`, async () => {
    const editor = await mount();
    const { host } = pointerHost(editor.container);
    const point = { pointerId: 1, pointerType: 'touch', isPrimary: true, button: 0, clientX: 50, clientY: 10 };
    fireEvent.pointerDown(host, { ...point, buttons: 1 });
    if (end === 'move') {
      const move = new PointerEvent('pointermove', { ...point, buttons: 1, clientY: 30, bubbles: true, cancelable: true });
      fireEvent(host, move);
      expect(move.defaultPrevented).toBe(false);
      fireEvent.pointerMove(host, { ...point, buttons: 1 });
    } else if (end === 'cancel') fireEvent.pointerCancel(host, point);
    else if (end === 'lost-capture') fireEvent.lostPointerCapture(host, point);
    fireEvent.pointerUp(host, { ...point, clientY: end === 'release-away' ? 30 : 10 });
    expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(0);
    expect(editor.commands).toEqual([]);
    expect(document.activeElement).not.toBe(editor.textarea);
  });
}

for (const target of ['pages', 'outside']) {
  test(`a second touch on ${target} cancels pending caret placement`, async () => {
    const editor = await mount();
    const { host } = pointerHost(editor.container);
    const second = target === 'pages' ? host : document.body;
    const point = { pointerType: 'touch', button: 0, clientX: 50, clientY: 10 };
    fireEvent.pointerDown(host, { ...point, pointerId: 1, isPrimary: true, buttons: 1 });
    fireEvent.pointerDown(second, { ...point, pointerId: 2, isPrimary: false, buttons: 1 });
    fireEvent.pointerUp(second, { ...point, pointerId: 2, isPrimary: false });
    fireEvent.pointerUp(host, { ...point, pointerId: 1, isPrimary: true });
    expect(editor.binding.admission.getSnapshot().originalUnackedIntents).toBe(0);
    expect(editor.commands).toEqual([]);
    expect(document.activeElement).not.toBe(editor.textarea);
  });
}

for (const pointerType of ['mouse', 'pen']) {
  test(`${pointerType} dragging selects text and stops extending after release`, async () => {
    const editor = await mount();
    const { host, capture, release } = pointerHost(editor.container);
    const point = { pointerId: 1, pointerType, isPrimary: true, button: 0, clientX: 50, clientY: 10 };
    const down = new PointerEvent('pointerdown', { ...point, buttons: 1, bubbles: true, cancelable: true });
    fireEvent(host, down);
    expect(down.defaultPrevented).toBe(true);
    expect(capture).toHaveBeenCalledWith(1);
    fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 80 });
    fireEvent.pointerUp(host, { ...point, clientX: 80 });
    expect(release).toHaveBeenCalledWith(1);
    fireEvent.pointerMove(host, { ...point, buttons: 1, clientX: 90 });
    await waitFor(() => expect(editor.commands).toHaveLength(2));
    expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: { page, x: 50, y: 10 } });
    expect(editor.commands[1]).toMatchObject({ kind: 'extendSelection', payload: { page, x: 80, y: 10 } });
    expect(document.activeElement).toBe(editor.textarea);
  });
}

for (const pointerType of ['mouse', 'touch']) {
  test(`a ${pointerType} press outside the pages ends their click sequence`, async () => {
    const counts: number[] = [];
    const editor = await mount(false, false, false, undefined, undefined, {
      onPartPoint: ({ clickCount }) => { counts.push(clickCount); return true; },
      pageOverlays: <button type="button">Close header editing</button>,
    });
    const { host } = pointerHost(editor.container);
    let timeStamp = 100;
    const press = (target: Element) => {
      const point = { pointerId: 1, pointerType, isPrimary: true, button: 0, clientX: 50, clientY: 10 };
      fireTimedPointer(target, 'pointerdown', point, timeStamp);
      fireTimedPointer(target, 'pointerup', point, timeStamp);
      timeStamp += 100;
    };
    press(host);
    press(host);
    press(editor.getByRole('button', { name: 'Close header editing' }));
    press(host);
    press(host);
    press(document.body);
    press(host);
    expect(counts).toEqual([1, 2, 1, 2, 1]);
  });
}

test('presses after a double-click on a header are held until it opens, then the first one places a caret', async () => {
  const counts: number[] = [];
  let open = false;
  const editor = await mount(false, false, false, undefined, undefined, {
    onPartPoint: ({ clickCount }) => { counts.push(clickCount); return !open; },
  });
  const { host } = pointerHost(editor.container);
  const point = { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, clientX: 50, clientY: 10 };
  const press = (time: number) => {
    fireTimedPointer(host, 'pointerdown', point, time);
    fireTimedPointer(host, 'pointerup', point, time + 10);
  };
  for (const time of [100, 180, 260, 340]) press(time);
  expect(counts).toEqual([1, 2, 3, 3]);
  expect(editor.commands).toHaveLength(0);
  open = true;
  press(420);
  await waitFor(() => expect(editor.commands).toHaveLength(1));
  expect(counts.slice(4)).toEqual([3, 1]);
  expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: { clickCount: 1 } });
  press(500);
  await waitFor(() => expect(editor.commands).toHaveLength(2));
  expect(editor.commands[1]).toMatchObject({ kind: 'selectPoint', payload: { clickCount: 2 } });
});

test('a third press that reaches a closed header after a double-click in the body holds no further press', async () => {
  const counts: number[] = [];
  const editor = await mount(false, false, false, undefined, undefined, {
    onPartPoint: ({ clickCount }) => counts.push(clickCount) > 2,
  });
  const { host } = pointerHost(editor.container);
  const point = { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, clientX: 50, clientY: 10 };
  for (const time of [100, 180, 260, 340]) {
    fireTimedPointer(host, 'pointerdown', point, time);
    fireTimedPointer(host, 'pointerup', point, time + 10);
  }
  expect(counts).toEqual([1, 2, 3, 1]);
});

test('a table border dragged without a reported move resizes the table, a press that hardly moves does not', async () => {
  const resize = mock((_intent: unknown) => {});
  const cell = (column: number) => ({ handle: `cell-${column}`, kind: 'cell' as const, story: `body:t0:r0c${column}`,
    rects: [{ pageId: '1', pageIndex: 0, x: column * 100, y: 5, width: 100, height: 30 }],
    cell: { table: 'body#0', row: 0, column, rowspan: 1, colspan: 1, columns: 2, exact: true } });
  const editor = await mount(false, false, false, candidate => ({
    identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
    layoutRevision: candidate.payload.layoutRevision, documentVersion: `v${candidate.revision}`,
    pages: [{ page, bounds: { x: 0, y: 0, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0] }],
    caret: null, selectionRects: [],
    objects: { version: `v${candidate.revision}`, frameEpoch: candidate.revision, layoutRevision: candidate.payload.layoutRevision,
      selection: [], unbuiltPages: [], objects: [cell(0), cell(1)] },
  }), undefined, { tables: { canResize: () => true, resize } });
  const { host } = pointerHost(editor.container);
  const point = { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, clientX: 100, clientY: 20 };
  // The last release is another button's, after the left one was let go on the border.
  for (const [clientX, button] of [[102, 0], [130, 0], [130, 2]]) {
    fireEvent.pointerDown(host, { ...point, buttons: 1 });
    fireEvent.pointerUp(host, { ...point, clientX, button });
  }
  expect(resize.mock.calls).toEqual([[expect.objectContaining({ kind: 'resizeObject',
    payload: expect.objectContaining({ columnEdge: 1, deltaTwips: 450 }) })]]);
});

test('a band press the part handler maps to the body selects that body point and focuses the input', async () => {
  const points: number[] = [];
  const editor = await mount(false, false, false, undefined, undefined, {
    onPartPoint: ({ y }) => { points.push(y); return { bodyY: 30 }; },
  });
  const { host } = pointerHost(editor.container);
  editor.textarea.blur();
  fireEvent.pointerDown(host, { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, clientX: 50, clientY: 10 });
  expect(points).toEqual([10]);
  await waitFor(() => expect(editor.commands).toHaveLength(1));
  expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: { page, x: 50, y: 30, clickCount: 1 } });
  expect(document.activeElement).toBe(editor.textarea);
});

test('a band press the part handler consumes selects nothing', async () => {
  const editor = await mount(false, false, false, undefined, undefined, { onPartPoint: () => true });
  const { host } = pointerHost(editor.container);
  editor.textarea.blur();
  fireEvent.pointerDown(host, { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, clientX: 50, clientY: 10 });
  await act(async () => { await Promise.resolve(); });
  expect(editor.commands).toHaveLength(0);
  expect(document.activeElement).not.toBe(editor.textarea);
});

test('single_cell selection keeps the worker caret next to its highlight', async () => {
  const editor = await mount(true, false, true);
  await waitFor(() => expect(editor.container.querySelectorAll('[aria-hidden="true"]')).toHaveLength(2));
});

test('multi_cell selection hides the worker caret but keeps its highlight', async () => {
  const editor = await mount(true, false, true, undefined, () => 10, {}, true);
  await waitFor(() => expect(editor.container.querySelectorAll('[aria-hidden="true"]')).toHaveLength(1));
});

for (const change of ['scroll', 'ancestor zoom'] as const) {
  test(`picture drag tracks current page coordinates after ${change}`, async () => {
    const move = mock(() => {});
    const editor = await mount(false, false, false, candidate => ({
      identity, documentVersion: 'v1', coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
      layoutRevision: candidate.payload.layoutRevision, caret: null, selectionRects: [],
      pages: [{ page, bounds: { x: 0, y: 0, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0] }],
      objects: { version: 'v1', frameEpoch: candidate.revision, layoutRevision: candidate.payload.layoutRevision,
        selection: [], unbuiltPages: [], objects: [{ handle: 'picture', kind: 'image', story: 'body', floating: true,
          rects: [{ ...page, x: 20, y: 5, width: 40, height: 20 }] }] },
    }), undefined, { pictures: { canMove: () => true, canMoveInline: () => true, move, resize: mock(() => {}) } });
    const host = editor.container.querySelector<HTMLElement>('[data-docx-pages-host]')!;
    let top = 100;
    let scale = 1;
    Object.defineProperties(host, {
      getBoundingClientRect: { value: () => ({ left: 0, top, width: 200 * scale, height: 40 * scale }) },
      setPointerCapture: { value() {} }, hasPointerCapture: { value: () => true }, releasePointerCapture: { value() {} },
    });
    const point = { pointerId: 1, pointerType: 'mouse', button: 0, buttons: 1, clientX: 30, clientY: 110 };
    fireEvent.pointerDown(host, point);
    if (change === 'scroll') top = 80;
    else scale = 2;
    const end = { ...point, clientX: 50 * scale, clientY: top + 15 * scale };
    fireEvent.pointerMove(host, end);
    const preview = host.querySelector<HTMLElement>('.paged-editor__picture-drag-preview')!;
    expect(preview.style.left).toBe('40px');
    expect(preview.style.top).toBe('10px');
    fireEvent.pointerUp(host, { ...end, buttons: 0 });
    expect(move).toHaveBeenCalledWith({ kind: 'moveObject', payload: {
      handle: 'picture', expectVersion: 'v1', hOffsetEmu: 40 * 9525, vOffsetEmu: 10 * 9525,
    } });
  });
}

test('rotated pictures remain selected without unsupported resize handles', async () => {
  const editor = await pictureEditor(true, true, true);
  await waitFor(() => expect(editor.overlay()?.querySelectorAll('[data-handle]').length).toBe(8));
  for (const [index, rotation] of [90, 45, -90].entries()) {
    editor.state.rotation = rotation;
    editor.present(frame(index + 2, 0));
    await waitFor(() => expect(editor.overlay()?.querySelectorAll('[data-handle]').length).toBe(0));
    expect(editor.overlay()).not.toBeNull();
  }
});

async function dragEditor(props: Partial<PeerlessPagedEditorProps> = {}, content?: { displayPage: DisplayPage; objects: unknown[]; nextPage?: boolean }) {
  const editor = await mount(false, false, false, candidate => ({
    identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision,
    layoutRevision: candidate.payload.layoutRevision,
    pages: [{ page, bounds: { x: 30, y: 1200, width: 200, height: 40 }, transform: [1, 0, 0, 1, 30, 1200],
      ...(content ? { displayPage: content.displayPage } : {}) },
      ...(content?.nextPage ? [{ page: { pageId: 'next', pageIndex: 1 }, bounds: { x: 30, y: 1250, width: 200, height: 40 },
        transform: [1, 0, 0, 1, 30, 1250] as const }] : [])],
    caret: null, selectionRects: [],
    ...(content ? { documentVersion: 'v1', objects: { version: 'v1', frameEpoch: candidate.revision,
      layoutRevision: candidate.payload.layoutRevision, selection: [], unbuiltPages: [], objects: content.objects } as never } : {}),
  }), undefined, { zoom: 2, ...props });
  const { host } = pointerHost(editor.container);
  Object.defineProperty(host, 'getBoundingClientRect', { configurable: true, value: () => ({ left: 0, top: 0, width: 460, height: 2480 }) });
  const point = { pointerId: 1, pointerType: 'mouse', isPrimary: true, button: 0, buttons: 1, clientX: 100, clientY: 2420 };
  return { ...editor, host, point };
}

/** A text engine that answers with `queries`, or finds no text. */
function textEngine(queries: object = { hitTestRegions: () => null }) {
  const loaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue({} as display.RustDisplayListQueryEngine);
  const created = spyOn(display, 'createDisplayListQueries').mockImplementation(() => ({ dispose() {}, ...queries }) as unknown as display.DisplayListQueries);
  restorers.push(() => loaded.mockRestore(), () => created.mockRestore());
}

/** An editor whose page starts with 20px above a table of two rows, optionally with a page after it. */
async function tableEditor(props: Partial<PeerlessPagedEditorProps> = {}, nextPage = false) {
  if (!display.loadedRustDisplayListQueryEngine()) textEngine();
  const cell = (row: number) => ({ kind: 'cell', handle: `r${row}`, story: `body:t0:r${row}c0`,
    rects: [{ ...page, x: 40, y: 20 + row * 10, width: 120, height: 10 }],
    cell: { table: 'body#0', row, column: 0, rowspan: 1, colspan: 1, columns: 1, exact: true } });
  return dragEditor(props, { displayPage: { pageIndex: 0, width: 200, height: 40, primitives: [] }, objects: [cell(0), cell(1)], nextPage });
}

test('a drag move held behind a slow reply is submitted before a later key, never after it', async () => {
  const editor = await dragEditor();
  fireEvent.pointerDown(editor.host, editor.point);
  fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 140 });
  fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 180 });
  fireEvent.keyDown(editor.textarea, { key: 'ArrowRight', code: 'ArrowRight' });
  for (let index = 0; index < 4; index += 1) await editor.acknowledge(index, 'noop');
  await act(async () => { await new Promise<void>((resolve) => setTimeout(resolve, 10)); });
  expect(editor.commands.map(({ kind }) => kind)).toEqual(['selectPoint', 'extendSelection', 'extendSelection', 'navigate']);
  expect(editor.commands[2]!.payload).toMatchObject({ x: 60 });
  fireEvent.pointerUp(editor.host, { ...editor.point, clientX: 180, buttons: 0 });
  await act(async () => { await new Promise<void>((resolve) => setTimeout(resolve, 10)); });
  expect(editor.commands).toHaveLength(4);
});

for (const end of ['unmount', 'source change'] as const) {
  test(`a drag selection ends on ${end}`, async () => {
    const dragging = mock((_active: boolean) => {});
    const editor = await dragEditor({ onDragSelectionChange: dragging });
    fireEvent.pointerDown(editor.host, editor.point);
    fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 140 });
    fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 180 });
    expect(dragging.mock.calls).toEqual([[true]]);
    if (end === 'unmount') editor.unmount();
    else editor.rerender(<PeerlessPagedEditor zoom={2} onDragSelectionChange={dragging}
      sessionOptions={{ ...editor.sessionOptions, source: Uint8Array.of(2) }} />);
    await waitFor(() => expect(dragging.mock.calls).toEqual([[true], [false]]));
  });
}

for (const end of ['unmount', 'source change'] as const) {
  test(`a table row drag ends on ${end}`, async () => {
    const dragging = mock((_active: boolean) => {});
    const editor = await tableEditor({ onDragSelectionChange: dragging });
    fireEvent.pointerDown(editor.host, { ...editor.point, clientX: 120, clientY: 2450 });
    fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 120, clientY: 2470 });
    expect(dragging.mock.calls).toEqual([[true]]);
    await waitFor(() => expect(editor.commands[0]).toMatchObject({ kind: 'selectTableCells', payload: { target: 'row' } }));
    if (end === 'unmount') editor.unmount();
    else editor.rerender(<PeerlessPagedEditor zoom={2} onDragSelectionChange={dragging}
      sessionOptions={{ ...editor.sessionOptions, source: Uint8Array.of(2) }} />);
    await waitFor(() => expect(dragging.mock.calls).toEqual([[true], [false]]));
  });
}

test('a drag beside a table selects its rows before a later key and ends on release', async () => {
  const editor = await tableEditor();
  const beside = { ...editor.point, clientX: 120 };
  fireEvent.pointerMove(editor.host, { ...beside, clientY: 2450, buttons: 0 });
  expect(editor.host.dataset.tableSelect).toBe('row');
  fireEvent.pointerDown(editor.host, { ...beside, clientY: 2450 });
  for (const clientY of [2470, 2450, 2470]) fireEvent.pointerMove(editor.host, { ...beside, clientY });
  fireEvent.keyDown(editor.textarea, { key: 'ArrowRight', code: 'ArrowRight' });
  for (let index = 0; index < 4; index += 1) await editor.acknowledge(index, 'noop');
  expect(editor.commands.map(({ kind, payload }) => [kind, (payload as { cells?: { head: string } }).cells?.head]))
    .toEqual([['selectTableCells', 'r0'], ['selectTableCells', 'r1'], ['selectTableCells', 'r1'], ['navigate', undefined]]);
  expect(editor.commands[2]!.payload).toMatchObject({ target: 'row', cells: { anchor: 'r0', head: 'r1' } });
  fireEvent.pointerUp(editor.host, { ...beside, clientY: 2470, buttons: 0 });
  fireEvent.pointerDown(editor.host, { ...editor.point, clientX: 200, clientY: 2470 });
  await waitFor(() => expect(editor.commands.at(-1)).toMatchObject({ kind: 'selectPoint' }));
});

test('a drag that began in a table stays inside it', async () => {
  const editor = await tableEditor();
  fireEvent.pointerDown(editor.host, { ...editor.point, clientX: 200, clientY: 2455 });
  fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 440, clientY: 2560 });
  await editor.acknowledge(0, 'noop');
  await waitFor(() => expect(editor.commands.at(-1)).toMatchObject({ kind: 'extendSelection', payload: { x: 159, y: 39 } }));
});

test('a drag that jumps to a page without its table reaches the end of the table', async () => {
  const cells = await tableEditor({}, true);
  fireEvent.pointerDown(cells.host, { ...cells.point, clientX: 200, clientY: 2445 });
  fireEvent.pointerMove(cells.host, { ...cells.point, clientX: 200, clientY: 2560 });
  await cells.acknowledge(0, 'noop');
  await waitFor(() => expect(cells.commands.at(-1)).toMatchObject({ kind: 'extendSelection', payload: { page: { pageIndex: 0 }, x: 70, y: 39 } }));
  cells.unmount();
  const rows = await tableEditor({}, true);
  fireEvent.pointerDown(rows.host, { ...rows.point, clientX: 120, clientY: 2450 });
  fireEvent.pointerMove(rows.host, { ...rows.point, clientX: 120, clientY: 2560 });
  await rows.acknowledge(0, 'noop');
  await waitFor(() => expect(rows.commands.at(-1)).toMatchObject({ kind: 'selectTableCells', payload: { target: 'row', cells: { anchor: 'r0', head: 'r1' } } }));
});

test('a press on the text line above a table places the caret, one in the gap selects the column', async () => {
  const loaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue({} as display.RustDisplayListQueryEngine);
  const queries = spyOn(display, 'createDisplayListQueries').mockImplementation(() => ({
    hitTestRegions: () => ({ region: 'body', pos: 3 }), caretRect: () => ({ pageIndex: 0, x: 0, y: 0, width: 0, height: 19 }), rangeRectsOnPages: () => [], dispose() {},
  }) as unknown as display.DisplayListQueries);
  restorers.push(() => loaded.mockRestore(), () => queries.mockRestore());
  const editor = await tableEditor();
  fireEvent.pointerDown(editor.host, { ...editor.point, clientX: 160, clientY: 2436 });
  fireEvent.pointerUp(editor.host, { ...editor.point, clientX: 160, clientY: 2436, buttons: 0 });
  fireEvent.pointerDown(editor.host, { ...editor.point, clientX: 160, clientY: 2439 });
  await waitFor(() => expect(editor.commands).not.toHaveLength(0));
  await editor.acknowledge(0, 'noop');
  await waitFor(() => expect(editor.commands.map(({ kind }) => kind)).toEqual(['selectPoint', 'selectTableCells']));
});

test('a press on letters that run right to left places the caret above and beside a table', async () => {
  textEngine({ hitTestRegions: () => ({ region: 'body', pos: 3 }), caretRect: () => null,
    rangeRectsOnPages: () => [{ pageIndex: 0, x: 20, y: 10, width: 100, height: 20 }] });
  const editor = await tableEditor();
  for (const at of [{ clientX: 160, clientY: 2442 }, { clientX: 128, clientY: 2445 }]) {
    fireEvent.pointerDown(editor.host, { ...editor.point, ...at });
    fireEvent.pointerUp(editor.host, { ...editor.point, ...at, buttons: 0 });
  }
  await editor.acknowledge(0, 'noop');
  await waitFor(() => expect(editor.commands.map(({ kind }) => kind)).toEqual(['selectPoint', 'selectPoint']));
});

test('a press beside a table places the caret while the page cannot say what text is there', async () => {
  const editor = await tableEditor();
  const loading = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue(null);
  restorers.push(() => loading.mockRestore());
  const beside = { ...editor.point, clientX: 120, clientY: 2450 };
  fireEvent.pointerDown(editor.host, beside);
  fireEvent.pointerUp(editor.host, { ...beside, buttons: 0 });
  await waitFor(() => expect(editor.commands.map(({ kind }) => kind)).toEqual(['selectPoint']));
});

test('a press on header text that touches a table opens the header instead of selecting a column', async () => {
  let region = 'header';
  const loaded = spyOn(display, 'loadedRustDisplayListQueryEngine').mockReturnValue({} as display.RustDisplayListQueryEngine);
  const queries = spyOn(display, 'createDisplayListQueries').mockImplementation(() => ({
    hitTestRegions: () => ({ region, pos: 3 }), caretRect: () => null, rangeRectsOnPages: () => [], dispose() {},
  }) as unknown as display.DisplayListQueries);
  restorers.push(() => loaded.mockRestore(), () => queries.mockRestore());
  const onPartPoint = mock(() => false);
  const editor = await tableEditor({ onPartPoint });
  const above = { ...editor.point, clientX: 160, clientY: 2436 };
  fireEvent.pointerMove(editor.host, { ...above, buttons: 0 });
  expect(editor.host.dataset.tableSelect).toBeUndefined();
  fireEvent.pointerDown(editor.host, above);
  fireEvent.pointerUp(editor.host, { ...above, buttons: 0 });
  expect(onPartPoint).toHaveBeenCalledTimes(1);
  await editor.acknowledge(0, 'noop');
  region = 'body';
  fireEvent.pointerDown(editor.host, above);
  await waitFor(() => expect(editor.commands.map(({ kind }) => kind)).toEqual(['selectPoint', 'selectTableCells']));
});

const settleSends = () => act(async () => { await new Promise<void>((resolve) => setTimeout(resolve, 10)); });

for (const clicks of [2, 3]) {
  test(`a drag after a ${clicks === 2 ? 'double' : 'triple'} click extends the snapped selection instead of selecting again`, async () => {
    const editor = await dragEditor();
    for (let press = 0; press < clicks; press += 1) {
      fireTimedPointer(editor.host, 'pointerdown', editor.point, (press + 1) * 100);
      if (press < clicks - 1) fireEvent.pointerUp(editor.host, { ...editor.point, buttons: 0 });
      await editor.acknowledge(press, 'noop');
    }
    fireEvent.pointerMove(editor.host, { ...editor.point, clientX: 180 });
    await waitFor(() => expect(editor.commands.at(-1)).toMatchObject({ kind: 'extendSelection', payload: { x: 60 } }));
    fireEvent.pointerUp(editor.host, { ...editor.point, clientX: 180, buttons: 0 });
    await settleSends();
    expect(editor.commands.map(({ kind, payload }) => [kind, (payload as { clickCount: number }).clickCount]))
      .toEqual([...Array.from({ length: clicks }, (_, press) => ['selectPoint', press + 1]), ['extendSelection', 1]]);
  });
}

test('a Shift press on text and its drag extend from the worker anchor with the latest point', async () => {
  const editor = await dragEditor();
  fireEvent.pointerDown(editor.host, { ...editor.point, shiftKey: true });
  await editor.acknowledge(0, 'noop');
  expect(editor.commands[0]).toMatchObject({ kind: 'selectPoint', payload: { x: 20, clickCount: 1, modifiers: { shift: true } } });
  fireEvent.pointerMove(editor.host, { ...editor.point, shiftKey: true, clientX: 140 });
  fireEvent.pointerMove(editor.host, { ...editor.point, shiftKey: true, clientX: 180 });
  fireEvent.pointerUp(editor.host, { ...editor.point, clientX: 180, buttons: 0 });
  for (let index = 1; ; index += 1) {
    await settleSends();
    if (index >= editor.commands.length) break;
    await editor.acknowledge(index, 'noop');
  }
  expect(editor.commands.length).toBeGreaterThan(1);
  expect(editor.commands.slice(1).map(({ kind }) => kind)).toEqual(editor.commands.slice(1).map(() => 'extendSelection'));
  expect(editor.commands.at(-1)!.payload).toMatchObject({ x: 60 });
});

const waitForMirror = (assertion: () => void) => waitFor(assertion);

async function unbuiltMirrorEditor(mode?: 'text' | 'off', builtParagraphs = ['Unbuilt title 16', 'Unbuilt paragraph 16']) {
  const scheduler = fakeIdleScheduler();
  restorers.push(() => scheduler.restore());
  const navigate = mock((_number: number) => {});
  const reads: number[][] = [];
  const displayPages: DisplayPage[] = Array.from({ length: 20 }, (_, pageIndex) => ({
    pageIndex, width: 200, height: 40, unbuilt: true, primitives: [],
  }));
  const built: DisplayPage = { pageIndex: 15, width: 200, height: 40, primitives: builtParagraphs.map((text, index) => ({
    kind: 'text', blockId: index + 1, text, x: 0, baselineY: 14 + index * 16, width: 180, font: '12px Arial', color: '#000',
  })) };
  const editor = await mount(false, false, false, candidate => ({
    identity, coversThroughSeq: candidate.coversThroughSeq, frameEpoch: candidate.revision, layoutRevision: candidate.revision,
    pages: displayPages.map((displayPage, pageIndex) => ({ page: { pageId: String(pageIndex + 1), pageIndex },
      bounds: { x: 0, y: pageIndex * 1200, width: 200, height: 40 }, transform: [1, 0, 0, 1, 0, 0],
      displayPage: candidate.revision > 1 && pageIndex === 15 ? built : displayPage })),
    caret: null, selectionRects: [],
  }), () => 10, { unbuiltPageMirror: mode, scrollToPage: navigate,
    readPageTexts: async (pages, stamp) => {
      reads.push(pages);
      return { ...stamp, pages: pages.map((pageIndex) => ({ pageIndex, paragraphs: [
        { text: `Unbuilt title ${pageIndex + 1}`, level: 0 },
        { text: `Deep outline ${pageIndex + 1}`, level: 8 },
        { text: `Unbuilt paragraph ${pageIndex + 1}`, inTable: true as const },
        { text: '  ' },
      ] })) };
    } });
  const fill = async () => {
    for (let slice = 0; slice < 12; slice += 1) await act(async () => { scheduler.flushIdle(); });
  };
  await fill();
  return { ...editor, scheduler, navigate, reads, fill };
}

test('unbuilt pages default to labelled regions of focusable plain paragraphs with automatic direction', async () => {
  const editor = await unbuiltMirrorEditor();
  const section = editor.getByRole('region', { name: 'Page 16' });
  expect(section.getAttribute('data-docx-unbuilt-page')).toBe('15');
  expect(section.tagName).toBe('SECTION');
  expect(section.style.top).toBe('18000px');
  expect(section.style.width).toBe('200px');
  expect(section.style.opacity).toBe('0');
  expect(section.style.pointerEvents).toBe('none');
  expect(Array.from(section.children).map((block) => block.tagName)).toEqual(['P', 'P', 'P']);
  expect(Array.from(section.children).every((block) => block.getAttribute('dir') === 'auto' &&
    block.getAttribute('tabindex') === '-1' && !block.hasAttribute('lang'))).toBe(true);
  expect(describeNode(section.querySelector('h1, h2, h3, h4, h5, h6, [role="heading"]'))).toBe('null');
  expect(section.firstElementChild?.textContent).toBe('Unbuilt title 16');
  editor.present(frame(2, 0));
  await editor.fill();
  await waitForMirror(() => expect(editor.container.querySelector('[data-docx-unbuilt-page="15"]')).toBeNull());
  await waitForMirror(() => expect(editor.container.querySelector('[data-page-index="15"] .canvas-page-mirror')?.textContent).toContain('Unbuilt title 16'));
});

test('focusing an unbuilt paragraph navigates and hands focus to its matching built paragraph', async () => {
  const editor = await unbuiltMirrorEditor('text');
  const paragraph = editor.getByText('Unbuilt paragraph 16');
  act(() => paragraph.focus());
  expect(editor.navigate).toHaveBeenCalledWith(16);
  expect(sameNode(document.activeElement, paragraph)).toBe('same');
  editor.present(frame(2, 0));
  await editor.fill();
  await waitForMirror(() => {
    const active = document.activeElement;
    expect(active?.closest('[data-page-index="15"] .canvas-page-mirror')).not.toBeNull();
    expect(active?.getAttribute('role')).toBe('paragraph');
    expect(active?.textContent).toBe('Unbuilt paragraph 16');
  });
  expect(describeNode(editor.container.querySelector('[data-docx-unbuilt-page="15"]'))).toBe('null');
  const block = document.activeElement!;
  expect(block.getAttribute('tabindex')).toBe('-1');
  expect(block.hasAttribute('aria-level')).toBe(false);
  act(() => editor.textarea.focus());
  expect(block.hasAttribute('tabindex')).toBe(false);
  expect(block.getAttribute('role')).toBe('paragraph');
  expect(editor.container.querySelector('[data-docx-pages-host]')?.hasAttribute('tabindex')).toBe(false);
  expect(editor.container.querySelector('[data-page-index="15"] .canvas-page-mirror')?.hasAttribute('tabindex')).toBe(false);
});

test('a selection inside one unbuilt section navigates once and moves the selection, not focus, to the built paragraph', async () => {
  const editor = await unbuiltMirrorEditor('text');
  act(() => editor.textarea.focus());
  const selection = document.getSelection()!;
  const select = (text: string) => {
    const range = document.createRange();
    range.selectNodeContents(editor.getByText(text));
    act(() => {
      selection.removeAllRanges();
      selection.addRange(range);
      fireEvent(document, new Event('selectionchange'));
    });
  };
  try {
    select('Unbuilt title 16');
    select('Unbuilt paragraph 16');
    act(() => fireEvent(document, new Event('selectionchange')));
    expect(editor.navigate.mock.calls).toEqual([]);
    await waitForMirror(() => expect(editor.navigate.mock.calls).toEqual([[16]]));
    expect(sameNode(document.activeElement, editor.textarea)).toBe('same');
    editor.present(frame(2, 0));
    await editor.fill();
    await waitForMirror(() => {
      const anchor = selection.anchorNode;
      const block = (anchor instanceof Element ? anchor : anchor?.parentElement)?.closest<HTMLElement>('[role="paragraph"]');
      expect(block?.closest('[data-page-index="15"] .canvas-page-mirror')).not.toBeNull();
      expect(block?.textContent).toBe('Unbuilt paragraph 16');
    });
    expect(sameNode(document.activeElement, editor.textarea)).toBe('same');
    expect(describeNode(editor.container.querySelector('[data-docx-unbuilt-page="15"]'))).toBe('null');
  } finally {
    selection.removeAllRanges();
  }
});

test('a selection spanning beyond one unbuilt section, or select-all, never navigates', async () => {
  const editor = await unbuiltMirrorEditor('text');
  act(() => editor.textarea.focus());
  const selection = document.getSelection()!;
  try {
    const range = document.createRange();
    range.setStart(editor.getByText('Unbuilt paragraph 16').firstChild!, 0);
    range.setEndAfter(editor.container.lastChild!);
    act(() => {
      selection.removeAllRanges();
      selection.addRange(range);
      fireEvent(document, new Event('selectionchange'));
    });
    act(() => {
      selection.removeAllRanges();
      selection.selectAllChildren(document.body);
      fireEvent(document, new Event('selectionchange'));
    });
    await new Promise((resolve) => globalThis.setTimeout(resolve, 120));
    expect(editor.navigate.mock.calls).toEqual([]);
    expect(sameNode(document.activeElement, editor.textarea)).toBe('same');
  } finally {
    selection.removeAllRanges();
  }
});

test('paragraph handover survives focus loss before the unbuilt section is removed', async () => {
  const editor = await unbuiltMirrorEditor('text');
  const paragraph = editor.getByText('Unbuilt paragraph 16');
  act(() => { paragraph.focus(); paragraph.blur(); });
  editor.present(frame(2, 0));
  await editor.fill();
  await waitForMirror(() => {
    const active = document.activeElement;
    expect(active?.closest('[data-page-index="15"] .canvas-page-mirror')).not.toBeNull();
    expect(active?.textContent).toBe('Unbuilt paragraph 16');
  });
});

test('a pending paragraph handover preserves focus moved back to the input', async () => {
  const editor = await unbuiltMirrorEditor('text');
  act(() => editor.getByText('Unbuilt paragraph 16').focus());
  editor.present(frame(2, 0));
  act(() => editor.textarea.focus());
  await editor.fill();
  await waitForMirror(() => expect(editor.container.querySelector('[data-page-index="15"] .canvas-page-mirror')?.textContent).toContain('Unbuilt paragraph 16'));
  expect(sameNode(document.activeElement, editor.textarea)).toBe('same');
});

test('paragraph handover prefers a text match at or after its non-blank ordinal', async () => {
  const editor = await unbuiltMirrorEditor('text', ['Unbuilt paragraph 16', 'Different paragraph', 'Unbuilt paragraph 16']);
  act(() => editor.getByText('Unbuilt paragraph 16').focus());
  editor.present(frame(2, 0));
  await editor.fill();
  await waitForMirror(() => {
    const blocks = editor.container.querySelectorAll('[data-page-index="15"] .canvas-page-mirror [role="paragraph"]');
    expect(blocks.length).toBe(3);
    expect(sameNode(document.activeElement, blocks[2]!)).toBe('same');
  });
});

test('paragraph handover falls back to the first built paragraph when nothing matches and its place is past the end', async () => {
  const editor = await unbuiltMirrorEditor('text', ['Different paragraph']);
  act(() => editor.getByText('Unbuilt paragraph 16').focus());
  editor.present(frame(2, 0));
  await editor.fill();
  await waitForMirror(() => {
    const blocks = editor.container.querySelectorAll('[data-page-index="15"] .canvas-page-mirror [role="paragraph"]');
    expect(blocks.length).toBe(1);
    expect(sameNode(document.activeElement, blocks[0]!)).toBe('same');
  });
  const block = document.activeElement!;
  expect(block.getAttribute('tabindex')).toBe('-1');
  act(() => editor.textarea.focus());
  expect(block.hasAttribute('tabindex')).toBe(false);
});

test('activating an unbuilt paragraph navigates to its page', async () => {
  const editor = await unbuiltMirrorEditor('text');
  fireEvent.click(editor.getByText('Unbuilt paragraph 16'));
  expect(editor.navigate).toHaveBeenCalledWith(16);
});

test('off preserves the page DOM without any unbuilt sections, edge sections or reads', async () => {
  const editor = await unbuiltMirrorEditor('off');
  expect(describeNode(editor.container.querySelector('[data-docx-unbuilt-page]'))).toBe('null');
  expect(describeNode(editor.container.querySelector('[data-docx-unbuilt-range]'))).toBe('null');
  expect(editor.container.textContent).not.toContain('Unbuilt title 16');
  expect(editor.reads).toEqual([]);
});

test('unbuilt section cost counts accessibility nodes per paragraph and text line and ignores blank paragraphs', () => {
  const result = buildUnbuiltMirrorSection({ pageIndex: 0, paragraphs: [
    { text: 'Title', level: 0 }, { text: 'Body', level: 8 }, { text: 'Cell', inTable: true }, { text: '  ' }, { text: 'x'.repeat(241) },
  ] }, (key) => key);
  expect(result.nodes).toBe(1 + 3 * 3 + (2 + 3));
  expect(result.value.querySelectorAll('p')).toHaveLength(4);
  expect(Array.from(result.value.children).every((block) => block.getAttribute('tabindex') === '-1')).toBe(true);
  expect(describeNode(result.value.querySelector('h1, h2, h3, h4, h5, h6, [role="heading"]'))).toBe('null');
});

test('turning the mirror off removes its sections and temporary focusability without changing built roles', async () => {
  const editor = await unbuiltMirrorEditor('text');
  act(() => editor.getByText('Unbuilt title 16').focus());
  editor.present(frame(2, 0));
  await editor.fill();
  await waitForMirror(() => {
    expect(document.activeElement?.closest('[data-page-index="15"] .canvas-page-mirror')).not.toBeNull();
    expect(document.activeElement?.textContent).toBe('Unbuilt title 16');
  });
  const block = document.activeElement!;
  expect(block.getAttribute('role')).toBe('paragraph');
  expect(block.getAttribute('tabindex')).toBe('-1');
  editor.rerender(<PeerlessPagedEditor sessionOptions={editor.sessionOptions} unbuiltPageMirror="off" />);
  expect(describeNode(editor.container.querySelector('[data-docx-unbuilt-page]'))).toBe('null');
  expect(describeNode(editor.container.querySelector('[data-docx-unbuilt-range]'))).toBe('null');
  expect(block.getAttribute('role')).toBe('paragraph');
  expect(block.hasAttribute('aria-level')).toBe(false);
  expect(block.hasAttribute('tabindex')).toBe(false);
});
