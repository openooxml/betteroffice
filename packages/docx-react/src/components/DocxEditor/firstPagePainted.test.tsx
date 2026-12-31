import { LEGACY_SYNC_API_PROP } from './peerless/contracts';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, mock, setSystemTime, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef, Suspense, useState } from 'react';
import { flushSync } from 'react-dom';
import JSZip from 'jszip';
import { parseDocx } from '@betteroffice/docx/docx';
import type { DisplayList } from '@betteroffice/docx/layout/render';
import { DEFAULT_PARAGRAPH_FLASH_COLOR, DEFAULT_PARAGRAPH_FLASH_DURATION_MS } from '@betteroffice/docx/utils';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import * as wasm from '@betteroffice/docx/yrs/wasm/index';
import * as projectionModule from '@betteroffice/docx/yrs/yrsToDocument';
import { takePreloadedResidentEngineWorker } from '@betteroffice/docx/yrs';
import { residentWorkerFactory, type InProcessResidentWorker } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import type {
  DocxEngineWorkerRequest,
  DocxEngineWorkerResponse,
} from '@betteroffice/docx/yrs/residentEngineWorkerProtocol';
import { pagedDocx } from './__fixtures__/pagedDocx';
import { resetEngineChoiceForTests, setMissingWorkerCapabilitiesForTests } from './internals/engineChoice';
import { setupWorkerEngine } from './__fixtures__/workerEngine';
import { onPresented, presentedWorkerFrame } from './internals/layoutProvenance';
import { installCompositionEventPolyfill } from './peerless/compositionEventPolyfill.testing';
import type { DocxCommandResult } from '../../commands/types';

const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');

// With a preview, a load's second session is its full one.
const real = await import('@betteroffice/docx/yrs');
const { createYrsSession } = real;
let created = 0;
let holdFullOpen: Promise<void> | null = null;
let onFullOpen: (() => void) | null = null;
mock.module('@betteroffice/docx/yrs', () => ({
  ...real,
  createYrsSession: async (options: Parameters<typeof createYrsSession>[0]) => {
    const sessionNumber = ++created;
    if (sessionNumber === 2) onFullOpen?.();
    if (sessionNumber === 2 && holdFullOpen) await holdFullOpen;
    const session = await createYrsSession(options);
    if (sessionNumber === 1 && holdFullOpen) {
      const openPreview = session.openDocxPreview;
      session.openDocxPreview = (bytes, _blocks, budget) => openPreview(bytes, 1, budget);
    }
    return session;
  },
}));
const canvasReplay = await import('./canvasReplay');
const { presentCanvasReplay } = canvasReplay;
let holdReplays: Promise<void> | null = null;
mock.module('./canvasReplay', () => ({
  ...canvasReplay,
  presentCanvasReplay: async (...args: Parameters<typeof presentCanvasReplay>) => {
    if (holdReplays) await holdReplays;
    return presentCanvasReplay(...args);
  },
}));
const { DocxEditor } = await import('../../index');
type Editor = import('../../index').DocxEditorRef;

const ROOT = resolve(import.meta.dir, '../../../../..');
const WASM = resolve(ROOT, 'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm');
const fixture = (path: string) => {
  const bytes = readFileSync(resolve(ROOT, 'crates/docx-edit/tests/fixtures', path));
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
};
const quiet = { error: console.error, warn: console.warn };
const originalWorker = globalThis.Worker;
let compileModule: ReturnType<typeof spyOn<typeof wasm, 'editWasmModule'>> | null = null;
let canvasContext: ReturnType<typeof spyOn<HTMLCanvasElement, 'getContext'>> | null = null;

async function installWorker() {
  const startWorker = await residentWorkerFactory();
  const workers: InProcessResidentWorker[] = [];
  compileModule = spyOn(wasm, 'editWasmModule');
  compileModule.mockResolvedValue(new WebAssembly.Module(
    new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00])
  ));
  setMissingWorkerCapabilitiesForTests([]);
  globalThis.Worker = class {
    constructor() {
      const worker = startWorker();
      workers.push(worker);
      return worker;
    }
  } as unknown as typeof Worker;
  return { workers };
}

async function installPeerlessWorker() {
  canvasContext = spyOn(HTMLCanvasElement.prototype, 'getContext');
  canvasContext.mockReturnValue({
    save() {}, restore() {}, setTransform() {}, clearRect() {}, drawImage() {},
  } as unknown as CanvasRenderingContext2D);
  return installWorker();
}

beforeAll(async () => {
  if (!window.document.fonts) {
    Object.defineProperty(window.document, 'fonts', {
      value: {
        addEventListener: () => {},
        removeEventListener: () => {},
        ready: Promise.resolve(),
      },
      configurable: true,
    });
  }
  await preloadEditWasm(new Uint8Array(readFileSync(WASM)));
  console.error = () => {};
  console.warn = () => {};
}, 30_000);
beforeEach(() => {
  globalThis.Worker = undefined as unknown as typeof Worker;
});
afterEach(async () => {
  try {
    cleanup();
    takePreloadedResidentEngineWorker()?.destroy();
    await act(async () => {});
  } finally {
    compileModule?.mockRestore();
    compileModule = null;
    canvasContext?.mockRestore();
    canvasContext = null;
    resetEngineChoiceForTests();
    globalThis.Worker = originalWorker;
    created = 0;
    holdFullOpen = null;
    holdReplays = null;
    onFullOpen = null;
    previewWait?.restore();
    previewWait = null;
  }
});
afterAll(async () => {
  await new Promise((done) => setTimeout(done, 100));
  console.error = quiet.error;
  console.warn = quiet.warn;
  globalThis.Worker = originalWorker;
  if (ownsDom) await GlobalRegistrator.unregister();
});

interface PreviewWait {
  /** How many the editor has started and not cancelled. */
  readonly pending: number;
  ran: boolean;
  run(): void;
  restore(): void;
}
let previewWait: PreviewWait | null = null;

/** Holds the 2 seconds the full document waits for a painted preview, until `run` ends them. */
function holdPreviewWait(): PreviewWait {
  const { setTimeout: schedule, clearTimeout: cancel } = globalThis;
  const held = new Map<unknown, () => void>();
  // No spy: `waitFor` takes a mocked `setTimeout` for fake timers.
  globalThis.setTimeout = ((run: () => void, delay?: number, ...rest: []) => {
    if (delay !== 2000 || created !== 1) return schedule(run, delay, ...rest);
    const timer = schedule(() => {}, 0);
    held.set(timer, run);
    return timer;
  }) as typeof setTimeout;
  globalThis.clearTimeout = ((timer?: Parameters<typeof clearTimeout>[0]) => {
    held.delete(timer);
    cancel(timer);
  }) as typeof clearTimeout;
  const wait: PreviewWait = {
    get pending() { return held.size; },
    ran: false,
    run() {
      wait.ran = true;
      for (const end of held.values()) end();
    },
    restore() { Object.assign(globalThis, { setTimeout: schedule, clearTimeout: cancel }); },
  };
  previewWait = wait;
  return wait;
}

test('the full document opens when its preview is not painted in time', async () => {
  let releaseReplays = () => {};
  holdReplays = new Promise((done) => (releaseReplays = done));
  let painted = 0;
  const ready = mock(() => {});
  const wait = holdPreviewWait();
  const atFullOpen: { painted: number; waited: boolean }[] = [];
  onFullOpen = () => atFullOpen.push({ painted, waited: wait.ran });
  try {
    render(
      <DocxEditor
        previewFirstPage
        experimentalWorkerOpen={false}
        documentBuffer={await pagedDocx(2)}
        onFirstPagePainted={() => (painted += 1)}
        onReady={ready}
      />
    );
    await waitFor(() => expect(wait.pending).toBe(1), { timeout: 20_000 });
    await act(async () => wait.run());
    await waitFor(() => expect(atFullOpen).toHaveLength(1), { timeout: 20_000 });
    expect(atFullOpen).toEqual([{ painted: 0, waited: true }]);
    await act(async () => releaseReplays());
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
    expect(painted).toBe(1);
    expect(created).toBe(2);
  } finally {
    wait.restore();
    releaseReplays();
  }
}, 90_000);

test('an in-thread preview paints first and onReady exposes the committed full document', async () => {
  let releaseFullOpen = () => {};
  holdFullOpen = new Promise((done) => (releaseFullOpen = done));
  let releasePreview = () => {};
  holdReplays = new Promise((done) => (releasePreview = done));
  const ref = createRef<Editor>();
  let painted = 0;
  const readNow = (api: Editor) => ({
    document: api.getDocument(),
    paragraphs: api.readParagraphs({ view: 'accepted' }).then((result) => result, (error: unknown) => error),
  });
  const ready = mock(readNow);
  const wait = holdPreviewWait();
  const atFullOpen: { painted: number; waited: boolean }[] = [];
  onFullOpen = () => atFullOpen.push({ painted, waited: wait.ran });
  let view: ReturnType<typeof render>;
  try {
    view = render(
      <DocxEditor
        ref={ref}
        previewFirstPage
        experimentalWorkerOpen={false}
        documentBuffer={await pagedDocx(2)}
        onFirstPagePainted={() => (painted += 1)}
        onReady={ready}
      />
    );
    await waitFor(() => expect(wait.pending).toBe(1), { timeout: 20_000 });
    // Time in which an editor that does not wait would open the full document.
    await act(() => new Promise<void>((done) => setTimeout(done, 300)));
    expect(atFullOpen).toEqual([]);
    await act(async () => releasePreview());
    await waitFor(() => expect(atFullOpen).toHaveLength(1), { timeout: 20_000 });
    expect(atFullOpen).toEqual([{ painted: 1, waited: false }]);
  } finally {
    wait.restore();
    releasePreview();
  }
  expect(ready).not.toHaveBeenCalled();

  let releaseReplays = () => {};
  holdReplays = new Promise((done) => (releaseReplays = done));
  let resolvePresented = () => {};
  const presented = new Promise<void>((done) => (resolvePresented = done));
  const offPresented = onPresented((list) => {
    if ((list as DisplayList).pages.length === 2) resolvePresented();
  });
  try {
    await act(async () => releaseFullOpen());
    await waitFor(() => expect(view.container.querySelector('.canvas-page[data-page-index="1"]')).not.toBeNull(), {
      timeout: 20_000,
    });
    expect(ref.current!.getDocument()).toBeNull();
    await act(async () => {
      releaseReplays();
      await presented;
      await new Promise<void>((done) => setTimeout(done, 0));
    });
  } finally {
    offPresented();
    releaseReplays();
  }
  expect(painted).toBe(1);
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
  const result = ready.mock.results[0]!.value as ReturnType<typeof readNow>;
  expect(result.document).not.toBeNull();
  expect(await result.paragraphs).toMatchObject({
    ok: true, paragraphs: [{ text: 'Page 1' }, { text: 'Page 2' }],
  });
  expect(created).toBe(2);
}, 90_000);

test('readDocument agrees across routes after text edits and carries a worker comment', async () => {
  const { workers } = await installPeerlessWorker();
  const buffer = await pagedDocx(1, 2);
  const inThreadRef = createRef<Editor>();
  const workerRef = createRef<Editor>();
  const inThreadReady = mock(() => {});
  const workerReady = mock(() => {});
  render(<DocxEditor ref={inThreadRef} documentBuffer={buffer.slice(0)} experimentalWorkerOpen={false}
    showToolbar={false} onReady={inThreadReady} />);
  const workerBuffer = buffer.slice(0);
  const workerProps = { ref: workerRef, documentBuffer: workerBuffer, showToolbar: false, onReady: workerReady };
  render(<DocxEditor {...workerProps} />);
  await waitFor(() => {
    expect(inThreadReady).toHaveBeenCalledTimes(1);
    expect(workerReady).toHaveBeenCalledTimes(1);
  }, { timeout: 20_000 });
  expect(workers.some(worker => worker.requests.includes('commandInit'))).toBe(true);

  const inThread = inThreadRef.current!;
  const worker = workerRef.current!;
  const routes = await Promise.all([inThread, worker].map(async (api) => {
    const read = await api.readParagraphs({ view: 'accepted' });
    if (!read.ok) throw new Error(read.failure.message);
    return { api, version: read.version, paraId: read.paragraphs[0]!.paraId };
  }));
  for (const text of [' First edit.', ' Second edit.']) {
    await act(async () => {
      for (const route of routes) {
        const result = await route.api.applyEdits({
          expectVersion: route.version,
          steps: [{ op: 'insertText', target: { kind: 'paragraph', story: 'body', paraId: route.paraId }, at: 'end', text }],
        });
        expect(result).toMatchObject({ ok: true, applied: true });
        expect(result.version).not.toBe(route.version);
        route.version = result.version;
      }
    });
    const [inThreadRead, workerRead] = await Promise.all([inThread.readDocument(), worker.readDocument()]);
    const legacy = inThread.getDocument();
    if (!legacy) throw new Error('Legacy getDocument did not return a model');
    expect(inThreadRead).toEqual({ version: routes[0]!.version, document: legacy });
    expect(workerRead).toEqual({ version: routes[1]!.version, document: legacy });
  }

  const comment = { search: 'Page 1', text: 'Review this paragraph', author: 'Reviewer' };
  const before = await worker.readDocument();
  expect(before.document.package.document.comments ?? []).toHaveLength(0);
  await act(async () => {
    expect(await worker.insertComment({ ...comment, paraId: routes[1]!.paraId })).toBe(1);
  });
  const workerRead = await worker.readDocument();
  expect(workerRead.document.package.document.comments).toMatchObject([{ author: 'Reviewer' }]);
  expect(JSON.stringify(workerRead.document.package.document.comments)).toContain('Review this paragraph');
}, 40_000);

test('readDocument reflects edits after loading a parsed document in the worker', async () => {
  const { workers } = await installPeerlessWorker();
  const parsed = await parseDocx(await pagedDocx(1, 2), { preloadFonts: false });
  const ref = createRef<Editor>();
  const ready = mock(() => {});
  render(<DocxEditor ref={ref} showToolbar={false} onReady={ready} />);
  await waitFor(() => expect(ref.current).not.toBeNull());
  act(() => ref.current!.loadDocument(parsed));
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
  expect(workers.some(worker => worker.requests.includes('openSource'))).toBe(true);

  const api = ref.current!;
  const read = await api.readParagraphs({ view: 'accepted' });
  if (!read.ok) throw new Error(read.failure.message);
  await act(async () => {
    const result = await api.applyEdits({ expectVersion: read.version, steps: [{
      op: 'insertText', target: { kind: 'paragraph', story: 'body', paraId: read.paragraphs[0]!.paraId }, at: 'end', text: ' Edited.',
    }] });
    expect(result).toMatchObject({ ok: true, applied: true });
  });
  const { document, version } = await api.readDocument();
  expect(version).not.toBe(read.version);
  expect(JSON.stringify(document.package.document.content)).toContain(' Edited.');
}, 40_000);

for (const source of ['bytes', 'parsed'] as const) {
  test(source === 'bytes'
    ? 'worker readDocument preserves the table-cell edit and save projection after a bytes open'
    : 'worker readDocument and save both include the table-cell edit after a parsed open', async () => {
    const { workers } = await installPeerlessWorker();
    const zip = await JSZip.loadAsync(await pagedDocx(1, 2));
    const part = 'word/document.xml';
    const xml = await zip.file(part)!.async('string');
    const table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>' +
      '<w:p w14:paraId="0000C001"><w:r><w:t>Table cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    zip.file(part, xml.replace('</w:body>', `${table}</w:body>`));
    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const edit = ' Saved cell edit.';

    const saveEdited = async (read: boolean) => {
      const workerCount = workers.length;
      const ref = createRef<Editor>();
      const ready = mock(() => {});
      const view = render(<DocxEditor ref={ref} showToolbar={false} onReady={ready}
        {...(source === 'bytes' ? { documentBuffer: buffer.slice(0) } : {})} />);
      try {
        if (source === 'parsed') {
          const parsed = await parseDocx(buffer.slice(0), { preloadFonts: false });
          await waitFor(() => expect(ref.current).not.toBeNull());
          act(() => ref.current!.loadDocument(parsed));
        }
        await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
        const api = ref.current!;
        if (!(await api.save())) throw new Error('The editor did not return the initial saved bytes');
        const story = 'body:t0:r0c0';
        const before = await api.readParagraphs({ story, view: 'accepted' });
        if (!before.ok) throw new Error(before.failure.message);
        expect(before.paragraphs[0]?.text).toBe('Table cell');
        await act(async () => {
          const result = await api.applyEdits({ expectVersion: before.version, steps: [{
            op: 'insertText', target: { kind: 'paragraph', story, paraId: before.paragraphs[0]!.paraId }, at: 'end', text: edit,
          }] });
          expect(result).toMatchObject({ ok: true, applied: true });
        });
        if (read) {
          const { document } = await api.readDocument();
          expect(JSON.stringify(document.package.document.content)).toContain(edit);
        }
        const project = source === 'bytes' ? spyOn(projectionModule, 'yrsToDocument') : undefined;
        try {
          const saved = await api.save();
          if (!saved) throw new Error('The editor did not return saved bytes');
          expect(workers.slice(workerCount).some(worker => worker.requests.includes('openSource') &&
            worker.requests.includes('commandInit') && worker.requests.filter(request => request === 'save').length === 2)).toBe(true);
          const savedZip = await JSZip.loadAsync(saved);
          expect(await savedZip.file(part)!.async('string')).toContain(edit);
          if (project) expect(project.mock.calls[0]?.[2]?.storyIds).toEqual(new Set(['body']));
          return new Uint8Array(saved);
        } finally { project?.mockRestore(); }
      } finally { view.unmount(); }
    };

    setSystemTime(new Date('2026-10-02T12:00:00Z'));
    try {
      const withoutRead = await saveEdited(false);
      expect(await saveEdited(true)).toEqual(withoutRead);
    } finally { setSystemTime(); }
  }, 60_000);
}

for (const route of ['worker', 'in-thread', 'capability fallback'] as const) {
  test(`${route} calls onReady once per source after paint with a readable ref`, async () => {
    const workers = route === 'worker' ? (await installPeerlessWorker()).workers : [];
    if (route === 'capability fallback') setMissingWorkerCapabilitiesForTests(['Worker']);
    const ref = createRef<Editor>();
    const order: string[] = [];
    const exposedRefs: boolean[] = [];
    const reads: ReturnType<Editor['readParagraphs']>[] = [];
    const ready = mock((api: Editor) => {
      const source = reads.length + 1;
      order.push(`ready ${source}`);
      exposedRefs.push(api === ref.current);
      reads.push(api.readParagraphs({ view: 'accepted' }));
      return () => { order.push(`cleanup ${source}`); };
    });
    const editor = (buffer: ArrayBuffer) => <DocxEditor ref={ref} documentBuffer={buffer}
      experimentalWorkerOpen={route === 'in-thread' ? false : undefined} showToolbar={false}
      onFirstPagePainted={() => order.push('painted')} onReady={ready} />;
    const view = render(editor(await pagedDocx(1)));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
    expect(exposedRefs).toEqual([true]);
    expect(order).toEqual(['painted', 'ready 1']);
    expect(await reads[0]).toMatchObject({ ok: true, paragraphs: [{ text: 'Page 1' }] });
    expect(workers.some((worker) => worker.requests.includes('commandInit'))).toBe(route === 'worker');

    await act(async () => ref.current!.setZoom(1.5));
    await ref.current!.whenLayoutComplete({ timeoutMs: 20_000 });
    expect(order).toEqual(['painted', 'ready 1']);
    view.rerender(editor(await pagedDocx(2)));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), { timeout: 20_000 });
    expect(exposedRefs).toEqual([true, true]);
    expect(order).toEqual(['painted', 'ready 1', 'cleanup 1', 'painted', 'ready 2']);
    expect(await reads[1]).toMatchObject({ ok: true, paragraphs: [{ text: 'Page 1' }, { text: 'Page 2' }] });
    view.unmount();
    await waitFor(() => expect(order).toEqual(['painted', 'ready 1', 'cleanup 1', 'painted', 'ready 2', 'cleanup 2']));
  }, 60_000);

  test(`${route} toggles rendered table gridlines through the command and prop`, async () => {
    if (route === 'worker') await installPeerlessWorker();
    if (route === 'capability fallback') setMissingWorkerCapabilitiesForTests(['Worker']);
    const zip = await JSZip.loadAsync(await pagedDocx(route === 'worker' ? 2 : 1));
    const xml = await zip.file('word/document.xml')!.async('string');
    const borders = ['top', 'left', 'bottom', 'right'].map((side) => `<w:${side} w:val="nil"/>`).join('');
    zip.file('word/document.xml', xml.replace('</w:body>',
      `<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>` +
      '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>' +
      '<w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:body>'));
    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const ref = createRef<Editor>();
    const editor = (showTableGridlines: boolean) => <DocxEditor ref={ref} documentBuffer={buffer}
      experimentalWorkerOpen={route === 'in-thread' ? false : undefined} showToolbar={false} readOnly
      showTableGridlines={showTableGridlines} />;
    const view = render(editor(true));
    const gridlines = () => view.container.querySelector('[data-table-gridlines] line');
    const state = () => ref.current?.commands.getState('tableGridlines');
    await waitFor(() => expect(state()?.enabled).toBe(true), { timeout: 20_000 });
    expect(state()?.active).toBe(true);
    await waitFor(() => expect(gridlines()).not.toBeNull(), { timeout: 20_000 });
    if (route === 'worker') expect(gridlines()?.closest('[data-page-index]')?.getAttribute('data-page-index')).toBe('1');

    await act(async () => {
      expect(await ref.current!.commands.execute('tableGridlines', null)).toMatchObject({ ok: true, status: 'executed' });
    });
    expect(state()?.active).toBe(false);
    await waitFor(() => expect(gridlines()).toBeNull(), { timeout: 20_000 });

    await act(async () => {
      expect(await ref.current!.commands.execute('tableGridlines', null)).toMatchObject({ ok: true, status: 'executed' });
    });
    expect(state()?.active).toBe(true);
    await waitFor(() => expect(gridlines()).not.toBeNull(), { timeout: 20_000 });
    view.rerender(editor(false));
    await waitFor(() => expect(state()?.active).toBe(false));
    await waitFor(() => expect(gridlines()).toBeNull(), { timeout: 20_000 });
  }, 90_000);
}

test('worker ref blur removes focus from the document input inside a shadow root', async () => {
  const { workers } = await installPeerlessWorker();
  const documentBuffer = await pagedDocx(1);
  const ref = createRef<Editor>();
  const ready = mock(() => {});
  const host = document.createElement('div');
  const shadow = host.attachShadow({ mode: 'open' });
  const container = document.createElement('div');
  shadow.append(container);
  document.body.append(host);
  try {
    const view = render(<DocxEditor ref={ref} documentBuffer={documentBuffer} showToolbar={false} onReady={ready} />,
      { container });
    try {
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
      expect(workers.some(worker => worker.requests.includes('commandInit'))).toBe(true);
      const input = view.getByRole('textbox', { name: 'Document input' });
      await act(async () => { input.focus(); });
      expect(shadow.activeElement).toBe(input);
      expect(document.activeElement).toBe(host);

      await act(async () => { ref.current!.blur(); });
      expect(shadow.activeElement).toBeNull();
    } finally { view.unmount(); }
  } finally { host.remove(); }
}, 30_000);

const findQuery = (view: ReturnType<typeof render>) =>
  view.getByRole('textbox', { name: 'Find text' }) as HTMLInputElement;

const selectAll = (api: Editor) => act(async () => {
  expect(await api.commands.execute('selectAll', null)).toEqual({ ok: true, status: 'executed' });
  await api.flushPendingInput();
});

function holdSelectionRead(worker: InProcessResidentWorker) {
  let markRead!: () => void;
  let sendRead: (() => void) | undefined;
  const started = new Promise<void>(resolve => { markRead = resolve; });
  const send = worker.postMessage.bind(worker);
  const post = spyOn(worker, 'postMessage').mockImplementation((request, transfer) => {
    if (!sendRead && request.type === 'documentRead' && request.read.kind === 'rawSelectionInfo') {
      sendRead = () => send(request, transfer);
      markRead();
    } else send(request, transfer);
  });
  return { started, release() { post.mockRestore(); sendRead?.(); sendRead = undefined; } };
}

async function findSelectionDocx() {
  const zip = await JSZip.loadAsync(await pagedDocx(1, 1, { pageTotal: true }));
  const name = 'word/document.xml';
  const xml = await zip.file(name)!.async('string');
  const picture = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="Pixel"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="pixel.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  zip.file(name, xml.replace('</w:p>', '<w:r><w:br/></w:r>' + picture +
    '<w:del w:id="1" w:author="Reviewer" w:date="2026-09-30T00:00:00Z"><w:r><w:delText xml:space="preserve"> deleted</w:delText></w:r></w:del>' +
    '<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>'));
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="picture" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pixel.png"/></Relationships>');
  const contentTypes = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', contentTypes.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'));
  zip.file('word/media/pixel.png', 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', { base64: true });
  return zip.generateAsync({ type: 'arraybuffer' });
}

async function navigationDocx() {
  const zip = await JSZip.loadAsync(await pagedDocx(3, 2, { headerFooter: true }));
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const run = (text: string) => `<w:r><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/></w:rPr><w:t>${text}</w:t></w:r>`;
  const paragraph = (id: string, text: string) => `<w:p w14:paraId="${id}">${run(text)}</w:p>`;
  const cell = (id: string, text: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${paragraph(id, text)}</w:tc>`;
  const table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>' +
    cell('7F000003', 'Table cell') + cell('00000001', 'Duplicate table ID') + '</w:tr></w:tbl>';
  const control = `<w:sdt><w:sdtPr><w:id w:val="42"/></w:sdtPr><w:sdtContent>${paragraph('7F000004', 'Block control')}</w:sdtContent></w:sdt>`;
  const textBox = '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="box" style="width:100pt;height:40pt">' +
    `<v:textbox><w:txbxContent>${paragraph('7F000007', 'Text box interior')}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  const documentPart = 'word/document.xml';
  const xml = await zip.file(documentPart)!.async('string');
  zip.file(documentPart, xml
    .replace(/(<w:p w14:paraId="00000003">.*?)(<w:r>.*?<\/w:r>)(<\/w:p>)/,
      '$1<w:commentRangeStart w:id="1"/>$2<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>' +
      `<w:r><w:footnoteReference w:id="1"/></w:r>${textBox}$3`)
    .replace(/(<w:p w14:paraId="00000004">.*?<\/w:p>)/, `$1${table}`)
    .replace('<w:sectPr>', `${control}<w:sectPr>`)
    .replace('</w:sectPr>', '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'));
  zip.file('word/footnotes.xml', `<w:footnotes xmlns:w="${w}" xmlns:w14="${w14}">` +
    `<w:footnote w:id="1"><w:p w14:paraId="7F000005"><w:r><w:footnoteRef/></w:r>${run('Page two note')}</w:p></w:footnote></w:footnotes>`);
  zip.file('word/comments.xml', `<w:comments xmlns:w="${w}" xmlns:w14="${w14}">` +
    `<w:comment w:id="1" w:author="Reviewer">${paragraph('7F000006', 'Comment body')}</w:comment></w:comments>`);
  const contentTypes = await zip.file('[Content_Types].xml')!.async('string');
  const relations = 'word/_rels/document.xml.rels';
  const relationships = await zip.file(relations)!.async('string');
  const parts = ['footnotes', 'comments'];
  zip.file('[Content_Types].xml', contentTypes.replace('</Types>', parts.map(part =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${part}+xml"/>`
  ).join('') + '</Types>'));
  zip.file(relations, relationships.replace('</Relationships>', parts.map(part =>
    `<Relationship Id="rId-${part}" Type="${r}/${part}" Target="${part}.xml"/>`
  ).join('') + '</Relationships>'));
  zip.forEach((_, entry) => { entry.date = new Date('2026-09-30T00:00:00Z'); });
  return zip.generateAsync({ type: 'arraybuffer' });
}

for (const route of ['worker', 'in-thread'] as const) {
  const mountCommands = async (onSaveRequest?: () => boolean, buffer?: ArrayBuffer) => {
    const workers = route === 'worker' ? (await installPeerlessWorker()).workers : [];
    const ref = createRef<Editor>();
    const ready = mock(() => {});
    const editor = (input: ArrayBuffer) => <DocxEditor ref={ref} documentBuffer={input}
      experimentalWorkerOpen={route === 'in-thread' ? false : undefined} showToolbar={false}
      onReady={ready} onSaveRequest={onSaveRequest} downloadOnSave={false} />;
    const view = render(editor(buffer ?? await pagedDocx(1)));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
    const worker = workers.find((worker) => worker.requests.includes('commandInit'));
    expect(!!worker).toBe(route === 'worker');
    return { api: ref.current!, view, worker, editor, ready };
  };

  test(`${route} clearSelection keeps the caret at the focus without changing text or keyboard focus`, async () => {
    const { api, view } = await mountCommands();
    await selectAll(api);
    expect(await api.readSelectionInfo()).toMatchObject({ selectedText: 'Page 1' });
    const before = await api.readParagraphs({ view: 'accepted' });
    const button = view.container.appendChild(document.createElement('button'));
    button.focus();
    await act(async () => { await api.clearSelection(); });
    expect(document.activeElement).toBe(button);
    expect(await api.readSelectionInfo()).toMatchObject({ selectedText: '', before: 'Page 1', after: '' });
    expect(await api.readParagraphs({ view: 'accepted' })).toEqual(before);
  }, 30_000);

  test(`${route} clearSelection leaves one table cell where several were selected`, async () => {
    const { api } = await mountCommands();
    await act(async () => { expect(await api.commands.execute('insertTable', { rows: 2, columns: 2 })).toMatchObject({ ok: true }); });
    await act(async () => { expect(await api.commands.execute('tableAction', 'selectTable')).toMatchObject({ ok: true }); });
    await act(async () => { await api.clearSelection(); });
    expect(await api.commands.execute('tableAction', 'mergeCells')).toMatchObject({
      ok: false, failure: { code: 'multiple-cells-required' } });
  }, 30_000);

  test(`${route} save reports requested when the host suppresses saving`, async () => {
    const onSaveRequest = mock(() => false);
    const { api } = await mountCommands(onSaveRequest);
    await act(async () => {
      expect(await api.commands.execute('save', null)).toEqual({ ok: true, status: 'requested' });
    });
    expect(onSaveRequest).toHaveBeenCalledTimes(1);
  }, 30_000);

  test(`${route} open reports opened`, async () => {
    const { api } = await mountCommands();
    await act(async () => {
      expect(await api.commands.execute('open', null)).toEqual({ ok: true, status: 'opened' });
    });
  }, 30_000);

  for (const command of ['find', 'replace'] as const) {
    test(`${route} ${command} seeds the query only when text is selected`, async () => {
      const { api, view } = await mountCommands();
      const open = () => act(async () => {
        expect(await api.commands.execute(command, null)).toEqual({ ok: true, status: 'opened' });
      });
      await open();
      expect(findQuery(view).value).toBe('');
      fireEvent.click(view.getByRole('button', { name: 'Close dialog' }));

      await selectAll(api);
      await open();
      expect(findQuery(view).value).toBe('Page 1');
    }, 30_000);
  }

  test(`${route} find pre-fill with an inline atom in the selection`, async () => {
    const { api, view } = await mountCommands(undefined, await findSelectionDocx());
    await selectAll(api);
    await act(async () => {
      expect(await api.commands.execute('find', null)).toEqual({ ok: true, status: 'opened' });
    });
    expect(findQuery(view).value).toBe(route === 'worker' ? '' : 'Page 1 deleted tail');
  }, 30_000);

  if (route === 'worker') {
    const bold = '<w:b/><w:bCs/>';
    const strong = '<w:rStyle w:val="Strong"/>';
    const bothOff = '<w:b w:val="0"/><w:bCs w:val="0"/>';

    async function saveHebrew(paragraph: string, mark: string) {
      const zip = await JSZip.loadAsync(await pagedDocx(1));
      const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const types = await zip.file('[Content_Types].xml')!.async('string');
      zip.file('[Content_Types].xml', types.replace('</Types>',
        '<Override PartName="/word/styles.xml" ContentType="application/' +
        'vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'));
      zip.file('word/_rels/document.xml.rels',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rIdStyles" Type="${r}/styles" Target="styles.xml"/></Relationships>`);
      zip.file('word/styles.xml', `<w:styles xmlns:w="${w}">` +
        '<w:style w:type="paragraph" w:styleId="Answer">' +
        `<w:name w:val="Answer"/><w:rPr>${paragraph}</w:rPr></w:style>` +
        '<w:style w:type="character" w:styleId="Strong">' +
        `<w:rPr>${bold}</w:rPr></w:style></w:styles>`);
      const properties = mark ? `<w:rPr>${mark}</w:rPr>` : '';
      zip.file('word/document.xml', `<w:document xmlns:w="${w}" ` +
        'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">' +
        '<w:body><w:p w14:paraId="1A000070"><w:pPr><w:pStyle w:val="Answer"/>' +
        `${properties}</w:pPr></w:p><w:sectPr/></w:body></w:document>`);

      const buffer = await zip.generateAsync({ type: 'arraybuffer' });
      const { api, view } = await mountCommands(undefined, buffer);
      const input = view.getByRole('textbox', { name: 'Document input' });
      await act(async () => { api.focus(); });
      const initiallyBold = api.commands.getState('bold').active === true;
      for (const active of initiallyBold ? [false] : [true, false]) {
        await act(async () => {
          fireEvent.keyDown(input, { key: 'b', ctrlKey: true });
          fireEvent.keyUp(input, { key: 'b' });
          await api.flushPendingInput();
        });
        expect(api.commands.getState('bold').active).toBe(active);
      }
      await act(async () => {
        fireEvent.input(input, { inputType: 'insertText', target: { value: 'שלום' } });
        await api.flushPendingInput();
      });
      const saved = await api.save();
      if (!saved) throw new Error('The editor did not return saved bytes');
      const savedZip = await JSZip.loadAsync(saved);
      return savedZip.file('word/document.xml')!.async('string');
    }

    for (const [label, paragraph, mark, expected] of [
      ['no mark formatting', bold, '', bothOff],
      ['a bold mark', bold, '<w:b/>', bothOff],
      ['a complex-script bold mark', bold, '<w:bCs/>', bothOff],
      ['both bold flags on the mark', bold, bold, bothOff],
      ['the Strong character style alone', '', strong, strong + bothOff],
    ] as const) {
      test(`worker saves Hebrew without bold with ${label}`, async () => {
        const xml = await saveHebrew(paragraph, mark);
        expect(xml).toContain(`<w:r><w:rPr>${expected}</w:rPr><w:t>שלום</w:t></w:r>`);
      }, 30_000);
    }

    test('worker ref blur commits the active composition exactly once', async () => {
      const { api, view, worker } = await mountCommands();
      const input = view.getByRole('textbox', { name: 'Document input' });
      const text = '日本語';
      await selectAll(api);
      await act(async () => { api.focus(); });
      expect(document.activeElement).toBe(input);

      const post = spyOn(worker!, 'postMessage');
      const compositionEdits = () => post.mock.calls.filter(([request]) =>
        request.type === 'edit' && request.command.kind === 'replaceSelection');
      const restoreCompositionEvent = installCompositionEventPolyfill();
      try {
        fireEvent.compositionStart(input);
        fireEvent.input(input, { inputType: 'insertCompositionText', isComposing: true, target: { value: text } });
        expect(compositionEdits()).toHaveLength(0);

        await act(async () => {
          api.blur();
          expect(document.activeElement).not.toBe(input);
          await api.flushPendingInput();
        });
        expect(compositionEdits()).toHaveLength(1);
        expect(await api.readParagraphs({ view: 'accepted' })).toMatchObject({ ok: true, paragraphs: [{ text }] });

        fireEvent.compositionEnd(input, { data: text });
        await act(async () => { api.blur(); await api.flushPendingInput(); });
        expect(compositionEdits()).toHaveLength(1);
        expect(await api.readParagraphs({ view: 'accepted' })).toMatchObject({ ok: true, paragraphs: [{ text }] });
      } finally {
        restoreCompositionEvent();
        post.mockRestore();
      }
    }, 30_000);

    const openFind = (api: Editor) => act(async () => {
      expect(await api.commands.execute('find', null)).toEqual({ ok: true, status: 'opened' });
    });

    const collapseSelection = (api: Editor, view: ReturnType<typeof render>) => act(async () => {
      const input = view.getByRole('textbox', { name: 'Document input' });
      fireEvent.keyDown(input, { key: 'ArrowLeft', code: 'ArrowLeft' });
      fireEvent.keyUp(input, { key: 'ArrowLeft', code: 'ArrowLeft' });
      await api.flushPendingInput();
      expect(await api.readSelectionInfo()).toMatchObject({ selectedText: '' });
    });

    test('worker find reads the non-collapsed selection once and only on command', async () => {
      const { api, view, worker } = await mountCommands();
      const post = spyOn(worker!, 'postMessage');
      const reads = () => post.mock.calls.filter(([request]) => request.type === 'documentRead' && request.read.kind === 'rawSelectionInfo');
      try {
        await act(async () => {
          expect(await api.commands.execute('find', null)).toEqual({ ok: true, status: 'opened' });
        });
        expect(reads()).toHaveLength(0);
        fireEvent.click(view.getByRole('button', { name: 'Close dialog' }));

        await selectAll(api);
        expect(reads()).toHaveLength(0);
        await act(async () => {
          expect(await api.commands.execute('find', null)).toEqual({ ok: true, status: 'opened' });
        });
        expect(reads()).toHaveLength(1);
        expect(findQuery(view).value).toBe('Page 1');
      } finally { post.mockRestore(); }
    }, 30_000);

    test('worker replace awaits its own selection read before opening', async () => {
      const { api, view, worker } = await mountCommands();
      await selectAll(api);
      const read = holdSelectionRead(worker!);
      try {
        let command!: Promise<DocxCommandResult>;
        await act(async () => {
          command = api.commands.execute('replace', null);
          expect(await Promise.race([read.started.then(() => 'reading'), command.then(() => 'opened')])).toBe('reading');
        });
        expect(view.queryByRole('textbox', { name: 'Find text' })).toBeNull();
        await act(async () => {
          read.release();
          expect(await command).toEqual({ ok: true, status: 'opened' });
        });
        expect(findQuery(view).value).toBe('Page 1');
      } finally { read.release(); }
    }, 30_000);

    test('worker find ignores a selection read that resolves after a later replace', async () => {
      const { api, view, worker } = await mountCommands();
      await selectAll(api);
      const read = holdSelectionRead(worker!);
      try {
        let command!: Promise<DocxCommandResult>;
        await act(async () => {
          command = api.commands.execute('find', null);
          expect(await Promise.race([read.started.then(() => 'reading'), command.then(() => 'opened')])).toBe('reading');
        });
        expect(view.queryByRole('textbox', { name: 'Find text' })).toBeNull();

        await collapseSelection(api, view);
        await act(async () => {
          expect(await api.commands.execute('replace', null)).toEqual({ ok: true, status: 'opened' });
        });
        expect(view.queryByRole('textbox', { name: 'Replace text' })).not.toBeNull();
        expect(findQuery(view).value).toBe('');

        await act(async () => {
          read.release();
          expect(await command).toEqual({ ok: true, status: 'opened' });
        });
        expect(view.queryByRole('textbox', { name: 'Replace text' })).not.toBeNull();
        expect(findQuery(view).value).toBe('');
      } finally { read.release(); }
    }, 30_000);

    test('worker find ignores a selection read that resolves after the dialog is closed', async () => {
      const { api, view, worker } = await mountCommands();
      await openFind(api);
      await selectAll(api);
      const read = holdSelectionRead(worker!);
      try {
        let command!: Promise<DocxCommandResult>;
        await act(async () => {
          command = api.commands.execute('find', null);
          expect(await Promise.race([read.started.then(() => 'reading'), command.then(() => 'opened')])).toBe('reading');
        });
        fireEvent.click(view.getByRole('button', { name: 'Close dialog' }));
        expect(view.queryByRole('textbox', { name: 'Find text' })).toBeNull();

        await act(async () => {
          read.release();
          expect(await command).toEqual({ ok: true, status: 'opened' });
        });
        expect(view.queryByRole('textbox', { name: 'Find text' })).toBeNull();
      } finally { read.release(); }
    }, 30_000);

    test('worker find does not open on a replacement document after its selection read', async () => {
      const { api, view, worker, editor, ready } = await mountCommands();
      const replacement = await pagedDocx(2);
      await selectAll(api);
      const read = holdSelectionRead(worker!);
      try {
        let command!: Promise<DocxCommandResult>;
        await act(async () => {
          command = api.commands.execute('find', null);
          expect(await Promise.race([read.started.then(() => 'reading'), command.then(() => 'opened')])).toBe('reading');
        });
        view.rerender(editor(replacement));
        await act(async () => {
          read.release();
          expect(await command).toEqual({ ok: true, status: 'opened' });
        });
        await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), { timeout: 20_000 });
        expect(view.queryByRole('textbox', { name: 'Find text' })).toBeNull();
      } finally { read.release(); }
    }, 30_000);

    test('worker find keeps the last selection query when reopened with a collapsed caret', async () => {
      const { api, view } = await mountCommands();
      await selectAll(api);
      await openFind(api);
      expect(findQuery(view).value).toBe('Page 1');
      fireEvent.change(findQuery(view), { target: { value: 'Typed query' } });
      expect(findQuery(view).value).toBe('Typed query');
      fireEvent.click(view.getByRole('button', { name: 'Close dialog' }));

      await collapseSelection(api, view);
      await openFind(api);
      expect(findQuery(view).value).toBe('Page 1');
    }, 30_000);

    test('worker find forgets the last query on a new document', async () => {
      const { api, view, editor, ready } = await mountCommands();
      const replacement = await pagedDocx(2);
      await selectAll(api);
      await openFind(api);
      expect(findQuery(view).value).toBe('Page 1');
      fireEvent.click(view.getByRole('button', { name: 'Close dialog' }));

      view.rerender(editor(replacement));
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), { timeout: 20_000 });
      expect(await api.readSelectionInfo()).toMatchObject({ selectedText: '' });
      await openFind(api);
      expect(findQuery(view).value).toBe('');
    }, 30_000);
  }

  const mountNavigationStories = async () => {
    const mounted = await mountCommands(undefined, await navigationDocx());
    expect(await mounted.api.whenLayoutComplete({ timeoutMs: 20_000 })).toBe(3);
    const scroller = mounted.view.container.querySelector<HTMLElement>('.docx-editor__scroll-container')!;
    Object.defineProperties(scroller, {
      clientHeight: { value: 200 },
      scrollTo: { value: ({ top }: ScrollToOptions) => { if (top !== undefined) scroller.scrollTop = Math.max(0, top); } },
    });
    const bounds = spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function (this: HTMLElement) {
      if (this === scroller) return new DOMRect(0, 0, 900, 200);
      const page = this.closest<HTMLElement>('.canvas-page');
      if (page) {
        const height = Number.parseFloat(page.style.height) || 1056;
        const top = page.style.top ? Number.parseFloat(page.style.top) : 24 + Number(page.dataset.pageIndex) * (height + 16);
        return new DOMRect(0, top - scroller.scrollTop, Number.parseFloat(page.style.width) || 816, height);
      }
      return new DOMRect(0, -scroller.scrollTop, 900, 3300);
    });
    return { ...mounted, scroller, restoreBounds: () => bounds.mockRestore() };
  };

  for (const [label, paraId, page, paragraphText] of [
    ['table cell', '7F000003', 2, 'Table cell'],
    ['block content control', '7F000004', 3, 'Block control'],
    ['body paragraph retaining its ID after import deduplication', '00000001', 1, 'Page 1 paragraph 1: Original text.'],
  ] as const) {
    test(`${route} paragraph navigation selects the start of the ${label}`, async () => {
      const { api, scroller, restoreBounds } = await mountNavigationStories();
      try {
        scroller.scrollTop = page === 1 ? 1200 : 0;
        await act(async () => { expect(await api.scrollToParagraph(paraId)).toBe(true); });
        await waitFor(() => expect(api.getCurrentPage()).toBe(page));
        expect(await api.readSelectionInfo()).toMatchObject({ paraId, paragraphText, before: '', selectedText: '' });
      } finally { restoreBounds(); }
    }, 60_000);
  }

  test(`${route} paragraph navigation ignores comment bodies, text box interiors and unknown IDs`, async () => {
    const { api, scroller, restoreBounds } = await mountNavigationStories();
    try {
      const selection = await api.readSelectionInfo();
      const scrollTop = scroller.scrollTop;
      for (const paraId of ['7F000006', '7F000007', 'FFFFFFFF']) {
        await act(async () => { expect(await api.scrollToParagraph(paraId)).toBe(false); });
      }
      expect(scroller.scrollTop).toBe(scrollTop);
      expect(await api.readSelectionInfo()).toEqual(selection);
    } finally { restoreBounds(); }
  }, 60_000);

  if (route === 'worker') {
    test('worker paragraph navigation ignores headers, footers and footnotes without changing selection or scroll', async () => {
      const { api, scroller, restoreBounds } = await mountNavigationStories();
      try {
        await act(async () => { expect(await api.scrollToParagraph('00000005')).toBe(true); });
        const selection = await api.readSelectionInfo();
        expect(selection).toMatchObject({ paraId: '00000005' });
        scroller.scrollTop = 2300;
        for (const paraId of ['7F000001', '7F000002', '7F000005']) {
          await act(async () => { expect(await api.scrollToParagraph(paraId)).toBe(false); });
          expect(scroller.scrollTop).toBe(2300);
          expect(await api.readSelectionInfo()).toEqual(selection);
        }
      } finally { restoreBounds(); }
    }, 60_000);

    test('worker paragraph navigation finds a table cell after splitting a paragraph and saving', async () => {
      const { api, view, restoreBounds } = await mountNavigationStories();
      try {
        const bodyParagraphs = async () => (await api.getParagraphIdentities()).paragraphs.filter(({ session }) => session?.story === 'body');
        const count = (await bodyParagraphs()).length;
        await act(async () => {
          expect(await api.scrollToParagraph('00000002')).toBe(true);
          const input = view.getByRole('textbox', { name: 'Document input' });
          fireEvent.keyDown(input, { key: 'ArrowRight', code: 'ArrowRight' });
          fireEvent.keyUp(input, { key: 'ArrowRight', code: 'ArrowRight' });
          expect(await api.commands.execute('insertPageBreak', null)).toEqual({ ok: true, status: 'executed' });
          expect(await api.save()).toBeInstanceOf(ArrayBuffer);
          expect(await api.scrollToParagraph('7F000003')).toBe(true);
        });
        expect(await bodyParagraphs()).toHaveLength(count + 1);
        expect(await api.readSelectionInfo()).toMatchObject({ paraId: '7F000003', paragraphText: 'Table cell', before: '' });
      } finally { restoreBounds(); }
    }, 60_000);

    test('worker paragraph navigation flashes a visible table cell fragment', async () => {
      const { api, view, scroller, restoreBounds } = await mountNavigationStories();
      try {
        await act(async () => {
          expect(await api.scrollToParagraph('7F000003', { highlight: { color: 'red' } })).toBe(true);
        });
        const fragments = view.container.querySelectorAll<HTMLElement>('.docx-canvas-paragraph-flash');
        const visible = Array.from(fragments).find(({ style }) => {
          const top = Number.parseFloat(style.top) - scroller.scrollTop;
          const height = Number.parseFloat(style.height);
          return Number.parseFloat(style.width) > 0 && height > 0 && top < scroller.clientHeight && top + height > 0;
        });
        expect(visible?.style.getPropertyValue('--docx-paragraph-flash-color')).toBe('red');
      } finally { restoreBounds(); }
    }, 60_000);
  }

  test(`${route} paragraph navigation flashes with the requested color and duration`, async () => {
    if (route === 'worker') await installPeerlessWorker();
    const ref = createRef<Editor>();
    const ready = mock(() => {});
    const changed = mock(() => {});
    const editor = (buffer: ArrayBuffer) => <DocxEditor ref={ref} documentBuffer={buffer}
      experimentalWorkerOpen={route === 'in-thread' ? false : undefined} showToolbar={false}
      onReady={ready} onDocumentChange={changed} />;
    const initial = await pagedDocx(1, 2);
    const replacement = await pagedDocx(2, 2);
    const view = render(editor(initial));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
    changed.mockClear();
    expect(await ref.current!.readParagraphs({ view: 'accepted' })).toMatchObject({
      ok: true, paragraphs: [{ paraId: '00000001' }, { paraId: '00000002' }],
    });

    const durationMs = 1_000;
    const color = 'rgb(12, 34, 56)';
    const overlays = () => view.container.querySelectorAll<HTMLElement>('[data-testid="canvas-paragraph-flash"]');
    const fragment = () => overlays()[0]?.querySelector<HTMLElement>('.docx-canvas-paragraph-flash');
    const scroll = (paraId: string, options?: Parameters<Editor['scrollToParagraph']>[1]) => act(async () => {
      expect(await ref.current!.scrollToParagraph(paraId, options)).toBe(true);
    });

    await scroll('00000002');
    expect(overlays()).toHaveLength(0);

    await scroll('00000001', { highlight: { color, durationMs } });
    expect(overlays()).toHaveLength(1);
    expect(fragment()?.style.getPropertyValue('--docx-paragraph-flash-color')).toBe(color);
    expect(fragment()?.style.getPropertyValue('--docx-paragraph-flash-duration')).toBe(`${durationMs}ms`);
    expect(overlays()[0]!.style.pointerEvents).toBe('none');
    await waitFor(() => expect(overlays()).toHaveLength(0), { timeout: 20_000 });

    await scroll('00000002', { highlight: {} });
    expect(overlays()).toHaveLength(1);
    expect(fragment()?.style.getPropertyValue('--docx-paragraph-flash-color')).toBe(DEFAULT_PARAGRAPH_FLASH_COLOR);
    expect(fragment()?.style.getPropertyValue('--docx-paragraph-flash-duration')).toBe(`${DEFAULT_PARAGRAPH_FLASH_DURATION_MS}ms`);
    expect(changed).not.toHaveBeenCalled();
    if (route === 'worker') {
      await scroll('00000001', { highlight: { color } });
      await scroll('00000002', { highlight: { color: 'red' } });
      expect(overlays()).toHaveLength(1);
      expect(fragment()?.style.getPropertyValue('--docx-paragraph-flash-color')).toBe('red');
      expect(changed).not.toHaveBeenCalled();

      view.rerender(editor(replacement));
      expect(overlays()).toHaveLength(0);
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), { timeout: 20_000 });
      changed.mockClear();
      await scroll('00000002', { highlight: { color } });
      expect(overlays()).toHaveLength(1);
      view.unmount();
      expect(overlays()).toHaveLength(0);
      expect(changed).not.toHaveBeenCalled();
    }
  }, 60_000);
}

test('in-thread onReady cleanup runs when the callback unmounts the editor', async () => {
  const closed = mock(() => {});
  const view = render(<DocxEditor experimentalWorkerOpen={false} documentBuffer={await pagedDocx(1)}
    onReady={() => { view.unmount(); return closed; }} />);
  await waitFor(() => expect(closed).toHaveBeenCalledTimes(1), { timeout: 20_000 });
}, 30_000);

for (const when of ['after onReady', 'inside onReady'] as const) test(`in-thread onReady cleanup waits while Suspense hides the editor ${when}`, async () => {
  const file = await pagedDocx(1);
  const closed = mock(() => {});
  let resume = () => {};
  const loading = new Promise<void>((resolve) => { resume = resolve; });
  let loaded = false;
  let openPanel = () => {};
  const ready = mock((_api: Editor) => {
    if (when === 'inside onReady') flushSync(() => openPanel());
    return closed;
  });
  function Panel() { if (!loaded) throw loading; return null; }
  function Page() {
    const [panel, setPanel] = useState(false);
    openPanel = () => setPanel(true);
    return <Suspense fallback={<span>Loading panel</span>}>
      <DocxEditor experimentalWorkerOpen={false} documentBuffer={file} onReady={ready} />{panel && <Panel />}
    </Suspense>;
  }
  const view = render(<Page />);
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
  if (when === 'after onReady') act(() => openPanel());
  expect(view.getByText('Loading panel')).toBeTruthy();
  await act(async () => { loaded = true; resume(); await loading; });
  expect(view.queryByText('Loading panel')).toBeNull();
  expect(ready).toHaveBeenCalledTimes(1);
  expect(closed).not.toHaveBeenCalled();
  view.unmount();
  expect(closed).toHaveBeenCalledTimes(1);
}, 30_000);

test('in-thread onReady skips sources replaced or unmounted at first paint', async () => {
  const first = await pagedDocx(1);
  const replacement = await pagedDocx(2);
  const ref = createRef<Editor>();
  const ready = mock((_api: Editor) => {});
  let replaced = false;
  const view = render(<DocxEditor ref={ref} experimentalWorkerOpen={false} documentBuffer={first}
    onFirstPagePainted={() => {
      if (replaced) return;
      replaced = true;
      void ref.current!.loadDocumentBuffer(replacement);
    }} onReady={ready} />);
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
  expect(await ready.mock.calls[0]![0].readParagraphs({ view: 'accepted' })).toMatchObject({
    ok: true, paragraphs: [{ text: 'Page 1' }, { text: 'Page 2' }],
  });
  view.unmount();

  const skipped = mock((_api: Editor) => {});
  let painted = false;
  const closing = render(<DocxEditor experimentalWorkerOpen={false} documentBuffer={first}
    onFirstPagePainted={() => { painted = true; closing.unmount(); }} onReady={skipped} />);
  await waitFor(() => expect(painted).toBe(true), { timeout: 20_000 });
  await act(async () => { await new Promise<void>((done) => setTimeout(done, 0)); });
  expect(skipped).not.toHaveBeenCalled();
}, 60_000);

test('a document reports its first page painted once its canvas presents, not at layout', async () => {
  let releaseReplays = () => {};
  holdReplays = new Promise((done) => (releaseReplays = done));
  let painted = 0;
  const view = render(
    <DocxEditor
      experimentalWorkerOpen={false}
      documentBuffer={fixture('page-fragments/pages.docx')}
      onFirstPagePainted={() => (painted += 1)}
    />
  );
  await waitFor(() => expect(view.container.querySelector('.canvas-page')).not.toBeNull(), {
    timeout: 20_000,
  });
  await act(async () => {
    await new Promise((done) => setTimeout(done, 200));
  });
  expect(painted).toBe(0);

  await act(async () => releaseReplays());
  await waitFor(() => expect(painted).toBe(1), { timeout: 20_000 });
}, 40_000);

test('a legacy editor measures and paints an app URL family through the no-provider path', async () => {
  const zip = await JSZip.loadAsync(await pagedDocx(1));
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace('<w:r>',
    '<w:r><w:rPr><w:rFonts w:ascii="Brand Sans" w:hAnsi="Brand Sans"/></w:rPr>'));
  const buffer = await zip.generateAsync({ type: 'arraybuffer' });
  const noProvider = {
    resolve: () => undefined,
    resolveFamily: () => undefined,
    resolveScriptFallback: () => undefined,
    resolveLastResort: () => undefined,
  };
  const open = async (measurementFontProvider?: typeof noProvider) => {
    const ref = createRef<Editor>();
    let painted = false;
    let display: DisplayList | undefined;
    const unsubscribe = onPresented((list) => { display = list as DisplayList; });
    const view = render(<DocxEditor ref={ref} experimentalWorkerOpen={false}
      documentBuffer={buffer} fonts={[{ family: 'Brand Sans', src: '/brand.woff2' }]}
      measurementFontProvider={measurementFontProvider} onFirstPagePainted={() => { painted = true; }} />);
    try {
      await waitFor(() => expect(ref.current).not.toBeNull(), { timeout: 20_000 });
      expect(await ref.current!.whenLayoutComplete({ timeoutMs: 20_000 })).toBe(1);
      await waitFor(() => expect(painted).toBe(true), { timeout: 20_000 });
      expect(document.head.textContent).toContain('/brand.woff2');
      return display!.pages.flatMap((page) => page.primitives).filter(
        (primitive) => primitive.kind === 'text' || primitive.kind === 'glyphRun',
      );
    } finally { unsubscribe(); view.unmount(); }
  };
  const browser = await open(noProvider);
  expect(browser.some((primitive) => primitive.kind === 'text' && primitive.font.includes('Brand Sans'))).toBe(true);
  expect(await open()).toEqual(browser);
}, 60_000);

test('a legacy editor leaves hosted Calibri to the browser while unhosted Cambria uses the manager', async () => {
  const zip = await JSZip.loadAsync(await pagedDocx(1));
  const xml = await zip.file('word/document.xml')!.async('string');
  const paragraph = (family: string, text: string) =>
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  zip.file('word/document.xml', xml.replace(/<w:p>.*?<\/w:p>/,
    paragraph('Calibri', 'Hosted Calibri') + paragraph('Cambria', 'Unhosted Cambria')));
  const buffer = await zip.generateAsync({ type: 'arraybuffer' });
  const noProvider = { resolve: () => undefined };
  const open = async (measurementFontProvider?: typeof noProvider) => {
    const ref = createRef<Editor>();
    let painted = false;
    let display: DisplayList | undefined;
    const unsubscribe = onPresented((list) => { display = list as DisplayList; });
    const view = render(<DocxEditor ref={ref} experimentalWorkerOpen={false}
      documentBuffer={buffer} fonts={[{ family: 'Calibri', src: '/calibri.woff2' }]}
      measurementFontProvider={measurementFontProvider} onFirstPagePainted={() => { painted = true; }} />);
    try {
      await waitFor(() => expect(ref.current).not.toBeNull(), { timeout: 20_000 });
      expect(await ref.current!.whenLayoutComplete({ timeoutMs: 20_000 })).toBe(1);
      await waitFor(() => expect(painted).toBe(true), { timeout: 20_000 });
      expect(document.head.textContent).toContain('/calibri.woff2');
      return display!.pages.flatMap((page) => page.primitives).filter(
        (primitive) => primitive.kind === 'text' || primitive.kind === 'glyphRun',
      );
    } finally { unsubscribe(); view.unmount(); }
  };
  const browser = await open(noProvider);
  const implicit = await open();
  const hosted = (primitives: typeof browser) => primitives.filter(
    (primitive) => primitive.kind === 'text' && primitive.font.includes('Calibri'),
  );
  expect(hosted(browser)).not.toHaveLength(0);
  expect(hosted(implicit)).toEqual(hosted(browser));
  const nativeText = implicit.filter((primitive) => primitive.kind === 'glyphRun').map((primitive) => primitive.text).join('');
  expect(nativeText).not.toContain('Hosted Calibri');
  expect(nativeText).toContain('Unhosted Cambria');
}, 60_000);

test('each document reports its first page painted once, however often its pages repaint', async () => {
  const ref = createRef<Editor>();
  const painted: string[] = [];
  const editor = (name: string, buffer: ArrayBuffer) => (
    <DocxEditor ref={ref} experimentalWorkerOpen={false} documentBuffer={buffer} onFirstPagePainted={() => painted.push(name)} />
  );
  const view = render(editor('pages', fixture('page-fragments/pages.docx')));
  await waitFor(() => expect(painted).toEqual(['pages']), { timeout: 20_000 });

  await act(async () => ref.current!.setZoom(1.5));
  await act(async () => {
    await new Promise((done) => setTimeout(done, 300));
  });
  expect(painted).toEqual(['pages']);

  view.rerender(editor('principal', fixture('structured-export/principal.docx')));
  await waitFor(() => expect(painted).toEqual(['pages', 'principal']), { timeout: 20_000 });
  await act(async () => {
    await new Promise((done) => setTimeout(done, 300));
  });
  expect(painted).toEqual(['pages', 'principal']);
}, 60_000);

test('each worker document reports its first page painted once, however often its pages repaint', async () => {
  const { workers } = await installWorker();
  const ref = createRef<Editor>();
  const painted: string[] = [];
  const editor = (name: string, buffer: ArrayBuffer) => (
    <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} ref={ref} documentBuffer={buffer} onFirstPagePainted={() => painted.push(name)} />
  );
  const view = render(editor('pages', await pagedDocx(2)));
  await waitFor(() => expect(painted).toEqual(['pages']), { timeout: 20_000 });
  expect(workers.some((worker) => worker.requests.includes('open') && worker.sessions.length > 0)).toBe(true);

  await act(async () => ref.current!.setZoom(1.5));
  await act(async () => {
    await new Promise((done) => setTimeout(done, 300));
  });
  expect(painted).toEqual(['pages']);

  view.rerender(editor('principal', await pagedDocx(1)));
  await waitFor(() => expect(painted).toEqual(['pages', 'principal']), { timeout: 20_000 });
  expect(workers.reduce((count, worker) => count + worker.requests.filter((request) => request === 'open').length, 0)).toBe(2);
  await act(async () => {
    await new Promise((done) => setTimeout(done, 300));
  });
  expect(painted).toEqual(['pages', 'principal']);
}, 60_000);

describe('DocxEditor first page painted (worker engine)', () => {
  let attachGate: Promise<void>;
  let attachRequested = false;
  const workers = setupWorkerEngine((worker) => {
    const post = worker.postMessage.bind(worker);
    worker.postMessage = (request, transfer) => {
      if (request.type === 'attachCanvases') {
        attachRequested = true;
        void attachGate.then(() => post(request, transfer));
        return;
      }
      post(request, transfer);
    };
  });

  test('a document on the worker engine reports its first page painted once its canvas presents, not at layout', async () => {
    let releaseAttach = () => {};
    attachGate = new Promise<void>((done) => (releaseAttach = done));
    const ref = createRef<Editor>();
    let painted = 0;
    try {
      const view = render(
        <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }}
          ref={ref}
          experimentalWorkerOpen
          documentBuffer={await pagedDocx(2)}
          onFirstPagePainted={() => (painted += 1)}
        />
      );
      await waitFor(() => expect(view.container.querySelector('.canvas-page')).not.toBeNull(), {
        timeout: 20_000,
      });
      await waitFor(() => expect(attachRequested).toBe(true), { timeout: 20_000 });
      expect(workers.some((worker) => worker.requests.includes('open') && worker.sessions.length > 0)).toBe(true);
      expect(await ref.current!.whenLayoutComplete({ timeoutMs: 20_000 })).toBe(2);
      await act(async () => {
        await new Promise((done) => setTimeout(done, 200));
      });
      expect(painted).toBe(0);

      await act(async () => releaseAttach());
      await waitFor(() => expect(painted).toBe(1), { timeout: 20_000 });
      await act(async () => {
        await new Promise((done) => setTimeout(done, 200));
      });
      expect(painted).toBe(1);
    } finally {
      releaseAttach();
    }
  }, 40_000);

  for (const timing of ['before', 'inside'] as const) {
    test(`clearing documentBuffer ${timing} onFirstPagePainted preserves both callbacks`, async () => {
      let releaseAttach = () => {};
      attachGate = new Promise<void>((done) => (releaseAttach = done));
      const buffer = await pagedDocx(1);
      let clearBuffer = () => {};
      const painted = mock(() => { if (timing === 'inside') clearBuffer(); });
      const ready = mock((_api: Editor) => {});
      const editor = (documentBuffer: ArrayBuffer | null) => (
        <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }}
          experimentalWorkerOpen
          documentBuffer={documentBuffer}
          onFirstPagePainted={painted}
          onReady={ready}
        />
      );
      const view = render(editor(buffer));
      clearBuffer = () => view.rerender(editor(null));
      let resolvePresented = () => {};
      const presented = new Promise<void>((done) => (resolvePresented = done));
      const offPresented = onPresented((_list, options) => {
        if (options?.worker) resolvePresented();
      });
      try {
        releaseAttach();
        await presented;
        expect(painted).not.toHaveBeenCalled();
        if (timing === 'before') clearBuffer();
        await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 20_000 });
        expect(painted).toHaveBeenCalledTimes(1);
      } finally {
        offPresented();
        releaseAttach();
      }
    }, 40_000);
  }
});

describe('DocxEditor first page preview (worker engine)', () => {
  let fullOpenGate: Promise<void>;
  const posted: DocxEngineWorkerRequest[] = [];
  const fullOpens: DocxEngineWorkerRequest[] = [];
  const fullOpenReplies: DocxEngineWorkerResponse[] = [];
  const workers = setupWorkerEngine((worker) => {
    const post = worker.postMessage.bind(worker);
    const fullOpenIds = new Set<number>();
    let listener: typeof worker.onmessage = null;
    Object.defineProperty(worker, 'onmessage', {
      get: () => (event: MessageEvent<DocxEngineWorkerResponse>) => {
        if (fullOpenIds.has(event.data.id)) {
          fullOpenReplies.push(event.data);
          void fullOpenGate.then(() => listener?.(event));
        } else listener?.(event);
      },
      set: (next: typeof worker.onmessage) => { listener = next; },
    });
    worker.postMessage = (request, transfer) => {
      if (request.type !== 'editModule') posted.push(request);
      if (request.type === 'open' && request.previewBlocks === undefined) {
        fullOpens.push(request);
        fullOpenIds.add(request.id);
      }
      post(request, transfer);
    };
  });

  test('a preview on the worker engine reports its first page painted before the full document opens', async () => {
    let releaseFullOpen = () => {};
    fullOpenGate = new Promise<void>((done) => (releaseFullOpen = done));
    const ref = createRef<Editor>();
    let painted = 0;
    let fullPresented = false;
    const offPresented = onPresented((displayList, options) => {
      const frame = presentedWorkerFrame({ displayList });
      if (options?.worker && frame?.preview === false) fullPresented = true;
    });
    try {
      render(
        <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }}
          ref={ref}
          previewFirstPage
          experimentalWorkerOpen
          documentBuffer={await pagedDocx(2)}
          onFirstPagePainted={() => (painted += 1)}
        />
      );
      await waitFor(() => expect(fullOpens).toHaveLength(1), { timeout: 20_000 });
      const previewOpen = posted.findIndex((request) => request.type === 'open' && request.previewBlocks !== undefined);
      const previewBootstrap = posted.findIndex((request) => request.type === 'bootstrap' && request.opened === true);
      expect(previewOpen).toBeGreaterThanOrEqual(0);
      expect(previewBootstrap).toBeGreaterThan(previewOpen);
      expect(posted.indexOf(fullOpens[0]!)).toBeGreaterThan(previewBootstrap);
      await waitFor(() => expect(fullOpenReplies).toHaveLength(1), { timeout: 20_000 });
      expect(fullOpenReplies[0]!.ok).toBe(true);
      await waitFor(() => expect(painted).toBe(1), { timeout: 20_000 });
      expect(ref.current!.getDocument()).toBeNull();
      expect(workers.some((worker) => worker.requests.includes('open') && worker.sessions.length > 0)).toBe(true);

      await act(async () => releaseFullOpen());
      await waitFor(() => expect(ref.current!.getDocument()).not.toBeNull(), { timeout: 20_000 });
      await waitFor(() => expect(fullPresented).toBe(true), { timeout: 20_000 });
      await act(async () => {
        await new Promise<void>((done) => requestAnimationFrame(() => requestAnimationFrame(() => done())));
      });
      expect(painted).toBe(1);
    } finally {
      offPresented();
      releaseFullOpen();
    }
  }, 40_000);
});
