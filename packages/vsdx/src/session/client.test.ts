import { beforeAll, expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { PngExportError } from '@betteroffice/shared/office-session/pngExportError';
import { isHostMessage } from '@betteroffice/shared/office-session/protocol';
import { initWasm, openDiagram, type OpenDiagramOptions } from '../wasm/loader';
import { VsdxDocument } from '../wasm/generated/vsdx_wasm.js';
import type { DiagramSnapshot } from '../types';
import { openDiagramSession, readDiagramSessionMirror } from './client';
import { startSessionWorker } from './workerStart';

const page = 'page:1';
const shape = 'page:1:shape:1';
const cell = { cellName: 'Both' };
let fixture: Uint8Array;

beforeAll(async () => {
  const [wasm, source] = await Promise.all([
    readFile(new URL('../wasm/generated/vsdx_wasm_bg.wasm', import.meta.url)),
    readFile(new URL('../../../../crates/vsdx-parse/tests/fixtures/foundation.vsdx', import.meta.url)),
  ]);
  await initWasm(wasm);
  fixture = source;
});

function withWorker<T>(value: unknown, run: () => T): T {
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { value, configurable: true, writable: true });
  try {
    return run();
  } finally {
    if (worker) Object.defineProperty(globalThis, 'Worker', worker);
    else Reflect.deleteProperty(globalThis, 'Worker');
  }
}

function openNode(options: OpenDiagramOptions = {}) {
  return withWorker(undefined, () => openDiagramSession(fixture, options));
}

async function openLocal() {
  const { port1, port2 } = new MessageChannel();
  const events: string[] = [];
  const close = () => { port1.close(); port2.close(); };
  startSessionWorker({
    addEventListener: port2.addEventListener.bind(port2),
    removeEventListener: port2.removeEventListener.bind(port2),
    start: () => port2.start(),
    close,
    postMessage(message, transfer) {
      if (isHostMessage(message) && message.kind === 'event') events.push(message.name);
      port2.postMessage(message, transfer);
    },
  });
  function LocalWorker() {
    return Object.assign(port1, { terminate: close });
  }
  try {
    return { session: await withWorker(LocalWorker, () => openDiagramSession(fixture)), events };
  } catch (error) {
    close();
    throw error;
  }
}

function formula(snapshot: DiagramSnapshot): string | undefined {
  return snapshot.pages[0].shapes[0].cells.find(({ name }) => name === cell.cellName)?.formula ?? undefined;
}

test('opens the same snapshot in the worker as in the sync handle', async () => {
  const font = await readFile(new URL('../../../fonts/assets/LiberationSans-Regular.ttf', import.meta.url));
  const options = { clientId: 120, fonts: [{ family: 'Arial', bytes: font }] };
  const session = await openNode(options);
  const sync = openDiagram(fixture, options);
  try {
    expect(session.clientId).toBe(sync.clientId);
    expect(await session.snapshot()).toEqual(sync.snapshot());
    expect(readDiagramSessionMirror(session)).toEqual({
      canUndo: false, canRedo: false,
    });
    const face = { family: 'Liberation Sans', bytes: font };
    expect(await session.registerFont(face)).toBe(sync.registerFont(face));
    expect(font.byteLength).toBeGreaterThan(0);
  } finally {
    session.dispose();
    sync.dispose();
  }
});

test('orders edits before reads, updates history in the mirror and reopens saved bytes', async () => {
  const session = await openNode();
  try {
    const before = await session.snapshot();
    const editsSeen: Array<boolean | undefined> = [];
    session.onUpdate((_update, origin) => {
      if (origin === 'local') editsSeen.push(readDiagramSessionMirror(session)?.canUndo);
    });
    const edit = session.setCellFormula(page, shape, cell, '43');
    const read = session.snapshot();
    await edit;
    expect(formula(await read)).toBe('43');
    expect(editsSeen).toEqual([true]);
    expect(readDiagramSessionMirror(session)).toMatchObject({ canUndo: true, canRedo: false });
    expect(await session.canUndo()).toBe(true);

    await session.undo();
    expect(await session.snapshot()).toEqual(before);
    expect(readDiagramSessionMirror(session)).toEqual({ canUndo: false, canRedo: true });
    await session.redo();
    expect(readDiagramSessionMirror(session)).toMatchObject({ canUndo: true, canRedo: false });

    const reopened = openDiagram(await session.save());
    try {
      expect(formula(reopened.snapshot())).toBe('43');
    } finally {
      reopened.dispose();
    }
    expect(new TextDecoder().decode((await session.exportPdf()).subarray(0, 5))).toBe('%PDF-');
  } finally {
    session.dispose();
  }
});

test('transfers state updates between worker sessions', async () => {
  const source = await openNode({ clientId: 121 });
  try {
    const initialUpdate = await source.encodeStateAsUpdate();
    const peer = await openNode({ clientId: 122, initialUpdate });
    try {
      expect(initialUpdate.byteLength).toBeGreaterThan(0);
      const observed: string[] = [];
      peer.onUpdate((_update, origin) => {
        observed.push(origin);
      });
      await source.setCellFormula(page, shape, cell, '53');
      const update = await source.encodeStateAsUpdate();
      expect(await peer.applyUpdate(update)).toEqual(await source.snapshot());
      expect(readDiagramSessionMirror(peer)).toEqual({
        canUndo: false, canRedo: false,
      });
      expect(observed).toEqual(['remote']);
      expect(update.byteLength).toBeGreaterThan(0);
    } finally {
      peer.dispose();
    }
  } finally {
    source.dispose();
  }
});

test('skips renderer mirrors, delivers resync after rejection and reports the original trap', async () => {
  const { session, events } = await openLocal();
  const part = (await session.snapshot()).pages[0].sourcePartPath;
  const snapshot = spyOn(VsdxDocument.prototype, 'snapshotJson');
  const history = spyOn(VsdxDocument.prototype, 'canUndo');
  const drain = spyOn(VsdxDocument.prototype, 'drainUpdateEvent');
  const original = VsdxDocument.prototype.setCellFormulaJson;
  const edit = spyOn(VsdxDocument.prototype, 'setCellFormulaJson');
  try {
    const font = await readFile(new URL('../../../fonts/assets/LiberationSans-Regular.ttf', import.meta.url));
    await session.registerFont({ family: 'Arial', bytes: font });
    await session.setLayerVisible(part, 1, true);
    await session.clearLayerVisibility();
    expect(events).toEqual([]);
    expect(snapshot).not.toHaveBeenCalled();
    expect(history).not.toHaveBeenCalled();

    const received: string[] = [];
    session.onUpdate(() => {});
    const resyncReceived = new Promise<Uint8Array>((resolve) => {
      session.onResync(({ update }) => {
        received.push('resync');
        resolve(update);
      });
    });
    async function expectEditError(expected: { name?: string; code?: string; message?: string }) {
      let timer: ReturnType<typeof setTimeout> | undefined;
      try {
        const deadline = new Promise<never>((_resolve, reject) => {
          timer = setTimeout(() => reject(new Error('Timed out waiting for the edit error')), 1_000);
        });
        const result = session.setCellFormula(page, shape, cell, '53').catch((error: unknown) => {
          received.push('error');
          throw error;
        });
        const settled = await Promise.race([result, deadline]).then(() => undefined, (error: unknown) => error);
        expect(settled).toMatchObject(expected);
      } finally {
        clearTimeout(timer);
      }
    }

    edit.mockReturnValueOnce('invalid JSON');
    drain.mockReturnValueOnce(Uint8Array.of(2)).mockReturnValueOnce(new Uint8Array());
    await expectEditError({ name: 'SyntaxError' });
    expect((await resyncReceived).byteLength).toBeGreaterThan(0);
    expect(received).toEqual(['error', 'resync']);
    expect(events).toEqual(['resync']);

    history.mockImplementation(() => { throw new Error('Mirror failed'); });
    edit.mockImplementation(function (this: VsdxDocument, args: string) {
      original.call(this, args);
      original.call(this, JSON.stringify({ pageId: page, shapeId: shape, locator: cell, formula: '63' }));
      return { toString() { throw new WebAssembly.RuntimeError('Original trap'); } } as unknown as string;
    });
    await expectEditError({ code: 'trap', message: 'Original trap' });
  } finally {
    edit.mockRestore();
    drain.mockRestore();
    history.mockRestore();
    snapshot.mockRestore();
    session.dispose();
  }
});

test('reads the same media bytes twice through the worker', async () => {
  const source = await readFile(new URL('../../../../crates/vsdx-parse/tests/fixtures/nested-groups.vsdx', import.meta.url));
  const session = await withWorker(undefined, () => openDiagramSession(source));
  try {
    const mediaId = 'visio/media/image1.png';
    const first = await session.mediaBytes(mediaId);
    expect(first).toEqual(Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10));
    expect(await session.mediaBytes(mediaId)).toEqual(first);
  } finally {
    session.dispose();
  }
});

test('observes updates only between the first subscription and last unsubscribe', async () => {
  const start = spyOn(VsdxDocument.prototype, 'startUpdateObservation');
  const clear = spyOn(VsdxDocument.prototype, 'clearUpdateObservation');
  let opened: Awaited<ReturnType<typeof openLocal>> | undefined;
  try {
    opened = await openLocal();
    const { session, events } = opened;
    await session.setCellFormula(page, shape, cell, '43');
    expect(start).not.toHaveBeenCalled();
    expect(events).toEqual(['changed']);

    const updates: number[] = [];
    const offFirst = session.onUpdate(() => updates.push(1));
    const offSecond = session.onUpdate(() => updates.push(2));
    const offResync = session.onResync(() => {});
    await session.setCellFormula(page, shape, cell, '53');
    offFirst();
    await session.setCellFormula(page, shape, cell, '63');
    offSecond();
    await session.setCellFormula(page, shape, cell, '73');
    expect(updates).toEqual([1, 2, 2]);
    expect(events.filter((event) => event === 'update')).toHaveLength(2);
    expect(start).toHaveBeenCalledTimes(1);
    expect(clear).not.toHaveBeenCalled();
    offResync();
    await session.canUndo();
    expect(clear).toHaveBeenCalledTimes(1);
  } finally {
    opened?.session.dispose();
    clear.mockRestore();
    start.mockRestore();
  }
});

test('rejects with WorkerUnavailable when the browser has no Worker', async () => {
  const builtin = Object.getOwnPropertyDescriptor(process, 'getBuiltinModule');
  Object.defineProperty(process, 'getBuiltinModule', { value: undefined, configurable: true });
  try {
    await expect(openNode()).rejects.toMatchObject({
      code: 'WorkerUnavailable',
    });
  } finally {
    if (builtin) Object.defineProperty(process, 'getBuiltinModule', builtin);
    else Reflect.deleteProperty(process, 'getBuiltinModule');
  }
});

test('rejects with WorkerUnavailable when browser and deferred Node constructors throw', async () => {
  class UnavailableWorker {
    constructor() { throw new Error('Worker construction failed'); }
  }
  const expected = { code: 'WorkerUnavailable', message: 'Worker construction failed' };
  await expect(withWorker(UnavailableWorker, () => openDiagramSession(fixture))).rejects.toMatchObject(expected);
  const builtin = Object.getOwnPropertyDescriptor(process, 'getBuiltinModule');
  Object.defineProperty(process, 'getBuiltinModule', {
    value: () => ({ Worker: UnavailableWorker }), configurable: true,
  });
  try {
    await expect(openNode()).rejects.toMatchObject(expected);
  } finally {
    if (builtin) Object.defineProperty(process, 'getBuiltinModule', builtin);
    else Reflect.deleteProperty(process, 'getBuiltinModule');
  }
});

test('rehydrates the sync PNG export error with and without a signal', async () => {
  const session = await openNode();
  const sync = openDiagram(fixture);
  try {
    const target = { page: 0 };
    const scale = 1e6;
    const expected: unknown = await sync.renderPng(target, { scale }).catch((error: unknown) => error);
    expect(expected).toBeInstanceOf(PngExportError);
    for (const signal of [undefined, new AbortController().signal]) {
      const error: unknown = await session.renderPng(target, { scale, signal }).catch((error: unknown) => error);
      expect(error).toBeInstanceOf(PngExportError);
      expect(error).toMatchObject({ code: 'canvas-too-large', message: (expected as Error).message });
    }
  } finally {
    sync.dispose();
    session.dispose();
  }
});

test('declares worker fonts and uses the browser worker font bundling', async () => {
  const [manifest, config] = await Promise.all([
    readFile(new URL('../../package.json', import.meta.url), 'utf8'),
    readFile(new URL('../../tsup.config.ts', import.meta.url), 'utf8'),
  ]);
  expect(JSON.parse(manifest).dependencies).toMatchObject({ '@betteroffice/fonts': 'workspace:^' });
  expect(config).toMatch(/buildWorkerStubs\('vsdx', out, \{ browserFonts: true \}\)/);
});

test('disposal rejects pending updates and further calls', async () => {
  const session = await openNode();
  const update = await session.encodeStateAsUpdate();
  const failures: string[] = [];
  session.onFailure(({ code }) => failures.push(code));
  const applying = session.applyUpdate(update);
  session.dispose();
  expect(failures).toEqual(['disposed']);
  await expect(applying).rejects.toMatchObject({ code: 'disposed' });
  await expect(session.snapshot()).rejects.toMatchObject({ code: 'disposed' });
  await expect(session.applyUpdate(update)).rejects.toMatchObject({ code: 'disposed' });
  expect(readDiagramSessionMirror(session)).toBeUndefined();
});
