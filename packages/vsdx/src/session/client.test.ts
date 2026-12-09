import { beforeAll, expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { initWasm, openDiagram, type OpenDiagramOptions } from '../wasm/loader';
import type { DiagramSnapshot } from '../types';
import { openDiagramSession, readDiagramSessionMirror } from './client';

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

function withoutWorker<T>(run: () => T): T {
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { value: undefined, configurable: true, writable: true });
  try {
    return run();
  } finally {
    if (worker) Object.defineProperty(globalThis, 'Worker', worker);
    else Reflect.deleteProperty(globalThis, 'Worker');
  }
}

function openNode(options: OpenDiagramOptions = {}) {
  return withoutWorker(() => openDiagramSession(fixture, options));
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
      snapshot: sync.snapshot(), canUndo: false, canRedo: false,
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
    const editsSeen: Array<string | undefined> = [];
    session.onUpdate((_update, origin) => {
      if (origin === 'local') editsSeen.push(formula(readDiagramSessionMirror(session)!.snapshot));
    });
    const edit = session.setCellFormula(page, shape, cell, '43');
    const read = session.snapshot();
    await edit;
    expect(formula(await read)).toBe('43');
    expect(editsSeen).toEqual(['43']);
    expect(readDiagramSessionMirror(session)).toMatchObject({ canUndo: true, canRedo: false });
    expect(await session.canUndo()).toBe(true);

    await session.undo();
    expect(readDiagramSessionMirror(session)).toEqual({ snapshot: before, canUndo: false, canRedo: true });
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

test('transfers state updates between worker sessions and mirrors remote changes', async () => {
  const source = await openNode({ clientId: 121 });
  try {
    const initialUpdate = await source.encodeStateAsUpdate();
    const peer = await openNode({ clientId: 122, initialUpdate });
    try {
      expect(initialUpdate.byteLength).toBeGreaterThan(0);
      const observed: Array<{ origin: string; formula: string | undefined }> = [];
      peer.onUpdate((_update, origin) => {
        observed.push({ origin, formula: formula(readDiagramSessionMirror(peer)!.snapshot) });
      });
      await source.setCellFormula(page, shape, cell, '53');
      const update = await source.encodeStateAsUpdate();
      expect(await peer.applyUpdate(update)).toEqual(await source.snapshot());
      expect(readDiagramSessionMirror(peer)).toEqual({
        snapshot: await source.snapshot(), canUndo: false, canRedo: false,
      });
      expect(observed).toEqual([{ origin: 'remote', formula: '53' }]);
      expect(update.byteLength).toBeGreaterThan(0);
    } finally {
      peer.dispose();
    }
  } finally {
    source.dispose();
  }
});

test('rejects with WorkerUnavailable when the browser has no Worker', async () => {
  const builtin = Object.getOwnPropertyDescriptor(process, 'getBuiltinModule');
  Object.defineProperty(process, 'getBuiltinModule', { value: undefined, configurable: true });
  try {
    await expect(withoutWorker(() => openDiagramSession(fixture))).rejects.toMatchObject({
      code: 'WorkerUnavailable',
    });
  } finally {
    if (builtin) Object.defineProperty(process, 'getBuiltinModule', builtin);
    else Reflect.deleteProperty(process, 'getBuiltinModule');
  }
});

test('disposal rejects pending updates and further calls', async () => {
  const session = await openNode();
  const update = await session.encodeStateAsUpdate();
  const applying = session.applyUpdate(update);
  session.dispose();
  await expect(applying).rejects.toMatchObject({ code: 'disposed' });
  await expect(session.snapshot()).rejects.toMatchObject({ code: 'disposed' });
  await expect(session.applyUpdate(update)).rejects.toMatchObject({ code: 'disposed' });
  expect(readDiagramSessionMirror(session)).toBeUndefined();
});
