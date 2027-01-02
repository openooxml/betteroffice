import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { AwarenessPeer, CollaborationAwareness, CollaborationReplica } from '@betteroffice/xlsx/collaboration';
import { createAsyncCollaborationReplica } from '@betteroffice/xlsx/collaboration';
import { createRef, Profiler, startTransition, StrictMode, Suspense, use } from 'react';
import { flushSync } from 'react-dom';
import { afterAll, afterEach, beforeEach, describe, expect, it, mock, spyOn } from 'bun:test';
import * as xlsx from '@betteroffice/xlsx';
import { de, en } from '@betteroffice/xlsx-i18n';
import * as xlsxWorker from '@betteroffice/xlsx/worker';
import * as fontCore from '@betteroffice/fonts';
import { configureFonts, FontOptionsError, type FontProvider } from '@betteroffice/fonts/options';
import { version as intlPackVersion } from '../../../fonts-intl/assets/manifest.json';
import { version as latinPackVersion } from '../../../fonts-latin/assets/manifest.json';
import { spyOnFontFetch } from '../../../fonts/src/fontFetch.test-support';
import { createFontRuntime } from '../../../fonts/src/fontRuntime';
import * as fontAssets from '../../../fonts/src/index';
import { fontAssetResponse } from '../../../fonts/src/test-assets';
import { XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from '@betteroffice/xlsx/collaboration';
import type { DisplayList, EditResult, Selection, WorkbookHandle, WorkbookSession, XlsxEditRequest } from '@betteroffice/xlsx';
import type { RenderResult } from '@testing-library/react';
import type { WorkbookEditPeer } from '@betteroffice/xlsx/worker';
import { SessionFailure } from '@betteroffice/shared/office-session';
import { markEngineLoadError } from '@betteroffice/shared/office-session/engineLoad';
import { workbookEditPeerInternals } from '../../../xlsx/src/session/editPeerInternals';
import { applyWorkbookCommand, createWorkbookCommandState } from '../../../xlsx/src/session/commandHandlers';
import { workbookSessionInternals, type WorkbookReplayEnvelope, type WorkbookReplayReply } from '../../../xlsx/src/session/replay';
import { XlsxEditor, type XlsxWorkerViewerApi } from '../XlsxEditor';
import type { XlsxAsyncEditorApi, XlsxAsyncEditorProps } from '../index';
import { EditorToolbar } from '../components/EditorToolbar';
import { ToolbarCommandButton } from '../components/toolbar/ToolbarCommand';
import { XlsxCommandProvider } from '../commands/XlsxCommandProvider';
import { PLAIN_FORMATTING, testSessionCommands } from '../commands/testing';
import { useXlsxCommands } from '../commands/hooks';
import { XlsxCommandAdmissionError, xlsxCommandController } from '../commands/createXlsxCommandStore';

import * as peerlessInput from '../commands/peerlessWorkerInputCoordinator';
import type { PeerlessWorkerCommand } from '../commands/peerlessWorkerInputCoordinator';
import type { XlsxCommandStore } from '../commands/types';
import { defineXlsxPlugin } from '../plugins/defineXlsxPlugin';
import type { XlsxAnchorGeometryResult, XlsxPluginEvent, XlsxPluginContext, XlsxPluginGeometry, XlsxPluginSelection } from '../plugins/types';
import { workbookSessionOpener } from '../viewer/useSessionWorkbook';
import { defaultFontPainterModule } from '../useDefaultFonts';
import { xlsxDefaultFontManager } from '../defaultFonts';
import { engineKind, renderPng as engineRenderPng } from '../../../xlsx/src/wasm/enginePng';
import { resolvePngTarget } from '../../../xlsx/src/wasm/pngResolve';
import { paintDisplayList as canvasPaint } from '../../../xlsx/src/render/canvas2d';
import { XlsxWorkerEditorCollaborationError, type XlsxWorkerEditorApi } from './createWorkerEditorApi';
import { XlsxWorkerEditor, xlsxPeerlessEditorLoader } from './XlsxWorkerEditor';
import { editableWorkbookSessionBackend } from './useEditableSessionWorkbook';
import { MOUNTED } from '../__fixtures__/mounted';
import { pasteCells } from '../__fixtures__/paste';
import { CellClipboard } from '../clipboard';
import { isMacPlatform } from '../commands/descriptors';
import { selectionClock, selectionWindow } from '../../../../e2e/browser/plugin-host/selection-clock';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, getConfig, render, waitFor, within } = await import('@testing-library/react');
const paintDisplayList = xlsx.paintDisplayList;
const restorers: (() => void)[] = [];
const file = new Uint8Array([1, 2, 3]);
const paintWorkbookCanvas = canvasPaint;
let animationFrames: Map<number, FrameRequestCallback>;
let frameRequests: (() => void)[];
let nextAnimation = 0;
let painted: DisplayList[];
let observers: { disconnect: ReturnType<typeof mock> }[];

function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((done, failed) => { resolve = done; reject = failed; });
  return { promise, resolve, reject };
}

async function tick() {
  await act(async () => {
    const callbacks = [...animationFrames.values()];
    animationFrames.clear();
    for (const callback of callbacks) callback(0);
  });
}

async function advance(count = 8) {
  for (let index = 0; index < count; index++) await tick();
}

function harness(realFacade = false, normalizeInput = false) {
  const normalize = (input: string) => !normalizeInput ? input : input === '001' ? '1' :
    input === 'true' ? 'TRUE' : input === 'false' ? 'FALSE' : input.replace(/^'/, '');
  const log: string[] = [];
  const cells = new Map<string, string>([['0:0:0', 'initial']]);
  const workerCells = new Map(cells);
  const charts: xlsx.ChartRegion[] = [];
  const hidden = { rows: [] as [number, number][], cols: [] as [number, number][] };
  const updates = new Set<() => void>();
  let active = 0;
  let sequence = 0;
  let version = 1;
  let failure: SessionFailure | undefined;
  const failureListeners = new Set<Parameters<WorkbookSession['onFailure']>[0]>();
  const info = () => ({ sheetIds: ['sheet:0', 'sheet:1'], sheetNames: ['First', 'Second'], activeSheet: active,
    contentWidth: 4000, contentHeight: 6000, frozenRows: 0, frozenCols: 0, initialScrollX: 0, initialScrollY: 0 });
  const cell = (sheet: number, row: number, col: number) => ({ a1: `${String.fromCharCode(65 + col)}${row + 1}`,
    input: cells.get(`${sheet}:${row}:${col}`) ?? '', isFormula: (cells.get(`${sheet}:${row}:${col}`) ?? '').startsWith('=') });
  const display = (source: string, values = cells): DisplayList => ({ width: 800, height: 600,
    commands: Array.from(values.entries()).filter(([key]) => key.startsWith(`${active}:`)).map(([key, text]) => {
      const [, row, col] = key.split(':').map(Number);
      return { op: 'text' as const, text: `${source}:${text}`, x: col * 96 + 8, y: row * 24 + 18,
        fontSize: 11, color: '#000000', clip: { x: col * 96, y: row * 24, w: 96, h: 24 } };
    }),
    grid: { startRow: 0, startCol: 0, rowOffsets: [0, 24, 48, 72, 96], colOffsets: [0, 96, 192, 288],
      hiddenRowSpans: hidden.rows, hiddenColSpans: hidden.cols },
    charts,
  });
  const result = (): EditResult => ({ applied: true, sheetInfo: info() });
  const mutate = (sheet: number, row: number, col: number, input: string) => {
    log.push(`edit:${sheet}:${row}:${col}:${input}`);
    if (sheet < 0 || sheet > 1 || row < 0 || row > 1048575 || col < 0 || col > 16383) throw new RangeError('Invalid cell target');
    if (input.length > 32767) throw new Error('Cell text exceeds Excel length limit');
    cells.set(`${sheet}:${row}:${col}`, normalize(input));
    version += 1;
    sequence += 1;
    for (const update of updates) update();
    void Promise.resolve().then(() => { log.push(`replay:${input}`); });
    return result();
  };
  const peerMethods = {
    sheetInfo: info, sheetCount: () => 2, version: () => `v${version}`, cell,
    rangeCells: (sheet: number, range: string) => {
      const match = /^([A-Z])(\d+)/.exec(range)!;
      return [[cell(sheet, Number(match[2]) - 1, match[1].charCodeAt(0) - 65)]];
    },
    cellPosition: (_sheet: number, row: number, col: number) => ({ x: col * 96, y: row * 24 }),
    cellRect: (_sheet: number, row: number, col: number) => ({ x: col * 96, y: row * 24, w: 96, h: 24 }),
    displayList: mock(() => { log.push('display:peer'); return display('peer'); }),
    mergedRanges: () => [], listProposals: () => [],
    selectionData: (sheet: number) => {
      const used = [...cells.entries()].filter(([key, input]) => input && key.startsWith(`${sheet}:`))
        .map(([key]) => key.split(':').map(Number));
      return { usedRange: used.length === 0 ? null : {
        top: Math.min(...used.map(([, row]) => row!)), left: Math.min(...used.map(([, , col]) => col!)),
        bottom: Math.max(...used.map(([, row]) => row!)), right: Math.max(...used.map(([, , col]) => col!)),
      } };
    },
    historyState: () => ({ canUndo: true, canRedo: true }),
    selectionFormatting: () => null,
    onUpdate: (listener: () => void) => { updates.add(listener); return () => { updates.delete(listener); }; },
    readCells: mock((_request: xlsx.XlsxReadRequest): xlsx.XlsxReadResult => ({
      ok: true, version: `v${version}`, sheets: [], ranges: [],
      calculation: { cycleCells: [], limitedCells: [], truncated: false },
    })),
    dispose: mock(() => { log.push('dispose:peer'); }),
    setCalculationContext: mock(() => {}),
    editCell: mock((sheet: number, row: number, col: number, input: string) => {
      if (realFacade) return mutate(sheet, row, col, input);
      throw new Error('Direct peer mutation forbidden');
    }),
    applyEdits: mock((request: XlsxEditRequest): xlsx.XlsxEditResult => {
      if (!realFacade) throw new Error('Direct peer batch forbidden');
      if (request.expectVersion !== `v${version}`) return { ok: false, version: `v${version}`,
        failure: { code: 'stale-version', message: 'Version changed' } };
      log.push('plugin:batch');
      for (const step of request.steps) {
        if (step.op !== 'setCellInputs') continue;
        const start = step.target.range.kind === 'rowCol' ? step.target.range.start : { row: 0, col: 0 };
        step.inputs.forEach((row, dr) => row.forEach((input, dc) => mutate(0, start.row + dr, start.col + dc, input)));
      }
      return { ok: true, applied: true, baseVersion: request.expectVersion, version: `v${version}`, source: 'host', receipts: [],
        changedSheets: [], calculation: { changed: [], cycleCells: [], limitedCells: [], truncated: false } };
    }),
    editCells: mock((sheet: number, edits: xlsx.CellInputEdit[]) => {
      if (!realFacade) throw new Error('Direct peer bulk mutation forbidden');
      log.push('batch');
      for (const edit of edits) mutate(sheet, edit.row, edit.col, edit.input);
      return result();
    }),
    patchRangeStyle: mock(() => { log.push('format'); return result(); }),
    setActiveSheet: mock(() => { throw new Error('Direct peer navigation forbidden'); }),
    moveChart: mock((_sheet: number, id: string, dx: number, dy: number) => {
      if (!realFacade) throw new Error('Direct peer chart mutation forbidden');
      const chart = charts.find((entry) => entry.id === id)!;
      chart.rect = { ...chart.rect, x: chart.rect.x + dx, y: chart.rect.y + dy };
      log.push(`recover:chart:${id}:${dx}:${dy}`);
      version += 1;
      return result();
    }),
    resizeChart: mock((_sheet: number, id: string, edges: xlsx.ChartResizeEdges) => {
      if (!realFacade) throw new Error('Direct peer chart mutation forbidden');
      const chart = charts.find((entry) => entry.id === id)!;
      chart.rect = { ...chart.rect, x: chart.rect.x + edges.left,
        w: chart.rect.w + edges.right - edges.left, h: chart.rect.h + edges.bottom - edges.top,
        y: chart.rect.y + edges.top };
      log.push(`recover:resize:${id}:${edges.left}:${edges.top}:${edges.right}:${edges.bottom}`);
      version += 1;
      return result();
    }),
    save: mock(() => {
      if (realFacade) return new TextEncoder().encode(JSON.stringify([...cells]));
      throw new Error('Full peer save forbidden');
    }),
  };
  const peer = peerMethods as unknown as WorkbookHandle;
  const editMethods = {
    get state() { return failure ? 'failed' as const : 'ready' as const; },
    get error() { return failure; },
    get sentSequence() { return sequence; },
    get acknowledgedSequence() { return sequence; },
    editCell: mock(mutate),
    editCells: mock((sheet: number, edits: xlsx.CellInputEdit[]) => {
      log.push('batch');
      for (const edit of edits) mutate(sheet, edit.row, edit.col, edit.input);
      return result();
    }),
    fillRange: mock((sheet: number, source: string, destination: string) => {
      log.push(`fill:${sheet}:${source}:${destination}`);
      return result();
    }),
    applyEdits: mock((_request: XlsxEditRequest): xlsx.XlsxEditResult => {
      log.push('plugin:batch');
      mutate(0, 0, 0, 'plugin');
      return { ok: true, applied: true, baseVersion: 'v1', version: `v${version}`, source: 'host', receipts: [],
        changedSheets: [], calculation: { changed: [], cycleCells: [], limitedCells: [], truncated: false } };
    }),
    setActiveSheet: mock((sheet: number) => { active = sheet; sequence += 1; log.push(`sheet:${sheet}`); }),
    moveChart: mock((_sheet: number, id: string, dx: number, dy: number) => {
      sequence += 1; log.push(`chart:${id}:${dx}:${dy}`); return result();
    }),
    resizeChart: mock((_sheet: number, id: string, edges: xlsx.ChartResizeEdges) => {
      sequence += 1; log.push(`resize:${id}:${edges.left}:${edges.top}:${edges.right}:${edges.bottom}`);
      return result();
    }),
    undo: mock(() => { sequence += 1; log.push('undo'); return result(); }),
    flush: mock(async () => {}), save: mock(async () => new Uint8Array([8, 9]).buffer),
    recoverySave: mock(() => ({ bytes: new Uint8Array([7]).buffer, recovery: true as const })),
    dispose: mock(() => { log.push('dispose:facade'); }),
  };
  const edits = editMethods as unknown as WorkbookEditPeer;
  const sessionMethods = {
    frame: mock(async (viewport: xlsx.Viewport, options?: { sheet?: number }): Promise<xlsx.WorkbookFrame> => {
      log.push('frame:worker');
      return { sheet: options?.sheet ?? active, viewport, version: `v${version}`, epoch: 1,
        sequence, mergedRanges: [], displayList: display('worker') };
    }),
    sheetView: mock(async (sheet: number) => ({ ...info(), sheet, version: `v${version}`, frozenWidth: 0, frozenHeight: 0 })),
    cellInputs: mock(async (sheet: number, range: string) => ({ sheet, version: `v${version}`,
      cells: peerMethods.rangeCells(sheet, range) })),
    selectionData: mock<WorkbookSession['call']['selectionData']>(async (sheet) => peerMethods.selectionData(sheet)),
    cellGeometry: mock(async (sheet: number, row: number, col: number): Promise<xlsx.WorkbookCellGeometry> => ({
      sheet, version: `v${version}`, rect: { x: col * 96, y: row * 24, w: 96, h: 24 },
      scrollPosition: { x: col * 96, y: row * 24 },
    })),
  };
  const sessionSave = mock<WorkbookSession['save']>(async () => new Uint8Array([0]));
  const session: WorkbookSession = {
    ...testSessionCommands(),
    state: { format: 'xlsx', stage: 'ready', version: 0, dirty: false, activeSheet: 0,
      sheets: [{ id: 'sheet:0', index: 0, name: 'First' }, { id: 'sheet:1', index: 1, name: 'Second' }] },
    call: sessionMethods as unknown as WorkbookSession['call'], save: sessionSave,
    saveWithWarnings: mock(async () => ({ bytes: new Uint8Array([0]), warnings: [] })),
    on: () => () => {},
    onFailure(listener) {
      failureListeners.add(listener);
      return () => { log.push('off:failure'); failureListeners.delete(listener); };
    },
    get failure() { return failure; },
    dispose: mock(async () => { log.push('dispose:session'); }),
  };
  const open = spyOn(editableWorkbookSessionBackend, 'open').mockResolvedValue(session);
  const hydrate = spyOn(editableWorkbookSessionBackend, 'hydrate').mockResolvedValue(peer);
  const replay = mock(async (envelope: WorkbookReplayEnvelope): Promise<WorkbookReplayReply> => ({
    sequence: envelope.sequence, revision: version, version, result: result(),
  }));
  const preview = mock(async (viewport: xlsx.Viewport, sheet: number, ops: readonly import('../../../xlsx/src/session/replay').WorkbookReplayOp[]) => {
    const values = new Map(cells);
    for (const op of ops) {
      if (op.method === 'editCells') {
        for (const edit of op.args[1]) values.set(`${op.args[0]}:${edit.row}:${edit.col}`, normalize(edit.input));
      }
      if (op.method === 'applyEdits') {
        for (const step of op.args[0].steps) {
          if (step.op !== 'setCellInputs') continue;
          const sheet = Number(step.target.sheetId.split(':')[1]);
          const start = step.target.range.kind === 'rowCol' ? step.target.range.start : { row: 0, col: 0 };
          step.inputs.forEach((row, dr) => row.forEach((input, dc) =>
            values.set(`${sheet}:${start.row + dr}:${start.col + dc}`, normalize(input))));
        }
      }
      if (op.method !== 'editCell') continue;
      if (op.args[3].startsWith('=') && new TextEncoder().encode(op.args[3].slice(1)).byteLength > 32768) {
        throw new Error('Formula exceeds the length limit');
      }
      values.set(`${op.args[0]}:${op.args[1]}:${op.args[2]}`, normalize(op.args[3]));
    }
    return { sheet, viewport, version: `v${version}`, epoch: 0, sequence,
      mergedRanges: [], displayList: display('preview', values) };
  });
  workbookSessionInternals.set(session, { replay, editPeerAttached: false, preview,
    readProposals: async () => ({ ok: true, version: `v${version}`, proposals: [] }),
    cellInput: async (sheet, row, col) => workerCells.get(`${sheet}:${row}:${col}`) ?? '' });
  if (!realFacade) workbookEditPeerInternals.set(edits, {
    fail: () => {},
    whenAcknowledged: async () => {},
    applyQueuedOp: (op) => {
      if (op.method === 'applyEdits') return editMethods.applyEdits(op.args[0]);
      if (op.method === 'editCell') return editMethods.editCell(...op.args);
      if (op.method === 'editCells') return editMethods.editCells(...op.args);
      if (op.method === 'fillRange') return editMethods.fillRange(...op.args);
      if (op.method === 'resizeChart') return editMethods.resizeChart(...op.args);
      throw new Error('Unexpected mock operation');
    },
    applyRecoveryOp: (op) => {
      if (op.method === 'editCell') return xlsxWorker.createWorkbookRecoveryMutators(edits).editCell(...op.args);
      if (op.method === 'editCells') return peerMethods.editCells(...op.args);
      if (op.method === 'fillRange') return editMethods.fillRange(...op.args);
      if (op.method === 'resizeChart') return peerMethods.resizeChart(...op.args);
      throw new Error('Unexpected mock recovery operation');
    },
  });
  let attached: WorkbookEditPeer | null = null;
  const attach = spyOn(editableWorkbookSessionBackend, 'attach').mockImplementation((options) => {
    attached = realFacade ? xlsxWorker.createWorkbookEditPeer(options) : edits;
    return attached;
  });
  restorers.push(() => open.mockRestore(), () => hydrate.mockRestore(), () => attach.mockRestore());
  return { log, cells, charts, hidden, peer, peerMethods, edits, editMethods, session, sessionSave, sessionMethods, open, hydrate, replay, preview,
    get attached() { return attached; },
    fail(error = new SessionFailure('crash', 'Worker stopped')) {
      failure = error;
      for (const listener of [...failureListeners]) listener(error);
      return error;
    } };
}

function promisedClipboard(completion?: Promise<void>) {
  const originalItem = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
  const originalWrite = Object.getOwnPropertyDescriptor(navigator.clipboard, 'write');
  class Item {
    constructor(readonly data: Record<string, Promise<Blob>>) {}
  }
  const payloads: Promise<Blob>[] = [];
  const writes: Promise<void>[] = [];
  const copied: string[] = [];
  const itemsWritten: Item[] = [];
  const write = mock((items: Item[]) => {
    itemsWritten.push(items[0]);
    const payload = items[0].data['text/plain'];
    payloads.push(payload);
    const writing = payload.then(async (blob) => {
      copied.push(await blob.text());
      if (completion) await completion;
    });
    void writing.catch(() => {});
    writes.push(writing);
    return writing;
  });
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: Item });
  Object.defineProperty(navigator.clipboard, 'write', { configurable: true, value: write });
  restorers.push(() => {
    if (originalItem) Object.defineProperty(globalThis, 'ClipboardItem', originalItem);
    else Reflect.deleteProperty(globalThis, 'ClipboardItem');
    if (originalWrite) Object.defineProperty(navigator.clipboard, 'write', originalWrite);
    else Reflect.deleteProperty(navigator.clipboard, 'write');
  });
  return { write, payloads, writes, copied, itemsWritten };
}

async function pasteWritten(scroll: HTMLElement, clipboard: ReturnType<typeof promisedClipboard>, index = 0) {
  const { data } = clipboard.itemsWritten[index];
  pasteCells(fireEvent, scroll, await (await data['text/plain']).text(), await (await data['text/html']).text());
}

function textClipboard() {
  const original = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
  Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: undefined });
  restorers.push(() => {
    if (original) Object.defineProperty(globalThis, 'ClipboardItem', original);
    else Reflect.deleteProperty(globalThis, 'ClipboardItem');
  });
  const writing = deferred<void>();
  const writeText = mock((_text: string) => writing.promise);
  const write = mock(() => Promise.resolve());
  replaceClipboard('writeText', writeText);
  replaceClipboard('write', write);
  return { writing, writeText, write };
}

async function opened() {
  if (animationFrames.size === 0) {
    await getConfig().asyncWrapper(() => new Promise<void>((resolve) => frameRequests.push(resolve)));
  }
  await tick();
}

beforeEach(() => {
  const originalCanvas = Object.getOwnPropertyDescriptor(globalThis, 'OffscreenCanvas');
  Object.defineProperty(globalThis, 'OffscreenCanvas', { configurable: true, writable: true, value: class {} });
  restorers.push(() => {
    if (originalCanvas) Object.defineProperty(globalThis, 'OffscreenCanvas', originalCanvas);
    else Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
  });
  const originalWorker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { configurable: true, writable: true, value: class {} });
  restorers.push(() => {
    if (originalWorker) Object.defineProperty(globalThis, 'Worker', originalWorker);
    else Reflect.deleteProperty(globalThis, 'Worker');
  });
  animationFrames = new Map(); frameRequests = []; painted = []; observers = [];
  const originalRaf = globalThis.requestAnimationFrame;
  const originalCancel = globalThis.cancelAnimationFrame;
  const originalResize = globalThis.ResizeObserver;
  globalThis.requestAnimationFrame = (callback) => {
    const id = ++nextAnimation; animationFrames.set(id, callback);
    for (const notify of frameRequests.splice(0)) notify();
    return id;
  };
  globalThis.cancelAnimationFrame = (id) => { animationFrames.delete(id); };
  globalThis.ResizeObserver = class {
    disconnect = mock(() => {});
    constructor() { observers.push(this); }
    observe() {}
    unobserve() {}
  } as unknown as typeof ResizeObserver;
  restorers.push(() => {
    globalThis.requestAnimationFrame = originalRaf; globalThis.cancelAnimationFrame = originalCancel;
    globalThis.ResizeObserver = originalResize;
  });
  for (const [name, value] of [['clientWidth', 800], ['clientHeight', 600]] as const) {
    const original = Object.getOwnPropertyDescriptor(HTMLElement.prototype, name);
    Object.defineProperty(HTMLElement.prototype, name, { configurable: true, get: () => value });
    restorers.push(() => {
      if (original) Object.defineProperty(HTMLElement.prototype, name, original);
      else Reflect.deleteProperty(HTMLElement.prototype, name);
    });
  }
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function (this: HTMLCanvasElement) {
    return { canvas: this } as unknown as CanvasRenderingContext2D;
  } as unknown as HTMLCanvasElement['getContext']);
  const paint = spyOn(xlsx, 'paintDisplayList').mockImplementation((_context, list) => { painted.push(list); });
  const local = spyOn(xlsx, 'openWorkbook').mockImplementation(() => { throw new Error('Local open forbidden'); });
  const init = spyOn(xlsx, 'initWasm').mockRejectedValue(new Error('Local wasm forbidden'));
  const proposals = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(false);
  restorers.push(() => context.mockRestore(), () => paint.mockRestore(), () => local.mockRestore(),
    () => init.mockRestore(), () => proposals.mockRestore());
});
afterEach(async () => {
  cleanup();
  await advance();
  for (const restore of restorers.reverse()) restore();
  restorers.length = 0;
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

function peerlessHarness(toolbarCommands = false, workerCommands = false, defaultToolbar = false) {
  const listeners = new Set<(ack: xlsxWorker.WorkbookAck) => void>();
  const failures = new Set<Parameters<WorkbookSession['onFailure']>[0]>();
  const sent: PeerlessWorkerCommand[] = [];
  const commandWaiters = new Map<number, ReturnType<typeof deferred<PeerlessWorkerCommand>>>();
  const commandAt = (index: number) => {
    if (sent[index]) return Promise.resolve(sent[index]);
    let waiter = commandWaiters.get(index);
    if (!waiter) { waiter = deferred<PeerlessWorkerCommand>(); commandWaiters.set(index, waiter); }
    return waiter.promise;
  };
  const replies = new Map<number, ReturnType<typeof deferred<xlsxWorker.CommandStatus>>>();
  const presentations: { seq: number; resolve(): void }[] = [];
  const cells = new Map<string, string>([['0:0:0', 'initial']]);
  const charts: xlsx.ChartRegion[] = [];
  const pictures: xlsx.PictureRegion[] = [];
  const hidden = { rows: [] as [number, number][], cols: [] as [number, number][] };
  let throughSeq = 0;
  let failure: SessionFailure | undefined;
  const confirmedBasis = { epoch: 1, version: 'v1' };
  let presentedThroughSeq = 0;
  let selection: xlsxWorker.WorkbookCommandSelection | undefined;
  let editState: Partial<xlsxWorker.WorkbookEditState> = {
    formatting: { ...PLAIN_FORMATTING }, formattingAvailable: true, selectionEditable: true,
    canUndo: true, canRedo: true, readOnly: false, mergedRanges: [], activeSheet: 0,
    sheets: [{ id: 'sheet:0', index: 0, name: 'First' }, { id: 'sheet:1', index: 1, name: 'Second' }],
  };
  const display = (viewport?: xlsx.Viewport): DisplayList => ({ width: 800, height: 600, charts, ...pictures.length && { pictures: [...pictures] },
    grid: { startRow: Math.floor((viewport?.y ?? 0) / 24), startCol: 0,
      hiddenRowSpans: hidden.rows, hiddenColSpans: hidden.cols,
      rowIndices: Array.from({ length: 8 }, (_, index) => Math.floor((viewport?.y ?? 0) / 24) + index)
        .filter((row) => !hidden.rows.some(([start, end]) => row >= start && row <= end)).slice(0, 4),
      colIndices: Array.from({ length: 6 }, (_, col) => col)
        .filter((col) => !hidden.cols.some(([start, end]) => col >= start && col <= end)).slice(0, 3),
      rowOffsets: [0, 24, 48, 72, 96], colOffsets: [0, 96, 192, 288] },
    commands: [...cells].map(([key, text]) => {
      const [, row, col] = key.split(':').map(Number);
      return { op: 'text' as const, text, x: col * 96 + 8, y: row * 24 + 18, fontSize: 11, color: '#000000' };
    }),
  });
  const sheetView = mock(async (sheet: number): Promise<xlsx.WorkbookSheetView> => ({
    sheet, version: 'v1', contentWidth: 4000, contentHeight: 6000, frozenRows: 0, frozenCols: 0,
    frozenWidth: 0, frozenHeight: 0, initialScrollX: 0, initialScrollY: 0,
  }));
  const selectionData = mock<WorkbookSession['call']['selectionData']>(async () => ({ edge: null, region: null }));
  const cellInputs = mock(async (sheet: number, a1: string) => {
    const [, column, row] = /^([A-Z]+)(\d+)/.exec(a1)!;
    const col = [...column].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0) - 1;
    return { sheet, version: `v${version}`,
      cells: [[{ a1, input: cells.get(`${sheet}:${Number(row) - 1}:${col}`) ?? '', isFormula: false }]],
    };
  });
  const cellGeometry = mock(async (sheet: number, row: number, col: number): Promise<xlsx.WorkbookCellGeometry> => ({
    sheet, version: 'v1', rect: { x: col * 96, y: row * 24, w: 96, h: 24 },
    scrollPosition: { x: col * 96, y: row * 24 },
  }));
  const frame = mock(async (viewport: xlsx.Viewport, options?: { sheet?: number }) => ({
    displayList: display(viewport), viewport, sheet: options?.sheet ?? 0, sequence: 100 + throughSeq,
    version: `v${version}`, epoch: 1,
  }));
  const session: WorkbookSession = {
    ...testSessionCommands(),
    confirmedBasis,
    state: { format: 'xlsx', stage: 'ready', version: 0, dirty: false, activeSheet: 0, sheets: editState.sheets! },
    // As the real session: read-only from the moment it failed.
    get editState() { return failure ? { ...editState, readOnly: true } : editState; }, get selection() { return selection; },
    get failure() { return failure; },
    get throughSeq() { return throughSeq; }, get presentedThroughSeq() { return presentedThroughSeq; },
    call: { sheets: async () => editState.sheets, sheetView, cellInputs, cellGeometry, selectionData, frame } as unknown as WorkbookSession['call'],
    submit: mock(async (command: xlsxWorker.WorkbookCommand) => {
      sent.push(command);
      commandWaiters.get(sent.length - 1)?.resolve(command);
      const reply = deferred<xlsxWorker.CommandStatus>();
      replies.set(command.seq, reply);
      return reply.promise;
    }),
    onAck: (listener) => { listeners.add(listener); return () => { listeners.delete(listener); }; },
    on: () => () => {}, onFailure: (listener) => { failures.add(listener); return () => { failures.delete(listener); }; },
    save: mock(async () => new Uint8Array([8, 9])),
    saveWithWarnings: mock(async () => ({ bytes: new Uint8Array([8, 9]), warnings: [] })), dispose: mock(async () => {}),
    markPresented: mock((paint) => {
      presentedThroughSeq = Math.max(presentedThroughSeq, paint.coversThroughSeq);
      for (const pending of presentations.splice(0)) {
        if (pending.seq <= presentedThroughSeq) pending.resolve();
        else presentations.push(pending);
      }
      return true;
    }),
    whenPresented: mock(async (seq = throughSeq) => {
      if (seq > presentedThroughSeq) await new Promise<void>((resolve) => presentations.push({ seq, resolve }));
    }),
  };
  const open = spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async () => { failure = undefined; return session; });
  const hydrate = spyOn(editableWorkbookSessionBackend, 'hydrate').mockImplementation(() => { throw new Error('Peer forbidden'); });
  const attach = spyOn(editableWorkbookSessionBackend, 'attach').mockImplementation(() => { throw new Error('Edit peer forbidden'); });
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    save() {}, restore() {}, setTransform() {}, beginPath() {}, rect() {}, clip() {},
  } as unknown as CanvasRenderingContext2D);
  restorers.push(() => open.mockRestore(), () => hydrate.mockRestore(), () => attach.mockRestore(), () => context.mockRestore());
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  const renderCount = mock(() => {});
  let commands!: XlsxCommandStore;
  function Chrome() {
    commands = useXlsxCommands();
    return <EditorToolbar mode="commands">
      {toolbarCommands && <EditorToolbar.Toolbar />}
      <EditorToolbar.FormulaBar />
    </EditorToolbar>;
  }
  const mount = async (onSave?: (bytes: Uint8Array) => void, readOnly = false, hostProps: Partial<Omit<XlsxAsyncEditorProps, 'file'>> = {}) => {
    editState = { ...editState, readOnly };
    const view = render(<Profiler id="peerless" onRender={renderCount}>
      <XlsxWorkerEditor backend="peerless" file={file} readOnly={readOnly} toolbar={defaultToolbar ? undefined : <Chrome />} onReady={ready} onSave={onSave} {...hostProps} />
    </Profiler>);
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    return view;
  };
  const push = (ack: xlsxWorker.WorkbookAck) => {
    throughSeq = Math.max(throughSeq, ack.throughSeq);
    confirmedBasis.version = ack.version;
    editState = { ...editState, ...ack.editState };
    if (ack.selection) selection = ack.selection;
    for (const listener of listeners) listener(ack);
    for (const status of ack.statuses) replies.get(status.seq)?.resolve(status);
  };
  let version = 1;
  const workbook = {
    sheetCount: () => 2,
    sheetInfo: () => ({ sheetIds: ['sheet:0', 'sheet:1'], sheetNames: ['First', 'Second'], activeSheet: 0 }),
    version: () => `v${version}`,
    historyState: () => ({ canUndo: version > 1, canRedo: false, undoDepth: version - 1, redoDepth: 0 }),
    validateEdits: () => ({ ok: true, version: `v${version}` }),
    readCells: () => ({ ok: true, sheets: [{ editable: true }, { editable: true }] }),
    selectionFormatting: () => PLAIN_FORMATTING,
    mergedRanges: () => [], calculationStatus: () => ({ limitedCells: [] }),
    editCell: (sheet: number, row: number, col: number, input: string) => {
      cells.set(`${sheet}:${row}:${col}`, input);
      version++;
      return { applied: true };
    },
    editCells: (sheet: number, edits: xlsx.CellInputEdit[]) => {
      for (const cell of edits) cells.set(`${sheet}:${cell.row}:${cell.col}`, cell.input);
      version++;
      return { applied: true };
    },
  } as unknown as WorkbookHandle;
  const commandState = createWorkbookCommandState(session.commandIdentity, session.confirmedBasis,
    { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } }, ['sheet:0', 'sheet:1']);
  const ack = (command: PeerlessWorkerCommand, options: {
    status?: xlsxWorker.CommandStatus['status']; paint?: boolean; result?: unknown; selection?: xlsxWorker.WorkbookCommandSelection;
  } = {}) => {
    const { frame: _wireFrame, ...applied } = workerCommands ? applyWorkbookCommand(workbook, commandState, command) : {};
    const reading = command.kind === 'select' || command.kind === 'applyOps' && 'toolbar' in command.payload &&
      (command.payload.toolbar.id === 'paintFormat' || command.payload.toolbar.id === 'refreshProposals');
    const status = { seq: command.seq, status: options.status ?? 'applied', committed: !reading,
      ...(options.status === 'refused' ? { reason: 'invalid-step' } : {}),
      result: options.result ?? (command.kind === 'applyUpdate' ? { remoteUpdate: true, proposals: [] } : undefined) };
    if (status.status === 'applied' && command.kind === 'editCell') {
      const [sheet, row, col, text] = command.payload.args;
      cells.set(`${sheet}:${row}:${col}`, text);
      if (!workerCommands && command.seq > throughSeq) version++;
    }
    if (status.status === 'applied' && command.kind === 'applyUpdate') {
      cells.set('0:0:0', new TextDecoder().decode(command.payload.update));
      version++;
    }
    if (!workerCommands && status.status === 'applied' && command.seq > throughSeq &&
      (command.kind === 'undo' || command.kind === 'redo')) version++;
    const request = command.frame;
    push({ throughSeq: command.seq, version: `v${version}`, statuses: [status], ...applied,
      ...(options.selection ? { selection: options.selection } : {}),
      ...(options.paint && request ? { frame: {
        ...session.commandIdentity, coversThroughSeq: command.seq,
        requestGeneration: request.requestGeneration ?? request.generation,
        zoom: request.zoom, dpr: request.dpr, sheet: request.sheet, viewport: request.viewport,
        displayList: display(request.viewport), sequence: 100 + command.seq, epoch: 1, version: `v${version}`,
      } } : {}),
    });
  };
  const replace = (view: ReturnType<typeof render>, replacement = new Uint8Array([4]),
    hostProps: Partial<Omit<XlsxAsyncEditorProps, 'file'>> = {}) => view.rerender(
    <Profiler id="peerless" onRender={renderCount}>
      <XlsxWorkerEditor backend="peerless" file={replacement} toolbar={<Chrome />} onReady={ready} {...hostProps} />
    </Profiler>);
  const asyncEditor = (props: Partial<XlsxAsyncEditorProps> = {}) => (
    <XlsxEditor file={file} toolbar={<Chrome />} {...props} />
  );
  const setReadOnly = (view: ReturnType<typeof render>, readOnly: boolean) => view.rerender(
    <Profiler id="peerless" onRender={renderCount}>
      <XlsxWorkerEditor backend="peerless" file={file} readOnly={readOnly} toolbar={<Chrome />} onReady={ready} />
    </Profiler>);
  const fail = (error: SessionFailure) => { failure = error; for (const listener of [...failures]) listener(error); };
  return { mount, replace, asyncEditor, setReadOnly, fail, ready, open, sent, commandAt, ack, push, session, frame, sheetView, cellInputs, cellGeometry, selectionData, hydrate, attach, cells, charts, pictures, hidden,
    renderCount, commands: () => commands };
}

describe('worker editor font props', () => {
  const regular = { family: 'Calibri', bold: false, italic: false };
  const bold = { ...regular, bold: true };
  const cjk = { family: 'MS Gothic', bold: false, italic: false };
  const bytes = Uint8Array.of(9, 8, 7);
  const png = new TextEncoder().encode('png');
  const pngTarget = { sheet: 0, range: 'A1' } as const;
  const lastPaint = () => painted[painted.length - 1]!;

  function fakeFontBrowser(load: (face: { bytes: ArrayBuffer }) => Promise<void> = async () => {}) {
    class Face {
      constructor(readonly family: string, readonly bytes: ArrayBuffer, readonly descriptors: FontFaceDescriptors) {}
      get weight() { return this.descriptors.weight; }
      get style() { return this.descriptors.style; }
      async load() { await load(this); return this; }
    }
    const installed = new Set<Face>();
    const fontSet = Object.assign(installed, {
      load: async (font: string) => [...installed].filter(({ family }) => font.includes(`"${family}"`)),
    });
    const textPaints: { text: string; font: string }[] = [];
    const context = new Proxy({ font: '' }, {
      get: (target, key) => key === 'measureText' ? (value: string) => ({ width: value.length })
        : key === 'fillText' ? (text: string) => textPaints.push({ text, font: target.font })
          : Reflect.get(target, key) ?? (() => {}),
    });
    const canvasContext = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(context as CanvasRenderingContext2D);
    restorers.push(() => canvasContext.mockRestore());
    class Canvas {
      getContext() { return context; }
      async convertToBlob() { return new Blob(['png'], { type: 'image/png' }); }
    }
    for (const [target, key, value] of [
      [document, 'fonts', fontSet], [globalThis, 'FontFace', Face], [globalThis, 'OffscreenCanvas', Canvas],
    ] as const) {
      const property = Object.getOwnPropertyDescriptor(target, key);
      Object.defineProperty(target, key, { configurable: true, value });
      restorers.push(() => {
        if (property) Object.defineProperty(target, key, property);
        else Reflect.deleteProperty(target, key);
      });
    }
    const fetch = spyOnFontFetch(async (url) => {
      throw new Error(`Unexpected font fetch: ${String(url)}`);
    });
    restorers.push(() => fetch.mockRestore());
    return { fetch, installed, textPaints };
  }

  function workbookFonts(host: ReturnType<typeof peerlessHarness>, requests = [regular]) {
    const list: DisplayList = { width: 120, height: 48, commands: requests.map((font, index) => ({
      op: 'text' as const, text: 'Example', x: 8, y: 12 + index * 12, fontSize: 11, color: '#000000',
      fontFamily: font.family, bold: font.bold, italic: font.italic,
    })) };
    const frame = host.frame.getMockImplementation()!;
    host.frame.mockImplementation(async (...args) => ({ ...await frame(...args), displayList: list }));
    const renderPng = mock<WorkbookSession['call']['renderPng']>(async () => png);
    const renderPngFonts = mock<WorkbookSession['call']['renderPngFonts']>(async () => requests);
    Object.assign(host.session.call, {
      decodeFontFace: mock(async () => { throw new Error('Unexpected font pack decode'); }),
      renderPngFonts, renderPng,
    });
    return { list, renderPng, renderPngFonts };
  }

  function bundledFonts(cjkAlias?: string) {
    const normal = { family: 'Carlito', weight: 400, style: 'normal', file: 'Carlito-Regular.ttf.zst', byteLength: 3 } as const;
    const heavy = { ...normal, weight: 700, file: 'Carlito-Bold.ttf.zst' } as const;
    const japanese = { ...normal, family: 'Noto Sans JP', file: 'NotoSansJP-Regular.otf.zst', script: 'cjk-jp' } as const;
    const load = mock(async () => bytes.slice().buffer);
    const resolve = mock((family: string, _bold?: boolean, _italic?: boolean) =>
      family === 'Calibri' || family === 'MS Gothic' || family === cjkAlias ? load : undefined);
    const create = mock((_options?: unknown): FontProvider => ({
      resolve, resolveFamily: () => undefined, resolveScriptFallback: () => undefined, resolveLastResort: () => load,
    }));
    const preload = mock<typeof fontCore.loadBundledFontBytes>(async () => load());
    const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({
      ...fontCore, BUNDLED_FONTS: [normal, heavy, japanese],
      createFontProvider: create, loadBundledFontBytes: preload,
      resolveMetricCompatFace: (family, isBold) => family === 'Calibri' ? isBold ? heavy : normal
        : family === 'MS Gothic' || family === cjkAlias ? japanese : undefined,
      resolveBundledFamilyFace: () => undefined,
      resolveScriptFallbackFace: () => undefined,
    });
    restorers.push(() => module.mockRestore());
    return { create, resolve, preload };
  }

  function realCanvas() {
    const painter = spyOn(xlsx, 'paintDisplayList').mockImplementation((...args) => {
      painted.push(args[1]);
      paintWorkbookCanvas(...args);
    });
    restorers.push(() => painter.mockRestore());
  }

  function renderWithEngine(list: DisplayList, renderPng: ReturnType<typeof workbookFonts>['renderPng']) {
    const doc = { pngDisplayListJson: () => JSON.stringify(list), rangePngDisplayListJson: () => JSON.stringify(list) };
    renderPng.mockImplementation((target, options = {}) =>
      engineRenderPng({ doc, onSheet: (_, read) => read() }, resolvePngTarget(target, options, ['First']), options));
  }

  function providerFor(resolve: FontProvider['resolve'],
    resolveScriptFallback: FontProvider['resolveScriptFallback'] = () => undefined): FontProvider {
    return { resolve, resolveScriptFallback, resolveFamily: () => undefined,
      resolveLastResort: () => async () => { throw new Error('No last-resort face in fixture'); } };
  }

  async function readyEditor(host: ReturnType<typeof peerlessHarness>, props: Partial<XlsxAsyncEditorProps>) {
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    render(host.asyncEditor({ ...props, onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    return ready.mock.calls[0]![0];
  }

  it('lets explicit bundled aliases beat configured defaults and yields to fontSource with one warning', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    const source = bundledFonts();
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    configureFonts({ fontSource: 'backstop' });
    restorers.push(() => warn.mockRestore(), () => configureFonts({ fontSource: 'bundled' }));
    const { renderPng } = workbookFonts(host);
    const api = await readyEditor(host, { defaultFonts: true, fontSource: 'backstop' });
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual([]);
    cleanup();
    const bundledApi = await readyEditor(host, { defaultFonts: true });
    await bundledApi.renderPng(pngTarget);
    expect(renderPng.mock.calls[1]?.[1]?.fonts).toEqual([{ ...regular, bytes }]);
    expect(source.resolve).toHaveBeenCalledWith(regular.family, false, false);
    expect(warn.mock.calls.filter(([message]) => String(message).includes('defaultFonts'))).toEqual([
      [expect.stringContaining('fontSource wins')],
    ]);
  });

  for (const implicit of [false, true]) {
    it.skipIf(engineKind === 'native')(`paints and exports without a font request after selecting backstop (${implicit ? 'alias with font options' : 'explicit'})`, async () => {
      const host = peerlessHarness();
      const browser = fakeFontBrowser();
      realCanvas();
      const { list, renderPng, renderPngFonts } = workbookFonts(host);
      renderPngFonts.mockResolvedValue(implicit ? [regular] : []);
      const defaultLoad = spyOn(fontCore, 'loadBundledFontBytes').mockImplementation(async () => {
        await fetch('https://fonts.example/bundled.ttf');
        return bytes.slice().buffer;
      });
      const installed = spyOn(fontCore, 'bundledFaceInstalled').mockResolvedValue(true);
      restorers.push(() => defaultLoad.mockRestore(), () => installed.mockRestore());
      renderWithEngine(list, renderPng);
      const onReady = mock((_api: XlsxAsyncEditorApi) => {});
      render(host.asyncEditor(implicit ? { defaultFonts: false, fonts: [], onReady } : { fontSource: 'backstop', onReady }));
      await opened();
      await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
      expect(host.open).toHaveBeenCalledTimes(1);
      expect(lastPaint().commands).toEqual(list.commands);
      expect(browser.textPaints.map(({ text }) => text)).toContain('Example');
      const before = browser.textPaints.length;
      await expect(onReady.mock.calls[0]![0].renderPng(pngTarget)).resolves.toEqual(png);
      expect(browser.textPaints.slice(before).map(({ text }) => text)).toContain('Example');
      expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual([]);
      expect(browser.fetch).not.toHaveBeenCalled();
      expect(browser.installed.size).toBe(0);
    });
  }

  for (const props of [
    { fontSource: 'bundled' },
    { defaultFonts: true },
    { fontSource: { bundled: { packs: ['latin'], baseUrl: 'https://fonts.example/packs/' } } },
  ] satisfies Partial<XlsxAsyncEditorProps>[]) {
    it(`selects the bundled faces for ${JSON.stringify(props)}`, async () => {
      fakeFontBrowser();
      const source = bundledFonts();
      const host = peerlessHarness();
      const { renderPng } = workbookFonts(host, [regular, cjk]);
      const api = await readyEditor(host, props);
      await expect(api.renderPng({ sheet: 0, range: 'A1' })).resolves.toEqual(png);
      const limited = typeof props.fontSource === 'object';
      expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual(
        (limited ? [regular] : [regular, cjk]).map((font) => ({ ...font, bytes })),
      );
      expect(source.create).toHaveBeenCalled();
      if (limited) expect(source.create.mock.calls[0]?.[0]).toEqual({
        fontSource: { bundled: { baseUrl: 'https://fonts.example/packs/' } },
      });
      expect(source.preload).not.toHaveBeenCalled();
    });
  }

  it('uses Google for canvas and leaves PNG faces to the worker', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const source = bundledFonts();
    const { list, renderPng, renderPngFonts } = workbookFonts(host);
    (list.commands[0] as xlsx.TextCmd).text = 'Example ภาษาไทย';
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    const remoteFontSlices = mock<typeof import('@betteroffice/fonts/remote')['remoteFontSlices']>(async () => [{
      family: 'Google fixture', weight: '400', style: 'normal', unicodeRange: 'U+0-7F', sources: [],
    }]);
    const fetchRemoteFontSlices = mock(async () => [bytes.slice().buffer]);
    const remote = spyOn(xlsxDefaultFontManager, 'loadRemote').mockResolvedValue({
      ...await import('@betteroffice/fonts/remote'), remoteFontSlices, fetchRemoteFontSlices,
    });
    restorers.push(() => warn.mockRestore(), () => remote.mockRestore());
    const api = await readyEditor(host, { fontSource: 'google', remoteFonts: 'off' });
    await waitFor(() => expect(remoteFontSlices.mock.calls[0]?.[2]).toMatchObject({ provider: 'google' }));
    await waitFor(() => expect(browser.installed.size).toBe(1));
    await advance();
    expect(lastPaint().commands[0]).toMatchObject({ cssFontFamily: expect.stringContaining([...browser.installed][0]!.family) });
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toBeUndefined();
    renderPngFonts.mockResolvedValue([]);
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[1]?.[1]?.fonts).toBeUndefined();
    expect(fetchRemoteFontSlices).toHaveBeenCalledTimes(1);
    expect(source.create).not.toHaveBeenCalled();
    expect(warn.mock.calls.filter(([message]) => String(message).includes('remoteFonts'))).toHaveLength(1);
  });

  it('exports only the requested app face with the Google source, as before', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    const source = bundledFonts('fangsong');
    const arial = { ...regular, family: 'Arial' };
    const appBytes = Uint8Array.of(1, 2, 3);
    const { renderPng, renderPngFonts } = workbookFonts(host, [arial, regular, { ...regular, family: 'fangsong' }]);
    const remote = spyOn(xlsxDefaultFontManager, 'loadRemote').mockResolvedValue({
      ...await import('@betteroffice/fonts/remote'), remoteFontSlices: async () => [],
    });
    restorers.push(() => remote.mockRestore());
    const api = await readyEditor(host, { fontSource: 'google', fonts: [{ family: arial.family, data: appBytes }] });

    await expect(api.renderPng(pngTarget)).resolves.toEqual(png);
    expect(renderPng.mock.lastCall?.[1]?.fonts).toEqual([{ ...arial, bytes: appBytes }]);
    expect(source.resolve).not.toHaveBeenCalled();

    renderPngFonts.mockResolvedValue([regular]);
    await expect(api.renderPng(pngTarget)).resolves.toEqual(png);
    expect(renderPng.mock.lastCall?.[1]?.fonts).toBeUndefined();
  });

  it('resolves a custom provider on the host for both canvas and PNG', async () => {
    const browser = fakeFontBrowser();
    const host = peerlessHarness();
    const { renderPng } = workbookFonts(host);
    const load = mock(async () => bytes.slice().buffer);
    const provider: FontProvider = {
      resolve: mock(() => load), resolveFamily: () => undefined, resolveScriptFallback: () => undefined,
      resolveLastResort: () => load,
    };
    const api = await readyEditor(host, { fontSource: provider });
    await waitFor(() => expect(browser.installed.size).toBe(1));
    await expect(api.renderPng({ sheet: 0, range: 'A1' })).resolves.toEqual(png);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual([{ ...regular, bytes }]);
    expect(provider.resolve).toHaveBeenCalledWith('Calibri', false, false);
    const { signal: _signal, ...openOptions } = host.open.mock.calls[0]?.[1] ?? {};
    expect(() => structuredClone(openOptions)).not.toThrow();
    expect(() => structuredClone(renderPng.mock.calls[0]?.[1])).not.toThrow();
    expect(browser.fetch).not.toHaveBeenCalled();
  });

  it('awaits both app registrations before painting and supplies their bytes alongside the source Bold in PNG', async () => {
    const gate = deferred<void>();
    const loading = mock(async ({ bytes: contents }: { bytes: ArrayBuffer }) => {
      if (new Uint8Array(contents)[0] === 2) await gate.promise;
    });
    const browser = fakeFontBrowser(loading);
    browser.fetch.mockResolvedValue(new Response(Uint8Array.of(2)));
    const source = bundledFonts();
    const host = peerlessHarness();
    const italic = { family: 'Brand Serif', bold: false, italic: true };
    const { renderPng } = workbookFonts(host, [regular, bold, italic]);
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const data = Uint8Array.of(0, 1, 0).subarray(1, 2);
    render(host.asyncEditor({ onReady: ready, fonts: [
      { family: ' calibri ', data },
      { family: italic.family, style: 'italic', src: new URL('https://fonts.example/brand.ttf') },
    ] }));
    try {
      await waitFor(() => expect(loading).toHaveBeenCalledTimes(2));
      expect(painted).toHaveLength(0);
      expect(ready).not.toHaveBeenCalled();
      data[0] = 4;
      await act(async () => gate.resolve());
      await opened();
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
      const [paintedRegular, paintedBold, paintedItalic] = painted[0]!.commands as (xlsx.TextCmd & { cssFontFamily?: string })[];
      expect(paintedRegular.cssFontFamily).toContain([...browser.installed].find((face) => new Uint8Array(face.bytes)[0] === 1)!.family);
      expect(paintedBold.cssFontFamily).toBeUndefined();
      expect(paintedItalic.cssFontFamily).toContain([...browser.installed].find((face) => new Uint8Array(face.bytes)[0] === 2)!.family);
      const api = ready.mock.calls[0]![0];
      await expect(api.renderPng({ sheet: 0, range: 'A1' })).resolves.toEqual(png);
      const fonts = renderPng.mock.calls[0]?.[1]?.fonts;
      expect(fonts).toHaveLength(3);
      expect(fonts).toEqual(expect.arrayContaining([
        { ...regular, bytes: Uint8Array.of(1) }, { ...italic, bytes: Uint8Array.of(2) }, { ...bold, bytes },
      ]));
      expect(source.resolve).toHaveBeenCalledWith('Calibri', true, false);
      expect(source.resolve).not.toHaveBeenCalledWith('Calibri', false, false);
      expect(browser.fetch).toHaveBeenCalledTimes(1);
    } finally { gate.resolve(); }
  });

  for (const fontLoading of ['on-demand', 'preload'] as const) {
    it(`uses ${fontLoading} for the selected packs and waits for app faces`, async () => {
      const browser = fakeFontBrowser();
      const source = bundledFonts();
      const host = peerlessHarness();
      workbookFonts(host, [regular]);
      const gate = deferred<void>();
      const ready = mock((_api: XlsxAsyncEditorApi) => {});
      source.preload.mockImplementation(async () => { await gate.promise; return bytes.slice().buffer; });
      render(host.asyncEditor({
        fontSource: { bundled: { packs: ['latin'] } }, fontLoading, onReady: ready,
        fonts: [{ family: 'Calibri', data: Uint8Array.of(1) }],
      }));
      try {
        if (fontLoading === 'preload') {
          await waitFor(() => expect(source.preload).toHaveBeenCalledTimes(1));
          expect(ready).not.toHaveBeenCalled();
          expect(painted).toHaveLength(0);
        }
        await act(async () => gate.resolve());
        await opened();
        await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
        expect(source.preload.mock.calls.map(([face]) => face.file)).toEqual(fontLoading === 'preload'
          ? ['Carlito-Regular.ttf.zst', 'Carlito-Bold.ttf.zst'] : []);
        expect([...browser.installed].some((face) => new Uint8Array(face.bytes)[0] === 1)).toBe(true);
      } finally { gate.resolve(); }
    });
  }

  it('uses explicit fonts for conflicts and warns once for the legacy hook', async () => {
    fakeFontBrowser();
    const source = bundledFonts();
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    restorers.push(() => warn.mockRestore());
    const loadFontFace = mock(async () => bytes.slice().buffer);
    for (let index = 0; index < 2; index++) {
      const host = peerlessHarness();
      const { renderPng } = workbookFonts(host);
      const api = await readyEditor(host, {
        fontSource: 'bundled', defaultFonts: false, fonts: [{ family: 'Different Family', data: bytes }], loadFontFace,
      });
      await api.renderPng({ sheet: 0, range: 'A1' });
      expect(renderPng.mock.calls[0]?.[1]?.fonts).toContainEqual({ ...regular, bytes });
      cleanup();
    }
    expect(loadFontFace).not.toHaveBeenCalled();
    expect(source.resolve).toHaveBeenCalledWith('Calibri', false, false);
    expect(warn.mock.calls.filter(([message]) => String(message).includes('loadFontFace'))).toHaveLength(1);
  });

  it('uses configured defaults with an explicit prop override', async () => {
    fakeFontBrowser();
    configureFonts({ fontSource: 'backstop', fonts: [{ family: 'Calibri', data: bytes }] });
    restorers.push(() => configureFonts({ fontSource: 'bundled', fontLoading: 'on-demand', fonts: [] }));
    const host = peerlessHarness();
    const { renderPng } = workbookFonts(host);
    const api = await readyEditor(host, { fonts: [] });
    await api.renderPng({ sheet: 0, range: 'A1' });
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual([]);
  });

  it('opens once across 50 parent rerenders with an inline font loader and configured defaults', async () => {
    configureFonts({ fontSource: 'backstop' });
    restorers.push(() => configureFonts({ fontSource: 'bundled' }));
    const host = peerlessHarness();
    fakeFontBrowser();
    workbookFonts(host);
    const backend = deferred<WorkbookSession>();
    host.open.mockReturnValue(backend.promise);
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    function Parent() {
      return host.asyncEditor({ loadFontFace: async () => null, onReady });
    }
    const view = render(<Parent />);
    await waitFor(() => expect(host.open).toHaveBeenCalledTimes(1));
    for (let index = 0; index < 50; index++) view.rerender(<Parent />);
    expect(host.open).toHaveBeenCalledTimes(1);
    await act(async () => backend.resolve(host.session));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
    expect(host.open).toHaveBeenCalledTimes(1);
  });

  it('keeps the opening font props after ready and warns once without refetching', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    restorers.push(() => warn.mockRestore());
    browser.fetch.mockResolvedValueOnce(new Response(bytes));
    const { renderPng } = workbookFonts(host);
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const source = providerFor(() => undefined);
    const view = render(host.asyncEditor({ fontSource: source, fonts: [{ family: regular.family, src: './first.ttf' }], onReady }));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
    const installed = [...browser.installed];
    view.rerender(host.asyncEditor({ fontSource: source, fonts: [{ family: regular.family, src: './second.ttf' }], onReady }));
    expect(warn).toHaveBeenCalledTimes(1);
    for (let index = 0; index < 4; index++) {
      view.rerender(host.asyncEditor({ fontSource: source, fonts: [{ family: regular.family, src: `./changed-${index}.ttf` }], onReady }));
      expect(warn).toHaveBeenCalledTimes(1);
    }
    await advance();
    await onReady.mock.calls[0]![0].renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual([{ ...regular, bytes }]);
    expect(browser.fetch.mock.calls.map(([url]) => url)).toEqual(['./first.ttf']);
    expect([...browser.installed]).toEqual(installed);
    expect(warn.mock.calls).toEqual([['font props are read when the workbook opens; reopen to change them']]);
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(onReady).toHaveBeenCalledTimes(1);
  });

  it('updates legacy defaultFonts, remoteFonts and an inline loadFontFace after open without warning', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    bundledFonts();
    workbookFonts(host);
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    const module = await import('../defaultFonts');
    const createDefaultFontPainter = mock(module.createDefaultFontPainter);
    const load = spyOn(defaultFontPainterModule, 'load').mockResolvedValue({ ...module, createDefaultFontPainter });
    restorers.push(() => warn.mockRestore(), () => load.mockRestore());
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ defaultFonts: false, remoteFonts: 'off', onReady }));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));

    view.rerender(host.asyncEditor({ defaultFonts: true, remoteFonts: 'off', onReady }));
    await waitFor(() => expect(createDefaultFontPainter.mock.lastCall?.[2]?.remoteFonts).toBe('off'));
    view.rerender(host.asyncEditor({ defaultFonts: false, remoteFonts: 'off', onReady }));
    expect(warn).not.toHaveBeenCalled();

    const loadFontFace = mock(async (_request: { family: string }) => bytes.slice().buffer);
    view.rerender(host.asyncEditor({ defaultFonts: true, remoteFonts: 'google', loadFontFace: (request) => loadFontFace(request), onReady }));
    await waitFor(() => expect(createDefaultFontPainter.mock.lastCall?.[2]?.remoteFonts).toBe('google'));
    await createDefaultFontPainter.mock.lastCall?.[2]?.loadFontFace?.(regular);
    expect(loadFontFace).toHaveBeenCalledWith(regular);
    expect(warn).not.toHaveBeenCalled();
    expect(host.open).toHaveBeenCalledTimes(1);
  });

  it('reads the deprecated font props at open when combined with the new font props or configureFonts', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    bundledFonts();
    workbookFonts(host);
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    const module = await import('../defaultFonts');
    const createDefaultFontPainter = mock(module.createDefaultFontPainter);
    const load = spyOn(defaultFontPainterModule, 'load').mockResolvedValue({ ...module, createDefaultFontPainter });
    restorers.push(() => warn.mockRestore(), () => load.mockRestore());

    for (const fontLoading of ['on-demand', undefined] as const) {
      if (fontLoading === undefined) {
        configureFonts({ fontSource: 'backstop' });
        restorers.push(() => configureFonts({ fontSource: 'bundled', fontLoading: 'on-demand', fonts: [] }));
      }
      host.open.mockClear();
      createDefaultFontPainter.mockClear();
      const onReady = mock((_api: XlsxAsyncEditorApi) => {});
      const props: Pick<XlsxAsyncEditorProps, 'fontLoading' | 'onReady'> =
        fontLoading === undefined ? { onReady } : { fontLoading, onReady };
      const view = render(host.asyncEditor({ ...props, remoteFonts: 'google' }));
      await opened();
      await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
      expect(createDefaultFontPainter).toHaveBeenCalledTimes(1);
      expect(createDefaultFontPainter.mock.lastCall?.[2]?.remoteFonts).toBe('google');

      view.rerender(host.asyncEditor({ ...props, remoteFonts: 'off' }));
      await advance();
      expect(host.open).toHaveBeenCalledTimes(1);
      expect(createDefaultFontPainter).toHaveBeenCalledTimes(1);
      expect(createDefaultFontPainter.mock.lastCall?.[2]?.remoteFonts).toBe('google');
      expect(warn).not.toHaveBeenCalled();

      const secondFile = new Uint8Array([4]);
      view.rerender(host.asyncEditor({ ...props, file: secondFile, remoteFonts: 'off' }));
      await waitFor(async () => { await tick(); expect(onReady).toHaveBeenCalledTimes(2); });
      expect(host.open).toHaveBeenCalledTimes(2);
      expect(host.open.mock.calls[1]?.[0]).toBe(secondFile);
      expect(createDefaultFontPainter).toHaveBeenCalledTimes(2);
      expect(createDefaultFontPainter.mock.lastCall?.[2]?.remoteFonts).toBe('off');
      expect(warn).not.toHaveBeenCalled();
      view.unmount();
    }
  });

  it('does not warn when configured defaults change after open', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    bundledFonts();
    workbookFonts(host);
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    restorers.push(() => warn.mockRestore());
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ onReady, fonts: [] }));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));

    configureFonts({ fontSource: 'backstop' });
    restorers.push(() => configureFonts({ fontSource: 'bundled', fontLoading: 'on-demand', fonts: [] }));
    for (const readOnly of [true, false, true]) view.rerender(host.asyncEditor({ onReady, fonts: [], readOnly }));
    await advance();
    expect(warn).not.toHaveBeenCalled();
    expect(host.open).toHaveBeenCalledTimes(1);
  });

  for (const production of [false, true]) {
    it(production ? 'does not warn about changed font props in production'
      : 'warns once per mounted editor when font props change without requesting more fonts', async () => {
      const host = peerlessHarness();
      const browser = fakeFontBrowser();
      const source = bundledFonts();
      workbookFonts(host);
      const decodeFontFace = spyOn(host.session.call, 'decodeFontFace').mockResolvedValue({
        font: bytes.slice().buffer, payload: bytes.slice().buffer,
      });
      browser.fetch.mockImplementation((async () => new Response(bytes)) as unknown as typeof fetch);
      source.resolve.mockReturnValue(mock(async () => {
        const response = await fetch('./Carlito-Regular.ttf.zst');
        const { font } = await host.session.call.decodeFontFace(await response.arrayBuffer(), { codec: 'zstd' });
        return font;
      }));
      const warn = spyOn(console, 'warn').mockImplementation(() => {});
      restorers.push(() => warn.mockRestore(), () => decodeFontFace.mockRestore());
      const onReady = mock((_api: XlsxAsyncEditorApi) => {});
      const props = { fontSource: 'bundled', onReady } as const;
      const view = render(host.asyncEditor({ ...props, fontLoading: 'on-demand' }));
      await opened();
      await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
      await waitFor(() => expect(browser.installed.size).toBe(1));
      const fontRequests = () => ({
        fetches: browser.fetch.mock.calls.length,
        decodes: decodeFontFace.mock.calls.length,
        preloads: source.preload.mock.calls.length,
      });
      const openingFontRequests = fontRequests();
      expect(openingFontRequests).toEqual({ fetches: 1, decodes: 1, preloads: 0 });
      expect(warn).not.toHaveBeenCalled();

      if (production) {
        const previous = process.env.NODE_ENV;
        process.env.NODE_ENV = 'production';
        restorers.push(() => {
          if (previous === undefined) delete process.env.NODE_ENV;
          else process.env.NODE_ENV = previous;
        });
      }
      view.rerender(host.asyncEditor({ ...props, fontLoading: 'preload' }));
      await advance();
      expect(warn).toHaveBeenCalledTimes(production ? 0 : 1);
      expect(fontRequests()).toEqual(openingFontRequests);
      expect(host.open).toHaveBeenCalledTimes(1);

      const secondFile = new Uint8Array([4]);
      view.rerender(host.asyncEditor({ ...props, file: secondFile, fontLoading: 'preload' }));
      await waitFor(async () => { await tick(); expect(onReady).toHaveBeenCalledTimes(2); });
      expect(host.open.mock.calls[1]?.[0]).toBe(secondFile);
      expect(source.preload).toHaveBeenCalledTimes(3);
      view.rerender(host.asyncEditor({ ...props, file: secondFile, fontLoading: 'preload', fonts: [{ family: regular.family, data: bytes }] }));
      await advance();
      expect(warn.mock.calls).toEqual(production ? [] : [['font props are read when the workbook opens; reopen to change them']]);
      expect(host.open).toHaveBeenCalledTimes(2);
    });
  }

  it('keeps main’s first paint, font requests and PNG faces without font options', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const source = bundledFonts();
    const { list, renderPng, renderPngFonts } = workbookFonts(host);
    const command = list.commands[0] as xlsx.TextCmd;
    command.runs = [{ start: 0, end: 3, fontFamily: cjk.family }];
    const module = await import('../defaultFonts');
    const gate = deferred<typeof module>();
    const load = spyOn(defaultFontPainterModule, 'load').mockReturnValue(gate.promise);
    restorers.push(() => load.mockRestore());
    try {
      const api = await readyEditor(host, {});
      expect(painted).toHaveLength(1);
      expect(lastPaint().commands).toEqual(list.commands);
      expect(source.create).not.toHaveBeenCalled();
      await act(async () => gate.resolve(module));
      await waitFor(() => expect(source.resolve).toHaveBeenCalledTimes(1));
      await advance();
      expect(source.resolve.mock.calls).toEqual([[regular.family, false, false]]);
      await api.renderPng(pngTarget);
      expect(renderPngFonts).toHaveBeenCalledTimes(1);
      expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual([{ ...regular, bytes }]);
      renderPngFonts.mockResolvedValue([]);
      await api.renderPng(pngTarget);
      expect(renderPng.mock.calls[1]?.[1]?.fonts).toBeUndefined();
      expect(source.resolve.mock.calls).toEqual([[regular.family, false, false], [regular.family, false, false]]);
      expect(browser.fetch).not.toHaveBeenCalled();
    } finally { gate.resolve(module); }
  });

  it('requests rich runs only through the host hook on the legacy route and through an explicit source', async () => {
    for (const explicit of [false, true]) {
      const host = peerlessHarness();
      fakeFontBrowser();
      const { list } = workbookFonts(host);
      (list.commands[0] as xlsx.TextCmd).runs = [{ start: 0, end: 3, fontFamily: cjk.family }];
      const loadFontFace = mock(async (_request: { family: string }) => bytes.slice().buffer);
      const resolve = mock(() => async () => bytes.slice().buffer);
      await readyEditor(host, explicit ? { fontSource: providerFor(resolve) } : { loadFontFace });
      if (explicit) await waitFor(() => expect(resolve).toHaveBeenCalledWith(cjk.family, false, false));
      else await waitFor(() => expect(loadFontFace).toHaveBeenCalledWith(cjk));
      cleanup();
    }
  });

  it('keeps main’s PNG handoff for a host using only defaultFonts={false}', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    const source = bundledFonts();
    const { renderPng } = workbookFonts(host);
    const api = await readyEditor(host, { defaultFonts: false });
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toBeUndefined();
    expect(source.create).not.toHaveBeenCalled();
  });

  it('opens with legacy remoteFonts that serialize through toJSON', async () => {
    const host = peerlessHarness();
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const onError = mock((_error: Error) => {});
    const cssUrl = 'https://fonts.example.test/x.css';
    const remoteFonts = {
      cssUrl,
      toJSON() { return { cssUrl }; },
      get unexpected() { throw new Error('Unexpected remoteFonts getter'); },
    } as unknown as XlsxAsyncEditorProps['remoteFonts'];
    const view = render(host.asyncEditor({ remoteFonts, onReady, onError }));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(onError).not.toHaveBeenCalled();
    expect(view.queryByTestId('xlsx-error')).toBeNull();
  });

  it('finishes the first open with its original fonts when a transition suspends', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    const source = bundledFonts();
    workbookFonts(host);
    const backend = deferred<WorkbookSession>();
    host.open.mockReturnValue(backend.promise);
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const suspension = deferred<void>();
    const rendered = mock((_loading: 'on-demand' | 'preload') => {});
    const suspended = mock(() => {});
    function Loading({ fontLoading }: { fontLoading: 'on-demand' | 'preload' }) {
      rendered(fontLoading);
      return <span>{fontLoading}</span>;
    }
    function Suspend(): never {
      suspended();
      throw suspension.promise;
    }
    const editor = (fontLoading: 'on-demand' | 'preload', suspend = false) => (
      <Suspense fallback={<span>Suspended editor</span>}>
        {host.asyncEditor({ fontLoading, onReady, loadingIndicator: <Loading fontLoading={fontLoading} /> })}
        {suspend && <Suspend />}
      </Suspense>
    );
    const view = render(editor('on-demand'));
    await waitFor(() => expect(host.open).toHaveBeenCalledTimes(1));
    await act(async () => {
      startTransition(() => { view.rerender(editor('preload', true)); });
    });
    expect(rendered).toHaveBeenCalledWith('preload');
    expect(suspended).toHaveBeenCalled();
    expect(view.queryByText('preload')).toBeNull();
    expect(onReady).not.toHaveBeenCalled();
    await act(async () => backend.resolve(host.session));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(view.queryByText('Suspended editor')).toBeNull();
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.session.markPresented).toHaveBeenCalled();
    expect(source.preload).not.toHaveBeenCalled();
  });

  it('applies legacy defaultFonts, remoteFonts and loadFontFace changes without reopening', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    const source = bundledFonts();
    const { renderPng } = workbookFonts(host);
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    restorers.push(() => warn.mockRestore());
    const loadFontFace = mock(async (_request: { family: string }) => bytes.slice().buffer);
    const replacement = mock(async (_request: { family: string }) => null);
    const module = await import('../defaultFonts');
    const createDefaultFontPainter = mock(module.createDefaultFontPainter);
    const load = spyOn(defaultFontPainterModule, 'load').mockResolvedValue({ ...module, createDefaultFontPainter });
    restorers.push(() => load.mockRestore());
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ defaultFonts: false, onReady }));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
    const api = onReady.mock.calls[0]![0];
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toBeUndefined();
    view.rerender(host.asyncEditor({ defaultFonts: true, remoteFonts: 'off', loadFontFace, onReady }));
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[1]?.[1]?.fonts).toEqual([{ ...regular, bytes }]);
    const scroll = view.getByTestId('xlsx-scroll');
    scroll.scrollTop = 24;
    fireEvent.scroll(scroll);
    await waitFor(async () => { await tick(); expect(loadFontFace).toHaveBeenCalledWith(regular); });
    expect(createDefaultFontPainter.mock.lastCall?.[2]?.remoteFonts).toBe('off');
    view.rerender(host.asyncEditor({ defaultFonts: true, remoteFonts: 'google', loadFontFace: replacement, onReady }));
    await waitFor(() => expect(createDefaultFontPainter.mock.lastCall?.[2]?.remoteFonts).toBe('google'));
    await createDefaultFontPainter.mock.lastCall?.[2]?.loadFontFace?.(regular);
    expect(replacement).toHaveBeenCalledWith(regular);
    view.rerender(host.asyncEditor({ defaultFonts: false, onReady }));
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[2]?.[1]?.fonts).toBeUndefined();
    expect(source.resolve).toHaveBeenCalledTimes(1);
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(onReady).toHaveBeenCalledTimes(1);
    expect(warn).not.toHaveBeenCalled();
  });

  it('keeps main’s font lookup and worker handoff before rejecting an already-aborted PNG', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    bundledFonts();
    const { renderPngFonts, renderPng } = workbookFonts(host);
    renderPng.mockImplementation(async (_, options) => { options?.signal?.throwIfAborted(); return png; });
    const api = await readyEditor(host, {});
    const controller = new AbortController();
    controller.abort();
    await expect(api.renderPng(pngTarget, { signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
    expect(renderPngFonts).toHaveBeenCalledTimes(1);
    expect(renderPng.mock.calls[0]?.[1]).toEqual({ signal: controller.signal, fonts: [{ ...regular, bytes }] });
  });

  it('keeps opening for structurally equal inline packs, URL strings and face data', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const backend = deferred<WorkbookSession>();
    host.open.mockReturnValue(backend.promise);
    browser.fetch.mockResolvedValueOnce(new Response(Uint8Array.of(1)));
    workbookFonts(host);
    const url = 'https://fonts.example/fonts/';
    const data = Uint8Array.of(5, 6);
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const props = (asUrl: boolean): Partial<XlsxAsyncEditorProps> => ({
      onReady,
      fontSource: { bundled: { packs: ['latin'], baseUrl: asUrl ? new URL(url) : url } },
      fonts: [
        { family: regular.family, src: asUrl ? new URL('regular.ttf', url) : url + 'regular.ttf' },
        { family: 'Unused', data },
      ],
    });
    const view = render(host.asyncEditor(props(true)));
    await waitFor(() => expect(host.open).toHaveBeenCalledTimes(1));
    view.rerender(host.asyncEditor(props(false)));
    await act(async () => backend.resolve(host.session));
    await opened();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
    expect(browser.fetch).toHaveBeenCalledTimes(1);
    expect(host.open).toHaveBeenCalledTimes(1);
  });

  it('finishes a pending face request after font props change during open', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    workbookFonts(host);
    const response = deferred<Response>();
    browser.fetch.mockReturnValue(response.promise);
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ fontSource: 'bundled', onReady, fonts: [{ family: regular.family, src: './slow.ttf' }] }));
    try {
      await waitFor(() => expect(browser.fetch).toHaveBeenCalledTimes(1));
      const signal = browser.fetch.mock.calls[0]?.[1]?.signal;
      expect(painted).toHaveLength(0);
      view.rerender(host.asyncEditor({ fontSource: 'backstop', onReady }));
      expect(signal?.aborted).toBe(false);
      expect(onReady).not.toHaveBeenCalled();
      await act(async () => response.resolve(new Response(bytes)));
      await waitFor(async () => { await tick(); expect(onReady).toHaveBeenCalledTimes(1); });
      expect(browser.fetch.mock.calls.map(([url]) => url)).toEqual(['./slow.ttf']);
      expect(browser.installed.size).toBe(1);
      expect(host.open).toHaveBeenCalledTimes(1);
    } finally { response.resolve(new Response(bytes)); }
  });

  it('reports a worker failure while font preparation is still pending', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const response = deferred<Response>();
    browser.fetch.mockReturnValue(response.promise);
    workbookFonts(host);
    const onError = mock((_error: Error) => {});
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    render(host.asyncEditor({ onError, onReady, fonts: [{ family: regular.family, src: './slow.ttf' }] }));
    try {
      await waitFor(() => expect(browser.fetch).toHaveBeenCalledTimes(1));
      await act(async () => host.fail(new SessionFailure('crash', 'Worker stopped during font preparation')));
      expect(onError.mock.calls[0]?.[0]).toMatchObject({ code: 'worker-session-failed' });
      expect(browser.fetch.mock.calls[0]?.[1]?.signal?.aborted).toBe(true);
      expect(onReady).not.toHaveBeenCalled();
      expect(painted).toHaveLength(0);
    } finally { response.resolve(new Response(bytes)); }
  });

  for (const failure of ['validation', 'fetch'] as const) {
    it(`uses corrected font props on the next open after a ${failure} failure`, async () => {
      const host = peerlessHarness();
      const browser = fakeFontBrowser();
      const onError = mock((_error: Error) => {});
      const onReady = mock((_api: XlsxAsyncEditorApi) => {});
      workbookFonts(host);
      const props = failure === 'validation'
        ? { fontSource: 'backstop', fonts: [{ family: regular.family, src: './invalid.ttf' }] } as const
        : { fonts: [{ family: regular.family, src: './offline.ttf' }] };
      const opens = failure === 'fetch' ? 1 : 0;
      const view = render(host.asyncEditor({ ...props, onError, onReady }));
      await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
      expect(onError.mock.calls[0]?.[0]).toBeInstanceOf(FontOptionsError);
      // a font that cannot load leaves the workbook open; invalid options still keep it shut
      if (opens) await waitFor(async () => { await tick(); expect(onReady).toHaveBeenCalledTimes(1); });
      else expect(painted).toHaveLength(0);
      view.rerender(host.asyncEditor({ fontSource: 'backstop', onError, onReady }));
      await advance();
      expect(onReady).toHaveBeenCalledTimes(opens);
      expect(host.open).toHaveBeenCalledTimes(opens);
      view.rerender(host.asyncEditor({ file: new Uint8Array([4]), fontSource: 'backstop', onError, onReady }));
      await waitFor(async () => { await tick(); expect(onReady).toHaveBeenCalledTimes(opens + 1); });
      expect(host.open).toHaveBeenCalledTimes(failure === 'fetch' ? 2 : 1);
      expect(browser.fetch).toHaveBeenCalledTimes(failure === 'fetch' ? 1 : 0);
      expect(view.queryByTestId('xlsx-error')).toBeNull();
    });
  }

  it('uses the 599 and 600 app faces only for requested styles and preserves both family spellings', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const family = 'Café';
    const decomposed = family.normalize('NFD');
    const requests = [{ ...regular, family }, { ...regular, family: decomposed }, { ...bold, family }];
    const { renderPng } = workbookFonts(host, [...requests, { ...regular, family, italic: true }]);
    const normal = Uint8Array.of(1);
    const heavy = Uint8Array.of(2);
    const api = await readyEditor(host, { fontSource: 'backstop', fonts: [
      { family, weight: 599, data: normal }, { family, weight: 600, data: heavy },
      { family: 'Unused', data: Uint8Array.of(3) },
    ] });
    const [regularAlias, boldAlias] = [...browser.installed].map((face) => face.family);
    expect(painted[0]?.commands).toEqual(expect.arrayContaining([
      expect.objectContaining({ fontFamily: family, bold: false, cssFontFamily: expect.stringContaining(regularAlias!) }),
      expect.objectContaining({ fontFamily: decomposed, bold: false, cssFontFamily: expect.stringContaining(regularAlias!) }),
      expect.objectContaining({ fontFamily: family, bold: true, cssFontFamily: expect.stringContaining(boldAlias!) }),
    ]));
    expect(painted[0]?.commands[3]).not.toHaveProperty('cssFontFamily');
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toEqual(requests.map((font) => ({ ...font, bytes: font.bold ? heavy : normal })));
  });

  for (const customRoot of [false, true]) {
    it(`loads painted and PNG-only fonts from the ${customRoot ? 'versioned root' : 'installed asset URLs'}`, async () => {
      const host = peerlessHarness();
      const browser = fakeFontBrowser();
      const roboto = { ...regular, family: 'Roboto' };
      const { renderPng, renderPngFonts } = workbookFonts(host);
      renderPngFonts.mockResolvedValue([regular, roboto]);
      host.session.call.decodeFontFace = mock<WorkbookSession['call']['decodeFontFace']>(fontCore.decodeFontFaceOutsideEngine);
      const baseUrl = 'https://on-demand-xlsx.example/packs/';
      const installed = 'https://installed-xlsx.example/assets/';
      const files = ['Carlito-Regular.ttf.zst', 'Roboto-Regular.ttf.zst'];
      const runtime = createFontRuntime(async (pack) => ({
        cdn: { baseUrl: 'https://fallback-xlsx.example/', timeoutMs: 30_000 },
        urls: pack === 'latin' ? Object.fromEntries(files.map((file) => [file, () => new URL(file, installed)])) : undefined,
      }));
      const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({ ...fontAssets, ...runtime });
      restorers.push(() => module.mockRestore());
      browser.fetch.mockImplementation(Object.assign(
        (url: RequestInfo | URL) => fontAssetResponse(url), { preconnect: fetch.preconnect },
      ));
      const urls = files.map((file) => customRoot ? `${baseUrl}latin/${latinPackVersion}/${file}` : installed + file);
      const requests = () => browser.fetch.mock.calls.map(([url]) => String(url));
      const api = await readyEditor(host, { fontSource: customRoot ? { bundled: { packs: ['latin'], baseUrl } } : 'bundled' });
      await waitFor(() => expect(browser.installed.size).toBe(1));
      expect(requests()).toEqual([urls[0]]);

      await expect(api.renderPng(pngTarget)).resolves.toEqual(png);
      expect(renderPng.mock.lastCall?.[1]?.fonts?.map(({ bytes: data, ...font }) => ({ ...font, byteLength: data.byteLength })))
        .toEqual([
          { ...regular, byteLength: fontAssets.resolveMetricCompatFace(regular.family, false, false)!.byteLength },
          { ...roboto, byteLength: fontAssets.resolveBundledFamilyFace(roboto.family, false, false)!.byteLength },
        ]);
      expect(requests()).toEqual([urls[0], ...urls]);

      if (customRoot) {
        for (const unmatched of [[], [cjk, { ...regular, family: 'Unbundled Face' }]]) {
          renderPngFonts.mockResolvedValue(unmatched);
          await expect(api.renderPng(pngTarget)).resolves.toEqual(png);
          expect(renderPng.mock.lastCall?.[1]?.fonts).toBeUndefined();
        }
        expect(requests()).toEqual([urls[0], ...urls]);
      }
    });
  }

  it('preloads intl and metric-compatible Selawik faces from the versioned root', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const { list } = workbookFonts(host, [{ ...regular, family: 'sans-serif' }]);
    const selawik = fontAssets.resolveMetricCompatFace('Segoe UI', false, false)!;
    const thai = fontAssets.resolveBundledFamilyFace('Noto Sans Thai', false, false)!;
    const baseUrl = 'https://preloaded-xlsx.example/';
    const urls = [`${baseUrl}latin/${latinPackVersion}/${selawik.file}`, `${baseUrl}intl/${intlPackVersion}/${thai.file}`];
    const gate = deferred<void>();
    const decodeFontFace = mock<WorkbookSession['call']['decodeFontFace']>(async (encoded, options) => {
      await gate.promise;
      return fontCore.decodeFontFaceOutsideEngine(encoded, options);
    });
    host.session.call.decodeFontFace = decodeFontFace;
    browser.fetch.mockImplementation(Object.assign(
      (url: RequestInfo | URL) => fontAssetResponse(url), { preconnect: fetch.preconnect },
    ));
    const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({ ...fontAssets, BUNDLED_FONTS: [selawik, thai] });
    restorers.push(() => module.mockRestore());
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    try {
      render(host.asyncEditor({ fontLoading: 'preload', fontSource: { bundled: { packs: ['latin', 'intl'], baseUrl } }, onReady }));
      await waitFor(() => expect(decodeFontFace).toHaveBeenCalledTimes(1));
      expect(browser.fetch.mock.calls.map(([input]) => String(input))).toEqual(urls.slice(0, 1));
      expect(onReady).not.toHaveBeenCalled();
      expect(painted).toHaveLength(0);
      expect(browser.installed.size).toBe(0);
      await act(async () => gate.resolve());
      await opened();
      await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
      expect(painted[0]?.commands).toEqual(list.commands);
      expect(browser.fetch.mock.calls.map(([input]) => String(input))).toEqual(urls);
    } finally { gate.resolve(); }
  });

  it('reports a missing versioned font pack once and opens the workbook, whose text then asks for its faces', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    workbookFonts(host);
    const face = fontAssets.resolveMetricCompatFace(regular.family, false, false)!;
    const baseUrl = 'https://missing-xlsx.example/packs/';
    const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({ ...fontAssets, BUNDLED_FONTS: [face] });
    restorers.push(() => module.mockRestore());
    browser.fetch.mockImplementation(Object.assign(async () => new Response(null, { status: 404 }), { preconnect: () => {} }));
    const onError = mock((..._report: [Error, { recoverable: boolean }?]) => {});
    await readyEditor(host, { fontLoading: 'preload', fontSource: { bundled: { packs: ['latin'], baseUrl } }, onError });

    // a missing pack costs the text its face, not the reader the workbook, as in the presentation editor
    await waitFor(() => expect(browser.fetch.mock.calls.length).toBeGreaterThan(1));
    expect(onError.mock.calls).toMatchObject([[{ code: 'MissingFontPack', cause: { status: 404 } }, { recoverable: true }]]);
    expect(fontAssets.isMissingFontAddon(onError.mock.lastCall?.[0])).toBe(false);
    expect(new Set(browser.fetch.mock.calls.map(([url]) => String(url)))).toEqual(new Set([`${baseUrl}latin/${latinPackVersion}/${face.file}`]));
  });

  for (const mode of ['prop', 'configured', 'installed', 'server error'] as const) {
    it(`keeps painting after two on-demand face failures using ${mode} and reports missing packs only for an explicit root`, async () => {
      const host = peerlessHarness();
      const browser = fakeFontBrowser();
      realCanvas();
      const { list } = workbookFonts(host, [regular, { ...regular, family: 'Roboto' }]);
      (list.commands[0] as xlsx.TextCmd).text = 'First cell';
      (list.commands[1] as xlsx.TextCmd).text = 'Second cell';
      const baseUrl = 'https://missing-on-demand-xlsx.example/packs/';
      const installed = 'https://missing-on-demand-xlsx.example/assets/';
      const files = ['Carlito-Regular.ttf.zst', 'Roboto-Regular.ttf.zst'];
      const runtime = createFontRuntime(async (pack) => ({
        urls: pack === 'latin' ? Object.fromEntries(files.map((file) => [file, () => new URL(file, installed)])) : undefined,
      }));
      const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({ ...fontAssets, ...runtime });
      restorers.push(() => module.mockRestore());
      const status = mode === 'server error' ? 500 : 404;
      browser.fetch.mockImplementation(Object.assign(async () => new Response(null, { status }), { preconnect: fetch.preconnect }));
      const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
      const onReady = mock((_api: XlsxAsyncEditorApi) => {});
      const bundled = { bundled: { baseUrl } };
      if (mode === 'configured') {
        configureFonts({ fontSource: bundled });
        restorers.push(() => configureFonts({ fontSource: 'bundled' }));
      }
      const fontSource = mode === 'configured' ? undefined : mode === 'installed' ? 'bundled' as const : bundled;
      const props = { fontSource, onError, onReady };
      const view = render(host.asyncEditor(props));
      const urls = files.map((file) => mode === 'installed' ? installed + file : `${baseUrl}latin/${latinPackVersion}/${file}`);
      const reportsMissing = mode === 'prop' || mode === 'configured';
      const checkOpen = async (count: number) => {
        await waitFor(async () => {
          await tick();
          expect(onReady).toHaveBeenCalledTimes(count);
          expect(new Set(browser.fetch.mock.calls.map(([url]) => String(url)))).toEqual(new Set(urls));
        });
        await advance();
        expect(onError).toHaveBeenCalledTimes(reportsMissing ? count : 0);
        if (reportsMissing) {
          expect(onError.mock.lastCall).toHaveLength(2);
          expect(onError.mock.lastCall).toMatchObject([
            { code: 'MissingFontPack', cause: expect.objectContaining({ status: 404 }) }, { recoverable: true },
          ]);
        }
        expect(browser.textPaints.map(({ text }) => text)).toEqual(expect.arrayContaining(['First cell', 'Second cell']));
        expect(view.queryByTestId('xlsx-error')).toBeNull();
      };

      await checkOpen(1);
      if (reportsMissing) {
        browser.fetch.mockClear();
        browser.textPaints.length = 0;
        view.rerender(host.asyncEditor({ ...props, file: new Uint8Array([4]) }));
        await checkOpen(2);
      }
    });
  }

  it('reports a shared on-demand missing pack to each live editor', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    workbookFonts(host);
    const response = deferred<Response>();
    browser.fetch.mockReturnValue(response.promise);
    const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue(fontAssets);
    restorers.push(() => module.mockRestore());
    const props = {
      fontSource: { bundled: { baseUrl: 'https://shared-missing-xlsx.example/packs/' } },
      onReady: mock((_api: XlsxAsyncEditorApi) => {}),
    };
    const stale = mock((_error: Error) => {});
    const first = mock((_error: Error) => {});
    const second = mock((_error: Error) => {});
    const removed = render(host.asyncEditor({ ...props, onError: stale }));
    render(host.asyncEditor({ ...props, onError: first }));
    render(host.asyncEditor({ ...props, onError: second }));
    try {
      await waitFor(async () => {
        await tick();
        expect(props.onReady).toHaveBeenCalledTimes(3);
        expect(browser.fetch).toHaveBeenCalledTimes(1);
      });
      removed.unmount();
      await act(async () => response.resolve(new Response(null, { status: 404 })));
      await waitFor(() => {
        expect(first).toHaveBeenCalledTimes(1);
        expect(second).toHaveBeenCalledTimes(1);
      });
      expect(stale).not.toHaveBeenCalled();
      expect(first.mock.lastCall?.[0]).toMatchObject({ code: 'MissingFontPack' });
      expect(second.mock.lastCall?.[0]).toBe(first.mock.lastCall?.[0]);
    } finally { response.resolve(new Response(null, { status: 404 })); }
  });

  it('rejects on-demand PNG export when a face is missing under the versioned root', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const { renderPng, renderPngFonts } = workbookFonts(host, [{ ...regular, family: 'sans-serif' }]);
    renderPngFonts.mockResolvedValue([regular]);
    const face = fontAssets.resolveMetricCompatFace(regular.family, false, false)!;
    const baseUrl = 'https://export-missing-xlsx.example/packs/';
    const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue(fontAssets);
    restorers.push(() => module.mockRestore());
    browser.fetch.mockResolvedValueOnce(new Response(null, { status: 404 }));
    const onError = mock((_error: Error) => {});
    const api = await readyEditor(host, { fontSource: { bundled: { baseUrl } }, onError });

    await expect(api.renderPng(pngTarget)).rejects.toMatchObject({ name: 'PngExportError', code: 'font-unavailable' });
    expect(renderPng).not.toHaveBeenCalled();
    expect(onError).not.toHaveBeenCalled();
    expect(browser.fetch.mock.calls.map(([url]) => String(url))).toEqual([`${baseUrl}latin/${latinPackVersion}/${face.file}`]);
  });

  it('leaves script PNG targets to the worker without using the painted inventory', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const { list, renderPng, renderPngFonts } = workbookFonts(host);
    (list.commands[0] as xlsx.TextCmd).text = 'Example ภาษาไทย';
    renderPngFonts.mockResolvedValue([]);
    const source = providerFor(() => async () => bytes.slice().buffer, () => async () => bytes.slice().buffer);
    const api = await readyEditor(host, { fontSource: source, fonts: [{ family: 'Unused', data: bytes }] });
    await waitFor(() => expect(browser.installed.size).toBe(3));
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toBeUndefined();
  });

  it('does not request generic CSS families from the selected source for canvas or PNG', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    const generic = ['Serif', 'sans-serif', 'monospace', 'system-ui', 'ui-rounded', 'emoji'];
    const { list, renderPng } = workbookFonts(host, generic.map((family) => ({ ...regular, family })));
    (list.commands[0] as xlsx.TextCmd).text = 'Example ภาษาไทย';
    (list.commands[1] as xlsx.TextCmd).runs = [{ start: 0, end: 3, fontFamily: 'fantasy' }];
    const resolve = mock(() => async () => bytes.slice().buffer);
    const script = mock(() => async () => bytes.slice().buffer);
    const api = await readyEditor(host, { fontSource: providerFor(resolve, script) });
    await advance();
    await api.renderPng(pngTarget);
    expect(resolve).not.toHaveBeenCalled();
    expect(script).not.toHaveBeenCalled();
    expect(renderPng.mock.calls[0]?.[1]?.fonts).toBeUndefined();
  });

  it('remembers a deprecated loadFontFace decode miss with an explicit source', async () => {
    const host = peerlessHarness();
    fakeFontBrowser(async () => { throw new Error('Bad host face'); });
    workbookFonts(host);
    const loadFontFace = mock(async () => bytes.slice().buffer);
    const resolve = mock(() => undefined);
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ fontSource: providerFor(resolve), loadFontFace, onReady }));
    await opened();
    await waitFor(() => expect(resolve).toHaveBeenCalledTimes(1));
    const scroll = view.getByTestId('xlsx-scroll');
    scroll.scrollTop = 24;
    fireEvent.scroll(scroll);
    await waitFor(async () => { await tick(); expect(resolve).toHaveBeenCalledTimes(2); });
    expect(loadFontFace).toHaveBeenCalledTimes(1);
  });

  it('does not request PNG fonts when the signal is already aborted', async () => {
    const host = peerlessHarness();
    fakeFontBrowser();
    const { renderPngFonts, renderPng } = workbookFonts(host, []);
    renderPngFonts.mockResolvedValue([regular]);
    const resolve = mock(() => async () => bytes.slice().buffer);
    const api = await readyEditor(host, { fontSource: providerFor(resolve) });
    const controller = new AbortController();
    controller.abort();
    await expect(api.renderPng(pngTarget, { signal: controller.signal })).rejects.toMatchObject({ name: 'AbortError' });
    expect(renderPngFonts).not.toHaveBeenCalled();
    expect(resolve).not.toHaveBeenCalled();
    expect(renderPng).not.toHaveBeenCalled();
  });

  it('applies app faces to rich runs when a text command has no family', async () => {
    const host = peerlessHarness();
    const browser = fakeFontBrowser();
    const { list } = workbookFonts(host);
    const command = list.commands[0] as xlsx.TextCmd;
    delete command.fontFamily;
    command.runs = [{ start: 0, end: 3, fontFamily: regular.family }];
    await readyEditor(host, { fontSource: 'backstop', fonts: [{ family: regular.family, data: bytes }] });
    expect(lastPaint().commands[0]).toMatchObject({
      runs: [{ fontFamily: regular.family, cssFontFamily: expect.stringContaining([...browser.installed][0]!.family) }],
    });
  });

  for (const [props, code] of [
    [{ fonts: [{ family: 'Calibri' }] }, 'InvalidFontOptions'],
    [{ fonts: [{ family: 'Calibri', src: './face.ttf', data: bytes }] }, 'InvalidFontOptions'],
    [{ fonts: [{ family: 'Calibri', data: bytes }, { family: 'calibri', data: bytes }] }, 'InvalidFontOptions'],
    [{ fontSource: 'backstop', fonts: [{ family: 'Calibri', src: './face.ttf' }] }, 'InvalidFontOptions'],
    [{ fontSource: { bundled: { profile: 'lean' } } }, 'UnsupportedProfile'],
  ] as const) {
    it(`reports ${code} before opening or fetching for ${JSON.stringify(props)}`, async () => {
      const browser = fakeFontBrowser();
      const host = peerlessHarness();
      const onError = mock((_error: Error) => {});
      render(host.asyncEditor({ ...props as Partial<XlsxAsyncEditorProps>, onError }));
      await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
      expect(onError.mock.calls[0]?.[0]).toBeInstanceOf(FontOptionsError);
      expect(onError.mock.calls[0]?.[0]).toMatchObject({ code });
      expect(host.open).not.toHaveBeenCalled();
      expect(browser.fetch).not.toHaveBeenCalled();
    });
  }

  for (const failure of ['fetch', 'decode'] as const) {
    it(`reports each app face with a ${failure} failure, by its style, and opens the workbook with the other fonts`, async () => {
      const damaged = Uint8Array.of(77);
      const browser = fakeFontBrowser(async ({ bytes: contents }: { bytes: ArrayBuffer }) => {
        if (new Uint8Array(contents)[0] === 77) throw new Error('bad font');
      });
      if (failure === 'decode') browser.fetch.mockImplementation(Object.assign(async () => new Response(damaged), { preconnect: () => {} }));
      bundledFonts();
      const host = peerlessHarness();
      const { renderPng } = workbookFonts(host, [regular, { ...regular, family: 'App Sans' }]);
      const onError = mock((..._report: [Error, { recoverable: boolean }?]) => {});
      const api = await readyEditor(host, { onError, fonts: [
        { family: 'Calibri', src: './face.ttf' }, { family: 'Calibri', weight: 700, src: './bold.ttf' }, { family: 'App Sans', data: bytes },
      ] });
      expect(onError.mock.calls.map(([error, info]) => [(error as FontOptionsError).code, error.message.split(':')[0], info])).toEqual([
        ['InvalidFontOptions', `Could not ${failure === 'fetch' ? 'load' : 'decode'} font "Calibri"`, { recoverable: true }],
        ['InvalidFontOptions', `Could not ${failure === 'fetch' ? 'load' : 'decode'} font "Calibri" (bold)`, { recoverable: true }],
      ]);
      await api.renderPng(pngTarget);
      expect(renderPng.mock.calls[0]?.[1]?.fonts?.map(({ family }) => family).sort()).toEqual(['App Sans', 'Calibri']);
    });
  }

  it('reports packs that fail to preload and opens the workbook with its app fonts', async () => {
    const browser = fakeFontBrowser();
    const source = bundledFonts();
    source.preload.mockImplementation(async () => { throw new Error('HTTP 404'); });
    const host = peerlessHarness();
    workbookFonts(host, [regular]);
    const onError = mock((..._report: [Error, { recoverable: boolean }?]) => {});
    await readyEditor(host, { onError, fontLoading: 'preload', fonts: [{ family: regular.family, data: bytes }] });
    expect(onError.mock.calls.map(([error, info]) => [error.message.startsWith('Could not load bundled font'), info])).toEqual([[true, { recoverable: true }]]);
    expect((lastPaint().commands[0] as { cssFontFamily?: string }).cssFontFamily).toContain([...browser.installed].pop()!.family);
  });

  it('keeps an app font that loaded when a pack is missing, and asks for its address once', async () => {
    const face = { family: 'Carlito', weight: 400, style: 'normal', file: 'Carlito-Regular.ttf.zst', byteLength: 3 } as const;
    const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({ ...fontAssets, BUNDLED_FONTS: [face] });
    restorers.push(() => module.mockRestore());
    const browser = fakeFontBrowser();
    const served: string[] = [];
    browser.fetch.mockImplementation(Object.assign(async (url: unknown) => {
      served.push(String(url));
      if (!String(url).includes('once.ttf')) return new Response(null, { status: 404 });
      return served.filter((entry) => entry.includes('once.ttf')).length === 1 ? new Response(bytes) : new Response(null, { status: 403 });
    }, { preconnect: () => {} }));
    const host = peerlessHarness();
    const { renderPng } = workbookFonts(host, [{ ...regular, family: 'App Sans' }]);
    const onError = mock((..._report: [Error, { recoverable: boolean }?]) => {});
    const api = await readyEditor(host, { onError, fontLoading: 'preload', fonts: [{ family: 'App Sans', src: './once.ttf' }],
      fontSource: { bundled: { packs: ['latin'], baseUrl: 'https://missing-xlsx-app.example/packs/' } } });
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts?.map(({ family }) => family)).toEqual(['App Sans']);
    expect(served.filter((url) => url.includes('once.ttf'))).toHaveLength(1);
    expect(onError.mock.calls).toMatchObject([[{ code: 'MissingFontPack' }, { recoverable: true }]]);
  });

  for (const gone of [false, true]) it(`keeps the workbook shut with a pack address that has a query${gone ? ', also when the module of the packs cannot load' : ''}`, async () => {
    const module = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue(fontAssets);
    if (gone) module.mockRejectedValue(new Error('chunk is gone'));
    restorers.push(() => module.mockRestore());
    const browser = fakeFontBrowser();
    const host = peerlessHarness();
    workbookFonts(host, [regular]);
    const onError = mock((..._report: [Error, { recoverable: boolean }?]) => {});
    const onReady = mock((_api: XlsxAsyncEditorApi) => {});
    render(host.asyncEditor({ onError, onReady, fontLoading: 'preload', fontSource: { bundled: { packs: ['latin'], baseUrl: 'https://packs-xlsx.example/packs/?v=1' } } }));
    await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
    await advance();
    expect(onError.mock.calls).toEqual([[expect.objectContaining(gone ? { message: 'chunk is gone' } : { code: 'InvalidFontOptions', message: expect.stringContaining('query') })]]);
    expect(onReady).not.toHaveBeenCalled();
    expect(browser.fetch).not.toHaveBeenCalled();
  });

  it('opens the workbook when the module of the packs cannot load, and reports it once', async () => {
    fakeFontBrowser();
    const module = spyOn(xlsxDefaultFontManager, 'load').mockRejectedValue(new Error('chunk is gone'));
    restorers.push(() => module.mockRestore());
    const host = peerlessHarness();
    const { renderPng } = workbookFonts(host, [regular]);
    const onError = mock((..._report: [Error, { recoverable: boolean }?]) => {});
    const api = await readyEditor(host, { onError, fontLoading: 'preload', fonts: [{ family: regular.family, data: bytes }] });
    await api.renderPng(pngTarget);
    expect(renderPng.mock.calls[0]?.[1]?.fonts?.map(({ family }) => family)).toEqual([regular.family]);
    expect(onError.mock.calls).toMatchObject([[{ message: 'chunk is gone' }, { recoverable: true }]]);
  });

  it('reports once that the font painter cannot load', async () => {
    const module = spyOn(defaultFontPainterModule, 'load').mockRejectedValue(new Error('chunk is gone'));
    restorers.push(() => module.mockRestore());
    const host = peerlessHarness();
    const onError = mock((..._report: [Error, { recoverable: boolean }?]) => {});
    render(host.asyncEditor({ onError, fontLoading: 'preload', fontSource: 'bundled' }));
    await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
    await advance();
    expect(onError.mock.calls).toEqual([[expect.objectContaining({ message: 'chunk is gone' })]]);
  });
});

for (const [key, reverse, address] of [
  ['ArrowRight', { key: 'ArrowLeft' }, 'C1'],
  ['Tab', { key: 'Tab', shiftKey: true }, 'C1'],
  ['ArrowDown', { key: 'ArrowUp' }, 'A3'],
  ['Enter', { key: 'Enter', shiftKey: true }, 'A3'],
] as const) {
  it(`navigates past hidden tracks with ${key} and its reverse in the default peerless editor`, async () => {
    const host = peerlessHarness();
    host.hidden.rows.push([1, 1]); host.hidden.cols.push([1, 1]);
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key }); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe(address);
    const forward = host.sent[host.sent.length - 1]!;
    await act(async () => host.ack(forward));
    await act(async () => { fireEvent.keyDown(scroll, reverse); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select', payload: { selection: {
      activeCell: { row: 0, col: 0 },
    } } });
    expect(host.hydrate).not.toHaveBeenCalled();
  });
}

for (const [key, address] of [['Tab', 'C1'], ['Enter', 'A3']] as const) {
  it(`skips hidden tracks after committing cell input with ${key}`, async () => {
    const host = peerlessHarness();
    host.hidden.rows.push([1, 1]); host.hidden.cols.push([1, 1]);
    const view = await host.mount();
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' }); });
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key }); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe(address);
    expect(host.sent.some((command) => command.kind === 'editCell')).toBe(true);
    expect(host.hydrate).not.toHaveBeenCalled();
  });
}

it('extends past hidden tracks while keeping the peerless selection anchor', async () => {
  const host = peerlessHarness();
  host.hidden.rows.push([1, 1]); host.hidden.cols.push([1, 1]);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowRight', shiftKey: true }); });
  await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true }); });
  expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
  expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select', payload: { selection: {
    range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
    activeCell: { row: 0, col: 0 },
  } } });
});

it('pages over offscreen hidden rows in the peerless editor', async () => {
  const host = peerlessHarness();
  host.hidden.rows.push([10, 49]);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  await act(async () => { fireEvent.keyDown(scroll, { key: 'PageDown' }); });
  expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A66');
  expect(host.cellGeometry).toHaveBeenCalledWith(0, 65, 0);
});

it('keeps peerless selection when the remaining rows and columns are hidden', async () => {
  const host = peerlessHarness();
  host.hidden.rows.push([1, 1_048_575]); host.hidden.cols.push([1, 16_383]);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  for (const key of ['ArrowRight', 'ArrowDown', 'Tab', 'Enter', 'PageDown']) {
    await act(async () => { fireEvent.keyDown(scroll, { key }); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
  }
  await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
  expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
  expect(host.hydrate).not.toHaveBeenCalled();
});

for (const modifier of [{ ctrlKey: true }, { metaKey: true }]) {
  it(`selects the current region then the full extent with ${Object.keys(modifier)[0]} without moving focus`, async () => {
    const host = peerlessHarness();
    host.selectionData.mockResolvedValue({ region: { top: 0, left: 0, bottom: 2, right: 2 } });
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(scroll, { clientX: 110, clientY: 30 });
    fireEvent.mouseUp(window);
    await act(async () => { for (const command of host.sent) host.ack(command); });
    await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ...modifier }); });
    expect(host.selectionData).toHaveBeenLastCalledWith(0, 1, 1, undefined);
    const first = host.sent[host.sent.length - 1]!;
    expect(first).toMatchObject({ kind: 'select', payload: { selection: {
      range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
      activeCell: { row: 1, col: 1 },
    } } });
    await act(async () => host.ack(first, { selection: {
      sheetId: 'sheet:0', range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
      activeCell: { row: 1, col: 1 },
    } }));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B2');
    expect((view.getByTestId('xlsx-selection') as HTMLElement).style.width).toBe('288px');
    expect((view.getByTestId('xlsx-selection') as HTMLElement).style.height).toBe('72px');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'A', ...modifier }); });
    expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select', payload: { selection: {
      range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 16_383 } },
      activeCell: { row: 1, col: 1 },
    } } });
    expect(host.hydrate).not.toHaveBeenCalled();
  });
}

it('reveals an offscreen data edge and extends from the original anchor', async () => {
  const host = peerlessHarness();
  host.selectionData.mockResolvedValue({ edge: { row: 179, col: 0 } });
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true, shiftKey: true }); });
  expect(host.selectionData).toHaveBeenCalledWith(0, 0, 0, 'down');
  expect(host.sent[0]).toMatchObject({ kind: 'select', payload: { selection: {
    range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 179, col: 0 } },
    activeCell: { row: 0, col: 0 },
  } } });
  expect(host.cellGeometry).toHaveBeenCalledWith(0, 179, 0);
  expect(scroll.scrollTop).toBe(180 * 24 - 600 + 2);
});

it('keeps a revealed distant cell in reach after an edit refreshes the sheet bounds', async () => {
  const host = peerlessHarness();
  host.selectionData.mockResolvedValue({ edge: { row: 9_999, col: 0 } });
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
  const extent = scroll.firstElementChild as HTMLElement;
  expect(extent.style.height).toBe('240002px');
  const reads = host.sheetView.mock.calls.length;
  await act(async () => { fireEvent.keyDown(scroll, { key: 'Delete' }); });
  expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'applyOps' });
  await act(async () => { for (const command of [...host.sent]) host.ack(command); });
  expect(host.sheetView.mock.calls.length).toBeGreaterThan(reads);
  expect(extent.style.height).toBe('240002px');
  expect(extent.style.width).toBe('4000px');
});

for (const modifier of [{ ctrlKey: true }, { metaKey: true }]) {
  it(`reveals the used-range corner with ${Object.keys(modifier)[0]}+End and retains it at 150% zoom`, async () => {
    const host = peerlessHarness();
    host.selectionData.mockResolvedValue({ usedRange: { top: 0, left: 0, bottom: 9_999, right: 701 } });
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'End', ...modifier }); });
    expect(host.selectionData).toHaveBeenCalledWith(0, 0, 0, 'usedRange');
    expect(host.sent[0]).toMatchObject({ kind: 'select', payload: { selection: {
      range: { kind: 'rowCol', start: { row: 9_999, col: 701 }, end: { row: 9_999, col: 701 } },
      activeCell: { row: 9_999, col: 701 },
    } } });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('ZZ10000');
    expect(host.cellGeometry).toHaveBeenCalledWith(0, 9_999, 701);
    expect(scroll.scrollLeft).toBe(702 * 96 - 800 + 2);
    expect(scroll.scrollTop).toBe(10_000 * 24 - 600 + 2);
    const extent = scroll.firstElementChild as HTMLElement;
    expect(extent.style.width).toBe('67394px');
    expect(extent.style.height).toBe('240002px');
    await act(async () => { await host.commands().execute('zoom', { scale: 1.5 }); });
    expect(scroll.scrollLeft).toBeCloseTo(702 * 96 * 1.5 - 800 + 2, 6);
    expect(scroll.scrollTop).toBeCloseTo(10_000 * 24 * 1.5 - 600 + 2, 6);
    expect(extent.style.width).toBe('101091px');
    expect(extent.style.height).toBe('360003px');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'Home', ...modifier }); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    expect(scroll.scrollLeft).toBe(0);
    expect(scroll.scrollTop).toBe(0);
    expect(host.hydrate).not.toHaveBeenCalled();
  });
}

it('moves plain End to the last data cell of the row and Shift+End extends to it', async () => {
  const host = peerlessHarness();
  host.selectionData.mockResolvedValue({ edge: { row: 0, col: 7 } });
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  await act(async () => { fireEvent.keyDown(scroll, { key: 'End', shiftKey: true }); });
  expect(host.selectionData).toHaveBeenCalledWith(0, 0, 0, 'rowEnd');
  expect(host.sent[0]).toMatchObject({ kind: 'select', payload: { selection: {
    range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 7 } },
    activeCell: { row: 0, col: 0 },
  } } });
  host.selectionData.mockResolvedValue({ edge: null });
  await act(async () => { fireEvent.keyDown(scroll, { key: 'End' }); });
  expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
});

for (const change of ['sheet', 'replacement']) {
  it(`drops an obsolete data edge after ${change}`, async () => {
    const host = peerlessHarness();
    const answer = deferred<xlsx.SelectionData>();
    host.selectionData.mockReturnValueOnce(answer.promise);
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowDown', metaKey: true });
    if (change === 'sheet') await act(async () => fireEvent.click(view.getByRole('tab', { name: 'Second' })));
    else await act(async () => host.replace(view));
    const commands = host.sent.length;
    const geometryReads = host.cellGeometry.mock.calls.length;
    await act(async () => answer.resolve({ edge: { row: 179, col: 0 } }));
    expect(host.sent).toHaveLength(commands);
    expect(host.cellGeometry).toHaveBeenCalledTimes(geometryReads);
  });
}

it('clears the cell a pending peerless data jump lands on, then applies later arrows in order', async () => {
  const host = peerlessHarness();
  const answer = deferred<xlsx.SelectionData>();
  host.selectionData.mockReturnValueOnce(answer.promise);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  const before = host.sent.length;
  fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
  fireEvent.keyDown(scroll, { key: 'Delete' });
  fireEvent.keyDown(scroll, { key: 'ArrowRight' });
  await act(async () => {});
  expect(host.sent).toHaveLength(before);
  await act(async () => answer.resolve({ edge: { row: 3, col: 0 } }));
  const sent = host.sent.slice(before);
  expect(sent.map((command) => command.kind)).toEqual(['select', 'applyOps', 'select']);
  expect(sent[1]).toMatchObject({ payload: { toolbar: { id: 'clear', target: { range: {
    start: { row: 3, col: 0 }, end: { row: 3, col: 0 },
  } } } } });
  expect(sent[2]).toMatchObject({ payload: { selection: { activeCell: { row: 3, col: 1 } } } });
});

it('types keys queued behind a pending peerless data jump into the cell they open', async () => {
  const host = peerlessHarness();
  const answer = deferred<xlsx.SelectionData>();
  host.selectionData.mockReturnValueOnce(answer.promise);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
  for (const key of ['Delete', 'a', 'b', 'c', 'Enter']) fireEvent.keyDown(scroll, { key });
  await act(async () => answer.resolve({ edge: { row: 3, col: 0 } }));
  expect(host.sent.filter((command) => command.kind === 'editCell')[0]).toMatchObject({ payload: { args: [0, 3, 0, 'abc'] } });
});

it('resumes a data jump queued after a typed cell commits behind a pending peerless jump', async () => {
  const host = peerlessHarness();
  const answer = deferred<xlsx.SelectionData>();
  host.selectionData.mockImplementation(async (_sheet, _row, _col, direction) => direction === 'down'
    ? answer.promise : { edge: direction === 'right' ? { row: 4, col: 5 } : null, merge: null });
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
  fireEvent.keyDown(scroll, { key: 'Delete' });
  fireEvent.keyDown(scroll, { key: 'a' });
  fireEvent.keyDown(scroll, { key: 'Enter' });
  fireEvent.keyDown(scroll, { key: 'ArrowRight', ctrlKey: true });
  fireEvent.keyDown(scroll, { key: 'Delete' });
  await act(async () => answer.resolve({ edge: { row: 3, col: 0 } }));
  await act(async () => {});
  expect(host.sent.filter((command) => command.kind === 'editCell')[0]).toMatchObject({ payload: { args: [0, 3, 0, 'a'] } });
  expect(host.sent.filter((command) => command.kind === 'applyOps').slice(-1)[0]).toMatchObject({ payload: { toolbar: {
    id: 'clear', target: { range: { start: { row: 4, col: 5 }, end: { row: 4, col: 5 } } },
  } } });
});

it('cancels a typed cell with Escape queued behind a pending peerless data jump', async () => {
  const host = peerlessHarness();
  const answer = deferred<xlsx.SelectionData>();
  host.selectionData.mockReturnValueOnce(answer.promise);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
  for (const key of ['Delete', 'a', 'Escape', 'Enter']) fireEvent.keyDown(scroll, { key });
  await act(async () => answer.resolve({ edge: { row: 3, col: 0 } }));
  expect(host.sent.some((command) => command.kind === 'editCell')).toBe(false);
});

const mod = isMacPlatform() ? { metaKey: true } : { ctrlKey: true };
const pasteKey = { key: 'v', ...mod };
const plainPasteKey = { ...pasteKey, shiftKey: true };

it('starts clipboard access in the key press behind a pending peerless data jump', async () => {
  const host = peerlessHarness();
  const answer = deferred<xlsx.SelectionData>();
  host.selectionData.mockReturnValueOnce(answer.promise);
  const clipboard = promisedClipboard();
  const readText = mock(async () => 'pasted');
  replaceClipboard('readText', readText);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
  fireEvent.keyDown(scroll, { key: 'c', ctrlKey: true });
  fireEvent.keyDown(scroll, plainPasteKey);
  expect(clipboard.write).toHaveBeenCalledTimes(1);
  expect(readText).toHaveBeenCalledTimes(1);
  pasteCells(fireEvent, scroll, 'pasted');
  expect(host.sent.some((command) => command.kind === 'select')).toBe(false);
  await act(async () => answer.resolve({ edge: { row: 3, col: 0 } }));
});

it('chains rapid peerless data jumps from the latest accepted target', async () => {
  const host = peerlessHarness();
  const first = deferred<xlsx.SelectionData>();
  host.selectionData.mockReturnValueOnce(first.promise).mockResolvedValueOnce({ edge: { row: 0, col: 9 } });
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  fireEvent.keyDown(scroll, { key: 'ArrowRight', ctrlKey: true });
  fireEvent.keyDown(scroll, { key: 'ArrowRight', ctrlKey: true });
  expect(host.selectionData).toHaveBeenCalledTimes(1);
  await act(async () => first.resolve({ edge: { row: 0, col: 3 } }));
  expect(host.selectionData.mock.calls[1]).toEqual([0, 0, 3, 'right']);
  expect(host.sent).toHaveLength(2);
  expect(host.sent[1]).toMatchObject({ kind: 'select', payload: { selection: { activeCell: { row: 0, col: 9 } } } });
});

it('keeps a pending jump when a region selection is acknowledged at a corner', async () => {
  const host = peerlessHarness();
  const edge = deferred<xlsx.SelectionData>();
  host.selectionData.mockResolvedValueOnce({ region: { top: 0, left: 0, bottom: 2, right: 2 } })
    .mockReturnValueOnce(edge.promise);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }); });
  fireEvent.keyDown(scroll, { key: 'ArrowRight', ctrlKey: true });
  await act(async () => host.ack(host.sent[0]!, { selection: {
    sheetId: 'sheet:0', range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
    activeCell: { row: 0, col: 0 },
  } }));
  await act(async () => edge.resolve({ edge: { row: 0, col: 2 } }));
  expect(host.sent).toHaveLength(2);
  expect(host.sent[1]).toMatchObject({ kind: 'select', payload: { selection: { activeCell: { row: 0, col: 2 } } } });
});

it('re-queries peerless data after a remote version change', async () => {
  const host = peerlessHarness();
  const first = deferred<xlsx.SelectionData>();
  const fresh = deferred<xlsx.SelectionData>();
  host.selectionData.mockReturnValueOnce(first.promise).mockReturnValueOnce(fresh.promise);
  const view = await host.mount();
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight', ctrlKey: true });
  host.session.confirmedBasis.version = 'v2';
  await act(async () => first.resolve({ edge: { row: 0, col: 3 } }));
  expect(host.selectionData).toHaveBeenCalledTimes(2);
  expect(host.sent).toHaveLength(0);
  await act(async () => fresh.resolve({ edge: { row: 0, col: 7 } }));
  expect(host.sent).toHaveLength(1);
  expect(host.sent[0]).toMatchObject({ kind: 'select', payload: { selection: { activeCell: { row: 0, col: 7 } } } });
});

it('falls back to the peerless directional limit after a query failure', async () => {
  const host = peerlessHarness();
  host.selectionData.mockRejectedValueOnce(new Error('Query failed'));
  const view = await host.mount();
  await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight', ctrlKey: true }); });
  expect(host.sent[0]).toMatchObject({ kind: 'select', payload: { selection: { activeCell: { row: 0, col: 16_383 } } } });
  expect(view.queryByRole('alert')).toBeNull();
});

it('default readiness opens one worker session without a main-thread engine or edit peer', async () => {
  const host = peerlessHarness();
  const engine = spyOn(xlsx, 'openWorkbook');
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  try {
    render(host.asyncEditor({ onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
    expect(engine).not.toHaveBeenCalled();
    const api = ready.mock.calls[0]![0];
    expect(api.hydrated).toBe(true);
    expect('handle' in api).toBe(false);
    expect(api.save).toBeFunction();
  } finally { engine.mockRestore(); }
});

it('saving while F2 prefill is pending waits for the seed and preserves the untouched cell', async () => {
  const host = peerlessHarness();
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  const view = render(host.asyncEditor({ onReady: ready }));
  await opened();
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  const prefill = deferred<Awaited<ReturnType<WorkbookSession['call']['cellInputs']>>>();
  const requested = host.cellInputs.mock.calls.length;
  host.cellInputs.mockImplementationOnce(() => prefill.promise);
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
  await waitFor(() => expect(host.cellInputs.mock.calls.length).toBeGreaterThan(requested));
  expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('initial');
  let saving!: Promise<unknown>;
  await act(async () => {
    saving = ready.mock.calls[0]![0].commands.execute('save', null);
    await Promise.resolve();
  });
  await act(async () => {});
  expect(host.session.save).not.toHaveBeenCalled();
  expect(view.getByTestId('xlsx-cell-editor')).toBeTruthy();
  await act(async () => prefill.resolve({ sheet: 0, version: 'v1',
    cells: [[{ a1: 'A1', input: 'initial', isFormula: false }]] }));
  const edits = host.sent.filter((command) => command.kind === 'editCell');
  await act(async () => {
    for (const command of host.sent) host.ack(command);
    await saving;
  });
  expect(edits).toEqual([]);
  expect(host.cells.get('0:0:0')).toBe('initial');
  expect(host.session.save).toHaveBeenCalledTimes(1);
  expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('initial');
});

for (const key of ['z', 'y', 'b', 'i']) {
  it(`routes Mod+${key} to the text input during an uncached pending prefill`, async () => {
    const host = peerlessHarness();
    const pending = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    host.cellInputs.mockReturnValue(pending.promise);
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor');
    expect(document.activeElement).toBe(input);
    fireEvent.keyDown(input, { key, ctrlKey: true });
    expect(host.sent).toEqual([]);
    expect(view.getByTestId('xlsx-cell-editor')).toBe(input);
    await act(async () =>
      pending.resolve({
        sheet: 0,
        version: 'v1',
        cells: [[{ a1: 'A1', input: 'initial', isFormula: false }]],
      }),
    );
  });
}

for (const reopen of [false, true]) {
  it(`updates B1 formula input when F2 interrupts its read${reopen ? ' and reopens after Escape' : ''}`, async () => {
    const host = peerlessHarness();
    host.cells.set('0:0:1', 'second');
    const view = await host.mount();
    const formula = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    expect(formula.value).toBe('initial');
    const focused = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    const prefill = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    host.cellInputs.mockReturnValueOnce(focused.promise);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    await waitFor(() => expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'B1', { decimal: '.', group: ',' }));
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    host.cellInputs.mockReturnValueOnce(prefill.promise);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    await act(async () =>
      focused.resolve({
        sheet: 0,
        version: 'v1',
        cells: [[{ a1: 'B1', input: 'second', isFormula: false }]],
      }),
    );
    expect(formula.value).toBe('second');
    if (reopen) {
      await act(async () =>
        fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), {
          key: 'Escape',
        }),
      );
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('second');
      expect(formula.value).toBe('second');
    }
    await act(async () =>
      prefill.resolve({
        sheet: 0,
        version: 'v1',
        cells: [[{ a1: 'B1', input: 'second', isFormula: false }]],
      }),
    );
  });
}

it('updates the focused formula input across a proposal refresh without a paint', async () => {
  let coordinator!: ReturnType<typeof peerlessInput.createPeerlessWorkerInputCoordinator>;
  const original = peerlessInput.createPeerlessWorkerInputCoordinator;
  const creating = spyOn(peerlessInput, 'createPeerlessWorkerInputCoordinator').mockImplementation((hooks) => {
    coordinator = original(hooks);
    return coordinator;
  });
  restorers.push(() => creating.mockRestore());
  const host = peerlessHarness();
  const view = await host.mount();
  const focused = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
  host.cellInputs.mockReturnValueOnce(focused.promise);
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
  await waitFor(() => expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'B1', { decimal: '.', group: ',' }));
  let ticket!: ReturnType<typeof coordinator.command>;
  act(() => {
    ticket = coordinator.command(
      {
        kind: 'applyOps',
        payload: { toolbar: { id: 'refreshProposals', args: null } },
      },
      { after: null, frame: undefined },
    );
  });
  await act(async () =>
    focused.resolve({
      sheet: 0,
      version: 'v1',
      cells: [[{ a1: 'B1', input: 'second', isFormula: false }]],
    }),
  );
  expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('second');
  await act(async () => {
    for (const command of host.sent) host.ack(command);
    await ticket.result;
  });
});

for (const cached of [true, false]) describe(`peerless F2 prefill keyboard replay (${cached ? 'cached' : 'uncached'})`, () => {
  const value = 'Q3 Sales Dashboard';
  const preview = cached ? value : '';
  const key = (input: HTMLInputElement, name: string, options: { ctrlKey?: boolean; metaKey?: boolean; altKey?: boolean; shiftKey?: boolean } = {}) => {
    const allowed = fireEvent.keyDown(input, { key: name, ...options });
    if (allowed && (options.ctrlKey || options.metaKey) && !options.altKey && name.toLowerCase() === 'a') input.select();
  };
  const type = (input: HTMLInputElement, text: string) => {
    act(() => {
      const allowed = input.dispatchEvent(new InputEvent('beforeinput', {
        bubbles: true, cancelable: true, inputType: 'insertText', data: text,
      }));
      if (allowed) {
        const previous = input.value;
        input.setRangeText(text, input.selectionStart ?? 0, input.selectionEnd ?? 0, 'end');
        const value = input.value;
        const caret = input.selectionStart ?? value.length;
        input.value = previous;
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value);
        input.setSelectionRange(caret, caret);
        input.dispatchEvent(new Event('input', { bubbles: true }));
      }
    });
  };
  const end = (input: HTMLInputElement, data: string) => {
    const event = new Event('compositionend', { bubbles: true });
    Object.defineProperty(event, 'data', { value: data });
    fireEvent(input, event);
  };
  const setup = async (onSave: (bytes: Uint8Array) => void = () => {}) => {
    const host = peerlessHarness();
    host.cells.set('0:0:0', value);
    const focused = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    const read = host.cellInputs.getMockImplementation()!;
    if (!cached) host.cellInputs.mockReturnValue(focused.promise);
    const view = await host.mount(onSave);
    host.cellInputs.mockImplementation(read);
    const prefill = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    const requested = host.cellInputs.mock.calls.length;
    host.cellInputs.mockReturnValueOnce(prefill.promise);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    await waitFor(() => expect(host.cellInputs.mock.calls.length).toBeGreaterThan(requested));
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    const resolve = () => act(async () => {
      const result = { sheet: 0, version: 'v1', cells: [[{ a1: 'A1', input: value, isFormula: false }]] };
      focused.resolve(result);
      prefill.resolve(result);
    });
    return { host, view, input, resolve };
  };

  it('selects all before prefill and replaces after prefill', async () => {
    const { input, resolve } = await setup();
    key(input, 'a', { ctrlKey: true });
    await resolve();
    type(input, 'probe');
    expect(input.value).toBe('probe');
  });

  it('selects all and replaces before prefill', async () => {
    const { input, resolve } = await setup();
    key(input, 'a', { ctrlKey: true });
    type(input, 'probe');
    await resolve();
    expect(input.value).toBe('probe');
  });

  it('appends at the end after prefill', async () => {
    const { input, resolve } = await setup();
    await resolve();
    type(input, 'X');
    expect(input.value).toBe(`${value}X`);
    expect(input.selectionStart).toBe(value.length + 1);
  });

  it('appends at the end before prefill', async () => {
    const { input, resolve } = await setup();
    type(input, 'X');
    await resolve();
    expect(input.value).toBe(`${value}X`);
    expect(input.selectionStart).toBe(value.length + 1);
  });

  it('replays native selection against the visible value before prefill', async () => {
    const { input, resolve } = await setup();
    input.select();
    key(input, 'Delete');
    type(input, 'X');
    await resolve();
    expect(input.value).toBe(cached ? 'X' : `${value}X`);
    expect(input.selectionStart).toBe(cached ? 1 : value.length + 1);
  });

  it('closes Enter immediately and commits once after replay with the selection moved down', async () => {
    const { host, view, input, resolve } = await setup();
    key(input, 'a', { ctrlKey: true });
    type(input, 'probe');
    key(input, 'Enter');
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(host.sent.filter((command) => command.kind === 'editCell')).toEqual([]);
    await resolve();
    const edits = host.sent.filter((command) => command.kind === 'editCell');
    expect(edits).toHaveLength(1);
    expect(edits[0]).toMatchObject({ payload: { args: [0, 0, 0, 'probe'], selection: {
      range: { kind: 'rowCol', start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
    } } });
  });

  for (const [platform, modifier] of [['Linux', { ctrlKey: true }], ['MacIntel', { metaKey: true }]] as const) {
    it(`replaces a held seed with select all, Delete and typed keys on ${platform}`, async () => {
      const previous = Object.getOwnPropertyDescriptor(navigator, 'platform');
      Object.defineProperty(navigator, 'platform', { configurable: true, value: platform });
      restorers.push(() => { if (previous) Object.defineProperty(navigator, 'platform', previous); else Reflect.deleteProperty(navigator, 'platform'); });
      const { host, view, input, resolve } = await setup();
      const text = 'saved edit';
      key(input, 'a', modifier);
      key(input, 'Delete');
      for (const character of text) { key(input, character); type(input, character); }
      expect(host.sent.filter((command) => command.kind === 'editCell')).toEqual([]);
      await resolve();
      expect(input.value).toBe(text);
      expect(input.selectionStart).toBe(text.length);
      key(input, 'Enter');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      await waitFor(() => expect(host.sent.some((command) => command.kind === 'editCell')).toBe(true));
      const edits = host.sent.filter((command) => command.kind === 'editCell');
      expect(edits).toHaveLength(1);
      expect(edits[0]).toMatchObject({ payload: { args: [0, 0, 0, text] } });
    });
  }

  it('drops held keys and closes immediately on Escape', async () => {
    const { host, view, input, resolve } = await setup();
    type(input, 'X');
    key(input, 'Escape');
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    await resolve();
    expect(host.sent.filter((command) => command.kind === 'editCell')).toEqual([]);
    expect(host.cells.get('0:0:0')).toBe(value);
  });

  it('commits an untouched prefilled cell without an edit', async () => {
    const { host, input, resolve } = await setup();
    await resolve();
    key(input, 'Enter');
    expect(host.sent.filter((command) => command.kind === 'editCell')).toEqual([]);
    expect(host.cells.get('0:0:0')).toBe(value);
  });

  it('loads F2 on the next cell when the previous edit is refused', async () => {
    const host = peerlessHarness();
    host.cells.set('0:1:0', 'below');
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'a' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'abc' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(scroll, { key: 'F2' });
    await act(async () => host.ack(host.sent.find((command) => command.kind === 'editCell')!, { status: 'refused' }));
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(view.getByTestId('xlsx-refused-draft').textContent).toBe('abc');
    await waitFor(() => expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('below'));
    expect(host.cells.get('0:0:0')).toBe('initial');
  });

  it('loads F2 while an earlier refused edit is still listed', async () => {
    const host = peerlessHarness();
    host.cells.set('0:2:0', 'third');
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'r' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(scroll, { key: 'n' });
    await act(async () => host.ack(host.sent[0]!, { status: 'refused' }));
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => host.ack(host.sent.find((command) => command.kind === 'editCell' && command.payload.args[3] === 'n')!));
    fireEvent.keyDown(scroll, { key: 'F2' });
    await act(async () => {});
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    await waitFor(() => expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('third'));
    expect(view.getByTestId('xlsx-refused-draft').textContent).toBe('r');
  });

  describe('prefill reservation regressions', () => {
    const acknowledge = (host: ReturnType<typeof peerlessHarness>, history?: string[]) => {
      const submit = host.session.submit;
      host.session.submit = (command) => {
        const result = submit(command);
        queueMicrotask(() => {
          if (command.kind === 'editCell') history?.push(host.cells.get('0:0:0')!);
          if (command.kind === 'undo' && history) host.cells.set('0:0:0', history.pop()!);
          host.ack(command, { paint: true });
        });
        return result;
      };
      restorers.push(() => { host.session.submit = submit; });
    };

    it('includes held input in saved bytes before saving', async () => {
      const delivered = mock((_bytes: Uint8Array) => {});
      const { host, input, resolve } = await setup(delivered);
      acknowledge(host);
      const save = spyOn(host.session, 'save').mockImplementation(async () => new TextEncoder().encode(host.cells.get('0:0:0')));
      restorers.push(() => save.mockRestore());
      type(input, 'X');
      let saving!: Promise<unknown>;
      await act(async () => { saving = host.commands().execute('save', null); });
      await resolve();
      await act(async () => { await saving; });
      expect(host.sent.filter((command) => command.kind === 'editCell').map((command) => command.payload.args))
        .toEqual([[0, 0, 0, `${value}X`]]);
      expect(new TextDecoder().decode(delivered.mock.calls[0]![0])).toBe(`${value}X`);
    });

    it('closes and moves immediately so the next cell accepts typing in order', async () => {
      const { host, view, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      key(input, 'Enter');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'Y' });
      key(view.getByTestId('xlsx-cell-editor') as HTMLInputElement, 'Enter');
      await resolve();
      await waitFor(() => expect(host.cells.get('0:1:0')).toBe('Y'));
      expect(host.sent.filter((command) => command.kind === 'editCell').map((command) => command.payload.args))
        .toEqual([[0, 0, 0, `${value}X`], [0, 1, 0, 'Y']]);
    });

    it('keeps the earlier committed input when Escape follows Enter', async () => {
      const { host, view, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      key(input, 'Enter');
      fireEvent.keyDown(view.queryByTestId('xlsx-cell-editor') ?? view.getByTestId('xlsx-scroll'), { key: 'Escape' });
      await resolve();
      await waitFor(() => expect(host.cells.get('0:0:0')).toBe(`${value}X`));
      expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
    });

    it('retains a refused reserved edit without refocusing the previous cell', async () => {
      const { host, view, input, resolve } = await setup();
      type(input, 'X');
      key(input, 'Enter');
      await resolve();
      const edit = host.sent.find((command) => command.kind === 'editCell')!;
      await act(async () => host.ack(edit, { status: 'refused' }));
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A2');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect(document.activeElement).toBe(view.getByTestId('xlsx-keyboard-field'));
      expect(view.getByTestId('xlsx-refused-draft').textContent).toBe(`${value}X`);
      expect(host.cells.get('0:0:0')).toBe(value);
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown' });
      await act(async () => {});
      expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
      expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select' });
    });

    it('reads the reserved edit when F2 reopens the same cell', async () => {
      const { host, view, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      const scroll = view.getByTestId('xlsx-scroll');
      fireEvent.mouseDown(scroll, { clientX: 150, clientY: 40 });
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      fireEvent.mouseDown(scroll, { clientX: 20, clientY: 10 });
      fireEvent.keyDown(scroll, { key: 'F2' });
      await resolve();
      const reopened = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
      await waitFor(() => expect(reopened.value).toBe(`${value}X`));
      type(reopened, 'Y');
      key(reopened, 'Enter');
      await waitFor(() => expect(host.cells.get('0:0:0')).toBe(`${value}XY`));
      expect(host.sent.filter((command) => command.kind === 'editCell').map((command) => command.payload.args[3]))
        .toEqual([`${value}X`, `${value}XY`]);
    });

    it('orders click-away input before Undo and reverts that edit', async () => {
      const { host, view, input, resolve } = await setup();
      const history: string[] = ['older'];
      acknowledge(host, history);
      type(input, 'X');
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 150, clientY: 40 });
      let undo!: Promise<unknown>;
      await act(async () => { undo = host.commands().execute('undo', null); });
      await resolve();
      await act(async () => { await undo; });
      expect(host.sent.filter((command) => command.kind === 'editCell' || command.kind === 'undo').map((command) => command.kind))
        .toEqual(['editCell', 'undo']);
      expect(host.cells.get('0:0:0')).toBe(value);
    });

    it('replays held text and an IME result against the current cell input', async () => {
      const { host, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: '変' } });
      end(input, '変');
      await act(async () => { await Promise.resolve(); });
      fireEvent.keyUp(input, { key: 'Enter' });
      key(input, 'Enter');
      await resolve();
      await waitFor(() => expect(host.cells.get('0:0:0')).toBe(`${value}X変`));
    });

    it('waits for composition to finish if the prefill arrives during IME', async () => {
      const { host, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: '変' } });
      await resolve();
      expect(input.value).toBe('変');
      end(input, '変');
      await act(async () => { await Promise.resolve(); });
      fireEvent.keyUp(input, { key: 'Enter' });
      key(input, 'Enter');
      await waitFor(() => expect(host.cells.get('0:0:0')).toBe(`${value}X変`));
    });

    it('keeps one IME insert when trailing native input follows the replay', async () => {
      const { host, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: `${preview}仮` } });
      end(input, '変');
      await act(async () => { await Promise.resolve(); });
      await resolve();
      expect(input.value).toBe(`${value}X変`);
      fireEvent.change(input, { target: { value: `${preview}変` } });
      expect(input.value).toBe(`${value}X変`);
      type(input, '変');
      expect(input.value).toBe(`${value}X変`);
      fireEvent.keyUp(input, { key: 'Enter' });
      key(input, 'Enter');
      await waitFor(() => expect(host.cells.get('0:0:0')).toBe(`${value}X変`));
      expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
    });

    it('captures the final loading IME value on toolbar blur and restores keyboard focus', async () => {
      const { host, view, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: '仮' } });
      input.addEventListener('blur', () => {
        input.value = '変';
        end(input, '変');
      }, { once: true });
      let bold!: Promise<unknown>;
      await act(async () => { bold = host.commands().execute('bold', null); });
      await resolve();
      await act(async () => { await bold; });
      expect(host.sent.filter((command) => command.kind === 'editCell').map((command) => command.payload.args))
        .toEqual([[0, 0, 0, `${value}X変`]]);
      expect(document.activeElement).toBe(view.getByTestId('xlsx-keyboard-field'));
    });

    it('holds successive IME results once and preserves them when a later composition cancels', async () => {
      const { host, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: `${preview}変` } });
      end(input, '変');
      await act(async () => {});
      input.setSelectionRange(preview.length + 1, preview.length + 1);
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: `${preview}変仮` } });
      end(input, '数');
      await act(async () => {});
      fireEvent.change(input, { target: { value: `${preview}変数` } });
      input.setSelectionRange(preview.length + 2, preview.length + 2);
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: `${preview}変数仮` } });
      end(input, '');
      await act(async () => {});
      fireEvent.change(input, { target: { value: `${preview}変数` } });
      await resolve();
      expect(input.value).toBe(`${value}X変数`);
      fireEvent.keyUp(input, { key: 'Enter' });
      key(input, 'Enter');
      await waitFor(() => expect(host.cells.get('0:0:0')).toBe(`${value}X変数`));
      expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
    });

    it('reserves a loading IME commit when blur follows compositionend in the same task', async () => {
      const { host, view, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: '変' } });
      end(input, '変');
      fireEvent.blur(input);
      await resolve();
      await waitFor(() => expect(host.cells.get('0:0:0')).toBe(`${value}X変`));
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
    });

    it('includes a detached held commit in Save', async () => {
      const { host, view, input, resolve } = await setup();
      acknowledge(host);
      const saved: string[] = [];
      const save = spyOn(host.session, 'save').mockImplementation(async () => {
        saved.push(host.cells.get('0:0:0')!);
        return new TextEncoder().encode(saved[saved.length - 1]);
      });
      restorers.push(() => save.mockRestore());
      type(input, 'X');
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 150, clientY: 40 });
      let saving!: Promise<unknown>;
      await act(async () => { saving = host.commands().execute('save', null); });
      expect(save).not.toHaveBeenCalled();
      await resolve();
      await act(async () => { await saving; });
      expect(host.cells.get('0:0:0')).toBe(`${value}X`);
      expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
      expect(host.session.save).toHaveBeenCalledTimes(1);
      expect(saved).toEqual([`${value}X`]);
    });

    it('drains held input before the read-only fence', async () => {
      const { host, view, input, resolve } = await setup();
      acknowledge(host);
      type(input, 'X');
      host.setReadOnly(view, true);
      await resolve();
      await waitFor(() => expect(host.sent.some((command) => command.kind === 'setReadOnly')).toBe(true));
      expect(host.sent.filter((command) => command.kind === 'editCell' || command.kind === 'setReadOnly').map((command) => command.kind))
        .toEqual(['editCell', 'setReadOnly']);
      expect(host.cells.get('0:0:0')).toBe(`${value}X`);
    });

    it('uses non-mac Ctrl Shift Left to replace only the last word', async () => {
      const platform = Object.getOwnPropertyDescriptor(navigator, 'platform');
      Object.defineProperty(navigator, 'platform', { configurable: true, value: 'Linux' });
      restorers.push(() => { if (platform) Object.defineProperty(navigator, 'platform', platform); else Reflect.deleteProperty(navigator, 'platform'); });
      const { input, resolve } = await setup();
      key(input, 'ArrowLeft', { ctrlKey: true, shiftKey: true });
      type(input, 'X');
      await resolve();
      expect(input.value).toBe('Q3 Sales X');
    });

    it('uses mac Option Shift Left for words and Cmd Left for the line', async () => {
      const platform = Object.getOwnPropertyDescriptor(navigator, 'platform');
      Object.defineProperty(navigator, 'platform', { configurable: true, value: 'MacIntel' });
      restorers.push(() => { if (platform) Object.defineProperty(navigator, 'platform', platform); else Reflect.deleteProperty(navigator, 'platform'); });
      const { input, resolve } = await setup();
      key(input, 'ArrowLeft', { altKey: true, shiftKey: true });
      type(input, 'X');
      key(input, 'ArrowLeft', { metaKey: true });
      type(input, 'Y');
      await resolve();
      expect(input.value).toBe('YQ3 Sales X');
    });

    for (const scenario of [
      { name: 'Home and Delete', platform: 'Linux', keys: [{ key: 'Home' }, { key: 'Delete' }], expected: value.slice(1) },
      { name: 'Ctrl Backspace', platform: 'Linux', keys: [{ key: 'Backspace', ctrlKey: true }], expected: 'Q3 Sales ' },
      { name: 'Option Delete', platform: 'MacIntel', keys: [{ key: 'Home' }, { key: 'Delete', altKey: true }], expected: ' Sales Dashboard' },
      { name: 'Cmd Backspace', platform: 'MacIntel', keys: [{ key: 'Backspace', metaKey: true }], expected: '' },
    ]) it(`replays ${scenario.name} in the grid while cell geometry is pending`, async () => {
      const platform = Object.getOwnPropertyDescriptor(navigator, 'platform');
      Object.defineProperty(navigator, 'platform', { configurable: true, value: scenario.platform });
      restorers.push(() => { if (platform) Object.defineProperty(navigator, 'platform', platform); else Reflect.deleteProperty(navigator, 'platform'); });
      const host = peerlessHarness();
      const view = await host.mount();
      const geometry = deferred<xlsx.WorkbookCellGeometry>();
      host.cellGeometry.mockReturnValueOnce(geometry.promise);
      host.selectionData.mockResolvedValueOnce({ edge: { row: 250, col: 0 } });
      const scroll = view.getByTestId('xlsx-scroll');
      await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
      act(() => host.ack(host.sent[0]!, { paint: true }));
      acknowledge(host);
      const prefill = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
      const inputs = host.cellInputs.getMockImplementation()!;
      host.cellInputs.mockImplementation((sheet, a1) => a1 === 'A251' ? prefill.promise : inputs(sheet, a1));
      fireEvent.keyDown(scroll, { key: 'F2' });
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      for (const event of scenario.keys) fireEvent.keyDown(scroll, event);
      fireEvent.keyDown(scroll, { key: 'Enter' });
      await act(async () => prefill.resolve({ sheet: 0, version: 'v1', cells: [[{ a1: 'A251', input: value, isFormula: false }]] }));
      await waitFor(() => expect(host.sent.some((command) => command.kind === 'editCell')).toBe(true));
      expect(host.sent.filter((command) => command.kind === 'editCell')[0]).toMatchObject({ payload: { args: [0, 250, 0, scenario.expected] } });
      await act(async () => geometry.resolve({ sheet: 0, version: 'v1', rect: { x: 0, y: 6000, w: 96, h: 24 }, scrollPosition: { x: 0, y: 6000 } }));
    });
  });

  it('commits held input on blur without taking focus back from the host', async () => {
    const { host, input, resolve } = await setup();
    const button = document.createElement('button');
    document.body.appendChild(button);
    try {
      type(input, 'X');
      act(() => button.focus());
      expect(host.sent.filter((command) => command.kind === 'editCell')).toEqual([]);
      await resolve();
      const edits = host.sent.filter((command) => command.kind === 'editCell');
      expect(edits).toHaveLength(1);
      expect(edits[0]).toMatchObject({ payload: { args: [0, 0, 0, `${value}X`] } });
      expect(document.activeElement).toBe(button);
    } finally { button.remove(); }
  });

  it('appends an Option-composed character in the grid while cell geometry is pending', async () => {
    const platform = Object.getOwnPropertyDescriptor(navigator, 'platform');
    Object.defineProperty(navigator, 'platform', { configurable: true, value: 'MacIntel' });
    restorers.push(() => { if (platform) Object.defineProperty(navigator, 'platform', platform); else Reflect.deleteProperty(navigator, 'platform'); });
    const host = peerlessHarness();
    const view = await host.mount();
    const geometry = deferred<xlsx.WorkbookCellGeometry>();
    host.cellGeometry.mockReturnValueOnce(geometry.promise);
    host.selectionData.mockResolvedValueOnce({ edge: { row: 250, col: 0 } });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
    act(() => host.ack(host.sent[0]!, { paint: true }));
    fireEvent.keyDown(scroll, { key: 'a' });
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    fireEvent.keyDown(scroll, { key: '@', altKey: true });
    fireEvent.keyDown(scroll, { key: 'Enter' });
    expect(host.sent.filter((command) => command.kind === 'editCell')[0]).toMatchObject({ payload: { args: [0, 250, 0, 'a@'] } });
    await act(async () => geometry.resolve({ sheet: 0, version: 'v1', rect: { x: 0, y: 6000, w: 96, h: 24 }, scrollPosition: { x: 0, y: 6000 } }));
  });
});

it('keeps a running autosave from an onSave the host has taken away', async () => {
  const host = peerlessHarness();
  const delivered = mock((_bytes: Uint8Array) => {});
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  const view = render(host.asyncEditor({ onReady: ready, onSave: delivered, autosave: { idleMs: 500 } }));
  await opened();
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  const clock = selectionClock();
  const bytes = Promise.withResolvers<Uint8Array>();
  const save = spyOn(host.session, 'save').mockImplementation(() => bytes.promise);
  restorers.push(clock.restore, () => save.mockRestore());
  let acked = 0;
  const settle = async (ms = 0) => {
    await act(async () => { await clock.tick(ms); });
    await act(async () => { while (acked < host.sent.length) host.ack(host.sent[acked++]!, { paint: true }); });
  };
  await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' }); });
  fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
  await settle();
  await settle(501);
  expect(save).toHaveBeenCalledTimes(1);
  view.rerender(host.asyncEditor({ onReady: ready }));
  await act(async () => { bytes.resolve(Uint8Array.of(7)); });
  await settle();
  expect(delivered).not.toHaveBeenCalled();
});

it('autosaves committed cells without submitting the next draft, even after retries run out', async () => {
  const host = peerlessHarness();
  const delivered = mock((_bytes: Uint8Array) => {});
  const states: string[] = [];
  const view = await host.mount(delivered, false, {
    autosave: { idleMs: 500, retryMs: 500, maxRetries: 1 }, onSaveState: (state) => states.push(state),
  });
  const clock = selectionClock();
  const save = spyOn(host.session, 'save').mockImplementation(async () =>
    new TextEncoder().encode(JSON.stringify(Object.fromEntries(host.cells))));
  restorers.push(clock.restore, () => save.mockRestore());
  const scroll = view.getByTestId('xlsx-scroll');
  const input = () => view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
  let acked = 0;
  const settle = async (ms = 0) => {
    await act(async () => { await clock.tick(ms); });
    await act(async () => {
      while (acked < host.sent.length) host.ack(host.sent[acked++]!, { paint: true });
    });
  };

  await act(async () => { fireEvent.keyDown(scroll, { key: 'a' }); });
  fireEvent.keyDown(input(), { key: 'Enter' });
  await settle();
  expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A2');
  fireEvent.keyDown(scroll, { key: 'x' });
  await settle(501);
  expect(delivered).not.toHaveBeenCalled();
  expect(states.slice(-2)).toEqual(['saving', 'dirty']);
  expect(input().value).toBe('x');
  await settle(500);
  expect(states.filter((state) => state === 'saving')).toHaveLength(2);
  expect(delivered).not.toHaveBeenCalled();
  fireEvent.keyDown(input(), { key: 'Escape' });
  expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  expect(host.cells.has('0:1:0')).toBe(false);
  const formula = view.getByTestId('xlsx-formula-input');
  act(() => formula.focus());
  await settle(500);
  expect(document.activeElement).toBe(formula);
  expect(delivered).toHaveBeenCalledTimes(1);
  expect(JSON.parse(new TextDecoder().decode(delivered.mock.calls[0]![0]))).toEqual({ '0:0:0': 'a' });

  act(() => scroll.focus());
  await act(async () => { fireEvent.keyDown(scroll, { key: 'b' }); });
  fireEvent.keyDown(input(), { key: 'Enter' });
  await settle();
  await settle(501);
  expect(delivered).toHaveBeenCalledTimes(2);
  expect(JSON.parse(new TextDecoder().decode(delivered.mock.calls[1]![0]))).toEqual({ '0:0:0': 'a', '0:1:0': 'b' });
});

async function submitPostponedFormula(status: 'noop' | 'applied') {
  const host = peerlessHarness();
  Object.assign(host.session.call, { version: async () => host.session.confirmedBasis.version });
  let api!: XlsxAsyncEditorApi;
  const delivered = mock((_bytes: Uint8Array) => {});
  const states: string[] = [];
  const view = await host.mount(delivered, false, {
    onReady(ready) { api = ready; host.ready(ready); },
    autosave: { idleMs: 500, retryMs: 500, maxRetries: 1 }, onSaveState: (state) => states.push(state),
  });
  const clock = selectionClock();
  restorers.push(clock.restore);
  const elapse = async (ms: number) => { await act(async () => { await clock.tick(ms); }); };
  await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' }); });
  fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
  await act(async () => host.ack(await host.commandAt(0), { paint: true }));
  expect(host.cells.get('0:0:0')).toBe('a');

  const formula = view.getByTestId('xlsx-formula-input');
  fireEvent.change(formula, { target: { value: 'x' } });
  if (status === 'noop') fireEvent.change(formula, { target: { value: '' } });
  await elapse(1500);
  expect(states.slice(-4)).toEqual(['saving', 'dirty', 'saving', 'dirty']);
  expect(delivered).not.toHaveBeenCalled();

  await act(async () => {
    const reading = api.version();
    const command = await host.commandAt(1);
    expect(command).toMatchObject({ kind: 'editCell', payload: { args: [0, 1, 0, status === 'noop' ? '' : 'x'] } });
    if (status === 'noop') {
      host.push({ throughSeq: command.seq, version: host.session.confirmedBasis.version,
        statuses: [{ seq: command.seq, status, committed: false }] });
    } else host.ack(command);
    await reading;
  });
  return { delivered, elapse, formula };
}

it('resumes autosave on a no-op formula acknowledgement after retries run out', async () => {
  const { delivered, elapse } = await submitPostponedFormula('noop');
  await elapse(1000);
  expect(delivered).toHaveBeenCalledTimes(1);
});

it('keeps a postponed autosave clean when the formula bar publishes after saving', async () => {
  const { delivered, elapse, formula } = await submitPostponedFormula('applied');
  await elapse(500);
  expect(delivered).toHaveBeenCalledTimes(1);
  fireEvent.keyDown(formula, { key: 'Escape' });
  await elapse(500);
  expect(delivered).toHaveBeenCalledTimes(1);
});

it('reports a failed save request and delivery while the workbook stays open', async () => {
  const host = peerlessHarness();
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  const requested = new Error('Save request failed');
  const delivered = new Error('Delivery failed');
  const onError = mock((_error: Error, _info?: { recoverable: boolean }) => { throw new Error('Host report failed'); });
  let first = true;
  render(host.asyncEditor({ onReady: ready, onError, onSaveRequest: () => {
    if (first) { first = false; throw requested; }
    return true;
  }, onSave: () => { throw delivered; } }));
  await opened();
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  const api = ready.mock.calls[0]![0];
  for (const failure of [requested, delivered]) {
    await act(async () => { expect(await api.commands.execute('save', null)).toMatchObject({ ok: false }); });
    expect(onError.mock.lastCall).toHaveLength(2);
    expect(onError.mock.lastCall).toEqual([failure, { recoverable: true }]);
  }
  expect(onError).toHaveBeenCalledTimes(2);
  expect(api.hydrated).toBe(true);
});

for (const decision of [true, false, undefined]) {
  it(`peerless save uses the host decision (${String(decision)})`, async () => {
    const host = peerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const requested = mock(async () => decision);
    const delivered = mock((_bytes: Uint8Array) => {});
    render(host.asyncEditor({ onReady: ready, onSaveRequest: requested, onSave: delivered }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    let result!: unknown;
    await act(async () => { result = await ready.mock.calls[0]![0].commands.execute('save', null); });
    expect(result).toEqual({ ok: true, status: decision === true ? 'executed' : 'noop' });
    expect(requested).toHaveBeenCalledTimes(1);
    expect(host.session.save).toHaveBeenCalledTimes(decision === true ? 1 : 0);
    expect(delivered).toHaveBeenCalledTimes(decision === true ? 1 : 0);
  });
}

describe('slow workbook saves', () => {
  const message = 'Saving is taking longer than usual.';

  function saveClock() {
    const clock = selectionClock();
    restorers.push(clock.restore);
    return (ms: number) => act(async () => { await clock.tick(ms); });
  }

  it('shows a status after 30 seconds for a save command and stays quiet for api.save()', async () => {
    const host = peerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ onReady: ready, onSave: () => {} }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const api = ready.mock.calls[0]![0];
    const elapse = saveClock();
    const direct = deferred<Uint8Array>();
    const command = deferred<Uint8Array>();
    const save = spyOn(host.session, 'save')
      .mockImplementationOnce(() => direct.promise).mockImplementationOnce(() => command.promise);
    restorers.push(() => save.mockRestore());
    const saving = api.save();
    await elapse(30_000);
    expect(save).toHaveBeenCalledTimes(1);
    expect(view.queryByText(message)).toBeNull();
    await act(async () => { direct.resolve(Uint8Array.of(1)); await saving; });

    const requested = api.commands.execute('save', null);
    await elapse(29_900);
    expect(save).toHaveBeenCalledTimes(2);
    expect(view.queryByText(message)).toBeNull();
    await elapse(100);
    expect(view.getByText(message).getAttribute('role')).toBe('status');
    await act(async () => { command.resolve(Uint8Array.of(2)); await requested; });
    expect(view.queryByText(message)).toBeNull();
  });

  it('keeps one deadline for repeated requests and replaces the status with the save error', async () => {
    const host = peerlessHarness(true);
    const decision = deferred<boolean>();
    const onSaveRequest = mock(() => decision.promise);
    const view = await host.mount(undefined, false, { onSaveRequest });
    const elapse = saveClock();
    fireEvent.click(view.getByTestId('xlsx-save'));
    await elapse(29_900);
    expect(fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ...mod })).toBe(false);
    await elapse(100);
    expect(view.getAllByText(message)).toHaveLength(1);
    expect(onSaveRequest).toHaveBeenCalledTimes(1);
    await act(async () => decision.reject(new Error('Upload failed')));
    expect(view.queryByText(message)).toBeNull();
    expect(view.getByTestId('xlsx-input-refusal').textContent).toBe('The workbook could not be saved. Your changes are still here.');
  });

  it('leaves another failure visible while a save takes long', async () => {
    replacePrint(() => { throw new Error('Host print failed'); });
    const host = peerlessHarness();
    const decision = deferred<boolean>();
    const view = await host.mount(undefined, false, { onSaveRequest: () => decision.promise });
    const elapse = saveClock();
    const saving = host.commands().execute('save', null);
    await elapse(30_000);
    expect(view.getByText(message)).toBeTruthy();
    await act(async () => { await host.commands().execute('print', null); });
    expect(view.getByTestId('xlsx-input-refusal')).toBeTruthy();
    expect(view.getByText(message)).toBeTruthy();
    await act(async () => { decision.resolve(false); await saving; });
  });

  it('says nothing about a save of a stopped workbook', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { onSaveRequest: () => new Promise(() => {}) });
    const elapse = saveClock();
    await act(async () => host.fail(new SessionFailure('crash', 'Worker stopped')));
    void host.commands().execute('save', null);
    await elapse(30_000);
    expect(view.queryByText(message)).toBeNull();
  });

  it('starts a fresh deadline when the file changes during a save', async () => {
    const host = peerlessHarness();
    const first = deferred<boolean>();
    const next = deferred<boolean>();
    const view = await host.mount(undefined, false, { onSaveRequest: () => first.promise });
    const elapse = saveClock();
    const old = host.commands().execute('save', null);
    await elapse(29_900);
    host.replace(view, file.slice(), { onSaveRequest: () => next.promise });
    await opened();
    await waitFor(() => expect(host.ready).toHaveBeenCalledTimes(2));
    await elapse(30_000);
    expect(view.queryByText(message)).toBeNull();
    const current = host.commands().execute('save', null);
    await elapse(29_900);
    expect(view.queryByText(message)).toBeNull();
    await elapse(100);
    expect(view.getByText(message).getAttribute('role')).toBe('status');
    await act(async () => { first.resolve(false); await old; });
    expect(view.getByText(message)).toBeTruthy();
    await act(async () => { next.resolve(false); await current; });
    expect(view.queryByText(message)).toBeNull();
  });
});

describe('peerless chrome locale', () => {
  beforeEach(() => {
    const originalRect = HTMLElement.prototype.getBoundingClientRect;
    HTMLElement.prototype.getBoundingClientRect = function (this: HTMLElement) {
      if (this.getAttribute('role') !== 'toolbar') return originalRect.call(this);
      return { width: 4000, height: 28, top: 0, left: 0, right: 4000, bottom: 28, x: 0, y: 0, toJSON() {} } as DOMRect;
    };
    restorers.push(() => { HTMLElement.prototype.getBoundingClientRect = originalRect; });
  });

  const german = { _lang: 'de', toolbar: { bold: 'Fett', formulaBarLabel: 'Formelzeile',
    formulaPlaceholder: 'Wert oder Formel', nameBoxPlaceholder: 'Zelle' },
    editor: { appLabel: 'Tabelleneditor', sheetTabsLabel: 'Tabellen', openError: 'Öffnen fehlgeschlagen',
      stoppedError: 'Der Editor hat ein Problem' },
    a11y: { gridLabel: 'Tabellenraster' },
    commands: { reasons: { nothingToUndo: 'Nichts rückgängig zu machen.', inputFailed: 'Eingabe fehlgeschlagen.',
      readOnly: 'Diese Arbeitsmappe ist schreibgeschützt.' } },
  };
  const french = { _lang: 'fr', toolbar: { bold: 'Gras', formulaBarLabel: 'Barre de formule',
    formulaPlaceholder: 'Valeur ou formule', nameBoxPlaceholder: 'Cellule' },
    editor: { appLabel: 'Éditeur de tableau', sheetTabsLabel: 'Feuilles', openError: 'Échec de chargement',
      stoppedError: "L'éditeur a rencontré un problème" },
    a11y: { gridLabel: 'Grille de tableau' },
    commands: { reasons: { nothingToUndo: 'Rien à annuler.', inputFailed: 'Échec de saisie.',
      readOnly: 'Ce classeur est en lecture seule.' } },
  };

  it('sends host Undo behind unacknowledged text with empty history', async () => {
    const host = peerlessHarness();
    host.push({ throughSeq: 0, version: 'v1', statuses: [], editState: { canUndo: false, canRedo: false } });
    const ready = deferred<XlsxAsyncEditorApi>();
    let view!: ReturnType<typeof render>;
    await act(async () => {
      view = render(<XlsxEditor file={file} onReady={(api) => { ready.resolve(api); }} />);
    });
    await tick();
    const api = await ready.promise;
    expect(api.commands.getState('undo').enabled).toBe(false);
    let submitted = deferred<PeerlessWorkerCommand>();
    const submit = host.session.submit.bind(host.session);
    host.session.submit = (command) => { const result = submit(command); submitted.resolve(command); return result; };
    act(() => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' }));
    let edit!: PeerlessWorkerCommand;
    await act(async () => {
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      edit = await submitted.promise;
    });
    expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'x'] } });
    expect(api.commands.getState('undo').enabled).toBe(true);
    submitted = deferred<PeerlessWorkerCommand>();
    let undo!: Promise<unknown>;
    let command!: PeerlessWorkerCommand;
    let settled = false;
    await act(async () => {
      undo = api.commands.execute('undo', null).then((result) => { settled = true; return result; });
      command = await submitted.promise;
    });
    expect(host.session.editState.canUndo).toBe(false);
    expect(host.session.throughSeq).toBe(0);
    expect(host.sent.map((entry) => entry.kind)).toEqual(['editCell', 'undo']);
    expect(command.seq).toBeGreaterThan(edit.seq);
    expect(settled).toBe(false);
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    await act(async () => { host.ack(edit); host.ack(command); expect(await undo).toMatchObject({ ok: true }); });
    expect(settled).toBe(true);
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
  });

  for (const entry of ['public', 'standalone'] as const) {
    it(`localizes a ${entry} worker read-only refusal after a locale change`, async () => {
      const host = peerlessHarness();
      const ready = deferred<XlsxAsyncEditorApi>();
      const onReady = (api: XlsxAsyncEditorApi) => { ready.resolve(api); };
      const editor = (i18n: typeof german) => entry === 'public'
        ? <XlsxEditor file={file} i18n={i18n} onReady={onReady} />
        : <XlsxWorkerEditor backend="peerless" file={file} i18n={i18n} onReady={onReady} />;
      let view!: ReturnType<typeof render>;
      await act(async () => { view = render(editor(german)); });
      await tick();
      await ready.promise;
      const submitted = deferred<PeerlessWorkerCommand>();
      const submit = host.session.submit.bind(host.session);
      host.session.submit = (command) => { const result = submit(command); submitted.resolve(command); return result; };
      act(() => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' }));
      let command!: PeerlessWorkerCommand;
      await act(async () => {
        fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
        command = await submitted.promise;
      });
      expect(command).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'x'] } });
      await act(async () => host.push({ throughSeq: command.seq, version: 'v1',
        statuses: [{ seq: command.seq, status: 'refused', reason: 'read-only' }] }));
      const alert = view.getByTestId('xlsx-input-refusal');
      expect(alert.textContent).toBe(german.commands.reasons.readOnly);
      await act(async () => view.rerender(editor(french)));
      expect(view.getByTestId('xlsx-input-refusal')).toBe(alert);
      expect(alert.textContent).toBe(french.commands.reasons.readOnly);
      expect(host.open).toHaveBeenCalledTimes(1);
    });

    it(`updates ${entry} labels and refusals without reopening`, async () => {
      const host = peerlessHarness();
      const ready = mock((_api: XlsxAsyncEditorApi) => {});
      const editor = (i18n: typeof german) => entry === 'public'
        ? <XlsxEditor file={file} i18n={i18n} onReady={ready} />
        : <XlsxWorkerEditor backend="peerless" file={file} i18n={i18n} onReady={ready} />;
      let view!: ReturnType<typeof render>;
      await act(async () => { view = render(editor(german)); });
      await tick();
      expect(ready).toHaveBeenCalledTimes(1);
      const api = ready.mock.calls[0]![0];
      const scroll = view.getByTestId('xlsx-scroll');
      const formula = view.getByTestId('xlsx-formula-input');
      view.getByRole('button', { name: 'Fett' });
      view.getByRole('application', { name: 'Tabelleneditor' });
      view.getByRole('tablist', { name: 'Tabellen' });
      view.getByRole('group', { name: 'Formelzeile' });
      view.getByRole('grid', { name: /Tabellenraster/ });
      expect(formula.getAttribute('aria-label')).toBe('Wert oder Formel');
      expect(view.getByTestId('xlsx-name-box').getAttribute('aria-label')).toBe('Zelle');
      await act(async () => {
        for (const command of host.sent) host.ack(command);
        host.push({ throughSeq: host.session.throughSeq, version: 'v1', statuses: [],
          editState: { canUndo: false, canRedo: false } });
      });
      await act(async () => {
        expect(await api.commands.execute('undo', null)).toMatchObject({ ok: false,
          failure: { code: 'nothing-to-undo', message: german.commands.reasons.nothingToUndo } });
      });
      expect(view.getByTestId('xlsx-input-refusal').textContent).toBe(german.commands.reasons.nothingToUndo);
      await act(async () => view.rerender(editor(french)));
      view.getByRole('button', { name: 'Gras' });
      view.getByRole('application', { name: 'Éditeur de tableau' });
      view.getByRole('tablist', { name: 'Feuilles' });
      view.getByRole('group', { name: 'Barre de formule' });
      view.getByRole('grid', { name: /Grille de tableau/ });
      expect(view.getByTestId('xlsx-formula-input')).toBe(formula);
      expect(formula.getAttribute('aria-label')).toBe('Valeur ou formule');
      expect(view.getByTestId('xlsx-name-box').getAttribute('aria-label')).toBe('Cellule');
      expect(view.getByTestId('xlsx-input-refusal').textContent).toBe(french.commands.reasons.nothingToUndo);

      const submitted = deferred<PeerlessWorkerCommand>();
      const submit = host.session.submit.bind(host.session);
      host.session.submit = (command) => { const reply = submit(command); submitted.resolve(command); return reply; };
      let command!: PeerlessWorkerCommand;
      act(() => fireEvent.keyDown(scroll, { key: 'x' }));
      await act(async () => {
        fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
        command = await submitted.promise;
      });
      await act(async () => host.ack(command, { status: 'refused' }));
      expect(view.getByTestId('xlsx-input-refusal').textContent).toContain(french.commands.reasons.inputFailed);
      const failure = new SessionFailure('crash', 'Worker stopped');
      await act(async () => host.fail(failure));
      expect(view.getByTestId('xlsx-error').textContent).toContain(french.editor.stoppedError);
      expect(view.getByTestId('xlsx-error').getAttribute('data-failure')).toBe('stopped');
      expect(view.getByTestId('xlsx-error').querySelector('details pre')?.textContent).toContain('Worker stopped');
      expect(api.commands.getState('bold').enabled).toBe(false);
      await act(async () => view.rerender(editor(german)));
      expect(view.getByTestId('xlsx-error').textContent).toContain(german.editor.stoppedError);
      expect(view.getByTestId('xlsx-input-refusal').textContent).toContain(german.commands.reasons.inputFailed);
      expect(view.getByTestId('xlsx-scroll')).toBe(scroll);
      expect(host.open).toHaveBeenCalledTimes(1);
      expect(ready).toHaveBeenCalledTimes(1);
      expect(ready.mock.calls[0]![0]).toBe(api);
      expect(host.session.dispose).not.toHaveBeenCalled();
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });
  }

  it('disables external chrome during replacement and binds the next async API', async () => {
    const host = peerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    let view!: ReturnType<typeof render>;
    await act(async () => { view = render(<XlsxEditor file={file} showToolbar={false} onReady={ready} />); });
    await tick();
    expect(ready).toHaveBeenCalledTimes(1);
    const first = ready.mock.calls[0]![0];
    const chrome = (commands: XlsxCommandStore) => <XlsxCommandProvider commands={commands}>
      <EditorToolbar mode="commands"><ToolbarCommandButton id="bold" /></EditorToolbar>
    </XlsxCommandProvider>;
    const toolbar = render(chrome(first.commands));
    const next = deferred<WorkbookSession>();
    host.open.mockImplementationOnce(() => next.promise);
    const replacement = file.slice();
    await act(async () => view.rerender(<XlsxEditor file={replacement} showToolbar={false} onReady={ready} />));
    expect(toolbar.getByRole('button', { name: 'Bold' }).getAttribute('aria-disabled')).toBe('true');
    await expect(first.commands.execute('bold', null)).rejects.toMatchObject({ code: 'document-replaced' });
    await act(async () => next.resolve(host.session));
    await tick();
    expect(ready).toHaveBeenCalledTimes(2);
    const second = ready.mock.calls[1]![0];
    toolbar.rerender(chrome(second.commands));
    expect(toolbar.getByRole('button', { name: 'Bold' }).getAttribute('aria-disabled')).toBeNull();
    const submitted = deferred<PeerlessWorkerCommand>();
    const submit = host.session.submit.bind(host.session);
    host.session.submit = (command) => { const reply = submit(command); submitted.resolve(command); return reply; };
    let result!: Promise<unknown>;
    let command!: PeerlessWorkerCommand;
    await act(async () => { result = second.commands.execute('bold', null); command = await submitted.promise; });
    await act(async () => { host.ack(command); await result; });
    expect(host.session.presentedThroughSeq).toBe(0);
    await act(async () => host.fail(new SessionFailure('crash', 'Worker stopped')));
    expect(toolbar.getByRole('button', { name: 'Bold' }).getAttribute('aria-disabled')).toBe('true');
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });
});
async function mountPeerlessClipboard(host: ReturnType<typeof peerlessHarness>) {
  const ready = deferred<XlsxAsyncEditorApi>();
  let view!: ReturnType<typeof render>;
  await act(async () => { view = render(host.asyncEditor({ onReady: (api) => ready.resolve(api) })); });
  await tick();
  await ready.promise;
  return view;
}

function clipboardReads(host: ReturnType<typeof peerlessHarness>) {
  return host.cellInputs.mock.calls.filter(([, a1]) => a1.includes(':'));
}

function collaborativePeerlessHarness() {
  const host = peerlessHarness();
  let applyRemote: ((update: Uint8Array) => Promise<unknown>) | undefined;
  const bindCollaboration = mock((apply: (update: Uint8Array) => Promise<unknown>,
    _applyChunks?: (updates: Uint8Array[]) => Promise<unknown>,
    _applyPipe?: Parameters<NonNullable<WorkbookSession['bindCollaboration']>>[2]) => {
    applyRemote = apply;
    return () => { if (applyRemote === apply) applyRemote = undefined; };
  });
  const collaborationStateVector = async () => Uint8Array.of(1);
  const collaborationStateAsUpdate = async () => Uint8Array.of(2);
  const replica = createAsyncCollaborationReplica({ clientId: 101,
    encodeStateVector: collaborationStateVector, encodeStateAsUpdate: collaborationStateAsUpdate,
    applyUpdate: async (update) => {
      if (!applyRemote) throw new Error('Collaboration not bound');
      return applyRemote(update.slice());
    },
    onUpdate: () => () => {},
  });
  Object.defineProperty(host.session, 'replica', { value: replica });
  host.session.bindCollaboration = bindCollaboration;
  Object.assign(host.session.call, { collaborationStateVector, collaborationStateAsUpdate });
  return { ...host, replica, bindCollaboration };
}

function captureDownloads(url: string) {
  const createUrl = mock((_blob: Blob) => url);
  const revokeUrl = mock((_url: string) => {});
  for (const [name, value] of [['createObjectURL', createUrl], ['revokeObjectURL', revokeUrl]] as const) {
    const descriptor = Object.getOwnPropertyDescriptor(URL, name);
    Object.defineProperty(URL, name, { configurable: true, value });
    restorers.push(() => {
      if (descriptor) Object.defineProperty(URL, name, descriptor);
      else Reflect.deleteProperty(URL, name);
    });
  }
  const downloads: { name: string; href: string }[] = [];
  const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (this: HTMLAnchorElement) {
    downloads.push({ name: this.download, href: this.href });
  });
  restorers.push(() => click.mockRestore());
  return { createUrl, revokeUrl, downloads };
}

describe('stopped workbook recovery', () => {
  const label = 'Download recovered workbook';
  const message = 'Editing is unavailable. Download the recovered workbook to keep your changes.';
  const missing = 'The last text you typed may be missing.';
  const stop = (host: ReturnType<typeof peerlessHarness>) =>
    act(async () => host.fail(new SessionFailure('crash', 'Worker stopped')));

  type Save = xlsx.WorkbookSessionRecovery['save'];
  function recoverable(host: ReturnType<typeof peerlessHarness>, save: Save = async () => Uint8Array.of(1)) {
    const saving = mock(save);
    xlsx.workbookSessionRecovery.set(host.session, {
      save: saving, throughSeq: 0, retainedCommands: 0, checkpointIdleMs: 150, capture: async () => false,
    });
    return saving;
  }
  const write = (view: ReturnType<typeof render>, text: string) =>
    act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: text }); });
  const enter = (view: ReturnType<typeof render>) =>
    act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' }); });
  async function edit(host: ReturnType<typeof peerlessHarness>, view: ReturnType<typeof render>) {
    await write(view, 'x');
    await enter(view);
    await act(async () => host.ack(await host.commandAt(0), { paint: true }));
  }

  for (const [state, offered] of [
    ['untouched', false], ['read-only', false], ['shared', false],
    ['edited', true], ['edited, then read-only', true], ['with text not entered', true], ['with an edit on its way', true],
  ] as const) {
    it(`${offered ? 'offers' : 'does not offer'} the recovered workbook of a workbook ${state}`, async () => {
      const host = peerlessHarness();
      recoverable(host);
      const view = await host.mount(undefined, state === 'read-only', state === 'shared' ? { collaboration: {} } : {});
      if (state.startsWith('edited') || state === 'shared') await edit(host, view);
      if (state.startsWith('with')) await write(view, 'x');
      if (state === 'with an edit on its way') await enter(view);
      if (state === 'edited, then read-only') await act(async () => host.setReadOnly(view, true));
      await stop(host);
      expect(host.session.editState.readOnly).toBe(true);
      const banner = within(view.getByTestId('xlsx-error'));
      expect(banner.getByText(offered ? message : en.editor.stoppedErrorDescription)).toBeTruthy();
      expect(Boolean(banner.queryByRole('button', { name: label }))).toBe(offered);
    });
  }

  it('downloads the recovered bytes again with the supplied or default name', async () => {
    const host = peerlessHarness();
    const pending = deferred<Uint8Array>();
    const save = recoverable(host, () => pending.promise);
    const { downloads, createUrl, revokeUrl } = captureDownloads('blob:recovered');
    const view = await host.mount(undefined, false, { fileName: 'Budget.xlsx' });
    await edit(host, view);
    await stop(host);
    const button = view.getByRole('button', { name: label }) as HTMLButtonElement;
    fireEvent.click(button);
    expect(button.disabled).toBe(true);
    const bytes = Uint8Array.of(7, 42, 3);
    await act(async () => pending.resolve(bytes));
    expect(button.disabled).toBe(false);
    expect(downloads).toEqual([{ name: 'Budget.xlsx', href: 'blob:recovered' }]);
    expect(new Uint8Array(await createUrl.mock.calls[0]![0].arrayBuffer())).toEqual(bytes);
    expect(revokeUrl).toHaveBeenCalledWith('blob:recovered');
    host.replace(view, file);
    await act(async () => fireEvent.click(view.getByRole('button', { name: label })));
    expect(downloads[1]?.name).toBe('workbook-recovery.xlsx');
    expect(revokeUrl).toHaveBeenCalledTimes(2);
    expect(save).toHaveBeenCalledTimes(2);
    expect(host.session.save).not.toHaveBeenCalled();
  });

  for (const source of ['cell', 'formula'] as const) {
    it(`takes text along that was not entered in the ${source === 'cell' ? 'cell' : 'formula bar'}`, async () => {
      const host = peerlessHarness();
      const save = recoverable(host);
      captureDownloads('blob:recovered');
      const view = await host.mount();
      if (source === 'cell') await write(view, 'x');
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input');
      await act(async () => { fireEvent.change(input, { target: { value: 'typed' } }); });
      await stop(host);
      await act(async () => fireEvent.click(view.getByRole('button', { name: label })));
      expect(host.sent).toHaveLength(0);
      expect(save.mock.calls[0]![1]).toMatchObject([{ kind: 'editCell', payload: { args: [0, 0, 0, 'typed'] } }]);
      expect(view.getByText(message)).toBeTruthy();
    });
  }

  for (const [reason, error] of [['refused', new xlsx.WorkbookRecoveryReplayError(1, 'sheet-protected')],
    ['fatal to the engine', new SessionFailure('crash', 'Not a formula')]] as const) it(`downloads the rest and says so when the open text is ${reason}`, async () => {
    const host = peerlessHarness();
    const save = recoverable(host, async (_current, pending = []) => {
      if (pending.length) throw error;
      return Uint8Array.of(1);
    });
    const { downloads } = captureDownloads('blob:recovered');
    const view = await host.mount();
    await write(view, 'x');
    await stop(host);
    expect(view.getByText(message)).toBeTruthy();
    await act(async () => fireEvent.click(view.getByRole('button', { name: label })));
    expect(save).toHaveBeenCalledTimes(2);
    expect(downloads).toHaveLength(1);
    expect(view.getByText(`${message} ${missing}`)).toBeTruthy();
  });

  for (const entered of [false, true]) {
    it(`says that text typed into a loading cell may be missing${entered ? ' after Enter' : ''}`, async () => {
      const host = peerlessHarness();
      recoverable(host);
      const view = await host.mount();
      host.cellInputs.mockImplementation(() => new Promise(() => {}));
      await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' }); });
      const input = view.getByTestId('xlsx-cell-editor');
      await act(async () => { input.dispatchEvent(new InputEvent('beforeinput', {
        bubbles: true, cancelable: true, inputType: 'insertText', data: 'typed' })); });
      if (entered) await enter(view);
      await stop(host);
      expect(view.getByText(`${message} ${missing}`)).toBeTruthy();
      expect(view.getByRole('button', { name: label })).toBeTruthy();
    });
  }

  it('says that text may be missing that only the browser had while it was composed', async () => {
    const host = peerlessHarness();
    recoverable(host);
    const view = await host.mount();
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' }); });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('initial'));
    await act(async () => { fireEvent.compositionStart(input); });
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, 'にほ');
    await stop(host);
    expect(view.getByText(`${message} ${missing}`)).toBeTruthy();
    expect(view.getByRole('button', { name: label })).toBeTruthy();
  });

  for (const readOnly of [false, true]) {
    it(`does not take a copy behind a jump for an edit${readOnly ? ' of a read-only workbook' : ''}`, async () => {
      const host = peerlessHarness();
      recoverable(host);
      promisedClipboard();
      const view = await host.mount(undefined, readOnly);
      host.selectionData.mockImplementation(() => new Promise(() => {}));
      const scroll = view.getByTestId('xlsx-scroll');
      await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ...mod }); });
      expect(host.selectionData).toHaveBeenCalled();
      await act(async () => { fireEvent.keyDown(scroll, { key: 'c', ...mod }); });
      await stop(host);
      expect(view.getByText(en.editor.stoppedErrorDescription)).toBeTruthy();
      expect(view.queryByRole('button', { name: label })).toBeNull();
    });
  }

  it('offers a second try after a recovery that failed and keeps the first reason', async () => {
    const host = peerlessHarness();
    let works = false;
    recoverable(host, async () => { if (!works) throw new Error('Out of memory again'); return Uint8Array.of(1); });
    const { downloads } = captureDownloads('blob:recovered');
    const onError = mock((_error: Error) => {});
    const view = await host.mount(undefined, false, { onError });
    await edit(host, view);
    await stop(host);
    const button = view.getByRole('button', { name: label }) as HTMLButtonElement;
    await act(async () => fireEvent.click(button));
    const banner = view.getByTestId('xlsx-error');
    expect(view.getByText("The recovered workbook couldn't be downloaded. Try again.")).toBeTruthy();
    expect(view.queryByText(message)).toBeNull();
    expect(button.disabled).toBe(false);
    expect(downloads).toHaveLength(0);
    expect(onError).toHaveBeenCalledTimes(1);
    expect(banner.querySelector('details pre')?.textContent).toContain('Worker stopped');
    expect(banner.textContent).not.toContain('Out of memory again');
    works = true;
    await act(async () => fireEvent.click(button));
    expect(downloads).toHaveLength(1);
    expect(view.getByText(message)).toBeTruthy();
  });
});

function replacePrint(value: (() => void) | undefined) {
  const original = Object.getOwnPropertyDescriptor(window, 'print');
  Object.defineProperty(window, 'print', { configurable: true, value });
  restorers.push(() => {
    if (original) Object.defineProperty(window, 'print', original);
    else Reflect.deleteProperty(window, 'print');
  });
}

for (const worker of [true, false]) for (const name of ['presence', 'provider'] as const) {
  it(`${worker ? 'worker' : 'in-thread'} editor shows how to reconnect when sharing through \`${name}\` ends`, async () => {
    let notify!: (event: { status: string; ended?: 'reload' }) => void;
    const plain = { peers: [], setCursor() {}, onAwareness: () => () => {}, ended: 'retry' };
    const source = {
      ...plain,
      onStatus(listener: typeof notify) { notify = listener; return () => {}; },
      connect() { notify({ status: 'connecting' }); },
    };
    const ui = (provider: typeof plain, readOnly = false) => <XlsxEditor experimentalWorkerOpen={worker}
      showToolbar={false} readOnly={readOnly} collaboration={{ clientId: 41, [name]: provider }} />;
    const view = render(ui(source));
    const line = await view.findByTestId('connection-ended', {}, MOUNTED);
    expect(line.getAttribute('role')).toBe('status');
    expect(line.textContent).toContain('What you type now');
    act(() => view.getByRole('button', { name: 'Connect again' }).click());
    expect(view.queryByTestId('connection-ended')).toBeNull();
    act(() => notify({ status: 'disconnected', ended: 'reload' }));
    expect(view.getByTestId('connection-ended').textContent).toContain('Save a copy first.');
    expect(view.getByRole('button', { name: 'Reload page' })).toBeTruthy();
    view.rerender(ui(source, true));
    expect(view.getByTestId('connection-ended').textContent).toContain('Save a copy first.');
    expect(view.queryByRole('button', { name: 'Reload page' })).toBeNull();
    view.rerender(ui(plain));
    expect(view.getByTestId('xlsx-workspace')).toBeTruthy();
    expect(view.queryByTestId('connection-ended')).toBeNull();
  });
}

describe('XlsxEditor async API', () => {
  for (const source of ['cell', 'formula'] as const) {
    it(`restores ${source} keyboard focus after submitting composed text once and running a toolbar command`, async () => {
      const host = peerlessHarness(true);
      const view = await host.mount();
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input') as HTMLInputElement;
      if (source === 'cell') await waitFor(() => expect(input.value).toBe('initial'));
      act(() => input.focus());
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: 'unfinished' } });
      const blur = spyOn(input, 'blur');
      input.addEventListener('blur', () => {
        input.value = 'final composed text';
        fireEvent.compositionEnd(input);
      }, { once: true });
      restorers.push(() => blur.mockRestore());
      const bold = view.container.querySelector<HTMLButtonElement>('button[aria-label="Bold"]')!;
      await act(async () => fireEvent.click(bold));
      expect(blur).toHaveBeenCalled();
      await waitFor(() => expect(host.sent).toHaveLength(2));
      expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'final composed text'] } });
      expect(host.sent[1]).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'bold' } } });
      await act(async () => {
        fireEvent.change(input, { target: { value: 'final composed text' } });
        fireEvent.compositionEnd(input);
        for (const command of host.sent) host.ack(command, { paint: true });
      });
      await advance();
      expect(host.sent.filter(({ kind }) => kind === 'editCell')).toHaveLength(1);
      expect(host.cells.get('0:0:0')).toBe('final composed text');
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('final composed text');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      const sink = view.getByTestId(source === 'cell' ? 'xlsx-keyboard-field' : 'xlsx-formula-input');
      expect(document.activeElement).toBe(sink);
      if (source === 'cell') {
        fireEvent.keyDown(document.activeElement!, { key: 'F2' });
        await waitFor(() => expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('final composed text'));
      } else {
        fireEvent.change(document.activeElement!, { target: { value: 'final composed textx' } });
        expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('final composed textx');
        fireEvent.keyDown(document.activeElement!, { key: 'Enter' });
        await waitFor(() => expect(host.sent.filter(({ kind }) => kind === 'editCell')).toHaveLength(2));
        const edits = host.sent.filter(({ kind }) => kind === 'editCell');
        expect(edits[edits.length - 1]).toMatchObject({ payload: { args: [0, 0, 0, 'final composed textx'] } });
      }
    });

    it(`preserves host dialog focus after saving ${source} IME composition`, async () => {
      const host = peerlessHarness(false, false, true);
      const dialog = render(<input aria-label="Save dialog input" />);
      const hostInput = dialog.getByRole('textbox', { name: 'Save dialog input' });
      const saved = mock(() => hostInput.focus());
      const view = await host.mount(saved);
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input') as HTMLInputElement;
      if (source === 'cell') await waitFor(() => expect(input.value).toBe('initial'));
      act(() => input.focus());
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: 'unfinished' } });
      input.addEventListener('blur', () => {
        input.value = 'final composed text';
        fireEvent.compositionEnd(input);
      }, { once: true });
      await act(async () => fireEvent.click(view.getByTestId('xlsx-save')));
      await waitFor(() => expect(host.sent).toHaveLength(1));
      expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'final composed text'] } });
      await act(async () => {
        fireEvent.change(input, { target: { value: 'final composed text' } });
        fireEvent.compositionEnd(input);
        host.ack(host.sent[0], { paint: true });
      });
      await advance();
      await waitFor(() => expect(saved).toHaveBeenCalledTimes(1));
      expect(host.session.save).toHaveBeenCalledTimes(1);
      expect(host.sent).toHaveLength(1);
      expect(host.cells.get('0:0:0')).toBe('final composed text');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect(document.activeElement === hostInput).toBe(true);
    });
  }

  it('names legacySyncApi when default onReplica encoding is called synchronously', async () => {
    const host = collaborativePeerlessHarness();
    const replicas = mock((_replica: CollaborationReplica | null) => {});
    render(host.asyncEditor({ collaboration: { onReplica: replicas } }));
    await opened();
    await waitFor(() => expect(replicas).toHaveBeenCalledWith(host.replica));
    const replica = replicas.mock.calls.find(([value]) => value !== null)![0]!;
    expect(() => replica.encodeStateVector()).toThrow('legacySyncApi');
    expect(() => replica.encodeStateAsUpdate()).toThrow('legacySyncApi');
    await expect(host.replica.async.encodeStateVector()).resolves.toEqual(Uint8Array.of(1));
  });

  it.each(['flushPendingInput', 'clearSelection'] as const)('%s waits for composition and a single acknowledged edit without saving', async (method) => {
    const host = peerlessHarness();
    const view = await host.mount();
    const api = host.ready.mock.calls[0]![0];
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('initial'));
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: 'composed' } });
    const finished = mock(() => {});
    let pending!: Promise<void>;
    await act(async () => { pending = api[method]().then(finished); });
    expect(finished).not.toHaveBeenCalled();
    expect(host.sent).toHaveLength(0);
    await act(async () => fireEvent.compositionEnd(input));
    const edit = await host.commandAt(0);
    expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'composed'] } });
    expect(finished).not.toHaveBeenCalled();
    await act(async () => { host.ack(edit); await pending; });
    expect(host.cells.get('0:0:0')).toBe('composed');
    expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
    expect(host.session.save).not.toHaveBeenCalled();
    expect(Boolean(view.queryByTestId('xlsx-selection'))).toBe(method === 'flushPendingInput');
  });

  for (const route of ['renderPng', 'renderPngRange', 'exportStructured', 'exportMarkdown', 'printDisplayList', 'exportPng'] as const) {
    for (const status of ['applied', 'refused'] as const) {
      it(`exports acknowledged composition and preserves input refusals (${route}, ${status})`, async () => {
        const host = peerlessHarness(true);
        const values: string[] = [];
        const read = () => {
          const value = host.cells.get('0:0:0')!;
          values.push(value);
          return value;
        };
        const sheet = { sheetId: 'sheet:0', index: 0, name: 'First' };
        const renderPng = mock<WorkbookSession['call']['renderPng']>(async () => new TextEncoder().encode(read()));
        const exportStructured = mock<WorkbookSession['call']['exportStructured']>(async () => {
          const value = read();
          return { ok: true, version: 'v1', content: {
            schemaVersion: 1, anchorScope: 'session', dateSystem: '1900', truncated: false,
            calculation: { policy: 'asStored', freshness: 'unverified' },
            included: { hiddenSheets: false, hiddenRows: false, hiddenColumns: false, definedNames: true, hiddenNames: false },
            definedNames: [], diagnostics: [], sheets: [{
              id: 'sheet:0', anchor: { kind: 'sheet', sheet }, kind: 'worksheet', visibility: 'visible',
              usedRange: 'A1', selectedRange: 'A1', truncated: false, hiddenRows: [], hiddenColumns: [],
              merges: [], tables: [], hyperlinks: [], objects: [], source: null, cells: [{
                id: 'A1', anchor: { kind: 'cell', sheet, a1: 'A1' }, value: { kind: 'text', value },
                formula: null, displayText: value, numberFormat: 'General', formulaResult: null, merge: null,
              }],
            }],
          } };
        });
        const exportMarkdown = mock<WorkbookSession['call']['exportMarkdown']>(async () => ({
          ok: true, version: 'v1', content: { markdown: read(), anchors: [], diagnostics: [], truncated: false },
        }));
        const printDisplayList = mock<WorkbookSession['call']['printDisplayList']>(async () => ({
          width: 120, height: 48,
          commands: [{ op: 'text', text: read(), x: 8, y: 18, fontSize: 11, color: '#000000' }],
        }));
        Object.assign(host.session, { pngExport: true });
        const renderPngFonts = mock<WorkbookSession['call']['renderPngFonts']>(async () => []);
        Object.assign(host.session.call, { renderPng, renderPngFonts, exportStructured, exportMarkdown, printDisplayList });
        for (const name of ['createObjectURL', 'revokeObjectURL'] as const) {
          const descriptor = Object.getOwnPropertyDescriptor(URL, name);
          Object.defineProperty(URL, name, { configurable: true, value: () => 'blob:png' });
          restorers.push(() => {
            if (descriptor) Object.defineProperty(URL, name, descriptor);
            else Reflect.deleteProperty(URL, name);
          });
        }
        const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
        restorers.push(() => click.mockRestore());
        const ready = mock((_api: XlsxAsyncEditorApi) => {});
        const view = render(host.asyncEditor({ onReady: ready }));
        await opened();
        await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
        const api = ready.mock.calls[0]![0];
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
        const input = view.getByTestId('xlsx-cell-editor');
        await waitFor(() => expect((input as HTMLInputElement).value).toBe('initial'));
        fireEvent.compositionStart(input);
        fireEvent.change(input, { target: { value: 'composed' } });
        const invoke = (): Promise<unknown> => {
          switch (route) {
            case 'renderPng': return api.renderPng({ sheet: 0, viewport: { x: 0, y: 0, width: 120, height: 48 } });
            case 'renderPngRange': return api.renderPng({ sheet: 0, range: 'A1' });
            case 'exportStructured': return api.exportStructured();
            case 'exportMarkdown': return api.exportMarkdown();
            case 'printDisplayList': return api.printDisplayList(0, 'A1', {
              dpi: 144, maxDigitWidth: 9, defaultRowHeightPt: 18,
              fontSizePt: 12, fontFamily: 'Arial', fontAscent: 12, fontDescent: 4,
            }, false);
            case 'exportPng': return api.commands.execute('exportPng', null);
          }
        };
        let exporting!: Promise<unknown>;
        act(() => { exporting = invoke(); void exporting.catch(() => {}); });
        expect(values).toEqual([]);
        await act(async () => fireEvent.compositionEnd(input));
        await waitFor(() => expect(host.sent.some((command) => command.kind === 'editCell')).toBe(true));
        expect(values).toEqual([]);
        await act(async () => {
          for (const command of host.sent) host.ack(command, { status });
          await exporting.catch(() => {});
        });
        if (status === 'refused') {
          if (route === 'exportPng') await expect(exporting).resolves.toMatchObject({ ok: false, failure: { code: 'input-failed' } });
          else await expect(exporting).rejects.toMatchObject({ code: 'input-failed' });
          expect(values).toEqual([]);
        } else {
          expect(values).toEqual(['composed']);
          const result = await exporting;
          if (route === 'renderPng' || route === 'renderPngRange') expect(new TextDecoder().decode(result as Uint8Array)).toBe('composed');
          else if (route === 'exportStructured') expect(result).toMatchObject({ content: { sheets: [{ cells: [{ displayText: 'composed' }] }] } });
          else if (route === 'exportMarkdown') expect(result).toMatchObject({ content: { markdown: 'composed' } });
          else if (route === 'printDisplayList') expect(result).toMatchObject({ commands: [{ text: 'composed' }] });
          else expect(result).toMatchObject({ ok: true });
        }
        expect(host.hydrate).not.toHaveBeenCalled();
        expect(host.attach).not.toHaveBeenCalled();
      });
    }
  }

  it('opens the worker lean, downloads viewport PNG and resolves the export API', async () => {
    const host = peerlessHarness(true);
    const png = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10);
    const renderPng = mock(async (_target: xlsx.XlsxPngTarget, _options?: xlsx.XlsxPngOptions) => png);
    const structured: xlsx.XlsxExportResult<xlsx.XlsxStructuredContent> = { ok: true, version: 'v1', content: {
      schemaVersion: 1, anchorScope: 'session', dateSystem: '1900', truncated: false,
      calculation: { policy: 'asStored', freshness: 'unverified' },
      included: { hiddenSheets: false, hiddenRows: false, hiddenColumns: false, definedNames: true, hiddenNames: false },
      sheets: [], definedNames: [], diagnostics: [],
    } };
    const markdown: xlsx.XlsxExportResult<xlsx.XlsxMarkdownContent> = { ok: true, version: 'v1', content: {
      markdown: 'Data', anchors: [], diagnostics: [], truncated: false,
    } };
    const exportStructured = mock(async (_options?: xlsx.XlsxExportOptions) => structured);
    const exportMarkdown = mock(async (_options?: xlsx.XlsxExportOptions, _markdown?: xlsx.XlsxMarkdownOptions) => markdown);
    const list: DisplayList = { width: 120, height: 48, commands: [] };
    const printDisplayList = mock(async (_sheet: number, _range: string, _metrics: xlsx.PrintMetrics, _gridlines: boolean) => list);
    Object.assign(host.session, { pngExport: true });
    const renderPngFonts = mock(async (_target: xlsx.XlsxPngTarget, _options?: xlsx.XlsxPngOptions) => [] as xlsx.XlsxPngFont[]);
    Object.assign(host.session.call, { renderPng, renderPngFonts, exportStructured, exportMarkdown, printDisplayList });
    const { createUrl, revokeUrl, downloads } = captureDownloads('blob:png');
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ onReady: ready, fileName: 'Report.XLSX' }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    expect(host.open.mock.calls[0]![1]?.png).toBe(false);
    const api = ready.mock.calls[0]![0];
    expect(api.commands.getState('exportPng').enabled).toBe(true);
    await act(async () => fireEvent.click(view.getByTestId('xlsx-export-png')));
    await waitFor(() => expect(downloads).toEqual([{ name: 'Report.png', href: 'blob:png' }]));
    expect(renderPng.mock.calls[0]).toEqual([{ sheet: 0, viewport: { x: 0, y: 0, width: 800, height: 600 } }, {}]);
    expect(renderPngFonts.mock.calls[0]![0]).toEqual({ sheet: 0, viewport: { x: 0, y: 0, width: 800, height: 600 } });
    const blob = createUrl.mock.calls[0]![0];
    expect(blob.type).toBe('image/png');
    expect(new Uint8Array(await blob.arrayBuffer())).toEqual(png);
    expect(revokeUrl).toHaveBeenCalledWith('blob:png');
    const viewport = { x: 10, y: 20, width: 120, height: 48 };
    const options = { scope: [{ sheet: 1, range: 'A1:B2' }], maxCells: 2 };
    const metrics = { dpi: 144, maxDigitWidth: 9, defaultRowHeightPt: 18,
      fontSizePt: 12, fontFamily: 'Arial', fontAscent: 12, fontDescent: 4 };
    await expect(api.renderPng({ sheet: 0, viewport })).resolves.toEqual(png);
    expect(renderPng.mock.lastCall).toEqual([{ sheet: 0, viewport }, {}]);
    await expect(api.renderPng({ sheet: 'First', range: 'A1:B2' }, { scale: 2 })).resolves.toEqual(png);
    await expect(api.exportStructured(options)).resolves.toEqual(structured);
    await expect(api.exportMarkdown(options, { maxRows: 1 })).resolves.toEqual(markdown);
    await expect(api.printDisplayList(1, 'A1:B2', metrics, false)).resolves.toEqual(list);
    expect(renderPng.mock.lastCall).toEqual([{ sheet: 'First', range: 'A1:B2' }, { scale: 2 }]);
    expect(exportStructured).toHaveBeenCalledWith(options);
    expect(exportMarkdown).toHaveBeenCalledWith(options, { maxRows: 1 });
    expect(printDisplayList).toHaveBeenCalledWith(1, 'A1:B2', metrics, false);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
    view.unmount();
    await expect(api.exportStructured()).rejects.toMatchObject({ code: 'document-replaced' });
  });

  it('uses worker PNG availability and captures export scope before composition finishes', async () => {
    const host = peerlessHarness(true);
    const exportStructured = mock(async (_options?: xlsx.XlsxExportOptions) => ({ ok: true, version: 'v1' }));
    Object.assign(host.session, { pngExport: false });
    Object.assign(host.session.call, { exportStructured });
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const api = ready.mock.calls[0]![0];
    expect(api.commands.getState('exportPng')).toMatchObject({ enabled: false,
      disabledReason: { code: 'png-unavailable' } });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => fireEvent.keyDown(scroll, { key: 'x' }));
    const input = view.getByTestId('xlsx-cell-editor');
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '17' } });
    const options = { scope: [{ sheet: 0, range: 'A1' }] };
    let exporting!: Promise<unknown>;
    act(() => { exporting = api.exportStructured(options); });
    options.scope[0].sheet = 1;
    expect(exportStructured).not.toHaveBeenCalled();
    await act(async () => fireEvent.compositionEnd(input));
    await waitFor(() => expect(host.sent.some((command) => command.kind === 'editCell')).toBe(true));
    await act(async () => {
      for (const command of host.sent) host.ack(command);
      await exporting;
    });
    expect(exportStructured).toHaveBeenCalledWith({ scope: [{ sheet: 0, range: 'A1' }] });
  });

  it('opens only a worker workbook and delegates toolbar command state', async () => {
    const host = peerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ onReady: ready, plugins: [] }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const api = ready.mock.calls[0]![0];
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.open.mock.calls[0]![1]).toMatchObject({ includeEditState: true });
    expect(host.open.mock.calls[0]![1]?.retainPeerHydration).toBeUndefined();
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
    expect(api).not.toBe(host.session);
    expect(api.hydrated).toBe(true);
    expect(api.failure).toBeNull();
    await api.whenHydrated();
    expect(api.commands).not.toBe(host.commands());
    expect(api.commands.getDescriptor('bold')).toBe(host.commands().getDescriptor('bold'));
    expect(api.commands.getState('bold')).toBe(host.commands().getState('bold'));
    expect(api.commands.getState('bold').enabled).toBe(true);
    api.focus();
    expect(document.activeElement).toBe(view.getByTestId('xlsx-keyboard-field'));
  });

  it('hands a running save to the last committed onSave, not to that of a dropped render', async () => {
    const host = peerlessHarness();
    const bytes = Promise.withResolvers<Uint8Array>();
    const save = spyOn(host.session, 'save').mockImplementation(() => bytes.promise);
    restorers.push(() => save.mockRestore());
    const kept = mock((_bytes: Uint8Array) => {});
    const dropped = mock((_bytes: Uint8Array) => {});
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const never = new Promise<never>(() => {});
    function Loading() { use(never); return null; }
    const page = (onSave: typeof kept, loading = false) => <Suspense fallback={null}>
      {host.asyncEditor({ onReady: ready, onSave })}{loading && <Loading />}
    </Suspense>;
    const view = render(page(kept));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const saving = ready.mock.calls[0]![0].save();
    await act(async () => { view.rerender(page(dropped, true)); });
    await act(async () => { bytes.resolve(Uint8Array.of(7)); await saving; });
    expect(kept.mock.calls).toEqual([[Uint8Array.of(7)]]);
    expect(dropped).not.toHaveBeenCalled();
  });

  it('cleans up replaced and unmounted workbooks and refuses stale APIs', async () => {
    const host = peerlessHarness();
    const ref = createRef<XlsxAsyncEditorApi>();
    const onSave = mock((_bytes: Uint8Array) => {});
    const cleanups = [mock(() => {}), mock(() => {})];
    let index = 0;
    const ready = mock((api: XlsxAsyncEditorApi) => {
      expect(ref.current).toBe(api);
      return cleanups[index++];
    });
    const props = { ref, onReady: ready, onSave };
    const view = render(host.asyncEditor(props));
    expect(ref.current).toBeNull();
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const first = ready.mock.calls[0]![0];
    expect(ref.current).toBe(first);
    const saved = await ref.current!.save();
    expect(onSave).toHaveBeenCalledTimes(1);
    expect(onSave.mock.calls[0]![0]).toBe(saved);
    const choices = xlsxCommandController(first.commands)!;
    const prepared = choices.prepare('fontSize');
    view.rerender(host.asyncEditor({ ...props, file: file.slice() }));
    expect(ref.current).toBeNull();
    expect(cleanups[0]).toHaveBeenCalledTimes(1);
    expect(host.session.dispose).toHaveBeenCalledTimes(1);
    await expect(first.whenHydrated()).rejects.toMatchObject({ code: 'document-replaced' });
    expect(() => first.focus()).toThrow(XlsxCommandAdmissionError);
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(2));
    const second = ready.mock.calls[1]![0];
    expect(second).not.toBe(first);
    expect(ref.current).toBe(second);
    expect(second.hydrated).toBe(true);
    expect(() => choices.prepare('textColor')).toThrow('The workbook was replaced');
    await expect(prepared.execute({ points: 14 })).rejects.toMatchObject({ code: 'document-replaced' });
    await expect(first.commands.execute('bold', null)).rejects.toMatchObject({ code: 'document-replaced' });
    expect(host.sent).toHaveLength(0);
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(second.commands.getState('fontSize').value).toBe(PLAIN_FORMATTING.fontSize);
    const command = second.commands.execute('bold', null);
    await waitFor(() => expect(host.sent).toHaveLength(1));
    await act(async () => host.ack(host.sent[0]!, { paint: true }));
    await expect(command).resolves.toMatchObject({ ok: true });
    view.unmount();
    expect(ref.current).toBeNull();
    expect(cleanups[0]).toHaveBeenCalledTimes(1);
    expect(cleanups[1]).toHaveBeenCalledTimes(1);
    await expect(second.whenHydrated()).rejects.toMatchObject({ code: 'document-replaced' });
    await expect(second.commands.execute('bold', null)).rejects.toMatchObject({ code: 'document-replaced' });
    expect(host.sent).toHaveLength(1);
    expect(() => second.focus()).toThrow(XlsxCommandAdmissionError);
  });

  it('reports a live failure and rejects hydration after worker failure', async () => {
    const host = peerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const onError = mock((_error: Error) => {});
    render(host.asyncEditor({ onReady: ready, onError }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const api = ready.mock.calls[0]![0];
    expect(api.hydrated).toBe(true);
    expect(api.failure).toBeNull();
    await api.whenHydrated();
    expect(onError).not.toHaveBeenCalled();
    const failure = new SessionFailure('crash', 'Worker stopped');
    await act(async () => host.fail(failure));
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]).toHaveLength(1);
    expect(api.failure).toBe(onError.mock.calls[0]![0]);
    expect(api.failure).toMatchObject({ cause: failure });
    expect(api.hydrated).toBe(false);
    await expect(api.whenHydrated()).rejects.toBe(api.failure);
  });

  it('changes readOnly through ordered commands without reopening', async () => {
    const host = peerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ onReady: ready, readOnly: true, plugins: [] }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const scroll = view.getByTestId('xlsx-scroll');
    await waitFor(() => expect(host.sent[0]?.kind).toBe('setReadOnly'));
    expect(host.sent[0]).toMatchObject({ payload: { readOnly: true } });
    await act(async () => {
      host.ack(host.sent[0]);
      host.push({ throughSeq: host.sent[0].seq, version: 'v1', statuses: [], editState: { readOnly: true } });
    });
    view.rerender(host.asyncEditor({ onReady: ready, readOnly: false, plugins: [] }));
    await waitFor(() => expect(host.sent[1]?.kind).toBe('setReadOnly'));
    expect(host.sent[1]).toMatchObject({ payload: { readOnly: false } });
    await act(async () => {
      host.ack(host.sent[1]);
      host.push({ throughSeq: host.sent[1].seq, version: 'v1', statuses: [], editState: { readOnly: false } });
    });
    await advance();
    expect(view.getByTestId('xlsx-scroll')).toBe(scroll);
    expect(ready).toHaveBeenCalledTimes(1);
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.session.dispose).not.toHaveBeenCalled();
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('publishes region bounds and clears the collaboration cursor after committing the active cell', async () => {
    const host = collaborativePeerlessHarness();
    const cursor = mock((_cursor: Parameters<CollaborationAwareness['setCursor']>[0]) => {});
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const collaboration = { clientId: 101, initialUpdate: Uint8Array.of(7),
      provider: { peers: [], setCursor: cursor, onAwareness: () => () => {} } };
    host.selectionData.mockResolvedValue({ region: { top: 0, left: 0, bottom: 2, right: 2 } });
    const view = render(host.asyncEditor({ collaboration, onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(scroll, { clientX: 110, clientY: 30 });
    fireEvent.mouseUp(window);
    await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }); });
    expect(cursor).toHaveBeenLastCalledWith({ sheet: 'sheet:0', anchor: { row: 0, col: 0 }, head: { row: 2, col: 2 } });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B2');
    await act(async () => { for (const command of host.sent) host.ack(command); });
    const next = host.sent.length;
    fireEvent.keyDown(scroll, { key: 'x' });
    let clearing!: Promise<void>;
    await act(async () => { clearing = ready.mock.calls[0]![0].clearSelection(); });
    const edit = await host.commandAt(next);
    expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 1, 1, 'x'] } });
    expect(cursor).not.toHaveBeenLastCalledWith(null);
    await act(async () => { host.ack(edit, { paint: true }); await clearing; });
    expect(host.cells.get('0:1:1')).toBe('x');
    expect(cursor).toHaveBeenLastCalledWith(null);
    expect(view.queryByTestId('xlsx-selection')).toBeNull();
  });

  it('keeps a refused draft selected when clearing and ignores navigation completed after a clear', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const api = host.ready.mock.calls[0]![0];
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'r' });
    await act(async () => {
      const clearing = api.clearSelection();
      host.ack(await host.commandAt(0), { status: 'refused' });
      await expect(clearing).rejects.toMatchObject({ code: 'input-failed' });
    });
    const draft = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    expect(draft.value).toBe('r');
    expect(view.getByTestId('xlsx-selection')).toBeTruthy();
    fireEvent.keyDown(draft, { key: 'Escape' });
    const edge = deferred<xlsx.SelectionData>();
    host.selectionData.mockReturnValueOnce(edge.promise);
    fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
    expect(host.selectionData).toHaveBeenLastCalledWith(0, 0, 0, 'down');
    await act(async () => { await api.clearSelection(); });
    await act(async () => edge.resolve({ edge: { row: 3, col: 0 } }));
    expect(view.queryByTestId('xlsx-selection')).toBeNull();
    expect(host.sent).toHaveLength(1);
  });

  it.each(['presence', 'provider'] as const)('paints remote changes and clears merged peers on departure and replacement with %s', async (key) => {
    const host = collaborativePeerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const onError = mock((_error: Error) => {});
    const replicas = mock((_replica: CollaborationReplica | null) => {});
    const awareness = new Set<(peers: readonly AwarenessPeer[]) => void>();
    const cursor = mock(() => {});
    const peer: AwarenessPeer = { clientId: 202, clock: 1, lastSeen: Date.now(), cursorMovedAt: Date.now(),
      user: { name: 'Peer', color: '#0B57D0' },
      cursor: { sheet: 'sheet:0', anchor: { row: 0, col: 1 }, head: { row: 0, col: 1 } } };
    const collaboration = { clientId: 101, initialUpdate: Uint8Array.of(7), onReplica: replicas,
      [key]: { peers: [peer], setCursor: cursor,
        onAwareness(listener: (peers: readonly AwarenessPeer[]) => void) {
          awareness.add(listener); listener([peer]); return () => { awareness.delete(listener); };
        } } };
    host.frame.mockImplementation(async (viewport, options) => ({ viewport, sheet: options?.sheet ?? 0,
      sequence: host.session.throughSeq, epoch: 2, version: 'v2',
      displayList: { width: 800, height: 600,
        grid: { startRow: 0, startCol: 0, rowOffsets: [0, 24, 48], colOffsets: [0, 96, 192, 288] },
        commands: [{ op: 'text', text: host.cells.get('0:0:0')!, x: 8, y: 18, fontSize: 11, color: '#000000' }] },
      mergedRanges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 2 } }] }));
    const view = render(host.asyncEditor({ collaboration, onReady: ready, onError }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    expect(onError).not.toHaveBeenCalled();
    expect(host.open.mock.calls[0]![1]).toMatchObject({ collaborative: true, clientId: 101, initialUpdate: Uint8Array.of(7) });
    expect(replicas).toHaveBeenCalledWith(host.replica);
    expect(host.bindCollaboration).toHaveBeenCalled();
    expect(awareness.size).toBe(1);
    expect(view.getByTestId('xlsx-remote-selection-202').style.width).toBe('288px');
    expect(view.getByTestId('xlsx-presence-chip-202')).toBeTruthy();
    expect(cursor).toHaveBeenCalledWith({ sheet: 'sheet:0', anchor: { row: 0, col: 0 }, head: { row: 0, col: 0 } });
    const api = ready.mock.calls[0]![0];
    expect(await api.collaboration!.encodeStateVector()).toEqual(Uint8Array.of(1));
    let merging!: Promise<unknown>;
    await act(async () => { merging = api.collaboration!.applyUpdate(new TextEncoder().encode('remote')); });
    expect(host.sent[0]).toMatchObject({ kind: 'applyUpdate', seq: 1 });
    await act(async () => host.ack(host.sent[0]));
    await merging;
    await advance();
    expect(painted[painted.length - 1].commands.some((command) => command.op === 'text' && command.text === 'remote')).toBe(true);
    await act(async () => { for (const listener of awareness) listener([]); });
    expect(view.queryByTestId('xlsx-remote-selection-202')).toBeNull();
    expect(view.queryByTestId('xlsx-presence-chip-202')).toBeNull();
    await act(async () => { for (const listener of awareness) listener([peer]); });
    view.rerender(host.asyncEditor({ file: file.slice(), onReady: ready }));
    expect(view.queryByTestId('xlsx-remote-selection-202')).toBeNull();
    expect(view.queryByTestId('xlsx-presence-chip-202')).toBeNull();
    expect(replicas).toHaveBeenLastCalledWith(null);
    expect(cursor).toHaveBeenLastCalledWith(null);
    expect(awareness.size).toBe(0);
    await expect(api.collaboration!.encodeStateVector()).rejects.toMatchObject({ code: 'document-replaced' });
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('keeps the cell draft when clicking beneath a remote selection', async () => {
    const host = collaborativePeerlessHarness();
    const peer: AwarenessPeer = { clientId: 202, clock: 1, lastSeen: Date.now(), cursorMovedAt: Date.now(),
      user: { name: 'Peer', color: '#0B57D0' },
      cursor: { sheet: 'sheet:0', anchor: { row: 0, col: 0 }, head: { row: 0, col: 0 } } };
    const view = render(host.asyncEditor({ collaboration: { clientId: 101,
      provider: { peers: [peer], setCursor: () => {},
        onAwareness(listener) { listener([peer]); return () => {}; } } } }));
    await opened();
    await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' }));
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    fireEvent.change(input, { target: { value: 'draft' } });
    const remote = view.getByTestId('xlsx-remote-selection-202');
    const layer = remote.closest('[style*="pointer-events: none"]');
    expect(layer).not.toBeNull();
    expect(view.getByTestId('xlsx-remote-label-202').closest('[style*="pointer-events: none"]')).toBe(layer);
    await act(async () => {
      fireEvent.mouseDown(input, { clientX: 12, clientY: 12, button: 0 });
      fireEvent.click(input, { clientX: 12, clientY: 12, button: 0 });
    });
    expect(view.getByTestId('xlsx-cell-editor')).toBe(input);
    expect(input.value).toBe('draft');
    expect(document.activeElement).toBe(input);
    expect(host.sent).toHaveLength(0);
    expect(host.cells.get('0:0:0')).toBe('initial');
  });

  it('orders pipe commands with local input and admits them while read-only', async () => {
    const host = collaborativePeerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const collaboration = { clientId: 101 };
    const view = render(host.asyncEditor({ collaboration, onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const applyPipe = host.bindCollaboration.mock.calls[0]![2]!;
    expect(typeof applyPipe).toBe('function');
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'local' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    const payload = { provider: 1, ops: [{ op: 'connect' as const, seq: 1 }] };
    let merging!: Promise<unknown>;
    await act(async () => { merging = applyPipe(payload); });
    expect(host.sent.map(({ kind, seq }) => [kind, seq])).toEqual([['editCell', 1], ['collabPipe', 2]]);
    expect(host.sent[1]).toMatchObject({ payload });
    expect(host.sent[1].afterSeq).toBeUndefined();
    await act(async () => {
      host.ack(host.sent[0], { paint: true });
      host.ack(host.sent[1], { result: { remoteUpdate: true, proposals: [] }, paint: true });
      await merging;
    });
    view.rerender(host.asyncEditor({ collaboration, onReady: ready, readOnly: true }));
    await waitFor(() => expect(host.sent[2]?.kind).toBe('setReadOnly'));
    await act(async () => { merging = applyPipe({ provider: 1, ops: [{ op: 'disconnect', seq: 2 }] }); });
    expect(host.sent.map(({ kind, seq }) => [kind, seq])).toEqual([
      ['editCell', 1], ['collabPipe', 2], ['setReadOnly', 3], ['collabPipe', 4],
    ]);
    await act(async () => { host.ack(host.sent[2]); host.ack(host.sent[3]); await merging; });
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('coalesces pipe ack frames and keeps print waiting for the installed frame', async () => {
    const host = collaborativePeerlessHarness();
    const view = render(host.asyncEditor({ collaboration: { clientId: 101 } }));
    await opened();
    await advance();
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('initial'));
    const frames = host.frame.mock.calls.length;
    const inputs = host.cellInputs.mock.calls.length;
    const paints = painted.length;
    const canvas = view.container.querySelector('canvas')!;
    const applyPipe = host.bindCollaboration.mock.calls[0]![2]!;
    const applying: Promise<unknown>[] = [];
    await act(async () => {
      applying.push(applyPipe({ provider: 1, ops: [{ op: 'connect', seq: 1 }] }));
      applying.push(applyPipe({ provider: 1, ops: [{ op: 'disconnect', seq: 2 }] }));
    });
    expect(host.sent.map((command) => command.kind)).toEqual(['collabPipe', 'collabPipe']);
    host.cells.set('0:0:0', 'intermediate');
    await act(async () => host.ack(host.sent[0], { paint: true, result: { remoteUpdate: true } }));
    expect(painted).toHaveLength(paints);
    expect(host.session.presentedThroughSeq).toBe(0);
    expect(host.cellInputs.mock.calls.length).toBe(inputs);
    host.cells.set('0:0:0', 'latest');
    await act(async () => {
      host.ack(host.sent[1], { paint: true, result: { remoteUpdate: true } });
      await Promise.all(applying);
    });
    const print = mock(() => {});
    replacePrint(print);
    const printing = host.commands().execute('print', null);
    await act(async () => {});
    expect(print).not.toHaveBeenCalled();
    expect(painted).toHaveLength(paints);
    expect(host.session.presentedThroughSeq).toBe(0);
    expect(canvas.dataset.commandCoverage).toBe('0');
    await tick();
    expect(await printing).toMatchObject({ ok: true });
    expect(print).toHaveBeenCalledTimes(1);
    expect(painted).toHaveLength(paints + 1);
    expect(painted[paints].commands.some((entry) => entry.op === 'text' && entry.text === 'latest')).toBe(true);
    expect(host.session.presentedThroughSeq).toBe(2);
    expect(canvas.dataset.commandCoverage).toBe('2');
    expect(host.cellInputs.mock.calls.length).toBe(inputs + 1);
    expect(input.value).toBe('latest');
    await advance();
    expect(host.frame.mock.calls.length).toBe(frames);
    expect(painted).toHaveLength(paints + 1);
  });

  it('presents a pipe frame covering a pending local edit without waiting for animation', async () => {
    const host = collaborativePeerlessHarness();
    const view = render(host.asyncEditor({ collaboration: { clientId: 101 } }));
    await opened();
    await advance();
    const applyPipe = host.bindCollaboration.mock.calls[0]![2]!;
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'local' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    let applying!: Promise<unknown>;
    await act(async () => { applying = applyPipe({ provider: 1, ops: [{ op: 'connect', seq: 1 }] }); });
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'collabPipe']);
    const pipe = host.sent[1];
    const request = pipe.frame!;
    host.cells.set('0:0:0', 'local');
    const frame = await host.frame(request.viewport, { sheet: request.sheet });
    await act(async () => {
      host.push({ throughSeq: pipe.seq, version: 'v1',
        statuses: host.sent.map((command) => ({ seq: command.seq, status: 'applied' })),
        frame: { ...frame, ...host.session.commandIdentity, coversThroughSeq: pipe.seq,
          requestGeneration: request.requestGeneration ?? request.generation, zoom: request.zoom, dpr: request.dpr } });
      await applying;
    });
    expect(host.session.presentedThroughSeq).toBe(pipe.seq);
    expect(view.container.querySelector('canvas')!.dataset.commandCoverage).toBe(String(pipe.seq));
    expect(painted[painted.length - 1].commands.some((entry) => entry.op === 'text' && entry.text === 'local')).toBe(true);
  });

  it('presents a pipe no-op without installing a frame or fetching cell input', async () => {
    const host = collaborativePeerlessHarness();
    const view = render(host.asyncEditor({ collaboration: { clientId: 101 } }));
    await opened();
    await advance();
    await waitFor(() => expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('initial'));
    const frames = host.frame.mock.calls.length;
    const inputs = host.cellInputs.mock.calls.length;
    const paints = painted.length;
    const applyPipe = host.bindCollaboration.mock.calls[0]![2]!;
    let applying!: Promise<unknown>;
    await act(async () => { applying = applyPipe({ provider: 1, ops: [{ op: 'connect', seq: 1 }] }); });
    const command = await host.commandAt(0);
    let presented = false;
    const waiting = host.session.whenPresented(command.seq).then(() => { presented = true; });
    await act(async () => { host.ack(command, { status: 'noop' }); await applying; });
    await waitFor(() => expect(presented).toBe(true));
    await waiting;
    fireEvent.scroll(view.getByTestId('xlsx-scroll'));
    await advance();
    expect(view.container.querySelector('canvas')!.dataset.commandCoverage).toBe(String(command.seq));
    expect(host.frame.mock.calls.length).toBe(frames);
    expect(host.cellInputs.mock.calls.length).toBe(inputs);
    expect(painted).toHaveLength(paints);
  });

  for (const attached of [true, false]) {
    it(`uses ${attached ? 'the attached frame' : 'one fallback frame'} for a remote update`, async () => {
      const host = collaborativePeerlessHarness();
      const ready = mock((_api: XlsxAsyncEditorApi) => {});
      const view = render(host.asyncEditor({ collaboration: { clientId: 101 }, onReady: ready }));
      await opened();
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
      await advance();
      const frames = host.frame.mock.calls.length;
      let applying!: Promise<unknown>;
      await act(async () => { applying = ready.mock.calls[0]![0].collaboration!.applyUpdate(new TextEncoder().encode('remote')); });
      const command = host.sent[host.sent.length - 1];
      expect(command.kind).toBe('applyUpdate');
      await act(async () => { host.ack(command, { paint: attached }); await applying; });
      if (attached) {
        expect(painted[painted.length - 1].commands.some((entry) => entry.op === 'text' && entry.text === 'remote')).toBe(true);
        expect(host.session.markPresented).toHaveBeenLastCalledWith({ ...host.session.commandIdentity, coversThroughSeq: command.seq });
      }
      await advance();
      expect(host.frame.mock.calls.length).toBe(frames + (attached ? 0 : 1));
      expect(view.container.querySelector('canvas')!.dataset.commandCoverage).toBe(String(command.seq));
    });
  }

  for (const attached of [true, false]) {
    it(`uses ${attached ? 'the attached frame' : 'one fallback frame'} for a remote update from the worker replica`, async () => {
      const host = collaborativePeerlessHarness();
      const view = render(host.asyncEditor({ collaboration: { clientId: 101 } }));
      await opened();
      await advance();
      const frames = host.frame.mock.calls.length;
      const applying = host.replica.async!.applyUpdate(new TextEncoder().encode('remote'));
      const command = await host.commandAt(0);
      await act(async () => { host.ack(command, { paint: attached }); await applying; });
      if (attached) {
        expect(painted[painted.length - 1].commands.some((entry) => entry.op === 'text' && entry.text === 'remote')).toBe(true);
        expect(host.session.presentedThroughSeq).toBe(command.seq);
      }
      await advance();
      expect(host.frame.mock.calls.length).toBe(frames + (attached ? 0 : 1));
      expect(view.container.querySelector('canvas')!.dataset.commandCoverage).toBe(String(command.seq));
    });
  }

  it('sequences remote updates with local edits and read-only changes', async () => {
    const host = collaborativePeerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const collaboration = { clientId: 101 };
    const view = render(host.asyncEditor({ collaboration, onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    expect(host.bindCollaboration).toHaveBeenCalled();
    const api = ready.mock.calls[0]![0];
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'local' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    let applied = false;
    let merging!: Promise<unknown>;
    await act(async () => {
      merging = api.collaboration!.applyUpdate(new TextEncoder().encode('remote')).then(() => { applied = true; });
    });
    expect(host.sent.map(({ kind, seq }) => [kind, seq])).toEqual([['editCell', 1], ['applyUpdate', 2]]);
    expect(host.session.throughSeq).toBe(0);
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(applied).toBe(false);
    await act(async () => host.ack(host.sent[0], { paint: true }));
    expect(host.cells.get('0:0:0')).toBe('local');
    expect(applied).toBe(false);
    await act(async () => host.ack(host.sent[1], { paint: true }));
    await merging;
    expect(applied).toBe(true);
    expect(host.cells.get('0:0:0')).toBe('remote');
    view.rerender(host.asyncEditor({ collaboration, onReady: ready, readOnly: true }));
    await waitFor(() => expect(host.sent[2]?.kind).toBe('setReadOnly'));
    await act(async () => {
      merging = api.collaboration!.applyUpdate(new TextEncoder().encode('read-only remote'));
    });
    expect(host.sent.map(({ kind, seq }) => [kind, seq])).toEqual([
      ['editCell', 1], ['applyUpdate', 2], ['setReadOnly', 3], ['applyUpdate', 4],
    ]);
    await act(async () => {
      host.ack(host.sent[2]);
      host.push({ throughSeq: 3, version: 'v2', statuses: [], editState: { readOnly: true } });
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    });
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(host.session.editState.readOnly).toBe(true);
    expect(host.cells.get('0:0:0')).toBe('remote');
    await act(async () => host.ack(host.sent[3], { paint: true }));
    await merging;
    await advance();
    expect(host.sent).toHaveLength(4);
    expect(host.session.throughSeq).toBe(4);
    expect(painted[painted.length - 1].commands.some((command) =>
      command.op === 'text' && command.text === 'read-only remote')).toBe(true);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });
});

describe('worker editor open and empty states', () => {
  it('does not blame the file for an engine that could not be loaded', async () => {
    const cause = markEngineLoadError(new Error('Load failed'));
    const open = spyOn(editableWorkbookSessionBackend, 'open').mockRejectedValue(cause);
    restorers.push(() => open.mockRestore());
    const onError = mock((_error: Error) => {});
    const view = render(<XlsxWorkerEditor backend="peerless" file={file} onError={onError} />);
    await waitFor(() => expect(view.queryByTestId('xlsx-error')).not.toBeNull());
    const failure = view.getByTestId('xlsx-error');
    expect(failure.getAttribute('data-failure')).toBe('load');
    expect(failure.textContent).toContain("The editor couldn't load");
    expect(failure.textContent).toContain('Check your connection, then reload the page.');
    expect(within(failure).getByRole('button', { name: 'Reload page' })).toBeTruthy();
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]![0]).toMatchObject({
      name: 'XlsxWorkerSessionFailedError', code: 'worker-session-failed', reason: 'engine-load-failed', cause,
    });
  });

  it('shows a styled, localized open failure with the technical details and reports it once', async () => {
    const open = spyOn(editableWorkbookSessionBackend, 'open').mockRejectedValue(new Error('Unsupported zip entry'));
    restorers.push(() => open.mockRestore());
    const onError = mock((_error: Error) => {});
    const view = render(<XlsxWorkerEditor backend="peerless" file={file} onError={onError}
      i18n={{ editor: { openError: 'Öffnen fehlgeschlagen' } }} />);
    await waitFor(() => expect(view.queryByTestId('xlsx-error')).not.toBeNull());
    const failure = view.getByTestId('xlsx-error');
    expect(failure.getAttribute('role')).toBe('alert');
    expect(failure.getAttribute('data-failure')).toBe('open');
    expect(failure.textContent).toContain('Öffnen fehlgeschlagen');
    expect(failure.textContent).toContain('The file may be damaged');
    expect(failure.querySelector('summary')?.textContent).toBe('Show details');
    expect(failure.querySelector('details pre')?.textContent).toContain('Unsupported zip entry');
    expect(view.getByTestId('xlsx-workspace').contains(failure)).toBe(true);
    expect(within(failure).queryByRole('button')).toBeNull();
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]).toHaveLength(1);
    expect(onError.mock.calls[0][0].message).toContain('Unsupported zip entry');
  });

  it('asks for a workbook when no file is given', async () => {
    const view = render(<XlsxWorkerEditor backend="peerless" />);
    await waitFor(() => expect(view.queryByTestId('xlsx-empty')).not.toBeNull());
    expect(view.getByTestId('xlsx-empty').getAttribute('role')).toBe('status');
    expect(view.getByTestId('xlsx-empty').textContent).toBe('Open an XLSX file');
    expect(view.queryByTestId('xlsx-error')).toBeNull();
  });
});

describe('peerless editor chunk failures', () => {
  beforeEach(() => {
    const errors = spyOn(console, 'error').mockImplementation(() => {});
    restorers.push(() => errors.mockRestore());
  });

  async function rejectChunk(reject: (reason: unknown) => void, failure: Error) {
    try { await act(async () => { reject(failure); }); }
    catch (error) { if (error !== failure) throw error; }
  }

  it('keeps host siblings mounted and shows the editor error after a rejected import', async () => {
    const chunk = deferred<Awaited<ReturnType<typeof xlsxPeerlessEditorLoader.load>>>();
    const load = spyOn(xlsxPeerlessEditorLoader, 'load').mockReturnValue(chunk.promise);
    restorers.push(() => load.mockRestore());
    const view = render(<><span>Host sibling</span><XlsxWorkerEditor backend="peerless" file={file} /></>);
    await rejectChunk(chunk.reject, new Error('Chunk fetch failed'));

    expect(view.queryByText('Host sibling')).not.toBeNull();
    expect(view.getByTestId('xlsx-error').getAttribute('role')).toBe('alert');
    expect(view.getByTestId('xlsx-error').textContent).toContain("The editor couldn't load");
    expect(view.getByTestId('xlsx-error').textContent).toContain('Failed to load');
  });

  it('reports a typed chunk load error once even when the host callback throws', async () => {
    const chunk = deferred<Awaited<ReturnType<typeof xlsxPeerlessEditorLoader.load>>>();
    const load = spyOn(xlsxPeerlessEditorLoader, 'load').mockReturnValue(chunk.promise);
    restorers.push(() => load.mockRestore());
    const onError = mock((_error: Error) => { throw new Error('Host callback failed'); });
    const view = render(<StrictMode><span>Host sibling</span>
      <XlsxWorkerEditor backend="peerless" file={file} onError={onError} />
    </StrictMode>);
    const failure = new Error('Chunk fetch failed');
    await rejectChunk(chunk.reject, failure);
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0][0]).toBeInstanceOf(Error);
    expect(onError.mock.calls[0][0]).toMatchObject({
      name: 'XlsxWorkerEditorChunkLoadError', code: 'chunk-load-failed', cause: failure,
    });
    view.rerender(<StrictMode><span>Host sibling</span>
      <XlsxWorkerEditor backend="peerless" file={new Uint8Array([4])} onError={onError} />
    </StrictMode>);
    await advance();
    expect(onError).toHaveBeenCalledTimes(1);
    expect(view.queryByText('Host sibling')).not.toBeNull();
  });

  it('retries a transient import failure on a later mount without opening a main-thread peer', async () => {
    const host = peerlessHarness();
    const chunk = deferred<Awaited<ReturnType<typeof xlsxPeerlessEditorLoader.load>>>();
    const originalLoad = xlsxPeerlessEditorLoader.load;
    const load = spyOn(xlsxPeerlessEditorLoader, 'load').mockImplementation(originalLoad)
      .mockReturnValueOnce(chunk.promise);
    restorers.push(() => load.mockRestore());
    const onError = mock((_error: Error) => {});
    const failed = render(<XlsxWorkerEditor backend="peerless" file={file} onError={onError} />);
    const failure = new Error('Transient chunk fetch failure');
    await rejectChunk(chunk.reject, failure);
    failed.unmount();

    try {
      render(<XlsxWorkerEditor backend="peerless" file={file} onError={onError} onReady={host.ready} />);
      await opened();
    } catch (error) { if (error !== failure) throw error; }

    expect(load).toHaveBeenCalledTimes(2);
    await waitFor(() => expect(host.ready).toHaveBeenCalledTimes(1));
    expect(onError).toHaveBeenCalledTimes(1);
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });
});

describe('peerless workbook worker editor', () => {
  it('follows the worker to a surviving sheet when a remote update removes the active sheet', async () => {
    const host = collaborativePeerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ collaboration: { clientId: 101 }, onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
    const switched = host.sent[host.sent.length - 1]!;
    if (switched.kind !== 'setActiveSheet') throw new Error('Expected a sheet tab command');
    expect(switched.payload.args).toEqual([1]);
    await act(async () => host.ack(switched, { selection: switched.payload.selection, paint: true }));
    expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
    let merging!: Promise<unknown>;
    await act(async () => { merging = ready.mock.calls[0]![0].collaboration!.applyUpdate(new TextEncoder().encode('remote')); });
    const updateIndex = host.sent.length - 1;
    const update = host.sent[updateIndex]!;
    expect(update.kind).toBe('applyUpdate');
    const seen = { sheetView: host.sheetView.mock.calls.length, cellGeometry: host.cellGeometry.mock.calls.length,
      cellInputs: host.cellInputs.mock.calls.length, frame: host.frame.mock.calls.length };
    await act(async () => host.push({ throughSeq: update.seq, version: 'v9',
      statuses: [{ seq: update.seq, status: 'applied', committed: true, result: { remoteUpdate: true, proposals: [] } }],
      editState: { activeSheet: 0, sheets: [{ id: 'sheet:0', index: 0, name: 'First' }] } }));
    await merging;
    await advance();
    expect(view.queryByRole('tab', { name: 'Second' })).toBeNull();
    expect(view.getByRole('tab', { name: 'First' }).getAttribute('aria-selected')).toBe('true');
    expect(host.sent.slice(updateIndex + 1).filter((command) => command.kind === 'setActiveSheet'))
      .toEqual([expect.objectContaining({ payload: expect.objectContaining({ args: [0] }) })]);
    expect(host.sent.slice(updateIndex + 1).filter((command) => (command.frame?.sheet ?? 0) !== 0)).toEqual([]);
    expect(host.sheetView.mock.calls.slice(seen.sheetView).filter(([sheet]) => sheet !== 0)).toEqual([]);
    expect(host.cellGeometry.mock.calls.slice(seen.cellGeometry).filter(([sheet]) => sheet !== 0)).toEqual([]);
    expect(host.cellInputs.mock.calls.slice(seen.cellInputs).filter(([sheet]) => sheet !== 0)).toEqual([]);
    expect(host.frame.mock.calls.slice(seen.frame).filter(([, options]) => (options?.sheet ?? 0) !== 0)).toEqual([]);
  });

  it('keeps the active sheet by id when a remote update inserts a sheet before it', async () => {
    const host = collaborativePeerlessHarness();
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(host.asyncEditor({ collaboration: { clientId: 101 }, onReady: ready }));
    await opened();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
    const switched = host.sent[host.sent.length - 1]!;
    if (switched.kind !== 'setActiveSheet') throw new Error('Expected a sheet tab command');
    await act(async () => host.ack(switched, { selection: switched.payload.selection, paint: true }));
    let merging!: Promise<unknown>;
    await act(async () => { merging = ready.mock.calls[0]![0].collaboration!.applyUpdate(new TextEncoder().encode('remote')); });
    const updateIndex = host.sent.length - 1;
    const update = host.sent[updateIndex]!;
    await act(async () => host.push({ throughSeq: update.seq, version: 'v9',
      statuses: [{ seq: update.seq, status: 'applied', committed: true, result: { remoteUpdate: true, proposals: [] } }],
      editState: { activeSheet: 2, sheets: [{ id: 'sheet:9', index: 0, name: 'Inserted' },
        { id: 'sheet:0', index: 1, name: 'First' }, { id: 'sheet:1', index: 2, name: 'Second' }] } }));
    await merging;
    await advance();
    expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
    expect(host.sent.slice(updateIndex + 1).filter((command) => command.kind === 'setActiveSheet')).toEqual([]);
    expect(host.sent.slice(updateIndex + 1).filter((command) => command.frame && command.frame.sheet !== 2)).toEqual([]);
  });

  it('bounds visible Enter commits with unchanged formatting and geometry', async () => {
    const formattingRenders = mock(() => {});
    const formulaRenders = mock(() => {});
    const Toolbar = EditorToolbar.Toolbar;
    const FormulaBar = EditorToolbar.FormulaBar;
    const toolbar = spyOn(EditorToolbar, 'Toolbar').mockImplementation((props) =>
      <Profiler id="formatting" onRender={formattingRenders}><Toolbar {...props} /></Profiler>);
    const formula = spyOn(EditorToolbar, 'FormulaBar').mockImplementation((props) =>
      <Profiler id="formula" onRender={formulaRenders}><FormulaBar {...props} /></Profiler>);
    const accessibility = spyOn(xlsx, 'buildA11yGrid');
    restorers.push(() => toolbar.mockRestore(), () => formula.mockRestore(), () => accessibility.mockRestore());
    const host = peerlessHarness(false, false, true);
    for (let row = 1; row <= 3; row++) host.cells.set(`0:${row}:0`, `next ${row}`);
    const view = await host.mount();
    await advance();
    expect(formattingRenders).toHaveBeenCalled();
    expect(formulaRenders).toHaveBeenCalled();
    for (let index = 0; index < 3; index++) {
      await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' }));
      await act(async () => fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: `edit ${index}` } }));
      const geometry = deferred<xlsx.WorkbookSheetView>();
      host.sheetView.mockReturnValueOnce(geometry.promise);
      const inputs: { a1: string; reply: ReturnType<typeof deferred<Awaited<ReturnType<typeof host.cellInputs>>>> }[] = [];
      host.cellInputs.mockImplementation((_sheet, a1) => {
        const reply = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
        inputs.push({ a1, reply });
        return reply.promise;
      });
      formattingRenders.mockClear(); formulaRenders.mockClear(); host.renderCount.mockClear(); accessibility.mockClear();
      await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' }));
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe(`A${index + 2}`);
      expect(accessibility).toHaveBeenCalledTimes(1);
      expect(formattingRenders).not.toHaveBeenCalled();
      const command = host.sent[index]!;
      expect(command.kind).toBe('editCell');
      await act(async () => host.ack(command));
      const request = command.frame!;
      const frame = await host.frame(request.viewport, { sheet: request.sheet });
      await act(async () => host.push({ throughSeq: command.seq, version: frame.version, statuses: [], frame: {
        ...frame, ...host.session.commandIdentity, coversThroughSeq: command.seq,
        requestGeneration: request.requestGeneration ?? request.generation, zoom: request.zoom, dpr: request.dpr,
      } }));
      await tick();
      expect(accessibility).toHaveBeenCalledTimes(2);
      const beforeGeometry = host.renderCount.mock.calls.length;
      await act(async () => geometry.resolve({ sheet: 0, version: `v${index + 2}`, contentWidth: 4000, contentHeight: 6000,
        frozenRows: 0, frozenCols: 0, frozenWidth: 0, frozenHeight: 0, initialScrollX: 0, initialScrollY: 0 }));
      expect(host.renderCount.mock.calls.length).toBe(beforeGeometry);
      await act(async () => {
        for (const { a1, reply } of inputs) reply.resolve({ sheet: 0, version: frame.version,
          cells: [[{ a1, input: `next ${index + 1}`, isFormula: false }]] });
      });
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe(`next ${index + 1}`);
      expect(accessibility).toHaveBeenCalledTimes(2);
      expect(formattingRenders).not.toHaveBeenCalled();
      expect(formulaRenders.mock.calls.length).toBeLessThanOrEqual(2);
      expect(host.renderCount.mock.calls.length).toBeLessThanOrEqual(3);
      const beforeAck = host.renderCount.mock.calls.length;
      await act(async () => host.push({ throughSeq: command.seq, version: frame.version,
        statuses: [{ seq: command.seq, status: 'noop', committed: false }], editState: { canUndo: true, canRedo: true } }));
      await advance();
      expect(host.renderCount.mock.calls.length).toBe(beforeAck);
      expect(accessibility).toHaveBeenCalledTimes(2);
    }
  });

  for (const source of ['formula', 'cell'] as const) it(`formula input after a ${source} Enter waits for the next cell text and keeps a whole selection when it lands`, async () => {
    const host = peerlessHarness();
    host.cells.set('0:0:0', 'first');
    host.cells.set('0:1:0', 'second');
    const view = await host.mount();
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('first'));
    const next = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    host.cellInputs.mockImplementation(() => next.promise);
    if (source === 'formula') {
      fireEvent.focus(input);
      fireEvent.change(input, { target: { value: 'edited' } });
      await act(async () => fireEvent.keyDown(input, { key: 'Enter' }));
    } else {
      await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'e' }));
      const cell = view.getByTestId('xlsx-cell-editor');
      fireEvent.change(cell, { target: { value: 'edited' } });
      await act(async () => fireEvent.keyDown(cell, { key: 'Enter' }));
    }
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A2');
    expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'edited'] } });
    await act(async () => host.ack(host.sent[0]!, { paint: true }));
    await advance();
    expect(input.value).toBe('');
    input.focus();
    input.select();
    await act(async () => next.resolve({ sheet: 0, version: 'v1', cells: [[{ a1: 'A2', input: 'second', isFormula: false }]] }));
    expect(input.value).toBe('second');
    expect([input.selectionStart, input.selectionEnd]).toEqual([0, 'second'.length]);
  });

  it('sealing formula input preserves its text and protects a newer draft from covering paint', async () => {
    const host = peerlessHarness();
    host.cells.set('0:0:0', 'A');
    const view = await host.mount();
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('A'));
    fireEvent.focus(input);
    fireEvent.change(input, { target: { value: `${input.value}B` } });
    const bold = host.commands().execute('bold', null);
    await act(async () => {});
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'applyOps']);
    expect(input.value).toBe('AB');
    fireEvent.change(input, { target: { value: `${input.value}C` } });
    await act(async () => host.ack(host.sent[0], { paint: true }));
    expect(input.value).toBe('ABC');
    await act(async () => host.ack(host.sent[1]));
    await bold;
    fireEvent.keyDown(input, { key: 'Enter' });
    expect(host.sent[2]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'ABC'] } });
    await act(async () => host.ack(host.sent[2], { paint: true }));
    await advance();
    expect(host.cells.get('0:0:0')).toBe('ABC');
  });

  it('submitted formula text remains visible until covering paint without resubmission', async () => {
    const host = peerlessHarness();
    host.cells.set('0:0:0', 'A');
    const view = await host.mount();
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('A'));
    fireEvent.change(input, { target: { value: 'AB' } });
    const bold = host.commands().execute('bold', null);
    await act(async () => {});
    await act(async () => { host.ack(host.sent[0]); host.ack(host.sent[1]); });
    await bold;
    expect(input.value).toBe('AB');
    const italic = host.commands().execute('italic', null);
    await act(async () => {});
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'applyOps', 'applyOps']);
    expect(input.value).toBe('AB');
    await act(async () => host.ack(host.sent[2], { paint: true }));
    await italic;
    await advance();
    expect(input.value).toBe('AB');
  });

  it('keeps focused formula reads across cancelled cell input and scrolling', async () => {
    const host = peerlessHarness();
    host.cells.set('0:0:1', 'second');
    const view = await host.mount();
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
    const scroll = view.getByTestId('xlsx-scroll');
    const canvas = view.container.querySelector('canvas')!;
    await waitFor(() => expect(input.value).toBe('initial'));
    await advance();
    const reply = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    const result = { sheet: 0, version: 'v1', cells: [[{ a1: 'B1', input: 'second', isFormula: false }]] };
    host.cellInputs.mockReturnValue(reply.promise);
    await act(async () => fireEvent.keyDown(scroll, { key: 'ArrowRight' }));
    const selection: xlsxWorker.WorkbookCommandSelection = { sheetId: 'sheet:0', activeCell: { row: 0, col: 1 },
      range: { kind: 'rowCol', start: { row: 0, col: 1 }, end: { row: 0, col: 1 } } };
    expect(host.sent).toHaveLength(1);
    expect(host.sent[0]).toMatchObject({ kind: 'select', payload: { selection } });
    await act(async () => host.ack(host.sent[0], { paint: true, selection }));
    await advance();
    expect(name.value).toBe('B1');
    expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'B1', { decimal: '.', group: ',' });
    fireEvent.keyDown(scroll, { key: 'x' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
    await act(async () => reply.resolve(result));
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(input.value).toBe('second');
    host.cellInputs.mockResolvedValue({ ...result, version: 'v2' });
    const nextFrame = host.frame.getMockImplementation()!;
    host.frame.mockImplementationOnce(async (...args) => ({ ...await nextFrame(...args), version: 'v2' }));
    const reads = host.cellInputs.mock.calls.length;
    const frames = host.frame.mock.calls.length;
    const coverage = canvas.dataset.commandCoverage;
    expect(coverage).toBe('1');
    scroll.scrollTop = 24;
    fireEvent.scroll(scroll);
    await advance();
    expect(host.frame.mock.calls.length).toBeGreaterThan(frames);
    expect(canvas.dataset.commandCoverage).toBe(coverage);
    expect(host.cellInputs.mock.calls.length).toBeGreaterThan(reads);
    expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'B1', { decimal: '.', group: ',' });
    expect(name.value).toBe('B1');
    expect(input.value).toBe('second');
    expect(host.sent).toHaveLength(1);
  });

  it('refetches focused cell input on selection-range, scroll, painted-version and selected-cell changes', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    await advance();
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('initial'));
    const reads = host.cellInputs.mock.calls.length;
    await act(async () => host.setReadOnly(view, false));
    await advance();
    expect(host.cellInputs.mock.calls.length).toBe(reads);
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => fireEvent.keyDown(scroll, { key: 'ArrowRight', shiftKey: true }));
    expect(host.cellInputs.mock.calls.length).toBe(reads + 1);
    expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'A1', { decimal: '.', group: ',' });
    await act(async () => host.ack(host.sent[0], { paint: true }));
    expect(host.cellInputs.mock.calls.length).toBe(reads + 2);
    expect(input.value).toBe('initial');
    scroll.scrollTop = 24;
    fireEvent.scroll(scroll);
    await advance();
    expect(host.cellInputs.mock.calls.length).toBe(reads + 3);
    expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'A1', { decimal: '.', group: ',' });
    const beforeVersionChange = host.cellInputs.mock.calls.length;
    const nextFrame = host.frame.getMockImplementation()!;
    host.frame.mockImplementationOnce(async (...args) => ({ ...await nextFrame(...args), version: 'v2' }));
    host.cells.set('0:0:0', 'changed');
    scroll.scrollTop = 48;
    fireEvent.scroll(scroll);
    await advance();
    expect(host.cellInputs.mock.calls.length).toBe(beforeVersionChange + 1);
    expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'A1', { decimal: '.', group: ',' });
    expect(input.value).toBe('changed');
    await act(async () => fireEvent.keyDown(scroll, { key: 'ArrowRight' }));
    expect(host.cellInputs.mock.calls.length).toBe(beforeVersionChange + 2);
    expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'B1', { decimal: '.', group: ',' });
  });

  for (const route of ['blur', 'composition'] as const) {
    it(`disables Redo after a same-cell formula ${route} commit`, async () => {
      const host = peerlessHarness(true);
      const selection: xlsxWorker.WorkbookCommandSelection = { sheetId: 'sheet:0', activeCell: { row: 0, col: 0 },
        range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } };
      host.push({ throughSeq: 0, version: 'v1', statuses: [], selection, editState: { canUndo: true, canRedo: false } });
      const view = await host.mount();
      const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
      const redo = view.getByTestId('xlsx-redo') as HTMLButtonElement;
      await waitFor(() => expect(input.value).toBe('initial'));
      await advance();
      expect(redo.getAttribute('aria-disabled')).toBe('true');
      expect(host.commands().getState('redo').enabled).toBe(false);
      fireEvent.focus(input);
      if (route === 'composition') fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: 'edited' } });
      if (route === 'composition') fireEvent.compositionEnd(input);
      else fireEvent.blur(input);
      await act(async () => {});
      expect(host.sent).toHaveLength(1);
      expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'edited'], selection } });
      expect(host.commands().getState('redo').enabled).toBe(true);
      expect(redo.getAttribute('aria-disabled')).toBeNull();
      await act(async () => host.ack(host.sent[0], { paint: true, selection }));
      await advance();
      expect(host.session.editState).toMatchObject({ canUndo: true, canRedo: false });
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
      expect(host.cells.get('0:0:0')).toBe('edited');
      expect(host.commands().getState('redo')).toMatchObject({ enabled: false, disabledReason: { code: 'nothing-to-redo' } });
      expect(redo.getAttribute('aria-disabled')).toBe('true');
    });
  }

  it('Redo reaches the worker behind an unacknowledged Undo', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => {
      host.ack(host.sent[0], { paint: true });
      host.push({ throughSeq: 1, version: 'v1', statuses: [], editState: { canUndo: true, canRedo: false } });
    });
    expect(host.commands().getState('redo').enabled).toBe(false);
    const undoing = host.commands().execute('undo', null);
    const redoing = host.commands().execute('redo', null);
    await act(async () => {});
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'undo', 'redo']);
    await act(async () => { host.ack(host.sent[1]); host.ack(host.sent[2], { paint: true }); });
    expect(await undoing).toMatchObject({ ok: true });
    expect(await redoing).toMatchObject({ ok: true });
  });

  for (const print of [undefined, mock(() => { throw new Error('Host print failed'); })]) {
    it(`${print ? 'throwing' : 'missing'} window.print leaves the worker session editable`, async () => {
      replacePrint(print);
      const host = peerlessHarness();
      const view = await host.mount();
      expect(await host.commands().execute('print', null)).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
      expect(view.queryByTestId('xlsx-error')).toBeNull();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'x'] } });
      await act(async () => host.ack(host.sent[0], { paint: true }));
      expect(host.cells.get('0:0:0')).toBe('x');
    });
  }

  it('a throwing Save callback leaves the worker session editable', async () => {
    const host = peerlessHarness();
    const view = await host.mount(() => { throw new Error('Host save failed'); });
    expect(await host.commands().execute('save', null)).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'x'] } });
    await act(async () => host.ack(host.sent[0], { paint: true }));
    expect(host.cells.get('0:0:0')).toBe('x');
  });

  it('formula Enter navigates after IME acknowledgement paint and conversion keyup', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const input = view.getByTestId('xlsx-formula-input');
    fireEvent.focus(input);
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '確定' } });
    fireEvent.keyDown(input, { key: 'Enter', isComposing: true });
    fireEvent.compositionEnd(input);
    await act(async () => {});
    await act(async () => host.ack(host.sent[0], { paint: true }));
    expect(host.session.presentedThroughSeq).toBe(host.sent[0].seq);
    fireEvent.keyUp(input, { key: 'Enter' });
    fireEvent.keyDown(input, { key: 'Enter' });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A2');
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'select']);
    expect(host.sent[1]).toMatchObject({ payload: { selection: { activeCell: { row: 1, col: 0 } } } });
  });

  it('mouse format painting applies when a held selection finishes after acknowledgement and paint', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const capturing = host.commands().execute('paintFormat', null);
    await act(async () => {});
    await act(async () => host.ack(host.sent[0], { result: { formatToken: 'format:1' } }));
    await capturing;
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(scroll, { clientX: 120, clientY: 12, button: 0 });
    expect(host.sent[1].kind).toBe('select');
    await act(async () => host.ack(host.sent[1], { paint: true }));
    expect(host.sent.filter((command) => command.kind === 'applyFormat')).toHaveLength(0);
    fireEvent.mouseUp(window, { clientX: 120, clientY: 12, button: 0 });
    await act(async () => {});
    expect(host.sent[2]).toMatchObject({ kind: 'applyFormat', payload: {
      formatToken: 'format:1', target: { sheetId: 'sheet:0', range: {
        kind: 'rowCol', start: { row: 0, col: 1 }, end: { row: 0, col: 1 },
      } },
    } });
    await act(async () => host.ack(host.sent[2], { paint: true }));
    expect(host.commands().getState('paintFormat').active).toBe(false);
  });

  it('toolbar formatting preserves the reverse selection anchor through the next edit', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowDown' });
    fireEvent.keyDown(scroll, { key: 'ArrowDown' });
    fireEvent.keyDown(scroll, { key: 'ArrowUp', shiftKey: true });
    fireEvent.keyDown(scroll, { key: 'ArrowUp', shiftKey: true });
    const selection: xlsxWorker.WorkbookCommandSelection = { sheetId: 'sheet:0', activeCell: { row: 2, col: 0 },
      range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 2, col: 0 } } };
    await act(async () => host.ack(host.sent[3], { paint: true, selection }));
    const formatting = host.commands().execute('bold', null);
    await act(async () => {});
    const bold = host.sent[4];
    expect(bold.payload).toMatchObject({ selection });
    await act(async () => host.ack(bold, { paint: true,
      selection: 'selection' in bold.payload ? bold.payload.selection : undefined }));
    await formatting;
    fireEvent.keyDown(scroll, { key: 'x' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(host.sent[5]).toMatchObject({ kind: 'editCell', payload: { args: [0, 2, 0, 'x'] } });
  });

  it('a delayed toolbar reply preserves newer clipboard-blocked navigation', async () => {
    const host = peerlessHarness();
    const first = deferred<string>();
    const second = deferred<string>();
    replaceClipboard('readText', mock().mockReturnValueOnce(first.promise).mockReturnValueOnce(second.promise));
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, plainPasteKey);
    const formatting = host.commands().execute('bold', null);
    fireEvent.keyDown(scroll, plainPasteKey);
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    await act(async () => first.resolve('first'));
    expect(host.sent.map((command) => command.kind)).toEqual(['editCells', 'applyOps']);
    await act(async () => {
      host.ack(host.sent[0]);
      host.ack(host.sent[1], { paint: true, selection: { sheetId: 'sheet:0',
        range: { kind: 'a1', a1: 'A1' } } });
    });
    await formatting;
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
    await act(async () => second.resolve('second'));
    await act(async () => {
      host.ack(host.sent[2]);
      host.ack(host.sent[3], { paint: true, selection: { sheetId: 'sheet:0',
        range: { kind: 'a1', a1: 'B1' } } });
    });
    fireEvent.keyDown(scroll, { key: 'x' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(host.sent[4]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 1, 'x'] } });
  });

  for (const range of [false, true]) {
    it(`sheet tabs retain independent ${range ? 'reverse ranges' : 'active cells'} before and after acknowledgement`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
      const acknowledgeTab = async () => {
        const command = host.sent[host.sent.length - 1];
        if (command.kind !== 'setActiveSheet') throw new Error('Expected a sheet tab command');
        expect(command.payload.selection).toBeDefined();
        await act(async () => host.ack(command, { selection: command.payload.selection }));
      };
      await act(async () => {
        for (const key of ['ArrowRight', 'ArrowRight', 'ArrowDown', 'ArrowDown']) fireEvent.keyDown(scroll, { key });
      });
      if (range) {
        fireEvent.keyDown(scroll, { key: 'ArrowUp', shiftKey: true });
        fireEvent.keyDown(scroll, { key: 'ArrowLeft', shiftKey: true });
      }
      const first = host.sent[host.sent.length - 1].payload;
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'First' })); });
      expect(name.value).toBe('C3');
      await acknowledgeTab();
      expect(name.value).toBe('C3');
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
      expect(name.value).toBe('A1');
      await acknowledgeTab();
      expect(name.value).toBe('A1');
      await act(async () => {
        for (const key of ['ArrowRight', 'ArrowDown', 'ArrowDown', 'ArrowDown']) fireEvent.keyDown(scroll, { key });
      });
      const second = host.sent[host.sent.length - 1].payload;
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'First' })); });
      expect(name.value).toBe('C3');
      expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'setActiveSheet', payload: first });
      await acknowledgeTab();
      expect(name.value).toBe('C3');
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
      expect(name.value).toBe('B4');
      expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'setActiveSheet', payload: second });
      await acknowledgeTab();
      expect(name.value).toBe('B4');
    });
  }

  for (const first of [{ x: 0, y: 0 }, { x: 384, y: 240 }]) {
    it(`sheet tabs restore independent scroll positions from ${first.x},${first.y} without revealing the selection`, async () => {
      const host = peerlessHarness();
      const initialView = await host.sheetView(0);
      host.sheetView.mockImplementation(async (sheet) => ({ ...initialView, sheet,
        initialScrollX: 96, initialScrollY: 24,
      }));
      host.push({ throughSeq: 0, version: 'v1', statuses: [], selection: {
        sheetId: 'sheet:0', range: { kind: 'a1', a1: 'C3' },
      } });
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
      const tab = async (label: string) => {
        await act(async () => fireEvent.click(view.getByRole('tab', { name: label })));
        const command = host.sent[host.sent.length - 1];
        if (command.kind !== 'setActiveSheet') throw new Error('Expected a sheet tab command');
        await act(async () => host.ack(command, { selection: command.payload.selection }));
      };
      expect(scroll.scrollLeft).toBe(96);
      expect(scroll.scrollTop).toBe(24);
      scroll.scrollLeft = first.x; scroll.scrollTop = first.y;
      await tab('Second');
      expect(scroll.scrollLeft).toBe(96);
      expect(scroll.scrollTop).toBe(24);
      scroll.scrollLeft = 192; scroll.scrollTop = 72;
      await tab('First');
      expect(name.value).toBe('C3');
      expect(scroll.scrollLeft).toBe(first.x);
      expect(scroll.scrollTop).toBe(first.y);
      await tab('Second');
      expect(scroll.scrollLeft).toBe(192);
      expect(scroll.scrollTop).toBe(72);
      expect(host.cellGeometry).not.toHaveBeenCalled();
    });
  }

  it('keeps the content width when revisiting a frozen sheet scrolled to its right edge', async () => {
    const host = peerlessHarness();
    const initial = await host.sheetView(0);
    const frozen = { ...initial, frozenCols: 1, frozenWidth: 96 };
    host.sheetView.mockImplementation(async (sheet) => sheet === 0 ? frozen : { ...initial, sheet });
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    Object.defineProperty(scroll, 'offsetWidth', { value: scroll.clientWidth + 16 });
    const extent = scroll.firstElementChild as HTMLElement;
    const tab = async (label: string) => {
      await act(async () => fireEvent.click(view.getByRole('tab', { name: label })));
      const command = host.sent[host.sent.length - 1];
      if (command.kind !== 'setActiveSheet') throw new Error('Expected a sheet tab command');
      await act(async () => host.ack(command, { selection: command.payload.selection }));
    };
    const width = parseFloat(extent.style.width);
    expect(width).toBe(frozen.contentWidth);
    const rightEdge = width - scroll.clientWidth;
    scroll.scrollLeft = rightEdge;
    for (let visit = 0; visit < 3; visit++) {
      await tab('Second');
      expect(scroll.scrollLeft).toBe(0);
      await tab('First');
      expect(scroll.scrollLeft).toBe(rightEdge);
      expect(parseFloat(extent.style.width)).toBe(width);
    }
  });

  it('opens a sparse sheet at its saved scroll position with room for the viewport', async () => {
    const host = peerlessHarness();
    const initial = await host.sheetView(0);
    const saved = { ...initial, contentWidth: 96, contentHeight: 24, initialScrollX: 192, initialScrollY: 999 * 24 };
    host.sheetView.mockResolvedValueOnce(saved);
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const extent = scroll.firstElementChild as HTMLElement;
    expect(parseFloat(extent.style.width)).toBeGreaterThanOrEqual(saved.initialScrollX + scroll.clientWidth);
    expect(parseFloat(extent.style.height)).toBeGreaterThanOrEqual(saved.initialScrollY + scroll.clientHeight);
    expect(scroll.scrollLeft).toBe(saved.initialScrollX);
    expect(scroll.scrollTop).toBe(saved.initialScrollY);
  });

  it('keeps the saved scroll when an earlier visit ends before the sheet view arrives', async () => {
    const host = peerlessHarness();
    const initial = await host.sheetView(0);
    const saved = { ...initial, sheet: 1, initialScrollX: 192, initialScrollY: 936 };
    const pending = deferred<xlsx.WorkbookSheetView>();
    host.sheetView.mockImplementation(async (sheet) => sheet === 0 ? initial : pending.promise);
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const tab = async (name: string) => {
      await act(async () => fireEvent.click(view.getByRole('tab', { name })));
    };
    await tab('Second');
    expect(host.sheetView).toHaveBeenLastCalledWith(1);
    await tab('First');
    expect(view.getByRole('tab', { name: 'First' }).getAttribute('aria-selected')).toBe('true');
    await act(async () => pending.resolve(saved));
    await tab('Second');
    expect(scroll.scrollLeft).toBe(saved.initialScrollX);
    expect(scroll.scrollTop).toBe(saved.initialScrollY);
  });

  const neighborPrefetched = async (neighborDelay = 0) => {
    const host = peerlessHarness();
    const sample = await host.frame({ x: 0, y: 0, width: 800, height: 600 });
    host.frame.mockClear();
    const real = performance.now.bind(performance);
    let last = 0;
    let held: number | undefined;
    host.frame.mockImplementation(async (viewport, options) => {
      if (options?.sheet === 1 && !neighborDelay && held === undefined) {
        held = last;
        setTimeout(() => { held = undefined; }, 0);
      }
      if (options?.sheet === 1 && neighborDelay) await new Promise((resolve) => setTimeout(resolve, neighborDelay));
      return {
        ...sample, viewport, sheet: options?.sheet ?? 0,
        displayList: { ...sample.displayList, commands: options?.sheet === 1 ? [...sample.displayList.commands,
          { op: 'text' as const, text: 'second-sheet', x: 200, y: 66, fontSize: 11, color: '#000000' }]
          : sample.displayList.commands },
      };
    });
    const clock = spyOn(performance, 'now').mockImplementation(() => (last = held ?? real()));
    restorers.push(() => clock.mockRestore());
    try {
      const view = await host.mount();
      await act(async () => { await new Promise((resolve) => setTimeout(resolve, 1500)); });
      expect(host.frame.mock.calls.some(([, options]) => options?.sheet === 1)).toBe(true);
      const settled = host.frame.mock.calls.length;
      await act(async () => { await new Promise((resolve) => setTimeout(resolve, 600)); });
      expect(host.frame.mock.calls.length).toBe(settled);
      const canvas = () => view.container.querySelector('canvas')!;
      return { host, view, canvas };
    } finally { clock.mockRestore(); }
  };

  it('a sheet tab switch paints the prefetched neighbor frame before the worker replies', async () => {
    const { host, view, canvas } = await neighborPrefetched();
    const frames = host.frame.mock.calls.length;
    await act(async () => fireEvent.click(view.getByRole('tab', { name: 'Second' })));
    expect(canvas().dataset).toMatchObject({ paintedSheet: '1', provisional: 'true' });
    const command = host.sent[host.sent.length - 1];
    if (command.kind !== 'setActiveSheet') throw new Error('Expected a sheet tab command');
    expect(canvas().dataset.commandCoverage).not.toBe(String(command.seq));
    await act(async () => host.ack(command, { selection: command.payload.selection, paint: true }));
    await advance();
    expect(canvas().dataset).toMatchObject({ paintedSheet: '1', provisional: 'false' });
    expect(canvas().dataset.commandCoverage).toBe(String(command.seq));
    expect(host.frame.mock.calls.length).toBeGreaterThanOrEqual(frames);
  });

  it('a neighbor too slow to prepare is neither painted provisionally nor prepared again', async () => {
    const { host, view, canvas } = await neighborPrefetched(60);
    const neighborCalls = () => host.frame.mock.calls.filter(([, options]) => options?.sheet === 1).length;
    expect(neighborCalls()).toBe(1);
    await act(async () => host.push({ throughSeq: 0, version: 'v1', statuses: [], editState: { canUndo: false } }));
    await act(async () => { await new Promise((resolve) => setTimeout(resolve, 1000)); });
    expect(neighborCalls()).toBe(1);
    await act(async () => fireEvent.click(view.getByRole('tab', { name: 'Second' })));
    expect(canvas().dataset.provisional).not.toBe('true');
  });

  it('a proposal change drops the prefetched neighbor frame', async () => {
    const { host, view, canvas } = await neighborPrefetched();
    await act(async () => host.push({ throughSeq: 0, version: 'v1',
      statuses: [{ seq: 0, status: 'applied', committed: false, result: { remoteUpdate: true, proposals: [] } }] }));
    await act(async () => fireEvent.click(view.getByRole('tab', { name: 'Second' })));
    expect(canvas().dataset.provisional).not.toBe('true');
  });

  it('a neighbor frame prefetched before an edit is not painted after it', async () => {
    const { host, view, canvas } = await neighborPrefetched();
    await act(async () => host.push({ throughSeq: 0, version: 'v2', statuses: [] }));
    await act(async () => fireEvent.click(view.getByRole('tab', { name: 'Second' })));
    expect(canvas().dataset.provisional).not.toBe('true');
  });

  it('cross-sheet hyperlinks reveal their target even when the initial sheet view arrives later', async () => {
    const host = peerlessHarness();
    const frame = await host.frame({ x: 0, y: 0, width: 800, height: 600 }, { sheet: 0 });
    host.frame.mockResolvedValueOnce({ ...frame, displayList: { ...frame.displayList,
      hyperlinks: [{ top: 0, bottom: 0, left: 0, right: 0, location: 'Second!C3' }],
    } });
    const view = await host.mount();
    await advance();
    const scroll = view.getByTestId('xlsx-scroll');
    const nextView = deferred<xlsx.WorkbookSheetView>();
    host.sheetView.mockReturnValueOnce(nextView.promise);
    await act(async () => {
      fireEvent.mouseDown(scroll, { clientX: 12, clientY: 12, button: 0 });
      fireEvent.mouseUp(window, { clientX: 12, clientY: 12, button: 0 });
      fireEvent.click(scroll, { clientX: 12, clientY: 12 });
    });
    expect(host.cellGeometry).toHaveBeenLastCalledWith(1, 2, 2);
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C3');
    expect(scroll.scrollLeft).toBe(192);
    expect(scroll.scrollTop).toBe(48);
    await act(async () => nextView.resolve({ sheet: 1, version: 'v1', contentWidth: 4000, contentHeight: 6000,
      frozenRows: 0, frozenCols: 0, frozenWidth: 0, frozenHeight: 0, initialScrollX: 960, initialScrollY: 240,
    }));
    expect(scroll.scrollLeft).toBe(192);
    expect(scroll.scrollTop).toBe(48);
  });

  it('restores a hyperlink reveal after leaving before the destination sheet view arrives', async () => {
    const host = peerlessHarness();
    const initial = await host.sheetView(0);
    const frame = await host.frame({ x: 0, y: 0, width: 800, height: 600 }, { sheet: 0 });
    host.frame.mockResolvedValueOnce({ ...frame, displayList: { ...frame.displayList,
      hyperlinks: [{ top: 0, bottom: 0, left: 0, right: 0, location: 'Second!B30' }],
    } });
    const nextView = deferred<xlsx.WorkbookSheetView>();
    host.sheetView.mockImplementation(async (sheet) => sheet === 0 ? initial : nextView.promise);
    const view = await host.mount();
    await advance();
    const scroll = view.getByTestId('xlsx-scroll');
    const tab = async (name: string) => {
      await act(async () => fireEvent.click(view.getByRole('tab', { name })));
    };
    await act(async () => {
      fireEvent.mouseDown(scroll, { clientX: 12, clientY: 12, button: 0 });
      fireEvent.mouseUp(window, { clientX: 12, clientY: 12, button: 0 });
      fireEvent.click(scroll, { clientX: 12, clientY: 12 });
    });
    expect(host.cellGeometry).toHaveBeenLastCalledWith(1, 29, 1);
    expect(host.sheetView).toHaveBeenLastCalledWith(1);
    expect(scroll.scrollLeft).toBe(96);
    expect(scroll.scrollTop).toBe(696);
    await tab('First');
    expect(view.getByRole('tab', { name: 'First' }).getAttribute('aria-selected')).toBe('true');
    await act(async () => nextView.resolve({ ...initial, sheet: 1, contentWidth: 96, contentHeight: 24 }));
    await tab('Second');
    expect(scroll.scrollLeft).toBe(96);
    expect(scroll.scrollTop).toBe(696);
  });

  for (const withSelection of [false, true]) {
    it(`sheet tabs keep selections by id after a reorder acknowledgement ${withSelection ? 'with' : 'without'} a selection`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
      fireEvent.keyDown(scroll, { key: 'ArrowRight' });
      scroll.scrollLeft = 288; scroll.scrollTop = 120;
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
      await act(async () => {
        for (const key of ['ArrowRight', 'ArrowRight', 'ArrowDown', 'ArrowDown']) fireEvent.keyDown(scroll, { key });
      });
      const selection: xlsxWorker.WorkbookCommandSelection = { sheetId: 'sheet:1', range: { kind: 'a1', a1: 'C3' } };
      await act(async () => host.ack(host.sent[host.sent.length - 1], { selection }));
      scroll.scrollLeft = 192; scroll.scrollTop = 72;
      const undoing = host.commands().execute('undo', null);
      await act(async () => {});
      const undo = host.sent[host.sent.length - 1];
      expect(undo.kind).toBe('undo');
      await act(async () => host.push({ throughSeq: undo.seq, version: 'v2',
        statuses: [{ seq: undo.seq, status: 'applied', committed: true }],
        editState: { activeSheet: 0, sheets: [
          { id: 'sheet:1', index: 0, name: 'Second' }, { id: 'sheet:0', index: 1, name: 'First' },
        ] }, ...(withSelection ? { selection } : {}),
      }));
      await undoing;
      expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
      expect(name.value).toBe('C3');
      expect(scroll.scrollLeft).toBe(192);
      expect(scroll.scrollTop).toBe(72);
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'First' })); });
      expect(name.value).toBe('B1');
      expect(scroll.scrollLeft).toBe(288);
      expect(scroll.scrollTop).toBe(120);
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
      expect(name.value).toBe('C3');
      expect(scroll.scrollLeft).toBe(192);
      expect(scroll.scrollTop).toBe(72);
    });
  }

  it('sheet tabs retain selections restored by command acknowledgements', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    const undoing = host.commands().execute('undo', null);
    await act(async () => {});
    await act(async () => host.ack(host.sent[1], { selection: {
      sheetId: 'sheet:1', range: { kind: 'a1', a1: 'B4:D5' }, activeCell: { row: 3, col: 1 },
    } }));
    await undoing;
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'First' })); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B4');
    expect(host.sent[host.sent.length - 1]).toMatchObject({ payload: { selection: {
      sheetId: 'sheet:1', activeCell: { row: 3, col: 1 }, range: {
        kind: 'rowCol', start: { row: 3, col: 1 }, end: { row: 4, col: 3 },
      },
    } } });
  });

  it('opens with the session selection when it is known', async () => {
    const host = peerlessHarness();
    host.push({ throughSeq: 0, version: 'v1', statuses: [], selection: {
      sheetId: 'sheet:0', range: { kind: 'a1', a1: 'C3' },
    } });
    const view = await host.mount();
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C3');
  });

  it('clears remembered sheet selections and scroll positions when the workbook is replaced', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    const scroll = view.getByTestId('xlsx-scroll');
    scroll.scrollLeft = 288; scroll.scrollTop = 120;
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown' }); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A2');
    await act(async () => {});
    scroll.scrollLeft = 192; scroll.scrollTop = 72;
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'First' })); });
    await act(async () => host.replace(view));
    await opened();
    await waitFor(() => expect(host.ready).toHaveBeenCalledTimes(2));
    await act(async () => fireEvent.click(view.getByRole('tab', { name: 'First' })));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    expect(scroll.scrollLeft).toBe(0);
    expect(scroll.scrollTop).toBe(0);
    await act(async () => fireEvent.click(view.getByRole('tab', { name: 'Second' })));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    expect(scroll.scrollLeft).toBe(0);
    expect(scroll.scrollTop).toBe(0);
  });

  it('rapid tab changes send both active-sheet intents before acknowledgement and Save', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'First' })); });
    expect(host.sent.map((command) => command.kind)).toEqual(['setActiveSheet', 'setActiveSheet']);
    expect(host.sent[1]).toMatchObject({ payload: { args: [0] } });
    await act(async () => { host.ack(host.sent[0]); host.ack(host.sent[1]); });
    expect(await host.commands().execute('save', null)).toMatchObject({ ok: true });
    expect(host.session.save).toHaveBeenCalledTimes(1);
    expect(view.getByRole('tab', { name: 'First' }).getAttribute('aria-selected')).toBe('true');
  });

  function forbidClipboardReads() {
    const read = mock(() => { throw new Error('Unexpected clipboard read'); });
    replaceClipboard('readText', read);
    replaceClipboard('read', read);
    return read;
  }

  it('takes text from the paste event and only checks raw HTML for a marker', async () => {
    const host = peerlessHarness();
    const read = forbidClipboardReads();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const html = '<script data-raw>bad()</script><img data-raw src=x onerror="bad()"><style data-raw>body{display:none}</style>';
    const paste = spyOn(CellClipboard.prototype, 'paste');
    const parse = spyOn(DOMParser.prototype, 'parseFromString');
    const innerHTML = Object.getOwnPropertyDescriptor(Element.prototype, 'innerHTML')!;
    const set = mock(() => {});
    const bubble = mock(() => {});
    document.body.addEventListener('paste', bubble);
    Object.defineProperty(Element.prototype, 'innerHTML', { ...innerHTML, set });
    try {
      pasteCells(fireEvent, scroll, 'outside', html);
      await act(async () => {});
      expect(read).not.toHaveBeenCalled();
      expect(bubble).not.toHaveBeenCalled();
      expect(paste.mock.calls[0][3]).toBe(html);
      expect(parse).not.toHaveBeenCalled();
      expect(set).not.toHaveBeenCalled();
      expect(document.querySelector('[data-raw]')).toBeNull();
      expect(host.sent[0]).toMatchObject({ kind: 'editCells', payload: { args: [0, [{ input: 'outside' }]] } });
    } finally {
      Object.defineProperty(Element.prototype, 'innerHTML', innerHTML);
      document.body.removeEventListener('paste', bubble);
      parse.mockRestore();
      paste.mockRestore();
    }
  });

  it('matches the paste key by position on non-Latin layouts', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    expect(fireEvent.keyDown(scroll, { ...mod, key: 'м', code: 'KeyV' })).toBe(true);
    expect(fireEvent.paste(scroll, { clipboardData: { types: ['text/plain'], getData: () => 'текст' } })).toBe(false);
    await act(async () => {});
    expect(host.sent[0]).toMatchObject({ payload: { args: [0, [{ input: 'текст' }]] } });
  });

  for (const [language, i18n] of [['English', en], ['German', de]] as const) {
    it(`shows only the ${language} clipboard notice when paste values only is denied`, async () => {
      const expected = i18n.commands?.reasons?.clipboardDenied;
      if (!expected) throw new Error(`Missing ${language} clipboard denial message`);
      const host = peerlessHarness();
      const readText = mock(async () => { throw new DOMException('Paste denied', 'NotAllowedError'); });
      replaceClipboard('readText', readText);
      const view = await host.mount(undefined, false, { i18n });
      const scroll = view.getByTestId('xlsx-scroll');
      act(() => scroll.focus());
      await act(async () => fireEvent.keyDown(scroll, { ...pasteKey, shiftKey: true }));
      expect(readText).toHaveBeenCalledTimes(1);
      expect(view.getByTestId('xlsx-input-refusal').textContent).toBe(expected);
    });
  }

  for (const route of ['plain', 'moved plain', 'moved paste', 'alt', 'Mac Ctrl+V', 'menu'] as const) {
    it(`keeps asynchronous clipboard access for ${route}`, async () => {
      if (route === 'Mac Ctrl+V') {
        const platform = Object.getOwnPropertyDescriptor(navigator, 'platform');
        Object.defineProperty(navigator, 'platform', { configurable: true, value: 'MacIntel' });
        restorers.push(() => { if (platform) Object.defineProperty(navigator, 'platform', platform); else Reflect.deleteProperty(navigator, 'platform'); });
      }
      const host = peerlessHarness();
      const readText = mock(async () => 'async');
      const read = mock(async () => []);
      replaceClipboard('readText', readText);
      replaceClipboard('read', read);
      const shortcuts = route === 'moved paste' ? { paste: 'Mod+Alt+J' } : route === 'moved plain' ? { pastePlainText: 'Mod+V' } : undefined;
      const view = await host.mount(undefined, false, { shortcuts });
      const scroll = view.getByTestId('xlsx-scroll');
      act(() => scroll.focus());
      if (route === 'menu') {
        fireEvent.keyDown(scroll, { key: 'ContextMenu' });
        fireEvent.click(view.getByRole('menuitem', { name: 'Paste' }));
      } else {
        const key = route === 'Mac Ctrl+V' ? { key: 'v', ctrlKey: true }
          : route === 'moved paste' ? { ...mod, key: 'j', altKey: true }
          : { ...pasteKey, shiftKey: route === 'plain', altKey: route === 'alt' };
        expect(fireEvent.keyDown(scroll, key)).toBe(false);
      }
      expect(readText).toHaveBeenCalledTimes(1);
      expect(read).toHaveBeenCalledTimes(route.includes('plain') ? 0 : 1);
      await act(async () => {});
      expect(host.sent[0]).toMatchObject({ kind: 'editCells', payload: { args: [0, [{ input: 'async' }]] } });
    });
  }

  function pasteArea(row: number, col: number, bottom = row): xlsx.XlsxRangeTarget {
    return { sheetId: 'sheet:0', range: { kind: 'rowCol', start: { row, col }, end: { row: bottom, col } } };
  }

  function expectCopyCommand(
    commands: PeerlessWorkerCommand[], source: xlsx.XlsxRangeTarget, target: xlsx.XlsxRangeTarget, inputs: string[][],
    expectVersion = 'v1',
  ) {
    expect(commands).toHaveLength(1);
    const [command] = commands;
    if (command.kind !== 'applyEdits') throw new Error('Expected a range paste');
    expect(command.payload.fallbackInputs).toEqual(inputs);
    expect(command.payload.args).toEqual([{ expectVersion, steps: [{ op: 'copyRange', source, target }] }]);
  }

  for (const cut of [false, true]) {
    it(`sends ${cut ? 'editCells for a marked cut' : 'copyRange for a marked copy'} with the original inputs`, async () => {
      const host = peerlessHarness(false, true);
      const clipboard = promisedClipboard();
      host.cells.set('0:0:0', '=B1');
      const view = await mountPeerlessClipboard(host);
      const scroll = view.getByTestId('xlsx-scroll');
      for (const index of [0, 1]) {
        fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true });
        await act(async () => host.ack(await host.commandAt(index)));
      }
      host.cellInputs.mockResolvedValueOnce({ sheet: 0, version: 'v1', cells: [
        [{ a1: 'A1', input: '=B1', isFormula: true }],
        [{ a1: 'A2', input: '-5', isFormula: false }],
        [{ a1: 'A3', input: "'-5", isFormula: false }],
      ] });
      fireEvent.keyDown(scroll, { ...mod, key: cut ? 'x' : 'c' });
      await act(async () => { await clipboard.writes[0]; });
      expect(clipboard.copied).toEqual(["=B1\r\n'-5\r\n'-5"]);
      if (cut) await act(async () => host.ack(host.sent[2]));
      expect(host.cells.get('0:0:0')).toBe(cut ? '' : '=B1');
      fireEvent.keyDown(scroll, { key: 'ArrowRight' });
      await act(async () => host.ack(await host.commandAt(cut ? 3 : 2)));
      await act(async () => pasteWritten(scroll, clipboard));
      if (!cut) {
        expectCopyCommand(host.sent.slice(3), pasteArea(0, 0, 2), pasteArea(0, 1, 2), [['=B1'], ['-5'], ["'-5"]]);
        return;
      }
      expect(host.sent).toHaveLength(5);
      const command = host.sent[4];
      if (command.kind !== 'editCells') throw new Error('Expected pasted cells');
      expect(command.payload.args).toEqual([0, [
        { row: 0, col: 1, input: '=B1' }, { row: 1, col: 1, input: '-5' }, { row: 2, col: 1, input: "'-5" },
      ]]);
    });
  }

  it('copies what a cell held before a Delete that follows at once', async () => {
    const host = peerlessHarness(false, true);
    const clipboard = promisedClipboard();
    host.cells.set('0:0:0', 'kept');
    const scroll = (await mountPeerlessClipboard(host)).getByTestId('xlsx-scroll');
    const sheets = await host.session.call.sheets();
    const listed = deferred<typeof sheets>();
    Object.assign(host.session.call, { sheets: () => listed.promise });
    fireEvent.keyDown(scroll, { ...mod, key: 'c' });
    fireEvent.keyDown(scroll, { key: 'Delete' });
    await act(async () => host.ack(await host.commandAt(0)));
    expect(host.cells.get('0:0:0') ?? '').toBe('');
    await act(async () => { listed.resolve(sheets); await clipboard.writes[0]; });
    expect(clipboard.copied).toEqual(['kept']);
  });

  it('pastes the inputs when the sheets of a copy cannot be listed', async () => {
    const host = peerlessHarness(false, true);
    const clipboard = promisedClipboard();
    host.cells.set('0:0:0', 'kept');
    const scroll = (await mountPeerlessClipboard(host)).getByTestId('xlsx-scroll');
    Object.assign(host.session.call, { sheets: async () => { throw new Error('not listed'); } });
    fireEvent.keyDown(scroll, { ...mod, key: 'c' });
    await act(async () => { await clipboard.writes[0]; });
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    await act(async () => host.ack(await host.commandAt(0)));
    await act(async () => pasteWritten(scroll, clipboard));
    const command = host.sent[1];
    if (command.kind !== 'editCells') throw new Error('Expected pasted cells');
    expect(command.payload.args).toEqual([0, [{ row: 0, col: 1, input: 'kept' }]]);
  });

  it('keeps both numbers when a second cut starts while the first paste waits for its clear', async () => {
    const host = peerlessHarness(false, true);
    const clipboard = promisedClipboard();
    host.cells.set('0:0:0', '-5');
    host.cells.set('0:0:1', '-7');
    const scroll = (await mountPeerlessClipboard(host)).getByTestId('xlsx-scroll');
    const cut = () => fireEvent.keyDown(scroll, { ...mod, key: 'x' });
    const ack = (index: number) => act(async () => host.ack(await host.commandAt(index)));
    cut();
    await act(async () => { await clipboard.writes[0]; });
    await act(async () => pasteWritten(scroll, clipboard));
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    cut();
    expect(clipboard.write).toHaveBeenCalledTimes(2);
    expect(host.sent.map(({ kind }) => kind)).toEqual(['applyOps']);
    for (const index of [0, 1, 2]) await ack(index);
    await act(async () => { await clipboard.writes[1]; });
    expect(clipboard.copied).toEqual(["'-5", "'-7"]);
    await ack(3);
    await act(async () => pasteWritten(scroll, clipboard, 1));
    await ack(4);
    expect([host.cells.get('0:0:0'), host.cells.get('0:0:1')]).toEqual(['-5', '-7']);
  });

  it('pastes a cleared negative number again on another sheet without filling a larger selection', async () => {
    const host = peerlessHarness();
    const clipboard = promisedClipboard();
    host.cells.set('0:0:0', '-5');
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { ...mod, key: 'x' });
    await act(async () => { await clipboard.writes[0]; });
    await act(async () => host.ack(await host.commandAt(0)));
    for (const sheet of [0, 1]) {
      if (sheet === 1) {
        await act(async () => fireEvent.click(view.getByRole('tab', { name: 'Second' })));
        const change = host.sent[host.sent.length - 1];
        if (change.kind !== 'setActiveSheet') throw new Error('Expected a sheet switch');
        await act(async () => host.ack(change, { selection: change.payload.selection }));
      }
      const index = host.sent.length;
      fireEvent.keyDown(scroll, { key: 'ArrowRight', shiftKey: true });
      await act(async () => host.ack(await host.commandAt(index)));
      await act(async () => pasteWritten(scroll, clipboard));
      const command = host.sent[index + 1];
      if (command.kind !== 'editCells') throw new Error('Expected pasted cells');
      expect(command.payload.args).toEqual([sheet, [{ row: 0, col: 0, input: '-5' }]]);
      await act(async () => host.ack(command));
    }
  });

  async function pasteTwoRows(rewrite: boolean) {
    const host = peerlessHarness(false, true);
    const clipboard = promisedClipboard();
    let loaded = false;
    const plugins = rewrite ? [defineXlsxPlugin({
      id: 'rewrite', createState: () => null,
      onEvent(_context, event) { if (event.type === 'load') loaded = true; },
      beforeCellCommit(_context, { row, source }) {
        return source === 'paste' && row === 0 ? { action: 'replace', input: 'changed' } : { action: 'accept' };
      },
    })] : undefined;
    if (rewrite) Object.assign(host.session.call, {
      readCells: async () => ({ ok: true, version: 'v1', sheets: [{ sheetId: 'sheet:0', editable: true }] }),
      translateFormulas: async () => [{ ok: true, formula: 'B1*2' }],
    });
    const view = rewrite ? await host.mount(undefined, false, { plugins }) : await mountPeerlessClipboard(host);
    if (rewrite) await waitFor(() => expect(loaded).toBe(true));
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true });
    await act(async () => host.ack(await host.commandAt(0)));
    host.cellInputs.mockResolvedValueOnce({ sheet: 0, version: rewrite ? 'v1' : 'copy-version', cells: [
      [{ a1: 'A1', input: 'initial', isFormula: false }],
      [{ a1: 'A2', input: '=A1*2', isFormula: true }],
    ] });
    fireEvent.keyDown(scroll, { ...mod, key: 'c' });
    await act(async () => { await clipboard.writes[0]; });
    expect(clipboard.copied[0]).toBe('initial\r\n=A1*2');
    const html = await (await clipboard.itemsWritten[0].data['text/html']).text();
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    await act(async () => host.ack(await host.commandAt(1)));
    await act(async () => pasteCells(fireEvent, scroll, 'initial\n=A1*2', html));
    return host.sent.slice(2);
  }

  it('sends copyRange with both original inputs when a marked two-row paste event uses LF', async () => {
    expectCopyCommand(await pasteTwoRows(false), pasteArea(0, 0, 1), pasteArea(0, 1, 1), [['initial'], ['=A1*2']], 'copy-version');
  });

  it('keeps copyFrom on the untouched formula when a plugin rewrites the other pasted cell', async () => {
    const commands = await pasteTwoRows(true);
    expect(commands).toHaveLength(1);
    const [command] = commands;
    if (command.kind !== 'editCells') throw new Error('Expected rewritten cells');
    expect(command.payload.args).toEqual([0, [
      { row: 0, col: 1, input: 'changed' },
      { row: 1, col: 1, input: '=A1*2', copyFrom: { row: 1, col: 0 } },
    ]]);
  });

  it('queues consecutive pastes before immediate typing and Enter', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    pasteCells(fireEvent, scroll, 'first');
    pasteCells(fireEvent, scroll, 'second');
    fireEvent.keyDown(scroll, { key: 'x' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => {});
    expect(host.sent[0]).toMatchObject({ kind: 'editCells', payload: { args: [0, [{ input: 'first' }]] } });
    await act(async () => host.ack(host.sent[0]));
    expect(host.sent[1]).toMatchObject({ kind: 'editCells', payload: { args: [0, [{ input: 'second' }]] } });
    expect(host.sent[2]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'x'] } });
  });

  it('leaves no input pending without a paste event and disarms on the next key', async () => {
    const host = peerlessHarness();
    const read = forbidClipboardReads();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    expect(fireEvent.keyDown(scroll, pasteKey)).toBe(true);
    await advance();
    expect(read).not.toHaveBeenCalled();
    expect(host.sent).toEqual([]);
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    expect(host.sent[0].kind).toBe('select');
    expect(fireEvent.paste(scroll)).toBe(true);
  });

  it('pastes once after both keys are released', async () => {
    const host = peerlessHarness(false, true);
    const scroll = (await host.mount()).getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, pasteKey);
    fireEvent.keyUp(scroll, pasteKey);
    fireEvent.keyUp(scroll, { key: isMacPlatform() ? 'Meta' : 'Control' });
    const data = { clipboardData: { types: ['text/plain'], getData: () => 'late' } };
    expect(fireEvent.paste(document.body, data)).toBe(false);
    expect(fireEvent.paste(document.body, data)).toBe(true);
    await act(async () => {});
    await act(async () => host.ack(host.sent[0]));
    expect(host.sent).toHaveLength(1);
    expect(host.cells.get('0:0:0')).toBe('late');
  });

  for (const target of ['another cell', 'a column header', 'a toolbar button']) {
    it(`leaves a paste alone after pressing ${target}`, async () => {
      const host = peerlessHarness(true);
      const view = await host.mount(undefined, false, { showSheetHeaders: true });
      const scroll = view.getByTestId('xlsx-scroll');
      const element = target === 'another cell' ? scroll : target === 'a column header'
        ? view.getByTestId('xlsx-column-headers').querySelector('[data-col="1"]')!
        : view.container.querySelector('button[aria-label="Bold"]')!;
      act(() => scroll.focus());
      expect(fireEvent.keyDown(scroll, pasteKey)).toBe(true);
      const press = { clientX: 120, clientY: 12, button: 0 };
      fireEvent.pointerDown(element, { ...press, pointerId: 1 });
      fireEvent.mouseDown(element, press);
      expect(document.activeElement).toBe(view.getByTestId('xlsx-keyboard-field'));
      const getData = mock(() => 'late');
      expect(fireEvent.paste(scroll, { clipboardData: { types: ['text/plain'], getData } })).toBe(true);
      await act(async () => {});
      expect(getData).not.toHaveBeenCalled();
      expect(host.sent).toMatchObject(target === 'a toolbar button' ? [] :
        [{ kind: 'select', payload: { selection: { activeCell: { row: 0, col: 1 } } } }]);
    });
  }

  it('leaves a paste alone after workbook replacement', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, pasteKey);
    await act(async () => host.replace(view));
    await opened();
    await waitFor(() => expect(host.ready).toHaveBeenCalledTimes(2));
    act(() => view.getByTestId('xlsx-scroll').focus());
    expect(fireEvent.paste(document.body, { clipboardData: { types: ['text/plain'], getData: () => 'late' } })).toBe(true);
    await act(async () => {});
    expect(host.sent).toEqual([]);
  });

  it('cancels the read-only key without taking a paste event', async () => {
    const host = peerlessHarness();
    const read = forbidClipboardReads();
    const view = await host.mount(undefined, true);
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    expect(fireEvent.keyDown(scroll, pasteKey)).toBe(false);
    expect(fireEvent.paste(scroll)).toBe(true);
    expect(read).not.toHaveBeenCalled();
    expect(host.sent).toEqual([]);
  });

  for (const field of ['xlsx-formula-input', 'xlsx-name-box', 'xlsx-cell-editor', 'host']) {
    it(`leaves paste in ${field} to the browser`, async () => {
      const host = peerlessHarness();
      const read = forbidClipboardReads();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      act(() => scroll.focus());
      fireEvent.keyDown(scroll, pasteKey);
      if (field === 'xlsx-cell-editor') fireEvent.keyDown(scroll, { key: 'x' });
      const input = field === 'host' ? render(<input />).container.querySelector('input')! : view.getByTestId(field);
      act(() => input.focus());
      expect(fireEvent.keyDown(input, pasteKey)).toBe(true);
      expect(fireEvent.paste(input, { clipboardData: { types: ['text/plain'], getData: () => 'field' } })).toBe(true);
      await act(async () => {});
      expect(read).not.toHaveBeenCalled();
      expect(host.sent).toEqual([]);
      expect(host.cells.get('0:0:0')).toBe('initial');
    });
  }

  it('leaves a later paste alone when the host cancels the keydown', async () => {
    const host = peerlessHarness();
    const scroll = (await host.mount()).getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    const cancel = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && event.key === 'v') event.preventDefault();
    };
    document.addEventListener('keydown', cancel);
    restorers.push(() => document.removeEventListener('keydown', cancel));
    const seen = mock(() => {});
    scroll.addEventListener('paste', seen);
    expect(fireEvent.keyDown(scroll, pasteKey)).toBe(false);
    const getData = mock(() => 'unrelated');
    expect(fireEvent.paste(scroll, { clipboardData: { types: ['text/plain'], getData } })).toBe(true);
    await act(async () => {});
    expect(seen).toHaveBeenCalledTimes(1);
    expect(getData).not.toHaveBeenCalled();
    expect(host.sent).toEqual([]);
  });

  it('disarms without reading or stopping a paste the host cancelled', async () => {
    const host = peerlessHarness();
    const cancel = (event: ClipboardEvent) => event.preventDefault();
    document.defaultView!.addEventListener('paste', cancel, { capture: true, once: true });
    restorers.push(() => document.defaultView!.removeEventListener('paste', cancel, true));
    const scroll = (await host.mount()).getByTestId('xlsx-scroll');
    const seen = mock(() => {});
    scroll.addEventListener('paste', seen);
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, pasteKey);
    const getData = mock(() => 'cancelled');
    expect(fireEvent.paste(scroll, { clipboardData: { types: ['text/plain'], getData } })).toBe(false);
    expect(fireEvent.paste(scroll)).toBe(true);
    await act(async () => {});
    expect(seen).toHaveBeenCalledTimes(2);
    expect(getData).not.toHaveBeenCalled();
    expect(host.sent).toEqual([]);
  });

  it('leaves every paste target alone when the paste shortcut is disabled', async () => {
    const host = peerlessHarness();
    const read = forbidClipboardReads();
    const view = await host.mount(undefined, false, { shortcuts: { paste: null } });
    const scroll = view.getByTestId('xlsx-scroll');
    const getData = mock(() => 'disabled');
    act(() => scroll.focus());
    for (const target of [scroll, document.body, view.getByTestId('xlsx-formula-input')]) {
      expect(fireEvent.keyDown(scroll, pasteKey)).toBe(true);
      expect(fireEvent.paste(target, { clipboardData: { types: ['text/plain'], getData } })).toBe(true);
    }
    await act(async () => {});
    expect(getData).not.toHaveBeenCalled();
    expect(read).not.toHaveBeenCalled();
    expect(host.sent).toEqual([]);
  });

  it('isolates grid paste from host and textarea listeners', async () => {
    const host = peerlessHarness(false, true);
    const scroll = (await host.mount()).getByTestId('xlsx-scroll');
    const input = render(<textarea defaultValue="selected" />).container.querySelector('textarea')!;
    const seen: string[] = [];
    const listen = (target: EventTarget, name: string, capture = false) => {
      const record = (event: Event) => { seen.push(`${name}:${event.defaultPrevented}`); };
      target.addEventListener('paste', record, capture);
      restorers.push(() => target.removeEventListener('paste', record, capture));
    };
    listen(scroll.ownerDocument.defaultView!, 'window', true);
    listen(document, 'document', true);
    listen(input, 'textarea');
    const paste = () => fireEvent.paste(input, { clipboardData: { types: ['text/plain'], getData: () => 'outside' } });
    for (const armed of [false, true]) {
      if (armed) {
        act(() => scroll.focus());
        fireEvent.keyDown(scroll, pasteKey);
      }
      act(() => input.focus());
      expect(paste()).toBe(true);
      expect(seen.splice(0)).toEqual(['window:false', 'document:false', 'textarea:false']);
    }
    await act(async () => {});
    expect(host.sent).toEqual([]);
    input.select();
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, pasteKey);
    expect(paste()).toBe(false);
    expect(seen).toEqual([]);
    await act(async () => {});
    expect(host.sent).toHaveLength(1);
    await act(async () => host.ack(host.sent[0]));
    expect(host.cells.get('0:0:0')).toBe('outside');
  });

  it('pastes into the selected cell with the fill handle focused', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { fillHandle: true });
    pasteCells(fireEvent, view.getByTestId('xlsx-fill-handle'), 'filled');
    await act(async () => {});
    expect(host.sent[0]).toMatchObject({ kind: 'editCells', payload: { args: [0, [{ row: 0, col: 0, input: 'filled' }]] } });
  });

  it('only pastes into the focused editor', async () => {
    const first = peerlessHarness();
    const a = (await first.mount()).getByTestId('xlsx-scroll');
    const second = peerlessHarness();
    const b = within((await second.mount()).container).getByTestId('xlsx-scroll');
    act(() => a.focus());
    fireEvent.keyDown(a, pasteKey);
    pasteCells(fireEvent, b, 'second');
    await act(async () => {});
    expect(first.sent).toEqual([]);
    expect(second.sent).toHaveLength(1);
    expect(second.sent[0]).toMatchObject({ kind: 'editCells', payload: { args: [0, [{ input: 'second' }]] } });
    act(() => a.focus());
    expect(fireEvent.paste(a)).toBe(true);
  });

  it('releases the paste listener on unmount between key and event', async () => {
    const host = peerlessHarness();
    const add = spyOn(document.defaultView!, 'addEventListener');
    restorers.push(() => add.mockRestore());
    const view = await host.mount();
    const listener = add.mock.calls.find(([type, , capture]) => type === 'paste' && capture === true)?.[1];
    expect(listener).toBeDefined();
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, pasteKey);
    const remove = spyOn(document.defaultView!, 'removeEventListener');
    restorers.push(() => remove.mockRestore());
    view.unmount();
    expect(remove).toHaveBeenCalledWith('paste', listener, true);
    expect(fireEvent.paste(document.body)).toBe(true);
    expect(host.sent).toEqual([]);
  });

  it('paste refreshes used sheet dimensions without shrinking keyboard limits after acknowledgement', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    host.sheetView.mockResolvedValueOnce({ sheet: 0, version: 'v2', contentWidth: 8000, contentHeight: 24000,
      frozenRows: 0, frozenCols: 0, frozenWidth: 0, frozenHeight: 0, initialScrollX: 0, initialScrollY: 0 });
    pasteCells(fireEvent, scroll, Array.from({ length: 1000 }, () => 'value').join('\n'));
    await act(async () => {});
    await act(async () => host.ack(host.sent[0], { paint: true }));
    expect(host.sheetView).toHaveBeenLastCalledWith(0);
    expect((scroll.firstElementChild as HTMLElement).style.height).toBe('24000px');
    expect((scroll.firstElementChild as HTMLElement).style.width).toBe('8000px');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
    expect(host.selectionData).toHaveBeenLastCalledWith(0, 0, 0, 'down');
    expect(host.sent[1]).toMatchObject({ kind: 'select', payload: { selection: {
      activeCell: { row: 1_048_575, col: 0 },
    } } });
  });

  it('a late geometry read cannot overwrite a newer content acknowledgement', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const first = deferred<xlsx.WorkbookSheetView>();
    const second = deferred<xlsx.WorkbookSheetView>();
    host.sheetView.mockReturnValueOnce(first.promise).mockReturnValueOnce(second.promise);
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => host.ack(host.sent[0], { paint: true }));
    fireEvent.keyDown(scroll, { key: 'b' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => host.ack(host.sent[1], { paint: true }));
    const geometry = { sheet: 0, version: 'v2', contentWidth: 8000, contentHeight: 48000,
      frozenRows: 0, frozenCols: 0, frozenWidth: 0, frozenHeight: 0, initialScrollX: 0, initialScrollY: 0 };
    await act(async () => second.resolve(geometry));
    await act(async () => first.resolve({ ...geometry, version: 'v1', contentHeight: 24000 }));
    expect((scroll.firstElementChild as HTMLElement).style.height).toBe('48000px');
  });

  it('paste echoes the visible tail after an offscreen prefix through editor input', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    scroll.scrollTop = 999 * 24;
    fireEvent.scroll(scroll);
    await advance();
    pasteCells(fireEvent, scroll, Array.from({ length: 1000 }, (_, row) => `pasted ${row + 1}`).join('\n'));
    await act(async () => {});
    expect(host.sent[0]).toMatchObject({ kind: 'editCells' });
    expect(painted[painted.length - 1].commands.some((cmd) => cmd.op === 'text' && cmd.text === 'pasted 1000')).toBe(true);
  });

  it('large TSV paste submits through the editor without overflowing the argument stack', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    pasteCells(fireEvent, view.getByTestId('xlsx-scroll'), Array.from({ length: 100_000 }, () => 'x').join('\n'));
    await act(async () => {});
    const command = host.sent[0];
    expect(command).toMatchObject({ kind: 'editCells', payload: { selection: {
      activeCell: { row: 0, col: 0 },
    } } });
    if (command.kind !== 'editCells') throw new Error('Expected pasted cells');
    expect(command.payload.args[1]).toHaveLength(100_000);
    expect(command.payload.args[1][99_999]).toEqual({ row: 99_999, col: 0, input: 'x' });
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
  });

  it('refuses TSV paste above the cell limit without changing the source', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    pasteCells(fireEvent, view.getByTestId('xlsx-scroll'), Array.from({ length: 100_001 }, () => 'x').join('\n'));
    await act(async () => {});
    expect(view.getByTestId('xlsx-input-refusal').textContent).toContain('100000-cell limit');
    expect(host.sent).toEqual([]);
    expect([...host.cells]).toEqual([['0:0:0', 'initial']]);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('refuses rebased paste of an array snapshot before submitting a mutation', async () => {
    const host = peerlessHarness();
    const clipboard = promisedClipboard();
    const view = await mountPeerlessClipboard(host);
    const cell = { a1: 'A1', input: '=SEQUENCE(2)', isFormula: true, isArrayFormula: true };
    host.cellInputs.mockResolvedValueOnce({ sheet: 0, version: 'v1', cells: [[cell]] });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => fireEvent.keyDown(scroll, { key: 'c', ctrlKey: true }));
    await act(async () => { await clipboard.writes[0]; });
    await act(async () => pasteWritten(scroll, clipboard));
    expect(host.sent).toEqual([]);
    expect(view.getByTestId('xlsx-input-refusal').textContent).toMatch(/array or spill/i);
    expect(host.cells.get('0:0:0')).toBe('initial');
  });

  it('pastes a whole-sheet copy as the used range it copied', async () => {
    const host = peerlessHarness();
    const clipboard = promisedClipboard();
    const view = await mountPeerlessClipboard(host);
    host.selectionData.mockResolvedValue({ edge: null, region: null, usedRange: { top: 0, left: 0, bottom: 0, right: 0 } });
    const scroll = view.getByTestId('xlsx-scroll');
    let acked = 0;
    const acknowledge = () => act(async () => { for (const command of host.sent.slice(acked)) host.ack(command); acked = host.sent.length; });
    await act(async () => fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }));
    await acknowledge();
    await act(async () => fireEvent.keyDown(scroll, { key: 'c', ctrlKey: true }));
    await act(async () => { await clipboard.writes[0]; });
    expect(host.cellInputs).toHaveBeenLastCalledWith(0, 'A1:A1');
    await act(async () => fireEvent.keyDown(scroll, { key: 'ArrowDown' }));
    await acknowledge();
    await act(async () => pasteWritten(scroll, clipboard));
    await act(async () => {});
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expectCopyCommand(host.sent.slice(acked), pasteArea(0, 0), pasteArea(1, 0), [['initial']]);
  });

  it('read-only host proposals use ordered worker commands and leave other writes disabled', async () => {
    const host = peerlessHarness();
    const available = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(true);
    restorers.push(() => available.mockRestore());
    let api!: XlsxAsyncEditorApi;
    const view = await host.mount(undefined, true, { allowHostProposals: true,
      onReady(ready) { api = ready; host.ready(ready); } });
    expect(await host.commandAt(0)).toMatchObject({ kind: 'setReadOnly',
      payload: { readOnly: true, allowHostProposals: true } });
    await act(async () => host.ack(host.sent[0]));
    const proposal = { id: 'host-review', agentId: 'Host agent', note: 'Review this cell',
      cells: [{ sheet: 0, row: 0, col: 0, a1: 'A1', oldText: 'initial', newText: '7' }] };
    const proposed = api.proposeChanges!({ agentId: 'Host agent', note: proposal.note,
      edits: [{ sheet: 0, row: 0, col: 0, input: '7' }] });
    expect(await host.commandAt(1)).toMatchObject({ kind: 'propose' });
    await act(async () => host.ack(host.sent[1], { result: proposal }));
    await expect(proposed).resolves.toEqual({ ok: true, proposal });
    expect(await host.commandAt(2)).toMatchObject({ kind: 'applyOps',
      payload: { toolbar: { id: 'refreshProposals' } } });
    await act(async () => host.ack(host.sent[2], { result: { proposals: [proposal] } }));
    await act(async () => { await host.commands().execute('proposalsPanel', { open: true }); });
    await host.commandAt(3);
    await act(async () => host.ack(host.sent[3], { result: { proposals: [proposal] } }));
    expect(view.getByText('Review this cell')).toBeDefined();
    expect(await host.commands().execute('bold', null)).toMatchObject({ ok: false, failure: { code: 'read-only' } });
    const accepted = host.commands().execute('proposalAccept', { proposalId: proposal.id });
    expect(await host.commandAt(4)).toMatchObject({ kind: 'acceptProposal', payload: { args: [proposal.id, {}] } });
    await act(async () => host.ack(host.sent[4], { result: { applied: true }, paint: true }));
    await expect(accepted).resolves.toMatchObject({ ok: true });
    await host.commandAt(5);
    await act(async () => host.ack(host.sent[5], { result: { proposals: [] } }));
    expect(view.queryByText('Review this cell')).toBeNull();
    expect(host.session.editState.readOnly).toBe(true);
  });

  it('read-only proposal panel loads proposals through a worker read command', async () => {
    const host = peerlessHarness();
    const available = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(true);
    restorers.push(() => available.mockRestore());
    const view = await host.mount(undefined, true);
    const opening = host.commands().execute('proposalsPanel', { open: true });
    await act(async () => {});
    expect(await opening).toMatchObject({ ok: true });
    expect(host.sent[0]).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'refreshProposals' } } });
    await act(async () => host.ack(host.sent[0], { result: { proposals: [
      { id: 'review', agentId: 'Reviewer', note: 'Pending review', cells: [] },
    ] } }));
    expect(view.getByText('Pending review')).toBeDefined();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
  });

  it('mouse-confirmed cell composition permits Tab after acknowledgement and paint', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor');
    await waitFor(() => expect((input as HTMLInputElement).value).toBe('initial'));
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '確定' } });
    fireEvent.compositionEnd(input);
    await act(async () => {});
    await act(async () => host.ack(host.sent[0], { paint: true }));
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'select']);
  });

  for (const [id, testId, reason] of [
    ['searchMenus', 'xlsx-search-menus', 'unsupported-command'],
    ['exportPng', 'xlsx-export-png', 'png-unavailable'],
  ] as const) {
    it(`${id} is ${reason === 'unsupported-command' ? 'hidden' : 'disabled'} and sends no worker command`, async () => {
      const host = peerlessHarness(true);
      const view = await host.mount();
      if (reason === 'unsupported-command') expect(view.queryByTestId(testId)).toBeNull();
      else {
        const button = view.getByTestId(testId) as HTMLButtonElement;
        expect(button.disabled).toBe(true);
        fireEvent.click(button);
      }
      expect(host.commands().getState(id)).toMatchObject({ enabled: false, disabledReason: { code: reason } });
      expect(await host.commands().execute(id, null)).toMatchObject({ ok: false, failure: { code: reason } });
      expect(host.sent).toEqual([]);
    });
  }

  it('puts Save and Export PNG in a File group after history, not in the formula row', async () => {
    const host = peerlessHarness(false, false, true);
    const view = await host.mount();
    const file = view.getByTestId('xlsx-save').closest('[role="group"]')!;
    expect(file.getAttribute('aria-label')).toBe('File');
    expect(file.contains(view.getByTestId('xlsx-export-png'))).toBe(true);
    const toolbar = view.getByTestId('xlsx-toolbar');
    const groups = [...toolbar.querySelectorAll('[role="group"]')].map((group) => group.getAttribute('aria-label'));
    expect(groups.indexOf('File')).toBe(groups.indexOf('History') + 1);
    expect(groups).not.toContain('Search');
    expect(file.contains(view.getByTestId('xlsx-name-box'))).toBe(false);
  });

  for (const action of ['Enter', 'Tab', 'paste', 'delete', 'clear'] as const) {
    it(`${action} paints through command reply`, async () => {
      const host = peerlessHarness(false, action === 'paste');
      const view = await host.mount();
      const frames = host.frame.mock.calls.length;
      if (action === 'Enter' || action === 'Tab') {
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
        fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new value' } });
        fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: action });
        expect(host.sent).toHaveLength(1);
        expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'new value'] } });
        expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe(action === 'Enter' ? 'A2' : 'B1');
        expect(painted[painted.length - 1]?.commands.some((cmd) => cmd.op === 'text' && cmd.text === 'new value')).toBe(true);
        expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
      } else if (action === 'paste') {
        pasteCells(fireEvent, view.getByTestId('xlsx-scroll'), 'one\ttwo');
        await act(async () => {});
        expect(host.sent[0]).toMatchObject({ kind: 'editCells' });
        expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
      } else {
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: action === 'delete' ? 'Delete' : 'Backspace' });
        await act(async () => {});
        expect(host.sent[0]).toMatchObject({ kind: 'applyOps', payload: { toolbar: {
          id: 'clear', target: { sheetId: 'sheet:0', range: { kind: 'rowCol' } },
        } } });
      }
      const command = host.sent[0];
      await act(async () => host.ack(command, { paint: true }));
      if (action === 'paste') {
        expect(host.cells.get('0:0:0')).toBe('one');
        expect(host.cells.get('0:0:1')).toBe('two');
        expect(painted[painted.length - 1].commands.flatMap((cmd) => cmd.op === 'text' ? [cmd.text] : [])).toEqual(['one', 'two']);
      }
      expect(host.session.markPresented).toHaveBeenLastCalledWith({ ...host.session.commandIdentity, coversThroughSeq: command.seq });
      expect(host.frame.mock.calls.length).toBe(frames);
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });
  }

  it('restores refused original target', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'r' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    const newer = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await act(async () => host.ack(host.sent[0], { status: 'refused' }));
    expect(newer.value).toBe('n');
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A2');
    fireEvent.keyDown(newer, { key: 'Escape' });
    fireEvent.click(view.getByTestId('xlsx-refused-draft'));
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('r');
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    expect(painted[painted.length - 1]?.commands.some((cmd) => cmd.op === 'text' && cmd.text === 'r')).toBe(false);
  });

  it('stale proposal refusal preserves independent navigation and typed text', async () => {
    const host = peerlessHarness();
    const available = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(true);
    restorers.push(() => available.mockRestore());
    const view = await host.mount();
    await host.commands().execute('proposalsPanel', { open: true });
    const refresh = await host.commandAt(0);
    await act(async () => host.ack(refresh, {
      result: { proposals: [{ id: 'p1', agentId: 'agent', note: null, cells: [] }] },
    }));
    const accepting = host.commands().execute('proposalAccept', { proposalId: 'p1' });
    await act(async () => {});
    const proposal = host.sent[1];
    expect(proposal.kind).toBe('acceptProposal');
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowRight' }); });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
    await act(async () => fireEvent.keyDown(scroll, { key: 't' }));
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'kept text' } });
    await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' }));
    const selected = host.sent[2];
    const edited = host.sent[3];
    expect(selected).toMatchObject({ kind: 'select' });
    expect(selected.afterSeq).toBeUndefined();
    expect(edited).toMatchObject({ kind: 'editCell', afterSeq: selected.seq,
      payload: { args: [0, 0, 1, 'kept text'] } });
    await act(async () => host.push({ throughSeq: proposal.seq, version: 'v1', statuses: [{
      seq: proposal.seq, status: 'refused', committed: false, reason: 'stale-proposal', result: { cells: ['A1'] },
    }] }));
    expect(await accepting).toMatchObject({ ok: false, failure: { code: 'proposal-stale' } });
    await act(async () => {
      host.ack(selected, { selection: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B1' } } });
      host.ack(edited, { paint: true, selection: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B2' } } });
    });
    expect(host.cells.get('0:0:1')).toBe('kept text');
    expect(painted[painted.length - 1].commands.some((command) => command.op === 'text' && command.text === 'kept text')).toBe(true);
    expect(view.queryByTestId('xlsx-refused-draft')).toBeNull();
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B2');
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('earlier Enter acknowledgement preserves unsent clipboard-blocked navigation', async () => {
    const host = peerlessHarness();
    const capture = deferred<string>();
    replaceClipboard('readText', mock(() => capture.promise));
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    const first = host.sent[0];
    fireEvent.keyDown(scroll, plainPasteKey);
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    expect(host.sent).toHaveLength(1);
    await act(async () => host.ack(first, { selection: {
      sheetId: 'sheet:0', range: { kind: 'rowCol', start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
    } }));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B2');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'b' }); });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => capture.resolve('paste'));
    expect(host.sent.find((command) => command.kind === 'editCell' && command.seq !== first.seq))
      .toMatchObject({ payload: { args: [0, 1, 1, 'b'] } });
  });

  for (const kind of ['rowCol', 'a1'] as const) {
    it(`Undo restores ${kind} selection and presents its frame before Print`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      fireEvent.keyDown(scroll, { key: 'ArrowRight' });
      await act(async () => host.ack(host.sent[0], { paint: true, selection: {
        sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B1' },
      } }));
      fireEvent.keyDown(scroll, { key: 'ArrowLeft' });
      await act(async () => host.ack(host.sent[1], { paint: true, selection: {
        sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' },
      } }));
      fireEvent.keyDown(scroll, { key: 'n' });
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      await act(async () => host.ack(host.sent[2], { paint: true, selection: {
        sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A2' },
      } }));
      const undoing = host.commands().execute('undo', null);
      await act(async () => {});
      const undo = host.sent[3];
      await act(async () => host.ack(undo, { paint: true, selection: {
        sheetId: 'sheet:0', range: kind === 'a1' ? { kind, a1: 'A1' } :
          { kind, start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
      } }));
      await undoing;
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
      const print = mock(() => {});
      replacePrint(print);
      await host.commands().execute('print', null);
      expect(print).toHaveBeenCalledTimes(1);
      expect(host.session.presentedThroughSeq).toBe(undo.seq);
      fireEvent.keyDown(scroll, { key: 'r' });
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      expect(host.sent[4]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'r'] } });
    });
  }

  it('acknowledgement preserves a reverse selection rectangle and active cell', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowDown' });
    fireEvent.keyDown(scroll, { key: 'ArrowDown' });
    fireEvent.keyDown(scroll, { key: 'ArrowUp', shiftKey: true });
    fireEvent.keyDown(scroll, { key: 'ArrowUp', shiftKey: true });
    const selection = { sheetId: 'sheet:0', activeCell: { row: 2, col: 0 }, range: {
      kind: 'rowCol' as const, start: { row: 0, col: 0 }, end: { row: 2, col: 0 },
    } };
    await act(async () => host.ack(host.sent[3], { paint: true, selection }));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A3');
    expect(view.getByTestId('xlsx-selection').style.height).toBe('72px');
    fireEvent.keyDown(scroll, { key: 'Delete' });
    await act(async () => {});
    expect(host.sent[4]).toMatchObject({ payload: { toolbar: { target: selection } } });
  });

  it('Escape discards the restored refusal before independent navigation formatting and Save', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'r' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => host.ack(host.sent[0], { status: 'refused' }));
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('r');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    const formatting = host.commands().execute('bold', null);
    await act(async () => {});
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'select', 'applyOps']);
    await act(async () => { host.ack(host.sent[1]); host.ack(host.sent[2]); });
    expect(await formatting).toMatchObject({ ok: true });
    expect(await host.commands().execute('save', null)).toMatchObject({ ok: true });
    expect(host.session.save).toHaveBeenCalledTimes(1);
  });

  it('keyboard reveals an offscreen destination before opening and committing its native input', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const frame = host.frame.getMockImplementation()!;
    host.frame.mockImplementation(async (viewport, options) => {
      const next = await frame(viewport, options);
      const start = Math.floor(viewport.y / 24);
      const offset = start * 24 - viewport.y;
      const count = Math.ceil((viewport.height - offset) / 24);
      next.displayList.grid = { ...next.displayList.grid!, startRow: start,
        rowIndices: Array.from({ length: count }, (_, index) => start + index),
        rowOffsets: Array.from({ length: count + 1 }, (_, index) => offset + index * 24) };
      return next;
    });
    const geometry = deferred<xlsx.WorkbookCellGeometry>();
    host.cellGeometry.mockReturnValueOnce(geometry.promise);
    host.selectionData.mockResolvedValueOnce({ edge: { row: 250, col: 0 } });
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
    const selected = host.sent[0];
    await act(async () => host.ack(selected, { paint: true, selection: {
      sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A251' },
    } }));
    fireEvent.keyDown(scroll, { key: 'z' });
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    await act(async () => geometry.resolve({ sheet: 0, version: 'v1',
      rect: { x: 0, y: 6000, w: 96, h: 24 }, scrollPosition: { x: 0, y: 6000 } }));
    await advance();
    expect(scroll.scrollTop).toBe(6024 - 600 + 2);
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('z');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(host.sent[1]).toMatchObject({ kind: 'editCell', payload: { args: [0, 250, 0, 'z'] } });
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('shares scaled point queries with plugins and refuses them after replacement', async () => {
    const host = peerlessHarness();
    host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: false,
      rect: { x: 192, y: 48, w: 96, h: 48 }, clip: { x: 192, y: 48, w: 96, h: 48 } });
    const contexts: XlsxPluginContext<null>[] = [];
    const plugins = [defineXlsxPlugin({ id: 'point', createState: () => null, onEvent(context) { contexts.push(context); } })];
    const view = await host.mount(undefined, false, { plugins });
    const canvas = view.container.querySelector('canvas')!;
    canvas.getBoundingClientRect = () => new DOMRect(40, 60, 800, 600);
    const geometry = () => contexts.reduce<XlsxPluginGeometry | null>((found, context) => context.geometry ?? found, null);
    await waitFor(() => expect(geometry()?.getPositionAtPoint?.(40 + 144, 60 + 36)).toEqual({ sheet: 0, sheetId: 'sheet:0',
      row: 1, col: 1, version: geometry()!.layout.version, layoutId: geometry()!.layout.id }));
    const retained = geometry()!;
    expect(retained.getPositionAtPoint!(40 + 240, 60 + 72)).toBeNull();
    expect(retained.getPositionAtPoint!(39, 96)).toBeNull();
    expect(retained.getPositionAtPoint!(40 + 100, 60 + 600)).toBeNull();
    expect(retained.getPositionAtPoint!(Number.POSITIVE_INFINITY, 96)).toBeNull();
    const api = host.ready.mock.calls[0]![0];
    canvas.getBoundingClientRect = () => new DOMRect(40, 60, 400, 300);
    expect(retained.getPositionAtPoint!(112, 78)).toMatchObject({ sheet: 0, row: 1, col: 1 });
    expect(await api.readPositionAtPoint(112, 78)).toEqual({ sheet: 0, row: 1, col: 1 });
    expect(await api.readPositionAtPoint(160, 96)).toBeNull();
    expect(await api.readPositionAtPoint(39, 78)).toBeNull();
    host.open.mockResolvedValueOnce({ ...host.session, commandIdentity: { session: 'replacement', incarnation: 'worker' } });
    await act(async () => host.replace(view, new Uint8Array([4]), { plugins }));
    expect(retained.getPositionAtPoint!(40 + 144, 60 + 36)).toBeNull();
    await opened();
    await waitFor(() => expect(host.ready).toHaveBeenCalledTimes(2));
    expect(retained.getPositionAtPoint!(40 + 144, 60 + 36)).toBeNull();
    await expect(api.readPositionAtPoint(112, 78)).rejects.toMatchObject({ code: 'document-replaced' });
  });

  it('replacement cancels retained chart nudges even with the same chart id', async () => {
    const host = peerlessHarness();
    host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: false,
      rect: { x: 200, y: 100, w: 100, h: 100 }, clip: { x: 200, y: 100, w: 100, h: 100 } });
    const view = await host.mount();
    const original = globalThis.setTimeout;
    let callback: (() => void) | undefined;
    const timer = spyOn(globalThis, 'setTimeout').mockImplementation(((handler: () => void, delay?: number) => {
      if (delay === 250) { callback = handler; return original(() => {}, 0); }
      return original(handler, delay);
    }) as typeof setTimeout);
    restorers.push(() => timer.mockRestore());
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 220, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 220, clientY: 120, button: 0 });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    expect(callback).toBeDefined();
    timer.mockRestore();
    host.open.mockResolvedValueOnce({ ...host.session, commandIdentity: { session: 'replacement', incarnation: 'worker' } });
    await act(async () => host.replace(view));
    await opened();
    await waitFor(() => expect(host.ready).toHaveBeenCalledTimes(2));
    await act(async () => callback!());
    expect(host.sent.filter((command) => command.kind === 'moveChart')).toEqual([]);
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
  });

  it('refuses save during an active chart resize as it does during a chart drag', async () => {
    const host = peerlessHarness();
    host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: true,
      rect: { x: 192, y: 96, w: 192, h: 96 }, clip: { x: 192, y: 96, w: 192, h: 96 } });
    const view = await host.mount();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
    fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
    await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
    const southEast = view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!;
    fireEvent.pointerDown(southEast, { pointerId: 1, clientX: 384, clientY: 192, button: 0 });
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 404, clientY: 202 });
    expect(await host.commands().execute('save', null))
      .toMatchObject({ ok: false, failure: { code: 'gesture-active' } });
    expect(host.session.save).not.toHaveBeenCalled();
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 404, clientY: 202, button: 0 });
    await act(async () => {});
    expect(host.sent.filter((command) => command.kind === 'resizeChart')).toHaveLength(1);
  });

  it('Escape cancels pending offscreen keyboard input before its frame arrives', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const geometry = deferred<xlsx.WorkbookCellGeometry>();
    host.cellGeometry.mockReturnValueOnce(geometry.promise);
    host.selectionData.mockResolvedValueOnce({ edge: { row: 250, col: 0 } });
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
    fireEvent.keyDown(scroll, { key: 'z' });
    fireEvent.keyDown(scroll, { key: 'Escape' });
    await act(async () => {
      host.ack(host.sent[0]);
      geometry.resolve({ sheet: 0, version: 'v1', rect: { x: 0, y: 6000, w: 96, h: 24 },
        scrollPosition: { x: 0, y: 6000 } });
    });
    await advance();
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(host.sent.map((command) => command.kind)).toEqual(['select']);
  });

  it('Enter commits offscreen keyboard input while its geometry is pending', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const geometry = deferred<xlsx.WorkbookCellGeometry>();
    host.cellGeometry.mockReturnValueOnce(geometry.promise);
    host.selectionData.mockResolvedValueOnce({ edge: { row: 250, col: 0 } });
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true }); });
    fireEvent.keyDown(scroll, { key: 'z' });
    fireEvent.keyDown(scroll, { key: 'Enter' });
    expect(host.sent[1]).toMatchObject({ kind: 'editCell', payload: { args: [0, 250, 0, 'z'] } });
    await act(async () => {
      host.ack(host.sent[0]); host.ack(host.sent[1]);
      geometry.resolve({ sheet: 0, version: 'v1', rect: { x: 0, y: 6000, w: 96, h: 24 },
        scrollPosition: { x: 0, y: 6000 } });
    });
    await advance();
    expect(host.cells.get('0:250:0')).toBe('z');
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('Undo requests current coverage when its restored sheet invalidates the attached frame', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => host.ack(host.sent[0], { paint: true }));
    const undoing = host.commands().execute('undo', null);
    await act(async () => {});
    const undo = host.sent[1];
    await act(async () => host.ack(undo, { paint: true, selection: {
      sheetId: 'sheet:1', range: { kind: 'a1', a1: 'A1' },
    } }));
    await undoing;
    const print = mock(() => {});
    replacePrint(print);
    const printing = host.commands().execute('print', null);
    expect(print).not.toHaveBeenCalled();
    await advance();
    await printing;
    expect(host.frame.mock.calls[host.frame.mock.calls.length - 1][1]?.sheet).toBe(1);
    expect(host.session.presentedThroughSeq).toBe(undo.seq);
    expect(print).toHaveBeenCalledTimes(1);
  });

  it('refusal cancels predicted dependents and restores the first target', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'b' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    expect(host.sent).toHaveLength(2);
    expect(host.sent[1].afterSeq).toBe(host.sent[0].seq);
    await act(async () => host.push({ throughSeq: 2, version: 'v1', statuses: [
      { seq: 1, status: 'refused', reason: 'invalid-step', affectedSeqs: [2] },
      { seq: 2, status: 'cancelled', reason: 'dependency-refused' },
    ] }));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('a');
    expect(painted[painted.length - 1]?.commands.some((cmd) => cmd.op === 'text' && (cmd.text === 'a' || cmd.text === 'b'))).toBe(false);
  });

  for (const outcome of ['success', 'refusal'] as const) {
    it(`cut waits for clipboard write ${outcome}`, async () => {
      const host = peerlessHarness();
      const clipboard = promisedClipboard();
      const writing = deferred<void>();
      clipboard.write.mockImplementation((items) => {
        clipboard.payloads.push(items[0].data['text/plain']);
        return writing.promise;
      });
      const view = await host.mount();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
      await act(async () => {});
      expect(host.sent).toEqual([]);
      expect(await clipboard.payloads[0].then((blob) => blob.text())).toBe('initial');
      await act(async () => {
        if (outcome === 'success') writing.resolve();
        else writing.reject(new Error('Clipboard denied'));
      });
      if (outcome === 'success') expect(host.sent[0]).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'clear' } } });
      else {
        expect(host.sent).toEqual([]);
        expect(host.cells.get('0:0:0')).toBe('initial');
        expect(view.getByTestId('xlsx-input-refusal').textContent).toBe(`${en.commands.reasons.inputFailed}: Clipboard denied`);
      }
    });
  }

  for (const outcome of ['success', 'refusal'] as const) {
    it(`cut without ClipboardItem preserves its target after writeText ${outcome}`, async () => {
      const host = peerlessHarness();
      const clipboard = textClipboard();
      const view = await mountPeerlessClipboard(host);
      const scroll = view.getByTestId('xlsx-scroll');
      const reading = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
      host.cellInputs.mockReturnValueOnce(reading.promise);
      fireEvent.keyDown(scroll, { key: 'x', ctrlKey: true });
      await act(async () => {});
      expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
      expect(clipboard.writeText).not.toHaveBeenCalled();
      expect(host.sent).toEqual([]);
      await act(async () => reading.resolve({ sheet: 0, version: 'v1', cells: [
        [{ a1: 'A1', input: 'original\tvalue', isFormula: false }],
      ] }));
      expect(clipboard.writeText).toHaveBeenCalledTimes(1);
      expect(clipboard.writeText).toHaveBeenCalledWith('"original\tvalue"');
      expect(clipboard.write).not.toHaveBeenCalled();
      await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowRight' }); });
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
      await act(async () => fireEvent.keyDown(scroll, { key: 'n' }));
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      await act(async () => {});
      expect(host.sent).toEqual([]);
      await act(async () => {
        if (outcome === 'success') clipboard.writing.resolve();
        else clipboard.writing.reject(new DOMException('Clipboard denied', 'NotAllowedError'));
      });
      const clears = host.sent.filter((command) => command.kind === 'applyOps');
      const edit = host.sent.find((command) => command.kind === 'editCell')!;
      if (outcome === 'success') {
        expect(clears).toHaveLength(1);
        const target = { sheetId: 'sheet:0', range: {
          kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 0 },
        } };
        expect(clears[0]).toMatchObject({ payload: { toolbar: { id: 'clear', target }, selection: target } });
        expect(host.sent[0]).toBe(clears[0]);
        expect(host.sent.map((command) => command.kind)).toEqual(['applyOps', 'select', 'editCell', 'select']);
        const select = host.sent.find((command) => command.kind === 'select')!;
        expect(select.seq).toBeGreaterThan(clears[0].seq);
        expect(edit.seq).toBeGreaterThan(select.seq);
      } else {
        expect(clears).toEqual([]);
        expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'select']);
        expect(host.cells.get('0:0:0')).toBe('initial');
        expect(view.getByTestId('xlsx-input-refusal').textContent).toBe(en.commands.reasons.clipboardDenied);
        expect(view.queryByTestId('xlsx-error')).toBeNull();
      }
      expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select', payload: { selection: { activeCell: { row: 1, col: 1 } } } });
      expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 1, 'n'] } });
      await act(async () => { for (const command of host.sent.slice()) host.ack(command); });
      expect(host.cells.get('0:0:1')).toBe('n');
      await act(async () => fireEvent.keyDown(scroll, { key: 'r' }));
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      await act(async () => {});
      const next = host.sent.filter((command) => command.kind === 'editCell').slice(-1)[0]!;
      expect(next).toMatchObject({ kind: 'editCell', payload: { args: [0, 1, 1, 'r'] } });
      await act(async () => host.ack(next));
      expect(host.cells.get('0:1:1')).toBe('r');
      expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
      expect(host.sent.filter((command) => command.kind === 'applyOps')).toHaveLength(outcome === 'success' ? 1 : 0);
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });
  }

  it('cut behind a pending paste leaves newer input after the clear', async () => {
    const host = peerlessHarness(false, true);
    const clipboard = textClipboard();
    const pasting = deferred<string>();
    replaceClipboard('readText', mock(() => pasting.promise));
    const view = await mountPeerlessClipboard(host);
    const scroll = view.getByTestId('xlsx-scroll');
    const formula = view.getByTestId('xlsx-formula-input');
    fireEvent.keyDown(scroll, plainPasteKey);
    fireEvent.change(formula, { target: { value: 'before' } });
    fireEvent.keyDown(scroll, { key: 'x', ctrlKey: true });
    fireEvent.change(formula, { target: { value: 'after' } });
    expect(host.sent).toEqual([]);
    expect(clipboardReads(host)).toEqual([]);
    await act(async () => pasting.resolve('pasted'));
    expect(host.sent.map((command) => command.kind)).toEqual(['editCells', 'editCell']);
    expect(clipboard.writeText).not.toHaveBeenCalled();
    await act(async () => host.ack(host.sent[0]));
    expect(host.sent[1]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'before'] } });
    await act(async () => host.ack(host.sent[1]));
    expect(host.sent.map((command) => command.kind)).toEqual(['editCells', 'editCell']);
    expect(clipboard.writeText).toHaveBeenCalledWith('before');
    expect((formula as HTMLInputElement).value).toBe('after');
    fireEvent.keyDown(formula, { key: 'Enter' });
    expect(host.sent).toHaveLength(2);
    await act(async () => clipboard.writing.resolve());
    expect(host.sent.map((command) => command.kind)).toEqual(['editCells', 'editCell', 'applyOps', 'editCell', 'select']);
    expect(host.sent[4]).toMatchObject({ kind: 'select', payload: { selection: { activeCell: { row: 1, col: 0 } } } });
    const target = { sheetId: 'sheet:0', range: {
      kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 0 },
    } };
    expect(host.sent[2]).toMatchObject({ payload: { toolbar: { id: 'clear', target }, selection: target } });
    expect(host.sent[3]).toMatchObject({ payload: { args: [0, 0, 0, 'after'] } });
    expect(host.sent[3].seq).toBeGreaterThan(host.sent[2].seq);
    await act(async () => host.ack(host.sent[2]));
    expect(host.cells.get('0:0:0')).toBe('');
    await act(async () => host.ack(host.sent[3]));
    expect(host.cells.get('0:0:0')).toBe('after');
    expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
    expect(clipboard.writeText).toHaveBeenCalledTimes(1);
    expect(clipboard.write).not.toHaveBeenCalled();
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  for (const mode of ['ClipboardItem', 'writeText'] as const) {
    for (const outcome of ['success', 'refusal'] as const) {
      it(`${mode} copy releases later edits and preserves captured inputs on ${outcome}`, async () => {
        const host = peerlessHarness();
        const completion = deferred<void>();
        const clipboard = mode === 'ClipboardItem' ? promisedClipboard(completion.promise) : textClipboard();
        const writing = 'writing' in clipboard ? clipboard.writing : completion;
        const view = await mountPeerlessClipboard(host);
        const scroll = view.getByTestId('xlsx-scroll');
        const reading = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
        host.cells.set('0:0:0', 'line\nbreak');
        let captured!: Awaited<ReturnType<typeof host.cellInputs>>;
        host.cellInputs.mockImplementationOnce((sheet, a1) => {
          captured = { sheet, version: 'v1', cells: [[{ a1, input: host.cells.get('0:0:0')!, isFormula: false }]] };
          return reading.promise;
        });
        await act(async () => fireEvent.keyDown(scroll, { key: 'c', ctrlKey: true }));
        expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
        if ('writeText' in clipboard) {
          expect(clipboard.writeText).not.toHaveBeenCalled();
          expect(clipboard.write).not.toHaveBeenCalled();
        } else {
          expect(clipboard.write).toHaveBeenCalledTimes(1);
          expect(clipboard.copied).toEqual([]);
        }
        const formula = view.getByTestId('xlsx-formula-input');
        fireEvent.change(formula, { target: { value: 'later' } });
        await act(async () => fireEvent.keyDown(formula, { key: 'Enter' }));
        expect(host.sent).toHaveLength(1);
        const edit = host.sent.find((command) => command.kind === 'editCell')!;
        expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'later'] } });
        expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).not.toBe('A1');
        await act(async () => host.ack(edit));
        expect(host.cells.get('0:0:0')).toBe('later');
        if ('writeText' in clipboard) expect(clipboard.writeText).not.toHaveBeenCalled();
        else expect(clipboard.copied).toEqual([]);
        await act(async () => reading.resolve(captured));
        if ('writeText' in clipboard) {
          expect(clipboard.writeText).toHaveBeenCalledTimes(1);
          expect(clipboard.writeText).toHaveBeenCalledWith('"line\nbreak"');
          expect(clipboard.write).not.toHaveBeenCalled();
        } else expect(await clipboard.payloads[0].then((blob) => blob.text())).toBe('"line\nbreak"');
        await act(async () => {
          if (outcome === 'success') writing.resolve();
          else writing.reject(new DOMException('Clipboard denied', 'NotAllowedError'));
        });
        if ('writes' in clipboard) {
          if (outcome === 'success') await clipboard.writes[0];
          else await expect(clipboard.writes[0]).rejects.toMatchObject({ name: 'NotAllowedError' });
          expect(clipboard.copied).toEqual(['"line\nbreak"']);
        }
        if (outcome === 'refusal') expect(view.getByTestId('xlsx-input-refusal').textContent).toBe(en.commands.reasons.clipboardDenied);
        expect(view.queryByTestId('xlsx-error')).toBeNull();
        expect(host.sent).toHaveLength(1);
        fireEvent.change(formula, { target: { value: 'next' } });
        await act(async () => fireEvent.keyDown(formula, { key: 'Enter' }));
        expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'editCell']);
        const next = host.sent.find((command) => command.kind === 'editCell' && command.seq > edit.seq)!;
        expect(next).toMatchObject({ payload: { args: [0, 1, 0, 'next'] } });
        expect(next.seq).toBeGreaterThan(edit.seq);
        await act(async () => host.ack(next));
        expect(host.cells.get('0:1:0')).toBe('next');
        expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
        expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
        expect(host.hydrate).not.toHaveBeenCalled();
        expect(host.attach).not.toHaveBeenCalled();
      });
    }
  }

  it('cut refuses missing clipboard write access before reading or sealing input', async () => {
    const host = peerlessHarness();
    const clipboard = textClipboard();
    replaceClipboard('writeText', undefined);
    const view = await mountPeerlessClipboard(host);
    const formula = view.getByTestId('xlsx-formula-input');
    fireEvent.change(formula, { target: { value: 'draft' } });
    await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true }));
    expect(view.getByTestId('xlsx-input-refusal').textContent).toMatch(/clipboard write access/i);
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(clipboardReads(host)).toEqual([]);
    expect(clipboard.write).not.toHaveBeenCalled();
    expect(host.sent).toEqual([]);
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect((formula as HTMLInputElement).value).toBe('draft');
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  for (const ending of ['replacement', 'failure'] as const) {
    it(`cut without ClipboardItem never writes after ${ending} at read fulfillment`, async () => {
      const host = peerlessHarness();
      const clipboard = textClipboard();
      const fulfilled = deferred<void>();
      const create = peerlessInput.createPeerlessWorkerInputCoordinator;
      let onRead: (() => void) | undefined;
      const observed = spyOn(peerlessInput, 'createPeerlessWorkerInputCoordinator').mockImplementation((hooks) => {
        const input = create(hooks);
        const runAfterPendingInput = input.runAfterPendingInput;
        input.runAfterPendingInput = (operation, fence) => {
          const notify = onRead;
          onRead = undefined;
          const result = runAfterPendingInput(operation, fence);
          if (notify) void result.then(() => { notify(); fulfilled.resolve(); }).catch(fulfilled.reject);
          return result;
        };
        return input;
      });
      restorers.push(() => observed.mockRestore());
      const view = await mountPeerlessClipboard(host);
      const reading = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
      host.cellInputs.mockReturnValueOnce(reading.promise);
      onRead = () => {
        expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
        expect(clipboard.writeText).not.toHaveBeenCalled();
        if (ending === 'replacement') flushSync(() => view.rerender(host.asyncEditor({ file: file.slice() })));
        else host.fail(new SessionFailure('crash', 'Worker stopped'));
      };
      await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true }));
      expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
      await act(async () => {
        reading.resolve({ sheet: 0, version: 'v1', cells: [
          [{ a1: 'A1', input: 'initial', isFormula: false }],
        ] });
        await fulfilled.promise;
      });
      expect(clipboard.writeText).not.toHaveBeenCalled();
      expect(clipboard.write).not.toHaveBeenCalled();
      expect(host.sent).toEqual([]);
      expect(host.cells.get('0:0:0')).toBe('initial');
      expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });

    it(`cut without ClipboardItem never writes after ${ending} during its read`, async () => {
      const host = peerlessHarness();
      const clipboard = textClipboard();
      const view = await mountPeerlessClipboard(host);
      const reading = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
      host.cellInputs.mockReturnValueOnce(reading.promise);
      await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true }));
      expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
      expect(clipboard.writeText).not.toHaveBeenCalled();
      await act(async () => {
        if (ending === 'replacement') view.rerender(host.asyncEditor({ file: file.slice() }));
        else host.fail(new SessionFailure('crash', 'Worker stopped'));
      });
      await act(async () => reading.resolve({ sheet: 0, version: 'v1', cells: [
        [{ a1: 'A1', input: 'initial', isFormula: false }],
      ] }));
      expect(clipboard.writeText).not.toHaveBeenCalled();
      expect(clipboard.write).not.toHaveBeenCalled();
      expect(host.sent).toEqual([]);
      expect(host.cells.get('0:0:0')).toBe('initial');
      expect(clipboardReads(host)).toEqual([[0, 'A1:A1']]);
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });

    it(`cut without ClipboardItem never clears after ${ending}`, async () => {
      const host = peerlessHarness();
      const clipboard = textClipboard();
      const view = await mountPeerlessClipboard(host);
      await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true }));
      expect(clipboard.writeText).toHaveBeenCalledWith('initial');
      expect(host.sent).toEqual([]);
      await act(async () => {
        if (ending === 'replacement') view.rerender(host.asyncEditor({ file: file.slice() }));
        else host.fail(new SessionFailure('crash', 'Worker stopped'));
      });
      await act(async () => clipboard.writing.resolve());
      expect(host.sent).toEqual([]);
      expect(host.cells.get('0:0:0')).toBe('initial');
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });
  }

  it('clear sends one compact operation for the entire selected range', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }); });
    fireEvent.keyDown(scroll, { key: 'Delete' });
    await act(async () => {});
    const clear = host.sent[host.sent.length - 1]!;
    expect(clear).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'clear', target: {
      range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 16_383 } },
    } } } });
    expect(JSON.stringify(clear.payload).length).toBeLessThan(500);
  });

  it('prefill never overwrites newer draft', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const prefill = deferred<Awaited<ReturnType<typeof host.cellInputs>>>();
    const requested = host.cellInputs.mock.calls.length;
    host.cellInputs.mockReturnValueOnce(prefill.promise);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await waitFor(() => expect(host.cellInputs.mock.calls.length).toBeGreaterThan(requested));
    fireEvent.change(input, { target: { value: 'newer' } });
    await act(async () => prefill.resolve({ sheet: 0, version: 'v1', cells: [[{ a1: 'A1', input: 'stale', isFormula: false }]] }));
    expect(input.value).toBe('newer');
  });

  it('bare ack causes no editor render', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => {});
    expect(host.sent).toHaveLength(1);
    const count = host.renderCount.mock.calls.length;
    const frames = host.frame.mock.calls.length;
    await act(async () => host.push({ throughSeq: 1, version: 'v1', statuses: [{ seq: 1, status: 'noop', committed: false }],
      editState: { canUndo: true } }));
    expect(host.renderCount.mock.calls.length).toBe(count);
    expect(host.frame.mock.calls.length).toBe(frames);
  });

  for (const source of ['cell', 'formula'] as const) {
    it(`${source} IME commits once`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input') as HTMLInputElement;
      if (source === 'cell') await waitFor(() => expect(input.value).toBe('initial'));
      fireEvent.focus(input);
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: '変換' } });
      Object.defineProperty(view.getByTestId('xlsx-scroll'), 'scrollLeft', { configurable: true, value: 96, writable: true });
      fireEvent.scroll(view.getByTestId('xlsx-scroll'));
      await advance();
      expect(input.value).toBe('変換');
      expect(host.sent).toEqual([]);
      fireEvent.compositionEnd(input);
      fireEvent.change(input, { target: { value: '変換' } });
      fireEvent.keyDown(input, { key: 'Enter' });
      fireEvent.blur(input);
      await act(async () => {});
      expect(host.sent.filter((command) => command.kind === 'editCell')).toHaveLength(1);
      expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, '変換'] } });
      expect(host.sent.map((command) => command.kind)).toEqual(['editCell']);
    });
  }

  describe('a press while text is composed', () => {
    const compose = async (view: Awaited<ReturnType<ReturnType<typeof peerlessHarness>['mount']>>) => {
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
      await waitFor(() => expect(input.value).toBe('initial'));
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: 'initial変' } });
      return input;
    };
    const sentText = (host: ReturnType<typeof peerlessHarness>) =>
      host.sent.flatMap((command) => command.kind === 'editCell' ? [command.payload.args[3]] : []);

    it('selects a chart without dragging it along with the pointer', async () => {
      const host = peerlessHarness();
      host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: false,
        rect: { x: 200, y: 100, w: 100, h: 100 }, clip: { x: 200, y: 100, w: 100, h: 100 } });
      const view = await host.mount();
      await advance();
      await compose(view);
      const scroll = view.getByTestId('xlsx-scroll');
      await act(async () => { fireEvent.mouseDown(scroll, { clientX: 220, clientY: 120, button: 0 }); });
      await waitFor(() => expect(sentText(host)).toEqual(['initial変']));
      expect(view.queryByTestId('xlsx-chart-selection')).not.toBeNull();
      fireEvent.mouseMove(scroll, { clientX: 260, clientY: 160 });
      fireEvent.mouseUp(window, { clientX: 260, clientY: 160, button: 0 });
      await act(async () => {});
      expect(host.sent.filter((command) => command.kind === 'moveChart')).toEqual([]);
    });

    it('goes to the cell that was under the pointer, also when the page moves as the cell loses the keyboard', async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      await advance();
      const input = await compose(view);
      const canvas = view.container.querySelector('canvas')!;
      input.addEventListener('blur', () => { canvas.getBoundingClientRect = () => new DOMRect(0, -240, 800, 600); });
      await act(async () => {
        fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 144, clientY: 36, button: 0 });
      });
      await waitFor(() => expect(sentText(host)).toEqual(['initial変']));
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B2');
    });

    for (const where of ['a cell', 'a column header'] as const) {
      it(`does nothing on ${where} when the app shows another sheet by then`, async () => {
        const host = peerlessHarness();
        const view = await host.mount(undefined, false, { showSheetHeaders: true });
        await advance();
        const input = await compose(view);
        const [, second] = view.getAllByRole('tab');
        document.addEventListener('compositionend', () => { queueMicrotask(() => { fireEvent.click(second); }); }, { once: true });
        input.addEventListener('blur', () => { fireEvent.compositionEnd(input, { data: '変' }); }, { once: true });
        await act(async () => {
          fireEvent.mouseDown(where === 'a cell' ? view.getByTestId('xlsx-scroll') :
            view.container.querySelector('[data-testid="xlsx-column-headers"] [data-col="1"]')!, { clientX: 144, clientY: 36, button: 0 });
        });
        await waitFor(() => expect(second.getAttribute('aria-selected')).toBe('true'));
        expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
      });
    }

    it('follows a link that is clicked', async () => {
      const host = peerlessHarness();
      const frame = await host.frame({ x: 0, y: 0, width: 800, height: 600 }, { sheet: 0 });
      host.frame.mockResolvedValue({ ...frame, displayList: { ...frame.displayList,
        hyperlinks: [{ top: 1, bottom: 1, left: 1, right: 1, location: 'Second!C3' }],
      } });
      const view = await host.mount();
      await advance();
      await compose(view);
      const scroll = view.getByTestId('xlsx-scroll');
      await act(async () => { fireEvent.mouseDown(scroll, { clientX: 144, clientY: 36, button: 0 }); });
      await act(async () => {
        fireEvent.mouseUp(window, { clientX: 144, clientY: 36, button: 0 });
        fireEvent.click(scroll, { clientX: 144, clientY: 36 });
      });
      await waitFor(() => expect(sentText(host)).toEqual(['initial変']));
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C3');
    });
  });

  it('empty composition cancels', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor');
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '' } });
    fireEvent.compositionEnd(input);
    fireEvent.blur(input);
    await act(async () => {});
    expect(host.sent).toEqual([]);
  });

  it('restores the formula input after an empty composition', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('initial'));
    await advance();
    fireEvent.focus(input);
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '' } });
    expect(input.value).toBe('');
    fireEvent.compositionEnd(input);
    await act(async () => {});
    expect(host.sent).toEqual([]);
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(input.value).toBe('initial');
  });

  it('composition fences toolbar with one captured-target commit', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const input = view.getByTestId('xlsx-formula-input');
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '入力' } });
    const bold = host.commands().execute('bold', null);
    expect(host.sent).toEqual([]);
    fireEvent.compositionEnd(input);
    fireEvent.change(input, { target: { value: '入力済み' } });
    await act(async () => {});
    expect(host.sent.map((command) => command.kind)).toEqual(['editCell', 'applyOps']);
    expect(host.sent[0]).toMatchObject({ payload: { args: [0, 0, 0, '入力済み'] } });
    expect(host.sent[1].afterSeq).toBe(host.sent[0].seq);
    await act(async () => host.push({ throughSeq: 2, version: 'v1', statuses: [
      { seq: 1, status: 'applied' }, { seq: 2, status: 'applied' },
    ] }));
    await bold;
  });

  it('conversion Enter does not navigate', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor');
    await waitFor(() => expect((input as HTMLInputElement).value).toBe('initial'));
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '確定' } });
    fireEvent.keyDown(input, { key: 'Enter', isComposing: true });
    fireEvent.compositionEnd(input);
    fireEvent.keyDown(input, { key: 'Enter' });
    await act(async () => {});
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    expect(host.sent).toHaveLength(1);
  });

  it('toggles armed formatting locally before capturing a fresh token', async () => {
    const host = peerlessHarness();
    await host.mount();
    const first = host.commands().execute('paintFormat', null);
    await act(async () => {});
    const capture = host.sent[0]!;
    await act(async () => host.ack(capture, { result: { formatToken: 'format:1' } }));
    expect(await first).toMatchObject({ ok: true });
    expect(host.commands().getState('paintFormat').active).toBe(true);
    await act(async () => {
      expect(await host.commands().execute('paintFormat', null)).toMatchObject({ ok: true });
    });
    expect(host.commands().getState('paintFormat').active).toBe(false);
    expect(host.sent).toHaveLength(1);
    const second = host.commands().execute('paintFormat', null);
    await act(async () => {});
    expect(host.sent).toHaveLength(2);
    await act(async () => host.ack(host.sent[1]!, { result: { formatToken: 'format:2' } }));
    expect(await second).toMatchObject({ ok: true });
    expect(host.commands().getState('paintFormat').active).toBe(true);
  });

  for (const [armed, input] of [
    [false, 'xlsx-scroll'], [true, 'xlsx-scroll'],
    [false, 'xlsx-formula-input'], [true, 'xlsx-formula-input'],
  ] as const) {
    it(`Escape cancels ${armed ? 'armed' : 'in-flight'} formatting from ${input}`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const capturing = host.commands().execute('paintFormat', null);
      await act(async () => {});
      const capture = host.sent[0]!;
      if (armed) {
        await act(async () => host.ack(capture, { result: { formatToken: 'format:1' } }));
        expect(await capturing).toMatchObject({ ok: true });
        expect(host.commands().getState('paintFormat').active).toBe(true);
      }
      fireEvent.keyDown(view.getByTestId(input), { key: 'Escape' });
      await act(async () => {});
      if (!armed) {
        await act(async () => host.ack(capture, { result: { formatToken: 'format:1' } }));
        expect(await capturing).toMatchObject({ ok: true });
      }
      expect(host.commands().getState('paintFormat').active).toBe(false);
      expect(host.sent).toHaveLength(1);
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
      await act(async () => {});
      expect(host.sent.some((command) => command.kind === 'applyFormat')).toBe(false);
    });
  }

  it('captures and applies fresh format tokens to consecutive targets', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    for (const col of [1, 2]) {
      const capturing = host.commands().execute('paintFormat', null);
      await act(async () => {});
      const capture = host.sent[host.sent.length - 1]!;
      expect(capture).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'paintFormat' } } });
      await act(async () => host.ack(capture, { result: { formatToken: `format:${col}` } }));
      expect(await capturing).toMatchObject({ ok: true });
      expect(host.commands().getState('paintFormat').active).toBe(true);
      fireEvent.keyDown(scroll, { key: 'ArrowRight' });
      await act(async () => {});
      const selected = host.sent[host.sent.length - 2]!;
      const applied = host.sent[host.sent.length - 1]!;
      expect(selected.kind).toBe('select');
      expect(applied).toMatchObject({ kind: 'applyFormat', payload: {
        formatToken: `format:${col}`, target: { sheetId: 'sheet:0', range: {
          kind: 'rowCol', start: { row: 0, col }, end: { row: 0, col },
        } },
      } });
      expect(host.commands().getState('paintFormat').active).toBe(true);
      await act(async () => { host.ack(selected); host.ack(applied); });
      expect(host.commands().getState('paintFormat').active).toBe(false);
    }
    expect(host.sent.filter((command) => command.kind === 'applyFormat')).toHaveLength(2);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('keeps the format token armed after a refused apply', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const capturing = host.commands().execute('paintFormat', null);
    await act(async () => {});
    await act(async () => host.ack(host.sent[0]!, { result: { formatToken: 'format:1' } }));
    await capturing;
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    await act(async () => {});
    const selected = host.sent[host.sent.length - 2]!;
    const applied = host.sent[host.sent.length - 1]!;
    await act(async () => { host.ack(selected); host.ack(applied, { status: 'refused' }); });
    expect(host.commands().getState('paintFormat').active).toBe(true);
    expect(host.sent.filter((command) => command.kind === 'applyFormat')).toHaveLength(1);
  });

  it('format chart and proposal routes use no peer', async () => {
    const host = peerlessHarness();
    const available = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(true);
    restorers.push(() => available.mockRestore());
    host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: false,
      rect: { x: 200, y: 100, w: 100, h: 100 }, clip: { x: 200, y: 100, w: 100, h: 100 } });
    const view = await host.mount();
    const execute = host.commands().execute('paintFormat', null);
    await act(async () => {});
    const capture = host.sent.find((command) => command.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === 'paintFormat')!;
    await act(async () => host.ack(capture, { result: { formatToken: 'format:1' } }));
    await execute;
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    await act(async () => {});
    expect(host.sent.find((command) => command.kind === 'applyFormat')).toMatchObject({ payload: { formatToken: 'format:1' } });
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 220, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 230, clientY: 125, button: 0 });
    await act(async () => {});
    expect(host.sent.find((command) => command.kind === 'moveChart')).toMatchObject({ payload: { args: [0, 'chart', 10, 5] } });
    await act(async () => host.push({ throughSeq: host.sent[host.sent.length - 1]!.seq, version: 'v1', statuses: host.sent.map((command) => ({ seq: command.seq, status: 'applied' })) }));
    const refresh = host.commands().execute('proposalsPanel', { open: true });
    await act(async () => {});
    await refresh;
    const request = host.sent.find((command) => command.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === 'refreshProposals')!;
    await act(async () => host.ack(request, { result: { proposals: [{ id: 'p1', agentId: 'agent', note: null, cells: [] }] } }));
    const accept = host.commands().execute('proposalAccept', { proposalId: 'p1' });
    await act(async () => {});
    const proposal = host.sent.find((command) => command.kind === 'acceptProposal')!;
    expect(proposal).toBeDefined();
    await act(async () => host.ack(proposal));
    await accept;
    const reject = host.commands().execute('proposalReject', { proposalId: 'p1' });
    await act(async () => {});
    const rejected = host.sent.find((command) => command.kind === 'rejectProposal')!;
    expect(rejected).toBeDefined();
    await act(async () => host.ack(rejected));
    await reject;
    for (const id of ['undo', 'redo'] as const) {
      const history = host.commands().execute(id, null);
      await act(async () => {});
      const command = host.sent.find((command) => command.kind === id)!;
      expect(command).toBeDefined();
      await act(async () => {
        host.push({ throughSeq: command.seq, version: 'v1', statuses: [{ seq: command.seq, status: 'applied' }],
          selection: { sheetId: 'sheet:0', range: { kind: 'rowCol', start: { row: 2, col: 0 }, end: { row: 2, col: 0 } } } });
      });
      await history;
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A3');
    }
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('print waits for presentation', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const print = mock(() => {});
    replacePrint(print);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    const printing = host.commands().execute('print', null);
    await act(async () => host.ack(host.sent[0]));
    expect(print).not.toHaveBeenCalled();
    await act(async () => host.ack(host.sent[0], { paint: true }));
    await printing;
    expect(print).toHaveBeenCalledTimes(1);
  });

  it('save fences the accepted draft and uses the worker bytes', async () => {
    const host = peerlessHarness();
    const delivered = mock((_bytes: Uint8Array) => {});
    const view = await host.mount(delivered);
    fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: 'saved draft' } });
    const saving = host.commands().execute('save', null);
    await act(async () => {});
    expect(host.session.save).not.toHaveBeenCalled();
    expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'saved draft'] } });
    await act(async () => host.ack(host.sent[0]));
    await saving;
    expect(delivered).toHaveBeenCalledWith(new Uint8Array([8, 9]));
  });
});

describe('workbook worker editor', () => {
  it('keeps legacy worker moves local before hydration and reveals offscreen pages by the nearest amount', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const cellGeometry = mock(async (sheet: number, row: number, col: number): Promise<xlsx.WorkbookCellGeometry> => ({
      sheet, version: 'v1', rect: { x: col * 96, y: row * 24, w: 96, h: 24 },
      scrollPosition: { x: col * 96, y: row * 24 },
    }));
    Object.assign(host.sessionMethods, { cellGeometry });
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(ready) => { api = ready; }} />);
    await opened();
    const scroll = view.getByTestId('xlsx-scroll');
    for (const key of ['ArrowRight', 'ArrowDown', 'Tab', 'Enter']) {
      await act(async () => { fireEvent.keyDown(scroll, { key }); });
      expect(scroll.scrollLeft).toBe(0);
      expect(scroll.scrollTop).toBe(0);
    }
    expect(cellGeometry).not.toHaveBeenCalled();
    await act(async () => { await api.commands.execute('zoom', { scale: 2 }); });
    expect(scroll.scrollLeft).toBe(0);
    expect(scroll.scrollTop).toBe(0);
    expect(cellGeometry).not.toHaveBeenCalled();
    await act(async () => { fireEvent.keyDown(scroll, { key: 'PageDown' }); });
    expect(cellGeometry).toHaveBeenCalledTimes(1);
    expect(cellGeometry).toHaveBeenCalledWith(0, 14, 2);
    expect(scroll.scrollLeft).toBe(0);
    expect(scroll.scrollTop).toBe(120);
    await act(async () => hydration.resolve(host.peer));
  });

  it('opens the replace dialog from the legacy worker find and replace command', async () => {
    harness();
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(ready) => { api = ready; }} />);
    await opened();
    await advance();
    expect(view.queryByRole('dialog')).toBeNull();
    let result!: Awaited<ReturnType<XlsxWorkerEditorApi['commands']['execute']>>;
    await act(async () => { result = await api.commands.execute('findReplace', null); });
    expect(result).toMatchObject({ ok: true });
    const dialog = await waitFor(() => view.getByRole('dialog'));
    expect(dialog.textContent).toContain('Replace with');
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
  });

  for (const decision of [true, false, undefined] as const) {
    it(`coalesces host save requests returning ${String(decision)} after flushing worker input`, async () => {
      const host = harness();
      let api!: XlsxWorkerEditorApi;
      const request = deferred<boolean | void>();
      const onSaveRequest = mock(async () => {
        await api.flushPendingInput();
        return request.promise;
      });
      const saved = mock((_bytes: Uint8Array) => {});
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen
        onReady={(ready) => { api = ready; }} onSaveRequest={onSaveRequest} onSave={saved} />);
      await opened();
      await advance();
      fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: 'host draft' } });
      let first!: ReturnType<XlsxWorkerEditorApi['commands']['execute']>;
      let second!: typeof first;
      act(() => {
        first = api.commands.execute('save', null);
        fireEvent.keyDown(view.getByTestId('xlsx-formula-input'), { key: 's', ctrlKey: true });
        second = api.commands.execute('save', null);
      });
      await advance();
      expect(onSaveRequest).toHaveBeenCalledTimes(1);
      expect(host.cells.get('0:0:0')).toBe('host draft');
      expect(saved).not.toHaveBeenCalled();
      await act(async () => { request.resolve(decision); await Promise.all([first, second]); });
      expect(host.editMethods.flush).toHaveBeenCalled();
      expect(host.editMethods.save).toHaveBeenCalledTimes(decision === true ? 1 : 0);
      expect(saved).toHaveBeenCalledTimes(decision === true ? 1 : 0);
    });
  }

  it('queries painted worker cells and refuses stale APIs after replacement', async () => {
    harness();
    const apis: XlsxWorkerEditorApi[] = [];
    const onReady = (api: XlsxWorkerEditorApi) => { apis.push(api); };
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={onReady} />);
    await opened();
    await advance();
    const canvas = view.container.querySelector('canvas')!;
    canvas.getBoundingClientRect = () => new DOMRect(40, 60, 1200, 900);
    const focused = document.activeElement;
    expect(apis[0].getPositionAtPoint(40 + 144 * 1.5, 60 + 36 * 1.5)).toEqual({ sheet: 0, row: 1, col: 1 });
    expect(apis[0].getPositionAtPoint(39, 70)).toBeNull();
    expect(document.activeElement).toBe(focused);
    await act(async () => { view.rerender(<XlsxEditor legacySyncApi file={file.slice()} experimentalWorkerOpen onReady={onReady} />); });
    expect(apis[0].getPositionAtPoint(40 + 144 * 1.5, 60 + 36 * 1.5)).toBeNull();
    await expect(apis[0].flushPendingInput()).rejects.toThrow('replaced');
  });

  it('answers plugin point queries through the worker hit test and refuses them after replacement', async () => {
    harness();
    const apis: XlsxWorkerEditorApi[] = [];
    const onReady = (api: XlsxWorkerEditorApi) => { apis.push(api); };
    const contexts: XlsxPluginContext<null>[] = [];
    const plugins = [defineXlsxPlugin({ id: 'point', createState: () => null, onEvent(context) { contexts.push(context); } })];
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen plugins={plugins} onReady={onReady} />);
    await opened();
    await advance();
    const canvas = view.container.querySelector('canvas')!;
    canvas.getBoundingClientRect = () => new DOMRect(40, 60, 1200, 900);
    const geometry = () => contexts.reduce<XlsxPluginGeometry | null>((found, context) => context.geometry ?? found, null);
    const point = [40 + 144 * 1.5, 60 + 36 * 1.5] as const;
    await waitFor(() => expect(geometry()?.getPositionAtPoint?.(...point)).toEqual({ ...apis[0].getPositionAtPoint(...point)!,
      sheetId: geometry()!.layout.sheetId, version: geometry()!.layout.version, layoutId: geometry()!.layout.id }));
    const retained = geometry()!;
    expect(retained.getPositionAtPoint!(...point)).toMatchObject({ sheet: 0, row: 1, col: 1 });
    expect(retained.getPositionAtPoint!(39, 70)).toBeNull();
    expect(retained.getPositionAtPoint!(Number.NaN, 70)).toBeNull();
    await act(async () => { view.rerender(<XlsxEditor legacySyncApi file={file.slice()} experimentalWorkerOpen plugins={plugins} onReady={onReady} />); });
    expect(apis[0].getPositionAtPoint(...point)).toBeNull();
    expect(retained.getPositionAtPoint!(...point)).toBeNull();
  });

  it('clears a Ctrl+A sheet selection through its used cells', async () => {
    const host = harness(true);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }); });
    await act(async () => { fireEvent.keyDown(scroll, { key: 'Delete' }); });
    await advance();
    expect(host.peerMethods.editCells).toHaveBeenCalledWith(0, [{ row: 0, col: 0, input: '' }]);
  });

  for (const hydrated of [false, true]) for (const key of ['Delete', 'x'] as const) {
    it(`${key === 'Delete' ? 'clears' : 'cuts'} cells added by a pending paste after Ctrl+A (${hydrated ? 'hydrated' : 'before hydration'})`, async () => {
      const host = harness();
      const hydration = deferred<WorkbookHandle>();
      if (!hydrated) host.hydrate.mockReturnValue(hydration.promise);
      const paste = deferred<string>();
      replaceClipboard('readText', mock(() => paste.promise));
      if (key === 'x') promisedClipboard();
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
      await opened();
      const scroll = view.getByTestId('xlsx-scroll');
      fireEvent.keyDown(scroll, { key: 'v', ctrlKey: true });
      await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }); });
      fireEvent.keyDown(scroll, { key, ctrlKey: key === 'x' });
      await advance(3);
      expect(host.editMethods.editCells).not.toHaveBeenCalled();
      expect(host.cells.has('0:0:1')).toBe(false);
      await act(async () => { paste.resolve('first\toutside'); });
      if (!hydrated) {
        await advance(16);
        expect(host.preview.mock.calls[host.preview.mock.calls.length - 1]![2]).toMatchObject([
          { method: 'editCells', args: [0, [{ row: 0, col: 0, input: 'first' }, { row: 0, col: 1, input: 'outside' }]] },
        ]);
        expect(host.editMethods.editCells).not.toHaveBeenCalled();
        await act(async () => hydration.resolve(host.peer));
      }
      await advance(16);
      expect(host.editMethods.editCells.mock.calls).toEqual([
        [0, [{ row: 0, col: 0, input: 'first' }, { row: 0, col: 1, input: 'outside' }]],
        [0, [{ row: 0, col: 0, input: '' }, { row: 0, col: 1, input: '' }]],
      ]);
      expect(host.cells.get('0:0:0')).toBe('');
      expect(host.cells.get('0:0:1')).toBe('');
    });
  }

  it('preserves replacement input after a deferred Ctrl+A cut and an unchanged commit', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const writing = deferred<void>();
    const clipboard = promisedClipboard(writing.promise);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }); });
    fireEvent.keyDown(scroll, { key: 'x', ctrlKey: true });
    reviewEdit(view, 'replacement');
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('replacement');
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(clipboard.copied).toEqual(['initial']);
    fireEvent.keyDown(scroll, { key: 'ArrowUp' });
    fireEvent.keyDown(scroll, { key: 'F2' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    await act(async () => writing.resolve());
    await advance(16);
    expect(host.editMethods.editCells.mock.calls).toEqual([
      [0, [{ row: 0, col: 0, input: '' }]],
    ]);
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'replacement']]);
    expect(host.cells.get('0:0:0')).toBe('replacement');
  });

  it('does not dispatch an empty clear for a Ctrl+A sheet selection', async () => {
    const host = harness();
    host.cells.clear();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'a', ctrlKey: true }); });
    fireEvent.keyDown(scroll, { key: 'Delete' });
    await advance();
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(host.replay).not.toHaveBeenCalled();
  });

  it('shows visible ready commit text while the replacement frame is held without blocking input', async () => {
    const host = harness(true);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const adoption = deferred<void>();
    const frame = host.sessionMethods.frame.getMockImplementation()!;
    host.sessionMethods.frame.mockImplementation(async (...args) => {
      await adoption.promise;
      return frame(...args);
    });
    try {
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
      fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new value' } });
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      await act(async () => {});
      expect(host.peerMethods.editCell).toHaveBeenCalledWith(0, 0, 0, 'new value');
      expect(host.preview).not.toHaveBeenCalled();
      await advance();
      const preview = view.getByTestId('xlsx-commit-preview');
      expect(Number.parseFloat(preview.style.width)).toBeGreaterThan(0);
      expect(Number.parseFloat(preview.style.height)).toBeGreaterThan(0);
      expect(preview.tagName).toBe('DIV');
      expect(preview.textContent).toBe('new value');
      expect(getComputedStyle(preview).display).not.toBe('none');
      expect(getComputedStyle(preview).visibility).not.toBe('hidden');
      expect(preview.style.background).toBeTruthy();
      expect(preview.style.pointerEvents).toBe('none');
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
      expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('x');
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
      expect(view.getByTestId('xlsx-commit-preview')).toBe(preview);
      await act(async () => adoption.resolve());
      await advance();
      expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
      expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('1');
    } finally {
      await act(async () => adoption.resolve());
      await advance();
    }
  });

  it('opens retained worker editor sessions with omitted and explicit false readOnly', async () => {
    for (const props of [{ experimentalWorkerOpen: true as const }, { readOnly: false as const, experimentalWorkerOpen: true as const }]) {
      const host = harness();
      const ready = mock((_api: XlsxWorkerEditorApi) => {});
      const view = render(<XlsxEditor legacySyncApi file={file} {...props} onReady={ready} showToolbar={false} />);
      await opened();
      expect(host.open).toHaveBeenCalledWith(file, { signal: expect.any(AbortSignal), png: true, retainPeerHydration: true });
      expect(painted.length).toBeGreaterThan(0);
      expect(ready).toHaveBeenCalledTimes(1);
      expect(host.hydrate).toHaveBeenCalledTimes(1);
      expect(xlsx.openWorkbook).not.toHaveBeenCalled();
      expect(xlsx.initWasm).not.toHaveBeenCalled();
      view.unmount();
      for (const restore of restorers.splice(-3).reverse()) restore();
    }
  });

  it('keeps edited bytes, readiness and live edit permissions across readOnly toggles', async () => {
    const host = harness();
    const viewerOpen = spyOn(workbookSessionOpener, 'open').mockResolvedValue(host.session);
    restorers.push(() => viewerOpen.mockRestore());
    host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
    let api!: XlsxWorkerEditorApi;
    const ready = mock((value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => {
      if ('whenHydrated' in value) api = value;
    });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={ready} />);
    await opened();
    await advance();
    const originalApi = api;
    let editing!: ReturnType<XlsxWorkerEditorApi['editCellAsync']>;
    act(() => { editing = api.editCellAsync(0, 0, 0, 'first edit'); });
    await advance();
    expect(await editing).toMatchObject({ applied: true });
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onReady={ready} />);
    await advance();
    expect(viewerOpen).not.toHaveBeenCalled();
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.session.dispose).not.toHaveBeenCalled();
    expect(ready).toHaveBeenCalledTimes(1);
    expect(api).toBe(originalApi);
    expect(api.hydrated).toBe(true);
    expect(await api.cellAsync(0, 0, 0)).toMatchObject({ input: 'first edit' });
    expect(painted[painted.length - 1].commands).toContainEqual(expect.objectContaining({ op: 'text', text: 'worker:first edit' }));
    expect(() => api.editCell(0, 0, 0, 'blocked')).toThrow('read-only');
    expect(await api.validateEdits(reviewBatch('blocked', 'v2'))).toMatchObject({ ok: false, failure: { code: 'read-only' } });
    expect(api.commands.getState('bold')).toMatchObject({ enabled: false, disabledReason: { code: 'read-only' } });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(JSON.parse(new TextDecoder().decode((await api.saveAsync())!))).toEqual([['0:0:0', 'first edit']]);
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly={false} showToolbar={false} onReady={ready} />);
    expect(api.commands.getState('bold').enabled).toBe(true);
    act(() => { editing = api.editCellAsync(0, 0, 1, 'second edit'); });
    await advance();
    expect(await editing).toMatchObject({ applied: true });
    expect(await api.cellAsync(0, 0, 0)).toMatchObject({ input: 'first edit' });
    expect(await api.cellAsync(0, 0, 1)).toMatchObject({ input: 'second edit' });
    expect(JSON.parse(new TextDecoder().decode((await api.saveAsync())!))).toEqual([
      ['0:0:0', 'first edit'], ['0:0:1', 'second edit'],
    ]);
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'first edit'], [0, 0, 1, 'second edit']]);
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.hydrate).toHaveBeenCalledTimes(1);
    expect(ready).toHaveBeenCalledTimes(1);
    expect(api).toBe(originalApi);
  });

  it('reports no error or refusal for idle readOnly flips before hydration', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const errors = mock(() => {});
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onError={errors} />);
    await opened();
    expect(host.attached).toBeNull();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onError={errors} />);
    await advance(3);
    expect(errors).not.toHaveBeenCalled();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly={false} showToolbar={false} onError={errors} />);
    await advance(3);
    expect(errors).not.toHaveBeenCalled();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(errors).not.toHaveBeenCalled();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    expect(host.editMethods.flush).not.toHaveBeenCalled();
  });

  it('commits a cell draft awaiting hydration across a readOnly flip', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
    let api!: XlsxWorkerEditorApi;
    const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={onReady} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'pending text' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance(3);
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onReady={onReady} />);
    let saved!: Uint8Array | null;
    act(() => { void api.saveAsync().then((bytes) => { saved = bytes; }); });
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(await api.cellAsync(0, 0, 0)).toMatchObject({ input: 'pending text' });
    expect(painted.some((frame) => frame.commands.some((command) => command.op === 'text' && command.text === 'worker:pending text'))).toBe(true);
    expect(JSON.parse(new TextDecoder().decode(saved!))).toEqual([['0:0:0', 'pending text']]);
    await expect(api.editCellAsync(0, 0, 0, 'later')).rejects.toThrow('read-only');
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={onReady} />);
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('applies a granted plugin batch queued across a readOnly flip', async () => {
    const host = harness();
    host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
    let api!: XlsxWorkerEditorApi;
    const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
    let context!: XlsxPluginContext<null>;
    const plugin = defineXlsxPlugin({ id: 'review', createState: () => null, initialize(value) { context = value; } });
    const plugins = [plugin];
    const pluginGrants = { review: { document: 'write' as const, editBatches: true as const } };
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} plugins={plugins} pluginGrants={pluginGrants} onReady={onReady} />);
    await opened();
    await waitFor(() => expect(context).toBeTruthy());
    const acknowledgment = deferred<void>();
    workbookEditPeerInternals.get(host.edits)!.whenAcknowledged = () => acknowledgment.promise;
    let applied: unknown;
    await act(async () => {
      void context.run(async (current) => { applied = await current.edits!.applyEdits(reviewBatch('plugin')); });
    });
    expect(host.editMethods.applyEdits).not.toHaveBeenCalled();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} plugins={plugins} pluginGrants={pluginGrants} onReady={onReady} />);
    await act(async () => acknowledgment.resolve());
    await advance();
    expect(applied).toMatchObject({ ok: true });
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(await api.cellAsync(0, 0, 0)).toMatchObject({ input: 'plugin' });
    expect(painted.some((frame) => frame.commands.some((command) => command.op === 'text' && command.text === 'worker:plugin'))).toBe(true);
    expect(JSON.parse(new TextDecoder().decode((await api.saveAsync())!))).toEqual([['0:0:0', 'plugin']]);
    await act(async () => {
      await context.run(async (current) => {
        expect(await current.edits!.applyEdits(reviewBatch('later'))).toMatchObject({ ok: false, failure: { code: 'read-only' } });
      });
    });
    expect(host.editMethods.applyEdits).toHaveBeenCalledTimes(1);
  });

  for (const kind of ['paste', 'cut'] as const) {
    it(`applies ${kind} awaiting clipboard completion across a readOnly flip`, async () => {
      const host = harness();
      host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
      let api!: XlsxWorkerEditorApi;
      const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
      const completion = deferred<void>();
      const reading = deferred<string>();
      if (kind === 'paste') {
        const read = spyOn(navigator.clipboard, 'readText').mockReturnValue(reading.promise);
        restorers.push(() => read.mockRestore());
      } else promisedClipboard().write.mockReturnValue(completion.promise);
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={onReady} />);
      await opened();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: kind === 'paste' ? 'v' : 'x', ctrlKey: true });
      await advance(3);
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onReady={onReady} />);
      let saved!: Uint8Array | null;
      act(() => { void api.saveAsync().then((bytes) => { saved = bytes; }); });
      await act(async () => { reading.resolve('pasted'); completion.resolve(); });
      await advance();
      const input = kind === 'paste' ? 'pasted' : '';
      expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
      expect(await api.cellAsync(0, 0, 0)).toMatchObject({ input });
      expect(painted.some((frame) => frame.commands.some((command) => command.op === 'text' && command.text === `worker:${input}`))).toBe(true);
      expect(JSON.parse(new TextDecoder().decode(saved!))).toEqual([['0:0:0', input]]);
      await expect(api.editCellAsync(0, 0, 0, 'later')).rejects.toThrow('read-only');
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: kind === 'paste' ? 'v' : 'x', ctrlKey: true });
      await advance();
      expect(host.editMethods.editCells).toHaveBeenCalledTimes(1);
    });
  }

  for (const source of ['cell', 'formula'] as const) {
    it(`keeps a newer same-cell ${source} draft open when a sealed composition save resumes after unlocking`, async () => {
      const host = harness();
      host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
      const toolbar = <EditorToolbar mode="commands"><EditorToolbar.FormulaBar /></EditorToolbar>;
      let api!: XlsxWorkerEditorApi;
      const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen toolbar={toolbar} onReady={onReady} />);
      await opened();
      const testId = source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input';
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
      const input = view.getByTestId(testId) as HTMLInputElement;
      fireEvent.compositionStart(input);
      let saving!: ReturnType<XlsxWorkerEditorApi['saveAsync']>;
      act(() => { saving = api.saveAsync(); });
      input.value = 'sealed composed text';
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly toolbar={toolbar} onReady={onReady} />);
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly={false} toolbar={toolbar} onReady={onReady} />);
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
      const newerInput = view.getByTestId(testId) as HTMLInputElement;
      fireEvent.change(newerInput, { target: { value: 'new draft' } });
      await advance();
      expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
      expect(view.getByTestId(testId)).toBe(newerInput);
      expect(newerInput.value).toBe('new draft');
      expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'sealed composed text']]);
      expect(JSON.parse(new TextDecoder().decode((await saving)!))).toEqual([['0:0:0', 'sealed composed text']]);
      fireEvent.keyDown(newerInput, { key: 'Enter' });
      await advance();
      expect(host.editMethods.editCell.mock.calls).toEqual([
        [0, 0, 0, 'sealed composed text'], [0, 0, 0, 'new draft'],
      ]);
    });

    it(`keeps DOM-only ${source} composition and its pending save across an undefined-to-false readOnly rerender`, async () => {
      const host = harness();
      host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
      let api!: XlsxWorkerEditorApi;
      const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={onReady} />);
      await opened();
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input') as HTMLInputElement;
      fireEvent.compositionStart(input);
      let saved!: Uint8Array | null;
      act(() => { void api.saveAsync().then((bytes) => { saved = bytes; }); });
      input.value = 'DOM-only composition';
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly={false} onReady={onReady} />);
      await advance(3);
      expect(input.value).toBe('DOM-only composition');
      expect(saved).toBeUndefined();
      expect(host.editMethods.editCell).not.toHaveBeenCalled();
      input.value = 'final composed text';
      fireEvent.compositionEnd(input);
      await advance();
      expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
      expect(host.cells.get('0:0:0')).toBe('final composed text');
      expect(JSON.parse(new TextDecoder().decode(saved!))).toEqual([['0:0:0', 'final composed text']]);
    });

    it(`commits an open ${source} draft before locking without restoring it on another sheet`, async () => {
      const host = harness();
      host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
      const toolbar = <EditorToolbar mode="commands"><EditorToolbar.FormulaBar /></EditorToolbar>;
      let api!: XlsxWorkerEditorApi;
      const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen toolbar={toolbar} onReady={onReady} />);
      await opened();
      await advance();
      act(() => { expect(api.selectCells(0, xlsx.selectionAt({ row: 1, col: 1 }))).toBe(true); });
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
      fireEvent.change(view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input'), { target: { value: 'pending text' } });
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly toolbar={toolbar} onReady={onReady} />);
      await advance();
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('pending text');
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).readOnly).toBe(true);
      expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
      expect(await api.cellAsync(0, 1, 1)).toMatchObject({ input: 'pending text' });
      expect(JSON.parse(new TextDecoder().decode((await api.saveAsync())!))).toEqual([['0:0:0', 'initial'], ['0:1:1', 'pending text']]);
      await expect(api.editCellAsync(0, 1, 1, 'later')).rejects.toThrow('read-only');
      fireEvent.click(view.getByRole('tab', { name: 'Second' }));
      await waitFor(() => expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true'));
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen toolbar={toolbar} onReady={onReady} />);
      expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('');
    });
  }

  for (const source of ['cell', 'formula'] as const) {
    for (const newerDraft of [false, true]) {
      it(`does not restore a failed settled ${source} draft after unlocking (${newerDraft ? 'new draft' : 'no draft'})`, async () => {
        const host = harness();
        const hydration = deferred<WorkbookHandle>();
        host.hydrate.mockReturnValue(hydration.promise);
        host.editMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid formula'); });
        const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
        await opened();
        const testId = source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input';
        if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
        fireEvent.change(view.getByTestId(testId), { target: { value: '=invalid()' } });
        view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly />);
        view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly={false} />);
        if (newerDraft) {
          if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
          fireEvent.change(view.getByTestId(testId), { target: { value: 'new draft' } });
        }
        await act(async () => hydration.resolve(host.peer));
        await advance();
        expect(view.getByTestId('xlsx-input-refusal').textContent).toBe('Invalid formula');
        expect(host.cells.get('0:0:0')).toBe('initial');
        if (newerDraft || source === 'formula') {
          expect((view.getByTestId(testId) as HTMLInputElement).value).toBe(newerDraft ? 'new draft' : 'initial');
        } else expect(view.queryByTestId(testId)).toBeNull();
      });
    }
  }

  for (const route of ['cell', 'formula', 'batch'] as const) {
    it(`surfaces a rejected pending ${route} commit across a readOnly flip`, async () => {
      const host = harness();
      const hydration = deferred<WorkbookHandle>();
      host.hydrate.mockReturnValue(hydration.promise);
      host.editMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid formula'); });
      host.editMethods.applyEdits.mockReturnValueOnce({ ok: false, version: 'v1',
        failure: { code: 'stale-version', message: 'Version changed' } });
      const toolbar = <EditorToolbar mode="commands"><EditorToolbar.FormulaBar /></EditorToolbar>;
      let api!: XlsxWorkerEditorApi;
      const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen toolbar={toolbar} onReady={onReady} />);
      await opened();
      if (route === 'batch') act(() => { void api.applyEdits(reviewBatch('rejected')); });
      else {
        if (route === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
        fireEvent.change(view.getByTestId(route === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input'), { target: { value: '=invalid()' } });
      }
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly toolbar={toolbar} onReady={onReady} />);
      await act(async () => hydration.resolve(host.peer));
      await advance();
      expect(view.getByTestId('xlsx-input-refusal').textContent).toBe(route === 'batch' ? 'Version changed' : 'Invalid formula');
      expect(host.cells.get('0:0:0')).toBe('initial');
      expect(api.failure).toBeNull();
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen toolbar={toolbar} onReady={onReady} />);
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('initial');
    });
  }

  it('hides the default toolbar while readOnly and keeps supplied toolbars visible', async () => {
    harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
    await opened();
    expect(view.getByTestId('xlsx-toolbar')).toBeTruthy();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly />);
    expect(view.queryByTestId('xlsx-toolbar')).toBeNull();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
    expect(view.getByTestId('xlsx-toolbar')).toBeTruthy();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly toolbar={<div>Host toolbar</div>} />);
    expect(view.getByTestId('xlsx-toolbar').textContent).toBe('Host toolbar');
  });

  it('applies clearing cells queued behind hydration across a readOnly flip', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'Delete' });
    await advance(3);
    expect(view.getByTestId('xlsx-commit-preview')).toBeTruthy();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} />);
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(host.editMethods.editCells).toHaveBeenCalledTimes(1);
    expect(host.cells.get('0:0:0')).toBe('');
  });

  for (const pending of ['drag', 'nudge', 'queued move'] as const) {
    it(`${pending === 'queued move' ? 'applies' : 'cancels'} a chart ${pending} across a readOnly flip`, async () => {
      const host = harness();
      host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: false,
        rect: { x: 192, y: 96, w: 192, h: 96 }, clip: { x: 192, y: 96, w: 192, h: 96 } });
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
      await opened();
      const acknowledgment = deferred<void>();
      if (pending === 'queued move') workbookEditPeerInternals.get(host.edits)!.whenAcknowledged = () => acknowledgment.promise;
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { button: 0, clientX: 200, clientY: 100 });
      if (pending === 'nudge') {
        fireEvent.mouseUp(window, { button: 0, clientX: 200, clientY: 100 });
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
      } else fireEvent.mouseMove(view.getByTestId('xlsx-scroll'), { buttons: 1, clientX: 230, clientY: 120 });
      if (pending === 'queued move') {
        fireEvent.mouseUp(window, { button: 0, clientX: 230, clientY: 120 });
        await act(async () => {});
      }
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} />);
      if (pending === 'drag') fireEvent.mouseUp(window, { button: 0, clientX: 230, clientY: 120 });
      await act(async () => acknowledgment.resolve());
      await advance();
      expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
      expect(view.getByTestId('xlsx-chart-selection').style.transform).toBe('translate(0px, 0px)');
      expect(host.editMethods.moveChart).toHaveBeenCalledTimes(pending === 'queued move' ? 1 : 0);
    });
  }

  it('applies format painting queued across a readOnly flip', async () => {
    const host = harness();
    const applyFormat = mock(() => ({ applied: true, sheetInfo: host.peer.sheetInfo() }));
    Object.assign(host.peer, { captureFormat: () => ({}) });
    Object.assign(host.edits, { applyFormat });
    let api!: XlsxWorkerEditorApi;
    const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={onReady} />);
    await opened();
    await act(async () => { expect(await api.commands.execute('paintFormat', null)).toMatchObject({ ok: true }); });
    const acknowledgment = deferred<void>();
    const acknowledge = mock(() => acknowledgment.promise);
    workbookEditPeerInternals.get(host.edits)!.whenAcknowledged = acknowledge;
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    await act(async () => {});
    expect(acknowledge).toHaveBeenCalled();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onReady={onReady} />);
    await act(async () => acknowledgment.resolve());
    await advance();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(applyFormat).toHaveBeenCalledTimes(1);
  });

  for (const source of ['cell', 'formula'] as const) {
    for (const supplied of [false, true]) {
      it(`settles DOM-only ${source} composition and its pending save (${supplied ? 'supplied' : 'default'} toolbar)`, async () => {
        const host = harness();
        host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
        const toolbar = supplied ? <EditorToolbar mode="commands"><EditorToolbar.FormulaBar /></EditorToolbar> : undefined;
        let api!: XlsxWorkerEditorApi;
        const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
        const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen toolbar={toolbar} onReady={onReady} />);
        await opened();
        if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
        const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input') as HTMLInputElement;
        fireEvent.compositionStart(input);
        let saved!: Uint8Array | null;
        act(() => { void api.saveAsync().then((bytes) => { saved = bytes; }); });
        input.value = 'latest composed text';
        view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly toolbar={toolbar} onReady={onReady} />);
        await advance();
        expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
        expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
        expect(await api.cellAsync(0, 0, 0)).toMatchObject({ input: 'latest composed text' });
        expect(painted.some((frame) => frame.commands.some((command) => command.op === 'text' && command.text === 'worker:latest composed text'))).toBe(true);
        expect(JSON.parse(new TextDecoder().decode(saved!))).toEqual([['0:0:0', 'latest composed text']]);
        await expect(api.editCellAsync(0, 0, 0, 'later')).rejects.toThrow('read-only');
        view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen toolbar={toolbar} onReady={onReady} />);
        expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
        expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('latest composed text');
      });
    }
  }

  for (const route of ['cell', 'batch'] as const) {
    for (const submittedReadOnly of [false, true]) {
      it(`uses submission-time permissions for a hydration-pending API ${route} edit (${submittedReadOnly ? 'read-only' : 'editable'})`, async () => {
        const host = harness();
        host.editMethods.save.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...host.cells])).buffer);
        const hydration = deferred<WorkbookHandle>();
        host.hydrate.mockReturnValue(hydration.promise);
        let api!: XlsxWorkerEditorApi;
        const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
        const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={onReady} />);
        await opened();
        if (submittedReadOnly) view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onReady={onReady} />);
        let outcome: unknown;
        act(() => {
          void (route === 'cell' ? api.editCellAsync(0, 0, 0, 'host') : api.applyEdits(reviewBatch('plugin')))
            .then((value) => { outcome = value; }, (error) => { outcome = error; });
        });
        view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onReady={onReady} />);
        if (submittedReadOnly) view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={onReady} />);
        await act(async () => hydration.resolve(host.peer));
        await advance();
        if (submittedReadOnly) {
          expect(outcome).toMatchObject(route === 'cell' ? { message: 'The editor is read-only' } : { ok: false, failure: { code: 'read-only' } });
          expect(host.editMethods.editCell).not.toHaveBeenCalled();
          expect(host.editMethods.applyEdits).not.toHaveBeenCalled();
          expect(host.cells.get('0:0:0')).toBe('initial');
        } else {
          const input = route === 'cell' ? 'host' : 'plugin';
          expect(outcome).toMatchObject(route === 'cell' ? { applied: true } : { ok: true });
          expect(await api.cellAsync(0, 0, 0)).toMatchObject({ input });
          expect(painted.some((frame) => frame.commands.some((command) => command.op === 'text' && command.text === `worker:${input}`))).toBe(true);
          expect(JSON.parse(new TextDecoder().decode((await api.saveAsync())!))).toEqual([['0:0:0', input]]);
          await expect(api.editCellAsync(0, 0, 0, 'later')).rejects.toThrow('read-only');
        }
      });
    }

    it(`rejects a pending API ${route} caller but drains its edit on unmount after a readOnly flip`, async () => {
      const host = harness();
      const hydration = deferred<WorkbookHandle>();
      host.hydrate.mockReturnValue(hydration.promise);
      let api!: XlsxWorkerEditorApi;
      const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={onReady} />);
      await opened();
      let outcome: unknown;
      act(() => {
        void (route === 'cell' ? api.editCellAsync(0, 0, 0, 'host') : api.applyEdits(reviewBatch('host')))
          .then((value) => { outcome = value; }, (error) => { outcome = error; });
      });
      await advance(3);
      view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} onReady={onReady} />);
      view.unmount();
      await act(async () => hydration.resolve(host.peer));
      await advance();
      expect(outcome).toMatchObject({ code: 'document-replaced' });
      expect(host.editMethods.editCell).toHaveBeenCalledTimes(route === 'cell' ? 1 : 0);
      expect(host.editMethods.applyEdits).toHaveBeenCalledTimes(route === 'batch' ? 1 : 0);
      const input = route === 'cell' ? 'host' : 'plugin';
      expect(host.cells.get('0:0:0')).toBe(input);
      expect(host.log.indexOf(`edit:0:0:0:${input}`)).toBeLessThan(host.log.indexOf('dispose:facade'));
      expect(host.session.dispose).toHaveBeenCalledTimes(1);
    });
  }

  it('starts read-only files in the viewer and resets the choice on file replacement', async () => {
    const host = harness();
    const viewerOpen = spyOn(workbookSessionOpener, 'open').mockResolvedValue(host.session);
    restorers.push(() => viewerOpen.mockRestore());
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} />);
    await opened();
    await advance();
    expect(viewerOpen).toHaveBeenCalledTimes(1);
    expect(host.open).not.toHaveBeenCalled();
    expect(host.hydrate).not.toHaveBeenCalled();
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly={false} showToolbar={false} />);
    await opened();
    await advance();
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.hydrate).toHaveBeenCalledTimes(1);
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly showToolbar={false} />);
    await advance();
    expect(viewerOpen).toHaveBeenCalledTimes(1);
    const replacement = new Uint8Array([4, 5, 6]);
    view.rerender(<XlsxEditor legacySyncApi file={replacement} experimentalWorkerOpen readOnly showToolbar={false} />);
    await opened();
    await advance();
    expect(viewerOpen).toHaveBeenCalledTimes(2);
    expect(viewerOpen.mock.calls[1][0]).toBe(replacement);
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(host.hydrate).toHaveBeenCalledTimes(1);
  });

  it('writes a ready draft without preview or a paint barrier and retains it until worker adoption', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    host.log.length = 0; painted.length = 0;
    const worker = deferred<xlsx.WorkbookFrame>();
    host.sessionMethods.frame.mockImplementation(async () => {
      host.log.push('frame:worker');
      return worker.promise;
    });
    const write = host.editMethods.editCell.getMockImplementation()!;
    host.editMethods.editCell.mockImplementation((sheet, row, col, input) => {
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed');
      expect(host.preview).not.toHaveBeenCalled();
      expect(painted).toHaveLength(0);
      host.log.push('sync');
      return write(sheet, row, col, input);
    });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'typed' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed');
    await act(async () => {});
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'typed']]);
    expect(host.preview).not.toHaveBeenCalled();
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed');
    expect(host.log).not.toContain('frame:worker');
    await tick();
    expect(host.log.indexOf('sync')).toBeLessThan(host.log.indexOf('frame:worker'));
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed');
    const [viewport, options] = host.sessionMethods.frame.mock.calls[host.sessionMethods.frame.mock.calls.length - 1]!;
    await act(async () => worker.resolve({ sheet: options?.sheet ?? 0, viewport, version: 'v2', epoch: 2, sequence: 1,
      displayList: { width: 800, height: 600, commands: [{ op: 'text', text: 'worker:typed', x: 8, y: 18, fontSize: 11, color: '#000000' }] } }));
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    expect(painted.every((list) => list.commands.every((command) =>
      command.op !== 'text' || !command.text.startsWith('peer:')))).toBe(true);
    expect(painted[painted.length - 1].commands.some((command) => command.op === 'text' && command.text === 'worker:typed')).toBe(true);
  });

  it('paints an accepted commit preview while eager hydration is held before mutation', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    const worker = deferred<xlsx.WorkbookFrame>();
    host.sessionMethods.frame.mockReturnValue(worker.promise);
    expect(host.hydrate).toHaveBeenCalledTimes(1);
    expect(api.hydrated).toBe(false);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'typed before hydration' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed before hydration');
    await advance(3);
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed before hydration');
    expect(api.hydrated).toBe(false);
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(host.log).not.toContain('display:peer');
    await act(async () => hydration.resolve(host.peer));
    expect(api.hydrated).toBe(true);
    await advance();
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'typed before hydration']]);
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    expect(host.cells.get('0:0:0')).toBe('typed before hydration');
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed before hydration');
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('typed before hydration');
    const [viewport, options] = host.sessionMethods.frame.mock.calls[host.sessionMethods.frame.mock.calls.length - 1]!;
    await act(async () => worker.resolve({ sheet: options?.sheet ?? 0, viewport, version: 'v2', epoch: 2, sequence: 1,
      displayList: { width: 800, height: 600, commands: [{ op: 'text', text: 'worker:typed before hydration', x: 8, y: 18, fontSize: 11, color: '#000000' }] } }));
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    expect(painted.every((list) => list.commands.every((command) =>
      command.op !== 'text' || !command.text.startsWith('peer:')))).toBe(true);
    expect(painted[painted.length - 1].commands.some((command) =>
      command.op === 'text' && command.text === 'worker:typed before hydration')).toBe(true);
  });

  it('keeps typing, caret and accepted commits while eager hydration waits', async () => {
    const host = harness();
    const pending = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(pending.promise);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    fireEvent.change(input, { target: { value: 'before hydration' } });
    input.setSelectionRange(3, 3);
    await act(async () => pending.resolve(host.peer));
    expect(document.activeElement).toBe(input);
    expect(input.value).toBe('before hydration');
    expect(input.selectionStart).toBe(3);
    fireEvent.keyDown(input, { key: 'Tab' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'b' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.editMethods.editCell.mock.calls.map((args) => args.slice(0, 4))).toEqual([
      [0, 0, 0, 'before hydration'], [0, 0, 1, 'b'],
    ]);
  });

  it('replays formula bar and gesture-captured clipboard edits in order', async () => {
    const host = harness();
    const reading = deferred<string>();
    const clipboard = spyOn(navigator.clipboard, 'readText').mockReturnValue(reading.promise);
    restorers.push(() => clipboard.mockRestore());
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen
      toolbar={<EditorToolbar mode="commands"><EditorToolbar.FormulaBar /></EditorToolbar>} />);
    await opened();
    fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: '=12' } });
    fireEvent.keyDown(view.getByTestId('xlsx-formula-input'), { key: 'Enter' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
    expect(clipboard).toHaveBeenCalledTimes(1);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'z' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'last' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    await act(async () => reading.resolve('pasted'));
    await advance(12);
    expect(host.log.filter((entry) => entry.startsWith('replay:'))).toEqual(['replay:=12', 'replay:pasted', 'replay:last']);
    expect(host.peerMethods.editCell).not.toHaveBeenCalled();
    expect(host.peerMethods.save).not.toHaveBeenCalled();
  });

  it('preserves later typing and caret when a pre-hydration cell prefill arrives', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    const prefill = deferred<xlsx.WorkbookCellInputs>();
    host.hydrate.mockReturnValue(hydration.promise);
    host.sessionMethods.cellInputs.mockImplementation(() => prefill.promise);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    fireEvent.change(input, { target: { value: 'later typing' } });
    input.setSelectionRange(2, 2);
    await act(async () => prefill.resolve({ sheet: 0, version: 'v1',
      cells: [[{ a1: 'A1', input: 'old prefill', isFormula: false }]] }));
    await act(async () => hydration.resolve(host.peer));
    expect(input.value).toBe('later typing');
    expect(input.selectionStart).toBe(2);
    expect(document.activeElement).toBe(input);
  });

  it('preserves an untouched cell when Enter precedes hydration and prefill', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    const prefill = deferred<xlsx.WorkbookCellInputs>();
    host.hydrate.mockReturnValue(hydration.promise);
    host.sessionMethods.cellInputs.mockReturnValue(prefill.promise);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    await act(async () => prefill.resolve({ sheet: 0, version: 'v1',
      cells: [[{ a1: 'A1', input: 'initial', isFormula: false }]] }));
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(host.cells.get('0:0:0')).toBe('initial');

    view.unmount();
    for (const restore of restorers.splice(-3).reverse()) restore();
    const reopenedHost = harness();
    const nextHydration = deferred<WorkbookHandle>();
    const nextPrefill = deferred<xlsx.WorkbookCellInputs>();
    reopenedHost.hydrate.mockReturnValue(nextHydration.promise);
    reopenedHost.sessionMethods.cellInputs.mockReturnValue(nextPrefill.promise);
    const reopened = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(reopened.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.change(reopened.getByTestId('xlsx-cell-editor'), { target: { value: 'new' } });
    fireEvent.keyDown(reopened.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(reopened.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(reopened.getByTestId('xlsx-scroll'), { key: 'F2' });
    await act(async () => nextPrefill.resolve({ sheet: 0, version: 'v1',
      cells: [[{ a1: 'A1', input: 'initial', isFormula: false }]] }));
    expect((reopened.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('initial');
    fireEvent.keyDown(reopened.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(reopenedHost.cells.get('0:0:0')).toBe('initial');
    expect(reopenedHost.editMethods.editCell).not.toHaveBeenCalled();
    await act(async () => nextHydration.resolve(reopenedHost.peer));
    await advance();
    expect(reopenedHost.cells.get('0:0:0')).toBe('new');
    expect(reopenedHost.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'new']]);
    expect(reopened.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('retains later typing across queued host navigation and saves its original target', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    let navigation!: Promise<boolean>;
    act(() => { navigation = api.selectCellsAsync(1, xlsx.selectionAt({ row: 0, col: 0 })); });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'b' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'later typing' } });
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(await navigation).toBe(true);
    expect(host.cells.get('0:0:0')).toBe('a');
    expect(host.cells.has('0:0:1')).toBe(false);
    let saving!: Promise<Uint8Array | null>;
    act(() => { saving = api.save(); });
    await advance();
    expect(await saving).toEqual(new Uint8Array([8, 9]));
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'a'], [0, 0, 1, 'later typing']]);
    expect(host.log.indexOf('sheet:1')).toBeLessThan(host.log.indexOf('edit:0:0:1:later typing'));
  });

  it('continues cell input at its original target after queued navigation paints another sheet', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    let navigation!: Promise<boolean>;
    act(() => { navigation = api.selectCellsAsync(1, xlsx.selectionAt({ row: 2, col: 2 })); });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'b' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    fireEvent.change(input, { target: { value: 'before navigation' } });
    input.setSelectionRange(3, 3);
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(await navigation).toBe(true);
    expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
    expect(view.getByTestId('xlsx-cell-editor')).toBe(input);
    expect(input.value).toBe('before navigation');
    expect(input.selectionStart).toBe(3);
    expect(document.activeElement).toBe(input);
    fireEvent.change(input, { target: { value: 'continued cell input' } });
    fireEvent.keyDown(input, { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:1')).toBe('continued cell input');
    expect(host.cells.has('1:2:2')).toBe(false);
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'g' });
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('g');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.editMethods.editCell.mock.calls).toEqual([
      [0, 0, 0, 'a'], [0, 0, 1, 'continued cell input'], [1, 1, 1, 'g'],
    ]);
  });

  it('continues formula input at its original target after queued navigation executes', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen
      toolbar={<EditorToolbar mode="commands"><EditorToolbar.FormulaBar /></EditorToolbar>}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    let navigation!: Promise<boolean>;
    act(() => { navigation = api.selectCellsAsync(1, xlsx.selectionAt({ row: 2, col: 2 })); });
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    fireEvent.change(input, { target: { value: '=1' } });
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(await navigation).toBe(true);
    expect(input.value).toBe('=1');
    fireEvent.change(input, { target: { value: '=12' } });
    fireEvent.change(input, { target: { value: '=123' } });
    fireEvent.keyDown(input, { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:1')).toBe('=123');
    expect(host.cells.has('1:2:2')).toBe(false);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'g' });
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('g');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.editMethods.editCell.mock.calls).toEqual([
      [0, 0, 0, 'a'], [0, 0, 1, '=123'], [1, 1, 1, 'g'],
    ]);
  });

  it('enqueues a continued cell draft at its original target before replacing it with formula input', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen
      toolbar={<EditorToolbar mode="commands"><EditorToolbar.FormulaBar /></EditorToolbar>}
      onReady={(value) => { api = value; }} />);
    await opened();
    let navigation!: Promise<boolean>;
    act(() => { navigation = api.selectCellsAsync(1, xlsx.selectionAt({ row: 2, col: 2 })); });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'c' });
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(await navigation).toBe(true);
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'continued' } });
    fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: '=4' } });
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    fireEvent.keyDown(view.getByTestId('xlsx-formula-input'), { key: 'Enter' });
    await advance();
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'continued'], [1, 2, 2, '=4']]);
  });

  it('keeps an untouched stale prefill open while its preceding accepted commit drains', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    const prefill = deferred<xlsx.WorkbookCellInputs>();
    host.hydrate.mockReturnValue(hydration.promise);
    host.sessionMethods.cellInputs.mockReturnValue(prefill.promise);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    await act(async () => prefill.resolve({ sheet: 0, version: 'v1',
      cells: [[{ a1: 'A1', input: 'initial', isFormula: false }]] }));
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('initial');
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('initial');
    expect(host.cells.get('0:0:0')).toBe('new');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:0')).toBe('new');
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'new']]);
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('preserves an accepted ready commit when untouched F2 input follows its write', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => {});
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'new']]);
    expect(host.preview).not.toHaveBeenCalled();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('new');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:0')).toBe('new');
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'new']]);
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('admits cut in the gesture and copies the preceding accepted value before clearing it', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const originalItem = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
    class Item {
      constructor(readonly data: Record<string, Promise<Blob>>) {}
    }
    Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: Item });
    const originalWrite = Object.getOwnPropertyDescriptor(navigator.clipboard, 'write');
    let copied: string | null = null;
    const write = mock(async (items: Item[]) => {
      copied = await (await items[0].data['text/plain']).text();
      host.log.push(`clipboard:${copied}`);
    });
    Object.defineProperty(navigator.clipboard, 'write', { configurable: true, value: write });
    restorers.push(() => {
      if (originalItem) Object.defineProperty(globalThis, 'ClipboardItem', originalItem);
      else Reflect.deleteProperty(globalThis, 'ClipboardItem');
      if (originalWrite) Object.defineProperty(navigator.clipboard, 'write', originalWrite);
      else Reflect.deleteProperty(navigator.clipboard, 'write');
    });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'accepted' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
    expect(write).toHaveBeenCalledTimes(1);
    expect(copied).toBeNull();
    expect(host.cells.get('0:0:0')).toBe('initial');
    await act(async () => hydration.resolve(host.peer));
    await advance(12);
    expect<unknown>(copied).toBe('accepted');
    expect(host.cells.get('0:0:0')).toBe('');
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'accepted']]);
    expect(host.editMethods.editCells.mock.calls).toEqual([[0, [{ row: 0, col: 0, input: '' }]]]);
    expect(host.log.indexOf('edit:0:0:0:accepted')).toBeLessThan(host.log.indexOf('clipboard:accepted'));
    expect(host.log.indexOf('clipboard:accepted')).toBeLessThan(host.log.indexOf('edit:0:0:0:'));
  });

  it('keeps a later live draft open when an earlier accepted commit publishes', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Tab' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'b' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    fireEvent.change(input, { target: { value: 'still typing' } });
    input.setSelectionRange(4, 4);
    await advance();
    expect(host.editMethods.editCell).toHaveBeenCalledTimes(1);
    expect(view.getByTestId('xlsx-cell-editor')).toBe(input);
    expect(input.value).toBe('still typing');
    expect(input.selectionStart).toBe(4);
    expect(document.activeElement).toBe(input);
  });

  it('keeps a newer entry open when an earlier commit writes the same cell and value', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await advance();
    expect(view.getByTestId('xlsx-cell-editor')).toBe(input);
    expect(input.value).toBe('a');
    fireEvent.change(input, { target: { value: 'later same cell' } });
    fireEvent.keyDown(input, { key: 'Enter' });
    await advance();
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'a'], [0, 0, 0, 'later same cell']]);
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('drains an accepted cut payload and mutation before the replaced document is disposed', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const clipboard = promisedClipboard();
    const errors = mock((_error: Error) => {});
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onError={errors} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
    expect(clipboard.write).toHaveBeenCalledTimes(1);
    expect(clipboard.copied).toEqual([]);
    host.open.mockReturnValueOnce(new Promise<WorkbookSession>(() => {}));
    view.rerender(<XlsxEditor legacySyncApi file={new Uint8Array([4])} experimentalWorkerOpen showToolbar={false} onError={errors} />);
    expect(host.session.dispose).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(await (await clipboard.payloads[0]).text()).toBe('initial');
    await clipboard.writes[0];
    expect(clipboard.copied).toEqual(['initial']);
    expect(host.editMethods.editCells.mock.calls).toEqual([[0, [{ row: 0, col: 0, input: '' }]]]);
    await waitFor(() => expect(host.session.dispose).toHaveBeenCalledTimes(1));
    expect(host.log.indexOf('batch')).toBeLessThan(host.log.indexOf('dispose:facade'));
    expect(host.editMethods.editCells).toHaveBeenCalledTimes(1);
    expect(host.cells.get('0:0:0')).toBe('');
    expect(errors).not.toHaveBeenCalled();
  });

  it('rejects the pending cut payload and clipboard write when admission is refused', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: false,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const clipboard = promisedClipboard();
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    let navigation!: Promise<boolean>;
    act(() => { navigation = api.selectCellsAsync(1, xlsx.selectionAt({ row: 0, col: 0 })); });
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(await navigation).toBe(true);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
    expect(clipboard.write).toHaveBeenCalledTimes(1);
    await expect(clipboard.payloads[0]).rejects.toMatchObject({ code: 'gesture-active' });
    await expect(clipboard.writes[0]).rejects.toMatchObject({ code: 'gesture-active' });
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(api.failure).toBeNull();
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
  });

  it('refuses cut before admission without promised clipboard writes and keeps editing available', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const originalItem = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
    Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: undefined });
    const write = spyOn(navigator.clipboard, 'writeText').mockRejectedValue(new Error('Gesture expired'));
    restorers.push(() => {
      if (originalItem) Object.defineProperty(globalThis, 'ClipboardItem', originalItem);
      else Reflect.deleteProperty(globalThis, 'ClipboardItem');
      write.mockRestore();
    });
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(write).not.toHaveBeenCalled();
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(host.cells.get('0:0:0')).toBe('new');
    expect(api.failure).toBeNull();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'still editable' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:0')).toBe('still editable');
  });

  it('refuses cut when ClipboardItem rejects promised payloads without failing the editor', async () => {
    const host = harness();
    const originalItem = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
    class Item {
      constructor() { throw new TypeError('Promised clipboard data is unavailable'); }
    }
    Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: Item });
    restorers.push(() => {
      if (originalItem) Object.defineProperty(globalThis, 'ClipboardItem', originalItem);
      else Reflect.deleteProperty(globalThis, 'ClipboardItem');
    });
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
    await advance();
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(api.failure).toBeNull();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:0')).toBe('s');
  });

  for (const held of [true, false]) {
    it(`copies the preceding accepted value while ${held ? 'hydration' : 'its preview'} waits`, async () => {
      const host = harness();
      const hydration = deferred<WorkbookHandle>();
      if (held) host.hydrate.mockReturnValue(hydration.promise);
      const clipboard = promisedClipboard();
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
      await opened();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
      fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new' } });
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'c', ctrlKey: true });
      expect(clipboard.write).toHaveBeenCalledTimes(1);
      expect(clipboard.copied).toEqual([]);
      expect(host.cells.get('0:0:0')).toBe('initial');
      if (held) await act(async () => hydration.resolve(host.peer));
      await advance();
      expect(clipboard.copied).toEqual(['new']);
      expect(host.cells.get('0:0:0')).toBe('new');
      expect(host.editMethods.editCells).not.toHaveBeenCalled();
    });
  }

  it('copies through the FIFO without promised clipboard writes', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const originalItem = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
    Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: undefined });
    const write = spyOn(navigator.clipboard, 'writeText').mockResolvedValue(undefined);
    restorers.push(() => {
      if (originalItem) Object.defineProperty(globalThis, 'ClipboardItem', originalItem);
      else Reflect.deleteProperty(globalThis, 'ClipboardItem');
      write.mockRestore();
    });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'c', ctrlKey: true });
    expect(write).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(write).toHaveBeenCalledTimes(1);
    expect(write).toHaveBeenCalledWith('new');
    expect(host.cells.get('0:0:0')).toBe('new');
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
  });

  it('rejects stale worker frames without erasing the preview before matching worker adoption', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const stale = await host.sessionMethods.frame({ x: 0, y: 0, width: 800, height: 600 }, { sheet: 0 });
    const pending = deferred<xlsx.WorkbookFrame>();
    host.sessionMethods.frame.mockImplementationOnce(() => pending.promise);
    fireEvent.scroll(view.getByTestId('xlsx-scroll'));
    await tick();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'n' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'new' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => {});
    await tick();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('new');
    await tick();
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'new']]);
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('new');
    expect(host.preview).not.toHaveBeenCalled();
    expect(painted[painted.length - 1].commands.some((command) => command.op === 'text' && command.text === 'worker:initial')).toBe(true);
    const nextFrame = host.sessionMethods.frame.getMockImplementation()!;
    host.sessionMethods.frame.mockImplementationOnce(async (...args) => {
      await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
      return nextFrame(...args);
    });
    const count = painted.length;
    await act(async () => pending.resolve(stale));
    expect(painted).toHaveLength(count);
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('new');
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    expect(painted.every((list) => list.commands.every((command) =>
      command.op !== 'text' || !command.text.startsWith('peer:')))).toBe(true);
    expect(painted[painted.length - 1].commands.some((command) => command.op === 'text' && command.text === 'worker:new')).toBe(true);
  });

  it('orders sheet navigation after accepted edits and mutates only the facade', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's' });
    fireEvent.click(view.getByRole('tab', { name: 'Second' }));
    await advance();
    expect(host.log.indexOf('edit:0:0:0:s')).toBeLessThan(host.log.indexOf('sheet:1'));
    expect(host.editMethods.setActiveSheet).toHaveBeenCalledWith(1);
    expect(host.peerMethods.setActiveSheet).not.toHaveBeenCalled();
    expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
  });

  it('commits a chart drag through the ordered facade without waiting for animation frames', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: false,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseMove(view.getByTestId('xlsx-scroll'), { clientX: 150, clientY: 140, buttons: 1 });
    expect(view.getByTestId('xlsx-chart-selection').style.transform).toBe('translate(30px, 20px)');
    fireEvent.mouseUp(window, { clientX: 150, clientY: 140, button: 0 });
    await act(async () => {});
    expect(host.editMethods.moveChart).toHaveBeenCalledWith(0, 'chart:1', 30, 20);
    expect(view.getByTestId('xlsx-chart-selection').style.transform).toBe('translate(0px, 0px)');
  });

  it('shows eight resize handles around a selected two-cell chart', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    const handles = view.getAllByTestId('xlsx-chart-resize-handle');
    expect(handles.map((handle) => handle.getAttribute('data-handle')))
      .toEqual(['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']);
    expect(handles.map((handle) => handle.style.cursor)).toEqual([
      'nwse-resize', 'ns-resize', 'nesw-resize', 'ew-resize',
      'nwse-resize', 'ns-resize', 'nesw-resize', 'ew-resize',
    ]);
    expect(handles.find((handle) => handle.getAttribute('data-handle') === 'se')!.style.left).toBe('300px');
    expect(handles.find((handle) => handle.getAttribute('data-handle') === 'se')!.style.top).toBe('200px');
    expect(handles.find((handle) => handle.getAttribute('data-handle') === 'nw')!.style.left).toBe('100px');
  });

  it('previews a south-east resize and commits it once on release', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(scroll, { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    const southEast = view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!;
    fireEvent.pointerDown(southEast, { pointerId: 1, clientX: 300, clientY: 200, button: 0 });
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 330, clientY: 220 });
    const selection = view.getByTestId('xlsx-chart-selection');
    expect(selection.style.width).toBe('230px');
    expect(selection.style.height).toBe('120px');
    expect(view.queryByTestId('xlsx-selection')).toBeNull();
    expect(view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!.style.left).toBe('330px');
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 330, clientY: 220, button: 0 });
    await act(async () => {});
    expect(host.editMethods.resizeChart.mock.calls).toEqual([
      [0, 'chart:1', { left: 0, top: 0, right: 30, bottom: 20 }],
    ]);
    expect(host.editMethods.moveChart).not.toHaveBeenCalled();
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
  });

  it('cancels a resize preview on Escape without mutating the chart', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(scroll, { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    fireEvent.pointerDown(view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!, { pointerId: 1, clientX: 300, clientY: 200, button: 0 });
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 330, clientY: 220 });
    fireEvent.keyDown(window, { key: 'Escape' });
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 330, clientY: 220, button: 0 });
    await act(async () => {});
    expect(host.editMethods.resizeChart).not.toHaveBeenCalled();
    expect(view.getByTestId('xlsx-chart-selection').style.width).toBe('200px');
    expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8);
  });

  it('flushes a pending chart nudge before starting a resize', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(scroll, { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    const southEast = view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!;
    const clock = selectionWindow();
    act(() => {
      fireEvent.keyDown(scroll, { key: 'ArrowRight' });
      expect(host.editMethods.moveChart).not.toHaveBeenCalled();
      fireEvent.pointerDown(southEast, { pointerId: 1, clientX: 300, clientY: 200, button: 0 });
    });
    await act(async () => {});
    expect(host.editMethods.moveChart.mock.calls).toEqual([[0, 'chart:1', 1, 0]]);
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 330, clientY: 220 });
    expect(view.getByTestId('xlsx-chart-selection').style.width).toBe('230px');
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 330, clientY: 220, button: 0 });
    await act(async () => {});
    expect(host.editMethods.resizeChart.mock.calls).toEqual([
      [0, 'chart:1', { left: 0, top: 0, right: 30, bottom: 20 }],
    ]);
    expect(host.editMethods.moveChart).toHaveBeenCalledTimes(1);
    await act(async () => { await clock.tick(300); });
    expect(host.editMethods.moveChart).toHaveBeenCalledTimes(1);
  });

  it('shows no resize handles for a chart that cannot be resized', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: false,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
  });

  it('shows no resize handles for a placeholder chart', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true, placeholder: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
  });

  it('shows no resize handles in a read-only editor', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen readOnly allowHostProposals
      showToolbar={false} />);
    await opened();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
  });

  it('keeps the origin sheet for a chart drag released after queued navigation', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: false,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    let navigation!: Promise<boolean>;
    act(() => { navigation = api.selectCellsAsync(1, xlsx.selectionAt({ row: 0, col: 0 })); });
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(await navigation).toBe(true);
    expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
    await act(async () => { expect(await api.commands.execute('zoom', { scale: 2 })).toMatchObject({ ok: true }); });
    await advance();
    fireEvent.mouseUp(window, { clientX: 150, clientY: 140, button: 0 });
    await advance();
    expect(host.editMethods.moveChart.mock.calls).toEqual([[0, 'chart:1', 30, 20]]);
    expect(host.log.indexOf('sheet:1')).toBeLessThan(host.log.indexOf('chart:chart:1:30:20'));
    expect(api.failure).toBeNull();
  });

  it('recovers an accepted chart nudge when the worker fails before its timer fires', async () => {
    const host = harness(true);
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: false,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    host.peerMethods.save.mockImplementation(() => new TextEncoder().encode(JSON.stringify(host.charts[0].rect)));
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown', shiftKey: true });
    expect(view.getByTestId('xlsx-chart-selection').style.transform).toBe('translate(1px, 10px)');
    expect(host.peerMethods.moveChart).not.toHaveBeenCalled();
    act(() => host.fail());
    let saved!: { bytes: Uint8Array; recovery: true };
    await act(async () => { saved = await api.recoverySave(); });
    expect(saved.recovery).toBe(true);
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual({ x: 101, y: 110, w: 200, h: 100 });
    expect(host.peerMethods.moveChart.mock.calls).toEqual([[0, 'chart:1', 1, 10]]);
    expect(host.replay).not.toHaveBeenCalled();
    expect(host.session.save).not.toHaveBeenCalled();
    expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
    await advance();
    expect(host.peerMethods.moveChart).toHaveBeenCalledTimes(1);
  });

  it('saves pending formula input through the facade and keeps PNG unavailable', async () => {
    const host = harness();
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
    await opened();
    const worker = deferred<xlsx.WorkbookFrame>();
    host.sessionMethods.frame.mockReturnValue(worker.promise);
    fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: '=24' } });
    host.editMethods.save.mockImplementation(async () => {
      expect(host.cells.get('0:0:0')).toBe('=24');
      expect(host.peerMethods.displayList).not.toHaveBeenCalled();
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('=24');
      return new Uint8Array([8, 9]).buffer;
    });
    let saving!: Promise<Uint8Array | null>;
    act(() => { saving = api.save(); });
    await advance();
    expect(await saving).toEqual(new Uint8Array([8, 9]));
    expect(host.editMethods.save).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.save).not.toHaveBeenCalled();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('=24');
    const [viewport, options] = host.sessionMethods.frame.mock.calls[host.sessionMethods.frame.mock.calls.length - 1]!;
    await act(async () => worker.resolve({ sheet: options?.sheet ?? 0, viewport, version: 'v2', epoch: 2, sequence: 1,
      displayList: { width: 800, height: 600, commands: [{ op: 'text', text: 'worker:=24', x: 8, y: 18, fontSize: 11, color: '#000000' }] } }));
    await advance();
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    expect(painted[painted.length - 1].commands.some((command) => command.op === 'text' && command.text === 'worker:=24')).toBe(true);
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(api.commands.getState('exportPng')).toMatchObject({ enabled: false, disabledReason: { code: 'png-unavailable' } });
  });

  it('prints after the accepted edited viewport has been painted', async () => {
    const host = harness();
    const original = Object.getOwnPropertyDescriptor(window, 'print');
    const print = mock(() => {
      expect(painted[painted.length - 1].commands.some((command) => command.op === 'text' && command.text === 'worker:print')).toBe(true);
      expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
      expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    });
    Object.defineProperty(window, 'print', { configurable: true, value: print });
    restorers.push(() => {
      if (original) Object.defineProperty(window, 'print', original);
      else Reflect.deleteProperty(window, 'print');
    });
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'p' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'print' } });
    let printing!: ReturnType<XlsxWorkerEditorApi['commands']['execute']>;
    act(() => { printing = api.commands.execute('print', null); });
    expect(print).not.toHaveBeenCalled();
    await advance();
    expect(await printing).toMatchObject({ ok: true });
    expect(print).toHaveBeenCalledTimes(1);
    expect(host.editMethods.editCell).toHaveBeenCalledWith(0, 0, 0, 'print');
  });

  it('surfaces typed failure once and stops accepting cell, formula and clipboard input', async () => {
    const host = harness();
    const errors = mock((_error: Error) => {});
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onError={errors}
      onReady={(value) => { api = value; }} />);
    await opened();
    const failure = new SessionFailure('crash', 'Worker stopped');
    act(() => host.fail(failure));
    expect(view.getByRole('alert').textContent).toContain('Worker stopped');
    expect(api.failure).toBe(failure);
    await expect(api.editCellAsync(0, 0, 0, 'host')).rejects.toBe(failure);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
    fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: 'formula' } });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
    await advance();
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(errors).toHaveBeenCalledTimes(1);
  });

  it('disposes readiness cleanup, input, paints, observers, facade, peer and session on unmount', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={() => () => { host.log.push('dispose:ready'); }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'q' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    view.unmount();
    await advance();
    expect(animationFrames.size).toBe(0);
    expect(observers.every((observer) => observer.disconnect.mock.calls.length === 1)).toBe(true);
    expect(host.log.filter((entry) => entry.startsWith('dispose:'))).toEqual([
      'dispose:ready', 'dispose:facade', 'dispose:peer', 'dispose:session',
    ]);
    expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'q']]);
    expect(host.log.indexOf('edit:0:0:0:q')).toBeLessThan(host.log.indexOf('dispose:facade'));
    expect(host.editMethods.flush).toHaveBeenCalledTimes(1);
  });

  it('reports throwing readiness cleanup while replacing the document and disposing its resources', async () => {
    const host = harness();
    const error = new Error('Cleanup failed');
    const errors = mock((_error: Error) => {});
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onError={errors} onReady={() => () => { throw error; }} />);
    await opened();
    view.rerender(<XlsxEditor legacySyncApi file={new Uint8Array([4])} experimentalWorkerOpen showToolbar={false}
      onError={errors} />);
    await opened();
    expect(errors).toHaveBeenCalledTimes(1);
    expect(errors).toHaveBeenCalledWith(error);
    expect(host.editMethods.dispose).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.dispose).toHaveBeenCalledTimes(1);
    expect(host.session.dispose).toHaveBeenCalledTimes(1);
    expect(view.queryByRole('alert')).toBeNull();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'r' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:0')).toBe('r');
  });

  it('publishes the initial A1 selection to plugins after worker hydration', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const snapshots: XlsxPluginSelection[] = [];
    const selections: XlsxPluginSelection[] = [];
    const plugin = defineXlsxPlugin({
      id: 'selection', createState: () => null,
      onEvent(context, event) {
        snapshots.push(context.snapshot.selection);
        if (event.type === 'selection-change') selections.push(event.selection);
      },
      overlay: ({ context }) => <span data-testid="plugin-selection">{JSON.stringify(context.snapshot.selection)}</span>,
    });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} plugins={[plugin]} />);
    await opened();
    expect(host.hydrate).toHaveBeenCalledTimes(1);
    expect(snapshots).toEqual([]);
    expect(view.queryByTestId('plugin-selection')).toBeNull();
    expect(view.queryByTestId('xlsx-selection')).not.toBeNull();
    await act(async () => hydration.resolve(host.peer));
    await waitFor(() => expect(view.queryByTestId('plugin-selection')).not.toBeNull());
    const sheetIndex = host.session.state.activeSheet;
    const initial = { sheetId: host.session.state.sheets[sheetIndex].id, sheetIndex,
      cells: xlsx.selectionAt({ row: 0, col: 0 }), chartId: null };
    expect(snapshots[snapshots.length - 1]).toEqual(initial);
    expect(selections).toEqual([initial]);
    expect(view.getByTestId('plugin-selection').textContent).toBe(JSON.stringify(initial));
  });

  it('publishes the replacement workbook selection without the previous selection', async () => {
    const host = harness();
    let api!: XlsxWorkerEditorApi;
    const onReady = (value: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => { if ('whenHydrated' in value) api = value; };
    const contexts: XlsxPluginContext<null>[] = [];
    const selections: { generation: string; selection: XlsxPluginSelection }[] = [];
    const plugin = defineXlsxPlugin({
      id: 'selection', createState: () => null,
      onEvent(context, event) {
        contexts.push(context);
        if (event.type === 'selection-change') selections.push({ generation: event.generation, selection: event.selection });
      },
      overlay: ({ context }) => {
        contexts.push(context);
        return <span data-testid="plugin-selection">{JSON.stringify(context.snapshot.selection)}</span>;
      },
    });
    const plugins = [plugin];
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} plugins={plugins} onReady={onReady} />);
    await opened();
    await waitFor(() => expect(view.queryByTestId('plugin-selection')).not.toBeNull());
    const previous = { sheetId: 'sheet:0', sheetIndex: 0, cells: xlsx.selectionAt({ row: 2, col: 1 }), chartId: null };
    act(() => { expect(api.selectCells(0, previous.cells)).toBe(true); });
    await waitFor(() => expect(view.getByTestId('plugin-selection').textContent).toBe(JSON.stringify(previous)));
    const previousContext = contexts[contexts.length - 1];
    for (const restore of restorers.splice(-3).reverse()) restore();
    const replacement = harness();
    const hydration = deferred<WorkbookHandle>();
    replacement.hydrate.mockReturnValue(hydration.promise);
    const replacementFile = new Uint8Array([4, 5, 6]);
    view.rerender(<XlsxEditor legacySyncApi file={replacementFile} experimentalWorkerOpen showToolbar={false} plugins={plugins} onReady={onReady} />);
    await opened();
    expect(previousContext.lifetimeSignal.aborted).toBe(true);
    expect(host.session.dispose).toHaveBeenCalledTimes(1);
    expect(replacement.peer).not.toBe(host.peer);
    expect(view.queryByTestId('plugin-selection')).toBeNull();
    await act(async () => hydration.resolve(replacement.peer));
    await waitFor(() => expect(view.queryByTestId('plugin-selection')).not.toBeNull());
    const sheetIndex = replacement.session.state.activeSheet;
    const initial = { sheetId: replacement.session.state.sheets[sheetIndex].id, sheetIndex,
      cells: xlsx.selectionAt({ row: 0, col: 0 }), chartId: null };
    const current = contexts.filter((context) => context.snapshot.generation !== previousContext.snapshot.generation);
    expect(current.length).toBeGreaterThan(0);
    expect(current[current.length - 1].snapshot.selection).toEqual(initial);
    for (const context of current) {
      if (context.snapshot.selection !== null) expect(context.snapshot.selection).toEqual(initial);
    }
    expect(selections.filter((event) => event.generation !== previousContext.snapshot.generation)
      .map((event) => event.selection)).toEqual([initial]);
    expect(view.getByTestId('plugin-selection').textContent).toBe(JSON.stringify(initial));
  });

  it('activates plugins after the real peer and routes granted batches through the facade', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let context!: XlsxPluginContext<null>;
    const initialize = mock((value: XlsxPluginContext<null>) => { context = value; });
    const plugin = defineXlsxPlugin({ id: 'review', createState: () => null, initialize });
    render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} plugins={[plugin]}
      pluginGrants={{ review: { document: 'write', editBatches: true } }} />);
    await opened();
    expect(initialize).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await waitFor(() => expect(initialize).toHaveBeenCalledTimes(1));
    let applied: unknown;
    await act(async () => {
      void context.run(async (current) => {
        applied = await current.edits!.applyEdits({ expectVersion: 'v1', source: 'host', steps: [] });
      });
    });
    await advance();
    expect(applied).toMatchObject({ ok: true, applied: true });
    expect(host.editMethods.applyEdits).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.applyEdits).not.toHaveBeenCalled();
  });

  it('recovers acknowledged edits through the real facade after a later paint failure', async () => {
    const host = harness(true);
    const failure = new Error('Peer publication failed');
    const errors = mock((_error: Error) => {});
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onError={errors} onReady={(value) => { api = value; }} />);
    await opened();
    host.sessionMethods.frame.mockRejectedValueOnce(failure);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'a' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    let retained!: Promise<EditResult | null>;
    act(() => { retained = api.editCellAsync(0, 0, 1, 'retained'); void retained.catch(() => {}); });
    await act(async () => { expect((await retained)?.applied).toBe(true); });
    await advance();
    expect(api.failure).toBe(failure);
    expect(host.session.failure).toBeUndefined();
    expect(host.attached!.state).toBe('failed');
    expect(errors).toHaveBeenCalledTimes(1);
    await expect(api.save()).rejects.toBe(failure);
    const replays = host.replay.mock.calls.length;
    let saved!: { bytes: Uint8Array; recovery: true };
    await act(async () => { saved = await api.recoverySave(); });
    expect(saved.recovery).toBe(true);
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([
      ['0:0:0', 'a'], ['0:0:1', 'retained'],
    ]);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'a'], [0, 0, 1, 'retained']]);
    expect(host.replay).toHaveBeenCalledTimes(replays);
    expect(host.session.save).not.toHaveBeenCalled();
    expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
    await expect(api.editCellAsync(0, 0, 0, 'later')).rejects.toBe(failure);
    await expect(api.recoverySave()).rejects.toThrow('already saved');
  });

  it('recovers accepted host edits when local readiness fails before facade attachment', async () => {
    const host = harness(true);
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const failure = new Error('Readiness failed');
    let api!: XlsxWorkerEditorApi;
    let editing!: Promise<EditResult | null>;
    render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => {
      api = value;
      editing = api.editCellAsync(0, 0, 1, 'accepted');
      void editing.catch(() => {});
      throw failure;
    }} />);
    await opened();
    await expect(editing).rejects.toBe(failure);
    expect(host.attached).toBeNull();
    await act(async () => hydration.resolve(host.peer));
    expect(host.session.failure).toBeUndefined();
    expect(host.attached!.state).toBe('failed');
    let saved!: { bytes: Uint8Array; recovery: true };
    await act(async () => { saved = await api.recoverySave(); });
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([
      ['0:0:0', 'initial'], ['0:0:1', 'accepted'],
    ]);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 1, 'accepted']]);
    expect(host.replay).not.toHaveBeenCalled();
    expect(host.session.save).not.toHaveBeenCalled();
    await expect(api.save()).rejects.toBe(failure);
  });

  it('discards refused reads while recovering retained host edits through the real facade', async () => {
    const host = harness(true);
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    host.peerMethods.readCells.mockReturnValue({
      ok: false, version: 'v1', failure: { code: 'missing-target', message: 'Sheet is missing' },
    });
    let api!: XlsxWorkerEditorApi;
    render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    let reading!: ReturnType<XlsxWorkerEditorApi['readCells']>;
    let editing!: Promise<EditResult | null>;
    act(() => {
      reading = api.readCells({ ranges: [{ sheetId: 'missing', range: { kind: 'a1', a1: 'A1' } }] });
      editing = api.editCellAsync(0, 0, 1, 'retained');
      void reading.catch(() => {});
      void editing.catch(() => {});
    });
    let failure!: SessionFailure;
    act(() => { failure = host.fail(); });
    await expect(reading).rejects.toBe(failure);
    await expect(editing).rejects.toBe(failure);
    await act(async () => hydration.resolve(host.peer));
    let saved!: { bytes: Uint8Array; recovery: true };
    await act(async () => { saved = await api.recoverySave(); });
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([
      ['0:0:0', 'initial'], ['0:0:1', 'retained'],
    ]);
    expect(host.peerMethods.readCells).not.toHaveBeenCalled();
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 1, 'retained']]);
    expect(host.replay).not.toHaveBeenCalled();
    expect(host.session.save).not.toHaveBeenCalled();
  });

  it('recovers retained unapplied UI and host edits exactly once without worker writes', async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const recovery = spyOn(xlsxWorker, 'createWorkbookRecoveryMutators').mockImplementation(() => ({
      ...host.edits, editCell: (sheet, row, col, input) => {
        host.log.push(`recover:${input}`);
        host.cells.set(`${sheet}:${row}:${col}`, input);
        return { applied: true, sheetInfo: host.peer.sheetInfo() };
      },
    }));
    restorers.push(() => recovery.mockRestore());
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'u' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    let hostEdit!: Promise<EditResult | null>;
    act(() => { hostEdit = api.editCellAsync(0, 0, 1, 'host'); void hostEdit.catch(() => {}); });
    act(() => host.fail());
    await expect(hostEdit).rejects.toBeInstanceOf(SessionFailure);
    await act(async () => hydration.resolve(host.peer));
    let recovered!: { bytes: Uint8Array; recovery: true };
    await act(async () => { recovered = await api.recoverySave(); });
    expect(recovered).toEqual({ bytes: new Uint8Array([7]), recovery: true });
    expect(host.log.filter((entry) => entry.startsWith('recover:'))).toEqual(['recover:u', 'recover:host']);
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    expect(host.editMethods.save).not.toHaveBeenCalled();
    await expect(api.editCellAsync(0, 0, 0, 'later')).rejects.toBeInstanceOf(SessionFailure);
  });

  it('fails recovery with a typed error when retained operations cannot be materialized', async () => {
    const host = harness();
    let api!: XlsxWorkerEditorApi;
    render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
    await opened();
    act(() => host.fail());
    const recovery = spyOn(xlsxWorker, 'createWorkbookRecoveryMutators').mockImplementation(() => {
      throw new xlsx.WorkbookEditPeerFailedError(new Error('Retained operation unavailable'));
    });
    restorers.push(() => recovery.mockRestore());
    await expect(api.recoverySave()).rejects.toBeInstanceOf(xlsx.WorkbookEditPeerFailedError);
    expect(host.editMethods.recoverySave).not.toHaveBeenCalled();
  });

  it('includes the retained live draft in recovery and continues refusing normal input', async () => {
    const host = harness();
    const recovery = spyOn(xlsxWorker, 'createWorkbookRecoveryMutators').mockImplementation(() => ({
      ...host.edits, editCell: (sheet, row, col, input) => {
        host.log.push(`recover:${input}`);
        host.cells.set(`${sheet}:${row}:${col}`, input);
        return { applied: true, sheetInfo: host.peer.sheetInfo() };
      },
    }));
    restorers.push(() => recovery.mockRestore());
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'l' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'live draft' } });
    act(() => host.fail());
    await act(async () => { await api.recoverySave(); });
    expect(host.log.filter((entry) => entry.startsWith('recover:'))).toEqual(['recover:live draft']);
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    expect(api.hydrated).toBe(false);
    await expect(api.editCellAsync(0, 0, 0, 'later')).rejects.toBeInstanceOf(SessionFailure);
  });

  it('rejects collaboration with a typed error before opening a worker session', async () => {
    const host = harness();
    const errors = mock((_error: Error) => {});
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onError={errors}
      {...{ collaboration: { clientId: 1 } }} />);
    await waitFor(() => expect(view.getByRole('alert').textContent).toContain('Collaboration is unavailable'));
    expect(errors.mock.calls[0][0]).toBeInstanceOf(XlsxWorkerEditorCollaborationError);
    expect(host.open).not.toHaveBeenCalled();
  });
});

function reviewEdit(view: ReturnType<typeof render>, value: string) {
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
  fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value } });
  fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
}

function reviewBatch(value: string, version = 'v1') {
  return { expectVersion: version, steps: [{ op: 'setCellInputs',
    target: { sheetId: 'sheet:0', range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } },
    inputs: [[value]], expect: { cells: [[{ displayText: 'initial' }]] } }] } satisfies XlsxEditRequest;
}

function replaceClipboard(name: 'write' | 'writeText' | 'readText' | 'read', value: unknown) {
  const original = Object.getOwnPropertyDescriptor(navigator.clipboard, name);
  Object.defineProperty(navigator.clipboard, name, { configurable: true, value });
  restorers.push(() => {
    if (original) Object.defineProperty(navigator.clipboard, name, original);
    else Reflect.deleteProperty(navigator.clipboard, name);
  });
}

for (const wait of ['hydration', 'ready'] as const) {
  for (const transition of ['replacement', 'unmount'] as const) {
    it(`drains accepted edits before replacing or disposing their document (${wait}, ${transition})`, async () => {
      const host = harness(true);
      const hydration = deferred<WorkbookHandle>();
      if (wait === 'hydration') host.hydrate.mockReturnValue(hydration.promise);
      let api!: XlsxWorkerEditorApi;
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
        onReady={(value) => { api = value; }} />);
      await opened();
      const acknowledged = deferred<WorkbookReplayReply>();
      host.replay.mockReturnValueOnce(acknowledged.promise);
      reviewEdit(view, 'retiring edit');
      if (transition === 'unmount') view.unmount();
      else {
        host.open.mockReturnValueOnce(new Promise<WorkbookSession>(() => {}));
        view.rerender(<XlsxEditor legacySyncApi file={new Uint8Array([4])} experimentalWorkerOpen showToolbar={false} />);
      }
      if (wait === 'hydration') await act(async () => hydration.resolve(host.peer));
      await advance();
      expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'retiring edit']]);
      expect(host.session.dispose).not.toHaveBeenCalled();
      expect(host.peerMethods.dispose).not.toHaveBeenCalled();
      expect(host.replay).toHaveBeenCalledTimes(1);
      await act(async () => acknowledged.resolve({ sequence: 1, revision: 1, version: 1, result: undefined }));
      await waitFor(() => expect(host.session.dispose).toHaveBeenCalledTimes(1));
      expect(host.attached!.acknowledgedSequence).toBe(1);
      expect(host.peerMethods.editCell).toHaveBeenCalledTimes(1);
      expect(api.hydrated).toBe(false);
    });
  }
}

it('drains a buffered chart nudge before its timer expires on disposal', async () => {
  const host = harness();
  host.charts.push({ id: 'chart', label: 'Chart', rect: { x: 192, y: 96, w: 192, h: 96 },
    clip: { x: 192, y: 96, w: 192, h: 96 }, movable: true, resizable: false });
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
  await opened();
  fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
  expect(view.getByTestId('xlsx-chart-selection').getAttribute('data-chart-id')).toBe('chart');
  fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
  view.unmount();
  await advance();
  expect(host.editMethods.moveChart).toHaveBeenCalledWith(0, 'chart', 1, 0);
  expect(host.editMethods.moveChart).toHaveBeenCalledTimes(1);
  expect(host.log.indexOf('chart:chart:1:0')).toBeLessThan(host.log.indexOf('dispose:facade'));
});

it('cancels the original pending cut before replaying it during recovery', async () => {
  const host = harness(true);
  const clipboard = promisedClipboard();
  const completion = deferred<void>();
  clipboard.write.mockImplementation((items) => {
    clipboard.payloads.push(items[0].data['text/plain']);
    return completion.promise;
  });
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
  await opened();
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
  await advance();
  expect(await (await clipboard.payloads[0]).text()).toBe('initial');
  let newer!: Promise<EditResult | null>;
  act(() => { newer = api.editCellAsync(0, 0, 1, 'newer'); void newer.catch(() => {}); host.fail(); });
  await expect(newer).rejects.toBeInstanceOf(SessionFailure);
  let recovered!: Promise<{ bytes: Uint8Array; recovery: true }>;
  act(() => { recovered = api.recoverySave(); });
  await act(async () => completion.resolve());
  const saved = await recovered;
  expect(host.peerMethods.editCells).toHaveBeenCalledTimes(1);
  expect(host.peerMethods.editCells.mock.calls).toEqual([[0, [{ row: 0, col: 0, input: '' }]]]);
  expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 1, 'newer']]);
  expect(host.peerMethods.setCalculationContext).toHaveBeenCalledTimes(2);
  expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([['0:0:0', ''], ['0:0:1', 'newer']]);
});

for (const mode of ['unsupported-cut', 'construct-cut', 'throw-cut', 'deny-cut', 'deny-copy'] as const) {
  it(`shows clipboard refusals and does not mark denied cuts as applied (${mode})`, async () => {
    const host = harness();
    const clipboard = promisedClipboard();
    const denied = new DOMException('Clipboard permission denied', 'NotAllowedError');
    if (mode === 'unsupported-cut' || mode === 'deny-copy') replaceClipboard('write', undefined);
    if (mode === 'construct-cut') {
      const original = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem')!;
      Object.defineProperty(globalThis, 'ClipboardItem', { configurable: true, value: class { constructor() { throw denied; } } });
      restorers.push(() => Object.defineProperty(globalThis, 'ClipboardItem', original));
    }
    if (mode === 'throw-cut') clipboard.write.mockImplementation(() => { throw denied; });
    if (mode === 'deny-cut') clipboard.write.mockRejectedValue(denied);
    if (mode === 'deny-copy') replaceClipboard('writeText', mock(async () => { throw denied; }));
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: mode === 'deny-copy' ? 'c' : 'x', ctrlKey: true });
    await advance();
    expect(view.getByTestId('xlsx-input-refusal').textContent).toMatch(/clipboard|permission/i);
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    expect(host.replay).not.toHaveBeenCalled();
    expect(api.failure).toBeNull();
    reviewEdit(view, 'still editable');
    await advance();
    expect(host.cells.get('0:0:0')).toBe('still editable');
  });
}

it('renders target-changed and gesture-active command refusals', async () => {
  const host = harness();
  host.charts.push({ id: 'chart', label: 'Chart', rect: { x: 192, y: 96, w: 192, h: 96 },
    clip: { x: 192, y: 96, w: 192, h: 96 }, movable: true, resizable: false });
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
  await opened();
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'b', ctrlKey: true });
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
  await advance();
  expect(view.getByTestId('xlsx-input-refusal').textContent).toMatch(/selection changed/i);
  expect(host.peerMethods.patchRangeStyle).not.toHaveBeenCalled();
  fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
  expect(view.getByTestId('xlsx-chart-selection').getAttribute('data-chart-id')).toBe('chart');
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true });
  await advance();
  expect(view.getByTestId('xlsx-input-refusal').textContent).toBe('Finish moving the chart first.');
  expect(host.editMethods.save).not.toHaveBeenCalled();
  expect(api.failure).toBeNull();
  fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
  fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 8, clientY: 8, button: 0 });
  reviewEdit(view, 'after refusal');
  await advance();
  expect(host.cells.get('0:0:0')).toBe('after refusal');
});

it('refuses Ctrl+S during an active chart resize as it does during a chart drag', async () => {
  const host = harness();
  host.charts.push({ id: 'chart', label: 'Chart', rect: { x: 192, y: 96, w: 192, h: 96 },
    clip: { x: 192, y: 96, w: 192, h: 96 }, movable: true, resizable: true });
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
  await opened();
  fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
  fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
  const southEast = view.getAllByTestId('xlsx-chart-resize-handle')
    .find((handle) => handle.getAttribute('data-handle') === 'se')!;
  fireEvent.pointerDown(southEast, { pointerId: 1, clientX: 384, clientY: 192, button: 0 });
  fireEvent.pointerMove(window, { pointerId: 1, clientX: 404, clientY: 202 });
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true });
  await advance();
  expect(view.getByTestId('xlsx-input-refusal').textContent).toBe('Finish moving the chart first.');
  expect(host.editMethods.save).not.toHaveBeenCalled();
  expect(api.failure).toBeNull();
  fireEvent.pointerUp(window, { pointerId: 1, clientX: 404, clientY: 202, button: 0 });
  await advance();
  expect(host.editMethods.resizeChart.mock.calls).toEqual([
    [0, 'chart', { left: 0, top: 0, right: 20, bottom: 10 }],
  ]);
});

for (const route of ['cut', 'bold'] as const) {
  for (const barrier of ['flush', 'save'] as const) {
    it(`rejects covering flush and save when an admitted mutation was refused (${route}, ${barrier})`, async () => {
      const host = harness();
      const clipboard = promisedClipboard();
      clipboard.write.mockRejectedValue(new DOMException('Clipboard denied', 'NotAllowedError'));
      let api!: XlsxWorkerEditorApi;
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
      await opened();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: route === 'cut' ? 'x' : 'b', ctrlKey: true });
      if (route === 'bold') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
      let covering!: Promise<unknown>;
      act(() => { covering = api[barrier](); void covering.catch(() => {}); });
      await advance();
      await expect(covering).rejects.toBeInstanceOf(Error);
      expect(view.getByTestId('xlsx-input-refusal')).toBeTruthy();
      expect(host.editMethods.editCells).not.toHaveBeenCalled();
      expect(host.peerMethods.patchRangeStyle).not.toHaveBeenCalled();
      expect(host.editMethods.save).not.toHaveBeenCalled();
      expect(api.failure).toBeNull();
    });
  }
}

it('recovers an applied plugin batch after post-commit publication failure', async () => {
  const host = harness(true);
  let context!: XlsxPluginContext<null>;
  let api!: XlsxWorkerEditorApi;
  const plugin = defineXlsxPlugin({ id: 'recover-batch', createState: () => null, initialize(value) { context = value; } });
  render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} plugins={[plugin]}
    pluginGrants={{ 'recover-batch': { document: 'write', editBatches: true } }} onReady={(value) => { api = value; }} />);
  await opened();
  await waitFor(() => expect(context).toBeTruthy());
  const publication = spyOn(host.peerMethods, 'listProposals').mockImplementationOnce(() => { throw new Error('Publication failed'); });
  restorers.push(() => publication.mockRestore());
  let pending!: Promise<unknown>;
  act(() => {
    void context.run(async (current) => { await current.edits!.applyEdits(reviewBatch('plugin')); });
    pending = api.editCellAsync(0, 0, 1, 'later host');
    void pending.catch(() => {});
  });
  await advance();
  await expect(pending).rejects.toThrow('Publication failed');
  const saved = await api.recoverySave();
  expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([['0:0:0', 'plugin'], ['0:0:1', 'later host']]);
  expect(host.peerMethods.applyEdits).toHaveBeenCalledTimes(1);
  expect(host.peerMethods.applyEdits.mock.calls[0][0].expectVersion).toBe('v1');
  expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
});

for (const pending of ['read', 'write'] as const) {
  it(`recovers accepted edits with pending plugin operations after plugin shutdown (${pending})`, async () => {
    const host = harness(true);
    let context!: XlsxPluginContext<null>;
    let api!: XlsxWorkerEditorApi;
    let stopped = false;
    const plugin = defineXlsxPlugin({ id: 'pending-plugin', createState: () => null,
      initialize(value) { context = value; value.onCleanup(() => { stopped = true; }); } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} plugins={[plugin]}
      pluginGrants={{ 'pending-plugin': { document: 'write', editBatches: true } }} onReady={(value) => { api = value; }} />);
    await opened();
    await waitFor(() => expect(context).toBeTruthy());
    reviewEdit(view, 'accepted');
    act(() => { void context.run(async (current) => {
      if (pending === 'read') await current.read.readCells({ ranges: [] });
      else await current.edits!.applyEdits({ ...reviewBatch('plugin', 'v2'), steps: reviewBatch('plugin').steps.map(({ expect: _expect, ...step }) => step) });
    }); });
    act(() => host.fail());
    await waitFor(() => expect(stopped).toBe(true));
    const saved = await api.recoverySave();
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([['0:0:0', pending === 'read' ? 'accepted' : 'plugin']]);
    expect(host.peerMethods.editCell).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.applyEdits).toHaveBeenCalledTimes(pending === 'write' ? 1 : 0);
    expect(host.peerMethods.readCells).not.toHaveBeenCalled();
    expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
  });
}

for (const route of ['plugin', 'host'] as const) {
  it(`refuses a retained stale-version batch and recovers valid edits around it (${route})`, async () => {
    const host = harness(true);
    let context!: XlsxPluginContext<null>;
    let api!: XlsxWorkerEditorApi;
    const plugin = defineXlsxPlugin({ id: 'stale-plugin', createState: () => null, initialize(value) { context = value; } });
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} plugins={[plugin]}
      pluginGrants={{ 'stale-plugin': { document: 'write', editBatches: true } }} onReady={(value) => { api = value; }} />);
    await opened();
    await api.whenHydrated();
    await waitFor(() => expect(context).toBeTruthy());
    const request = { ...reviewBatch('refused', host.peer.version()),
      steps: reviewBatch('refused').steps.map(({ expect: _expect, ...step }) => step) };
    reviewEdit(view, 'before refusal');
    act(() => {
      if (route === 'plugin') void context.run(async (current) => { await current.edits!.applyEdits(request); });
      else void api.applyEdits(request).catch(() => {});
    });
    act(() => { void api.editCellAsync(0, 0, 1, 'after refusal').catch(() => {}); host.fail(); });
    const saved = await api.recoverySave();
    expect(saved.recovery).toBe(true);
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([
      ['0:0:0', 'before refusal'], ['0:0:1', 'after refusal'],
    ]);
    expect(view.getByTestId('xlsx-input-refusal').textContent).toMatch(/version|refused/i);
    expect(host.peerMethods.applyEdits).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'before refusal'], [0, 0, 1, 'after refusal']]);
    expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
  });
}

it('keeps refused nonmutating commands out of mutation recovery', async () => {
  const host = harness(true);
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  const print = spyOn(window, 'print').mockImplementation(() => {});
  restorers.push(() => print.mockRestore());
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
  await opened();
  let requests!: Promise<unknown>[];
  act(() => {
    requests = [api.commands.execute('print', null), api.commands.execute('exportPng', null), api.commands.execute('bold', null)];
    void api.editCellAsync(0, 0, 1, 'valid').catch(() => {});
    api.clearSelection();
    host.fail();
  });
  await Promise.all(requests);
  await act(async () => hydration.resolve(host.peer));
  const saved = await api.recoverySave();
  expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toContainEqual(['0:0:1', 'valid']);
  expect(print).not.toHaveBeenCalled();
  expect(view.getByTestId('xlsx-input-refusal')).toBeTruthy();
  expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
});

it('keeps the workbook editable and saveable after clipboard permission denial', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
  await opened();
  reviewEdit(view, 'valid');
  await advance();
  replaceClipboard('readText', mock(async () => { throw new DOMException('Paste denied', 'NotAllowedError'); }));
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
  await advance();
  expect(view.getByTestId('xlsx-input-refusal').textContent).toContain('Paste denied');
  expect(view.queryByTestId('xlsx-error')).toBeNull();
  expect(api.failure).toBeNull();
  expect(host.cells.get('0:0:0')).toBe('valid');
  const save = api.save();
  await advance();
  expect(await save).toEqual(new Uint8Array([0]));
  expect(host.session.save).toHaveBeenCalledTimes(1);
  expect(host.peerMethods.save).not.toHaveBeenCalled();
});

for (const invalid of ['text', 'formula', 'sheet', 'cell'] as const) {
  it(`preserves valid edits after rejected cell input (${invalid})`, async () => {
    const host = harness(true);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
    await opened();
    reviewEdit(view, 'valid');
    await advance();
    const rejected = api.editCellAsync(invalid === 'sheet' ? 99 : 0, invalid === 'cell' ? -1 : 0, 1,
      invalid === 'formula' ? `=${'1+'.repeat(17000)}1` : invalid === 'text' ? 'x'.repeat(32768) : 'bad target');
    void rejected.catch(() => {});
    await advance();
    await expect(rejected).rejects.toBeInstanceOf(Error);
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(view.getByTestId('xlsx-input-refusal')).toBeTruthy();
    expect(api.failure).toBeNull();
    expect(host.cells.get('0:0:0')).toBe('valid');
    expect(host.peerMethods.editCell).toHaveBeenCalledTimes(invalid === 'formula' ? 2 : 1);
    expect(host.preview).not.toHaveBeenCalled();
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(host.replay.mock.calls[0][0].op).toMatchObject({ method: 'editCell', args: [0, 0, 0, 'valid'] });
    const corrected = api.editCellAsync(0, 0, 1, 'corrected');
    await advance();
    await corrected;
    act(() => host.fail());
    const saved = await api.recoverySave();
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([['0:0:0', 'valid'], ['0:0:1', 'corrected']]);
  });
}

for (const source of ['cell', 'formula'] as const) {
  it(`recovers accepted IME text when worker failure ends composition (${source})`, async () => {
    const host = harness(true);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
    await opened();
    if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = source === 'cell' ? view.getByTestId('xlsx-cell-editor') : view.getByTestId('xlsx-formula-input');
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '日本語' } });
    let dependent!: Promise<EditResult | null>;
    act(() => { dependent = api.editCellAsync(0, 0, 1, 'dependent'); void dependent.catch(() => {}); host.fail(); });
    await expect(dependent).rejects.toBeInstanceOf(SessionFailure);
    const saved = await api.recoverySave();
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([['0:0:0', '日本語'], ['0:0:1', 'dependent']]);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, '日本語'], [0, 0, 1, 'dependent']]);
  });
}

it('restores an accepted preview after a later host batch is refused', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const worker = deferred<xlsx.WorkbookFrame>();
  host.sessionMethods.frame.mockReturnValue(worker.promise);
  reviewEdit(view, 'accepted preview');
  await advance();
  const rejected = api.applyEdits(reviewBatch('refused preview', 'stale'));
  await advance();
  expect(await rejected).toMatchObject({ ok: false });
  expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('accepted preview');
  expect(host.cells.get('0:0:0')).toBe('accepted preview');
  expect(host.attached!.sentSequence).toBe(1);
  expect(api.failure).toBeNull();
  const [viewport] = host.sessionMethods.frame.mock.calls[host.sessionMethods.frame.mock.calls.length - 1]!;
  await act(async () => worker.resolve({ sheet: 0, viewport, version: 'v2', epoch: 1, sequence: 1,
    displayList: { width: 800, height: 600, commands: [{ op: 'text', text: 'worker:accepted preview',
      x: 8, y: 18, fontSize: 11, color: '#000000' }] } }));
  await advance();
  expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
});

it('recovers on the first attempt with a pending failed flush', async () => {
  const host = harness(true);
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
  await opened();
  reviewEdit(view, 'accepted');
  const flush = api.flush();
  void flush.catch(() => {});
  act(() => host.fail());
  await expect(flush).rejects.toBeInstanceOf(SessionFailure);
  await act(async () => hydration.resolve(host.peer));
  const saved = await api.recoverySave();
  expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([['0:0:0', 'accepted']]);
  expect(host.peerMethods.editCell).toHaveBeenCalledTimes(1);
  expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
  expect(host.session.save).not.toHaveBeenCalled();
});

for (const route of ['paste', 'cut', 'delete', 'host', 'bulk', 'formula-save', 'formula-navigation'] as const) {
  it(`paints every accepted pre-hydration cell edit before hydration resolves (${route})`, async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    replaceClipboard('readText', mock(async () => 'pasted'));
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
    await opened();
    let accepted: Promise<unknown> | undefined;
    if (route === 'cut') { promisedClipboard(); fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true }); }
    else if (route === 'paste') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
    else if (route === 'delete') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'Delete' });
    else if (route === 'host') act(() => { accepted = api.editCellAsync(0, 0, 0, 'host'); });
    else if (route === 'bulk') act(() => { accepted = api.applyEdits(reviewBatch('plugin')); });
    else {
      fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: '=24' } });
      act(() => { accepted = route === 'formula-save' ? api.save() : api.selectCellsAsync(1, xlsx.selectionAt({ row: 0, col: 0 })); });
    }
    await advance();
    const expected = route === 'delete' || route === 'cut' ? '' : route === 'paste' ? 'pasted' : route === 'host' ? 'host' : route === 'bulk' ? 'plugin' : '=24';
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe(expected);
    expect(host.preview).toHaveBeenCalled();
    expect(painted.some((list) => list.commands.some((cmd) => cmd.op === 'text' && cmd.text === `preview:${expected}`))).toBe(true);
    expect(api.hydrated).toBe(false);
    expect(host.editMethods.editCell).not.toHaveBeenCalled();
    expect(host.editMethods.editCells).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    await accepted;
    expect(host.cells.get('0:0:0')).toBe(expected);
  });
}

for (const preceding of [false, true]) {
  it(`previews the resolved untouched F2 value before hydration (${preceding ? 'accepted input' : 'snapshot'})`, async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    const prefill = deferred<xlsx.WorkbookCellInputs>();
    host.hydrate.mockReturnValue(hydration.promise);
    host.sessionMethods.cellInputs.mockReturnValue(prefill.promise);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    if (preceding) {
      reviewEdit(view, 'new');
      await advance();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    }
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe(preceding ? 'new' : 'initial');
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(host.cells.get('0:0:0')).toBe(preceding ? 'new' : 'initial');
    await act(async () => prefill.resolve({ sheet: 0, version: 'v1', cells: [[{ a1: 'A1', input: 'initial', isFormula: false }]] }));
    expect(host.cells.get('0:0:0')).toBe(preceding ? 'new' : 'initial');
  });
}

it('resolves an untouched F2 preview before preparing a later host edit', async () => {
  const host = harness();
  const hydration = deferred<WorkbookHandle>();
  const snapshot = deferred<string>();
  host.hydrate.mockReturnValue(hydration.promise);
  workbookSessionInternals.get(host.session)!.cellInput = () => snapshot.promise;
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
  fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
  const later = api.editCellAsync(0, 0, 0, 'later');
  await act(async () => snapshot.resolve('initial'));
  await advance();
  expect(host.preview.mock.calls[0][2]).toMatchObject([{ method: 'editCell', args: [0, 0, 0, 'initial'] }]);
  expect(host.preview.mock.calls[host.preview.mock.calls.length - 1]![2]).toMatchObject([{ method: 'editCell', args: [0, 0, 0, 'later'] }]);
  expect(host.editMethods.editCell).not.toHaveBeenCalled();
  await act(async () => hydration.resolve(host.peer));
  await advance();
  await later;
  expect(host.cells.get('0:0:0')).toBe('later');
  expect(host.editMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'later']]);
});

for (const route of ['cell', 'formula', 'host'] as const) {
  it(`captures a ready operation once without preview and retires its draft after the covering frame (${route})`, async () => {
    const host = harness(true);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
    await opened();
    expect(api.hydrated).toBe(true);
    const operations = workbookEditPeerInternals.get(host.attached!)!;
    const applying = spyOn(operations, 'applyQueuedOp');
    const clock = spyOn(Date, 'now').mockReturnValue(1_750_000_000_000);
    const setting = spyOn(host.peer, 'setCalculationContext');
    const entropy = spyOn(globalThis.crypto, 'getRandomValues');
    const requestFrame = host.sessionMethods.frame.getMockImplementation()!;
    const adoption = deferred<void>();
    host.sessionMethods.frame.mockImplementation(async (viewport, options) => {
      await adoption.promise;
      return requestFrame(viewport, options);
    });
    const input = '=NOW()+RAND()';
    let pending: Promise<EditResult | null> | undefined;
    try {
      if (route === 'cell') reviewEdit(view, input);
      else if (route === 'formula') {
        fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: input } });
        fireEvent.keyDown(view.getByTestId('xlsx-formula-input'), { key: 'Enter' });
      } else act(() => { pending = api.editCellAsync(0, 0, 0, input); });
      await act(async () => {});
      expect(host.preview).not.toHaveBeenCalled();
      expect(applying).toHaveBeenCalledTimes(1);
      const op = applying.mock.calls[0][0];
      if (!op.calculation) throw new Error('Missing operation calculation context');
      const calculation = structuredClone(op.calculation);
      const seed = op.calculation.randSeed;
      const captured = structuredClone(op);
      expect(op.method).toBe('editCell');
      expect(op.args).toEqual([0, 0, 0, input]);
      expect(op.calculation.nowSerial).toBe(
        (1_750_000_000_000 - new Date(1_750_000_000_000).getTimezoneOffset() * 60_000) / 86_400_000 + 25_569
      );
      expect(Number.isInteger(seed)).toBe(true);
      expect(seed).toBeGreaterThanOrEqual(0);
      expect(seed).toBeLessThanOrEqual(0xffff_ffff);
      expect(entropy).toHaveBeenCalledTimes(1);
      const words = entropy.mock.calls[0][0];
      if (!(words instanceof Uint32Array)) throw new Error('Missing u32 calculation seed');
      expect(seed).toBe(words[0]);
      expect(host.replay).toHaveBeenCalledTimes(1);
      expect(host.replay.mock.calls[0][0]).toEqual({ sequence: 1, op, calculation });
      expect(setting.mock.calls).toEqual([[calculation]]);
      expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, input]]);
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe(input);
      expect(host.peerMethods.displayList).not.toHaveBeenCalled();
      expect(host.peerMethods.save).not.toHaveBeenCalled();
      expect(host.session.save).not.toHaveBeenCalled();
      clock.mockReturnValue(1_760_000_000_000);
      await advance();
      await pending;
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe(input);
      expect(host.replay).toHaveBeenCalledTimes(1);
      await act(async () => adoption.resolve());
      await advance();
      expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
      expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('1');
      expect(host.preview).not.toHaveBeenCalled();
      expect(applying).toHaveBeenCalledTimes(1);
      expect(entropy).toHaveBeenCalledTimes(1);
      expect(setting.mock.calls).toEqual([[calculation]]);
      expect(applying.mock.calls[0][0]).toBe(op);
      expect(op).toEqual(captured);
      expect(op.calculation).toEqual(calculation);
      expect(host.replay.mock.calls[0][0].calculation).toEqual(calculation);
      expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    } finally {
      try {
        await act(async () => adoption.resolve());
        await advance();
        await pending;
      } finally {
        entropy.mockRestore();
        setting.mockRestore();
        clock.mockRestore();
        applying.mockRestore();
      }
    }
  });
}

it('retires an unchanged ready draft without preview, mutation or replay', async () => {
  const host = harness(true);
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
  await opened();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (viewport, options) => {
    await adoption.promise;
    return frame(viewport, options);
  });
  try {
    reviewEdit(view, 'initial');
    await act(async () => {});
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('initial');
    expect(host.preview).not.toHaveBeenCalled();
    expect(host.peerMethods.editCell).not.toHaveBeenCalled();
    expect(host.peerMethods.setCalculationContext).not.toHaveBeenCalled();
    expect(host.replay).not.toHaveBeenCalled();
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('initial');
    await act(async () => adoption.resolve());
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(host.attached!.sentSequence).toBe(0);
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  } finally {
    await act(async () => adoption.resolve());
    await advance();
  }
});

it('discards a refused ready draft and keeps the preceding draft until its worker frame', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (viewport, options) => {
    await adoption.promise;
    return frame(viewport, options);
  });
  try {
    reviewEdit(view, 'accepted');
    await act(async () => {});
    host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid cell input'); });
    reviewEdit(view, 'refused');
    await act(async () => {});
    expect(host.preview).not.toHaveBeenCalled();
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(host.replay.mock.calls[0][0].op).toMatchObject({ method: 'editCell', args: [0, 0, 0, 'accepted'] });
    expect(host.attached!.sentSequence).toBe(1);
    expect(api.failure).toBeNull();
    expect(view.getByTestId('xlsx-input-refusal').textContent).toContain('Invalid cell input');
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('refused');
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('accepted');
    expect(host.cells.get('0:0:0')).toBe('accepted');
    expect(host.cells.get('0:1:0')).toBeUndefined();
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('accepted');
    await act(async () => adoption.resolve());
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('refused');
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  } finally {
    await act(async () => adoption.resolve());
    await advance();
  }
});

for (const route of ['host', 'clipboard'] as const) {
  it(`repairs a refused bulk predecessor before a same-cell UI refusal (${route})`, async () => {
    const host = harness(true);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    const writes = deferred<void>();
    const adoption = deferred<void>();
    const frame = host.sessionMethods.frame.getMockImplementation()!;
    host.sessionMethods.frame.mockImplementation(async (...args) => {
      await adoption.promise;
      return frame(...args);
    });
    const col = route === 'host' ? 0 : 1;
    const originalRead = Object.getOwnPropertyDescriptor(navigator.clipboard, 'readText');
    const reading = mock(async () => '=batchFirstRefused()\t=hostRefused()');
    const flush = spyOn(host.attached!, 'flush');
    let blocked: Promise<void> | undefined;
    let refused: Promise<unknown> | undefined;
    try {
      await act(async () => { await api.editCellAsync(0, 0, col, 'accepted'); });
      await advance();
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('accepted');
      flush.mockReturnValue(writes.promise);
      act(() => { blocked = api.flush(); });
      await act(async () => {});
      expect(flush).toHaveBeenCalledTimes(1);
      if (route === 'host') {
        host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid host formula'); });
        act(() => { refused = api.editCellAsync(0, 0, 0, '=hostRefused()').catch((error) => error); });
      } else {
        host.peerMethods.editCells.mockImplementationOnce(() => { throw new RangeError('Invalid clipboard formula'); });
        Object.defineProperty(navigator.clipboard, 'readText', { configurable: true, value: reading });
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      }
      await act(async () => {});
      expect(view.getByTestId('xlsx-commit-preview').textContent)
        .toBe(route === 'host' ? '=hostRefused()' : '=batchFirstRefused()');
      if (route === 'clipboard') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
      host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid UI formula'); });
      reviewEdit(view, '=uiRefused()');
      await act(async () => {});
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('=uiRefused()');
      expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, col, 'accepted']]);
      expect(host.peerMethods.editCells).not.toHaveBeenCalled();
      await act(async () => writes.resolve());
      await advance();
      await blocked;
      if (route === 'host') expect(await refused).toBeInstanceOf(RangeError);
      else {
        expect(reading).toHaveBeenCalledTimes(1);
        expect(host.peerMethods.editCells.mock.calls).toEqual([[0, [
          { row: 0, col: 0, input: '=batchFirstRefused()' },
          { row: 0, col: 1, input: '=hostRefused()' },
        ]]]);
      }
      expect(host.peerMethods.editCell.mock.calls).toEqual(route === 'host' ? [
        [0, 0, 0, 'accepted'], [0, 0, 0, '=hostRefused()'], [0, 0, 0, '=uiRefused()'],
      ] : [[0, 0, 1, 'accepted'], [0, 0, 1, '=uiRefused()']]);
      expect(api.failure).toBeNull();
      expect(view.getByTestId('xlsx-input-refusal').textContent).toContain('Invalid UI formula');
      expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('=uiRefused()');
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('accepted');
      expect(host.cells.get(`0:0:${col}`)).toBe('accepted');
      if (route === 'clipboard') expect(host.cells.get('0:0:0')).toBe('initial');
      expect(host.replay).toHaveBeenCalledTimes(1);
      expect(host.replay.mock.calls[0][0].op.args).toEqual([0, 0, col, 'accepted']);
      expect(host.attached!.sentSequence).toBe(1);
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('accepted');
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      await advance();
      await act(async () => { await api.flush(); });
      expect(host.peerMethods.editCell).toHaveBeenCalledTimes(route === 'host' ? 3 : 2);
      expect(host.replay).toHaveBeenCalledTimes(1);
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('accepted');
      await act(async () => adoption.resolve());
      await advance();
      expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
      expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('1');
      expect(host.preview).not.toHaveBeenCalled();
      expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    } finally {
      try {
        await act(async () => { writes.resolve(); adoption.resolve(); });
        await advance();
        await blocked;
        await refused;
      } finally {
        flush.mockRestore();
        host.sessionMethods.frame.mockImplementation(frame);
        if (originalRead) Object.defineProperty(navigator.clipboard, 'readText', originalRead);
        else Reflect.deleteProperty(navigator.clipboard, 'readText');
      }
    }
  });
}

it('keeps a mixed batch preview cleared after an earlier UI refusal until frame adoption', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const writes = deferred<void>();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (...args) => {
    await adoption.promise;
    return frame(...args);
  });
  const flush = spyOn(host.attached!, 'flush');
  let blocked: Promise<void> | undefined;
  let batch: ReturnType<XlsxWorkerEditorApi['applyEdits']> | undefined;
  try {
    await act(async () => { await api.editCellAsync(0, 0, 0, 'accepted'); });
    await advance();
    expect(host.attached!.acknowledgedSequence).toBe(1);
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('accepted');
    flush.mockReturnValue(writes.promise);
    act(() => { blocked = api.flush(); });
    await act(async () => {});
    expect(flush).toHaveBeenCalledTimes(1);
    host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid UI formula'); });
    reviewEdit(view, '=uiRefused()');
    await act(async () => {});
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('=uiRefused()');
    const initial = reviewBatch('batch', host.peer.version());
    const request: XlsxEditRequest = { ...initial, steps: [...initial.steps.map(({ expect: _expect, ...step }) => step),
      { op: 'setFormulas', target: { sheetId: 'sheet:0',
        range: { kind: 'rowCol', start: { row: 0, col: 1 }, end: { row: 0, col: 1 } } }, formulas: [['24']] }] };
    act(() => { batch = api.applyEdits(request); });
    await act(async () => {});
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'accepted']]);
    expect(host.peerMethods.applyEdits).not.toHaveBeenCalled();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    await act(async () => writes.resolve());
    await advance();
    await blocked;
    expect(await batch).toMatchObject({ ok: true, applied: true });
    expect(host.peerMethods.applyEdits).toHaveBeenCalledWith(request);
    expect(host.peerMethods.editCell.mock.calls).toEqual([
      [0, 0, 0, 'accepted'], [0, 0, 0, '=uiRefused()'],
    ]);
    expect(api.failure).toBeNull();
    expect(view.getByTestId('xlsx-input-refusal').textContent).toContain('Invalid UI formula');
    expect(host.cells.get('0:0:0')).toBe('batch');
    expect(host.attached!.acknowledgedSequence).toBe(2);
    expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('0');
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    await act(async () => adoption.resolve());
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('2');
    expect(painted[painted.length - 1].commands.some((command) =>
      command.op === 'text' && command.text === 'worker:batch')).toBe(true);
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
    expect(api.cell(0, 0, 0)?.input).toBe('batch');
  } finally {
    try {
      await act(async () => { writes.resolve(); adoption.resolve(); });
      await advance();
      await Promise.all([blocked, batch]);
    } finally {
      flush.mockRestore();
      host.sessionMethods.frame.mockImplementation(frame);
    }
  }
});

it('unlinks two refused host predecessors before a same-cell UI refusal', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const writes = deferred<void>();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (...args) => {
    await adoption.promise;
    return frame(...args);
  });
  const flush = spyOn(host.attached!, 'flush');
  let blocked: Promise<void> | undefined;
  let first: Promise<unknown> | undefined;
  let second: Promise<unknown> | undefined;
  try {
    await act(async () => { await api.editCellAsync(0, 0, 0, 'P'); });
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('P');
    flush.mockReturnValue(writes.promise);
    act(() => { blocked = api.flush(); });
    await act(async () => {});
    expect(flush).toHaveBeenCalledTimes(1);
    const h1 = new RangeError('Invalid H1 formula');
    const h2 = new RangeError('Invalid H2 formula');
    host.peerMethods.editCell.mockImplementationOnce(() => { throw h1; });
    host.peerMethods.editCell.mockImplementationOnce(() => { throw h2; });
    host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid R formula'); });
    act(() => { first = api.editCellAsync(0, 0, 0, '=H1()').catch((error) => error); });
    await act(async () => {});
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('=H1()');
    act(() => { second = api.editCellAsync(0, 0, 0, '=H2()').catch((error) => error); });
    await act(async () => {});
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('=H2()');
    reviewEdit(view, '=R()');
    await act(async () => {});
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('=R()');
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'P']]);
    await act(async () => writes.resolve());
    await advance();
    await blocked;
    expect(await first).toBe(h1);
    expect(await second).toBe(h2);
    expect(host.peerMethods.editCell.mock.calls).toEqual([
      [0, 0, 0, 'P'], [0, 0, 0, '=H1()'], [0, 0, 0, '=H2()'], [0, 0, 0, '=R()'],
    ]);
    expect(api.failure).toBeNull();
    expect(view.getByTestId('xlsx-input-refusal').textContent).toContain('Invalid R formula');
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('P');
    expect(host.cells.get('0:0:0')).toBe('P');
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(host.replay.mock.calls[0][0].op.args).toEqual([0, 0, 0, 'P']);
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('P');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    await act(async () => { await api.flush(); });
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('P');
    expect(host.peerMethods.editCell).toHaveBeenCalledTimes(4);
    expect(host.replay).toHaveBeenCalledTimes(1);
    await act(async () => adoption.resolve());
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('1');
    await act(async () => { await api.flush(); });
    expect(host.peerMethods.editCell).toHaveBeenCalledTimes(4);
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(host.preview).not.toHaveBeenCalled();
  } finally {
    try {
      await act(async () => { writes.resolve(); adoption.resolve(); });
      await advance();
      await Promise.all([blocked, first, second]);
    } finally {
      flush.mockRestore();
      host.sessionMethods.frame.mockImplementation(frame);
    }
  }
});

it('acknowledges dependent host edits with RAF suspended before a later frame failure', async () => {
  const host = harness(true);
  const failure = new Error('Host predecessor publication failed');
  const errors = mock((_error: Error) => {});
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onError={errors} onReady={(value) => { api = value; }} />);
  await opened();
  const publication = deferred<xlsx.WorkbookFrame>();
  let suspended: { mockRestore(): void } | undefined;
  let retained: Promise<EditResult | null> | undefined;
  try {
    await act(async () => { expect((await api.editCellAsync(0, 0, 0, 'first'))?.applied).toBe(true); });
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('first');
    const initialFrames = host.sessionMethods.frame.mock.calls.length;
    host.sessionMethods.frame.mockReturnValueOnce(publication.promise);
    await tick();
    const frames = host.sessionMethods.frame.mock.calls.length;
    expect(frames).toBe(initialFrames + 1);
    const count = painted.length;
    suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
    let settled = false;
    act(() => {
      retained = api.editCellAsync(0, 0, 1, 'retained');
      void retained.then(() => { settled = true; }, () => { settled = true; });
    });
    await act(async () => {});
    expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames);
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('retained');
    expect(settled).toBe(true);
    await expect(retained!).resolves.toMatchObject({ applied: true });
    await act(async () => publication.reject(failure));
    await expect(retained!).resolves.toMatchObject({ applied: true });
    expect(api.failure).toBe(failure);
    expect(host.session.failure).toBeUndefined();
    expect(host.attached!.state).toBe('failed');
    expect(errors).toHaveBeenCalledTimes(1);
    expect(suspended).toHaveBeenCalled();
    expect(painted).toHaveLength(count);
    await expect(api.flush()).rejects.toBe(failure);
    await expect(api.save()).rejects.toBe(failure);
    const replays = host.replay.mock.calls.length;
    let saved!: { bytes: Uint8Array; recovery: true };
    await act(async () => { saved = await api.recoverySave(); });
    expect(saved.recovery).toBe(true);
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([
      ['0:0:0', 'first'], ['0:0:1', 'retained'],
    ]);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'first'], [0, 0, 1, 'retained']]);
    expect(host.replay).toHaveBeenCalledTimes(replays);
    expect(host.session.save).not.toHaveBeenCalled();
    expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
  } finally {
    await act(async () => publication.reject(failure));
    await retained?.catch(() => {});
    suspended?.mockRestore();
    await advance();
  }
});

it('rejects pending dependent edits on retirement while a predecessor acknowledgement is blocked', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const publication = deferred<xlsx.WorkbookFrame>();
  const acknowledged = deferred<WorkbookReplayReply>();
  void publication.promise.catch(() => {});
  let suspended: { mockRestore(): void } | undefined;
  let dependent: Promise<unknown> | undefined;
  let following: Promise<unknown> | undefined;
  try {
    await act(async () => { await api.editCellAsync(0, 0, 0, 'P'); });
    const frames = host.sessionMethods.frame.mock.calls.length;
    host.sessionMethods.frame.mockReturnValueOnce(publication.promise);
    await tick();
    expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames + 1);
    suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
    host.replay.mockReturnValueOnce(acknowledged.promise);
    let settled = false;
    act(() => {
      dependent = api.editCellAsync(0, 0, 1, 'H').catch((error) => error);
      following = api.editCellAsync(0, 0, 2, 'I').catch((error) => error);
      void dependent.then(() => { settled = true; });
    });
    await act(async () => {});
    expect(settled).toBe(false);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'P'], [0, 0, 1, 'H']]);
    await act(async () => view.unmount());
    expect(await dependent).toMatchObject({ code: 'document-replaced' });
    expect(await following).toMatchObject({ code: 'document-replaced' });
    expect(host.session.dispose).not.toHaveBeenCalled();
    await act(async () => acknowledged.resolve({ sequence: 2, revision: 2, version: 2, result: undefined }));
    await waitFor(() => expect(host.session.dispose).toHaveBeenCalledTimes(1));
    expect(host.peerMethods.dispose).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'P'], [0, 0, 1, 'H'], [0, 0, 2, 'I']]);
    expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames + 1);
    expect(api.failure).toBeNull();
  } finally {
    await act(async () => { acknowledged.resolve({ sequence: 2, revision: 2, version: 2, result: undefined }); view.unmount(); });
    await act(async () => publication.reject(new Error('Retired publication')));
    await Promise.all([dependent, following]);
    suspended?.mockRestore();
    await advance();
  }
});

it('acknowledges dependent host edits before an obsolete viewport frame rejects', async () => {
  const host = harness(true);
  const errors = mock((_error: Error) => {});
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onError={errors} onReady={(value) => { api = value; }} />);
  await opened();
  const publication = deferred<xlsx.WorkbookFrame>();
  void publication.promise.catch(() => {});
  let suspended: { mockRestore(): void } | undefined;
  let dependent: Promise<EditResult | null> | undefined;
  try {
    const scroll = view.getByTestId('xlsx-scroll');
    const frames = host.sessionMethods.frame.mock.calls.length;
    host.sessionMethods.frame.mockReturnValueOnce(publication.promise);
    fireEvent.scroll(scroll);
    await tick();
    expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames + 1);
    scroll.scrollLeft = 160;
    fireEvent.scroll(scroll);
    suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
    await act(async () => { expect((await api.editCellAsync(0, 0, 0, 'P'))?.applied).toBe(true); });
    let settled = false;
    act(() => {
      dependent = api.editCellAsync(0, 0, 1, 'H');
      void dependent.then(() => { settled = true; }, () => { settled = true; });
    });
    await act(async () => {});
    expect(settled).toBe(true);
    const count = painted.length;
    await act(async () => publication.reject(new Error('Old viewport frame failed')));
    await act(async () => { expect((await dependent)?.applied).toBe(true); });
    expect(api.failure).toBeNull();
    expect(host.attached!.state).toBe('ready');
    expect(errors).not.toHaveBeenCalled();
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'P'], [0, 0, 1, 'H']]);
    expect(host.replay.mock.calls.map(([envelope]) => envelope.op.args)).toEqual([[0, 0, 0, 'P'], [0, 0, 1, 'H']]);
    expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames + 1);
    expect(painted).toHaveLength(count);
    suspended.mockRestore();
    suspended = undefined;
    await advance();
    expect(host.sessionMethods.frame.mock.calls[frames + 1][0].x).toBe(160);
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
  } finally {
    await act(async () => publication.reject(new Error('Old viewport frame failed')));
    await dependent?.catch(() => {});
    suspended?.mockRestore();
    await advance();
  }
});

it('fails pending acknowledgements through the session after a real paint error', async () => {
  const host = harness(true);
  const failure = new Error('Current viewport failed');
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const publication = deferred<xlsx.WorkbookFrame>();
  const acknowledged = deferred<WorkbookReplayReply>();
  host.sessionMethods.frame.mockReturnValueOnce(publication.promise);
  fireEvent.scroll(view.getByTestId('xlsx-scroll'));
  await tick();
  const suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
  host.replay.mockReturnValueOnce(acknowledged.promise);
  let applied!: Promise<unknown>;
  let retained!: Promise<unknown>;
  try {
    act(() => {
      applied = api.editCellAsync(0, 0, 0, 'applied').catch((error) => error);
      retained = api.editCellAsync(0, 0, 1, 'retained').catch((error) => error);
    });
    await act(async () => {});
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'applied']]);
    await act(async () => publication.reject(failure));
    expect(await applied).toBe(failure);
    expect(await retained).toBe(failure);
    expect(api.failure).toBe(failure);
    expect(host.attached!.state).toBe('failed');
    let saved!: { bytes: Uint8Array; recovery: true };
    await act(async () => { saved = await api.recoverySave(); });
    expect(JSON.parse(new TextDecoder().decode(saved.bytes))).toEqual([['0:0:0', 'applied'], ['0:0:1', 'retained']]);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'applied'], [0, 0, 1, 'retained']]);
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(host.session.save).not.toHaveBeenCalled();
  } finally {
    await act(async () => acknowledged.resolve({ sequence: 1, revision: 1, version: 1, result: undefined }));
    suspended.mockRestore();
    await advance();
  }
});

it('admits dependent host edits on worker acknowledgements with RAF suspended', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const frames = host.sessionMethods.frame.mock.calls.length;
  const flush = spyOn(host.attached!, 'flush');
  const acknowledged = deferred<WorkbookReplayReply>();
  const suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
  host.replay.mockReturnValueOnce(acknowledged.promise);
  let first!: Promise<EditResult | null>;
  let second!: Promise<EditResult | null>;
  let settled = false;
  try {
    act(() => {
      first = api.editCellAsync(0, 0, 0, 'first');
      second = api.editCellAsync(0, 0, 1, 'second');
      void first.then(() => { settled = true; });
    });
    await act(async () => {});
    expect(settled).toBe(false);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'first']]);
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('second');
    await act(async () => {
      acknowledged.resolve({ sequence: 1, revision: 1, version: 1, result: undefined });
      expect((await first)?.applied).toBe(true);
      expect((await second)?.applied).toBe(true);
    });
    expect(settled).toBe(true);
    expect(host.attached!.acknowledgedSequence).toBe(2);
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'first'], [0, 0, 1, 'second']]);
    expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames);
    expect(flush).not.toHaveBeenCalled();
    expect(host.preview).not.toHaveBeenCalled();
    expect(api.failure).toBeNull();
  } finally {
    await act(async () => acknowledged.resolve({ sequence: 1, revision: 1, version: 1, result: undefined }));
    await Promise.allSettled([first, second]);
    suspended.mockRestore();
    flush.mockRestore();
    await advance();
  }
});

it('flushes and saves hidden-tab bulk edits to different cells without any animation frame', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const workerCells = new Map([['0:0:0', 'initial']]);
  const replay = host.replay.getMockImplementation()!;
  host.replay.mockImplementation(async (envelope) => {
    const reply = await replay(envelope);
    if (envelope.op.method !== 'editCell') throw new Error('Unexpected bulk operation');
    const [sheet, row, col, input] = envelope.op.args;
    workerCells.set(`${sheet}:${row}:${col}`, input);
    return reply;
  });
  host.sessionSave.mockImplementation(async () => new TextEncoder().encode(JSON.stringify([...workerCells])));
  const frames = host.sessionMethods.frame.mock.calls.length;
  const count = painted.length;
  const suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
  const expected = Array.from({ length: 64 }, (_, index): [string, string] => [`0:${Math.floor(index / 8)}:${index % 8}`, `edit-${index}`]);
  try {
    await act(async () => {
      const edits = expected.map(([, input], index) => api.editCellAsync(0, Math.floor(index / 8), index % 8, input));
      const flushing = api.flush();
      const saving = api.save();
      expect((await Promise.all(edits)).every((result) => result?.applied)).toBe(true);
      await flushing;
      const saved = await saving;
      expect(saved).not.toBeNull();
      expect(JSON.parse(new TextDecoder().decode(saved!))).toEqual(expected);
    });
    expect([...host.cells]).toEqual(expected);
    expect(host.attached!.acknowledgedSequence).toBe(64);
    expect(host.replay).toHaveBeenCalledTimes(64);
    expect(host.session.save).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.save).not.toHaveBeenCalled();
    expect(host.preview).not.toHaveBeenCalled();
    expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames);
    expect(painted).toHaveLength(count);
    expect(api.failure).toBeNull();
  } finally {
    suspended.mockRestore();
    await advance();
  }
});

it('applies three sequential dependent host edits without extra flushes or frames while animation frames are suspended', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const frames = host.sessionMethods.frame.mock.calls.length;
  const flush = spyOn(host.attached!, 'flush');
  const suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
  const count = painted.length;
  try {
    for (const input of ['first', 'second', 'third']) {
      await act(async () => { expect((await api.editCellAsync(0, 0, 0, input))?.applied).toBe(true); });
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe(input);
      expect(host.sessionMethods.frame).toHaveBeenCalledTimes(frames);
      expect(flush).not.toHaveBeenCalled();
    }
    expect(host.peerMethods.editCell.mock.calls).toEqual([
      [0, 0, 0, 'first'], [0, 0, 0, 'second'], [0, 0, 0, 'third'],
    ]);
    expect(host.replay.mock.calls.map(([envelope]) => [envelope.sequence, envelope.op.args])).toEqual([
      [1, [0, 0, 0, 'first']], [2, [0, 0, 0, 'second']], [3, [0, 0, 0, 'third']],
    ]);
    expect(host.cells.get('0:0:0')).toBe('third');
    expect(painted).toHaveLength(count);
    expect(api.failure).toBeNull();
  } finally {
    suspended.mockRestore();
    flush.mockRestore();
    await advance();
  }
});

it('prepares dependent ready host edits and resolves flush and save with suspended animation frames', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const originalRaf = globalThis.requestAnimationFrame;
  const suspended = spyOn(globalThis, 'requestAnimationFrame').mockImplementation(() => ++nextAnimation);
  let first: Promise<EditResult | null> | undefined;
  let second: Promise<EditResult | null> | undefined;
  let flushing: Promise<void> | undefined;
  let saving: Promise<Uint8Array | null> | undefined;
  try {
    expect(api.hydrated).toBe(true);
    act(() => { first = api.editCellAsync(0, 0, 0, 'first'); });
    await act(async () => { expect((await first)?.applied).toBe(true); });
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('first');
    const count = painted.length;
    act(() => { second = api.editCellAsync(0, 0, 0, 'second'); });
    await act(async () => { expect((await second)?.applied).toBe(true); });
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('second');
    act(() => { flushing = api.flush(); });
    await act(async () => { await flushing; });
    act(() => { saving = api.save(); });
    await act(async () => { expect(await saving).toEqual(new Uint8Array([0])); });
    expect(host.cells.get('0:0:0')).toBe('second');
    expect(host.peerMethods.editCell.mock.calls).toEqual([[0, 0, 0, 'first'], [0, 0, 0, 'second']]);
    expect(host.replay).toHaveBeenCalledTimes(2);
    expect(host.replay.mock.calls.map(([envelope]) => [envelope.sequence, envelope.op.args]))
      .toEqual([[1, [0, 0, 0, 'first']], [2, [0, 0, 0, 'second']]]);
    expect(host.session.save).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.save).not.toHaveBeenCalled();
    expect(host.preview).not.toHaveBeenCalled();
    expect(suspended).toHaveBeenCalled();
    expect(painted).toHaveLength(count);
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('second');
    expect(api.failure).toBeNull();
  } finally {
    suspended.mockRestore();
    globalThis.requestAnimationFrame = originalRaf;
    await advance();
    await Promise.all([first, second, flushing, saving]);
  }
});

for (const successor of ['valid', 'refused'] as const) {
  it(`repairs superseded ready refusals while writes are blocked (${successor})`, async () => {
    const host = harness(true);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={(value) => { api = value; }} />);
    await opened();
    const writes = deferred<void>();
    const adoption = deferred<void>();
    const flush = spyOn(host.attached!, 'flush').mockReturnValue(writes.promise);
    const frame = host.sessionMethods.frame.getMockImplementation()!;
    host.sessionMethods.frame.mockImplementation(async (...args) => {
      await adoption.promise;
      return frame(...args);
    });
    let blocked: Promise<void> | undefined;
    try {
      act(() => { blocked = api.flush(); });
      await act(async () => {});
      expect(flush).toHaveBeenCalledTimes(1);
      host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid formula'); });
      if (successor === 'refused') {
        host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid formula'); });
      }
      reviewEdit(view, '=refused()');
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
      reviewEdit(view, successor === 'valid' ? 'valid' : '=refusedAgain()');
      await act(async () => {});
      expect(host.peerMethods.editCell).not.toHaveBeenCalled();
      expect(host.preview).not.toHaveBeenCalled();
      expect(view.getByTestId('xlsx-commit-preview').textContent).toBe(successor === 'valid' ? 'valid' : '=refusedAgain()');
      await act(async () => writes.resolve());
      await advance();
      await blocked;
      expect(api.failure).toBeNull();
      expect(host.peerMethods.editCell).toHaveBeenCalledTimes(2);
      if (successor === 'valid') {
        expect(host.replay).toHaveBeenCalledTimes(1);
        expect(host.replay.mock.calls[0][0].op).toMatchObject({ method: 'editCell', args: [0, 0, 0, 'valid'] });
        expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('valid');
      } else {
        expect(host.replay).not.toHaveBeenCalled();
        expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
        fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
        expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('initial');
        fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
        await advance();
        expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('initial');
        expect(host.peerMethods.editCell).toHaveBeenCalledTimes(2);
        expect(host.replay).not.toHaveBeenCalled();
      }
      const value = successor === 'valid' ? 'valid' : 'initial';
      expect(host.cells.get('0:0:0')).toBe(value);
      expect(JSON.parse(new TextDecoder().decode(host.peer.save()))).toEqual([['0:0:0', value]]);
      await act(async () => adoption.resolve());
      await advance();
      expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
      expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence'))
        .toBe(successor === 'valid' ? '1' : '0');
      expect(host.peerMethods.displayList).not.toHaveBeenCalled();
    } finally {
      try {
        await act(async () => { writes.resolve(); adoption.resolve(); });
        await advance();
        await blocked;
      } finally { flush.mockRestore(); }
    }
  });
}

it('replaces a cold speculative bitmap with visible ready text until adoption', async () => {
  const host = harness(true);
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (...args) => {
    await adoption.promise;
    return frame(...args);
  });
  const write = host.peerMethods.editCell.getMockImplementation()!;
  const writing = spyOn(host.peer, 'editCell');
  try {
    reviewEdit(view, 'cold');
    await advance();
    const canvas = view.getByTestId('xlsx-commit-preview') as HTMLCanvasElement;
    expect(canvas.width).toBe(800);
    expect(canvas.dataset.previewReady).toBe('true');
    expect(painted.some((list) => list.commands.some((command) => command.op === 'text' && command.text === 'preview:cold'))).toBe(true);
    expect(host.preview).toHaveBeenCalledTimes(1);
    expect(writing).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(api.hydrated).toBe(true);
    expect(host.cells.get('0:0:0')).toBe('cold');
    writing.mockImplementation((sheet, row, col, input) => {
      const preview = view.getByTestId('xlsx-commit-preview');
      expect(preview).not.toBe(canvas);
      expect(canvas.isConnected).toBe(false);
      expect(Number.parseFloat(preview.style.width)).toBeGreaterThan(0);
      expect(Number.parseFloat(preview.style.height)).toBeGreaterThan(0);
      expect(preview.textContent).toBe('ready');
      return write(sheet, row, col, input);
    });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    reviewEdit(view, 'ready');
    await act(async () => {});
    expect(writing).toHaveBeenCalledTimes(2);
    expect(host.replay).toHaveBeenCalledTimes(2);
    expect(host.preview).toHaveBeenCalledTimes(1);
    expect(host.cells.get('0:0:0')).toBe('ready');
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('ready');
    expect(canvas.isConnected).toBe(false);
    await act(async () => adoption.resolve());
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('2');
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  } finally {
    try {
      await act(async () => { hydration.resolve(host.peer); adoption.resolve(); });
      await advance();
    } finally { writing.mockRestore(); }
  }
});

it('holds the commit preview until its default fonts settle and repaints it with them', async () => {
  const host = harness(true);
  Object.assign(host.sessionMethods, { decodeFontFace: mock(async () => new ArrayBuffer(0)) });
  const painterModule = deferred<void>();
  let facesSettled = false;
  let repaint = () => {};
  const load = spyOn(defaultFontPainterModule, 'load').mockImplementation(async () => {
    await painterModule.promise;
    return { createDefaultFontPainter: (_decoder: unknown, onRepaint: () => void) => {
      repaint = onRepaint;
      return { load: async () => {}, adopt: () => {}, dispose: () => {},
        paint: (list: DisplayList, paint: (list: DisplayList) => void) => { paint(list); return facesSettled; } };
    } } as unknown as Awaited<ReturnType<typeof defaultFontPainterModule.load>>;
  });
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
  await opened();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (...args) => {
    await adoption.promise;
    return frame(...args);
  });
  const previewPaints = () => painted.filter((list) =>
    list.commands.some((command) => command.op === 'text' && command.text === 'preview:held')).length;
  try {
    reviewEdit(view, 'held');
    await advance();
    const canvas = view.getByTestId('xlsx-commit-preview') as HTMLCanvasElement;
    const first = previewPaints();
    expect(first).toBeGreaterThan(0);
    expect(canvas.dataset.previewReady).not.toBe('true');
    await act(async () => painterModule.resolve());
    await advance();
    expect(canvas.dataset.previewReady).not.toBe('true');
    facesSettled = true;
    await act(async () => repaint());
    await advance();
    expect(canvas.dataset.previewReady).toBe('true');
    expect(previewPaints()).toBeGreaterThan(first);
  } finally {
    try {
      await act(async () => { painterModule.resolve(); hydration.resolve(host.peer); adoption.resolve(); });
      await advance();
    } finally { load.mockRestore(); }
  }
});

it('a commit preview held for default fonts settles when the font painter cannot load', async () => {
  const host = harness(true);
  Object.assign(host.sessionMethods, { decodeFontFace: mock(async () => new ArrayBuffer(0)) });
  const painterModule = deferred<void>();
  const load = spyOn(defaultFontPainterModule, 'load').mockImplementation(async () => {
    await painterModule.promise;
    throw new Error('Font painter unavailable');
  });
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
  await opened();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (...args) => {
    await adoption.promise;
    return frame(...args);
  });
  try {
    reviewEdit(view, 'held');
    await advance();
    const canvas = view.getByTestId('xlsx-commit-preview') as HTMLCanvasElement;
    expect(canvas.dataset.previewReady).not.toBe('true');
    await act(async () => painterModule.resolve());
    await advance();
    expect(canvas.dataset.previewReady).toBe('true');
  } finally {
    try {
      await act(async () => { painterModule.resolve(); hydration.resolve(host.peer); adoption.resolve(); });
      await advance();
    } finally { load.mockRestore(); }
  }
});

it('a commit preview held for default fonts settles when default fonts are turned off', async () => {
  const host = harness(true);
  Object.assign(host.sessionMethods, { decodeFontFace: mock(async () => new ArrayBuffer(0)) });
  const painterModule = deferred<void>();
  const load = spyOn(defaultFontPainterModule, 'load').mockImplementation(async () => {
    await painterModule.promise;
    return { createDefaultFontPainter: () => ({ load: async () => {}, adopt: () => {}, dispose: () => {},
      paint: (list: DisplayList, paint: (list: DisplayList) => void) => { paint(list); return false; } }) } as unknown as
      Awaited<ReturnType<typeof defaultFontPainterModule.load>>;
  });
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
  await opened();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (...args) => {
    await adoption.promise;
    return frame(...args);
  });
  try {
    reviewEdit(view, 'held');
    await act(async () => painterModule.resolve());
    await advance();
    const canvas = view.getByTestId('xlsx-commit-preview') as HTMLCanvasElement;
    expect(canvas.dataset.previewReady).not.toBe('true');
    view.rerender(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} defaultFonts={false} />);
    await advance();
    expect((view.getByTestId('xlsx-commit-preview') as HTMLCanvasElement).dataset.previewReady).toBe('true');
  } finally {
    try {
      await act(async () => { painterModule.resolve(); hydration.resolve(host.peer); adoption.resolve(); });
      await advance();
    } finally { load.mockRestore(); }
  }
});

it('restores an untouched ready predecessor and retires it after a same-cell refusal', async () => {
  const host = harness(true);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
    onReady={(value) => { api = value; }} />);
  await opened();
  const adoption = deferred<void>();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  host.sessionMethods.frame.mockImplementation(async (...args) => {
    await adoption.promise;
    return frame(...args);
  });
  try {
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('initial');
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await advance();
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('initial');
    expect(host.replay).not.toHaveBeenCalled();
    expect(host.peerMethods.editCell).not.toHaveBeenCalled();
    host.peerMethods.editCell.mockImplementationOnce(() => { throw new RangeError('Invalid formula'); });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowUp' });
    reviewEdit(view, '=refused()');
    await advance();
    expect(api.failure).toBeNull();
    expect(view.getByTestId('xlsx-input-refusal').textContent).toContain('Invalid formula');
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('=refused()');
    expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('initial');
    expect(host.cells.get('0:0:0')).toBe('initial');
    expect(host.peerMethods.editCell).toHaveBeenCalledTimes(1);
    expect(host.replay).not.toHaveBeenCalled();
    expect(host.attached!.sentSequence).toBe(0);
    await act(async () => adoption.resolve());
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('=refused()');
    expect(host.preview).not.toHaveBeenCalled();
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  } finally {
    await act(async () => adoption.resolve());
    await advance();
  }
});

it('keeps the preview until worker adoption and never paints a peer frame', async () => {
  const host = harness();
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
  await opened();
  host.peerMethods.displayList.mockImplementation(() => { throw new Error('Peer grid paint forbidden'); });
  const worker = deferred<xlsx.WorkbookFrame>();
  host.sessionMethods.frame.mockReturnValue(worker.promise);
  reviewEdit(view, 'worker owned');
  await advance();
  expect(host.cells.get('0:0:0')).toBe('worker owned');
  expect(host.preview).not.toHaveBeenCalled();
  expect(view.getByTestId('xlsx-commit-preview').textContent).toBe('worker owned');
  expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  expect(painted.every((list) => list.commands.every((cmd) => cmd.op !== 'text' || !cmd.text.startsWith('peer:')))).toBe(true);
  const [viewport, options] = host.sessionMethods.frame.mock.calls[host.sessionMethods.frame.mock.calls.length - 1]!;
  await act(async () => worker.resolve({ sheet: options?.sheet ?? 0, viewport, version: 'v2', epoch: 2, sequence: 1,
    displayList: { width: 800, height: 600, commands: [{ op: 'text', text: 'worker:worker owned', x: 8, y: 18, fontSize: 11, color: '#000000' }] } }));
  await advance();
  expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
  expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  expect(painted[painted.length - 1]!.commands).toContainEqual({ op: 'text', text: 'worker:worker owned', x: 8, y: 18, fontSize: 11, color: '#000000' });
});

for (const route of ['save', 'saveAsync', 'command', 'shortcut', 'toolbar'] as const) {
  it(`routes every normal XLSX save through the worker and saves the peer only during recovery (${route})`, async () => {
    const host = harness(true);
    let api!: XlsxWorkerEditorApi;
    const delivery = mock((_bytes: Uint8Array) => {});
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} onSave={delivery} />);
    await opened();
    const ack = deferred<WorkbookReplayReply>();
    host.replay.mockReturnValueOnce(ack.promise);
    reviewEdit(view, 'saved');
    let saving: Promise<unknown> | undefined;
    if (route === 'save' || route === 'saveAsync') act(() => { saving = api[route](); });
    else if (route === 'command') act(() => { saving = api.commands.execute('save', null); });
    else if (route === 'shortcut') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true });
    else fireEvent.click(view.getByTestId('xlsx-save'));
    await advance();
    expect(host.session.save).not.toHaveBeenCalled();
    expect(host.peerMethods.save).not.toHaveBeenCalled();
    await act(async () => ack.resolve({ sequence: 1, revision: 1, version: 1, result: undefined }));
    await advance();
    await saving;
    expect(host.session.save).toHaveBeenCalledTimes(1);
    expect(host.peerMethods.save).not.toHaveBeenCalled();
    if (route !== 'save' && route !== 'saveAsync') expect(delivery).toHaveBeenCalledWith(new Uint8Array([0]));
    act(() => host.fail());
    const recovered = await api.recoverySave();
    expect(recovered.recovery).toBe(true);
    expect(host.peerMethods.save).toHaveBeenCalledTimes(1);
    expect(host.session.save).toHaveBeenCalledTimes(1);
    expect(JSON.parse(new TextDecoder().decode(recovered.bytes))).toEqual([['0:0:0', 'saved']]);
  });
}

for (const [input, normalized] of [['001', '1'], ['true', 'TRUE'], ['false', 'FALSE'], ["'quoted", 'quoted']]) {
  for (const route of ['cell', 'host', 'paste'] as const) {
    it(`retires an engine-normalized preview by operation identity (${route}, ${input})`, async () => {
      const host = harness(false, true);
      let api!: XlsxWorkerEditorApi;
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
      await opened();
      const frame = host.sessionMethods.frame.getMockImplementation()!;
      const adoption = deferred<void>();
      host.sessionMethods.frame.mockImplementation(async (viewport, options) => { await adoption.promise; return frame(viewport, options); });
      if (route === 'cell') reviewEdit(view, input);
      else if (route === 'paste') {
        replaceClipboard('readText', mock(async () => input));
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      } else void api.editCellAsync(0, 0, 0, input);
      await advance();
      expect(host.cells.get('0:0:0')).toBe(normalized);
      expect(view.getByTestId('xlsx-commit-preview')).toBeTruthy();
      await act(async () => adoption.resolve());
      await advance();
      expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
      expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('1');
      expect(host.peerMethods.displayList).not.toHaveBeenCalled();
      expect(painted[painted.length - 1].commands.some((cmd) => cmd.op === 'text' && cmd.text === `worker:${normalized}`)).toBe(true);
    });
  }
}

for (const route of ['draft', 'bulk'] as const) {
  it(`captures local serials for preview and replay (${route})`, async () => {
    const host = harness(true);
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    const clock = spyOn(Date, 'now').mockReturnValue(Date.UTC(2026, 0, 1, 23, 30));
    const timezone = spyOn(Date.prototype, 'getTimezoneOffset').mockReturnValue(-120);
    restorers.push(() => timezone.mockRestore(), () => clock.mockRestore());
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
    await opened();
    const input = '=NOW()';
    let pending: Promise<unknown> | undefined;
    if (route === 'draft') reviewEdit(view, input);
    else act(() => { pending = api.applyEdits(reviewBatch(input)); });
    await advance();
    const op = host.preview.mock.calls[0][2][0];
    expect(op.method).toBe(route === 'draft' ? 'editCell' : 'applyEdits');
    if (!op.calculation) throw new Error('Missing preview calculation context');
    expect(op.calculation.nowSerial).toBe(Date.UTC(2026, 0, 2, 1, 30) / 86_400_000 + 25_569);
    const calculation = structuredClone(op.calculation);
    clock.mockReturnValue(Date.UTC(2026, 0, 3));
    await act(async () => hydration.resolve(host.peer));
    await advance();
    await pending;
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(host.replay.mock.calls[0][0].op).toEqual(op);
    expect(host.replay.mock.calls[0][0].calculation).toEqual(calculation);
    expect(host.peerMethods.setCalculationContext).toHaveBeenCalledWith(calculation);
  });
}

for (const route of ['cell', 'formula'] as const) {
  it(`reuses the volatile draft operation as soon as hydration resolves (${route})`, async () => {
    const host = harness(true);
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen onReady={(value) => { api = value; }} />);
    await opened();
    const input = '=RANDBETWEEN(1,1000000)';
    if (route === 'cell') reviewEdit(view, input);
    else {
      fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: input } });
      fireEvent.keyDown(view.getByTestId('xlsx-formula-input'), { key: 'Enter' });
    }
    await advance();
    expect(view.getByTestId('xlsx-commit-preview')).toBeTruthy();
    expect(api.hydrated).toBe(false);
    const op = host.preview.mock.calls[0][2][0];
    expect(op).toMatchObject({ method: 'editCell', args: [0, 0, 0, input] });
    expect(op.calculation).toBeTruthy();
    if (!op.calculation) throw new Error('Missing preview calculation context');
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect(host.replay).toHaveBeenCalledTimes(1);
    expect(host.replay.mock.calls[0][0].op).toEqual(op);
    expect(host.replay.mock.calls[0][0].calculation).toEqual(op.calculation);
    expect(host.peerMethods.setCalculationContext).toHaveBeenCalledWith(op.calculation);
    expect(host.cells.get('0:0:0')).toBe(input);
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(view.container.querySelector('[data-paint-source="worker"]')?.getAttribute('data-worker-sequence')).toBe('1');
    expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  });
}

it('reuses the complete volatile host operation and calculation context for preview and replay', async () => {
  const host = harness(true);
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
  await opened();
  const pending = api.editCellAsync(0, 0, 0, '=RANDBETWEEN(1,1000000)');
  await advance();
  expect(view.getByTestId('xlsx-commit-preview')).toBeTruthy();
  const op = host.preview.mock.calls[0][2][0];
  expect(op.calculation).toBeTruthy();
  if (!op.calculation) throw new Error('Missing preview calculation context');
  await act(async () => hydration.resolve(host.peer));
  await advance();
  await pending;
  expect(host.replay.mock.calls[0][0].op).toEqual(op);
  expect(host.replay.mock.calls[0][0].calculation).toEqual(op.calculation);
  expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
});

for (const step of ['patchStyle', 'setFormulas'] as const) {
  it(`omits a host batch preview when complete semantics cannot be materialized (${step})`, async () => {
    const host = harness();
    const hydration = deferred<WorkbookHandle>();
    host.hydrate.mockReturnValue(hydration.promise);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
    await opened();
    const initial = reviewBatch('styled');
    const target = initial.steps[0].target;
    const request: XlsxEditRequest = { ...initial, steps: [...initial.steps,
      step === 'patchStyle' ? { op: 'patchStyle', target, patch: { fontSize: 24 } } :
        { op: 'setFormulas', target, formulas: [['24']] }] };
    const pending = api.applyEdits(request);
    await advance();
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
    expect(host.preview).not.toHaveBeenCalled();
    await act(async () => hydration.resolve(host.peer));
    await advance();
    expect((await pending)?.ok).toBe(true);
    expect(host.editMethods.applyEdits).toHaveBeenCalledWith(request);
    expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
  });
}

it('retires a held preview after scroll and zoom change when the covering worker frame is adopted', async () => {
  const host = harness();
  let api!: XlsxWorkerEditorApi;
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} onReady={(value) => { api = value; }} />);
  await opened();
  const frame = host.sessionMethods.frame.getMockImplementation()!;
  const adoption = deferred<void>();
  host.sessionMethods.frame.mockImplementation(async (viewport, options) => { await adoption.promise; return frame(viewport, options); });
  reviewEdit(view, 'new viewport');
  await advance();
  expect(view.getByTestId('xlsx-commit-preview')).toBeTruthy();
  const scroll = view.getByTestId('xlsx-scroll');
  scroll.scrollTop = 96;
  scroll.scrollLeft = 192;
  fireEvent.scroll(scroll);
  let zoom!: Promise<unknown>;
  act(() => { zoom = api.commands.execute('zoom', { scale: 1.25 }); });
  await advance();
  await zoom;
  expect(view.getByTestId('xlsx-commit-preview')).toBeTruthy();
  await act(async () => adoption.resolve());
  await advance();
  expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
  const canvas = view.container.querySelector('[data-paint-source="worker"]');
  expect(canvas?.getAttribute('data-worker-sequence')).toBe('1');
  expect(canvas?.getAttribute('data-worker-zoom')).toBe('1.25');
  expect(host.sessionMethods.frame.mock.calls[host.sessionMethods.frame.mock.calls.length - 1][0]).toMatchObject({ x: 153.6, y: 76.8 });
  expect(host.peerMethods.displayList).not.toHaveBeenCalled();
  expect(painted[painted.length - 1].commands.some((cmd) => cmd.op === 'text' && cmd.text === 'worker:new viewport')).toBe(true);
});

it('restores a pre-hydration cut preview when clipboard writing is refused', async () => {
  const host = harness();
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  const clipboard = promisedClipboard();
  const writing = deferred<void>();
  clipboard.write.mockReturnValue(writing.promise);
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
  await opened();
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
  await advance();
  expect(view.getByTestId('xlsx-commit-preview')).toBeTruthy();
  expect(host.cells.get('0:0:0')).toBe('initial');
  await act(async () => writing.reject(new DOMException('Clipboard denied', 'NotAllowedError')));
  await advance();
  expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
  expect(host.editMethods.editCells).not.toHaveBeenCalled();
  await act(async () => hydration.resolve(host.peer));
  await advance();
  expect(view.queryByTestId('xlsx-commit-preview')).toBeNull();
  expect(view.getByTestId('xlsx-input-refusal').textContent).toMatch(/clipboard denied/i);
  expect(host.cells.get('0:0:0')).toBe('initial');
  expect(host.editMethods.editCells).not.toHaveBeenCalled();
  expect(host.replay).not.toHaveBeenCalled();
  expect(host.peerMethods.displayList).not.toHaveBeenCalled();
});


describe('peerless keyboard navigation and proposal freshness', () => {
  const refreshes = (host: ReturnType<typeof peerlessHarness>) => host.sent.filter((command) =>
    command.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === 'refreshProposals');
  const available = () => {
    const proposals = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(true);
    restorers.push(() => proposals.mockRestore());
  };

  for (const route of ['drag', 'shift-click', 'shift-arrow'] as const) {
    for (const reverse of [false, true]) {
      it(`keeps the name box and formula bar at the ${reverse ? 'reverse' : 'forward'} ${route} anchor`, async () => {
        const host = peerlessHarness(false, true);
        const anchor = reverse ? { row: 3, col: 2 } : { row: 1, col: 1 };
        const focus = reverse ? { row: 1, col: 1 } : { row: 3, col: 2 };
        host.cells.set(`0:${anchor.row}:${anchor.col}`, 'anchor input');
        host.cells.set(`0:${focus.row}:${focus.col}`, 'focus input');
        const view = await host.mount();
        const scroll = view.getByTestId('xlsx-scroll');
        const point = (cell: { row: number; col: number }) => ({ clientX: cell.col * 96 + 10, clientY: cell.row * 24 + 10 });
        fireEvent.mouseDown(scroll, point(anchor));
        if (route === 'drag') fireEvent.mouseMove(scroll, point(focus));
        fireEvent.mouseUp(window);
        if (route === 'shift-click') {
          fireEvent.mouseDown(scroll, { ...point(focus), shiftKey: true });
          fireEvent.mouseUp(window);
        } else if (route === 'shift-arrow') {
          fireEvent.keyDown(scroll, { key: reverse ? 'ArrowLeft' : 'ArrowRight', shiftKey: true });
          for (let index = 0; index < 2; index++) {
            fireEvent.keyDown(scroll, { key: reverse ? 'ArrowUp' : 'ArrowDown', shiftKey: true });
          }
        }
        const selection = { sheetId: 'sheet:0', activeCell: anchor,
          range: { kind: 'rowCol' as const, start: { row: 1, col: 1 }, end: { row: 3, col: 2 } } };
        expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select', payload: { selection } });
        await act(async () => { for (const command of [...host.sent]) host.ack(command, { paint: true }); });
        const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
        const formula = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
        expect(name.value).toBe(reverse ? 'C4' : 'B2');
        await waitFor(() => expect(formula.value).toBe('anchor input'));
        expect(host.cellInputs).toHaveBeenLastCalledWith(0, reverse ? 'C4' : 'B2', { decimal: '.', group: ',' });
        expect(view.getByTestId('xlsx-selection').style.width).toBe('192px');
        expect(view.getByTestId('xlsx-selection').style.height).toBe('72px');
        const outline = view.getByTestId('xlsx-focus') as HTMLElement;
        expect(outline.style.left).toBe(`${anchor.col * 96}px`);
        expect(outline.style.top).toBe(`${anchor.row * 24}px`);
        fireEvent.keyDown(scroll, { key: reverse ? 'ArrowDown' : 'ArrowUp', shiftKey: true });
        expect(name.value).toBe(reverse ? 'C4' : 'B2');
        expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select', payload: { selection: {
          activeCell: anchor, range: { kind: 'rowCol', start: { row: reverse ? 2 : 1, col: 1 },
            end: { row: reverse ? 3 : 2, col: 2 } },
        } } });
      });
    }
  }

  for (const [key, shiftKey, address] of [
    ['ArrowRight', false, 'C2'], ['ArrowLeft', false, 'A2'],
    ['ArrowDown', false, 'B3'], ['ArrowUp', false, 'B1'],
    ['Tab', false, 'C2'], ['Tab', true, 'A2'],
    ['Enter', false, 'B3'], ['Enter', true, 'B1'],
  ] as const) {
    it(`moves from the range anchor with ${shiftKey ? 'Shift+' : ''}${key}`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      fireEvent.mouseDown(scroll, { clientX: 106, clientY: 34 });
      fireEvent.mouseMove(scroll, { clientX: 202, clientY: 82 });
      fireEvent.mouseUp(window);
      fireEvent.keyDown(scroll, { key, shiftKey });
      expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe(address);
      expect(view.getByTestId('xlsx-selection').style.width).toBe('96px');
      expect(view.getByTestId('xlsx-selection').style.height).toBe('24px');
    });
  }

  it('restores the edited cell from a redo acknowledgement after Enter navigation', async () => {
    const host = peerlessHarness();
    host.cells.set('0:2:2', '303');
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(scroll, { clientX: 202, clientY: 58 });
    fireEvent.mouseUp(window);
    await act(async () => host.ack(host.sent[0]));
    fireEvent.keyDown(scroll, { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await waitFor(() => expect(input.value).toBe('303'));
    fireEvent.change(input, { target: { value: '4242' } });
    fireEvent.keyDown(input, { key: 'Enter' });
    const edit = host.sent[1];
    const editedCell = { sheetId: 'sheet:0', activeCell: { row: 2, col: 2 },
      range: { kind: 'rowCol' as const, start: { row: 2, col: 2 }, end: { row: 2, col: 2 } } };
    expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 2, 2, '4242'], target: editedCell } });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C4');
    await act(async () => host.ack(edit, { paint: true, selection: { ...editedCell,
      activeCell: { row: 3, col: 2 }, range: { kind: 'a1', a1: 'C4' } } }));
    fireEvent.mouseDown(scroll, { clientX: 106, clientY: 34 });
    fireEvent.mouseUp(window);
    await act(async () => host.ack(host.sent[2]));
    const undoing = host.commands().execute('undo', null);
    const undo = await host.commandAt(3);
    host.cells.set('0:2:2', '303');
    await act(async () => host.ack(undo, { paint: true, selection: editedCell }));
    await undoing;
    fireEvent.mouseDown(scroll, { clientX: 202, clientY: 58 });
    fireEvent.mouseUp(window);
    await act(async () => host.ack(host.sent[4]));
    const redoing = host.commands().execute('redo', null);
    const redo = await host.commandAt(5);
    expect(redo.kind).toBe('redo');
    host.cells.set('0:2:2', '4242');
    await act(async () => host.ack(redo, { paint: true, selection: editedCell }));
    await redoing;
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C3');
    await waitFor(() => expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('4242'));
    expect(view.getByTestId('xlsx-selection').style.height).toBe('24px');
  });

  it('outlines the full merge containing the focused cell', async () => {
    const host = peerlessHarness();
    const frame = host.frame.getMockImplementation()!;
    host.frame.mockImplementation(async (...args) => ({ ...await frame(...args),
      mergedRanges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }] }));
    const view = await host.mount();
    const outline = view.getByTestId('xlsx-focus') as HTMLElement;
    expect(outline.style.width).toBe('192px');
    expect(outline.style.height).toBe('48px');
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowRight' });
    expect(outline.style.width).toBe('96px');
    expect(outline.style.height).toBe('24px');
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C1');
  });

  const mergeA1B2 = [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }];

  it('commits typing at a merge anchor and Enter steps past the merge', async () => {
    const host = peerlessHarness();
    host.selectionData.mockImplementation(async (_sheet, row, col) => ({ edge: null, region: null,
      merge: row <= 1 && col <= 1 ? { top: 0, left: 0, bottom: 1, right: 1 } : null }));
    const frame = host.frame.getMockImplementation()!;
    host.frame.mockImplementation(async (...args) => ({ ...await frame(...args), mergedRanges: mergeA1B2 }));
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
    for (const value of ['v', 'w']) {
      await act(async () => {
        fireEvent.keyDown(scroll, { key: 'Delete' });
        host.ack(host.sent[host.sent.length - 1]!);
      });
      await act(async () => fireEvent.keyDown(scroll, { key: value }));
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
      await act(async () => {});
      const edit = host.sent.filter((command) => command.kind === 'editCell').slice(-1)[0]!;
      await act(async () => host.ack(edit));
    }
    expect(host.sent.filter((command) => command.kind === 'editCell').map((command) => command.payload.args))
      .toEqual([[0, 0, 0, 'v'], [0, 2, 0, 'w']]);
    expect(name.value).toBe('A4');
    await act(async () => {
      fireEvent.keyDown(scroll, { key: 'ArrowUp' });
      fireEvent.keyDown(scroll, { key: 'ArrowUp' });
    });
    expect(name.value).toBe('A1');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'Tab' }); });
    expect(name.value).toBe('C1');
  });

  it('routes a click on a covered cell and the typing after it to the merge anchor', async () => {
    const host = peerlessHarness();
    host.selectionData.mockImplementation(async (_sheet, row, col) => ({ edge: null, region: null,
      merge: row <= 1 && col <= 1 ? { top: 0, left: 0, bottom: 1, right: 1 } : null }));
    const frame = host.frame.getMockImplementation()!;
    host.frame.mockImplementation(async (...args) => ({ ...await frame(...args), mergedRanges: mergeA1B2 }));
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'Tab' });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C1');
    fireEvent.mouseDown(scroll, { clientX: 150, clientY: 40 });
    fireEvent.mouseUp(scroll, { clientX: 150, clientY: 40 });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    await act(async () => {
      fireEvent.keyDown(scroll, { key: 'Delete' });
      host.ack(host.sent[host.sent.length - 1]!);
    });
    fireEvent.keyDown(scroll, { key: 'x' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    await act(async () => {});
    expect(host.sent.filter((command) => command.kind === 'editCell').map((command) => command.payload.args))
      .toEqual([[0, 0, 0, 'x']]);
  });

  it('anchors a legacy formula IME draft whose focus is a covered cell', async () => {
    const host = harness();
    host.peer.mergedRanges = () => mergeA1B2;
    const frame = host.sessionMethods.frame.getMockImplementation()!;
    host.sessionMethods.frame.mockImplementation(async (...args) => ({ ...await frame(...args), mergedRanges: mergeA1B2 }));
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
    await opened();
    await advance();
    const scroll = view.getByTestId('xlsx-scroll');
    for (const key of ['ArrowRight', 'ArrowDown']) fireEvent.keyDown(scroll, { key });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('C2');
    fireEvent.keyDown(scroll, { key: 'ArrowLeft', shiftKey: true });
    const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    act(() => input.focus());
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '変' } });
    fireEvent.compositionEnd(input);
    await act(async () => {});
    fireEvent.keyDown(input, { key: 'Enter' });
    await advance();
    expect(host.cells.get('0:0:0')).toBe('変');
    expect(host.cells.has('0:1:1')).toBe(false);
  });

  for (const source of ['cell', 'formula'] as const) {
    it(`refreshes proposals after ${source} input, undo and redo`, async () => {
      available();
      const host = peerlessHarness();
      const view = await host.mount();
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'z' });
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input');
      fireEvent.change(input, { target: { value: 'changed' } });
      fireEvent.keyDown(input, { key: 'Enter' });
      await act(async () => host.ack(host.sent[0], { paint: true }));
      expect(refreshes(host)).toHaveLength(1);
      await act(async () => host.ack(refreshes(host)[0], { result: { proposals: [] } }));
      for (const id of ['undo', 'redo'] as const) {
        const changing = host.commands().execute(id, null);
        await act(async () => {});
        const command = host.sent.slice().reverse().find((command) => command.kind === id)!;
        expect(command).toBeDefined();
        const count = refreshes(host).length;
        await act(async () => host.ack(command, { paint: true }));
        await changing;
        expect(refreshes(host)).toHaveLength(count + 1);
        await act(async () => host.ack(refreshes(host)[count], { result: { proposals: [] } }));
      }
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });
  }

  it('coalesces refreshes behind edits newer than a pending proposal read', async () => {
    available();
    const host = peerlessHarness();
    const view = await host.mount();
    await act(async () => { await host.commands().execute('proposalsPanel', { open: true }); });
    const stale = refreshes(host)[0];
    expect(stale).toBeDefined();
    for (const value of ['a', 'b']) {
      await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: value }); });
      fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    }
    const edits = host.sent.filter((command) => command.kind === 'editCell');
    await act(async () => {
      host.ack(stale, { result: { proposals: [{ id: 'old', agentId: 'agent', note: 'Old preview', cells: [] }] } });
      for (const command of edits) host.ack(command, { paint: true });
    });
    expect(refreshes(host)).toHaveLength(2);
    expect(view.queryByText('Old preview')).toBeNull();
    const current = refreshes(host)[1];
    expect(current.seq).toBeGreaterThan(edits[1].seq);
    expect(current.frame).toBeUndefined();
    await act(async () => host.ack(current, { result: { proposals: [{ id: 'fresh', agentId: 'agent', note: 'Current preview', cells: [] }] } }));
    expect(view.getByText('Current preview')).toBeDefined();
    expect(refreshes(host)).toHaveLength(2);
  });

  it('prints an acknowledged edit without waiting for proposal reads to paint', async () => {
    available();
    const host = peerlessHarness();
    const view = await host.mount();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'p' });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    const edit = host.sent[0];
    await act(async () => host.ack(edit, { paint: true }));
    expect(refreshes(host)).toHaveLength(1);
    await act(async () => host.ack(refreshes(host)[0], { result: { proposals: [] } }));
    const print = mock(() => {});
    replacePrint(print);
    const printing = host.commands().execute('print', null);
    await act(async () => {});
    expect(host.session.whenPresented).toHaveBeenLastCalledWith(edit.seq);
    await printing;
    expect(print).toHaveBeenCalledTimes(1);
  });
});

describe('peerless composition keyboard focus', () => {
  it('preserves host focus when composed input completes before a queued save can dispatch', async () => {
    let coordinator: ReturnType<typeof peerlessInput.createPeerlessWorkerInputCoordinator> | undefined;
    const original = peerlessInput.createPeerlessWorkerInputCoordinator;
    const creating = spyOn(peerlessInput, 'createPeerlessWorkerInputCoordinator').mockImplementation((hooks) => {
      coordinator = original(hooks);
      return coordinator;
    });
    restorers.push(() => creating.mockRestore());
    const host = peerlessHarness();
    const view = await host.mount();
    const dialog = render(<input aria-label="Pending save dialog" />);
    const hostInput = dialog.getByRole('textbox', { name: 'Pending save dialog' });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await waitFor(() => expect((input as HTMLInputElement).value).toBe('initial'));
    const entered = deferred<void>();
    const reply = deferred<void>();
    let reading!: Promise<void>;
    act(() => {
      reading = coordinator!.runAfterPendingInput(() => { entered.resolve(); return reply.promise; }, true);
    });
    await entered.promise;
    act(() => input.focus());
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: 'composed' } });
    let saving!: Promise<Uint8Array>;
    try {
      await act(async () => {
        saving = coordinator!.save();
        void saving.catch(() => {});
        hostInput.focus();
        fireEvent.compositionEnd(input);
      });
      expect(host.sent).toEqual([]);
      expect(document.activeElement === hostInput).toBe(true);
    } finally {
      await act(async () => { reply.resolve(); await reading; });
    }
    const edit = await host.commandAt(0);
    await act(async () => { host.ack(edit, { paint: true }); await saving; });
    expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'composed'] } });
    expect(document.activeElement === hostInput).toBe(true);
    expect(host.session.save).toHaveBeenCalledTimes(1);
    expect(host.hydrate).not.toHaveBeenCalled();
    expect(host.attach).not.toHaveBeenCalled();
  });

  it('preserves host focus when F2 waits behind a fence and composed input completes before a queued save', async () => {
    let coordinator: ReturnType<typeof peerlessInput.createPeerlessWorkerInputCoordinator> | undefined;
    const original = peerlessInput.createPeerlessWorkerInputCoordinator;
    const creating = spyOn(peerlessInput, 'createPeerlessWorkerInputCoordinator').mockImplementation((hooks) => {
      coordinator = original(hooks);
      return coordinator;
    });
    restorers.push(() => creating.mockRestore());
    const host = peerlessHarness();
    const view = await host.mount();
    const dialog = render(<input aria-label="Pending save dialog" />);
    const hostInput = dialog.getByRole('textbox', { name: 'Pending save dialog' });
    const entered = deferred<void>();
    const reply = deferred<void>();
    let reading!: Promise<void>;
    act(() => {
      reading = coordinator!.runAfterPendingInput(() => { entered.resolve(); return reply.promise; }, true);
    });
    await entered.promise;
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const input = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    expect(input.value).toBe('');
    act(() => input.focus());
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: 'composed' } });
    const ended = new Event('compositionend', { bubbles: true });
    Object.defineProperty(ended, 'data', { value: 'composed' });
    let saving!: Promise<Uint8Array>;
    try {
      await act(async () => {
        saving = coordinator!.save();
        void saving.catch(() => {});
        hostInput.focus();
        fireEvent(input, ended);
      });
      expect(host.sent).toEqual([]);
      expect(document.activeElement === hostInput).toBe(true);
    } finally {
      await act(async () => { reply.resolve(); await reading; });
    }
    const edit = await host.commandAt(0);
    await act(async () => { host.ack(edit, { paint: true }); await saving; });
    expect(edit).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'initialcomposed'] } });
    expect(document.activeElement === hostInput).toBe(true);
    expect(host.session.save).toHaveBeenCalledTimes(1);
  });

  for (const source of ['cell', 'formula'] as const) {
    it(`restores ${source} keyboard focus after submitting composed text once and running a toolbar command`, async () => {
      const host = peerlessHarness(true);
      const view = await host.mount();
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input') as HTMLInputElement;
      if (source === 'cell') await waitFor(() => expect(input.value).toBe('initial'));
      act(() => input.focus());
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: 'unfinished' } });
      const blur = spyOn(input, 'blur');
      input.addEventListener('blur', () => {
        input.value = 'final composed text';
        fireEvent.compositionEnd(input);
      }, { once: true });
      restorers.push(() => blur.mockRestore());
      const bold = view.container.querySelector<HTMLButtonElement>('button[aria-label="Bold"]')!;
      await act(async () => fireEvent.click(bold));
      expect(blur).toHaveBeenCalled();
      await waitFor(() => expect(host.sent).toHaveLength(2));
      expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'final composed text'] } });
      expect(host.sent[1]).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'bold' } } });
      await act(async () => {
        fireEvent.change(input, { target: { value: 'final composed text' } });
        fireEvent.compositionEnd(input);
        for (const command of host.sent) host.ack(command, { paint: true });
      });
      await advance();
      expect(host.sent.filter(({ kind }) => kind === 'editCell')).toHaveLength(1);
      expect(host.cells.get('0:0:0')).toBe('final composed text');
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('final composed text');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      const sink = view.getByTestId(source === 'cell' ? 'xlsx-keyboard-field' : 'xlsx-formula-input');
      expect(document.activeElement).toBe(sink);
      if (source === 'cell') {
        fireEvent.keyDown(document.activeElement!, { key: 'F2' });
        await waitFor(() => expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('final composed text'));
      } else {
        fireEvent.change(document.activeElement!, { target: { value: 'final composed textx' } });
        expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('final composed textx');
        fireEvent.keyDown(document.activeElement!, { key: 'Enter' });
        await waitFor(() => expect(host.sent.filter(({ kind }) => kind === 'editCell')).toHaveLength(2));
        const edits = host.sent.filter(({ kind }) => kind === 'editCell');
        expect(edits[edits.length - 1]).toMatchObject({ payload: { args: [0, 0, 0, 'final composed textx'] } });
      }
    });

    it(`preserves host dialog focus after saving ${source} IME composition`, async () => {
      const host = peerlessHarness(false, false, true);
      const dialog = render(<input aria-label="Save dialog input" />);
      const hostInput = dialog.getByRole('textbox', { name: 'Save dialog input' });
      const saved = mock(() => hostInput.focus());
      const view = await host.mount(saved);
      if (source === 'cell') fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input') as HTMLInputElement;
      if (source === 'cell') await waitFor(() => expect(input.value).toBe('initial'));
      act(() => input.focus());
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: 'unfinished' } });
      input.addEventListener('blur', () => {
        input.value = 'final composed text';
        fireEvent.compositionEnd(input);
      }, { once: true });
      await act(async () => fireEvent.click(view.getByTestId('xlsx-save')));
      await waitFor(() => expect(host.sent).toHaveLength(1));
      expect(host.sent[0]).toMatchObject({ kind: 'editCell', payload: { args: [0, 0, 0, 'final composed text'] } });
      await act(async () => {
        fireEvent.change(input, { target: { value: 'final composed text' } });
        fireEvent.compositionEnd(input);
        host.ack(host.sent[0], { paint: true });
      });
      await advance();
      await waitFor(() => expect(saved).toHaveBeenCalledTimes(1));
      expect(host.session.save).toHaveBeenCalledTimes(1);
      expect(host.sent).toHaveLength(1);
      expect(host.cells.get('0:0:0')).toBe('final composed text');
      expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
      expect(document.activeElement === hostInput).toBe(true);
    });
  }

});

describe('remote proposal freshness', () => {
  for (const status of ['applied', 'noop'] as const) {
    it(`keeps remote proposals ahead of a pending refresh after an ${status} update`, async () => {
      const available = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(true);
      restorers.push(() => available.mockRestore());
      const host = collaborativePeerlessHarness();
      const view = await host.mount();
      await act(async () => { await host.commands().execute('proposalsPanel', { open: true }); });
      const stale = await host.commandAt(0);
      const updating = host.replica.async!.applyUpdate(Uint8Array.of(3));
      const remote = await host.commandAt(1);
      await act(async () => {
        host.ack(stale, { result: { proposals: [{ id: 'old', agentId: 'agent', note: 'Old remote preview', cells: [] }] } });
        host.ack(remote, { status, result: { remoteUpdate: true,
          proposals: [{ id: 'fresh', agentId: 'agent', note: 'Fresh remote preview', cells: [] }] } });
        await updating;
      });
      expect(view.queryByText('Old remote preview') === null).toBe(true);
      expect(view.queryByText('Fresh remote preview') !== null).toBe(true);
      expect(host.sent).toHaveLength(2);
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
    });
  }
});

it('applies a later arrow after a pending data jump in keyboard order', async () => {
  const host = peerlessHarness();
  const answer = deferred<xlsx.SelectionData>();
  host.selectionData.mockReturnValueOnce(answer.promise);
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
  fireEvent.keyDown(scroll, { key: 'ArrowRight' });
  await act(async () => answer.resolve({ edge: { row: 179, col: 0 } }));
  expect(host.sent.filter((command) => command.kind === 'select').map((command) => command.payload.selection.activeCell))
    .toEqual([{ row: 179, col: 0 }, { row: 179, col: 1 }]);
  expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B180');
});


it('resolves a legacy name-box destination before typing while hydration waits', async () => {
  const host = harness();
  const hydration = deferred<WorkbookHandle>();
  const answer = deferred<xlsx.SelectionData>();
  host.hydrate.mockReturnValue(hydration.promise);
  host.sessionMethods.selectionData.mockImplementation(async (_sheet, row, col) =>
    row >= 99 && row <= 100 && col >= 3 && col <= 4 ? answer.promise : { merge: null });
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
  await opened();
  const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
  fireEvent.change(name, { target: { value: 'E101' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
  expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  await act(async () => answer.resolve({ merge: { top: 99, left: 3, bottom: 100, right: 4 } }));
  expect(name.value).toBe('D100');
  expect((view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('t');
  await act(async () => fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' }));
  expect(name.value).toBe('D102');
  await act(async () => hydration.resolve(host.peer));
  await advance();
  expect(host.cells.get('0:99:3')).toBe('t');
  expect(host.cells.has('0:100:4')).toBe(false);
});

it('commits legacy queued a Enter b Enter into two cells while hydration and lookup wait', async () => {
  const host = harness();
  const hydration = deferred<WorkbookHandle>();
  const answer = deferred<xlsx.SelectionData>();
  host.hydrate.mockReturnValue(hydration.promise);
  host.sessionMethods.selectionData.mockImplementation(async (_sheet, row) => row === 99 ? answer.promise : { merge: null });
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
  await opened();
  const name = view.getByTestId('xlsx-name-box');
  fireEvent.change(name, { target: { value: 'D100' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  const scroll = view.getByTestId('xlsx-scroll');
  for (const key of ['a', 'Enter', 'b', 'Enter']) fireEvent.keyDown(scroll, { key });
  expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
  await act(async () => answer.resolve({ merge: { top: 99, left: 3, bottom: 100, right: 4 } }));
  await advance();
  await act(async () => hydration.resolve(host.peer));
  await advance();
  expect([host.cells.get('0:99:3'), host.cells.get('0:101:3')]).toEqual(['a', 'b']);
});

it('keeps painted plain arrows local before and after legacy hydration', async () => {
  const host = harness();
  const hydration = deferred<WorkbookHandle>();
  host.hydrate.mockReturnValue(hydration.promise);
  const region = spyOn(host.peer, 'selectionData');
  const merges = spyOn(host.peer, 'mergedRanges');
  restorers.push(() => region.mockRestore(), () => merges.mockRestore());
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
  await opened();
  const scroll = view.getByTestId('xlsx-scroll');
  const steps = () => {
    for (const key of ['ArrowDown', 'ArrowRight', 'ArrowUp', 'ArrowLeft']) fireEvent.keyDown(scroll, { key });
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
  };
  host.sessionMethods.selectionData.mockClear();
  steps();
  expect(host.sessionMethods.selectionData).not.toHaveBeenCalled();
  await act(async () => hydration.resolve(host.peer));
  await advance();
  region.mockClear();
  merges.mockClear();
  steps();
  expect(region).not.toHaveBeenCalled();
  expect(merges.mock.calls.filter(([, range]) => range === 'A1:XFD1048576')).toHaveLength(1);
  expect(host.sessionMethods.selectionData).not.toHaveBeenCalled();
});

it('keeps every legacy formula character visible and commits abc after a pending lookup', async () => {
  const host = harness();
  const hydration = deferred<WorkbookHandle>();
  const answer = deferred<xlsx.SelectionData>();
  host.hydrate.mockReturnValue(hydration.promise);
  host.sessionMethods.selectionData.mockImplementation(async (_sheet, row) => row >= 99 ? answer.promise : { merge: null });
  const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen />);
  await opened();
  const name = view.getByTestId('xlsx-name-box');
  fireEvent.change(name, { target: { value: 'E101' } });
  fireEvent.keyDown(name, { key: 'Enter' });
  const input = view.getByTestId('xlsx-formula-input') as HTMLInputElement;
  act(() => input.focus());
  fireEvent.change(input, { target: { value: '' } });
  for (const character of 'abc') fireEvent.change(input, { target: { value: input.value + character } });
  const displayed = input.value;
  fireEvent.keyDown(input, { key: 'Enter' });
  await act(async () => answer.resolve({ merge: { top: 99, left: 3, bottom: 100, right: 4 } }));
  await advance();
  await act(async () => hydration.resolve(host.peer));
  await advance();
  expect({ displayed, committed: host.cells.get('0:99:3') }).toEqual({ displayed: 'abc', committed: 'abc' });
});

for (const status of ['applied', 'noop'] as const) {
  it(`peerless ${status} remote update reports onChange and onDocumentChange like the in-thread route`, async () => {
    const host = collaborativePeerlessHarness();
    const versions: string[] = [];
    let changes = 0;
    await host.mount(undefined, false, { onChange: () => changes++,
      onDocumentChange: ({ version }) => versions.push(version) });
    const updating = host.replica.async!.applyUpdate(new TextEncoder().encode('remote edit'));
    const remote = await host.commandAt(0);
    await act(async () => {
      host.ack(remote, { status, paint: true });
      await updating;
    });
    expect(changes).toBe(status === 'applied' ? 1 : 0);
    expect(versions).toEqual(status === 'applied' ? [host.session.confirmedBasis.version] : []);
  });
}

it('peerless host props set initial zoom and root style and notify versions', async () => {
  const host = peerlessHarness();
  const changes: string[] = [];
  const view = await host.mount(undefined, false, { initialZoom: 2, style: { height: 321 },
    onDocumentChange: ({ version }) => changes.push(version) });
  expect(host.commands().getState('zoom').value).toBe(2);
  expect(view.getByRole('application').style.height).toBe('321px');
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
  fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'host change' } });
  fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
  const command = await host.commandAt(0);
  await act(async () => { host.ack(command, { paint: true }); });
  expect(changes).toEqual([host.session.confirmedBasis.version]);
});

function peerlessPictureHarness() {
  const host = peerlessHarness();
  const assetId = 'xl/media/image1.png';
  const frame = host.frame.getMockImplementation()!;
  host.frame.mockImplementation(async (...args) => {
    const result = await frame(...args);
    return { ...result, displayList: { ...result.displayList,
      commands: [{ op: 'image', assetId, x: 10, y: 20, w: 30, h: 40 }] } };
  });
  const mediaBytes = mock(async (_assetId: string) => new Uint8Array([
    137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0, 0, 0, 0,
    0, 0, 0, 0, 73, 68, 65, 84, 0, 0, 0, 0,
  ]).buffer);
  Object.assign(host.session.call, { mediaBytes });
  const bitmap = { width: 2, height: 2, close: mock(() => {}) };
  const decoded = deferred<ImageBitmap>();
  const decodeImage = Object.getOwnPropertyDescriptor(globalThis, 'createImageBitmap');
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true,
    value: mock<() => Promise<ImageBitmap>>(async () => ({ width: 2, height: 2, close() {} }))
      .mockReturnValueOnce(decoded.promise) });
  restorers.push(() => {
    if (decodeImage) Object.defineProperty(globalThis, 'createImageBitmap', decodeImage);
    else Reflect.deleteProperty(globalThis, 'createImageBitmap');
  });
  const drawImage = mock((..._args: Parameters<CanvasRenderingContext2D['drawImage']>) => {});
  const context = {
    save() {}, restore() {}, setTransform() {}, beginPath() {}, rect() {}, clip() {}, clearRect() {}, drawImage,
  } as unknown as CanvasRenderingContext2D;
  const paint = spyOn(xlsx, 'paintDisplayList').mockImplementation((_context, list, dpr, origin, options) =>
    paintDisplayList(context, list, dpr, origin, options));
  restorers.push(() => paint.mockRestore());
  return { ...host, assetId, mediaBytes, bitmap, decoded, drawImage };
}

it('peerless paints pictures through a resolveImage that reads the image part from the session', async () => {
  const host = peerlessPictureHarness();
  await host.mount();
  await waitFor(() => expect(host.mediaBytes).toHaveBeenCalledTimes(1));
  await act(async () => { for (const command of [...host.sent]) host.ack(command); });
  await advance();
  expect(host.drawImage).not.toHaveBeenCalled();
  await act(async () => { host.decoded.resolve(host.bitmap); });
  await advance();
  expect(host.drawImage).toHaveBeenCalledWith(host.bitmap, 0, 0, 2, 2, 10, 20, 30, 40);
  expect(host.mediaBytes.mock.calls).toEqual([[host.assetId]]);
});

for (const event of ['session failure', 'workbook replacement', 'unmount'] as const) {
  it(`peerless disposes worksheet pictures on ${event}`, async () => {
    const host = peerlessPictureHarness();
    const view = await host.mount();
    await act(async () => { host.decoded.resolve(host.bitmap); });
    await advance();
    expect(host.bitmap.close).not.toHaveBeenCalled();

    if (event === 'workbook replacement') {
      host.open.mockResolvedValueOnce({ ...host.session, commandIdentity: { session: 'replacement', incarnation: 'worker' } });
    }
    await act(async () => {
      if (event === 'session failure') host.fail(new SessionFailure('crash', 'Worker stopped'));
      else if (event === 'workbook replacement') host.replace(view);
      else view.unmount();
    });
    expect(host.bitmap.close).toHaveBeenCalledTimes(1);
    if (event === 'workbook replacement') {
      await advance();
      expect(host.ready).toHaveBeenCalledTimes(2);
      expect(host.mediaBytes.mock.calls).toEqual([[host.assetId], [host.assetId]]);
    }
  });
}

it('peerless shows no tab for a sheet the edit state marks hidden', async () => {
  const host = peerlessHarness();
  (host.session.editState as { sheets?: unknown[] }).sheets = [
    { id: 'sheet:0', index: 0, name: 'First' }, { id: 'sheet:1', index: 1, name: 'Second', hidden: true },
  ];
  const view = await host.mount();
  expect(view.queryByRole('tab', { name: 'Second' })).toBeNull();
  expect(view.getByRole('tab', { name: 'First' })).not.toBeNull();
});

const hiddenBetween = [
  { id: 'sheet:0', index: 0, name: 'First' }, { id: 'sheet:1', index: 1, name: 'Second', hidden: true },
  { id: 'sheet:2', index: 2, name: 'Third' },
];

it('peerless announces the position among shown tabs', async () => {
  const host = peerlessHarness();
  (host.session.editState as { sheets?: unknown[] }).sheets = hiddenBetween;
  const view = await host.mount();
  const scroll = view.getByTestId('xlsx-scroll');
  const region = view.getByTestId('xlsx-live-region');
  await act(async () => { scroll.focus(); });
  await waitFor(async () => {
    await advance();
    expect(region.textContent).toContain('A1');
  }, MOUNTED);
  await act(async () => { fireEvent.keyDown(scroll, { key: 'PageDown', ctrlKey: true }); });
  await waitFor(() => expect(host.sent.some((entry) => entry.kind === 'setActiveSheet')).toBe(true), MOUNTED);
  const command = host.sent.find((entry) => entry.kind === 'setActiveSheet');
  if (!command || command.kind !== 'setActiveSheet') throw new Error('Expected a sheet command');
  await act(async () => host.ack(command, { selection: command.payload.selection, paint: true }));
  await waitFor(async () => {
    await advance();
    expect(region.textContent).toContain('Third, sheet 2 of 2');
  }, MOUNTED);
});

it('peerless prefetches the next shown sheet across a hidden sheet', async () => {
  const host = peerlessHarness();
  (host.session.editState as { sheets?: unknown[] }).sheets = hiddenBetween;
  await host.mount();
  await waitFor(async () => {
    await advance();
    expect(host.frame.mock.calls.some(([, options]) => options?.sheet === 2)).toBe(true);
  }, MOUNTED);
  expect(host.sheetView).not.toHaveBeenCalledWith(1);
});

it('peerless keeps the active hidden tab until navigating to a visible sheet', async () => {
  const host = peerlessHarness();
  Object.assign(host.session.editState, { sheets: hiddenBetween, activeSheet: 1 });
  const view = await host.mount();
  expect(view.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true');
  await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Third' })); });
  expect(view.getByRole('tab', { name: 'Third' }).getAttribute('aria-selected')).toBe('true');
  expect(view.queryByRole('tab', { name: 'Second' })).toBeNull();
});

it('peerless Ctrl+PageDown steps over a hidden sheet', async () => {
  const host = peerlessHarness();
  (host.session.editState as { sheets?: unknown[] }).sheets = hiddenBetween;
  const view = await host.mount();
  await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'PageDown', ctrlKey: true }); });
  await waitFor(() => expect(host.sent.filter((command) => command.kind === 'setActiveSheet')).toHaveLength(1));
  const switched = host.sent.find((command) => command.kind === 'setActiveSheet')!;
  if (switched.kind !== 'setActiveSheet') throw new Error('Expected a sheet command');
  expect(switched.payload.args).toEqual([2]);
});

it('peerless names the grid for the active sheet when a hidden sheet comes before it', async () => {
  const host = peerlessHarness();
  (host.session.editState as { sheets?: unknown[]; activeSheet?: number }).sheets = hiddenBetween;
  (host.session.editState as { activeSheet?: number }).activeSheet = 2;
  const view = await host.mount(undefined, false, { i18n: { a11y: { gridLabel: 'Grid of {sheet}' } } });
  await waitFor(() => expect(view.getByRole('grid', { name: 'Grid of Third' })).not.toBeNull());
});

for (const [callback, downloadOnSave, downloads] of [
  [true, undefined, 0], [false, undefined, 1], [true, true, 1], [false, false, 0],
] as const) {
  it(`peerless command save delivers callback=${callback} download=${downloadOnSave}`, async () => {
    const host = peerlessHarness();
    const saves: Uint8Array[] = [];
    const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
    restorers.push(() => click.mockRestore());
    await host.mount(callback ? (bytes) => saves.push(bytes) : undefined, false, { downloadOnSave });
    await act(async () => { await host.commands().execute('save', null); });
    expect(saves).toHaveLength(callback ? 1 : 0);
    expect(click).toHaveBeenCalledTimes(downloads);
  });
}

it('peerless shows the supplied indicator while the workbook opens', async () => {
  const host = peerlessHarness();
  const pending = deferred<WorkbookSession>();
  host.open.mockReturnValue(pending.promise);
  const view = render(host.asyncEditor({ loadingIndicator: <span>Workbook opening</span> }));
  await waitFor(() => expect(view.queryByText('Workbook opening')).not.toBeNull());
  await act(async () => { pending.resolve(host.session); });
  await opened();
  await waitFor(() => expect(view.queryByText('Workbook opening')).toBeNull());
});

it('peerless shows the indicator in a status layer over the workspace that leaves the root children as they are', async () => {
  const host = peerlessHarness();
  const pending = deferred<WorkbookSession>();
  host.open.mockReturnValue(pending.promise);
  const ready = mock((_api: XlsxAsyncEditorApi) => {});
  const onError = mock((_error: Error) => {});
  const rootChildren = (root: HTMLElement) => Array.from(root.children)
    .map((child) => child.getAttribute('data-testid') ?? child.getAttribute('role') ?? child.tagName);
  const view = render(host.asyncEditor({ onReady: ready, onError }));
  await waitFor(() => expect(view.queryByTestId('xlsx-workspace')).not.toBeNull());
  const plain = rootChildren(view.getByRole('application'));
  expect(plain).toContain('xlsx-toolbar');
  expect(plain).toContain('xlsx-workspace');
  view.rerender(host.asyncEditor({ onReady: ready, onError,
    loadingIndicator: <div data-testid="host-indicator" style={{ height: '100%' }}>Workbook opening</div> }));
  await waitFor(() => expect(view.queryByTestId('host-indicator')).not.toBeNull());
  const root = view.getByRole('application');
  expect(rootChildren(root)).toEqual(plain);
  const indicator = view.getByTestId('host-indicator');
  const layer = indicator.closest('[data-testid="xlsx-loading"]') as HTMLElement;
  expect(root.style.position).toBe('relative');
  expect(layer).not.toBe(indicator);
  expect(layer.getAttribute('data-testid')).toBe('xlsx-loading');
  expect(layer.getAttribute('role')).toBe('status');
  expect(layer.style.position).toBe('absolute');
  expect(layer.style.pointerEvents).toBe('none');
  const workspace = view.getByTestId('xlsx-workspace');
  expect(layer.parentElement).toBe(workspace);
  expect(workspace.parentElement).toBe(root);
  await act(async () => { pending.resolve(host.session); });
  await opened();
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  await waitFor(() => expect(view.queryByTestId('xlsx-loading')).toBeNull());
  expect(view.queryByTestId('host-indicator')).toBeNull();
  expect(onError).not.toHaveBeenCalled();
});

it('peerless anchors the loading layer to the workspace when the host style makes the root static', async () => {
  const host = peerlessHarness();
  const pending = deferred<WorkbookSession>();
  host.open.mockReturnValue(pending.promise);
  const view = render(host.asyncEditor({ style: { position: 'static' },
    loadingIndicator: <div data-testid="host-indicator">Workbook opening</div> }));
  await waitFor(() => expect(view.queryByTestId('xlsx-workspace')).not.toBeNull());
  const root = view.getByRole('application');
  const layer = view.getByTestId('xlsx-loading');
  expect(root.style.position).toBe('static');
  let anchor = layer.parentElement;
  while (anchor && !['relative', 'absolute', 'fixed', 'sticky'].includes(anchor.style.position)) anchor = anchor.parentElement;
  expect(anchor).toBe(view.getByTestId('xlsx-workspace'));
  expect(root.contains(anchor)).toBe(true);
  await act(async () => { pending.resolve(host.session); });
  await opened();
  await waitFor(() => expect(view.queryByTestId('xlsx-loading')).toBeNull());
});

it('peerless shows a numeric 0 indicator in the loading layer', async () => {
  const host = peerlessHarness();
  const pending = deferred<WorkbookSession>();
  host.open.mockReturnValue(pending.promise);
  const view = render(host.asyncEditor({ loadingIndicator: 0 }));
  await waitFor(() => expect(view.queryByTestId('xlsx-workspace')).not.toBeNull());
  expect(view.queryByTestId('xlsx-loading')?.textContent).toBe('0');
  await act(async () => { pending.resolve(host.session); });
  await opened();
  await waitFor(() => expect(view.queryByTestId('xlsx-loading')).toBeNull());
});

for (const indicator of ['', false, null] as const) it(`peerless renders no loading layer for the indicator ${JSON.stringify(indicator)}`, async () => {
  const host = peerlessHarness();
  const pending = deferred<WorkbookSession>();
  host.open.mockReturnValue(pending.promise);
  const view = render(host.asyncEditor({ loadingIndicator: indicator }));
  await waitFor(() => expect(view.queryByTestId('xlsx-workspace')).not.toBeNull());
  expect(view.queryByTestId('xlsx-loading')).toBeNull();
  await act(async () => { pending.resolve(host.session); });
  await opened();
});


for (const range of [false, true]) it(`T18: XL ${range ? 'range' : 'cell'} selection settles once with its painted anchor`, async () => {
  harness(true);
  const clock = selectionWindow();
  const events: XlsxPluginEvent[] = [];
  const anchors: Array<XlsxAnchorGeometryResult | null> = [];
  let settledAt = 0;
  const plugin = defineXlsxPlugin({ id: 'matrix-legacy', createState: () => null,
    onEvent(context, event) {
      events.push(event);
      if (event.type === 'selection-settle') {
        settledAt = Date.now();
        anchors.push(context.geometry?.getAnchorGeometry({ kind: 'selection' }) ?? null);
      }
    } });
  try {
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen plugins={[plugin]} showToolbar={false} />);
    await opened(); await advance();
    await act(async () => { await clock.tick(350); });
    events.length = 0; anchors.length = 0;
    const selectedAt = Date.now();
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown', shiftKey: range }); });
    await advance();
    expect(anchors).toEqual([]);
    await waitFor(() => expect(anchors).toHaveLength(1));
    expect(anchors).toMatchObject([{ ok: true }]);
    expect(settledAt - selectedAt).toBeGreaterThanOrEqual(350);
    expect(events.filter(event => event.type === 'selection-settle')).toMatchObject([{ source: 'keyboard' }]);
    await act(async () => { await clock.tick(700); });
    expect(anchors).toHaveLength(1);
  } finally { cleanup(); }
});

for (const outcome of ['painted', 'never-paints'] as const) it(`${outcome === 'painted' ? 'T19' : 'T19c'}: XL settle ${outcome === 'painted' ? 'follows the pending paint with an ok anchor' : 'exits the bounded paint wait'}`, async () => {
  const host = harness(true);
  const clock = selectionWindow();
  const gate = deferred<void>();
  const anchors: Array<XlsxAnchorGeometryResult | null> = [];
  let context: XlsxPluginContext<null> | undefined;
  const plugin = defineXlsxPlugin({ id: 'matrix-paint', createState: () => null,
    onEvent(next, event) {
      context = next;
      if (event.type === 'selection-settle') anchors.push(next.geometry?.getAnchorGeometry({ kind: 'selection' }) ?? null);
    } });
  try {
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen plugins={[plugin]} showToolbar={false} />);
    await opened(); await advance();
    await act(async () => { await clock.tick(350); });
    anchors.length = 0;
    const frame = host.sessionMethods.frame.getMockImplementation()!;
    let held = false;
    host.sessionMethods.frame.mockImplementation(async (...args) => {
      const answer = await frame(...args); held = true; await gate.promise; return answer;
    });
    await act(async () => {
      const scroll = view.getByTestId('xlsx-scroll');
      fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true });
      scroll.scrollTop = 24; fireEvent.scroll(scroll);
    });
    await tick();
    expect(held).toBe(true);
    await act(async () => { await clock.tick(350); });
    expect(anchors).toEqual([]);
    expect(context!.snapshot.selectionSettled).toBe(false);
    if (outcome === 'painted') {
      await act(async () => { gate.resolve(); });
      await advance();
      expect(anchors).toMatchObject([{ ok: true }]);
    } else {
      await act(async () => { await clock.expire(() => anchors.length > 0); });
      expect(anchors).toHaveLength(1);
    }
    expect(context!.snapshot.selectionSettled).toBe(true);
    await act(async () => { await clock.tick(700); });
    expect(anchors).toHaveLength(1);
  } finally { gate.resolve(); cleanup(); }
});


it('T19b: XL offscreen selection settles with layout-unavailable', async () => {
  harness(true);
  const clock = selectionWindow();
  const anchors: Array<XlsxAnchorGeometryResult | null> = [];
  const plugin = defineXlsxPlugin({ id: 'matrix-offscreen', createState: () => null,
    onEvent(context, event) {
      if (event.type === 'selection-settle') anchors.push(context.geometry?.getAnchorGeometry({ kind: 'selection' }) ?? null);
    } });
  try {
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen plugins={[plugin]} showToolbar={false} />);
    await opened(); await advance();
    await act(async () => { await clock.tick(350); });
    anchors.length = 0;
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'PageDown' }); });
    await advance();
    await act(async () => { await clock.tick(350); });
    expect(anchors).toMatchObject([{ ok: false, failure: { code: 'layout-unavailable' } }]);
    await act(async () => { await clock.tick(700); });
    expect(anchors).toHaveLength(1);
  } finally { cleanup(); }
});

it('T20: XL chart selection settles with missing-target', async () => {
  const host = harness(true);
  host.charts.push({ id: 'chart', label: 'Chart', movable: false, resizable: false,
    rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
  const clock = selectionWindow();
  const anchors: Array<XlsxAnchorGeometryResult | null> = [];
  let chartId: string | null | undefined;
  const plugin = defineXlsxPlugin({ id: 'matrix-chart', createState: () => null,
    onEvent(context, event) {
      chartId = context.snapshot.selection?.chartId;
      if (event.type === 'selection-settle') anchors.push(context.geometry?.getAnchorGeometry({ kind: 'selection' }) ?? null);
    } });
  try {
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen plugins={[plugin]} showToolbar={false} />);
    await opened(); await advance();
    await act(async () => { await clock.tick(350); });
    anchors.length = 0;
    await act(async () => {
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { button: 0, clientX: 120, clientY: 120 });
      fireEvent.mouseUp(window, { button: 0, clientX: 120, clientY: 120 });
    });
    await advance();
    await act(async () => { await clock.tick(350); });
    expect(chartId).toBe('chart');
    expect(anchors).toMatchObject([{ ok: false, failure: { code: 'missing-target' } }]);
    await act(async () => { await clock.tick(700); });
    expect(anchors).toHaveLength(1);
  } finally { cleanup(); }
});

describe('workbook worker editor header interactions', () => {
  const mountLegacy = async () => {
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} showSheetHeaders />);
    await opened();
    return view;
  };
  // the accessible mirror reports every selected cell the frame painted, so a
  // whole-track selection is visible there however far past the window it reaches.
  const selectedAddresses = (view: ReturnType<typeof render>) =>
    Array.from(view.queryAllByRole('gridcell', { selected: true }) as Element[],
      (cell) => (cell.textContent ?? '').split(',')[0]!.trim());

  it('hides the header bands by default in the legacy editor', async () => {
    harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    expect(view.queryByTestId('xlsx-grid')).toBeNull();
    expect(view.queryByTestId('xlsx-column-headers')).toBeNull();
    expect(view.queryByTestId('xlsx-row-headers')).toBeNull();
  });

  it('hides the header bands by default in the peerless editor', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: undefined });
    expect(view.queryByTestId('xlsx-grid')).toBeNull();
    expect(view.queryByTestId('xlsx-column-headers')).toBeNull();
    expect(view.queryByTestId('xlsx-row-headers')).toBeNull();
  });

  it('sends no ops when a whole-sheet row boundary is dragged in the peerless editor', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    await act(async () => { fireEvent.click(view.getByTestId('xlsx-grid-corner')); });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    const band = view.getByTestId('xlsx-row-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 20, clientY: 24, pointerId: 8 });
    fireEvent.pointerMove(band, { clientX: 20, clientY: 56, pointerId: 8 });
    fireEvent.pointerUp(band, { button: 0, clientX: 20, clientY: 56, pointerId: 8 });
    await act(async () => {});
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([]);
  });

  it('sends no ops when a whole-sheet row boundary is dragged in the legacy editor', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    const view = await mountLegacy();
    fireEvent.click(view.getByTestId('xlsx-grid-corner'));
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    const band = view.getByTestId('xlsx-row-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 20, clientY: 24, pointerId: 8 });
    fireEvent.pointerMove(band, { clientX: 20, clientY: 56, pointerId: 8 });
    fireEvent.pointerUp(band, { clientX: 20, clientY: 56, pointerId: 8 });
    expect(applyOps).not.toHaveBeenCalled();
  });

  it('selects the whole column from the column header', async () => {
    harness();
    const view = await mountLegacy();
    fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="0"]')!);
    await waitFor(() => expect(selectedAddresses(view).length).toBeGreaterThan(1));
    expect(selectedAddresses(view).every((address) => address.startsWith('A'))).toBe(true);
    expect(selectedAddresses(view)).toEqual(['A1', 'A2', 'A3', 'A4']);
  });

  it('selects the whole sheet from the corner above the row numbers', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult =>
      ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    const view = await mountLegacy();
    // the raw selection is what the accessible mirror receives, so its range is
    // the sheet's own extent rather than the painted window's.
    const a11y = spyOn(xlsx, 'buildA11yGrid');
    restorers.push(() => a11y.mockRestore());
    fireEvent.click(view.getByTestId('xlsx-grid-corner'));
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    const calls = a11y.mock.calls;
    expect(calls[calls.length - 1]![1]).toEqual({
      anchor: { row: 0, col: 0 },
      focus: { row: 0, col: 0 },
      range: { top: 0, left: 0, bottom: XLSX_MAX_ROWS - 1, right: XLSX_MAX_COLUMNS - 1 },
    } satisfies Selection);
    expect(applyOps).not.toHaveBeenCalled();
  });

  it('drops a dragged legacy chart and disarms its move when a column header is pressed', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = await mountLegacy();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseMove(view.getByTestId('xlsx-scroll'), { clientX: 150, clientY: 140, buttons: 1 });
    expect(view.getByTestId('xlsx-chart-selection').style.transform).toBe('translate(30px, 20px)');
    fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="0"]')!);
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
    fireEvent.mouseUp(window, { clientX: 150, clientY: 140, button: 0 });
    await act(async () => {});
    expect(host.editMethods.moveChart).not.toHaveBeenCalled();
  });

  it('drops a resizing legacy chart when the select-all corner is pressed', async () => {
    const host = harness();
    host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
      rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
    const view = await mountLegacy();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    fireEvent.pointerDown(view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!, { pointerId: 1, clientX: 300, clientY: 200, button: 0 });
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 330, clientY: 220 });
    expect(view.getByTestId('xlsx-chart-selection').style.width).toBe('230px');
    fireEvent.click(view.getByTestId('xlsx-grid-corner'));
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 330, clientY: 220, button: 0 });
    await act(async () => {});
    expect(host.editMethods.resizeChart).not.toHaveBeenCalled();
    expect(host.editMethods.moveChart).not.toHaveBeenCalled();
  });

  for (const target of ['a column header', 'the select-all corner']) {
    it(`drops a resizing peerless chart when ${target} is pressed`, async () => {
      const host = peerlessHarness();
      host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: true,
        rect: { x: 192, y: 96, w: 192, h: 96 }, clip: { x: 192, y: 96, w: 192, h: 96 } });
      const view = await host.mount(undefined, false, { showSheetHeaders: true });
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
      fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
      await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
      fireEvent.pointerDown(view.getAllByTestId('xlsx-chart-resize-handle')
        .find((handle) => handle.getAttribute('data-handle') === 'se')!, { pointerId: 1, clientX: 384, clientY: 192, button: 0 });
      fireEvent.pointerMove(window, { pointerId: 1, clientX: 404, clientY: 202 });
      expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy();
      await act(async () => {
        if (target === 'a column header') {
          fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="0"]')!);
        } else {
          fireEvent.click(view.getByTestId('xlsx-grid-corner'));
        }
      });
      await waitFor(() => expect(view.queryByTestId('xlsx-chart-selection')).toBeNull());
      expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
      fireEvent.pointerUp(window, { pointerId: 1, clientX: 404, clientY: 202, button: 0 });
      await act(async () => {});
      expect(host.sent.filter((command) => command.kind === 'resizeChart')).toEqual([]);
    });

    it(`disarms a dragged peerless chart move when ${target} is pressed`, async () => {
      const host = peerlessHarness();
      host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: true,
        rect: { x: 192, y: 96, w: 192, h: 96 }, clip: { x: 192, y: 96, w: 192, h: 96 } });
      const view = await host.mount(undefined, false, { showSheetHeaders: true });
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
      fireEvent.mouseMove(view.getByTestId('xlsx-scroll'), { clientX: 240, clientY: 130, buttons: 1 });
      await act(async () => {
        if (target === 'a column header') {
          fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="0"]')!);
        } else {
          fireEvent.click(view.getByTestId('xlsx-grid-corner'));
        }
      });
      fireEvent.mouseUp(window, { clientX: 240, clientY: 130, button: 0 });
      await act(async () => {});
      expect(host.sent.filter((command) => command.kind === 'moveChart')).toEqual([]);
      await act(async () => { for (const command of host.sent) host.ack(command); });
      expect(await host.commands().execute('save', null))
        .not.toMatchObject({ ok: false, failure: { code: 'gesture-active' } });
    });

    it(`ends a peerless chart resize when ${target} is pressed`, async () => {
      const host = peerlessHarness();
      host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: true,
        rect: { x: 192, y: 96, w: 192, h: 96 }, clip: { x: 192, y: 96, w: 192, h: 96 } });
      const view = await host.mount(undefined, false, { showSheetHeaders: true });
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
      fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
      await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
      const width = view.getByTestId('xlsx-chart-selection').style.width;
      fireEvent.pointerDown(view.getAllByTestId('xlsx-chart-resize-handle')
        .find((handle) => handle.getAttribute('data-handle') === 'se')!, { pointerId: 1, clientX: 384, clientY: 192, button: 0 });
      fireEvent.pointerMove(window, { pointerId: 1, clientX: 404, clientY: 202 });
      await act(async () => {
        if (target === 'a column header') {
          fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="0"]')!);
        } else {
          fireEvent.click(view.getByTestId('xlsx-grid-corner'));
        }
      });
      await act(async () => { for (const command of host.sent) host.ack(command); });
      expect(await host.commands().execute('save', null))
        .not.toMatchObject({ ok: false, failure: { code: 'gesture-active' } });
      // the chart is selected again, so a still-live resize would preview and commit on it.
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
      fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
      await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
      fireEvent.pointerMove(window, { pointerId: 1, clientX: 444, clientY: 222 });
      expect(view.getByTestId('xlsx-chart-selection').style.width).toBe(width);
      fireEvent.pointerUp(window, { pointerId: 1, clientX: 444, clientY: 222, button: 0 });
      await act(async () => {});
      expect(host.sent.filter((command) => command.kind === 'resizeChart')).toEqual([]);
    });

    it(`ends a legacy chart resize when ${target} is pressed`, async () => {
      const host = harness();
      host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: true,
        rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
      let api!: XlsxWorkerEditorApi;
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} showSheetHeaders
        onReady={(value) => { api = value; }} />);
      await opened();
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
      fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
      fireEvent.pointerDown(view.getAllByTestId('xlsx-chart-resize-handle')
        .find((handle) => handle.getAttribute('data-handle') === 'se')!, { pointerId: 1, clientX: 300, clientY: 200, button: 0 });
      fireEvent.pointerMove(window, { pointerId: 1, clientX: 330, clientY: 220 });
      expect(view.getByTestId('xlsx-chart-selection').style.width).toBe('230px');
      if (target === 'a column header') {
        fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="0"]')!);
      } else {
        fireEvent.click(view.getByTestId('xlsx-grid-corner'));
      }
      let saved!: unknown;
      await act(async () => { saved = await api.commands.execute('save', null); });
      expect(saved).not.toMatchObject({ ok: false, failure: { code: 'gesture-active' } });
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
      fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
      fireEvent.pointerMove(window, { pointerId: 1, clientX: 360, clientY: 240 });
      expect(view.getByTestId('xlsx-chart-selection').style.width).toBe('200px');
      fireEvent.pointerUp(window, { pointerId: 1, clientX: 360, clientY: 240, button: 0 });
      await act(async () => {});
      expect(host.editMethods.resizeChart).not.toHaveBeenCalled();
    });
  }

  const peerlessChart = { id: 'chart', label: 'Chart', movable: true, resizable: true,
    rect: { x: 192, y: 96, w: 192, h: 96 }, clip: { x: 192, y: 96, w: 192, h: 96 } };
  const legacyChart = { id: 'chart:1', label: 'Chart', movable: true, resizable: true,
    rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } };

  it('keeps a peerless chart deselected when the corner is clicked over a whole-sheet selection', async () => {
    const host = peerlessHarness();
    host.charts.push(peerlessChart);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    await act(async () => { fireEvent.click(view.getByTestId('xlsx-grid-corner')); });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
    fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
    await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
    await act(async () => { fireEvent.click(view.getByTestId('xlsx-grid-corner')); });
    await waitFor(() => expect(view.queryByTestId('xlsx-chart-selection')).toBeNull());
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'Delete' });
    await act(async () => {});
    expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'clear' } } });
  });

  it('drops a peerless chart at pointer down on the corner over a whole-sheet selection', async () => {
    const host = peerlessHarness();
    host.charts.push(peerlessChart);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    await act(async () => { fireEvent.click(view.getByTestId('xlsx-grid-corner')); });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
    fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
    await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
    await act(async () => { fireEvent.pointerDown(view.getByTestId('xlsx-grid-corner'), { pointerId: 2, button: 0 }); });
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    await act(async () => { fireEvent.click(view.getByTestId('xlsx-grid-corner')); });
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'Delete' });
    await act(async () => {});
    expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'applyOps', payload: { toolbar: { id: 'clear' } } });
  });

  it('drops a legacy chart at pointer down on the corner over a whole-sheet selection', async () => {
    const host = harness();
    host.charts.push(legacyChart);
    const view = await mountLegacy();
    fireEvent.click(view.getByTestId('xlsx-grid-corner'));
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy();
    fireEvent.pointerDown(view.getByTestId('xlsx-grid-corner'), { pointerId: 2, button: 0 });
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    fireEvent.click(view.getByTestId('xlsx-grid-corner'));
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
  });

  it('ends a peerless chart resize at pointer down on the corner, before any release', async () => {
    const host = peerlessHarness();
    host.charts.push(peerlessChart);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
    fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
    await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
    fireEvent.pointerDown(view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!, { pointerId: 1, clientX: 384, clientY: 192, button: 0 });
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 404, clientY: 202 });
    await act(async () => { fireEvent.pointerDown(view.getByTestId('xlsx-grid-corner'), { pointerId: 2, button: 0 }); });
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(await host.commands().execute('save', null))
      .not.toMatchObject({ ok: false, failure: { code: 'gesture-active' } });
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 404, clientY: 202, button: 0 });
    await act(async () => {});
    expect(host.sent.filter((command) => command.kind === 'resizeChart')).toEqual([]);
  });

  it('ends a legacy chart resize at pointer down on the corner, before any release', async () => {
    const host = harness();
    host.charts.push(legacyChart);
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} showSheetHeaders
      onReady={(value) => { api = value; }} />);
    await opened();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    fireEvent.pointerDown(view.getAllByTestId('xlsx-chart-resize-handle')
      .find((handle) => handle.getAttribute('data-handle') === 'se')!, { pointerId: 1, clientX: 300, clientY: 200, button: 0 });
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 330, clientY: 220 });
    fireEvent.pointerDown(view.getByTestId('xlsx-grid-corner'), { pointerId: 2, button: 0 });
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    let saved!: unknown;
    await act(async () => { saved = await api.commands.execute('save', null); });
    expect(saved).not.toMatchObject({ ok: false, failure: { code: 'gesture-active' } });
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 330, clientY: 220, button: 0 });
    await act(async () => {});
    expect(host.editMethods.resizeChart).not.toHaveBeenCalled();
  });

  it('drops a peerless chart at pointer down on a column resize edge and still resizes the column', async () => {
    const host = peerlessHarness();
    host.charts.push(peerlessChart);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
    fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
    await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
    const band = view.getByTestId('xlsx-column-headers');
    await act(async () => { fireEvent.pointerDown(band, { button: 0, clientX: 192, clientY: 0, pointerId: 4 }); });
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
    fireEvent.pointerMove(band, { clientX: 227, clientY: 0, pointerId: 4 });
    fireEvent.pointerUp(band, { clientX: 227, clientY: 0, pointerId: 4 });
    await waitFor(() => expect(host.sent.filter((command) => command.kind === 'applyOps')).toHaveLength(1));
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([
      expect.objectContaining({ payload: { args: [[
        { type: 'setColWidth', sheet: 0, col: 1, width: 18 },
      ]] } }),
    ]);
    expect(host.sent.filter((command) => command.kind === 'resizeChart')).toEqual([]);
  });

  it('drops a legacy chart at pointer down on a column resize edge and still resizes the column', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    host.charts.push(legacyChart);
    const view = await mountLegacy();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy();
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 192, clientY: 0, pointerId: 4 });
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
    fireEvent.pointerMove(band, { clientX: 227, clientY: 0, pointerId: 4 });
    fireEvent.pointerUp(band, { clientX: 227, clientY: 0, pointerId: 4 });
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([{ type: 'setColWidth', sheet: 0, col: 1, width: 18 }]);
    expect(host.editMethods.resizeChart).not.toHaveBeenCalled();
  });

  it('drops a peerless chart when the header menu opens on an already selected column', async () => {
    const host = peerlessHarness();
    host.charts.push(peerlessChart);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    const header = view.getByTestId('xlsx-column-headers').querySelector('[data-col="1"]')!;
    await act(async () => { fireEvent.mouseDown(header); });
    await waitFor(() => expect(selectedAddresses(view).every((address) => address.startsWith('B'))).toBe(true));
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
    fireEvent.mouseUp(window, { clientX: 210, clientY: 110, button: 0 });
    await waitFor(() => expect(view.getAllByTestId('xlsx-chart-resize-handle')).toHaveLength(8));
    fireEvent.contextMenu(header, { button: 2, clientX: 120, clientY: 8 });
    await waitFor(() => view.getByTestId('xlsx-column-header-menu'));
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
  });

  it('drops a legacy chart when the header menu opens on a column', async () => {
    const host = harness();
    host.charts.push(legacyChart);
    const view = await mountLegacy();
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy();
    const header = view.getByTestId('xlsx-column-headers').querySelector('[data-col="1"]')!;
    fireEvent.contextMenu(header, { button: 2, clientX: 120, clientY: 8 });
    await waitFor(() => view.getByTestId('xlsx-column-header-menu'));
    expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
  });

  for (const axis of ['col', 'row'] as const) {
    const label = (view: ReturnType<typeof render>) => view.getByTestId(axis === 'col' ? 'xlsx-column-headers' : 'xlsx-row-headers')
      .querySelector(axis === 'col' ? '[data-col="1"]' : '[data-row="1"]')!;
    const menu = axis === 'col' ? 'xlsx-column-header-menu' : 'xlsx-row-header-menu';

    it(`ends a peerless chart move at a right-button press on a ${axis} header, before its menu opens`, async () => {
      const host = peerlessHarness();
      host.charts.push(peerlessChart);
      const view = await host.mount(undefined, false, { showSheetHeaders: true });
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 210, clientY: 110, button: 0 });
      await waitFor(() => expect(view.getByTestId('xlsx-chart-selection')).toBeTruthy());
      fireEvent.mouseMove(view.getByTestId('xlsx-scroll'), { clientX: 240, clientY: 130, buttons: 1 });
      await act(async () => { fireEvent.pointerDown(label(view), { pointerId: 2, button: 2 }); });
      expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
      expect(view.queryByTestId(menu)).toBeNull();
      fireEvent.contextMenu(label(view), { button: 2, clientX: 120, clientY: 30 });
      await waitFor(() => view.getByTestId(menu));
      fireEvent.mouseUp(window, { clientX: 240, clientY: 130, button: 0 });
      await act(async () => {});
      expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
      expect(host.sent.filter((command) => command.kind === 'moveChart')).toEqual([]);
    });

    it(`ends a legacy chart move at a right-button press on a ${axis} header, before its menu opens`, async () => {
      const host = harness();
      host.charts.push(legacyChart);
      const view = await mountLegacy();
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
      fireEvent.mouseMove(view.getByTestId('xlsx-scroll'), { clientX: 150, clientY: 140, buttons: 1 });
      expect(view.getByTestId('xlsx-chart-selection').style.transform).toBe('translate(30px, 20px)');
      fireEvent.pointerDown(label(view), { pointerId: 2, button: 2 });
      expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
      expect(view.queryByTestId(menu)).toBeNull();
      fireEvent.contextMenu(label(view), { button: 2, clientX: 120, clientY: 30 });
      await waitFor(() => view.getByTestId(menu));
      fireEvent.mouseUp(window, { clientX: 150, clientY: 140, button: 0 });
      await act(async () => {});
      expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
      expect(host.editMethods.moveChart).not.toHaveBeenCalled();
    });
  }

  it('anchors a shifted column header on the pressed track, not on a merged cell', async () => {
    const host = harness();
    widen(host.sessionMethods.frame);
    // B1:C1 is merged; C's header sits inside it.
    Object.assign(host.peerMethods, { mergedRanges: () => [{ start: { row: 0, col: 1 }, end: { row: 0, col: 2 } }] });
    const view = await mountLegacy();
    // the harness paints 96px tracks, so C's label is the one holding C1.
    fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="2"]')!);
    await waitFor(() => expect(selectedAddresses(view)).toEqual(
      ['C1', 'C2', 'C3', 'C4']));
    // the anchor stays on C, so a shifted press on D grows C:D, never B:D.
    fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="3"]')!,
      { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toEqual(
      ['C1', 'D1', 'C2', 'D2', 'C3', 'D3', 'C4', 'D4']));
  });

  it('opens the column header menu and inserts a column through the structural op helper', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    const view = await mountLegacy();
    const header = view.getByTestId('xlsx-column-headers').querySelector('[data-col="1"]')!;
    fireEvent.contextMenu(header, { button: 2, clientX: 120, clientY: 8 });
    const menu = await waitFor(() => view.getByTestId('xlsx-column-header-menu'));
    // the press selects the menu's own track, so the visible selection matches it.
    await waitFor(() => expect(selectedAddresses(view).every((address) => address.startsWith('B'))).toBe(true));
    expect(selectedAddresses(view)).toHaveLength(4);
    fireEvent.click(within(menu).getByRole('menuitem', { name: /Insert columns left/ }));
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([{ type: 'insertCols', sheet: 0, at: 1, count: 1 }]);
  });

  it('writes pending cell input before a header structural op applies', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => {
      host.log.push('applyOps');
      return { applied: true, sheetInfo: host.peerMethods.sheetInfo() };
    });
    Object.assign(host.editMethods, { applyOps });
    const acknowledgment = deferred<void>();
    workbookEditPeerInternals.get(host.edits)!.whenAcknowledged = () => acknowledgment.promise;
    const view = await mountLegacy();
    // a typed cell committed while its acknowledgement is still outstanding, so
    // live input owns the coordinates when the header gesture starts.
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 't' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'pending text' } });
    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    fireEvent.contextMenu(view.getByTestId('xlsx-column-headers').querySelector('[data-col="1"]')!,
      { button: 2, clientX: 120, clientY: 8 });
    const menu = await waitFor(() => view.getByTestId('xlsx-column-header-menu'));
    fireEvent.click(within(menu).getByRole('menuitem', { name: /Insert columns left/ }));
    // the op must queue behind the input instead of applying over the top.
    expect(applyOps).not.toHaveBeenCalled();
    await act(async () => acknowledgment.resolve());
    await waitFor(() => expect(applyOps).toHaveBeenCalledTimes(1));
    const written = host.log.indexOf('edit:0:0:0:pending text');
    expect(written).toBeGreaterThanOrEqual(0);
    expect(written).toBeLessThan(host.log.indexOf('applyOps'));
  });

  it('freezes the columns left of the header the menu opened on', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    const view = await mountLegacy();
    const header = view.getByTestId('xlsx-column-headers').querySelector('[data-col="1"]')!;
    fireEvent.contextMenu(header, { button: 2, clientX: 120, clientY: 8 });
    const menu = await waitFor(() => view.getByTestId('xlsx-column-header-menu'));
    fireEvent.click(within(menu).getByRole('menuitem', { name: 'Freeze column A' }));
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([{ type: 'setFreezePane', sheet: 0,
      pane: { rows: 0, cols: 1, top_left: { row: 0, col: 1 } } }]);
  });

  it('freezes from the header menu through the peerless applyOps command', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    const header = view.getByTestId('xlsx-column-headers').querySelector('[data-col="1"]')!;
    fireEvent.contextMenu(header, { button: 2, clientX: 120, clientY: 8 });
    const menu = await waitFor(() => view.getByTestId('xlsx-column-header-menu'));
    fireEvent.click(within(menu).getByRole('menuitem', { name: 'Freeze column A' }));
    await waitFor(() => expect(host.sent.some((command) => command.kind === 'applyOps')).toBe(true));
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([
      expect.objectContaining({ payload: { args: [[{ type: 'setFreezePane', sheet: 0,
        pane: { rows: 0, cols: 1, top_left: { row: 0, col: 1 } } }]] } }),
    ]);
  });

  // The run fixtures press a track the harness window stops short of, so the
  // painted frame is widened on both axes.
  const paintWideTracks = (frame: FrameMock) => {
    const base = frame.getMockImplementation()!;
    frame.mockImplementation(async (viewport, options) => {
      const paintedFrame = await base(viewport, options);
      const { grid } = paintedFrame.displayList;
      if (!grid) return paintedFrame;
      return { ...paintedFrame, displayList: { ...paintedFrame.displayList, grid: { ...grid,
        colIndices: Array.from({ length: 9 }, (_, index) => index),
        colOffsets: Array.from({ length: 10 }, (_, index) => index * 96),
        rowIndices: Array.from({ length: 9 }, (_, index) => index),
        rowOffsets: Array.from({ length: 10 }, (_, index) => index * 24) } } };
    });
  };
  it('writes a dragged column width in characters, not pixels', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    const view = await mountLegacy();
    // the harness paints 96px columns, so the A/B boundary sits at 96px.
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 96, clientY: 0, pointerId: 1 });
    fireEvent.pointerMove(band, { clientX: 131, clientY: 0, pointerId: 1 });
    fireEvent.pointerUp(band, { clientX: 131, clientY: 0, pointerId: 1 });
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([{ type: 'setColWidth', sheet: 0, col: 0, width: 18 }]);
  });

  it('resizes the whole selected legacy column run in one edit', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    widen(host.sessionMethods.frame);
    const view = await mountLegacy();
    // B:D as whole columns: the anchor is B and the shift-press ends at D.
    fireEvent.mouseDown(columnLabel(view, 1));
    fireEvent.mouseDown(columnLabel(view, 3), { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    const band = view.getByTestId('xlsx-column-headers');
    // 96px tracks: the D/E boundary sits at 384px; 35px right is a 131px D.
    fireEvent.pointerDown(band, { button: 0, clientX: 384, clientY: 12, pointerId: 3 });
    fireEvent.pointerMove(band, { clientX: 419, clientY: 12, pointerId: 3 });
    fireEvent.pointerUp(band, { clientX: 419, clientY: 12, pointerId: 3 });
    // one applyOps call, so the whole-run drag is one undo step.
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([
      { type: 'setColWidth', sheet: 0, col: 1, width: 18 },
      { type: 'setColWidth', sheet: 0, col: 2, width: 18 },
      { type: 'setColWidth', sheet: 0, col: 3, width: 18 },
    ]);
  });

  it('resizes the whole selected peerless column run in one transaction', async () => {
    const host = peerlessHarness();
    widen(host.frame);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    fireEvent.mouseDown(columnLabel(view, 1));
    fireEvent.mouseDown(columnLabel(view, 3), { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 384, clientY: 12, pointerId: 3 });
    fireEvent.pointerMove(band, { clientX: 419, clientY: 12, pointerId: 3 });
    fireEvent.pointerUp(band, { button: 0, clientX: 419, clientY: 12, pointerId: 3 });
    await waitFor(() => expect(host.sent.filter((command) => command.kind === 'applyOps')).toHaveLength(1));
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([
      expect.objectContaining({ payload: { args: [[
        { type: 'setColWidth', sheet: 0, col: 1, width: 18 },
        { type: 'setColWidth', sheet: 0, col: 2, width: 18 },
        { type: 'setColWidth', sheet: 0, col: 3, width: 18 },
      ]] } }),
    ]);
  });

  it('resizes a lone legacy column from its boundary with one op', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    const view = await mountLegacy();
    // no whole-track selection: the B/C boundary widens B alone.
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 192, clientY: 0, pointerId: 4 });
    fireEvent.pointerMove(band, { clientX: 227, clientY: 0, pointerId: 4 });
    fireEvent.pointerUp(band, { clientX: 227, clientY: 0, pointerId: 4 });
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([{ type: 'setColWidth', sheet: 0, col: 1, width: 18 }]);
  });

  it('resizes a lone peerless column from its boundary with one transaction', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 192, clientY: 0, pointerId: 4 });
    fireEvent.pointerMove(band, { clientX: 227, clientY: 0, pointerId: 4 });
    fireEvent.pointerUp(band, { clientX: 227, clientY: 0, pointerId: 4 });
    await waitFor(() => expect(host.sent.filter((command) => command.kind === 'applyOps')).toHaveLength(1));
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([
      expect.objectContaining({ payload: { args: [[
        { type: 'setColWidth', sheet: 0, col: 1, width: 18 },
      ]] } }),
    ]);
  });

  it('resizes the whole selected legacy row run in one edit', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    paintWideTracks(host.sessionMethods.frame);
    const view = await mountLegacy();
    // rows 2:4 as whole rows: the anchor is row 2 and the shift-press row 4.
    fireEvent.mouseDown(rowLabel(view, 1));
    fireEvent.mouseDown(rowLabel(view, 3), { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(27));
    const band = view.getByTestId('xlsx-row-headers');
    // 24px rows: the row 4/5 boundary sits at 96px; 32px down is a 56px row.
    fireEvent.pointerDown(band, { button: 0, clientX: 20, clientY: 96, pointerId: 5 });
    fireEvent.pointerMove(band, { clientX: 20, clientY: 128, pointerId: 5 });
    fireEvent.pointerUp(band, { clientX: 20, clientY: 128, pointerId: 5 });
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([
      { type: 'setRowHeight', sheet: 0, row: 1, height: 42 },
      { type: 'setRowHeight', sheet: 0, row: 2, height: 42 },
      { type: 'setRowHeight', sheet: 0, row: 3, height: 42 },
    ]);
  });

  it('resizes the whole selected peerless row run in one transaction', async () => {
    const host = peerlessHarness();
    paintWideTracks(host.frame);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    fireEvent.mouseDown(rowLabel(view, 1));
    fireEvent.mouseDown(rowLabel(view, 3), { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(27));
    const band = view.getByTestId('xlsx-row-headers');
    fireEvent.pointerDown(band, { button: 0, clientX: 20, clientY: 96, pointerId: 5 });
    fireEvent.pointerMove(band, { clientX: 20, clientY: 128, pointerId: 5 });
    fireEvent.pointerUp(band, { button: 0, clientX: 20, clientY: 128, pointerId: 5 });
    await waitFor(() => expect(host.sent.filter((command) => command.kind === 'applyOps')).toHaveLength(1));
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([
      expect.objectContaining({ payload: { args: [[
        { type: 'setRowHeight', sheet: 0, row: 1, height: 42 },
        { type: 'setRowHeight', sheet: 0, row: 2, height: 42 },
        { type: 'setRowHeight', sheet: 0, row: 3, height: 42 },
      ]] } }),
    ]);
  });

  it('dragging a selected column header sends no move op in the legacy editor', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    const view = await mountLegacy();
    fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="0"]')!);
    await waitFor(() => expect(selectedAddresses(view)
      .filter((address) => address.startsWith('A'))).toHaveLength(4));
    // the harness paints 96px columns: A's label centre is at 48, and 150 is
    // past B's midpoint (144).
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.pointerDown(band.querySelector('[data-col="0"]')!, {
      button: 0, clientX: 48, clientY: 0, pointerId: 1 });
    fireEvent.pointerMove(band, { clientX: 150, clientY: 0, pointerId: 1 });
    fireEvent.pointerUp(band, { clientX: 150, clientY: 0, pointerId: 1 });
    expect(applyOps).not.toHaveBeenCalled();
  });

  // The harness paints A:C, but the drag in these tests runs across D:F and
  // lands in H, so the frame both the band and the a11y mirror read has to hold
  // those tracks. Only the grid widens: the commands, and therefore the painted
  // cells, stay as the rest of the file expects.
  const wideGrid = (list: DisplayList): DisplayList => {
    const { grid } = list;
    if (!grid) return list;
    return { ...list, grid: { ...grid,
      colIndices: Array.from({ length: 8 }, (_, index) => index),
      colOffsets: Array.from({ length: 9 }, (_, index) => index * 96) } };
  };
  type SessionFrame = (viewport: xlsx.Viewport, options?: { sheet?: number }) => Promise<xlsx.WorkbookFrame>;
  interface FrameMock {
    getMockImplementation(): SessionFrame | undefined;
    mockImplementation(implementation: SessionFrame): unknown;
  }
  interface HeaderView {
    getByTestId(id: string): HTMLElement;
  }
  const widen = (frame: FrameMock) => {
    const base = frame.getMockImplementation()!;
    frame.mockImplementation(async (viewport, options) => {
      const paintedFrame = await base(viewport, options);
      return { ...paintedFrame, displayList: wideGrid(paintedFrame.displayList) };
    });
  };
  // 96px tracks, so every label centre sits 48px into its track and the band
  // rect happy-dom reports starts at the origin.
  const columnLabel = (view: HeaderView, index: number) =>
    view.getByTestId('xlsx-column-headers').querySelector(`[data-col="${index}"]`)!;
  const rowLabel = (view: HeaderView, index: number) =>
    view.getByTestId('xlsx-row-headers').querySelector(`[data-row="${index}"]`)!;
  // D:F with every painted row: the whole-track selection, as the a11y mirror sees it.
  const selectedThroughF = ['D1', 'E1', 'F1', 'D2', 'E2', 'F2', 'D3', 'E3', 'F3', 'D4', 'E4', 'F4'];

  it('extends the legacy header selection across a dragged column band without an edit', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    widen(host.sessionMethods.frame);
    const view = await mountLegacy();
    const band = view.getByTestId('xlsx-column-headers');
    // the pointer press is what arms the drag; the label's own mousedown selects
    // D and so sets the anchor the drag grows from.
    fireEvent.pointerDown(columnLabel(view, 3), { button: 0, clientX: 336, clientY: 12, pointerId: 1 });
    fireEvent.mouseDown(columnLabel(view, 3), {});
    fireEvent.pointerMove(band, { clientX: 432, clientY: 12, pointerId: 1 });
    fireEvent.pointerMove(band, { clientX: 528, clientY: 12, pointerId: 1 });
    fireEvent.pointerUp(band, { clientX: 528, clientY: 12, pointerId: 1 });
    await waitFor(() => expect(selectedAddresses(view)).toEqual(selectedThroughF));
    expect(applyOps).not.toHaveBeenCalled();
  });

  it('dragging a header inside a selected run sends no move op in the legacy editor', async () => {
    const host = harness();
    const applyOps = mock((_ops: unknown[]): EditResult => ({ applied: true, sheetInfo: host.peerMethods.sheetInfo() }));
    Object.assign(host.editMethods, { applyOps });
    widen(host.sessionMethods.frame);
    const view = await mountLegacy();
    const band = view.getByTestId('xlsx-column-headers');
    // A:C is a whole-column selection; every track in it is selected in full.
    fireEvent.mouseDown(columnLabel(view, 0));
    fireEvent.mouseDown(columnLabel(view, 2), { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    fireEvent.pointerDown(columnLabel(view, 1), { button: 0, clientX: 144, clientY: 12, pointerId: 2 });
    fireEvent.pointerMove(band, { clientX: 337, clientY: 12, pointerId: 2 });
    fireEvent.pointerUp(band, { clientX: 337, clientY: 12, pointerId: 2 });
    expect(applyOps).not.toHaveBeenCalled();
  });

  it('dragging a selected header past a merged range sends no move in the legacy editor', async () => {
    const host = harness();
    let api!: XlsxWorkerEditorApi;
    const applyOps = mock((_ops: unknown[]): EditResult => {
      throw new Error('cannot move sheet 0 tracks: merged range B1:C1 crosses the moved tracks');
    });
    Object.assign(host.editMethods, { applyOps });
    // B1:C1 is merged, so the engine refuses to tear it when B moves past D.
    Object.assign(host.peerMethods, { mergedRanges: () => [{ start: { row: 0, col: 1 }, end: { row: 0, col: 2 } }] });
    widen(host.sessionMethods.frame);
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} showSheetHeaders
      onReady={(value) => { api = value; }} />);
    await opened();
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.mouseDown(columnLabel(view, 1));
    await waitFor(() => expect(selectedAddresses(view)).toEqual(['B1', 'B2', 'B3', 'B4']));
    // B is a whole-column selection; 337px is just past D's midpoint, across B1:C1.
    fireEvent.pointerDown(columnLabel(view, 1), { button: 0, clientX: 144, clientY: 12, pointerId: 7 });
    fireEvent.pointerMove(band, { clientX: 337, clientY: 12, pointerId: 7 });
    fireEvent.pointerUp(band, { clientX: 337, clientY: 12, pointerId: 7 });
    expect(applyOps).not.toHaveBeenCalled();
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(api.failure).toBeNull();
    const editing = api.editCellAsync(0, 0, 1, 'after refusal');
    await advance();
    await editing;
    expect(host.cells.get('0:0:1')).toBe('after refusal');
  });

  it('dragging a header inside a selected run sends no move op in the peerless editor', async () => {
    const host = peerlessHarness();
    widen(host.frame);
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    const band = view.getByTestId('xlsx-column-headers');
    fireEvent.mouseDown(columnLabel(view, 0));
    fireEvent.mouseDown(columnLabel(view, 2), { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([]);
    fireEvent.pointerDown(columnLabel(view, 1), { button: 0, clientX: 144, clientY: 12, pointerId: 2 });
    fireEvent.pointerMove(band, { clientX: 337, clientY: 12, pointerId: 2 });
    fireEvent.pointerUp(band, { clientX: 337, clientY: 12, pointerId: 2 });
    await act(async () => {});
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([]);
  });

  it('selects the whole sheet from the corner above the row numbers', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    await act(async () => { fireEvent.click(view.getByTestId('xlsx-grid-corner')); });
    // the host hears the selection as one `select` whose range is the sheet's
    // own extent, not the painted window's.
    expect(host.sent[host.sent.length - 1]).toMatchObject({ kind: 'select', payload: { selection: {
      sheetId: 'sheet:0',
      range: { kind: 'rowCol', start: { row: 0, col: 0 },
        end: { row: XLSX_MAX_ROWS - 1, col: XLSX_MAX_COLUMNS - 1 } },
      activeCell: { row: 0, col: 0 },
    } } });
    expect(host.sent.filter((command) => command.kind === 'applyOps')).toEqual([]);
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(12));
  });

  it('extends the legacy selection down a dragged row band', async () => {
    const host = harness();
    widen(host.sessionMethods.frame);
    const view = await mountLegacy();
    const band = view.getByTestId('xlsx-row-headers');
    // rows are 24px: row 1's centre is 12 and row 3's is 60.
    fireEvent.pointerDown(rowLabel(view, 0), { button: 0, clientX: 20, clientY: 12, pointerId: 1 });
    fireEvent.mouseDown(rowLabel(view, 0), {});
    fireEvent.pointerMove(band, { clientX: 20, clientY: 60, pointerId: 1 });
    fireEvent.pointerUp(band, { clientX: 20, clientY: 60, pointerId: 1 });
    // rows 1:3 across every painted column, read off the a11y grid.
    await waitFor(() => expect(selectedAddresses(view)).toEqual(
      [1, 2, 3].flatMap((row) => ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].map((column) => `${column}${row}`))));
  });

  // The marquee is an inset ring rather than an outline, on the snapped cell rect.
  const expectEdgeMarquee = (marquee: HTMLElement, snapped = { x: 0, y: 0, w: 96, h: 24 }) => {
    expect(marquee.style.boxShadow).toBe('inset 0 0 0 1px #217346');
    expect(marquee.style.left).toBe(`${snapped.x}px`);
    expect(marquee.style.top).toBe(`${snapped.y}px`);
    expect(marquee.style.width).toBe(`${snapped.w}px`);
    expect(marquee.style.height).toBe(`${snapped.h}px`);
    expect(marquee.style.outline).toBe('');
    expect(marquee.style.outlineOffset).toBe('');
    expect(marquee.style.background).toBe('');
    expect(marquee.style.backgroundColor).toBe('');
  };
  // The clear cell must not intersect any wash strip.
  const expectClear = (fills: HTMLElement[], cell: { left: number; top: number; right: number; bottom: number }) => {
    expect(fills.every((fill) => {
      const left = Number.parseFloat(fill.style.left);
      const top = Number.parseFloat(fill.style.top);
      return left + Number.parseFloat(fill.style.width) <= cell.left ||
        left >= cell.right || top + Number.parseFloat(fill.style.height) <= cell.top ||
        top >= cell.bottom;
    })).toBe(true);
  };
  const a1 = { left: 0, top: 0, right: 96, bottom: 24 };
  const a3 = { left: 0, top: 48, right: 96, bottom: 72 };

  it('draws the legacy worker marquee on the cell edge without a fill', async () => {
    harness();
    const view = await mountLegacy();
    expectEdgeMarquee(view.getByTestId('xlsx-selection') as HTMLElement);
    expect(view.queryAllByTestId('xlsx-selection-fill')).toHaveLength(0);
  });

  it('draws the peerless marquee on the cell edge without a fill', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    expectEdgeMarquee(await waitFor(() => view.getByTestId('xlsx-selection') as HTMLElement));
    expect(view.queryAllByTestId('xlsx-selection-fill')).toHaveLength(0);
  });

  // Without headers the marquee keeps its bordered, washed box on the cell rect.
  const untaggedOverlay = (view: ReturnType<typeof render>) => {
    const boxes = Array.from(view.getByTestId('xlsx-overlay-host').children)
      .filter((box) => !box.hasAttribute('data-testid'));
    expect(boxes).toHaveLength(1);
    return boxes[0] as HTMLElement;
  };
  const expectBorderedMarquee = (view: ReturnType<typeof render>, activeTestId?: string) => {
    const marquee = view.getByTestId('xlsx-selection') as HTMLElement;
    expect([marquee.style.border, marquee.style.background, marquee.style.boxShadow])
      .toEqual(['1px solid #217346', 'rgba(33, 115, 70, 0.12)', '']);
    expect([marquee.style.left, marquee.style.top, marquee.style.width, marquee.style.height])
      .toEqual(['0px', '0px', '96px', '24px']);
    expect(view.queryByTestId('xlsx-active-cell')).toBeNull();
    const active = activeTestId ? view.getByTestId(activeTestId) as HTMLElement : untaggedOverlay(view);
    expect([active.style.border, active.style.boxShadow, active.style.left, active.style.width, active.style.height])
      .toEqual(['2px solid #217346', '', '0px', '96px', '24px']);
    expect(view.queryAllByTestId('xlsx-selection-fill')).toHaveLength(0);
  };

  it('keeps the bordered legacy marquee without headers', async () => {
    harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} />);
    await opened();
    await waitFor(() => view.getByTestId('xlsx-selection'));
    expectBorderedMarquee(view);
  });

  it('keeps the bordered peerless marquee without headers', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    await waitFor(() => view.getByTestId('xlsx-selection'));
    expectBorderedMarquee(view, 'xlsx-focus');
  });

  for (const showSheetHeaders of [false, true]) {
    it(`frames a selected legacy chart with ${showSheetHeaders ? 'an edge outline' : 'a border'}`, async () => {
      const host = harness();
      host.charts.push({ id: 'chart:1', label: 'Chart', movable: true, resizable: false,
        rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
      const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
        showSheetHeaders={showSheetHeaders} />);
      await opened();
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
      const box = view.getByTestId('xlsx-chart-selection');
      expect([box.style.border, box.style.outlineOffset])
        .toEqual(showSheetHeaders ? ['', '-1px'] : ['2px solid #217346', '']);
      fireEvent.mouseUp(window, { clientX: 120, clientY: 120, button: 0 });
    });
  }

  it('washes the legacy range except its active cell', async () => {
    harness();
    const view = await mountLegacy();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true });
    fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true });
    // A1:A3, with the legacy surface's active box on the moved focus A3: the
    // wash covers rows 1-2 only.
    const fills = view.getAllByTestId('xlsx-selection-fill');
    expect(fills.map((fill) => [fill.style.left, fill.style.top, fill.style.width, fill.style.height]))
      .toEqual([['0px', '0px', '96px', '48px']]);
    expect(fills.every((fill) => fill.style.background === 'rgba(33, 115, 70, 0.12)')).toBe(true);
    expectClear(fills, a3);
    expect(view.getByTestId('xlsx-selection').style.height).toBe('72px');
    expect(view.getByTestId('xlsx-active-cell').style.height).toBe('26px');
  });

  it('washes the peerless range except its active cell', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true }); });
    await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true }); });
    const fills = view.getAllByTestId('xlsx-selection-fill');
    expect(fills.map((fill) => [fill.style.left, fill.style.top, fill.style.width, fill.style.height]))
      .toEqual([['0px', '24px', '96px', '48px']]);
    expect(fills.every((fill) => fill.style.background === 'rgba(33, 115, 70, 0.12)')).toBe(true);
    expectClear(fills, a1);
    expect(view.getByTestId('xlsx-selection').style.height).toBe('72px');
    expect(view.getByTestId('xlsx-active-cell').style.height).toBe('26px');
  });
});

describe('worker fill handle', () => {
  function dragHandle(
    view: RenderResult,
    from: { clientX: number; clientY: number },
    to: { clientX: number; clientY: number }
  ) {
    const handle = view.getByTestId('xlsx-fill-handle');
    fireEvent.pointerDown(handle, { button: 0, pointerId: 1, ...from });
    fireEvent.pointerMove(handle, { pointerId: 1, ...to });
    fireEvent.pointerUp(handle, { pointerId: 1, ...to });
  }

  it('sends one fillRange op through the legacy edit peer for a drag down', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} fillHandle
      onReady={() => {}} />);
    await opened();
    await advance();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());

    await act(async () => {
      dragHandle(view, { clientX: 144, clientY: 12 }, { clientX: 144, clientY: 60 });
    });
    await advance();

    expect(host.editMethods.fillRange).toHaveBeenCalledTimes(1);
    expect(host.editMethods.fillRange).toHaveBeenCalledWith(0, 'B1', 'B1:B3');
    expect(host.log).toContain('fill:0:B1:B1:B3');
  });

  it('previews and cancels a legacy worker drag on Escape without an engine op', async () => {
    const host = harness();
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} fillHandle
      onReady={() => {}} />);
    await opened();
    await advance();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    const handle = await waitFor(() => view.getByTestId('xlsx-fill-handle'));
    const from = { clientX: 144, clientY: 12 };
    const to = { clientX: 144, clientY: 60 };

    await act(async () => {
      fireEvent.pointerDown(handle, { button: 0, pointerId: 1, ...from });
      fireEvent.pointerMove(handle, { pointerId: 1, ...to });
    });
    expect(view.getByTestId('xlsx-fill-preview')).toBeDefined();
    fireEvent.keyDown(window, { key: 'Escape' });
    expect(view.queryByTestId('xlsx-fill-preview')).toBeNull();
    await act(async () => { fireEvent.pointerUp(handle, { pointerId: 1, ...to }); });
    await advance();

    expect(host.editMethods.fillRange).not.toHaveBeenCalled();
  });

  it('sends one fillRange command through the peerless coordinator for a drag right', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { fillHandle: true });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());

    await act(async () => {
      dragHandle(view, { clientX: 144, clientY: 12 }, { clientX: 250, clientY: 12 });
    });
    await waitFor(() => expect(host.sent.some((command) => command.kind === 'fillRange')).toBe(true));

    expect(host.sent.find((command) => command.kind === 'fillRange')).toMatchObject({
      kind: 'fillRange',
      payload: {
        args: [0, 'B1', 'B1:C1'],
        target: { sheetId: 'sheet:0' },
      },
    });
  });

  it('does not render the handle in a worker editor by default', async () => {
    harness();
    const legacy = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      onReady={() => {}} />);
    await opened();
    await advance();
    await act(async () => {
      fireEvent.mouseDown(legacy.getByTestId('xlsx-scroll'), { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await waitFor(() => expect(legacy.getByTestId('xlsx-selection')).toBeDefined());
    await advance();
    expect(legacy.queryByTestId('xlsx-fill-handle')).toBeNull();
    cleanup();
    await advance();

    const host = peerlessHarness();
    const view = await host.mount();
    await act(async () => {
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-selection')).toBeDefined());
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('reports a refused peerless fill without selecting past the source', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { fillHandle: true });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());

    await act(async () => {
      dragHandle(view, { clientX: 144, clientY: 12 }, { clientX: 144, clientY: 60 });
    });
    const fill = await waitFor(() => {
      const command = host.sent.find((entry) => entry.kind === 'fillRange');
      expect(command).toBeDefined();
      return command!;
    });
    await act(async () => {
      host.ack(fill, {
        status: 'refused',
        result: { failure: { code: 'unsupported', cause: 'table', message: 'fill cannot safely preserve Excel tables' } },
      });
    });

    await waitFor(() => expect(view.getByTestId('xlsx-input-refusal').textContent)
      .toBe("This edit can't be applied: a table uses cells it would move. The workbook is unchanged."));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
  });

  it('reports a refused peerless fill over linked cells with the fill message', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { fillHandle: true });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());

    await act(async () => {
      dragHandle(view, { clientX: 144, clientY: 12 }, { clientX: 144, clientY: 60 });
    });
    const fill = await waitFor(() => {
      const command = host.sent.find((entry) => entry.kind === 'fillRange');
      expect(command).toBeDefined();
      return command!;
    });
    await act(async () => {
      host.ack(fill, {
        status: 'refused',
        result: { failure: { code: 'unsupported', cause: 'fill', message: 'fill cannot safely preserve hyperlinks' } },
      });
    });

    await waitFor(() => expect(view.getByTestId('xlsx-input-refusal').textContent)
      .toBe("This fill can't be applied: it would change cells with links, notes or rules. The workbook is unchanged."));
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
  });

  type TrackKey = { key: string; ctrlKey?: boolean; shiftKey?: boolean };

  async function peerlessHandleAt(clientX: number, clientY: number) {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { fillHandle: true });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX, clientY });
      fireEvent.mouseUp(window, { button: 0, clientX, clientY });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());
    const press = async (init: TrackKey) => {
      const before = host.sent.length;
      await act(async () => { fireEvent.keyDown(scroll, init); });
      const sent = host.sent.slice(before);
      await act(async () => {
        for (const command of sent) host.ack(command);
      });
      await advance();
      return sent.filter((command) => command.kind === 'select').pop();
    };
    return { view, press };
  }

  async function legacyHandleAt(clientX: number, clientY: number) {
    harness();
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false} fillHandle
      onReady={(ready) => { api = ready; }} />);
    await opened();
    await advance();
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX, clientY });
      fireEvent.mouseUp(window, { button: 0, clientX, clientY });
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());
    const press = async (init: TrackKey) => {
      await act(async () => { fireEvent.keyDown(scroll, init); });
      await advance();
    };
    return { view, press, size: () => api.commands.getState('merge').value };
  }

  it('does not render the peerless handle once Ctrl+A selects the whole sheet', async () => {
    const { view, press } = await peerlessHandleAt(144, 12);

    expect(await press({ key: 'a', ctrlKey: true })).toMatchObject({ kind: 'select', payload: { selection: {
      range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 16_383 } },
    } } });

    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the peerless handle once Ctrl+Shift+Down selects a whole empty column', async () => {
    const { view, press } = await peerlessHandleAt(144, 12);
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');

    expect(await press({ key: 'ArrowDown', ctrlKey: true, shiftKey: true })).toMatchObject({ kind: 'select', payload: {
      selection: { range: { kind: 'rowCol', start: { row: 0, col: 1 }, end: { row: 1_048_575, col: 1 } } },
    } });

    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the peerless handle once Ctrl+Shift+Right selects a whole empty row', async () => {
    const { view, press } = await peerlessHandleAt(48, 36);
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A2');

    expect(await press({ key: 'ArrowRight', ctrlKey: true, shiftKey: true })).toMatchObject({ kind: 'select', payload: {
      selection: { range: { kind: 'rowCol', start: { row: 1, col: 0 }, end: { row: 1, col: 16_383 } } },
    } });

    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the legacy worker handle once Ctrl+A selects the whole sheet', async () => {
    const { view, press, size } = await legacyHandleAt(144, 12);

    for (let attempt = 0; attempt < 2 && size()?.rows !== 1_048_576; attempt++) {
      await press({ key: 'a', ctrlKey: true });
    }

    expect(size()).toEqual({ rows: 1_048_576, columns: 16_384 });
    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the legacy worker handle once Ctrl+Shift+Down selects a whole empty column', async () => {
    const { view, press, size } = await legacyHandleAt(144, 12);
    expect(size()).toEqual({ rows: 1, columns: 1 });
    expect(view.getByTestId('xlsx-fill-handle')).toBeDefined();

    await press({ key: 'ArrowDown', ctrlKey: true, shiftKey: true });

    expect(size()).toEqual({ rows: 1_048_576, columns: 1 });
    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the legacy worker handle once Ctrl+Shift+Right selects a whole empty row', async () => {
    const { view, press, size } = await legacyHandleAt(48, 36);
    expect(size()).toEqual({ rows: 1, columns: 1 });
    expect(view.getByTestId('xlsx-fill-handle')).toBeDefined();

    await press({ key: 'ArrowRight', ctrlKey: true, shiftKey: true });

    expect(size()).toEqual({ rows: 1, columns: 16_384 });
    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });
});

describe('fill handle with sheet headers', () => {
  it('renders no handle with headers and the fill handle both off', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: false, fillHandle: false });
    await act(async () => {
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-selection')).toBeDefined());
    expect(view.queryByTestId('xlsx-grid')).toBeNull();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
    expect(view.getByTestId('xlsx-focus')).toBeDefined();
    expect(view.queryByTestId('xlsx-active-cell')).toBeNull();
  });

  it('renders no handle with headers on and the fill handle off', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true, fillHandle: false });
    await act(async () => {
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { button: 0, clientX: 144, clientY: 12 });
      fireEvent.mouseUp(window, { button: 0, clientX: 144, clientY: 12 });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-selection')).toBeDefined());
    expect(view.getByTestId('xlsx-grid')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('anchors the handle on the range corner and fills B2:C3 down to B2:C4 with headers on', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true, fillHandle: true });
    const scroll = view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.mouseDown(scroll, { button: 0, clientX: 106, clientY: 34 });
      fireEvent.mouseMove(scroll, { clientX: 202, clientY: 58 });
      fireEvent.mouseUp(window);
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    const handle = await waitFor(() => view.getByTestId('xlsx-fill-handle'));
    const marquee = view.getByTestId('xlsx-selection');
    expect([marquee.style.left, marquee.style.top, marquee.style.width, marquee.style.height])
      .toEqual(['96px', '24px', '192px', '48px']);
    expect([handle.style.left, handle.style.top]).toEqual(['284px', '68px']);
    expect(parseFloat(handle.style.left) + 4).toBe(parseFloat(marquee.style.left) + parseFloat(marquee.style.width));
    expect(parseFloat(handle.style.top) + 4).toBe(parseFloat(marquee.style.top) + parseFloat(marquee.style.height));

    await act(async () => {
      fireEvent.pointerDown(handle, { button: 0, pointerId: 1, clientX: 284, clientY: 68 });
      fireEvent.pointerMove(handle, { pointerId: 1, clientX: 240, clientY: 84 });
      fireEvent.pointerUp(handle, { pointerId: 1, clientX: 240, clientY: 84 });
    });
    await waitFor(() => expect(host.sent.some((command) => command.kind === 'fillRange')).toBe(true));

    expect(host.sent.find((command) => command.kind === 'fillRange')).toMatchObject({
      kind: 'fillRange',
      payload: {
        args: [0, 'B2:C3', 'B2:C4'],
        target: { sheetId: 'sheet:0' },
      },
    });
  });

  async function peerlessHeaderHandle() {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true, fillHandle: true });
    await act(async () => {
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { button: 0, clientX: 106, clientY: 34 });
      fireEvent.mouseUp(window, { button: 0, clientX: 106, clientY: 34 });
    });
    await act(async () => {
      for (const command of host.sent) host.ack(command);
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());
    const gesture = async (fire: () => void) => {
      const before = host.sent.length;
      await act(async () => { fire(); });
      const sent = host.sent.slice(before);
      await act(async () => {
        for (const command of sent) host.ack(command);
      });
      await advance();
      return sent.filter((command) => command.kind === 'select').pop();
    };
    return { view, gesture };
  }

  async function legacyHeaderHandle() {
    harness();
    let api!: XlsxWorkerEditorApi;
    const view = render(<XlsxEditor legacySyncApi file={file} experimentalWorkerOpen showToolbar={false}
      showSheetHeaders fillHandle onReady={(ready) => { api = ready; }} />);
    await opened();
    await advance();
    await act(async () => {
      fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { button: 0, clientX: 106, clientY: 34 });
      fireEvent.mouseUp(window, { button: 0, clientX: 106, clientY: 34 });
    });
    await waitFor(() => expect(view.getByTestId('xlsx-fill-handle')).toBeDefined());
    const size = () => api.commands.getState('merge').value;
    expect(size()).toEqual({ rows: 1, columns: 1 });
    const gesture = async (fire: () => void) => {
      await act(async () => { fire(); });
      await advance();
    };
    return { view, gesture, size };
  }

  const columnHeader = (view: ReturnType<typeof render>, index: number) =>
    view.getByTestId('xlsx-column-headers').querySelector(`[data-col="${index}"]`)!;
  const rowHeader = (view: ReturnType<typeof render>, index: number) =>
    view.getByTestId('xlsx-row-headers').querySelector(`[data-row="${index}"]`)!;

  it('does not render the peerless handle once a column header selects the whole column', async () => {
    const { view, gesture } = await peerlessHeaderHandle();

    expect(await gesture(() => fireEvent.mouseDown(columnHeader(view, 0)))).toMatchObject({ kind: 'select', payload: {
      selection: { range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: XLSX_MAX_ROWS - 1, col: 0 } } },
    } });

    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the peerless handle once a row header selects the whole row', async () => {
    const { view, gesture } = await peerlessHeaderHandle();

    expect(await gesture(() => fireEvent.mouseDown(rowHeader(view, 0)))).toMatchObject({ kind: 'select', payload: {
      selection: { range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: XLSX_MAX_COLUMNS - 1 } } },
    } });

    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the peerless handle once the header corner selects the whole sheet', async () => {
    const { view, gesture } = await peerlessHeaderHandle();

    expect(await gesture(() => fireEvent.click(view.getByTestId('xlsx-grid-corner')))).toMatchObject({
      kind: 'select', payload: { selection: { range: { kind: 'rowCol', start: { row: 0, col: 0 },
        end: { row: XLSX_MAX_ROWS - 1, col: XLSX_MAX_COLUMNS - 1 } } } },
    });

    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the legacy worker handle once a column header selects the whole column', async () => {
    const { view, gesture, size } = await legacyHeaderHandle();

    await gesture(() => fireEvent.mouseDown(columnHeader(view, 0)));

    expect(size()).toEqual({ rows: 1_048_576, columns: 1 });
    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the legacy worker handle once a row header selects the whole row', async () => {
    const { view, gesture, size } = await legacyHeaderHandle();

    await gesture(() => fireEvent.mouseDown(rowHeader(view, 0)));

    expect(size()).toEqual({ rows: 1, columns: 16_384 });
    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the legacy worker handle once the header corner selects the whole sheet', async () => {
    const { view, gesture, size } = await legacyHeaderHandle();

    await gesture(() => fireEvent.click(view.getByTestId('xlsx-grid-corner')));

    expect(size()).toEqual({ rows: 1_048_576, columns: 16_384 });
    expect(view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });
});

describe('worksheet pictures', () => {
  const at = (x: number, y: number, w: number, h: number) => ({ rect: { x, y, w, h }, clip: { x, y, w, h } });
  const picture = { id: 'picture', label: 'Logo', movable: true, resizable: true, ...at(100, 100, 200, 100) };
  const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='),
    (byte) => byte.charCodeAt(0));
  const press = (view: ReturnType<typeof render>, x: number, y: number) => {
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: x, clientY: y, button: 0 });
    fireEvent.mouseUp(window, { clientX: x, clientY: y, button: 0 });
  };
  const handle = (view: ReturnType<typeof render>, name: string) => view.getAllByTestId('xlsx-chart-resize-handle')
    .find((entry) => entry.getAttribute('data-handle') === name)!;
  const sentPictures = (host: ReturnType<typeof peerlessHarness>) => host.sent
    .filter(({ kind }) => (kind as string).endsWith('Picture')).map(({ kind, payload }) => [kind, (payload as { args: unknown[] }).args]);

  it('takes the topmost of a chart and a picture, and drags the picture', async () => {
    const host = peerlessHarness();
    host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: true, order: 2, ...at(200, 100, 200, 100) });
    host.pictures.push({ ...picture, order: 1 }, { ...picture, id: 'above', order: 3, ...at(350, 100, 100, 100) });
    const view = await host.mount();
    press(view, 250, 120);
    expect(view.getByTestId('xlsx-chart-selection').getAttribute('data-chart-id')).toBe('chart');
    press(view, 380, 120);
    expect(view.getByTestId('xlsx-picture-selection').getAttribute('data-chart-id')).toBe('above');
    fireEvent.mouseDown(view.getByTestId('xlsx-scroll'), { clientX: 120, clientY: 120, button: 0 });
    fireEvent.mouseMove(view.getByTestId('xlsx-scroll'), { clientX: 150, clientY: 140, buttons: 1 });
    expect(view.getByTestId('xlsx-picture-selection').style.transform).toBe('translate(30px, 20px)');
    fireEvent.mouseUp(window, { clientX: 150, clientY: 140, button: 0 });
    await act(async () => {});
    expect(sentPictures(host)).toEqual([['movePicture', [0, 'picture', 30, 20]]]);
  });

  it('keeps the ratio at a corner unless Shift is held, and stretches at a side', async () => {
    const host = peerlessHarness();
    host.pictures.push(picture);
    const view = await host.mount();
    press(view, 120, 120);
    expect(handle(view, 'se').getAttribute('aria-label')).toBe('Resize image from the bottom-right corner');
    const drag = async (name: string, x: number, y: number, shiftKey = false) => {
      fireEvent.pointerDown(handle(view, name), { pointerId: 1, clientX: 0, clientY: 0, button: 0 });
      fireEvent.pointerMove(window, { pointerId: 1, clientX: x, clientY: y, shiftKey });
      fireEvent.pointerUp(window, { pointerId: 1, clientX: x, clientY: y, button: 0 });
      await act(async () => {});
    };
    await drag('se', 40, 5);
    await drag('nw', -10, -20);
    await drag('se', 40, 5, true);
    await drag('e', 40, 5);
    expect(sentPictures(host)).toEqual([
      ['resizePicture', [0, 'picture', { left: 0, top: 0, right: 40, bottom: 20 }]],
      ['resizePicture', [0, 'picture', { left: -40, top: -20, right: 0, bottom: 0 }]],
      ['resizePicture', [0, 'picture', { left: 0, top: 0, right: 40, bottom: 5 }]],
      ['resizePicture', [0, 'picture', { left: 0, top: 0, right: 40, bottom: 0 }]],
    ]);
  });

  it('removes the selected picture by the command and by its menu, in one step each, and offers neither for a chart', async () => {
    const host = peerlessHarness();
    host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: true, ...at(400, 100, 100, 100) });
    host.pictures.push({ ...picture, movable: false, resizable: false });
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const state = () => host.commands().getState('removeImage');
    expect(state()).toMatchObject({ enabled: false, disabledReason: { code: 'image-selection-required', message: 'Select an image first.' } });
    press(view, 420, 120);
    expect(state().enabled).toBe(false);
    await act(async () => { fireEvent.contextMenu(scroll, { button: 2, clientX: 420, clientY: 120 }); });
    expect(view.queryByRole('menuitem', { name: 'Remove image' })).toBeNull();
    for (const way of ['command', 'right press', 'menu key'] as const) {
      press(view, 120, 120);
      expect(state().enabled).toBe(true);
      if (way === 'command') await act(async () => { void host.commands().execute('removeImage', null); });
      else {
        await act(async () => { if (way === 'menu key') fireEvent.keyDown(scroll, { key: 'ContextMenu' }); else fireEvent.contextMenu(scroll, { button: 2, clientX: 120, clientY: 120 }); });
        await act(async () => { fireEvent.click(view.getByRole('menuitem', { name: 'Remove image' })); });
      }
      expect(view.queryByTestId('xlsx-picture-selection')).toBeNull();
      await act(async () => { for (const sent of host.sent.slice(-2)) host.ack(sent); });
    }
    expect(sentPictures(host)).toEqual(Array.from({ length: 3 }, () => ['removePicture', [0, 'picture']]));
  });

  const paste = async (view: ReturnType<typeof render>, texts: Record<string, string>) => {
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, { ...mod, key: 'v', code: 'KeyV' });
    fireEvent.paste(scroll, { clipboardData: { files: [new File([png], 'shot.png', { type: 'image/png' })],
      types: ['Files', ...Object.keys(texts)], getData: (type: string) => texts[type] ?? '' } });
    await act(async () => { await new Promise((resolve) => setTimeout(resolve, 20)); });
  };

  it('puts a pasted image on the active cell and selects it, also while another is selected', async () => {
    const host = peerlessHarness();
    host.pictures.push(picture);
    const view = await host.mount();
    await paste(view, {});
    expect(sentPictures(host)).toEqual([['addPicture', [0, 'A1', { contentType: 'image/png', bytes: png }]]]);
    host.pictures.push({ ...picture, id: 'pasted', ...at(0, 0, 50, 50) });
    await act(async () => { host.ack(host.sent[host.sent.length - 1]!, { paint: true, result: { pictureId: 'pasted' } }); });
    await waitFor(() => expect(view.getByTestId('xlsx-picture-selection').getAttribute('data-chart-id')).toBe('pasted'));
    await paste(view, {});
    expect(sentPictures(host)).toHaveLength(2);
  });

  it('puts an image on the sheet from the menu, as one command and without touching cells', async () => {
    const host = peerlessHarness();
    replaceClipboard('readText', async () => '');
    replaceClipboard('read', async () => [{ types: ['text/html', 'image/png'], getType: async () => new Blob([png], { type: 'image/png' }) }]);
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, { key: 'ContextMenu' });
    fireEvent.click(view.getByRole('menuitem', { name: 'Paste' }));
    await waitFor(() => expect(sentPictures(host)).toEqual([['addPicture', [0, 'A1', { contentType: 'image/png', bytes: png }]]]));
    expect(host.sent.filter(({ kind }) => kind === 'editCells')).toEqual([]);
    host.pictures.push({ ...picture, id: 'pasted', ...at(0, 0, 50, 50) });
    await act(async () => { host.ack(host.sent[host.sent.length - 1]!, { paint: true, result: { pictureId: 'pasted' } }); });
    await waitFor(() => expect(view.getByTestId('xlsx-picture-selection').getAttribute('data-chart-id')).toBe('pasted'));
  });

  it('says that a picture was declined, whichever way it was pasted', async () => {
    const host = peerlessHarness();
    replaceClipboard('readText', async () => '');
    replaceClipboard('read', async () => [{ types: ['image/png'], getType: async () => new Blob([png], { type: 'image/png' }) }]);
    const view = await host.mount();
    const declined = async () => {
      await waitFor(() => expect(host.sent[host.sent.length - 1]?.kind).toBe('addPicture'));
      await act(async () => { host.ack(host.sent[host.sent.length - 1]!, { status: 'refused' }); });
      await waitFor(() => expect(view.getByText("This edit can't be applied here. The workbook is unchanged.")).toBeTruthy());
    };
    await paste(view, {});
    await declined();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ContextMenu' });
    fireEvent.click(view.getByRole('menuitem', { name: 'Paste' }));
    await waitFor(() => expect(sentPictures(host)).toHaveLength(2));
    await declined();
    expect(view.queryByTestId('xlsx-picture-selection')).toBeNull();
  });

  it('ends a paste from the menu as failed when the file is no image the workbook takes', async () => {
    const host = peerlessHarness();
    replaceClipboard('readText', async () => '');
    replaceClipboard('read', async () => [{ types: ['image/png'], getType: async () => new Blob(['no image'], { type: 'image/png' }) }]);
    const view = await host.mount();
    let pasted: unknown;
    await act(async () => { pasted = await host.commands().execute('paste', null); });
    expect(pasted).toMatchObject({ ok: false });
    expect(view.getByText("This image can't be inserted.")).toBeTruthy();
    expect(host.sent).toEqual([]);
  });

  it('leaves cells that were copied with an image to the cell paste', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    await paste(view, { 'text/plain': '1', 'text/html': '<table><tr><td>1</td></tr></table>' });
    expect(sentPictures(host)).toEqual([]);
    expect(host.sent.some(({ kind }) => kind === 'editCells' || kind === 'editCell')).toBe(true);
  });

  it('keeps text typed behind a jump when a picture is clicked, and gives it the keys that follow', async () => {
    const host = peerlessHarness();
    const answer = deferred<xlsx.SelectionData>();
    host.selectionData.mockReturnValueOnce(answer.promise);
    host.pictures.push(picture);
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(scroll, { key: 'ArrowUp', ctrlKey: true });
    fireEvent.keyDown(scroll, { key: 'x' });
    press(view, 120, 120);
    fireEvent.keyDown(scroll, { key: 'ArrowRight' });
    await act(async () => answer.resolve({ edge: { row: 0, col: 0 } }));
    await waitFor(() => expect(host.sent.filter((sent) => sent.kind === 'editCell').map(({ payload }) => payload))
      .toMatchObject([{ args: [0, 0, 0, 'x'] }]));
    await waitFor(() => expect(sentPictures(host)).toEqual([['movePicture', [0, 'picture', 1, 0]]]));
  });

  const slowPicture = (data: Uint8Array = png) => {
    const bytes = deferred<ArrayBuffer>();
    const file = new File([data.slice()], 'slow.png', { type: 'image/png' });
    Object.defineProperty(file, 'arrayBuffer', { value: () => bytes.promise });
    return { file, arrive: () => act(async () => { bytes.resolve(data.slice().buffer); await new Promise((resolve) => setTimeout(resolve, 20)); }) };
  };
  const pick = (view: ReturnType<typeof render>, file: File) =>
    fireEvent.change(view.container.querySelector('input[type="file"]')!, { target: { files: [file] } });

  /** Leaves B2 marked on Second, goes back to First and holds back what the next switch asks. */
  const slowSwitch = async (host: ReturnType<typeof peerlessHarness>, view: ReturnType<typeof render>) => {
    const acknowledge = async () => {
      const command = host.sent[host.sent.length - 1]!;
      if (command.kind !== 'setActiveSheet') throw new Error('Expected a sheet tab command');
      await act(async () => host.ack(command, { selection: command.payload.selection, paint: true }));
    };
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
    await acknowledge();
    await act(async () => { for (const key of ['ArrowRight', 'ArrowDown']) fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key }); });
    await act(async () => { for (const moved of host.sent.filter(({ kind }) => kind === 'select')) host.ack(moved); });
    await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'First' })); });
    await acknowledge();
    const answer = deferred<xlsx.SelectionData>();
    host.selectionData.mockImplementation(() => answer.promise);
    return { answer, acknowledge };
  };

  for (const kind of ['picture', 'chart'] as const) {
    const regions = (host: ReturnType<typeof peerlessHarness>) => host[kind === 'picture' ? 'pictures' : 'charts'];
    const moves = (host: ReturnType<typeof peerlessHarness>) => host.sent
      .filter((sent) => sent.kind === (kind === 'picture' ? 'movePicture' : 'moveChart')).map(({ payload }) => (payload as { args: unknown[] }).args);

    it(`takes keys behind a jump in their order: Delete empties cells before a click on a ${kind}, and none after it`, async () => {
      for (const [steps, emptied] of [[['Delete', 'click'], 1], [['click', 'Delete'], 0], [['Delete', 'click', 'Delete'], 1]] as const) {
        const host = peerlessHarness();
        const answer = deferred<xlsx.SelectionData>();
        host.selectionData.mockReturnValueOnce(answer.promise);
        regions(host).push({ ...picture, id: kind });
        const view = await host.mount();
        const scroll = view.getByTestId('xlsx-scroll');
        fireEvent.keyDown(scroll, { key: 'ArrowUp', ctrlKey: true });
        for (const step of steps) {
          if (step === 'click') press(view, 120, 120);
          else fireEvent.keyDown(scroll, { key: step });
        }
        fireEvent.keyDown(scroll, { key: 'ArrowRight' });
        await act(async () => answer.resolve({ edge: { row: 0, col: 0 } }));
        await waitFor(() => expect(moves(host)).toEqual([[0, kind, 1, 0]]));
        expect(host.sent.filter((sent) => sent.kind === 'applyOps')).toHaveLength(emptied);
        view.unmount();
      }
    });

    it(`leaves the next sheet alone when Delete follows a click on a ${kind} during the switch`, async () => {
      const host = peerlessHarness();
      promisedClipboard();
      regions(host).push({ ...picture });
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const { answer } = await slowSwitch(host, view);
      const before = host.sent.length;
      fireEvent.keyDown(scroll, { key: 'PageDown', ctrlKey: true });
      fireEvent.keyDown(scroll, { ...mod, key: 'c' });
      press(view, 120, 120);
      fireEvent.keyDown(scroll, { key: 'Delete' });
      expect(host.sent.slice(before).some(({ kind: sent }) => sent === 'setActiveSheet')).toBe(false);
      await act(async () => { answer.resolve({ edge: null, merge: null }); await new Promise((resolve) => setTimeout(resolve, 20)); });
      expect(host.sent.slice(before).some(({ kind: sent }) => sent === 'setActiveSheet')).toBe(true);
      for (let index = before; index < host.sent.length; index++) {
        const sent = host.sent[index]!;
        await act(async () => {
          host.ack(sent, sent.kind === 'setActiveSheet' ? { selection: sent.payload.selection, paint: true } : {});
          await new Promise((resolve) => setTimeout(resolve, 10));
        });
      }
      expect(host.sent.filter(({ kind: sent }) => sent === 'applyOps' || sent === 'editCells')).toEqual([]);
      expect(sentPictures(host)).toEqual([]);
    });

    it(`moves each of two ${kind}s by the key pressed for it`, async () => {
      const host = peerlessHarness();
      promisedClipboard();
      regions(host).push({ ...picture, id: 'one', ...at(100, 100, 80, 80) }, { ...picture, id: 'two', ...at(300, 100, 80, 80) });
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const answer = deferred<xlsx.SelectionData>();
      host.selectionData.mockReturnValueOnce(answer.promise);
      fireEvent.keyDown(scroll, { key: 'ArrowUp', ctrlKey: true });
      fireEvent.keyDown(scroll, { ...mod, key: 'c' });
      for (const x of [120, 320]) { press(view, x, 120); fireEvent.keyDown(scroll, { key: 'ArrowRight' }); }
      await act(async () => answer.resolve({ edge: { row: 0, col: 0 } }));
      await waitFor(() => expect(moves(host)).toEqual([[0, 'one', 1, 0], [0, 'two', 1, 0]]));
    });
  }

  for (const kind of ['picture', 'chart'] as const) {
    it(`empties no cell with Delete after a click on a ${kind}, whatever an older jump marks behind it`, async () => {
      const host = peerlessHarness();
      host[kind === 'picture' ? 'pictures' : 'charts'].push({ ...picture });
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const answer = deferred<xlsx.SelectionData>();
      host.selectionData.mockReturnValueOnce(answer.promise);
      fireEvent.keyDown(scroll, { key: 'ArrowDown', ctrlKey: true });
      fireEvent.keyDown(scroll, { key: 'x' });
      press(view, 120, 120);
      fireEvent.keyDown(scroll, { key: 'Delete' });
      await act(async () => { answer.resolve({ edge: { row: 3, col: 0 } }); await new Promise((resolve) => setTimeout(resolve, 20)); });
      if (kind === 'picture') expect(host.sent.find(({ kind: sent }) => sent === 'editCell')).toMatchObject({ payload: { args: [0, 3, 0, 'x'] } });
      for (const sent of [...host.sent]) await act(async () => { host.ack(sent); });
      expect(host.sent.filter(({ kind: sent }) => sent === 'applyOps' || sent === 'editCells')).toEqual([]);
    });
  }

  it('empties a marked row with Delete while a slow picture is on its way', async () => {
    const host = peerlessHarness();
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    const slow = slowPicture();
    act(() => view.getByTestId('xlsx-scroll').focus());
    await act(async () => pick(view, slow.file));
    await act(async () => { fireEvent.mouseDown(view.getByTestId('xlsx-row-headers').querySelector('[data-row="1"]')!, { button: 0 }); });
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'Delete' }); });
    await slow.arrive();
    for (let index = 0; index < host.sent.length; index++) await act(async () => { host.ack(host.sent[index]!, { result: { pictureId: 'slow' } }); });
    await waitFor(() => expect(host.sent.filter(({ kind }) => kind === 'applyOps')).toHaveLength(1));
    expect(sentPictures(host).map(([kind]) => kind)).toEqual(['addPicture']);
  });

  it('selects the newer of two pasted pictures', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const added = () => host.sent.filter(({ kind }) => (kind as string) === 'addPicture');
    await paste(view, {});
    await paste(view, {});
    for (const [index, id] of ['older', 'newer'].entries()) {
      await waitFor(() => expect(added().length).toBeGreaterThan(index));
      host.pictures.push({ ...picture, id, ...at(0, 0, 50, 50) });
      await act(async () => { host.ack(added()[index]!, { paint: true, result: { pictureId: id } }); await new Promise((resolve) => setTimeout(resolve, 20)); });
      expect(view.queryByTestId('xlsx-picture-selection')?.getAttribute('data-chart-id') ?? null).toBe(id === 'newer' ? id : null);
    }
  });

  for (const how of ['nothing was clicked', 'the person went on with the cells', 'the picture was declined'] as const) {
    it(`empties the marked cells with Delete when ${how}`, async () => {
      const host = peerlessHarness();
      host.pictures.push(picture);
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      if (how !== 'nothing was clicked') await paste(view, {});
      if (how === 'the picture was declined') {
        await act(async () => { host.ack(host.sent.find(({ kind }) => (kind as string) === 'addPicture')!, { status: 'refused' }); await new Promise((resolve) => setTimeout(resolve, 20)); });
      }
      await act(async () => { if (how === 'the person went on with the cells') fireEvent.keyDown(scroll, { key: 'ArrowRight' }); });
      await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowDown', shiftKey: true }); fireEvent.keyDown(scroll, { key: 'Delete' }); });
      for (const sent of [...host.sent]) await act(async () => { host.ack(sent); });
      await waitFor(() => expect(host.sent.filter(({ kind }) => kind === 'applyOps')).toHaveLength(1));
      expect(sentPictures(host).filter(([kind]) => kind === 'removePicture')).toEqual([]);
    });
  }

  for (const after of ['types into another cell', 'moves on', 'leaves for another field', 'waits'] as const) {
    it(`puts a slow picture where it was meant when the person ${after}`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const other = document.body.appendChild(document.createElement('input'));
      restorers.push(() => other.remove());
      const slow = slowPicture();
      act(() => scroll.focus());
      await act(async () => pick(view, slow.file));
      if (after === 'types into another cell' || after === 'moves on') await act(async () => { fireEvent.keyDown(scroll, { key: 'ArrowRight' }); });
      if (after === 'types into another cell') await act(async () => { fireEvent.keyDown(scroll, { key: '1' }); });
      if (after === 'leaves for another field') act(() => other.focus());
      const typing = view.queryByTestId('xlsx-cell-editor');
      expect(typing !== null).toBe(after === 'types into another cell');
      await slow.arrive();
      expect(sentPictures(host)).toEqual([['addPicture', [0, 'A1', { contentType: 'image/png', bytes: png }]]]);
      expect(view.queryByTestId('xlsx-cell-editor')).toBe(typing);
      expect(host.sent.filter(({ kind }) => kind === 'editCell')).toEqual([]);
      host.pictures.push({ ...picture, id: 'slow', ...at(0, 0, 50, 50) });
      const added = host.sent.find(({ kind }) => (kind as string) === 'addPicture')!;
      await act(async () => { host.ack(added, { paint: true, result: { pictureId: 'slow' } }); });
      await act(async () => { await new Promise((resolve) => setTimeout(resolve, 20)); });
      expect(view.queryByTestId('xlsx-picture-selection')?.getAttribute('data-chart-id') ?? null).toBe(after === 'waits' ? 'slow' : null);
      expect(view.queryByTestId('xlsx-cell-editor')).toBe(typing);
      if (after === 'leaves for another field') expect(document.activeElement).toBe(other);
    });
  }

  for (const reason of ['the file is no image', 'the workbook declines it'] as const) {
    it(`keeps what was typed after a picture when ${reason}`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const slow = slowPicture(reason === 'the file is no image' ? new TextEncoder().encode('no image') : png);
      act(() => scroll.focus());
      await act(async () => pick(view, slow.file));
      await act(async () => { for (const key of ['ArrowRight', '5', 'Enter']) fireEvent.keyDown(scroll, { key }); });
      expect(host.sent.some(({ kind }) => kind === 'editCell')).toBe(false);
      await slow.arrive();
      if (reason === 'the workbook declines it') {
        await waitFor(() => expect(sentPictures(host)).toHaveLength(1));
        await act(async () => { host.ack(host.sent.find(({ kind }) => (kind as string) === 'addPicture')!, { status: 'refused' }); });
      } else expect(sentPictures(host)).toEqual([]);
      await waitFor(() => expect(host.sent.find(({ kind }) => kind === 'editCell')).toMatchObject({ payload: { args: [0, 0, 1, '5'] } }));
      expect(host.sent.find(({ kind }) => kind === 'editCell')?.afterSeq).toBeUndefined();
      expect(view.getByText(reason === 'the file is no image' ? "This image can't be inserted."
        : "This edit can't be applied here. The workbook is unchanged.")).toBeTruthy();
    });
  }

  it('lets nothing hang on a picture: a declined one takes no entry and no paste of cells along', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    await paste(view, {});
    const added = host.sent.find(({ kind }) => (kind as string) === 'addPicture')!;
    press(view, 20, 10);
    await act(async () => { fireEvent.keyDown(scroll, { key: '5' }); });
    await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' }); });
    await paste(view, { 'text/plain': '1', 'text/html': '<table><tr><td>1</td></tr></table>' });
    expect(host.sent.slice(host.sent.indexOf(added) + 1).map(({ afterSeq }) => afterSeq)).not.toContain(added.seq);
    await act(async () => { host.ack(added, { status: 'refused' }); });
    for (let index = host.sent.indexOf(added) + 1; index < host.sent.length; index++) await act(async () => { host.ack(host.sent[index]!); });
    await waitFor(() => expect(host.sent.map(({ kind }) => kind as string)).toEqual(expect.arrayContaining(['editCell', 'editCells'])));
    expect(host.sent.find(({ kind }) => kind === 'editCell')).toMatchObject({ payload: { args: [0, 0, 0, '5'] } });
  });

  for (const answer of ['the file is no image', 'the workbook declines it', 'the workbook takes it'] as const) for (const between of ['nothing', 'a press on a cell'] as const) {
    it(`undoes nothing older than a picture that has no answer yet: ${answer}, ${between} in between`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const kinds = () => host.sent.map(({ kind }) => kind as string);
      let answered = 0;
      const answerNext = async () => {
        const command = host.sent[answered++]!;
        const refused = (command.kind as string) === 'addPicture' && answer === 'the workbook declines it';
        await act(async () => { host.ack(command, refused ? { status: 'refused' } : {}); });
      };
      const answerAll = async () => { while (answered < host.sent.length) await answerNext(); };
      const slow = slowPicture(answer === 'the file is no image' ? new TextEncoder().encode('no image') : png);
      act(() => scroll.focus());
      await act(async () => pick(view, slow.file));
      if (between === 'a press on a cell') press(view, 20, 10);
      let undone: unknown;
      await act(async () => { void host.commands().execute('undo', null).then((result) => { undone = result; }); });
      await act(async () => { fireEvent.keyDown(scroll, { key: '5' }); });
      await act(async () => { fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' }); });
      await paste(view, { 'text/plain': '1', 'text/html': '<table><tr><td>1</td></tr></table>' });
      await slow.arrive();
      if (answer !== 'the file is no image') {
        await waitFor(() => expect(kinds()).toContain('addPicture'));
        expect(kinds()).not.toContain('undo');
        await answerNext();
      }
      if (answer !== 'the workbook takes it') await waitFor(() => expect(view.getByText(answer === 'the file is no image' ? "This image can't be inserted."
        : "This edit can't be applied here. The workbook is unchanged.")).toBeTruthy());
      await answerAll();
      await waitFor(() => expect(undone).toMatchObject({ ok: true }));
      await answerAll();
      await waitFor(() => expect(kinds()).toEqual(expect.arrayContaining(['editCell', 'editCells'])));
      expect(kinds().filter((kind) => kind === 'undo')).toHaveLength(answer === 'the workbook takes it' ? 1 : 0);
      await act(async () => { void host.commands().execute('undo', null); });
      expect(kinds().filter((kind) => kind === 'undo')).toHaveLength(answer === 'the workbook takes it' ? 2 : 1);
    });
  }

  for (const after of ['waits', 'undoes and redoes it', 'undoes it, presses Escape and redoes it', 'presses F6', 'presses F6 before the answer', 'presses a tab before the answer', 'presses a cell', 'types', 'leaves for another field', 'clicks beside the editor', 'goes to another sheet'] as const) {
    it(`brings a picture out of sight into view, and selects it there only if the person waits: ${after}`, async () => {
      const host = peerlessHarness();
      const view = await host.mount();
      const scroll = view.getByTestId('xlsx-scroll');
      const other = document.body.appendChild(document.createElement('input'));
      restorers.push(() => other.remove());
      const selected = () => host.commands().getState('removeImage').enabled;
      const show = async (top: number) => { scroll.scrollTop = top; fireEvent.scroll(scroll); await advance(); };
      const geometry = host.cellGeometry.getMockImplementation()!;
      await show(500);
      await paste(view, {});
      const looked = deferred<void>();
      host.cellGeometry.mockImplementation(async (...cell) => { await looked.promise; return geometry(...cell); });
      if (after === 'presses F6 before the answer') await act(async () => { fireEvent.keyDown(document.activeElement!, { key: 'F6' }); });
      if (after === 'presses a tab before the answer') {
        fireEvent.pointerDown(view.getByRole('tab', { name: 'First' }));
        act(() => view.getByRole('tab', { name: 'First' }).focus());
      }
      await act(async () => { host.ack(host.sent.find(({ kind }) => (kind as string) === 'addPicture')!, { paint: true, result: { pictureId: 'pasted' } }); });
      expect(selected()).toBe(false);
      const undone = after.startsWith('undoes');
      const answer = async (kind: 'undo' | 'redo') => {
        await waitFor(() => expect(host.sent.some((sent) => sent.kind === kind)).toBe(true));
        await act(async () => { host.ack(host.sent.find((sent) => sent.kind === kind)!, { paint: true }); });
      };
      if (undone) {
        await act(async () => { fireEvent.keyDown(scroll, { ...mod, key: 'z' }); });
        await answer('undo');
      }
      if (after.includes('Escape')) await act(async () => { fireEvent.keyDown(scroll, { key: 'Escape' }); });
      if (after === 'presses F6') await act(async () => { fireEvent.keyDown(document.activeElement!, { key: 'F6' }); });
      if (after === 'presses a cell') press(view, 20, 10);
      if (after === 'types') await act(async () => { fireEvent.keyDown(scroll, { key: '5' }); });
      if (after === 'leaves for another field') act(() => other.focus());
      if (after === 'clicks beside the editor') act(() => (document.activeElement as HTMLElement).blur());
      if (after === 'goes to another sheet') await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
      const focused = document.activeElement;
      if (!undone) host.pictures.push({ ...picture, id: 'pasted', ...at(0, 0, 50, 50) });
      await act(async () => { looked.resolve(); });
      if (after === 'waits' || undone) await waitFor(() => expect(scroll.scrollTop).toBe(0));
      await show(0);
      expect(selected()).toBe(after === 'waits');
      if (undone) {
        host.pictures.push({ ...picture, id: 'pasted', ...at(0, 0, 50, 50) });
        await act(async () => { void host.commands().execute('redo', null); });
        await answer('redo');
      }
      await show(24);
      expect(selected()).toBe(after === 'waits');
      expect(view.queryByTestId('xlsx-picture-selection')?.getAttribute('data-chart-id') ?? null).toBe(after === 'waits' ? 'pasted' : null);
      expect(document.activeElement).toBe(focused);
    });
  }

  it('puts a picture larger than the visible part of the sheet into it, whole', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const { clientWidth, clientHeight } = view.getByTestId('xlsx-scroll');
    const large = png.slice();
    new DataView(large.buffer).setUint32(16, 4000);
    new DataView(large.buffer).setUint32(20, 3000);
    await act(async () => pick(view, new File([large], 'large.png', { type: 'image/png' })));
    await waitFor(() => expect(sentPictures(host)).toHaveLength(1));
    expect(sentPictures(host)[0]![1][2]).toEqual({ contentType: 'image/png', bytes: large, width: 4000 * Math.min(clientWidth / 4000, clientHeight / 3000) });
  });

  it('sends nothing of a picture that is too large and cannot be drawn smaller', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const large = png.slice();
    new DataView(large.buffer).setUint32(16, 5000);
    new DataView(large.buffer).setUint32(20, 4000);
    await act(async () => pick(view, new File([large], 'large.png', { type: 'image/png' })));
    await waitFor(() => expect(view.getByText("This image can't be inserted.")).toBeTruthy());
    expect(sentPictures(host)).toEqual([]);
  });

  it('leaves a chart that is being resized alone when a picture arrives', async () => {
    const host = peerlessHarness();
    host.charts.push({ id: 'chart', label: 'Chart', movable: true, resizable: true, ...at(100, 100, 200, 100) });
    const view = await host.mount();
    await act(async () => { press(view, 120, 120); });
    await paste(view, {});
    fireEvent.pointerDown(handle(view, 'se'), { pointerId: 1, clientX: 0, clientY: 0, button: 0 });
    fireEvent.pointerMove(window, { pointerId: 1, clientX: 40, clientY: 20 });
    host.pictures.push({ ...picture, id: 'pasted', ...at(0, 0, 50, 50) });
    await act(async () => {
      host.ack(host.sent.find(({ kind }) => (kind as string) === 'addPicture')!, { paint: true, result: { pictureId: 'pasted' } });
      await new Promise((resolve) => setTimeout(resolve, 20));
    });
    fireEvent.pointerUp(window, { pointerId: 1, clientX: 40, clientY: 20, button: 0 });
    await waitFor(() => expect(host.sent.filter(({ kind }) => kind === 'resizeChart').map(({ payload }) => payload))
      .toMatchObject([{ args: [0, 'chart', { left: 0, top: 0, right: 40, bottom: 20 }] }]));
    expect(view.getByTestId('xlsx-chart-selection').getAttribute('data-chart-id')).toBe('chart');
    expect(sentPictures(host).map(([kind]) => kind)).toEqual(['addPicture']);
  });

  it('writes an open entry before the picture that is picked over it', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    act(() => scroll.focus());
    await act(async () => { fireEvent.keyDown(scroll, { key: '7' }); });
    await act(async () => { pick(view, new File([png], 'logo.png', { type: 'image/png' })); await new Promise((resolve) => setTimeout(resolve, 20)); });
    await act(async () => { host.ack(host.sent.find(({ kind }) => kind === 'editCell')!); });
    await waitFor(() => expect(sentPictures(host)).toHaveLength(1));
    expect(host.sent.map(({ kind }) => kind as string).filter((kind) => kind === 'editCell' || kind === 'addPicture')).toEqual(['editCell', 'addPicture']);
    expect(host.sent.find(({ kind }) => kind === 'editCell')).toMatchObject({ payload: { args: [0, 0, 0, '7'] } });
  });

  it('pastes a picture on the sheet a pending switch leads to', async () => {
    const host = peerlessHarness();
    const view = await host.mount();
    const scroll = view.getByTestId('xlsx-scroll');
    const { answer, acknowledge } = await slowSwitch(host, view);
    act(() => scroll.focus());
    fireEvent.keyDown(scroll, { key: 'PageDown', ctrlKey: true });
    await paste(view, {});
    expect(sentPictures(host)).toEqual([]);
    await act(async () => { answer.resolve({ edge: null, merge: null }); await new Promise((resolve) => setTimeout(resolve, 20)); });
    await acknowledge();
    await waitFor(() => expect(sentPictures(host)).toHaveLength(1));
    expect(sentPictures(host)).toEqual([['addPicture', [1, 'B2', { contentType: 'image/png', bytes: png }]]]);
  });

  it('offers no picture handle or key in a read-only workbook', async () => {
    const host = peerlessHarness();
    host.pictures.push(picture);
    const view = await host.mount(undefined, true);
    press(view, 120, 120);
    expect(view.getByTestId('xlsx-picture-selection')).toBeTruthy();
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toEqual([]);
    expect(host.commands().getState('removeImage')).toMatchObject({ enabled: false, disabledReason: { code: 'read-only' } });
    for (const key of ['Delete', 'ArrowRight']) fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key });
    await act(async () => { await new Promise((resolve) => setTimeout(resolve, 300)); });
    expect(sentPictures(host)).toEqual([]);
  });
});

describe('a picture answers as a chart does', () => {
  type Marked = 'cells' | 'chart' | 'picture' | 'other' | 'new';
  type Start = 'cells' | 'chart' | 'picture' | 'waiting';
  const at = (x: number, w = 80) => ({ rect: { x, y: 100, w, h: 80 }, clip: { x, y: 100, w, h: 80 } });
  const object = { label: '', movable: true, resizable: true };
  const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='),
    (byte) => byte.charCodeAt(0));

  const setUp = async (start: Start) => {
    const host = peerlessHarness();
    host.charts.push({ ...object, id: 'chart', ...at(100) });
    host.pictures.push({ ...object, id: 'picture', ...at(200) }, { ...object, id: 'other', ...at(300) });
    const view = await host.mount(undefined, false, { showSheetHeaders: true });
    const scroll = view.getByTestId('xlsx-scroll');
    let answered = 0;
    const answer = async (options: { refuse?: boolean; selection?: string } = {}) => {
      for (; answered < host.sent.length; answered++) {
        const sent = host.sent[answered]!;
        if ((sent.kind as string) === 'addPicture' && !options.refuse) host.pictures.push({ ...object, id: 'new', ...at(400) });
        await act(async () => {
          host.ack(sent, { paint: true, ...(options.refuse && (sent.kind as string) === 'addPicture' ? { status: 'refused' as const } : {}),
            ...((sent.kind as string) === 'addPicture' ? { result: { pictureId: 'new' } } : {}),
            ...(sent.kind === 'setActiveSheet' ? { selection: sent.payload.selection } : {}),
            ...(sent.kind === 'undo' && options.selection ? { selection: { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: options.selection } } } : {}) });
          await new Promise((resolve) => setTimeout(resolve, 5));
        });
      }
    };
    const key = (name: string, more: object = {}) => act(async () => { fireEvent.keyDown(scroll, { key: name, ...more }); });
    const press = (x: number, y = 120) => act(async () => {
      fireEvent.mouseDown(scroll, { clientX: x, clientY: y, button: 0 });
      fireEvent.mouseUp(window, { clientX: x, clientY: y, button: 0 });
    });
    const paste = async (files: File[], texts: Record<string, string> = {}) => {
      act(() => scroll.focus());
      await key('v', { ...mod, code: 'KeyV' });
      await act(async () => {
        fireEvent.paste(scroll, { clipboardData: { files, types: [...files.length ? ['Files'] : [], ...Object.keys(texts)],
          getData: (type: string) => texts[type] ?? '' } });
        await new Promise((resolve) => setTimeout(resolve, 20));
      });
    };
    const marked = (): Marked => {
      const frame = view.queryByTestId('xlsx-chart-selection') ?? view.queryByTestId('xlsx-picture-selection');
      const cells = view.queryByTestId('xlsx-selection') !== null || view.queryByTestId('xlsx-active-cell') !== null;
      if (Boolean(frame) === cells) throw new Error(frame ? 'Two things are marked at once' : 'Nothing is marked');
      return frame ? frame.getAttribute('data-chart-id') as Marked : 'cells';
    };
    act(() => scroll.focus());
    await key('ArrowDown');
    await answer();
    if (start === 'chart') await press(120);
    if (start === 'picture') await press(220);
    if (start === 'waiting') await paste([new File([png], 'shot.png', { type: 'image/png' })]);
    expect(marked()).toBe(start === 'waiting' ? 'cells' : start);
    return { host, view, scroll, answer, key, press, paste, marked };
  };
  type Bench = Awaited<ReturnType<typeof setUp>>;

  const stays = { cells: 'cells', chart: 'chart', picture: 'picture', waiting: 'cells' } as const;
  const all = (to: Marked) => ({ cells: to, chart: to, picture: to, waiting: to });
  const ways: [string, (bench: Bench) => Promise<unknown>, Partial<Record<Start, Marked>>][] = [
    ['a press on a chart', ({ press }) => press(120), all('chart')],
    ['a press on another picture', ({ press }) => press(320), all('other')],
    ['a right press on another picture', ({ scroll }) => act(async () => { fireEvent.contextMenu(scroll, { button: 2, clientX: 320, clientY: 120 }); }), all('other')],
    ['a press on the cell marked already', ({ press }) => press(20, 30), all('cells')],
    ['a right press on that cell', ({ scroll }) => act(async () => { fireEvent.contextMenu(scroll, { button: 2, clientX: 20, clientY: 30 }); }), all('cells')],
    ['a press on a row header', ({ view }) => act(async () => {
      fireEvent.mouseDown(view.getByTestId('xlsx-row-headers').querySelector('[data-row="1"]')!, { button: 0 });
    }), all('cells')],
    ['the corner', ({ view }) => act(async () => { fireEvent.click(view.getByTestId('xlsx-grid-corner')); }), all('cells')],
    ['an arrow', ({ key }) => key('ArrowRight'), stays],
    ['a typed entry', async ({ key, view }) => {
      await key('x');
      const editor = view.queryByTestId('xlsx-cell-editor');
      if (editor) await act(async () => { fireEvent.keyDown(editor, { key: 'Enter' }); });
    }, stays],
    ['Escape', ({ key }) => key('Escape'), all('cells')],
    ['the Name box with another cell', async ({ view }) => {
      const name = view.getByTestId('xlsx-name-box');
      await act(async () => { name.focus(); fireEvent.change(name, { target: { value: 'B3' } }); });
      await act(async () => { fireEvent.keyDown(name, { key: 'Enter' }); });
    }, all('cells')],
    ['another sheet', async ({ view, answer }) => {
      await act(async () => { fireEvent.click(view.getByRole('tab', { name: 'Second' })); });
      await answer();
      await waitFor(async () => { await advance(); expect(view.queryByTestId('xlsx-active-cell')).not.toBeNull(); });
    }, all('cells')],
    ['an undo that marks another cell', async ({ host, answer }) => {
      await act(async () => { void host.commands().execute('undo', null); });
      await answer({ selection: 'A1' });
    }, all('cells')],
    ['an undo that leaves the cells', async ({ host, answer }) => {
      await act(async () => { void host.commands().execute('undo', null); });
      await answer();
    }, { cells: 'cells', chart: 'chart', picture: 'picture' }],
    ['an undo that takes the picture away', async ({ host, answer }) => {
      host.pictures.splice(0, 1);
      await act(async () => { void host.commands().execute('undo', null); });
      await answer();
    }, { picture: 'cells' }],
    ['an undo right after a pasted picture arrived', async ({ paste, host, answer }) => {
      await paste([new File([png], 'next.png', { type: 'image/png' })]);
      await answer();
      host.pictures.splice(2);
      await act(async () => { void host.commands().execute('undo', null); });
      await answer();
    }, { cells: 'cells' }],
    ['the command that removes it', async ({ host, answer }) => {
      await act(async () => { void host.commands().execute('removeImage', null); });
      host.pictures.splice(0, 1);
      await answer();
    }, { picture: 'cells' }],
    ['the formula field', ({ view }) => act(async () => { view.getByTestId('xlsx-formula-input').focus(); }), stays],
    ['F6 round to the sheet', async ({ scroll }) => {
      for (let turn = 0; turn < 3; turn++) {
        await act(async () => { fireEvent.keyDown(document.activeElement!, { key: 'F6' }); });
        if (scroll.contains(document.activeElement)) break;
      }
      expect(scroll.contains(document.activeElement)).toBe(true);
    }, stays],
    ['a paste of cells', ({ paste }) => paste([], { 'text/plain': '1' }), stays],
    ['a paste of a picture on its way', ({ paste }) => paste([new File([png], 'next.png', { type: 'image/png' })]), stays],
    ['a pasted picture that arrives', async ({ paste, answer }) => {
      await paste([new File([png], 'next.png', { type: 'image/png' })]);
      await answer();
      await answer();
    }, all('new')],
    ['a pasted picture that is declined', async ({ paste, answer }) => {
      await paste([new File([png], 'next.png', { type: 'image/png' })]);
      await answer({ refuse: true });
      await answer({ refuse: true });
    }, stays],
    ['a pasted file that is no image', async ({ paste, answer }) => {
      await paste([new File(['no image'], 'next.png', { type: 'image/png' })]);
      await answer({ refuse: true });
    }, stays],
    ['Delete held on', async ({ key, answer }) => {
      await key('Delete');
      for (let held = 0; held < 3; held++) await key('Delete', { repeat: true });
      await answer({ refuse: true });
    }, stays],
  ];

  for (const [way, go, expected] of ways) for (const [start, to] of Object.entries(expected) as [Start, Marked][]) {
    it(`${way}, from ${start}: ${to}`, async () => {
      const bench = await setUp(start);
      const { host, answer, key, marked } = bench;
      await go(bench);
      expect(marked()).toBe(to);
      const since = host.sent.length;
      for (const name of ['Delete', 'Backspace']) for (const more of [{}, { repeat: true }, { ctrlKey: true }]) await key(name, more);
      const done = () => host.sent.slice(since).filter(({ kind }) => ['applyOps', 'removePicture'].includes(kind));
      if (to === 'cells') {
        await answer();
        await waitFor(() => expect(done().length).toBeGreaterThan(0));
        expect(done().every(({ kind }) => kind === 'applyOps')).toBe(true);
      } else expect(done()).toEqual([]);
    });
  }

  it('offers the cell commands and copying for cells, a new picture always and removing for a picture', async () => {
    const reason = 'Not available while a chart or image is selected.';
    for (const [start, cells, remove] of [['cells', null, false], ['chart', reason, false], ['picture', reason, true]] as const) {
      const { host } = await setUp(start);
      for (const id of ['bold', 'copy'] as const) {
        expect([start, id, host.commands().getState(id).disabledReason?.message ?? null]).toEqual([start, id, cells]);
      }
      expect(host.commands().getState('insertImage').enabled).toBe(true);
      expect([start, host.commands().getState('removeImage').enabled]).toEqual([start, remove]);
      cleanup();
    }
  });
});
