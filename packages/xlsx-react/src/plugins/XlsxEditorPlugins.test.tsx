import { gestureFor, trackPluginGestures } from '@betteroffice/shared/plugin-host/gesture';
import { testScope } from './__fixtures__/testScope';
import { hostProposalWorkbook } from '../__fixtures__/hostProposalWorkbook';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { StrictMode, useState } from 'react';
import { createPortal } from 'react-dom';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import {
  cellRect, initWasm, openWorkbook, selectionAt, type ChartRegion, type WorkbookHandle, type WorkbookSession,
  type XlsxEditRequest, type XlsxEditResult, type XlsxReadResult,
} from '@betteroffice/xlsx';
import type { WorkbookAck, WorkbookCommand, WorkbookCommandFrame } from '@betteroffice/xlsx/worker';
import { PLAIN_FORMATTING, testSessionCommands } from '../commands/testing';
import { editableWorkbookSessionBackend } from '../worker/useEditableSessionWorkbook';
import { createXlsxCommandController, xlsxCommandController } from '../commands/createXlsxCommandStore';
import type { XlsxPluginEditorAccess } from './createPluginClients';
import { useXlsxPluginHost } from './useXlsxPluginHost';
import * as xlsxBindings from './useXlsxPluginHost';
import { selectionClock, selectionWindow } from '../../../../e2e/browser/plugin-host/selection-clock';
import type { XlsxAnchorGeometryResult, XlsxPluginSelection } from './types';
import { isMacPlatform } from '../commands/descriptors';
import { pluginDefinition } from './defineXlsxPlugin';
import * as publicApi from '../index';
import * as pluginHosts from './createXlsxPluginHost';
import {
  EditorToolbar,
  ToolbarCommandButton,
  XlsxEditor,
  XlsxPluginToolbar,
  defineXlsxPlugin,
  useXlsxCommand,
  useXlsxCommands,
  type XlsxCommandResult,
  type XlsxCommandStore,
  type XlsxEditorApi,
  type XlsxInThreadEditorProps,
  type XlsxAsyncEditorProps,
  type XlsxPlugin,
  type XlsxPluginCommandResult,
  type XlsxPluginContext,
  type XlsxPluginDefinition,
  type XlsxPluginError,
  type XlsxPluginEvent,
  type XlsxPluginGeometry,
} from '../index';
import { MOUNTED } from '../__fixtures__/mounted';

const { act: realAct, cleanup, fireEvent, render, renderHook, waitFor, within } = await import('@testing-library/react');

const { act, settle, until, guard } = testScope(realAct);

const root = resolve(import.meta.dir, '../../../..');
const VIEWPORT = { width: 800, height: 600 };
const LAYOUT = [
  ['clientWidth', VIEWPORT.width],
  ['clientHeight', VIEWPORT.height],
] as const;
const quiet = { error: console.error, warn: console.warn };
const originalGetContext = HTMLCanvasElement.prototype.getContext;
const originalLayout = LAYOUT.map(
  ([property]) =>
    [property, Object.getOwnPropertyDescriptor(HTMLElement.prototype, property)] as const
);
let fixture: Uint8Array;
let charted: Uint8Array;
let editorWorkMs = 0;

function stubContext(): CanvasRenderingContext2D {
  return new Proxy({} as Record<string, unknown>, {
    get(target, key) {
      if (key === 'measureText') return () => ({ width: 0 });
      if (typeof key === 'string' && key in target) return target[key];
      return () => {};
    },
    set(target, key, value) {
      target[key as string] = value;
      return true;
    },
  }) as unknown as CanvasRenderingContext2D;
}

{
  HTMLCanvasElement.prototype.getContext = (() =>
    stubContext()) as unknown as HTMLCanvasElement['getContext'];
  for (const [property, value] of LAYOUT) {
    Object.defineProperty(HTMLElement.prototype, property, {
      configurable: true,
      get: () => value,
    });
  }
  const started = performance.now();
  await initWasm(
    new Uint8Array(
      readFileSync(resolve(root, 'packages/xlsx/src/wasm/generated/xlsx_wasm_bg.wasm'))
    )
  );
  fixture = new Uint8Array(readFileSync(resolve(root, 'packages/xlsx/test-fixtures/sample.xlsx')));
  charted = new Uint8Array(readFileSync(resolve(root, 'packages/xlsx/test-fixtures/charts.xlsx')));
  console.error = () => {};
  console.warn = () => {};
  const calibration: XlsxEditorApi[] = [];
  try {
    await realAct(async () => {
      render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={fixture}
        onReady={(ready) => { calibration.push(ready); }} />);
    });
    await waitFor(() => expect(calibration).toHaveLength(1), MOUNTED);
    const ready = last(calibration);
    if (!ready) throw new Error('Calibration editor did not become ready');
    await realAct(async () => {
      await ready.applyEdits(setCell(ready.handle.version(), 'B3', '321'));
    });
  } finally {
    cleanup();
  }
  editorWorkMs = performance.now() - started;
}
afterEach(cleanup);
afterAll(async () => {
  await new Promise((done) => setTimeout(done, 50));
  console.error = quiet.error;
  console.warn = quiet.warn;
  HTMLCanvasElement.prototype.getContext = originalGetContext;
  for (const [property, descriptor] of originalLayout) {
    if (descriptor) Object.defineProperty(HTMLElement.prototype, property, descriptor);
  }
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

function last<T>(values: readonly T[]): T {
  return values[values.length - 1];
}

// Cover multiple independent opens and paints using the measured warm editor lifecycle cost.
const editorTimeoutMs = Math.max(5000, Math.ceil(8 * editorWorkMs + 1000));

function editorTest(name: string, run: () => void | Promise<void>) {
  test(name, run, editorTimeoutMs);
}

type State = { count: number };

function describeEvent(event: XlsxPluginEvent): string | null {
  switch (event.type) {
    case 'load':
      return `load:${event.reason}`;
    case 'document-change':
      return `document-change:${event.version}`;
    case 'mode-change':
      return `mode-change:${event.readOnly}`;
    case 'grants-change':
      return 'grants-change';
    default:
      return null;
  }
}

function recorder(id = 'acme.review', extra: Partial<XlsxPluginDefinition<State>> = {}) {
  const log: string[] = [];
  const events: XlsxPluginEvent[] = [];
  const contexts: XlsxPluginContext<State>[] = [];
  const plugin = defineXlsxPlugin<State>({
    id,
    createState: () => ({ count: 0 }),
    initialize(context) {
      contexts.push(context);
      log.push('initialize');
      context.onCleanup((reason) => {
        log.push(`cleanup:${reason}`);
      });
    },
    onEvent(context, event) {
      contexts.push(context);
      events.push(event);
      const entry = describeEvent(event);
      if (entry) log.push(entry);
    },
    ...extra,
  });
  return { plugin, log, events, contexts };
}

async function mount(props: Partial<XlsxInThreadEditorProps> = {}, strict = false) {
  guard(() => {})();
  const ready: XlsxEditorApi[] = [];
  const element = (next: Partial<XlsxInThreadEditorProps>) => {
    const editor = <XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={fixture} onReady={(api) => void ready.push(api)} {...next} />;
    return strict ? <StrictMode>{editor}</StrictMode> : editor;
  };
  const view = render(element(props));
  await until(() => ready.length > 0);
  return {
    api: guard(() => last(ready)),
    ready,
    view,
    rerender: guard((next: Partial<XlsxInThreadEditorProps>) => view.rerender(element(next))),
  };
}

function setCell(
  expectVersion: string,
  a1: string,
  value: string,
  sheetId = 'sheet:0'
): XlsxEditRequest {
  return {
    expectVersion,
    steps: [
      { op: 'setCellInputs', target: { sheetId, range: { kind: 'a1', a1 } }, inputs: [[value]] },
    ],
  };
}

const input = (api: XlsxEditorApi, row: number, col: number, sheet = 0) =>
  api.handle.cell(sheet, row, col).input;

const WRITE = { 'acme.review': { document: 'write', editBatches: true } } as const;

/** A clipboard whose reads finish only when the test resolves them, in order. */
function holdClipboard() {
  const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  const reads: ((text: string) => void)[] = [];
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: { readText: () => new Promise<string>((resolve) => reads.push(resolve)) },
  });
  return {
    reads,
    resolve: (text: string) => reads.shift()!(text),
    restore: () => {
      if (original) Object.defineProperty(navigator, 'clipboard', original);
      else Reflect.deleteProperty(navigator, 'clipboard');
    },
  };
}

/** Queues a paste into B3 that lands once the clipboard read resolves. */
async function queuePaste(view: ReturnType<typeof render>, api: XlsxEditorApi) {
  await act(async () => {
    api.selectCells(0, selectionAt({ row: 2, col: 1 }));
  });
  fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
}

const chord = isMacPlatform() ? { metaKey: true } : { ctrlKey: true };

const sheetTabs = (view: ReturnType<typeof render>) =>
  within(view.getByTestId('xlsx-sheet-tabs')).getAllByRole('tab');

function promisePair<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((done) => { resolve = done; });
  return { promise, resolve };
}

function pluginWorker(sheetCount = 2) {
  const listeners = new Set<(ack: WorkbookAck) => void>();
  const failures = new Set<Parameters<WorkbookSession['onFailure']>[0]>();
  const sent: WorkbookCommand[] = [];
  const replies = new Map<number, ReturnType<typeof promisePair<WorkbookAck['statuses'][number]>>>();
  const dispatches = new Map<number, ReturnType<typeof promisePair<WorkbookCommand>>>();
  const animations = new Map<number, FrameRequestCallback>();
  let nextAnimation = 0;
  let version = 'v1';
  let throughSeq = 0;
  let presentedThroughSeq = 0;
  const presentations = new Set<{ seq: number; done: ReturnType<typeof promisePair<void>> }>();
  const charts: ChartRegion[] = [];
  let selected: WorkbookAck['selection'];
  const sheets = Array.from({ length: sheetCount }, (_, index) => ({
    id: `sheet:${index}`, index, name: `Sheet${index + 1}`,
  }));
  const editState = { formatting: PLAIN_FORMATTING, formattingAvailable: true,
    selectionEditable: true, canUndo: false, canRedo: false, mergedRanges: [],
    calculation: { limitedCells: [] }, activeSheet: 0, sheets, readOnly: false };
  const grid = { startRow: 0, startCol: 0, rowOffsets: [0, 24, 48, 72], colOffsets: [0, 96, 192] };
  const identity = testSessionCommands().commandIdentity;
  const frame = (requestGeneration = 0): WorkbookCommandFrame => ({ ...identity,
    coversThroughSeq: throughSeq, requestGeneration, zoom: 1, dpr: window.devicePixelRatio || 1,
    sheet: editState.activeSheet, viewport: { x: 0, y: 0, ...VIEWPORT }, version, epoch: 1, sequence: throughSeq,
    displayList: { ...VIEWPORT, commands: [], grid, charts } });
  const sheetView = { sheet: 0, version, contentWidth: 4000, contentHeight: 6000,
    frozenRows: 0, frozenCols: 0, frozenWidth: 0, frozenHeight: 0, initialScrollX: 0, initialScrollY: 0 };
  const calls = {
    version: mock(async () => version),
    readCells: mock(async (): Promise<XlsxReadResult> => ({ ok: true, version, ranges: [], sheets: [],
      calculation: { cycleCells: [], limitedCells: [], truncated: false } })),
    findText: mock(async () => ({ ok: true, version, matches: [] })),
    validateEdits: mock(async () => ({ ok: true, version, wouldApply: true })),
    applyEdits: mock(async () => { throw new Error('Direct writes are unavailable'); }),
    sheetView: mock(async (sheet: number) => ({ ...sheetView, sheet, version })),
    cellGeometry: mock(async (sheet: number, row: number, col: number) => ({ sheet, version,
      rect: { x: col * 96, y: row * 24, w: 96, h: 24 },
      scrollPosition: { x: 0, y: 0 } })),
    cellInputs: mock(async () => ({ sheet: 0, version, cells: [[{ input: '', isFormula: false }]] })),
    frame: mock(async (viewport: WorkbookCommandFrame['viewport'], options?: { sheet?: number }) => ({
      ...frame(), viewport, sheet: options?.sheet ?? editState.activeSheet,
    })),
  };
  const session = {
    ...testSessionCommands(), state: { format: 'xlsx', stage: 'ready', version: 0,
      dirty: false, activeSheet: 0, sheets }, editState,
    get confirmedBasis() { return { epoch: 1, version }; },
    get throughSeq() { return throughSeq; }, get selection() { return selected; },
    initialPaint: { frame: frame(), sheetView, editState },
    call: calls,
    submit: mock((command: WorkbookCommand) => {
      sent.push(command);
      const reply = promisePair<WorkbookAck['statuses'][number]>();
      replies.set(command.seq, reply);
      dispatches.get(command.seq)?.resolve(command);
      return reply.promise;
    }),
    onAck: (listener: (ack: WorkbookAck) => void) => {
      listeners.add(listener); return () => { listeners.delete(listener); };
    },
    onFailure: (listener: Parameters<WorkbookSession['onFailure']>[0]) => {
      failures.add(listener); return () => { failures.delete(listener); };
    },
    on: () => () => {},
    get presentedThroughSeq() { return presentedThroughSeq; },
    markPresented: mock((paint: Parameters<WorkbookSession['markPresented']>[0]) => {
      if (paint.session !== identity.session || paint.incarnation !== identity.incarnation ||
        paint.coversThroughSeq < presentedThroughSeq || paint.coversThroughSeq > throughSeq) return false;
      presentedThroughSeq = paint.coversThroughSeq;
      for (const waiting of presentations) if (waiting.seq <= presentedThroughSeq) {
        presentations.delete(waiting); waiting.done.resolve();
      }
      return true;
    }),
    whenPresented: mock((seq: number) => {
      if (seq <= presentedThroughSeq) return Promise.resolve();
      const done = promisePair<void>();
      presentations.add({ seq, done });
      return done.promise;
    }),
    save: async () => new Uint8Array([1]),
    dispose: mock(async () => {}),
  } as unknown as WorkbookSession;
  const canvas = Object.getOwnPropertyDescriptor(globalThis, 'OffscreenCanvas');
  Object.defineProperty(globalThis, 'OffscreenCanvas', { configurable: true, value: class {} });
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { configurable: true, value: class {} });
  const open = spyOn(editableWorkbookSessionBackend, 'open').mockResolvedValue(session);
  const hydrate = spyOn(editableWorkbookSessionBackend, 'hydrate').mockImplementation(() => { throw new Error('Model unavailable'); });
  const attach = spyOn(editableWorkbookSessionBackend, 'attach').mockImplementation(() => { throw new Error('Edit peer unavailable'); });
  const raf = spyOn(window, 'requestAnimationFrame').mockImplementation((callback) => {
    animations.set(++nextAnimation, callback); return nextAnimation;
  });
  const caf = spyOn(window, 'cancelAnimationFrame').mockImplementation((id) => { animations.delete(id); });
  return {
    session, calls, sent, charts, hydrate, attach,
    pendingPaints: () => animations.size,
    publishSelection(row: number, col: number) {
      selected = { sheetId: 'sheet:0', range: { kind: 'rowCol', start: { row, col }, end: { row, col } }, activeCell: { row, col } };
      for (const listener of listeners) listener({ throughSeq, version, statuses: [], selection: selected, editState });
    },
    setReadOnly(value: boolean) { editState.readOnly = value; },
    async paint() {
      const pending = [...animations.values()];
      animations.clear();
      await act(async () => { for (const callback of pending) callback(0); });
    },
    async mount(props: Partial<XlsxAsyncEditorProps>) {
      const file = new Uint8Array([1]);
      const element = (next: Partial<XlsxAsyncEditorProps>) =>
        <XlsxEditor file={file} showToolbar={false} {...props} {...next} />;
      const view = render(element({}));
      await act(async () => {});
      return { ...view, rerender: (next: Partial<XlsxAsyncEditorProps>) => view.rerender(element(next)) };
    },
    dispatched(seq: number) {
      if (sent.some((command) => command.seq === seq)) return Promise.resolve(sent.find((command) => command.seq === seq)!);
      const pair = promisePair<WorkbookCommand>();
      dispatches.set(seq, pair); return pair.promise;
    },
    ack(command: WorkbookCommand, nextVersion = version, paint = true, state: 'applied' | 'noop' = 'applied') {
      version = nextVersion; throughSeq = command.seq;
      if (command.kind === 'setActiveSheet') {
        editState.activeSheet = command.payload.args[0];
        selected = { sheetId: sheets[editState.activeSheet].id,
          range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
          activeCell: { row: 0, col: 0 } };
      }
      if ('selection' in command.payload && command.payload.selection) selected = command.payload.selection;
      const status = { seq: command.seq, status: state,
        committed: state === 'applied' && (command.kind === 'applyEdits' || command.kind === 'editCell'),
        result: command.kind === 'applyEdits' ? { ok: true, applied: true, version } : undefined };
      const ack: WorkbookAck = { throughSeq, version, statuses: [status], selection: selected, editState,
        ...(paint && command.frame ? { frame: { ...frame(command.frame.requestGeneration),
          viewport: command.frame.viewport, zoom: command.frame.zoom, dpr: command.frame.dpr } } : {}) };
      for (const listener of listeners) listener(ack);
      replies.get(command.seq)!.resolve(status);
    },
    push(nextVersion: string) {
      version = nextVersion;
      for (const listener of listeners) listener({ throughSeq, version, statuses: [], editState });
    },
    refuse(command: WorkbookCommand, reason: string) {
      throughSeq = command.seq;
      const status = { seq: command.seq, status: 'refused' as const, reason, committed: false };
      for (const listener of listeners) listener({ throughSeq, version, statuses: [status], editState });
      replies.get(command.seq)!.resolve(status);
    },
    fail() { for (const listener of failures) listener(new Error('Worker closed') as Parameters<typeof listener>[0]); },
    restore() {
      cleanup(); open.mockRestore(); hydrate.mockRestore(); attach.mockRestore(); raf.mockRestore(); caf.mockRestore();
      if (canvas) Object.defineProperty(globalThis, 'OffscreenCanvas', canvas);
      else Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
      if (worker) Object.defineProperty(globalThis, 'Worker', worker);
      else Reflect.deleteProperty(globalThis, 'Worker');
    },
  };
}

describe('workbook plugin binding', () => {
  test('skip workbook lookup while loading', () => {
    const commands = createXlsxCommandController();
    const lookup = mock(() => { throw new Error('Workbook unavailable'); });
    const access: XlsxPluginEditorAccess = { handle: lookup, commands: () => commands,
      admit: async () => lookup(), readOnlyRefusal: lookup, applyEdits: lookup,
      navigator: { selectCells: lookup, scrollToCell: lookup } };
    renderHook(() => useXlsxPluginHost({ access, commands, handle: null,
      readOnly: false, selection: null, canvasRef: { current: null }, t: () => '' }));
    expect(lookup).not.toHaveBeenCalled();
  });
});

async function headerFooterFixture(): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Header" sheetId="1" r:id="rId1"/><sheet name="Plain" sheetId="2" r:id="rId2"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
  zip.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><headerFooter><oddHeader>&amp;LTitle&amp;C&amp;P</oddHeader><oddFooter>Bare footer</oddFooter></headerFooter></worksheet>');
  zip.file('xl/worksheets/sheet2.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>');
  return zip.generateAsync({ type: 'uint8array' });
}

const headerFooterSheets = [
  { headerFooter: {
    differentFirst: false, differentOddEven: false, scaleWithDoc: true, alignWithMargins: true,
    odd: {
      header: { raw: '&LTitle&C&P', left: 'Title', center: '&[Page]', right: '' },
      footer: { raw: 'Bare footer', left: '', center: 'Bare footer', right: '' },
    }, even: null, first: null,
  } },
  { headerFooter: null },
];

async function expectSheetLayoutReads(
  workbook: WorkbookHandle,
  readCells: XlsxPluginContext<State>['read']['readCells'],
  applyEdits: (request: XlsxEditRequest) => XlsxEditResult | Promise<XlsxEditResult>,
) {
  const request = { ranges: [] };
  const filterRange = 'A1:B3';
  const target = { sheetId: workbook.sheetInfo().sheetIds[0], range: { kind: 'a1', a1: filterRange } } as const;
  const layouts = [[2, 0, true], [0, 3, true], [2, 3, true], [0, 0, false]] as const;
  for (const [rows, columns, enabled] of layouts) {
    const edit = await act(async () => applyEdits({
      expectVersion: workbook.version(),
      steps: [
        { op: 'setFreezePanes', target, rows, columns },
        { op: 'setAutoFilter', target, enabled },
      ],
    }));
    expect(edit).toMatchObject({ ok: true, applied: true });
    const { frozenRows, frozenCols, autoFilter } = workbook.sheetInfo();
    expect({ frozenRows, frozenCols, autoFilter }).toEqual({
      frozenRows: rows, frozenCols: columns, autoFilter: enabled ? filterRange : null,
    });
    const read = await act(() => readCells(request));
    expect(read).toEqual(workbook.readCells(request));
    expect(read).toMatchObject({ ok: true, sheets: [
      { frozen: { rows: frozenRows, columns: frozenCols }, autoFilter },
      { frozen: { rows: 0, columns: 0 }, autoFilter: null },
    ] });
  }
}

describe('peer-less plugins', () => {
  test('worker selection changes emit one selection-settle after acknowledgement', async () => {
    const host = pluginWorker();
    const plugin = recorder('settle');
    try {
      const view = await host.mount({ plugins: [plugin.plugin] });
      await settle(400);
      plugin.events.length = 0;
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown', shiftKey: true });
      const command = await host.dispatched(1);
      await act(async () => { host.ack(command); });
      expect(plugin.events.filter((event) => event.type === 'selection-settle')).toHaveLength(0);
      await settle(400);
      expect(plugin.events.filter((event) => event.type === 'selection-settle')).toMatchObject([{ source: 'keyboard' }]);
      expect(plugin.events.filter((event) => event.type === 'selection-settle')).toHaveLength(1);
      expect(last(plugin.contexts).snapshot.selectionSettled).toBe(true);
      await settle(400);
      expect(plugin.events.filter((event) => event.type === 'selection-settle')).toHaveLength(1);
    } finally { host.restore(); }
  });

  test('worker plugins receive the locale and one change after rerender', async () => {
    const host = pluginWorker();
    const contexts: XlsxPluginContext<null>[] = [];
    const events: XlsxPluginEvent[] = [];
    const plugin = defineXlsxPlugin({ id: 'locale', createState: () => null,
      onEvent(context, event) { contexts.push(context); events.push(event); } });
    try {
      const view = await host.mount({ plugins: [plugin], i18n: { _lang: 'DE-de' } });
      await until(() => events.some((event) => event.type === 'load'));
      expect(contexts[0]!.snapshot.locale).toBe('de-DE');
      view.rerender({ i18n: { _lang: 'fr' } });
      await until(() => events.some((event) => event.type === 'locale-change'));
      expect(events.filter((event) => event.type === 'locale-change')).toEqual([
        { type: 'locale-change', generation: last(contexts).snapshot.generation, locale: 'fr' },
      ]);
      expect(last(contexts).snapshot.locale).toBe('fr');
    } finally { host.restore(); }
  });

  test('plugin reads preserve header footer facts through the worker route', async () => {
    const workbook = openWorkbook(await headerFooterFixture());
    const host = pluginWorker();
    const plugin = recorder('reader');
    const request = { ranges: [] };
    try {
      await host.mount({ plugins: [plugin.plugin] });
      await until(() => plugin.log.includes('load:loaded'));
      host.calls.readCells.mockImplementation(async () => workbook.readCells(request));
      const read = await act(() => last(plugin.contexts).read.readCells(request));
      expect(read).toEqual(workbook.readCells(request));
      expect(read).toMatchObject({ ok: true, sheets: headerFooterSheets });
    } finally {
      host.restore();
      workbook.dispose();
    }
  });

  test('plugin reads preserve engine sheet visibility through the worker route', async () => {
    const workbook = openWorkbook(fixture.slice());
    const host = pluginWorker();
    const plugin = recorder('reader');
    const request = { ranges: [] };
    try {
      await host.mount({ plugins: [plugin.plugin] });
      await until(() => plugin.log.includes('load:loaded'));
      expect(plugin.log.slice(0, 2)).toEqual(['initialize', 'load:loaded']);
      host.calls.readCells.mockImplementation(async () => workbook.readCells(request));
      const read = await act(() => last(plugin.contexts).read.readCells(request));
      expect(read).toEqual(workbook.readCells(request));
      expect(read).toMatchObject({ ok: true, sheets: [
        { visibility: 'visible' }, { visibility: 'visible' }, { visibility: 'visible' },
      ] });
    } finally {
      host.restore();
      workbook.dispose();
    }
  });

  test('plugin reads match legacy sheet layout through the worker route', async () => {
    const workbook = openWorkbook(await headerFooterFixture());
    const host = pluginWorker();
    const plugin = recorder('reader');
    try {
      await host.mount({ plugins: [plugin.plugin] });
      await until(() => plugin.log.includes('load:loaded'));
      host.calls.readCells.mockImplementation(async () => workbook.readCells({ ranges: [] }));
      await expectSheetLayoutReads(workbook, (request) => last(plugin.contexts).read.readCells(request),
        (request) => workbook.applyEdits(request));
    } finally {
      host.restore();
      workbook.dispose();
    }
  });

  test('a writing load settles after one acknowledgement', async () => {
    const host = pluginWorker();
    const finished = promisePair<void>();
    const loads: string[] = [];
    const receipts: unknown[] = [];
    const changes: string[] = [];
    const errors: XlsxPluginError[] = [];
    let writing!: XlsxPluginContext<State>;
    const plugin = recorder('writer', { async onEvent(context, event) {
      if (event.type === 'document-change') changes.push(event.version);
      if (event.type !== 'load') return;
      loads.push(event.version);
      writing = context;
      const result = await context.edits!.applyEdits(setCell(event.version, 'A1', 'value'));
      receipts.push(result);
      finished.resolve();
    } });
    try {
      await host.mount({ plugins: [plugin.plugin],
        pluginGrants: { writer: { document: 'write', editBatches: true } },
        onPluginError: (error) => errors.push(error) });
      const command = await host.dispatched(1);
      await act(async () => { host.ack(command, 'v2'); await finished.promise; });
      expect(receipts).toMatchObject([{ ok: true, applied: true, version: 'v2' }]);
      expect(loads).toEqual(['v1']);
      expect(host.sent).toMatchObject([
        { kind: 'applyEdits' }, { kind: 'applyOps', payload: { toolbar: { id: 'refreshProposals' } } },
      ]);
      expect(host.sent).toHaveLength(2);
      expect(writing.signal.aborted).toBe(false);
      expect(writing.lifetimeSignal.aborted).toBe(false);
      expect(errors).toEqual([]);
      expect(changes).toEqual(['v2']);
    } finally { host.restore(); }
  });

  for (const ending of ['replacement', 'removal'] as const) {
    test(`a waiting batch preserves its refusal on ${ending}`, async () => {
      const host = pluginWorker();
      const plugin = recorder('writer');
      try {
        const view = await host.mount({ plugins: [plugin.plugin],
          pluginGrants: { writer: { document: 'write', editBatches: true } } });
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
        const cell = view.getByTestId('xlsx-cell-editor');
        fireEvent.compositionStart(cell);
        fireEvent.change(cell, { target: { value: 'input' } });
        const pending = plugin.contexts[0].edits!.applyEdits(setCell('v1', 'A1', 'value'));
        view.rerender(ending === 'replacement' ? { file: new Uint8Array([2]) } : { plugins: [] });
        expect(await pending).toMatchObject({ ok: false, failure: {
          code: ending === 'replacement' ? 'document-replaced' : 'plugin-unavailable',
        } });
        expect(host.sent.filter((command) => command.kind === 'applyEdits')).toEqual([]);
      } finally { host.restore(); }
    });
  }

  test('attach with acknowledged selection and mode while no plugins were installed', async () => {
    const host = pluginWorker();
    const plugin = recorder('reader');
    try {
      const view = await host.mount({});
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown' });
      const selected = await host.dispatched(1);
      await act(async () => { host.ack(selected); });
      view.rerender({ readOnly: true });
      const mode = await host.dispatched(2);
      host.setReadOnly(true);
      await act(async () => { host.ack(mode); });
      view.rerender({ plugins: [plugin.plugin], readOnly: true });
      expect(plugin.contexts[0].snapshot).toMatchObject({ readOnly: true,
        selection: { sheetId: 'sheet:0', cells: selectionAt({ row: 1, col: 0 }) } });
    } finally { host.restore(); }
  });

  test('cross-sheet scrolling publishes an empty selection and paints only the destination', async () => {
    const host = pluginWorker();
    const plugin = recorder('navigator');
    const clock = selectionClock();
    try {
      const view = await host.mount({ plugins: [plugin.plugin] });
      const presented = host.session.markPresented as ReturnType<typeof mock>;
      presented.mockClear();
      const navigation = plugin.contexts[0].navigation.scrollToCell(
        { sheetId: 'sheet:1', row: 0, col: 0 }, { expectVersion: 'v1' });
      const command = await host.dispatched(1);
      expect(command.frame).toBeUndefined();
      await act(async () => { host.ack(command); });
      expect(await navigation).toEqual({ ok: true });
      await host.paint();
      expect(last(plugin.contexts).snapshot.selection).toEqual({ sheetId: 'sheet:1',
        sheetIndex: 1, cells: null, chartId: null });
      expect(view.container.querySelector('[role="tab"][aria-selected="true"]')?.textContent).toBe('Sheet2');
      expect(host.calls.sheetView).toHaveBeenCalledTimes(1);
      expect(host.calls.cellGeometry).toHaveBeenCalledTimes(1);
      expect(host.calls.frame).toHaveBeenCalledTimes(1);
      expect(presented).toHaveBeenCalledTimes(1);
      await act(async () => { host.push('v1'); });
      expect(last(plugin.contexts).snapshot.selection?.cells).toBeNull();
      const surface = view.getByTestId('xlsx-scroll');
      fireEvent.mouseDown(surface, { clientX: 120, clientY: 36, button: 0, shiftKey: true });
      expect(host.sent).toHaveLength(1);
      fireEvent.mouseDown(surface, { clientX: 120, clientY: 36, button: 0 });
      fireEvent.mouseUp(window, { clientX: 120, clientY: 36, button: 0 });
      const selecting = host.sent[1];
      expect(selecting).toMatchObject({ kind: 'select', payload: { selection: {
        sheetId: 'sheet:1', activeCell: { row: 1, col: 1 },
      } } });
      await act(async () => host.ack(selecting));
      expect(last(plugin.contexts).snapshot.selection?.cells).toEqual(selectionAt({ row: 1, col: 1 }));
    } finally { try { host.restore(); } finally { clock.restore(); } }
  });

  async function selectVisibleCell(host: ReturnType<typeof pluginWorker>, context: XlsxPluginContext<State>) {
    const navigation = context.navigation.selectCells({ sheetId: 'sheet:0',
      selection: selectionAt({ row: 1, col: 0 }) }, { expectVersion: 'v1' });
    const command = await host.dispatched(1);
    expect(command.frame).toBeUndefined();
    await act(async () => { host.ack(command); expect(await navigation).toEqual({ ok: true }); });
    await host.paint();
  }

  function expectCachedSelection({ calls }: ReturnType<typeof pluginWorker>, sheet: number) {
    expect(calls.cellGeometry).not.toHaveBeenCalled();
    expect(calls.sheetView).not.toHaveBeenCalledWith(sheet);
    expect(calls.frame.mock.calls.map(([, options]) => options?.sheet ?? sheet)).not.toContain(sheet);
  }

  test('visible selection lets print finish and later input proceed', async () => {
    const host = pluginWorker();
    const plugin = recorder('navigator');
    const printDescriptor = Object.getOwnPropertyDescriptor(window, 'print');
    const printed = mock(() => {});
    Object.defineProperty(window, 'print', { configurable: true, writable: true, value: printed });
    try {
      const view = await host.mount({ plugins: [plugin.plugin],
        pluginGrants: { navigator: { commands: ['print'] } } });
      const presented = host.session.markPresented as ReturnType<typeof mock>;
      presented.mockClear();
      await selectVisibleCell(host, plugin.contexts[0]);
      expectCachedSelection(host, 0);
      let printing!: ReturnType<XlsxPluginContext<State>['commands']['execute']>;
      await act(async () => { printing = plugin.contexts[0].commands.execute('print', null); await printing; });
      expect(host.session.whenPresented).toHaveBeenCalledWith(1);
      expect(printed).toHaveBeenCalledTimes(1);
      expect(await printing).toMatchObject({ ok: true });
      expect(host.session.presentedThroughSeq).toBe(1);
      expect(presented).toHaveBeenCalledTimes(1);
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown' });
      const next = await host.dispatched(2);
      await act(async () => { host.ack(next); });
      expect(host.session.selection?.activeCell).toEqual({ row: 2, col: 0 });
      expect(last(plugin.contexts).snapshot.selection?.cells).toEqual(selectionAt({ row: 2, col: 0 }));
    } finally {
      if (printDescriptor) Object.defineProperty(window, 'print', printDescriptor);
      else Reflect.deleteProperty(window, 'print');
      host.restore();
    }
  });

  test('visible selection uses the cache even when the neighboring sheet is prefetched', async () => {
    const host = pluginWorker();
    const plugin = recorder('navigator');
    const clock = selectionClock();
    try {
      await host.mount({ plugins: [plugin.plugin] });
      await selectVisibleCell(host, plugin.contexts[0]);
      expect(host.calls.sheetView).not.toHaveBeenCalledWith(1);
      expect(host.calls.frame.mock.calls.map(([, options]) => options?.sheet)).not.toContain(1);
      await act(async () => { await clock.tick(400); });
      expect(host.calls.sheetView.mock.calls.filter(([sheet]) => sheet === 1)).toHaveLength(1);
      expect(host.calls.frame).toHaveBeenCalledWith(expect.anything(), { sheet: 1 });
      expectCachedSelection(host, 0);
    } finally { try { host.restore(); } finally { clock.restore(); } }
  });

  test('concurrent sheet navigation finishes each reveal before starting the next', async () => {
    const host = pluginWorker(3);
    const plugin = recorder('navigator');
    const geometry = promisePair<Awaited<ReturnType<typeof host.calls.cellGeometry>>>();
    const revealing = promisePair<void>();
    host.calls.cellGeometry.mockImplementationOnce(() => { revealing.resolve(); return geometry.promise; });
    const clock = selectionClock();
    try {
      const view = await host.mount({ plugins: [plugin.plugin] });
      const context = plugin.contexts[0];
      const first = context.navigation.scrollToCell({ sheetId: 'sheet:1', row: 0, col: 0 }, { expectVersion: 'v1' });
      const second = context.navigation.scrollToCell({ sheetId: 'sheet:2', row: 0, col: 0 }, { expectVersion: 'v1' });
      const command = await host.dispatched(1);
      await act(async () => { host.ack(command); await revealing.promise; });
      expect(host.sent).toHaveLength(1);
      await act(async () => {
        geometry.resolve({ sheet: 1, version: 'v1', rect: { x: 0, y: 0, w: 96, h: 24 },
          scrollPosition: { x: 0, y: 0 } });
        expect(await first).toEqual({ ok: true });
      });
      const next = await host.dispatched(2);
      expect(next).toMatchObject({ kind: 'setActiveSheet', payload: { args: [2] } });
      await act(async () => { host.ack(next); expect(await second).toEqual({ ok: true }); });
      await host.paint();
      expect(host.session.editState.activeSheet).toBe(2);
      expect(view.getByRole('tab', { name: 'Sheet3' }).getAttribute('aria-selected')).toBe('true');
      expect(last(plugin.contexts).snapshot.layout?.sheetId).toBe('sheet:2');
      expect(last(plugin.contexts).snapshot.selection).toEqual({ sheetId: 'sheet:2',
        sheetIndex: 2, cells: null, chartId: null });
      expect(host.calls.cellGeometry).toHaveBeenCalledTimes(2);
      expect(host.calls.sheetView).toHaveBeenCalledTimes(2);
      expect(host.calls.frame).toHaveBeenCalledTimes(1);
    } finally { try { host.restore(); } finally { clock.restore(); } }
  });

  for (const expectVersion of ['v1', 'v2']) {
    test(`same-sheet navigation checks ${expectVersion} after a held edit acknowledgement`, async () => {
      const host = pluginWorker(1);
      const plugin = recorder('writer');
      try {
        await host.mount({ plugins: [plugin.plugin],
          pluginGrants: { writer: { document: 'write', editBatches: true } } });
        const context = plugin.contexts[0];
        const writing = context.edits!.applyEdits(setCell('v1', 'A1', 'value'));
        const command = await host.dispatched(1);
        let outcome: Awaited<ReturnType<typeof context.navigation.scrollToCell>> | undefined;
        let navigation!: ReturnType<typeof context.navigation.scrollToCell>;
        await act(async () => {
          navigation = context.navigation.scrollToCell({ sheetId: 'sheet:0', row: 0, col: 0 }, { expectVersion })
            .then((result) => { outcome = result; return result; });
        });
        expect(outcome).toBeUndefined();
        expect(host.calls.cellGeometry).not.toHaveBeenCalled();
        expect(host.calls.sheetView).not.toHaveBeenCalled();
        await act(async () => { host.ack(command, 'v2'); await writing; });
        expect(await navigation).toMatchObject(expectVersion === 'v2'
          ? { ok: true } : { ok: false, failure: { code: 'stale-version' } });
        expect(host.sent).toMatchObject([
          { kind: 'applyEdits' }, { kind: 'applyOps', payload: { toolbar: { id: 'refreshProposals' } } },
        ]);
        expect(host.sent).toHaveLength(2);
      } finally { host.restore(); }
    });
  }

  for (const status of ['applied', 'noop'] as const) {
    test(`selecting current cells clears the chart after an ${status} acknowledgement`, async () => {
      const host = pluginWorker();
      const plugin = recorder('navigator');
      host.charts.push({ id: 'chart', label: 'Chart', movable: false, resizable: false,
        rect: { x: 100, y: 100, w: 200, h: 100 }, clip: { x: 100, y: 100, w: 200, h: 100 } });
      try {
        const view = await host.mount({ plugins: [plugin.plugin] });
        const surface = view.getByTestId('xlsx-scroll');
        fireEvent.keyDown(surface, { key: 'ArrowDown' });
        const selected = await host.dispatched(1);
        await act(async () => { host.ack(selected); });
        await act(async () => fireEvent.mouseDown(surface, { button: 0, clientX: 120, clientY: 120 }));
        expect(view.getByTestId('xlsx-chart-selection').getAttribute('data-chart-id')).toBe('chart');
        expect(last(plugin.contexts).snapshot.selection?.chartId).toBe('chart');
        plugin.events.length = 0;
        const navigation = plugin.contexts[0].navigation.selectCells({ sheetId: 'sheet:0',
          selection: selectionAt({ row: 1, col: 0 }) }, { expectVersion: 'v1' });
        const command = await host.dispatched(2);
        expect(view.queryByTestId('xlsx-chart-selection')).not.toBeNull();
        await act(async () => { host.ack(command, 'v1', false, status); expect(await navigation).toEqual({ ok: true }); });
        expect(view.queryByTestId('xlsx-chart-selection')).toBeNull();
        expect(view.getByTestId('xlsx-selection')).toBeDefined();
        expect(plugin.events).toContainEqual(expect.objectContaining({ type: 'selection-change',
          selection: { sheetId: 'sheet:0', sheetIndex: 0, cells: selectionAt({ row: 1, col: 0 }), chartId: null } }));
        expectCachedSelection(host, 0);
      } finally { host.restore(); }
    });
  }

  test('refuse focus when a plugin ends between reveal and its continuation', async () => {
    const host = pluginWorker();
    const plugin = recorder('navigator');
    const geometry = promisePair<Awaited<ReturnType<typeof host.calls.cellGeometry>>>();
    host.calls.cellGeometry.mockImplementationOnce(() => geometry.promise);
    try {
      const view = await host.mount({ plugins: [plugin.plugin] });
      const surface = view.getByTestId('xlsx-scroll');
      const focused = spyOn(surface, 'focus');
      let top = 0;
      Object.defineProperty(surface, 'scrollTop', { configurable: true, get: () => top,
        set(value: number) {
          top = value;
          if (value > 0) queueMicrotask(() => view.rerender({ plugins: [] }));
        } });
      const navigation = plugin.contexts[0].navigation.selectCells({ sheetId: 'sheet:0',
        selection: selectionAt({ row: 60, col: 0 }) }, { expectVersion: 'v1', focus: true });
      const command = await host.dispatched(1);
      await act(async () => { host.ack(command); });
      await act(async () => { geometry.resolve({ sheet: 0, version: 'v1',
        rect: { x: 0, y: 1440, w: 96, h: 24 }, scrollPosition: { x: 0, y: 1440 } }); });
      expect(await navigation).toMatchObject({ ok: false, failure: { code: 'unsupported' } });
      expect(focused).not.toHaveBeenCalled();
      focused.mockRestore();
    } finally { host.restore(); }
  });

  test('initialize once, read through the worker and end on replacement', async () => {
    const host = pluginWorker();
    const plugin = recorder('reader');
    try {
      const view = await host.mount({ plugins: [plugin.plugin] });
      expect(plugin.log.slice(0, 2)).toEqual(['initialize', 'load:loaded']);
      const context = plugin.contexts[0];
      await act(async () => {
        expect(await context.read.version()).toEqual({ ok: true, version: 'v1' });
        await context.read.readCells({ ranges: [] });
        await context.read.findText({ text: 'value' });
        await context.read.validateEdits(setCell('v1', 'A1', 'value'));
      });
      expect(host.calls.version).toHaveBeenCalledTimes(1);
      expect(host.calls.readCells).toHaveBeenCalledTimes(1);
      expect(host.calls.findText).toHaveBeenCalledTimes(1);
      expect(host.calls.validateEdits).toHaveBeenCalledTimes(1);
      view.rerender({ plugins: [plugin.plugin] });
      await act(async () => {});
      expect(plugin.log.filter((entry) => entry === 'initialize')).toHaveLength(1);
      view.rerender({ file: new Uint8Array([2]) });
      expect(context.lifetimeSignal.aborted).toBe(true);
      expect(plugin.log.filter((entry) => entry === 'cleanup:document-replaced')).toHaveLength(1);
      expect(await context.read.version()).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
      await act(async () => {});
      expect(plugin.log.filter((entry) => entry === 'initialize')).toHaveLength(2);
      expect(host.hydrate).not.toHaveBeenCalled();
      expect(host.attach).not.toHaveBeenCalled();
      view.unmount();
      expect(plugin.log.filter((entry) => entry === 'cleanup:unmounted')).toHaveLength(1);
    } finally { host.restore(); }
  });

  test('refuse a revoked batch after admission into a saturated queue', async () => {
    const host = pluginWorker();
    const plugin = recorder('writer');
    try {
      const view = await host.mount({ plugins: [plugin.plugin],
        pluginGrants: { writer: { document: 'write', editBatches: true } } });
      expect(plugin.log[0]).toBe('initialize');
      const edits = plugin.contexts[0].edits!;
      expect(edits).not.toBeNull();
      for (let i = 0; i < 64; i += 1) {
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown' });
      }
      await host.dispatched(64);
      let pending!: ReturnType<typeof edits.applyEdits>;
      await act(async () => { pending = edits.applyEdits(setCell('v1', 'A1', 'plugin')); });
      expect(host.sent).toHaveLength(64);
      view.rerender({ pluginGrants: {} });
      const input = await host.dispatched(1);
      await act(async () => { host.ack(input); });
      expect(await pending).toMatchObject({ ok: false, failure: { code: 'permission-denied' } });
      expect(host.sent.filter((command) => command.kind === 'applyEdits')).toHaveLength(0);
      await act(async () => { for (const command of host.sent.slice(1)) host.ack(command); });
      view.rerender({ pluginGrants: { writer: { document: 'write', editBatches: true } } });
      const allowed = edits.applyEdits(setCell('v1', 'A1', 'plugin'));
      const command = await host.dispatched(65);
      expect(command).toMatchObject({ kind: 'applyEdits', payload: { args: [setCell('v1', 'A1', 'plugin')] } });
      await act(async () => { host.ack(command, 'v3'); });
      expect(await allowed).toMatchObject({ ok: true, applied: true, version: 'v3' });
      expect(host.calls.applyEdits).not.toHaveBeenCalled();
    } finally { host.restore(); }
  });

  test('publish acknowledged document, selection and painted layout events', async () => {
    const host = pluginWorker();
    const plugin = recorder('events');
    try {
      const view = await host.mount({ plugins: [plugin.plugin],
        pluginGrants: { events: { document: 'write', editBatches: true } } });
      expect(plugin.log[0]).toBe('initialize');
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'ArrowDown' });
      const selected = await host.dispatched(1);
      expect(plugin.events.filter((event) => event.type === 'selection-change' && event.selection?.cells?.focus.row === 1)).toHaveLength(0);
      await act(async () => { host.ack(selected); });
      expect(plugin.events).toContainEqual(expect.objectContaining({ type: 'selection-change', version: 'v1',
        selection: expect.objectContaining({ cells: selectionAt({ row: 1, col: 0 }) }) }));
      const context = last(plugin.contexts);
      const writing = context.edits!.applyEdits(setCell('v1', 'A1', 'value'));
      const command = await host.dispatched(2);
      expect(plugin.events.filter((event) => event.type === 'document-change')).toHaveLength(0);
      await act(async () => { host.ack(command, 'v2'); });
      await writing;
      expect(plugin.events).toContainEqual(expect.objectContaining({ type: 'document-change', version: 'v2' }));
      expect(plugin.events).toContainEqual(expect.objectContaining({ type: 'layout-change',
        layout: expect.objectContaining({ version: 'v2' }) }));
      view.rerender({ readOnly: true });
      const mode = await host.dispatched(3);
      host.setReadOnly(true);
      await act(async () => { host.ack(mode); });
      expect(plugin.events).toContainEqual(expect.objectContaining({ type: 'mode-change', readOnly: true }));
    } finally { host.restore(); }
  });

  test('cancel a superseded read before pending composition releases it', async () => {
    const host = pluginWorker();
    let reading: ReturnType<XlsxPluginContext<State>['read']['version']> | undefined;
    const plugin = recorder('reader', { async onEvent(context, event) {
      if (event.type === 'document-change' && event.version === 'v2') {
        reading = context.read.version();
        await reading;
      }
    } });
    try {
      const view = await host.mount({ plugins: [plugin.plugin] });
      expect(plugin.log[0]).toBe('initialize');
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x' });
      const cell = view.getByTestId('xlsx-cell-editor');
      fireEvent.compositionStart(cell);
      fireEvent.change(cell, { target: { value: 'input' } });
      await act(async () => { host.push('v2'); });
      expect(reading).toBeDefined();
      await act(async () => { host.push('v3'); });
      expect(await reading).toMatchObject({ ok: false, failure: { code: 'aborted' } });
      expect(host.calls.version).not.toHaveBeenCalled();
      fireEvent.compositionEnd(cell, { data: 'input', target: { value: 'input' } });
      const command = await host.dispatched(1);
      await act(async () => { host.ack(command, 'v4'); });
      expect(host.calls.version).not.toHaveBeenCalled();
    } finally { host.restore(); }
  });

  test('send navigation with a worker version precondition and preserve a stale refusal', async () => {
    const host = pluginWorker();
    const plugin = recorder('navigator');
    try {
      await host.mount({ plugins: [plugin.plugin] });
      expect(plugin.log[0]).toBe('initialize');
      const navigation = plugin.contexts[0].navigation.selectCells({ sheetId: 'sheet:0',
        selection: selectionAt({ row: 2, col: 0 }) }, { expectVersion: 'v1' });
      const command = await host.dispatched(1);
      expect(command).toMatchObject({ kind: 'setActiveSheet', payload: { expectVersion: 'v1' } });
      await act(async () => { host.push('v2'); host.refuse(command, 'stale-version'); });
      expect(await navigation).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
      expect(host.calls.cellGeometry).not.toHaveBeenCalled();
      expect(plugin.events.filter((event) => event.type === 'selection-change' && event.selection?.cells?.focus.row === 2)).toHaveLength(0);
    } finally { host.restore(); }
  });

  test('isolate a failed renderer and close surviving activations on worker failure', async () => {
    const host = pluginWorker();
    const errors: XlsxPluginError[] = [];
    const broken = recorder('broken', { panel: { title: 'Broken', placement: 'right',
      render: () => { throw new Error('Panel failed'); } } });
    const healthy = recorder('healthy', { panel: { title: 'Healthy', placement: 'left',
      render: () => <span>Still open</span> } });
    try {
      const view = await host.mount({ plugins: [broken.plugin, healthy.plugin], onPluginError: (error) => errors.push(error) });
      expect(broken.log[0]).toBe('initialize');
      expect(view.getByText('Still open')).toBeDefined();
      expect(errors).toContainEqual(expect.objectContaining({ pluginId: 'broken', phase: 'render' }));
      expect(broken.log.filter((entry) => entry === 'cleanup:failed')).toHaveLength(1);
      await act(async () => { host.fail(); });
      expect(healthy.contexts[0].lifetimeSignal.aborted).toBe(true);
      expect(view.queryByText('Still open')).toBeNull();
      expect(view.getByTestId('xlsx-error')).toBeDefined();
    } finally { host.restore(); }
  });
});

describe('XlsxEditor plugins', () => {
  editorTest('plugin reads preserve header footer facts in thread', async () => {
    const { plugin, log, contexts } = recorder('reader');
    const { api } = await mount({ plugins: [plugin], file: await headerFooterFixture() });
    await until(() => log.includes('load:loaded'));
    const request = { ranges: [] };
    const read = await act(() => last(contexts).read.readCells(request));
    expect(read).toEqual(api().handle.readCells(request));
    expect(read).toMatchObject({ ok: true, sheets: headerFooterSheets });
  });

  editorTest('plugin reads preserve engine sheet visibility in thread', async () => {
    const { plugin, log, contexts } = recorder('reader');
    const { api } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    const request = { ranges: [] };
    const read = await act(() => last(contexts).read.readCells(request));
    expect(read).toEqual(api().handle.readCells(request));
    expect(read).toMatchObject({ ok: true, sheets: [
      { visibility: 'visible' }, { visibility: 'visible' }, { visibility: 'visible' },
    ] });
  });

  editorTest('plugin reads match legacy sheet layout in thread', async () => {
    const { plugin, log, contexts } = recorder('reader');
    const { api } = await mount({ plugins: [plugin], file: await headerFooterFixture() });
    await until(() => log.includes('load:loaded'));
    await expectSheetLayoutReads(api().handle, (request) => last(contexts).read.readCells(request),
      (request) => api().applyEdits(request));
  });

  editorTest('initialize, load, one change per committed change, and cleanup on removal', async () => {
    const { plugin, log, contexts } = recorder();
    const { api, rerender } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    expect(log.slice(0, 2)).toEqual(['initialize', 'load:loaded']);
    const start = api().handle.version();
    expect(contexts[1].snapshot.version).toBe(start);
    const changes = () => log.filter((entry) => entry.startsWith('document-change'));

    let applied!: Awaited<ReturnType<XlsxEditorApi['applyEdits']>>;
    await act(async () => {
      applied = await api().applyEdits(setCell(start, 'B3', '321'));
    });
    expect(applied).toMatchObject({ ok: true, applied: true });
    await until(() => changes().includes(`document-change:${applied.ok ? applied.version : ''}`));
    expect(changes()).toEqual([`document-change:${applied.ok ? applied.version : ''}`]);

    await act(async () => {
      const stale = await api().applyEdits(setCell(start, 'B3', 'late'));
      expect(stale).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
      const noop = await api().applyEdits(setCell(api().handle.version(), 'B3', '321'));
      expect(noop).toMatchObject({ ok: true, applied: false });
    });
    await settle(30);
    expect(changes()).toHaveLength(1);

    for (const step of ['bold', 'undo', 'redo'] as const) {
      await act(async () => {
        expect(await api().commands.execute(step, null)).toMatchObject({ ok: true });
      });
      await until(() => last(changes()) === `document-change:${api().handle.version()}`);
      expect(last(changes())).toBe(`document-change:${api().handle.version()}`);
    }
    expect(changes()).toHaveLength(4);

    rerender({ plugins: [] });
    await until(() => log.includes('cleanup:removed'));
    expect(log.filter((entry) => entry.startsWith('cleanup'))).toEqual(['cleanup:removed']);
    const removed = contexts[0];
    expect(removed.lifetimeSignal.aborted).toBe(true);
    expect(removed.setState({ count: 1 })).toBe(false);
    expect(await removed.read.version()).toMatchObject({
      ok: false,
      failure: { code: 'plugin-unavailable' },
    });

    rerender({ plugins: [plugin] });
    await until(() => log.includes('load:attached'));
  });

  editorTest('document changes carry the settled version; remote updates publish too', async () => {
    const recalculated: string[] = [];
    const { plugin, log } = recorder('acme.review', {
      async onEvent(context, event) {
        if (event.type !== 'document-change') return;
        const read = await context.read.readCells({
          ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'D3' } }],
        });
        if (read.ok)
          recalculated.push(
            `${read.version === event.version}:${read.ranges[0].cells[0][0].displayText}`
          );
        log.push('document-change');
      },
    });
    const { api } = await mount({ plugins: [plugin], collaboration: {} });
    await until(() => api().handle !== undefined);
    await act(async () => {
      await api().applyEdits(setCell(api().handle.version(), 'B3', '4242'));
    });
    await until(() => recalculated.length === 1);
    expect(recalculated).toEqual(['true:4299']);

    const replica = openWorkbook(fixture, { collaborative: true, clientId: 7171 });
    try {
      replica.applyUpdate(api().handle.encodeStateAsUpdate());
      replica.editCell(0, 2, 1, '43');
      await act(async () => {
        api().handle.applyUpdate(replica.encodeStateAsUpdate(api().handle.encodeStateVector()));
      });
    } finally {
      replica.dispose();
    }
    await until(() => recalculated.length === 2);
    expect(recalculated[1]).toBe('true:100');
    expect(log.filter((entry) => entry === 'document-change')).toHaveLength(2);
  });

  editorTest('a default plugin reads and navigates but cannot mutate through any path', async () => {
    const calls: string[] = [];
    function Probe() {
      const commands = useXlsxCommands();
      const bold = commands.getState('bold');
      return (
        <>
          <button
            type="button"
            data-testid="probe"
            data-bold={bold.enabled ? 'enabled' : bold.disabledReason.code}
            onClick={() =>
              void commands.execute('bold', null).then((result) => {
                calls.push(result.ok ? 'ok' : result.failure.code);
              })
            }
          />
          <ToolbarCommandButton id="italic" />
        </>
      );
    }
    const { plugin, contexts, log } = recorder('acme.review', {
      panel: { title: 'Review', placement: 'right', render: Probe },
    });
    const { api, view } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    await settle();
    const probe = within(view.container).getByTestId('probe');
    expect(probe.getAttribute('data-bold')).toBe('permission-denied');
    fireEvent.click(probe);
    await settle();
    expect(calls).toEqual(['permission-denied']);
    const italic = within(view.getByTestId('plugin-dock-right')).getByRole('button', {
      name: 'Italic',
    });
    expect(italic.getAttribute('aria-disabled')).toBe('true');
    expect(document.getElementById(italic.getAttribute('aria-describedby')!)?.textContent).toBe(
      'The host application has not allowed this plugin to use this command.'
    );
    expect(api().commands.getState('italic').enabled).toBe(true);

    const context = last(contexts);
    expect(context.edits).toBeNull();
    expect(await context.commands.execute('bold', null)).toMatchObject({
      ok: false,
      failure: { code: 'permission-denied' },
    });
    const read = await context.read.readCells({
      ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3:B4' } }],
    });
    expect(read.ok).toBe(true);
    if (!read.ok) return;
    expect(read.ranges[0].cells.map((row) => row[0].displayText)).toEqual(['100', '200']);
    expect(await context.read.findText({ text: 'Quarterly' })).toMatchObject({
      ok: true,
      version: read.version,
    });
    expect(await context.read.validateEdits(setCell(read.version, 'B3', '1'))).toMatchObject({
      ok: true,
      wouldApply: true,
    });
    const origin = { anchor: { row: 0, col: 0 }, focus: { row: 0, col: 0 } };
    expect(
      await context.navigation.selectCells(
        { sheetId: 'sheet:missing', selection: origin },
        { expectVersion: read.version }
      )
    ).toMatchObject({ ok: false, failure: { code: 'missing-target' } });
    expect(
      await context.navigation.selectCells(
        { sheetId: 'sheet:1', selection: origin },
        { expectVersion: 'stale' }
      )
    ).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
    expect(api().handle.version()).toBe(read.version);
    expect(input(api(), 2, 1)).toBe('100');
  });

  editorTest('proposal-change admits the owning plugin\'s handler, microtask and nested onEvent mutations only inside its window', async () => {
    let host!: pluginHosts.XlsxPluginHost;
    const createHost = pluginHosts.createXlsxPluginHost;
    const capture = spyOn(pluginHosts, 'createXlsxPluginHost').mockImplementation((access) => {
      host = createHost(access);
      return host;
    });
    let dispatching: Event | undefined;
    let activationId = '';
    let armed = false;
    let notification = 0;
    const own: unknown[] = [];
    const delivered: unknown[] = [];
    const nested: unknown[] = [];
    const gestures: boolean[] = [];
    const plugin = defineXlsxPlugin({
      id: 'event-gesture', createState: () => null,
      panel: { title: 'Events', placement: 'left', render: ({ context }) => (
        <button type="button" data-testid="event-gesture" onClick={(event) => {
          event.stopPropagation();
          armed = true;
          host.proposalsChanged('gesture-proposals');
          void context.commands.execute('bold', null).then((result) => own.push(result));
          queueMicrotask(() => {
            void context.commands.execute('bold', null).then((result) => own.push(result));
          });
        }}>Bold</button>
      ) },
      onEvent(context, event) {
        if (armed && event.type === 'proposal-change') {
          armed = false;
          gestures.push(gestureFor(activationId));
          void context.commands.execute('bold', null).then((result) => delivered.push(result));
          host.localeChanged(`gesture-${++notification}`);
        } else if (notification > 0 && event.type === 'locale-change') {
          void context.commands.execute('bold', null).then((result) => nested.push(result));
        }
      },
    });
    let mounted!: Awaited<ReturnType<typeof mount>>;
    try {
      mounted = await mount({ plugins: [plugin],
        pluginGrants: { 'event-gesture': { document: 'write', commands: ['bold'] } } });
    } finally {
      capture.mockRestore();
    }
    const { view } = mounted;
    await settle();
    const button = view.getByTestId('event-gesture');
    const marker = button.closest<HTMLElement>('[data-plugin-activation]')!;
    activationId = marker.dataset.pluginActivation!;
    const release = trackPluginGestures(marker,
      (event) => { dispatching = event; return true; }, () => dispatching);
    try {
      fireEvent.click(button);
      Object.defineProperty(dispatching!, 'eventPhase', { value: Event.BUBBLING_PHASE });
      await until(() => delivered.length === 1 && nested.length === 1 && own.length === 2);
      expect(delivered[0]).toMatchObject({ ok: true, status: 'executed' });
      expect(nested[0]).toMatchObject({ ok: true, status: 'executed' });
      expect(own).toEqual([
        expect.objectContaining({ ok: true, status: 'executed' }),
        expect.objectContaining({ ok: true, status: 'executed' }),
      ]);
      expect(gestures).toEqual([true]);
      dispatching = undefined;
      armed = true;
      host.proposalsChanged('outside-proposals');
      await until(() => delivered.length === 2 && nested.length === 2);
      expect(delivered[1]).toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
      expect(nested[1]).toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
      expect(gestures).toEqual([true, false]);
    } finally {
      release();
    }
  });

  editorTest('the owning plugin\'s handler is admitted during dispatch but its later await and timer are refused', async () => {
    let dispatching: Event | undefined;
    let resume!: () => void;
    const gate = new Promise<void>((resolve) => { resume = resolve; });
    const results: unknown[] = [];
    const timers: unknown[] = [];
    const plugin = defineXlsxPlugin({
      id: 'await-gesture', createState: () => null,
      panel: { title: 'Await', placement: 'left', render: ({ context }) => (
        <button type="button" data-testid="await-gesture" onClick={async () => {
          setTimeout(() => {
            void context.commands.execute('bold', null).then((result) => timers.push(result));
          }, 0);
          results.push(await context.commands.execute('bold', null));
          await gate;
          results.push(await context.commands.execute('bold', null));
        }}>Bold</button>
      ) },
    });
    const { view } = await mount({ plugins: [plugin],
      pluginGrants: { 'await-gesture': { document: 'write', commands: ['bold'] } } });
    await settle();
    const button = view.getByTestId('await-gesture');
    const release = trackPluginGestures(button.closest<HTMLElement>('[data-plugin-activation]')!,
      (event) => { dispatching = event; return true; }, () => dispatching);
    try {
      fireEvent.click(button);
      await until(() => results.length === 1);
      resume();
      await until(() => results.length === 2 && timers.length === 1);
      expect(results[1]).toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
      expect(timers[0]).toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
      expect(results[0]).toMatchObject({ ok: true, status: 'executed' });
    } finally {
      resume();
      release();
    }
  });

  editorTest('granted built-in mutations need a gesture in their panel; granted views run', async () => {
    let dispatching: Event | undefined;
    const trusted = (event: Event) => { dispatching = event; return true; };
    const currentEvent = () => dispatching;
    const results: unknown[] = [];
    const toolbarResults: unknown[] = [];
    function Probe({ context }: { context: XlsxPluginContext<State> }) {
      const bold = useXlsxCommands().getState('bold');
      return (
        <div>
          <output data-testid="probe">{bold.enabled ? 'enabled' : bold.disabledReason.code}</output>
          <button type="button" data-testid="gesture-bold" onClick={() => {
            void context.commands.execute('bold', null).then((result) => results.push(result));
          }}>Bold</button>
          <button type="button" data-testid="delayed-bold" onClick={() => {
            setTimeout(() => {
              void context.commands.execute('bold', null).then((result) => results.push(result));
            }, 0);
          }}>Delayed bold</button>
        </div>
      );
    }
    const { plugin, contexts, log } = recorder('acme.review', {
      panel: { title: 'Review', placement: 'left', render: Probe },
      commands: [{ id: 'format', label: 'Gesture bold', mutatesDocument: true, execute(context) {
        const result = context.commands.execute('bold', null);
        void result.then((value) => toolbarResults.push(value));
        return result;
      } }],
      toolbar: ['format'],
    });
    const { api, view, rerender } = await mount({
      plugins: [plugin],
      pluginGrants: { 'acme.review': { document: 'write', commands: ['bold', 'zoom'] } },
    });
    await until(() => log.includes('load:loaded'));
    await settle();
    expect(within(view.container).getByTestId('probe').textContent).toBe('enabled');
    const context = last(contexts);
    expect(await context.commands.execute('bold', null)).toMatchObject({
      ok: false,
      failure: { code: 'unsupported-policy' },
    });
    const before = api().commands.getState('bold').active;
    const button = within(view.container).getByTestId('gesture-bold');
    const release = trackPluginGestures(button.closest<HTMLElement>('[data-plugin-activation]')!, trusted, currentEvent);
    try {
      fireEvent.click(button);
      await until(() => results.length === 1);
      expect(results[0]).toMatchObject({ ok: true, status: 'executed' });
      expect(api().commands.getState('bold').active).toBe(!before);
      fireEvent.click(within(view.container).getByTestId('delayed-bold'));
      await until(() => results.length === 2);
      expect(results[1]).toMatchObject({ ok: false, failure: { code: 'unsupported-policy' } });
      expect(api().commands.getState('bold').active).toBe(!before);
    } finally {
      release();
    }
    const more = view.getByTestId('xlsx-toolbar-more');
    await act(() => more.focus());
    fireEvent.keyDown(more, { key: 'ArrowDown' });
    const overflow = view.getByRole('menu', { name: 'More toolbar items' });
    const toolbarButton = within(overflow).queryByRole('menuitem', { name: /^Gesture bold/ })
      ?? within(overflow).getByRole('menuitemcheckbox', { name: /^Gesture bold/ });
    const releaseToolbar = trackPluginGestures(toolbarButton.closest<HTMLElement>('[data-plugin-activation]')!, trusted, currentEvent);
    try {
      fireEvent.click(toolbarButton);
      await until(() => toolbarResults.length === 1);
      expect(toolbarResults[0]).toMatchObject({ ok: true, status: 'executed' });
      expect(api().commands.getState('bold').active).toBe(before);
    } finally {
      releaseToolbar();
    }
    expect(await act(() => context.commands.execute('zoom', { scale: 2 }))).toEqual({
      ok: true,
      status: 'executed',
    });
    expect(api().commands.getState('zoom').value).toBe(2);
    expect(api().commands.getState('bold').enabled).toBe(true);
    await act(async () => {
      rerender({ plugins: [plugin], pluginGrants: { 'acme.review': { commands: ['bold'] } } });
    });
    await until(() => within(view.container).getByTestId('probe').textContent === 'permission-denied');
    const ungrantedButton = within(view.container).getByTestId('gesture-bold');
    const releaseUngrant = trackPluginGestures(ungrantedButton.closest<HTMLElement>('[data-plugin-activation]')!, trusted, currentEvent);
    try {
      fireEvent.click(ungrantedButton);
      await until(() => results.length === 3);
      expect(results[2]).toMatchObject({ ok: false, failure: { code: 'permission-denied' } });
    } finally {
      releaseUngrant();
    }
  });

  editorTest('edit batches need their grant, wait for pending input and respect readOnly', async () => {
    const clipboard = holdClipboard();
    try {
      const { plugin, contexts, log } = recorder();
      const { api, view, rerender } = await mount({ plugins: [plugin], pluginGrants: WRITE });
      await until(() => log.includes('load:loaded'));
      const edits = last(contexts).edits!;
      expect(edits).not.toBeNull();
      const before = api().handle.version();

      await queuePaste(view, api());
      let settled = false;
      const late = edits.applyEdits(setCell(before, 'B4', 'Too late')).finally(() => {
        settled = true;
      });
      await settle();
      expect(settled).toBe(false);
      await act(async () => clipboard.resolve('Pasted'));
      expect(await late).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
      expect(input(api(), 2, 1)).toBe('Pasted');

      const applied = await act(() =>
        edits.applyEdits(setCell(api().handle.version(), 'B4', 'Plugin'))
      );
      expect(applied).toMatchObject({ ok: true, applied: true });
      expect(input(api(), 3, 1)).toBe('Plugin');
      await act(async () => {
        await api().commands.execute('undo', null);
      });
      expect(input(api(), 3, 1)).toBe('200');
      const version = api().handle.version();
      expect(
        await edits.applyEdits({ ...setCell(version, 'B4', 'Hidden'), history: 'none' })
      ).toMatchObject({ ok: false, failure: { code: 'permission-denied' } });

      rerender({ plugins: [plugin], pluginGrants: WRITE, readOnly: true });
      await until(() => log.includes('mode-change:true'));
      expect(await edits.applyEdits(setCell(version, 'B4', 'Read-only'))).toMatchObject({
        ok: false,
        version,
        failure: { code: 'read-only' },
      });
      expect(await last(contexts).read.validateEdits(setCell(version, 'B4', 'x'))).toMatchObject({
        ok: false,
        failure: { code: 'read-only' },
      });

      rerender({ plugins: [plugin], pluginGrants: {}, readOnly: false });
      await until(() => log.includes('grants-change'));
      expect(await edits.applyEdits(setCell(version, 'B4', 'Revoked'))).toMatchObject({
        ok: false,
        failure: { code: 'permission-denied' },
      });

      const grant: { document: 'write'; editBatches?: true } = {
        document: 'write',
        editBatches: true,
      };
      const grants = { 'acme.review': grant };
      const changes = () => log.filter((entry) => entry === 'grants-change').length;
      rerender({ plugins: [plugin], pluginGrants: grants });
      await until(() => changes() === 2);
      delete grant.editBatches;
      rerender({ plugins: [plugin], pluginGrants: grants });
      await until(() => changes() === 3);
      expect(await edits.applyEdits(setCell(version, 'B4', 'Revoked in place'))).toMatchObject({
        ok: false,
        failure: { code: 'permission-denied' },
      });
      expect(api().handle.version()).toBe(version);
    } finally {
      clipboard.restore();
    }
  });

  editorTest('contributed commands run with their plugin, from the toolbar, API and shortcuts', async () => {
    const calls: string[] = [];
    const errors: XlsxPluginError[] = [];
    const owner = recorder('acme.review', {
      commands: [
        {
          id: 'mark',
          label: 'Mark',
          mutatesDocument: false,
          shortcuts: ['Mod+Shift+M', 'Mod+B'],
          getState: (context) => ({ enabled: true, active: context.state.count > 0 }),
          execute(context) {
            calls.push(context.pluginId);
            context.setState((previous) => ({ count: previous.count + 1 }));
            return { ok: true, status: 'executed' };
          },
        },
      ],
      toolbar: ['mark'],
    });
    const other = recorder('other');
    const { api, view } = await mount({
      plugins: [owner.plugin, other.plugin],
      onPluginError: (error) => errors.push(error),
    });
    await until(() => owner.log.includes('load:loaded') && other.log.includes('load:loaded'));
    await settle();
    const id = 'plugin:acme.review/mark' as const;
    expect(api().commands.getDescriptor(id)).toMatchObject({ label: 'Mark' });
    expect(errors.map((error) => [error.pluginId, error.phase])).toEqual([
      ['acme.review', 'definition'],
    ]);

    const more = view.getByTestId('xlsx-toolbar-more');
    await act(() => more.focus());
    fireEvent.keyDown(more, { key: 'ArrowDown' });
    const menu = view.getByRole('menu', { name: 'More toolbar items' });
    const entry = within(menu).getByRole('menuitemcheckbox', { name: /^Mark/ });
    expect(entry.getAttribute('aria-checked')).toBe('false');
    fireEvent.click(entry);
    await settle();
    expect(calls).toEqual(['acme.review']);
    expect(api().commands.getState(id).active).toBe(true);

    expect(await act(() => api().commands.execute(id, null))).toMatchObject({ ok: true });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'M', shiftKey: true, ...chord });
    await settle();
    expect(calls).toEqual(['acme.review', 'acme.review', 'acme.review']);

    expect(await last(other.contexts).commands.execute(id, null)).toMatchObject({
      ok: false,
      failure: { code: 'permission-denied' },
    });

    cleanup();
    const custom = await mount({
      plugins: [owner.plugin],
      toolbar: (
        <EditorToolbar mode="commands">
          <EditorToolbar.Toolbar>
            <XlsxPluginToolbar />
          </EditorToolbar.Toolbar>
        </EditorToolbar>
      ),
    });
    await until(() => custom.view.container.querySelector('button[aria-label="Mark"]') !== null);
  });

  editorTest('contributed commands return their own failures and batch refusals unchanged', async () => {
    const returned: XlsxPluginCommandResult[] = [];
    const paused = { code: 'paused', message: 'Paused' };
    const owner = recorder('acme.review', {
      commands: [
        {
          id: 'quota',
          label: 'Quota',
          mutatesDocument: false,
          getState: (context) =>
            context.state.count > 0
              ? { enabled: false, disabledReason: paused }
              : { enabled: true },
          execute(context) {
            context.setState({ count: 1 });
            returned.push({ ok: false, failure: { code: 'quota-exceeded', message: 'Try later' } });
            return last(returned);
          },
        },
        {
          id: 'stale',
          label: 'Stale',
          mutatesDocument: true,
          async execute(context) {
            const result = await context.edits!.applyEdits(setCell('stale', 'B4', 'Late'));
            returned.push(result.ok ? { ok: true, status: 'executed' } : result);
            return last(returned);
          },
        },
      ],
    });
    const { api } = await mount({ plugins: [owner.plugin], pluginGrants: WRITE });
    await until(() => owner.log.includes('load:loaded'));
    const commands = api().commands;

    expect(await act(() => commands.execute('plugin:acme.review/quota', null))).toBe(returned[0]);
    expect(await act(() => commands.execute('plugin:acme.review/quota', null))).toEqual({
      ok: false,
      failure: paused,
    });
    const stale = await act(() => commands.execute('plugin:acme.review/stale', null));
    expect(stale).toBe(returned[1]);
    if (stale.ok || !('version' in stale)) throw new Error('expected a batch refusal');
    expect([stale.version, stale.failure.code]).toEqual([api().handle.version(), 'stale-version']);

    const builtIn: XlsxCommandResult = await act(() => commands.execute('zoom', { scale: 2 }));
    expect(builtIn.ok).toBe(true);
  });

  editorTest('a failing contribution is isolated and the others keep working', async () => {
    const errors: XlsxPluginError[] = [];
    const broken = defineXlsxPlugin({
      id: 'broken',
      createState: () => null,
      panel: {
        title: 'Broken',
        placement: 'left',
        render: () => {
          throw new Error('render failed');
        },
      },
      commands: [
        {
          id: 'go',
          label: 'Go',
          mutatesDocument: false,
          execute: () => ({ ok: true, status: 'executed' }),
        },
      ],
      toolbar: ['go'],
    });
    const cleanups: string[] = [];
    const throwing = defineXlsxPlugin({
      id: 'throws',
      createState: () => null,
      initialize(context) {
        context.onCleanup((reason) => {
          cleanups.push(reason);
          throw new Error('cleanup failed');
        });
      },
      onEvent(_context, event) {
        if (event.type === 'load') throw new Error('load failed');
      },
    });
    const rejectsAction = defineXlsxPlugin({
      id: 'rejects-action',
      createState: () => null,
      panel: {
        title: 'Action',
        placement: 'bottom',
        render: ({ context }) => (
          <button
            type="button"
            data-testid="failing-action"
            onClick={() =>
              void context.run(async () => {
                throw new Error('action rejected');
              })
            }
          />
        ),
      },
    });
    const healthy = recorder('healthy', {
      panel: { title: 'Healthy', placement: 'left', render: () => <p data-testid="healthy">ok</p> },
    });
    const { api, view } = await mount({
      plugins: [broken, throwing, rejectsAction, healthy.plugin],
      onPluginError: (error) => {
        errors.push(error);
        throw new Error('reporter failed');
      },
    });
    await until(() =>
      errors.some((error) => error.pluginId === 'broken' && error.phase === 'render')
    );
    await until(() =>
      errors.some((error) => error.pluginId === 'throws' && error.phase === 'cleanup')
    );
    expect(errors.find((error) => error.pluginId === 'throws')?.phase).toBe('event');
    expect(cleanups).toEqual(['failed']);
    await until(() => within(view.container).queryByTestId('failing-action') !== null);
    fireEvent.click(within(view.container).getByTestId('failing-action'));
    await until(() =>
      errors.some((error) => error.pluginId === 'rejects-action' && error.phase === 'action')
    );
    await settle();
    expect(within(view.container).queryByTestId('failing-action')).toBeNull();
    expect(within(view.container).getByTestId('healthy').textContent).toBe('ok');
    expect(api().commands.getDescriptor('plugin:broken/go')).toBeNull();
    expect(api().commands.getState('save').enabled).toBe(true);
  });

  editorTest('replacing the workbook ends the activation and loads a fresh one', async () => {
    const { plugin, log, contexts } = recorder();
    const { rerender } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    const first = contexts[0];
    rerender({ plugins: [plugin], file: fixture.slice() });
    await until(() => log.includes('load:replaced'));
    expect(log.indexOf('cleanup:document-replaced')).toBeLessThan(log.indexOf('load:replaced'));
    expect(first.lifetimeSignal.aborted).toBe(true);
    expect(await first.read.version()).toMatchObject({
      ok: false,
      failure: { code: 'document-replaced' },
    });
    const fresh = last(contexts);
    expect(fresh.snapshot.generation).not.toBe(first.snapshot.generation);
    expect(await fresh.read.version()).toMatchObject({ ok: true });
  });

  editorTest('a workbook replaced from onReady never reaches plugins; its successor loads once', async () => {
    const { plugin, log, contexts } = recorder();
    const plugins = [plugin];
    const ready: XlsxEditorApi[] = [];
    function Host() {
      const [file, setFile] = useState(fixture);
      return (
        <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
          file={file}
          plugins={plugins}
          onReady={(api) => {
            ready.push(api);
            if (ready.length === 1) setFile(charted);
          }}
        />
      );
    }
    render(<Host />);
    await until(() => ready.length === 2 && log.includes('load:loaded'));
    await settle(50);
    expect(log).toEqual(['initialize', 'load:loaded']);
    expect(await last(contexts).read.version()).toMatchObject({
      ok: true,
      version: last(ready).handle.version(),
    });
  });

  editorTest('StrictMode setup, cleanup and setup leaves one live activation', async () => {
    const { plugin, log, contexts } = recorder();
    await mount({ plugins: [plugin] }, true);
    await until(() => log.includes('load:loaded'));
    await settle();
    const initialized = log.filter((entry) => entry === 'initialize').length;
    const cleaned = log.filter((entry) => entry.startsWith('cleanup')).length;
    expect(initialized - cleaned).toBe(1);
    const live = new Set(
      contexts
        .filter((context) => !context.lifetimeSignal.aborted)
        .map((context) => context.lifetimeSignal)
    );
    expect(live.size).toBe(1);
  });

  editorTest('navigation resolves sheet ids after input, keeps focus and reports selections', async () => {
    const { plugin, events, contexts, log } = recorder('acme.review', {
      panel: {
        title: 'Review',
        placement: 'right',
        render: () => <input data-testid="panel-input" aria-label="Note" />,
      },
    });
    const { api, view } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    const context = () => last(contexts);
    const version = api().handle.version();
    const scroll = view.getByTestId('xlsx-scroll');
    const field = view.getByTestId('panel-input');
    await act(() => field.focus());
    const reversed = { anchor: { row: 3, col: 2 }, focus: { row: 1, col: 0 } };
    expect(
      await act(() =>
        context().navigation.selectCells(
          { sheetId: 'sheet:1', selection: reversed },
          { expectVersion: version }
        )
      )
    ).toEqual({ ok: true });
    expect(sheetTabs(view)[1].getAttribute('aria-selected')).toBe('true');
    expect(document.activeElement).toBe(field);
    await until(() =>
      events.some(
        (event) =>
          event.type === 'selection-change' &&
          event.selection?.sheetId === 'sheet:1' &&
          event.selection.cells?.anchor.row === 3
      )
    );
    expect(context().snapshot.selection).toEqual({
      sheetId: 'sheet:1',
      sheetIndex: 1,
      cells: reversed,
      chartId: null,
    });

    expect(
      await act(() =>
        context().navigation.selectCells(
          { sheetId: 'sheet:1', selection: selectionAt({ row: 0, col: 1 }) },
          { expectVersion: version, focus: true }
        )
      )
    ).toEqual({ ok: true });
    expect(document.activeElement).toBe(scroll);

    const position = api().handle.cellPosition(1, 40, 0);
    expect(
      await act(() =>
        context().navigation.scrollToCell(
          { sheetId: 'sheet:1', row: 40, col: 0 },
          { expectVersion: version, align: 'start' }
        )
      )
    ).toEqual({ ok: true });
    await until(() => scroll.scrollTop === position.y);
    expect(context().snapshot.selection?.cells).toEqual(selectionAt({ row: 0, col: 1 }));

    expect(
      await act(() =>
        context().navigation.scrollToCell(
          { sheetId: 'sheet:0', row: 2, col: 1 },
          { expectVersion: version }
        )
      )
    ).toEqual({ ok: true });
    await until(() => context().snapshot.selection?.sheetId === 'sheet:0');
    expect(context().snapshot.selection?.cells).toBeNull();

    for (const target of [
      { sheetId: 'sheet:0', row: 2_000_000, col: 0 },
      { sheetId: 'sheet:0', row: -1, col: 0 },
      { sheetId: 'sheet:9', row: 0, col: 0 },
    ]) {
      expect(
        await context().navigation.scrollToCell(target, { expectVersion: version })
      ).toMatchObject({ ok: false, failure: { code: 'missing-target' } });
    }
    await act(async () => {
      await api().applyEdits(setCell(version, 'B3', 'Moved on'));
    });
    expect(
      await context().navigation.selectCells(
        { sheetId: 'sheet:1', selection: selectionAt({ row: 0, col: 0 }) },
        { expectVersion: version }
      )
    ).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
    expect(sheetTabs(view)[0].getAttribute('aria-selected')).toBe('true');
  });

  for (const change of ['replaced', 'removed'] as const) {
    const what = change === 'replaced' ? 'the workbook is replaced' : 'its plugin is removed';
    editorTest(`a reveal deferred to the next frame is dropped once ${what}`, async () => {
      const { plugin, contexts, log } = recorder();
      const { api, view, rerender } = await mount({ plugins: [plugin] });
      await until(() => log.includes('load:loaded'));
      const scroll = view.getByTestId('xlsx-scroll');
      const navigated = await act(async () => {
        const result = await last(contexts).navigation.scrollToCell(
          { sheetId: 'sheet:0', row: 60, col: 0 },
          { expectVersion: api().handle.version(), align: 'start' }
        );
        rerender(
          change === 'replaced' ? { plugins: [plugin], file: fixture.slice() } : { plugins: [] }
        );
        return result;
      });
      expect(navigated).toEqual({ ok: true });
      await until(() => log.includes(change === 'replaced' ? 'load:replaced' : 'cleanup:removed'));
      await settle(50);
      expect(scroll.scrollTop).toBe(0);
    });
  }

  editorTest('layouts follow the painted frame, its version, sheet, zoom and scroll', async () => {
    const layouts: (string | null)[] = [];
    const contexts: XlsxPluginContext<null>[] = [];
    const plugin = defineXlsxPlugin<null>({
      id: 'acme.review',
      createState: () => null,
      onEvent(context, event) {
        contexts.push(context);
        if (event.type === 'layout-change') layouts.push(event.layout?.version ?? null);
      },
      overlay: ({ context, geometry }) => (
        <div
          data-testid="layout-marker"
          data-layout={geometry.layout.id}
          data-version={geometry.layout.version}
          data-snapshot={context.snapshot.version}
          data-sheet={geometry.layout.sheetId}
          data-zoom={geometry.layout.zoom}
          data-y={geometry.layout.viewport.y}
        />
      ),
    });
    const { api, view } = await mount({ plugins: [plugin] });
    const marker = () => view.container.querySelector<HTMLElement>('[data-testid="layout-marker"]');
    await until(() => marker() !== null);
    const version = api().handle.version();
    expect(marker()!.dataset).toMatchObject({ version, snapshot: version, sheet: 'sheet:0' });
    const layer = view.getByTestId('plugin-overlays');
    const canvas = view.getByTestId('xlsx-scroll').querySelector('canvas')!;
    expect(layer.parentElement).toBe(canvas.parentElement);
    expect(
      layer.compareDocumentPosition(view.getByTestId('xlsx-overlay-host')) &
        Node.DOCUMENT_POSITION_FOLLOWING
    ).toBeTruthy();
    expect(layer.style.pointerEvents).toBe('none');

    let next = '';
    await act(async () => {
      const applied = await api().applyEdits(setCell(version, 'B3', 'Changed'));
      if (applied.ok) next = applied.version;
    });
    await until(() => marker()?.dataset.version === next);
    const afterEdit = layouts.slice(layouts.lastIndexOf(version) + 1);
    expect(afterEdit).not.toContain(version);
    expect(last(afterEdit)).toBe(next);

    await act(async () => {
      await api().commands.execute('zoom', { scale: 1.5 });
    });
    await until(() => marker()?.dataset.zoom === '1.5');

    await act(async () => {
      await last(contexts).navigation.selectCells(
        { sheetId: 'sheet:1', selection: selectionAt({ row: 0, col: 0 }) },
        { expectVersion: next }
      );
    });
    await until(() => marker()?.dataset.sheet === 'sheet:1');
    expect(last(contexts).snapshot.layout?.sheetId).toBe('sheet:1');

    const scroll = view.getByTestId('xlsx-scroll');
    const before = marker()!.dataset.layout;
    scroll.scrollTop = 150;
    fireEvent.scroll(scroll);
    await until(() => marker()?.dataset.y === String(150 / 1.5));
    expect(marker()!.dataset.layout).not.toBe(before);
  });

  editorTest('frozen panes keep their cells in place while the body scrolls', async () => {
    const source = openWorkbook(fixture.slice());
    source.applyOps([
      {
        type: 'setFreezePane',
        sheet: 0,
        pane: { rows: 2, cols: 1, top_left: { row: 2, col: 1 } },
      },
    ]);
    const frozen = source.save();
    source.dispose();
    const contexts: XlsxPluginContext<null>[] = [];
    const plugin = defineXlsxPlugin<null>({
      id: 'acme.frozen',
      createState: () => null,
      onEvent(context) {
        contexts.push(context);
      },
    });
    const { api, view } = await mount({ plugins: [plugin], file: frozen });
    const geometry = () => last(contexts)?.geometry ?? null;
    await until(() => geometry() !== null);
    const scroll = view.getByTestId('xlsx-scroll');
    scroll.scrollTop = 200;
    fireEvent.scroll(scroll);
    await until(() => geometry()?.layout.viewport.y === 200);
    const frame = api().handle.displayList(geometry()!.layout.viewport).grid!;
    const cell = (row: number, col: number) =>
      geometry()!.getCellRect({ sheetId: 'sheet:0', row, col });
    expect(cell(0, 0)).toMatchObject({ x: 0, y: frame.rowOffsets[0] });
    expect(cell(1, 0)?.y).toBe(frame.rowOffsets[1]);
    const body = frame.rowIndices![2];
    expect(body).toBeGreaterThan(2);
    expect(cell(body, 1)?.y).toBe(frame.rowOffsets[2]);
    expect(cell(2, 1)).toBeNull();
  });

  editorTest('public presenters and hooks bind contributed commands', async () => {
    const calls: string[] = [];
    function Bound() {
      const mark = useXlsxCommand('plugin:acme.review/mark');
      return (
        <output data-testid="bound">{`${mark.label}:${mark.state.enabled}:${mark.shortcut}`}</output>
      );
    }
    const owner = recorder('acme.review', {
      commands: [
        {
          id: 'mark',
          label: 'Mark',
          mutatesDocument: false,
          shortcuts: ['Mod+Shift+M'],
          execute(context) {
            calls.push(context.pluginId);
            return { ok: true, status: 'executed' };
          },
        },
      ],
    });
    const { view } = await mount({
      plugins: [owner.plugin],
      toolbar: (
        <EditorToolbar mode="commands">
          <EditorToolbar.Toolbar>
            <ToolbarCommandButton id="plugin:acme.review/mark" />
            <ToolbarCommandButton id="plugin:acme.review/absent" label="Absent" />
            <Bound />
          </EditorToolbar.Toolbar>
        </EditorToolbar>
      ),
    });
    const button = (name: string) =>
      view.container.querySelector<HTMLElement>(`button[aria-label="${name}"]`);
    await until(() => button('Mark') !== null);
    expect(button('Absent')).toBeNull();
    expect(view.getByTestId('bound').textContent).toMatch(/^Mark:true:.+M$/);
    fireEvent.click(button('Mark')!);
    await settle();
    expect(calls).toEqual(['acme.review']);
  });

  editorTest('two editors keep separate activations and events', async () => {
    const { plugin, contexts, log } = recorder();
    const first = await mount({ plugins: [plugin] });
    const second = await mount({ plugins: [plugin], file: fixture.slice() });
    await until(() => log.filter((entry) => entry === 'load:loaded').length === 2);
    expect(new Set(contexts.map((context) => context.lifetimeSignal)).size).toBe(2);
    await act(async () => {
      await first.api().applyEdits(setCell(first.api().handle.version(), 'B3', 'One'));
    });
    await settle(30);
    const changed = contexts.filter(
      (context) => context.snapshot.version === first.api().handle.version()
    );
    expect(new Set(changed.map((context) => context.lifetimeSignal)).size).toBe(1);
    expect(log.filter((entry) => entry.startsWith('document-change'))).toHaveLength(1);
    expect(input(second.api(), 2, 1)).toBe('100');
  });

  editorTest('the demo review plugin works through the documented exports', async () => {
    mock.module('@betteroffice/xlsx-react', () => publicApi);
    const demo = '../../../../apps/demo/app/xlsx/ReviewPlugin';
    const { reviewPlugin } = (await import(demo)) as { reviewPlugin: XlsxPlugin };
    const { api, view, rerender } = await mount({ plugins: [reviewPlugin] });
    const body = within(view.container);
    const action = () => body.getByRole('button', { name: 'Mark selection reviewed' });
    await until(() => body.queryByText(/3 sheets, version/) !== null);
    await until(() => body.queryByText(/Selection A1: 1 cells/) !== null);
    expect(action().hasAttribute('disabled')).toBe(true);
    const mark = 'plugin:demo.review/mark-reviewed' as const;
    expect(api().commands.getState(mark).disabledReason?.code).toBe('write-not-granted');
    expect(api().commands.getDescriptor(mark)?.label).toBe('Mark reviewed');

    const grants = { 'demo.review': { document: 'write', editBatches: true } } as const;
    rerender({ plugins: [reviewPlugin], pluginGrants: grants });
    await until(() => !action().hasAttribute('disabled'));
    fireEvent.click(action());
    await until(() => body.queryByText('Marked the selection as reviewed.') !== null);
    expect(api().handle.selectionFormatting(0, 'A1:A1').fillColor).toBe('#d9ead3');

    fireEvent.click(body.getByRole('button', { name: 'Summary' }));
    await until(() => sheetTabs(view)[1].getAttribute('aria-selected') === 'true');

    rerender({ plugins: [reviewPlugin], pluginGrants: grants, readOnly: true });
    await until(() => action().hasAttribute('disabled'));

    rerender({ plugins: [], pluginGrants: grants });
    await until(() => body.queryByRole('button', { name: 'Mark selection reviewed' }) === null);
  });

  editorTest('plugins that are not defined through defineXlsxPlugin are reported, not run', async () => {
    const errors: XlsxPluginError[] = [];
    await mount({
      plugins: [{ id: 'raw' } as unknown as XlsxPlugin],
      onPluginError: (error) => errors.push(error),
    });
    await settle();
    expect(errors.map((error) => [error.pluginId, error.phase])).toEqual([['raw', 'definition']]);
  });
});

describe('XlsxEditor plugin boundaries and races', () => {
  /** An editor with an overlay input and a panel whose button and field also render in a portal. */
  async function mountKeyboardProbe(marks: string[]) {
    function Panel() {
      return (
        <>
          <button type="button" data-testid="panel-button">
            Panel
          </button>
          <input data-testid="panel-input" aria-label="Panel note" />
          {createPortal(
            <>
              <input data-testid="portal-input" aria-label="Portal" />
              <button type="button" data-testid="portal-button">
                Portal
              </button>
            </>,
            document.body
          )}
        </>
      );
    }
    const owner = defineXlsxPlugin<null>({
      id: 'acme.review',
      createState: () => null,
      overlay: () => (
        <input data-testid="overlay-input" aria-label="Note" style={{ pointerEvents: 'auto' }} />
      ),
      commands: [
        {
          id: 'mark',
          label: 'Mark',
          mutatesDocument: false,
          shortcuts: ['Mod+Shift+K'],
          execute(context) {
            marks.push(context.pluginId);
            return { ok: true, status: 'executed' };
          },
        },
      ],
      toolbar: ['mark'],
    });
    const other = defineXlsxPlugin<null>({
      id: 'acme.other',
      createState: () => null,
      panel: { title: 'Other', placement: 'right', render: Panel },
    });
    const mounted = await mount({ plugins: [owner, other] });
    await until(
      () =>
        mounted.view.queryByTestId('overlay-input') !== null &&
        mounted.view.queryByTestId('panel-button') !== null
    );
    await act(async () => {
      mounted.api().selectCells(0, selectionAt({ row: 2, col: 1 }));
    });
    const version = mounted.api().handle.version();
    await act(async () => {
      await mounted.api().applyEdits(setCell(version, 'B3', 'Edited'));
    });
    return mounted;
  }

  editorTest('text fields and clicks in plugin chrome never reach the grid', async () => {
    const clipboard = holdClipboard();
    try {
      const marks: string[] = [];
      const { api, view } = await mountKeyboardProbe(marks);
      const version = api().handle.version();
      const nameBox = view.getByTestId('xlsx-name-box') as HTMLInputElement;
      const fields = [
        view.getByTestId('overlay-input'),
        view.getByTestId('panel-input'),
        document.body.querySelector<HTMLElement>('[data-testid="portal-input"]')!,
      ];
      for (const field of fields) {
        for (const key of ['x', 'Backspace', 'Delete', 'Enter', 'F2', 'ArrowDown']) {
          fireEvent.keyDown(field, { key });
        }
        for (const key of ['z', 'v', 'x']) fireEvent.keyDown(field, { key, ...chord });
        fireEvent.keyDown(field, { key: 'z', shiftKey: true, ...chord });
        fireEvent.keyDown(field, { key: 'K', shiftKey: true, ...chord });
        fireEvent.mouseDown(field);
        fireEvent.click(field);
        fireEvent.doubleClick(field);
        await settle();
        expect(api().handle.version()).toBe(version);
        expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
        expect(nameBox.value).toBe('B3');
      }
      expect(clipboard.reads).toHaveLength(0);
      expect(marks).toEqual([]);
    } finally {
      clipboard.restore();
    }
  });

  editorTest('pointer movement over plugin chrome drives no grid gesture or hover', async () => {
    const opened = openWorkbook(charted.slice());
    const painted = opened.displayList({ x: 0, y: 0, ...VIEWPORT });
    const [chart] = painted.charts!;
    const cell = (row: number, col: number) => {
      const rect = cellRect(painted.grid!, row, col)!;
      return { clientX: rect.x + rect.w / 2, clientY: rect.y + rect.h / 2 };
    };
    const center = {
      clientX: chart.clip.x + chart.clip.w / 2,
      clientY: chart.clip.y + chart.clip.h / 2,
    };
    const { plugin } = recorder('acme.review', {
      overlay: () => (
        <input data-testid="overlay-input" aria-label="Note" style={{ pointerEvents: 'auto' }} />
      ),
    });
    const { view } = await mount({ plugins: [plugin], file: charted });
    await until(() => view.queryByTestId('overlay-input') !== null);
    const surface = view.getByTestId('xlsx-scroll');
    const overlay = view.getByTestId('overlay-input');
    const nameBox = view.getByTestId('xlsx-name-box') as HTMLInputElement;

    fireEvent.mouseMove(surface, center);
    expect(surface.style.cursor).toBe('move');
    fireEvent.mouseMove(overlay, center);
    expect(surface.style.cursor).toBe('default');

    fireEvent.mouseDown(surface, cell(0, 0));
    fireEvent.mouseMove(overlay, { ...cell(10, 0), buttons: 1 });
    fireEvent.mouseUp(window, cell(10, 0));
    await settle();
    expect(nameBox.value).toBe('A1');

    fireEvent.mouseDown(surface, center);
    await until(() => view.queryByTestId('xlsx-chart-selection') !== null);
    const left = view.getByTestId('xlsx-chart-selection').style.left;
    fireEvent.mouseMove(overlay, {
      clientX: center.clientX + 40,
      clientY: center.clientY + 24,
      buttons: 1,
    });
    expect(view.getByTestId('xlsx-chart-selection').style.left).toBe(left);
    fireEvent.mouseUp(window, center);
    opened.dispose();
  });

  editorTest('built-in shortcuts act on the editor from plugin chrome; contributed ones run for their owner', async () => {
    const marks: string[] = [];
    const { api, view } = await mountKeyboardProbe(marks);
    const toolbarMark = view.container.querySelector<HTMLElement>('button[aria-label="Mark"]')!;
    const steps: [HTMLElement, boolean, string][] = [
      [view.getByTestId('panel-button'), false, '100'],
      [
        within(view.getByTestId('plugin-dock-right')).getByRole('tab', { name: 'Other' }),
        true,
        'Edited',
      ],
      [document.body.querySelector<HTMLElement>('[data-testid="portal-button"]')!, false, '100'],
      [toolbarMark, true, 'Edited'],
    ];
    for (const [target, shiftKey, expected] of steps) {
      fireEvent.keyDown(target, { key: 'z', shiftKey, ...chord });
      await settle();
      expect(input(api(), 2, 1)).toBe(expected);
    }

    const bold = api().handle.selectionFormatting(0, 'B3:B3').bold;
    fireEvent.keyDown(view.getByTestId('panel-button'), { key: 'b', ...chord });
    await settle();
    expect(api().handle.selectionFormatting(0, 'B3:B3').bold).toBe(!bold);

    fireEvent.keyDown(view.getByTestId('panel-button'), { key: 'K', shiftKey: true, ...chord });
    fireEvent.keyDown(document.body.querySelector<HTMLElement>('[data-testid="portal-button"]')!, {
      key: 'K',
      shiftKey: true,
      ...chord,
    });
    await settle();
    expect(marks).toEqual(['acme.review', 'acme.review']);
  });

  editorTest('proposal events and anchors follow host review in a read-only editor', async () => {
    const events: XlsxPluginEvent[] = [];
    const contexts: XlsxPluginContext<null>[] = [];
    const plugin = defineXlsxPlugin<null>({ id: 'acme.proposals', createState: () => null,
      onEvent(context, event) { contexts.push(context); events.push(event); },
      overlay: ({ context }) => { contexts.push(context); return null; } });
    const { api, view } = await mount({ file: await hostProposalWorkbook(), plugins: [plugin],
      readOnly: true, allowHostProposals: true });
    const stage = async (value: string) => {
      const result = await act(() => api().proposeChanges!({ agentId: 'Host agent',
        edits: [{ sheet: 0, row: 2, col: 1, input: value }] }));
      if (!result.ok) throw new Error(result.failure.message);
      return result.proposal.id;
    };
    const first = await stage('123');
    await until(() => last(contexts)?.geometry?.getAnchorGeometry({ kind: 'proposal', id: first }).ok === true);
    const geometry = last(contexts).geometry!;
    const cell = geometry.getCellRect({ sheetId: 'sheet:0', row: 2, col: 1 });
    expect(geometry.getAnchorGeometry({ kind: 'proposal', id: first }))
      .toMatchObject({ ok: true, rects: [cell], anchor: cell });
    const scroll = view.getByTestId('xlsx-scroll');
    scroll.scrollTop = 40;
    fireEvent.scroll(scroll);
    await until(() => last(contexts).geometry?.layout.viewport.y === 40);
    expect(geometry.getAnchorGeometry({ kind: 'proposal', id: first }))
      .toMatchObject({ ok: false, failure: { code: 'layout-unavailable' } });
    const scrolled = last(contexts).geometry!;
    expect(scrolled.getAnchorGeometry({ kind: 'proposal', id: first }))
      .toMatchObject({ ok: true, anchor: scrolled.getCellRect({ sheetId: 'sheet:0', row: 2, col: 1 }) });
    await act(async () => { api().selectCells(1, selectionAt({ row: 2, col: 1 })); });
    await until(() => last(contexts).geometry?.layout.sheetId === 'sheet:1');
    expect(last(contexts).geometry!.getAnchorGeometry({ kind: 'proposal', id: first }))
      .toMatchObject({ ok: false, failure: { code: 'missing-target' } });
    await act(async () => { api().selectCells(0, selectionAt({ row: 2, col: 1 })); });
    await until(() => last(contexts).geometry?.layout.sheetId === 'sheet:0');
    expect(last(contexts).geometry!.getAnchorGeometry({ kind: 'proposal', id: first })).toMatchObject({ ok: true });
    expect(events.filter((event) => event.type === 'proposal-change')).toHaveLength(1);
    await act(() => api().commands.execute('proposalAccept', { proposalId: first }));
    expect(input(api(), 2, 1)).toBe('123');
    await until(() => events.filter((event) => event.type === 'proposal-change').length === 2);
    const second = await stage('456');
    await act(() => api().commands.execute('proposalReject', { proposalId: second }));
    await until(() => events.filter((event) => event.type === 'proposal-change').length === 4);
    expect(input(api(), 2, 1)).toBe('123');
    expect(last(contexts).geometry?.getAnchorGeometry({ kind: 'proposal', id: second }))
      .toMatchObject({ ok: false, failure: { code: 'unknown-proposal' } });
  });

  editorTest('proposal events report stale decisions and structural changes', async () => {
    const events: XlsxPluginEvent[] = [];
    const plugin = defineXlsxPlugin<null>({ id: 'acme.proposal-state', createState: () => null,
      onEvent(_context, event) { events.push(event); } });
    const { api } = await mount({ file: await hostProposalWorkbook(), plugins: [plugin],
      readOnly: true, allowHostProposals: true });
    const result = await act(() => api().proposeChanges!({ agentId: 'agent',
      edits: [{ sheet: 0, row: 2, col: 1, input: '123' }] }));
    if (!result.ok) throw new Error(result.failure.message);
    await act(async () => { api().handle.editCell(0, 2, 1, 'changed'); api().refreshProposals(); });
    const beforeStale = events.filter((event) => event.type === 'proposal-change').length;
    const stale = await act(() => api().commands.execute('proposalAccept', { proposalId: result.proposal.id }));
    expect(stale).toMatchObject({ ok: false, failure: { code: 'proposal-stale' } });
    await until(() => events.filter((event) => event.type === 'proposal-change').length > beforeStale);
    const beforeStructure = events.filter((event) => event.type === 'proposal-change').length;
    await act(async () => {
      api().handle.applyOps([{ type: 'insertRows', sheet: 0, at: 0, count: 1 }]);
      api().refreshProposals();
    });
    await until(() => events.filter((event) => event.type === 'proposal-change').length > beforeStructure);
  });

  editorTest('retained geometry refuses in the same step as a committed change or a new frame', async () => {
    let retained: XlsxPluginGeometry | null = null;
    const duringChange: unknown[] = [];
    const contexts: XlsxPluginContext<null>[] = [];
    const plugin = defineXlsxPlugin<null>({
      id: 'acme.review',
      createState: () => null,
      onEvent(context, event) {
        contexts.push(context);
        if (event.type === 'document-change' && retained) {
          duringChange.push(retained.getCellRect({ sheetId: 'sheet:0', row: 2, col: 1 }));
        }
      },
      overlay: () => <div data-testid="layout-marker" />,
    });
    const { api, view } = await mount({ plugins: [plugin] });
    const b3 = { sheetId: 'sheet:0', row: 2, col: 1 };
    await until(() => contexts.some((context) => context.geometry !== null));
    retained = contexts.find((context) => context.geometry !== null)!.geometry!;
    expect(retained.getCellRect(b3)).not.toBeNull();

    api().handle.editCell(0, 2, 1, 'Direct');
    expect(retained.getCellRect(b3)).toBeNull();
    expect(
      retained.getRangeRect({ sheetId: 'sheet:0', range: { top: 0, left: 0, bottom: 1, right: 1 } })
    ).toBeNull();
    await until(() => duringChange.length > 0);
    expect(duringChange).toEqual([null]);

    await until(() => last(contexts).geometry?.getCellRect(b3) != null);
    const painted = last(contexts).geometry!;
    expect(painted.layout.version).toBe(api().handle.version());
    const scroll = view.getByTestId('xlsx-scroll');
    scroll.scrollTop = 40;
    fireEvent.scroll(scroll);
    await until(() => last(contexts).geometry?.layout.viewport.y === 40);
    expect(painted.getCellRect(b3)).toBeNull();
  });

  editorTest('replacement during initialization, a queued read or an action refuses', async () => {
    const clipboard = holdClipboard();
    try {
      let release!: () => void;
      const gate = new Promise<void>((done) => (release = done));
      const log: string[] = [];
      const errors: XlsxPluginError[] = [];
      const contexts: XlsxPluginContext<null>[] = [];
      let first: XlsxPluginContext<null> | null = null;
      const plugin = defineXlsxPlugin<null>({
        id: 'acme.review',
        createState: () => null,
        async initialize(context) {
          context.onCleanup((reason) => {
            log.push(`cleanup:${reason}`);
          });
          if (first) return;
          first = context;
          await gate;
          const result = await context.read.version();
          log.push(result.ok ? 'read:ok' : `read:${result.failure.code}`);
        },
        onEvent(context, event) {
          contexts.push(context);
          if (event.type === 'load') log.push(`load:${event.reason}`);
        },
      });
      const onPluginError = (error: XlsxPluginError) => errors.push(error);
      const { api, view, rerender } = await mount({ plugins: [plugin], onPluginError });
      await until(() => first !== null);
      rerender({ plugins: [plugin], onPluginError, file: fixture.slice() });
      await until(() => log.includes('load:replaced'));
      release();
      await until(() => log.some((entry) => entry.startsWith('read:')));
      expect(log).toEqual(['cleanup:document-replaced', 'load:replaced', 'read:document-replaced']);

      const second = last(contexts);
      await queuePaste(view, api());
      const reading = second.read.readCells({ ranges: [] });
      let acted: unknown = null;
      let proceed!: () => void;
      const waiting = new Promise<void>((done) => (proceed = done));
      const action = second.run(async (context) => {
        await waiting;
        acted = await context.read.version();
      });
      rerender({ plugins: [plugin], onPluginError, file: fixture.slice() });
      expect(await reading).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
      proceed();
      await action;
      expect(acted).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
      await until(() => log.filter((entry) => entry === 'load:replaced').length === 2);
      await act(async () => clipboard.resolve('late'));
      await settle();
      expect(errors).toEqual([]);
    } finally {
      clipboard.restore();
    }
  });

  editorTest('queued writes check the grant and readOnly when they run, not when they were issued', async () => {
    const clipboard = holdClipboard();
    try {
      const { plugin, contexts, log } = recorder();
      const { api, view, rerender } = await mount({ plugins: [plugin], pluginGrants: WRITE });
      await until(() => log.includes('load:loaded'));
      const edits = last(contexts).edits!;

      await queuePaste(view, api());
      const revoked = edits.applyEdits(setCell(api().handle.version(), 'B4', 'Revoked'));
      rerender({ plugins: [plugin], pluginGrants: {} });
      await until(() => log.includes('grants-change'));
      await act(async () => clipboard.resolve('First'));
      expect(await revoked).toMatchObject({ ok: false, failure: { code: 'permission-denied' } });

      rerender({ plugins: [plugin], pluginGrants: WRITE });
      await until(() => log.filter((entry) => entry === 'grants-change').length === 2);
      await queuePaste(view, api());
      const readOnly = last(contexts).edits!.applyEdits(
        setCell(api().handle.version(), 'B4', 'Read-only')
      );
      rerender({ plugins: [plugin], pluginGrants: WRITE, readOnly: true });
      await until(() => log.includes('mode-change:true'));
      await act(async () => clipboard.resolve('Second'));
      expect(await readOnly).toMatchObject({ ok: false, failure: { code: 'read-only' } });
      expect(input(api(), 2, 1)).toBe('First');
      expect(input(api(), 3, 1)).toBe('200');
    } finally {
      clipboard.restore();
    }
  });

  editorTest('a deferred command completes with the grant and workbook current then', async () => {
    let store: XlsxCommandStore | null = null;
    function Panel() {
      store = useXlsxCommands();
      return null;
    }
    const grants = { 'acme.review': { commands: ['zoom'] } } as const;
    const { plugin, log } = recorder('acme.review', {
      panel: { title: 'Review', placement: 'left', render: Panel },
    });
    const { api, rerender } = await mount({ plugins: [plugin], pluginGrants: grants });
    await until(() => store !== null && log.includes('load:loaded'));
    const revoked = xlsxCommandController(store!)!.prepare('zoom');
    rerender({ plugins: [plugin], pluginGrants: {} });
    await until(() => log.includes('grants-change'));
    expect(await revoked.execute({ scale: 2 })).toMatchObject({
      ok: false,
      failure: { code: 'permission-denied' },
    });

    rerender({ plugins: [plugin], pluginGrants: grants });
    await until(() => log.filter((entry) => entry === 'grants-change').length === 2);
    const replaced = xlsxCommandController(store!)!.prepare('zoom');
    rerender({ plugins: [plugin], pluginGrants: grants, file: fixture.slice() });
    await until(() => log.includes('load:replaced'));
    expect(await replaced.execute({ scale: 2 })).toMatchObject({ ok: false });
    expect(api().commands.getState('zoom').value).toBe(1);
  });

  editorTest('a clearing batch across sheets publishes exactly one change', async () => {
    const { plugin, log } = recorder();
    const { api } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    let applied!: Awaited<ReturnType<XlsxEditorApi['applyEdits']>>;
    await act(async () => {
      applied = await api().applyEdits({
        expectVersion: api().handle.version(),
        steps: [setCell('', 'B3', '').steps[0], { ...setCell('', 'A1', '', 'sheet:1').steps[0] }],
      });
    });
    expect(applied).toMatchObject({ ok: true, applied: true });
    await until(() => log.includes(`document-change:${applied.ok ? applied.version : ''}`));
    expect(log.filter((entry) => entry.startsWith('document-change'))).toEqual([
      `document-change:${applied.ok ? applied.version : ''}`,
    ]);
  });

  editorTest('registrations follow id and revision; duplicates and late cleanups are handled', async () => {
    const errors: XlsxPluginError[] = [];
    const a = recorder('acme.a');
    const b = recorder('acme.b');
    const onPluginError = (error: XlsxPluginError) => errors.push(error);
    const { rerender } = await mount({ plugins: [a.plugin, b.plugin], onPluginError });
    await until(() => a.log.includes('load:loaded') && b.log.includes('load:loaded'));
    const firstA = a.contexts[0];

    rerender({ plugins: [b.plugin, a.plugin], onPluginError });
    const sameRevision = recorder('acme.a');
    rerender({ plugins: [b.plugin, sameRevision.plugin], onPluginError });
    await settle();
    expect([...a.log, ...b.log].filter((entry) => entry.startsWith('cleanup'))).toEqual([]);
    expect(firstA.lifetimeSignal.aborted).toBe(false);
    expect(sameRevision.log).toEqual([]);

    const revised = recorder('acme.a', { revision: 2 });
    rerender({ plugins: [b.plugin, revised.plugin], onPluginError });
    await until(() => revised.log.includes('load:attached'));
    expect(a.log).toContain('cleanup:definition-replaced');
    expect(firstA.lifetimeSignal.aborted).toBe(true);

    const late: string[] = [];
    firstA.onCleanup((reason) => {
      late.push(reason);
    });
    expect(late).toEqual(['definition-replaced']);

    const twin = recorder('acme.b');
    rerender({ plugins: [b.plugin, twin.plugin, revised.plugin], onPluginError });
    await until(() => b.log.includes('cleanup:removed'));
    expect(twin.log).toEqual([]);
    expect(errors.map((error) => [error.pluginId, error.phase])).toEqual([
      ['acme.b', 'definition'],
    ]);
  });
});

/** Bytes of `fixture` after `ops`, applied through the engine's operation escape hatch. */
function withOps(bytes: Uint8Array, ops: unknown[]): Uint8Array {
  const workbook = openWorkbook(bytes.slice());
  try {
    workbook.applyOps(ops);
    return workbook.save();
  } finally {
    workbook.dispose();
  }
}

describe('XlsxEditor plugin adapters', () => {
  editorTest('public parts that need editor internals render nothing in a contribution', async () => {
    function Panel() {
      const bar = (
        <EditorToolbar mode="commands">
          <EditorToolbar.FormulaBar />
        </EditorToolbar>
      );
      return (
        <>
          {bar}
          {createPortal(<div data-testid="portal-bar">{bar}</div>, document.body)}
        </>
      );
    }
    const { plugin, log } = recorder('acme.review', {
      panel: { title: 'Review', placement: 'right', render: Panel },
      overlay: () => <EditorToolbar.FormulaBar />,
    });
    const { api, view } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    await until(() => view.queryByTestId('plugin-dock-right') !== null);
    await settle();
    const inputs = document.body.querySelectorAll('[data-testid="xlsx-formula-input"]');
    expect(inputs).toHaveLength(1);
    expect(view.getByTestId('xlsx-toolbar').contains(inputs[0])).toBe(true);
    await act(async () => {
      api().selectCells(0, selectionAt({ row: 2, col: 1 }));
    });
    const formula = inputs[0] as HTMLInputElement;
    fireEvent.change(formula, { target: { value: 'Typed' } });
    fireEvent.keyDown(formula, { key: 'Enter' });
    expect(input(api(), 2, 1)).toBe('Typed');
  });

  editorTest('a load hook that applies a batch every run loads once, then sees its change', async () => {
    const receipts: unknown[] = [];
    const seen: string[] = [];
    const { plugin } = recorder('acme.review', {
      async onEvent(context, event) {
        if (event.type === 'load' || event.type === 'document-change') {
          seen.push(`${event.type}:${event.version}`);
        }
        if (event.type !== 'load' || !context.edits) return;
        const applied = await context.edits.applyEdits(
          setCell(event.version, 'B3', `From load ${seen.length}`)
        );
        receipts.push(applied);
        if (applied.ok) context.setState({ count: receipts.length }, applied.version);
      },
      panel: {
        title: 'Loaded',
        placement: 'left',
        render: ({ context }) => <output data-testid="loaded">{context.state.count}</output>,
      },
    });
    const { api, view } = await mount({ plugins: [plugin], pluginGrants: WRITE });
    await until(() => within(view.container).queryByTestId('loaded')?.textContent === '1');
    await until(() => seen.includes(`document-change:${api().handle.version()}`));
    const version = api().handle.version();
    const [load] = seen;
    expect(receipts).toMatchObject([
      { ok: true, applied: true, baseVersion: load.slice(5), version },
    ]);
    expect(input(api(), 2, 1)).toBe('From load 1');
    expect(seen).toEqual([load, `document-change:${version}`]);
  });

  editorTest('a change the load hook did not make delivers load again at the latest version', async () => {
    const loads: string[] = [];
    const changes: string[] = [];
    let release!: () => void;
    const gate = new Promise<void>((done) => (release = done));
    const { plugin } = recorder('acme.review', {
      async onEvent(_context, event) {
        if (event.type === 'document-change') changes.push(event.version);
        if (event.type !== 'load') return;
        loads.push(event.version);
        if (loads.length === 1) await gate;
      },
    });
    const { api } = await mount({ plugins: [plugin] });
    await until(() => loads.length === 1);
    const before = api().handle.version();
    await act(async () => {
      await api().applyEdits(setCell(before, 'B3', 'External'));
    });
    release();
    await until(() => loads.length === 2);
    await settle(50);
    expect(loads).toEqual([before, api().handle.version()]);
    expect(loads[1]).not.toBe(before);
    expect(changes).toEqual([]);
  });

  editorTest('defineXlsxPlugin keeps the contributions it was given when they change in place', () => {
    const shortcuts = ['Mod+Shift+R'];
    const commands = [
      {
        id: 'run',
        label: 'Run',
        mutatesDocument: false,
        shortcuts,
        execute: () => ({ ok: true, status: 'executed' }) as const,
      },
    ];
    const toolbar = ['run'];
    const panel = { title: 'Review', placement: 'left' as const, render: () => null };
    const plugin = defineXlsxPlugin<null>({
      id: 'acme.keys',
      createState: () => null,
      commands,
      toolbar,
      panel,
    });
    shortcuts.push('Mod+Shift+B');
    commands.push({ ...commands[0], id: 'late' });
    toolbar.length = 0;
    panel.title = 'Changed';
    const definition = pluginDefinition(plugin)!;
    expect(definition.commands!.map((command) => [command.id, command.shortcuts])).toEqual([
      ['run', ['Mod+Shift+R']],
    ]);
    expect(definition.toolbar).toEqual(['run']);
    expect(definition.panel!.title).toBe('Review');
    expect(Object.isFrozen(definition.commands![0].shortcuts)).toBe(true);
  });

  editorTest('a workbook whose onReady throws never reaches plugins', async () => {
    const { plugin, log } = recorder('acme.review', {
      panel: { title: 'Review', placement: 'right', render: () => <p>panel</p> },
    });
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={fixture}
        plugins={[plugin]}
        onReady={() => {
          throw new Error('host setup failed');
        }}
      />
    );
    await until(() => view.queryByTestId('xlsx-error') !== null);
    await settle(50);
    expect(log).toEqual([]);
    expect(view.queryByTestId('plugin-dock-right')).toBeNull();
  });

  editorTest('plugin shortcuts without Mod, Alt or a function key are invalid definitions', async () => {
    const errors: XlsxPluginError[] = [];
    const definition = (id: string, chord: string) =>
      recorder(id, {
        commands: [
          {
            id: 'mark',
            label: 'Mark',
            mutatesDocument: false,
            shortcuts: [chord],
            execute: () => ({ ok: true, status: 'executed' }),
          },
        ],
      });
    const deleting = definition('acme.delete', 'Delete');
    const entering = definition('acme.enter', 'Enter');
    await mount({
      plugins: [deleting.plugin, entering.plugin],
      onPluginError: (error) => errors.push(error),
    });
    await settle(50);
    expect(errors.map((error) => [error.pluginId, error.phase, String(error.error)])).toEqual([
      ['acme.delete', 'definition', 'TypeError: Command "mark" has an invalid shortcut'],
      ['acme.enter', 'definition', 'TypeError: Command "mark" has an invalid shortcut'],
    ]);
    expect([...deleting.log, ...entering.log]).toEqual([]);
  });

  editorTest('plugin shortcuts the editor handles are reported; the others dispatch', async () => {
    const errors: XlsxPluginError[] = [];
    const runs: string[] = [];
    const { plugin, log } = recorder('acme.review', {
      commands: [
        {
          id: 'mark',
          label: 'Mark',
          mutatesDocument: false,
          shortcuts: ['Mod+V', 'Alt+ArrowDown', 'F2', 'Mod+Shift+R', 'F7'],
          execute(context) {
            runs.push(context.pluginId);
            return { ok: true, status: 'executed' };
          },
        },
      ],
    });
    const { api, view } = await mount({
      plugins: [plugin],
      onPluginError: (error) => errors.push(error),
    });
    await until(() => log.includes('load:loaded'));
    await settle();
    const descriptor = api().commands.getDescriptor('plugin:acme.review/mark');
    expect(descriptor?.shortcuts.map((shortcut) => shortcut.chord)).toEqual(['Mod+Shift+R', 'F7']);
    expect(errors.map((error) => String(error.error))).toEqual([
      expect.stringMatching(/Mod\+V .* the grid/),
      expect.stringMatching(/Alt\+ArrowDown .* the grid/),
      expect.stringMatching(/F2 .* the grid/),
    ]);
    const surface = view.getByTestId('xlsx-scroll');
    fireEvent.keyDown(surface, { key: 'R', shiftKey: true, ...chord });
    fireEvent.keyDown(surface, { key: 'F7' });
    await settle();
    expect(runs).toEqual(['acme.review', 'acme.review']);
  });

  editorTest('a reveal deferred to the next frame is dropped once the user switches sheets', async () => {
    const { plugin, contexts, log } = recorder();
    const { api, view } = await mount({ plugins: [plugin] });
    await until(() => log.includes('load:loaded'));
    const scroll = view.getByTestId('xlsx-scroll');
    const navigated = await act(async () => {
      const result = await last(contexts).navigation.scrollToCell(
        { sheetId: 'sheet:0', row: 60, col: 0 },
        { expectVersion: api().handle.version(), align: 'start' }
      );
      fireEvent.click(sheetTabs(view)[1]);
      return result;
    });
    expect(navigated).toEqual({ ok: true });
    await settle(50);
    expect(sheetTabs(view)[1].getAttribute('aria-selected')).toBe('true');
    expect(scroll.scrollTop).toBe(0);
  });

  editorTest('plugin reads and batches land after cell and formula drafts and a composition', async () => {
    const { plugin, contexts, log } = recorder();
    const { api, view } = await mount({ plugins: [plugin], pluginGrants: WRITE });
    await until(() => log.includes('load:loaded'));
    const context = () => last(contexts);
    const b3 = { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'B3' } };
    await act(async () => {
      api().selectCells(0, selectionAt({ row: 2, col: 1 }));
    });
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    fireEvent.change(view.getByTestId('xlsx-cell-editor'), { target: { value: 'Cell draft' } });
    const read = await act(() => context().read.readCells({ ranges: [b3] }));
    expect(read).toMatchObject({ ok: true, version: api().handle.version() });
    if (read.ok) expect(read.ranges[0].cells[0][0].displayText).toBe('Cell draft');
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();

    const before = api().handle.version();
    fireEvent.change(view.getByTestId('xlsx-formula-input'), {
      target: { value: 'Formula draft' },
    });
    expect(
      await act(() => context().edits!.applyEdits(setCell(before, 'B3', 'Batch')))
    ).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
    expect(input(api(), 2, 1)).toBe('Formula draft');

    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const cell = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    await act(() => cell.focus());
    fireEvent.compositionStart(cell);
    fireEvent.change(cell, { target: { value: '日本' } });
    const order: string[] = [];
    let composing!: Promise<typeof read>;
    await act(async () => {
      composing = context().read.readCells({ ranges: [b3] }).then((result) => {
        order.push('read');
        return result;
      });
    });
    fireEvent.change(cell, { target: { value: '日本語' } });
    const composed = await act(async () => {
      fireEvent.compositionEnd(cell);
      order.push('compositionEnd');
      return composing;
    });
    expect(order).toEqual(['compositionEnd', 'read']);
    expect(composed).toMatchObject({ ok: true, version: api().handle.version() });
    if (composed.ok) expect(composed.ranges[0].cells[0][0].displayText).toBe('日本語');
  });

  editorTest('plugin reads wait for a chart nudge and refuse during a chart drag', async () => {
    const [chart] = (() => {
      const workbook = openWorkbook(charted.slice());
      try {
        return workbook.displayList({ x: 0, y: 0, ...VIEWPORT }).charts!;
      } finally {
        workbook.dispose();
      }
    })();
    const center = {
      clientX: chart.clip.x + chart.clip.w / 2,
      clientY: chart.clip.y + chart.clip.h / 2,
    };
    const { plugin, contexts, log } = recorder();
    const { api, view } = await mount({ plugins: [plugin], file: charted });
    await until(() => log.includes('load:loaded'));
    const surface = view.getByTestId('xlsx-scroll');
    fireEvent.mouseDown(surface, center);
    expect(await act(() => last(contexts).read.version())).toMatchObject({
      ok: false,
      failure: { code: 'input-failed' },
    });
    fireEvent.mouseUp(window, center);

    const before = api().handle.version();
    await act(async () => {
      fireEvent.keyDown(surface, { key: 'ArrowRight' });
    });
    expect(api().handle.version()).toBe(before);
    const read = await act(() => last(contexts).read.version());
    expect(read).toMatchObject({ ok: true });
    if (read.ok) expect(read.version).not.toBe(before);
    expect(read).toMatchObject({ version: api().handle.version() });
  });

  editorTest('geometry follows variable and hidden tracks and addresses merged areas as ranges', async () => {
    const file = withOps(fixture, [
      { type: 'setColWidth', sheet: 0, col: 0, width: 8 },
      { type: 'setColWidth', sheet: 0, col: 1, width: 30 },
      { type: 'setRowHeight', sheet: 0, row: 3, height: 0 },
      { type: 'setRowHeight', sheet: 0, row: 4, height: 40 },
      {
        type: 'mergeCells',
        sheet: 0,
        range: { start: { row: 5, col: 1 }, end: { row: 6, col: 2 } },
      },
    ]);
    const contexts: XlsxPluginContext<null>[] = [];
    const plugin = defineXlsxPlugin<null>({
      id: 'acme.geometry',
      createState: () => null,
      onEvent(context) {
        contexts.push(context);
      },
    });
    const { api } = await mount({ plugins: [plugin], file });
    const geometry = () => last(contexts)?.geometry ?? null;
    await until(() => geometry()?.layout.zoom === 1);
    for (const zoom of [1, 2]) {
      if (zoom !== 1) {
        await act(async () => {
          await api().commands.execute('zoom', { scale: zoom });
        });
        await until(() => geometry()?.layout.zoom === zoom);
      }
      const cell = (row: number, col: number) =>
        geometry()!.getCellRect({ sheetId: 'sheet:0', row, col });
      const frame = api().handle.displayList(geometry()!.layout.viewport).grid!;
      const painted = cellRect(frame, 2, 1)!;
      expect(cell(2, 1)).toEqual({
        x: painted.x * zoom,
        y: painted.y * zoom,
        width: painted.w * zoom,
        height: painted.h * zoom,
      });
      expect(cell(2, 1)!.width).toBeGreaterThan(cell(2, 2)!.width * 1.5);
      expect(cell(3, 1)).toBeNull();
      expect(cell(4, 1)!.y).toBeCloseTo(cell(2, 1)!.y + cell(2, 1)!.height, 5);
      expect(cell(4, 1)!.height).toBeCloseTo(((40 * 4) / 3) * zoom, 1);
      const merged = geometry()!.getRangeRect({
        sheetId: 'sheet:0',
        range: { top: 5, left: 1, bottom: 6, right: 2 },
      })!;
      expect(merged).toEqual({
        x: cell(5, 1)!.x,
        y: cell(5, 1)!.y,
        width: cell(5, 1)!.width + cell(5, 2)!.width,
        height: cell(5, 1)!.height + cell(6, 1)!.height,
      });
      expect(cell(5, 1)!.width).toBeLessThan(merged.width);
    }
  });
  editorTest('point queries answer the editor hit test across zoom, scale and scroll', async () => {
    const contexts: XlsxPluginContext<null>[] = [];
    const plugins = [
      defineXlsxPlugin<null>({
        id: 'acme.point',
        createState: () => null,
        onEvent(context) {
          contexts.push(context);
        },
      }),
    ];
    const { api, ready, view, rerender } = await mount({ plugins, file: charted });
    const geometry = () => last(contexts)?.geometry ?? null;
    await until(() => geometry()?.layout.zoom === 1);
    const canvas = view.container.querySelector('canvas')!;
    const place = (scale: number) => {
      canvas.getBoundingClientRect = () =>
        new DOMRect(40, 60, VIEWPORT.width * scale, VIEWPORT.height * scale);
    };
    const query = (clientX: number, clientY: number) => {
      const current = geometry()!;
      const editor = api().getPositionAtPoint(clientX, clientY);
      const position = current.getPositionAtPoint!(clientX, clientY);
      expect(position).toEqual(
        editor && {
          ...editor,
          sheetId: 'sheet:0',
          version: current.layout.version,
          layoutId: current.layout.id,
        }
      );
      return position;
    };
    const probe = (zoom: number, scale: number) => {
      const grid = api().handle.displayList(geometry()!.layout.viewport).grid!;
      const row = grid.rowIndices?.[3] ?? grid.startRow + 3;
      const col = grid.colIndices?.[0] ?? grid.startCol;
      const rect = cellRect(grid, row, col)!;
      const at = query(
        40 + (rect.x + rect.w / 2) * zoom * scale,
        60 + (rect.y + rect.h / 2) * zoom * scale
      );
      expect(at).toMatchObject({ sheet: 0, row, col });
      return at!;
    };

    place(1);
    const top = probe(1, 1);
    const [chart] = api().handle.displayList(geometry()!.layout.viewport).charts!;
    expect(query(40 + chart.clip.x + chart.clip.w / 2, 60 + chart.clip.y + chart.clip.h / 2)).toBeNull();
    expect(query(39, 70)).toBeNull();
    expect(query(Number.NaN, 70)).toBeNull();
    expect(query(70, Number.POSITIVE_INFINITY)).toBeNull();
    expect(query(40 + VIEWPORT.width, 70)).toBeNull();

    const surface = view.getByTestId('xlsx-scroll');
    surface.scrollTop = 200;
    fireEvent.scroll(surface);
    await until(() => geometry()?.layout.viewport.y === 200);
    const scrolled = probe(1, 1);
    expect(scrolled.row).toBeGreaterThan(top.row);
    expect(scrolled.layoutId).not.toBe(top.layoutId);

    for (const zoom of [1, 2]) {
      if (zoom !== 1) {
        await act(async () => {
          await api().commands.execute('zoom', { scale: zoom });
        });
        await until(() => geometry()?.layout.zoom === zoom);
      }
      for (const scale of [1, 0.75, 1.5]) {
        place(scale);
        probe(zoom, scale);
      }
    }

    place(1);
    const retained = geometry()!;
    const stale = api();
    const grid = stale.handle.displayList(retained.layout.viewport).grid!;
    const rect = cellRect(grid, grid.rowIndices?.[1] ?? grid.startRow + 1, 0)!;
    const point = [40 + (rect.x + rect.w / 2) * 2, 60 + (rect.y + rect.h / 2) * 2] as const;
    expect(retained.getPositionAtPoint!(...point)).not.toBeNull();
    stale.handle.editCell(0, 0, 0, 'Direct');
    expect(retained.getPositionAtPoint!(...point)).toBeNull();
    await until(() => geometry()?.layout.version === stale.handle.version());
    expect(query(...point)).not.toBeNull();

    const painted = geometry()!;
    rerender({ plugins, file: fixture.slice() });
    await until(() => ready.length > 1);
    expect(stale.getPositionAtPoint(...point)).toBeNull();
    expect(painted.getPositionAtPoint!(...point)).toBeNull();
    await until(() => geometry() !== null && geometry()!.layout.id !== painted.layout.id);
    place(1);
    expect(query(...point)).not.toBeNull();
  });
  editorTest('superseded contexts answer no geometry queries', async () => {
    const contexts: XlsxPluginContext<null>[] = [];
    const plugin = (revision: number) =>
      defineXlsxPlugin<null>({
        id: 'acme.point',
        revision,
        createState: () => null,
        onEvent(context) {
          contexts.push(context);
        },
      });
    const { api, view, rerender } = await mount({ plugins: [plugin(1)], file: charted });
    await until(() => last(contexts)?.geometry?.layout.zoom === 1);
    const canvas = view.container.querySelector('canvas')!;
    canvas.getBoundingClientRect = () => new DOMRect(40, 60, VIEWPORT.width, VIEWPORT.height);
    const retained = last(contexts);
    const geometry = retained.geometry!;
    const grid = api().handle.displayList(geometry.layout.viewport).grid!;
    const row = grid.rowIndices?.[3] ?? grid.startRow + 3;
    const col = grid.colIndices?.[0] ?? grid.startCol;
    const rect = cellRect(grid, row, col)!;
    const point = [40 + rect.x + rect.w / 2, 60 + rect.y + rect.h / 2] as const;
    const target = { sheetId: 'sheet:0', row, col };
    const range = { sheetId: 'sheet:0', range: { top: row, left: col, bottom: row, right: col } };
    expect(geometry.getPositionAtPoint!(...point)).toMatchObject({ row, col });
    expect(geometry.getCellRect(target)).not.toBeNull();
    expect(geometry.getRangeRect(range)).not.toBeNull();

    const duringCleanup: unknown[] = [];
    retained.onCleanup(() => {
      duringCleanup.push([geometry.getPositionAtPoint!(...point), geometry.getCellRect(target)]);
    });
    rerender({ plugins: [plugin(2)], file: charted });
    await until(() => retained.lifetimeSignal.aborted && duringCleanup.length === 1);
    expect(duringCleanup).toEqual([[null, null]]);
    expect(geometry.getPositionAtPoint!(...point)).toBeNull();
    expect(geometry.getCellRect(target)).toBeNull();
    expect(geometry.getRangeRect(range)).toBeNull();
    await until(() => last(contexts) !== retained && last(contexts).geometry !== null);
    expect(last(contexts).geometry!.getPositionAtPoint!(...point)).toMatchObject({ row, col });
  });
});

test('selection changes emit exactly one selection-settle after the quiet window', async () => {
  const plugin = recorder('settle');
  const mounted = await mount({ plugins: [plugin.plugin] });
  await settle(400);
  plugin.events.length = 0;
  await act(async () => { mounted.api().selectCells(0, {
    anchor: { row: 0, col: 0 }, focus: { row: 2, col: 2 },
  }); });
  expect(plugin.events.filter((event) => event.type === 'selection-settle')).toEqual([]);
  await settle(400);
  expect(plugin.events.filter((event) => event.type === 'selection-settle')).toMatchObject([
    { source: 'keyboard', selection: { cells: { focus: { row: 2, col: 2 } } } },
  ]);
  expect(plugin.events.filter((event) => event.type === 'selection-settle')).toHaveLength(1);
  expect(last(plugin.contexts).snapshot.selectionSettled).toBe(true);
  await settle(400);
  expect(plugin.events.filter((event) => event.type === 'selection-settle')).toHaveLength(1);
});

test('plugins receive the resolved locale and one event when it changes', async () => {
  const contexts: XlsxPluginContext<null>[] = [];
  const events: XlsxPluginEvent[] = [];
  const plugin = defineXlsxPlugin({ id: 'locale', createState: () => null,
    onEvent(context, event) { contexts.push(context); events.push(event); } });
  const { rerender } = await mount({ plugins: [plugin], i18n: { _lang: 'de' } });
  await until(() => events.some((event) => event.type === 'load'));
  expect(contexts[0]!.snapshot.locale).toBe('de');
  expect(events.filter((event) => event.type === 'locale-change')).toEqual([]);
  rerender({ plugins: [plugin], i18n: { _lang: 'fr' } });
  await until(() => events.some((event) => event.type === 'locale-change'));
  expect(events.filter((event) => event.type === 'locale-change')).toEqual([
    { type: 'locale-change', generation: last(contexts).snapshot.generation, locale: 'fr' },
  ]);
  expect(last(contexts).snapshot.locale).toBe('fr');
  rerender({ plugins: [plugin], i18n: { _lang: 'fr' } });
  await settle();
  expect(events.filter((event) => event.type === 'locale-change')).toHaveLength(1);
});

test('plugin locales are canonical and equivalent tags do not notify twice', async () => {
  const contexts: XlsxPluginContext<null>[] = [];
  const events: XlsxPluginEvent[] = [];
  const plugin = defineXlsxPlugin({ id: 'canonical-locale', createState: () => null,
    onEvent(context, event) { contexts.push(context); events.push(event); } });
  const { rerender } = await mount({ plugins: [plugin], i18n: { _lang: 'DE-de' } });
  await until(() => events.some((event) => event.type === 'load'));
  expect(contexts[0]!.snapshot.locale).toBe('de-DE');
  rerender({ plugins: [plugin], i18n: { _lang: 'de-DE' } });
  await settle();
  expect(events.filter((event) => event.type === 'locale-change')).toEqual([]);
  rerender({ plugins: [plugin], i18n: { _lang: 'invalid_tag' } });
  await until(() => events.some((event) => event.type === 'locale-change'));
  expect(events.filter((event) => event.type === 'locale-change')).toEqual([
    { type: 'locale-change', generation: last(contexts).snapshot.generation, locale: 'en' },
  ]);
  expect(last(contexts).snapshot.locale).toBe('en');
});


async function xlsxMatrix(engine: 'XI' | 'XP', file = fixture, controlledClock = false) {
  const collaboration = {};
  const clock = (controlledClock ? selectionClock() : selectionWindow()) as
    ReturnType<typeof selectionClock> | ReturnType<typeof selectionWindow>;
  const restoreClock = () => { if ('restore' in clock) clock.restore(); };
  const events: XlsxPluginEvent[] = [];
  const anchors: Array<XlsxAnchorGeometryResult | null> = [];
  const settledAt: number[] = [];
  let latest: XlsxPluginContext<null> | undefined;
  let binding: ReturnType<typeof useXlsxPluginHost> | undefined;
  let overrideSelection: XlsxPluginSelection | undefined;
  const originalBinding = xlsxBindings.useXlsxPluginHost;
  const capture = spyOn(xlsxBindings, 'useXlsxPluginHost').mockImplementation((options) => {
    binding = originalBinding(overrideSelection === undefined ? options : { ...options, selection: overrideSelection });
    return binding;
  });
  const plugin = defineXlsxPlugin({ id: 'matrix', createState: () => null,
    initialize(context) { latest = context; },
    onEvent(context, event) {
      latest = context; events.push(event);
      if (event.type === 'selection-settle') {
        settledAt.push(Date.now());
        anchors.push(context.geometry?.getAnchorGeometry({ kind: 'selection' }) ?? null);
      }
    } });
  const peer = engine === 'XP' ? pluginWorker() : null;
  if (peer && file === charted) {
    const workbook = openWorkbook(charted.slice());
    try { peer.charts.push(...(workbook.displayList({ x: 0, y: 0, ...VIEWPORT }).charts ?? [])); }
    finally { workbook.dispose(); }
  }
  const frames = new Map<number, FrameRequestCallback>();
  let sequence = 0;
  const raf = globalThis.requestAnimationFrame;
  const caf = globalThis.cancelAnimationFrame;
  const windowRaf = window.requestAnimationFrame;
  const windowCaf = window.cancelAnimationFrame;
  let mounted: Awaited<ReturnType<typeof mount>> | undefined;
  let workerView: Awaited<ReturnType<ReturnType<typeof pluginWorker>['mount']>> | undefined;
  try {
    if (peer) {
      workerView = await peer.mount({ plugins: [plugin] });
      await peer.paint();
    } else {
      mounted = await mount({ plugins: [plugin], file, collaboration });
      await until(() => latest?.geometry !== null && latest?.geometry !== undefined);
      globalThis.requestAnimationFrame = window.requestAnimationFrame = callback => { frames.set(++sequence, callback); return sequence; };
      globalThis.cancelAnimationFrame = window.cancelAnimationFrame = id => { frames.delete(id); };
    }
    await act(async () => { await clock.tick(350); });
    await act(async () => {});
    const view = workerView ?? mounted!.view;
    const context = () => binding!.host.activations()[0]!.context as XlsxPluginContext<null>;
    const reset = () => { events.length = 0; anchors.length = 0; settledAt.length = 0; };
    const quiet = async (ms = 350) => {
      await act(async () => { await clock.tick(ms); });
      await act(async () => {});
    };
    const paint = async () => {
      if (peer) await peer.paint();
      else await act(async () => { const pending = [...frames.values()]; frames.clear(); for (const callback of pending) callback(0); });
      await act(async () => {});
    };
    const select = async (row: number, col = 0) => {
      if (peer) {
        const nextSequence = peer.sent.length + 1;
        const selecting = context().navigation.selectCells({ sheetId: 'sheet:0', selection: selectionAt({ row, col }) },
          { expectVersion: context().snapshot.version, focus: false });
        const command = await peer.dispatched(nextSequence);
        await act(async () => { peer.ack(command); await selecting; });
      } else await act(async () => { mounted!.api().selectCells(0, selectionAt({ row, col })); });
      await act(async () => {});
    };
    reset();
    return { plugin, events, anchors, settledAt, view, clock, context, quiet, paint, select, reset, peer,
      binding: () => binding!, api: () => mounted!.api(), pendingPaints: () => peer?.pendingPaints() ?? frames.size,
      rerender(plugins = [plugin], file?: Uint8Array) {
        if (workerView) workerView.rerender({ plugins, ...(file ? { file } : {}) });
        else mounted!.rerender({ plugins, collaboration, ...(file ? { file } : {}) });
      },
      clearSelection() { overrideSelection = null; this.rerender(); },
      async selectOffscreen(row: number, col: number) {
        if (peer) await act(async () => { peer.publishSelection(row, col); });
        else await select(row, col);
      },
      async schedulePaint() {
        await act(async () => {
          if (peer) peer.push('v2');
          else await mounted!.api().applyEdits(setCell(mounted!.api().handle.version(), 'A1', 'paint revision'));
          const scroll = view.getByTestId('xlsx-scroll');
          scroll.scrollTop += 24; fireEvent.scroll(scroll);
        });
      },
      dispose() {
        cleanup(); capture.mockRestore(); peer?.restore();
        if (!peer) {
          globalThis.requestAnimationFrame = raf; globalThis.cancelAnimationFrame = caf;
          window.requestAnimationFrame = windowRaf; window.cancelAnimationFrame = windowCaf;
        }
        restoreClock();
      },
    };
  } catch (error) {
    cleanup(); capture.mockRestore(); peer?.restore();
    if (!peer) {
      globalThis.requestAnimationFrame = raf; globalThis.cancelAnimationFrame = caf;
      window.requestAnimationFrame = windowRaf; window.cancelAnimationFrame = windowCaf;
    }
    restoreClock();
    throw error;
  }
}

for (const engine of ['XI', 'XP'] as const) describe(`selection matrix ${engine}`, () => {
  editorTest('T19: settle follows the pending paint and the anchor answers ok at settle time', async () => {
    const h = await xlsxMatrix(engine, fixture, true);
    try {
      await h.select(2, 1);
      await h.schedulePaint();
      expect(h.pendingPaints()).toBeGreaterThan(0);
      await h.quiet();
      expect(h.events.filter(event => event.type === 'selection-settle')).toHaveLength(0);
      expect(h.context().snapshot.selectionSettled).toBe(false);
      await h.paint();
      await until(() => h.context().snapshot.selectionSettled);
      expect(h.events.filter(event => event.type === 'selection-settle')).toHaveLength(1);
      expect(h.anchors).toMatchObject([{ ok: true }]);
      expect(h.context().snapshot.selectionSettled).toBe(true);
      await h.quiet(700);
      expect(h.anchors).toHaveLength(1);
    } finally { h.dispose(); }
  });

  editorTest('T19b: an offscreen selection settles and its anchor is layout-unavailable', async () => {
    const h = await xlsxMatrix(engine);
    try {
      await h.selectOffscreen(1000, 1);
      await h.paint();
      await h.quiet();
      expect(h.anchors).toMatchObject([{ ok: false, failure: { code: 'layout-unavailable' } }]);
      expect(h.context().snapshot.selectionSettled).toBe(true);
      const result = await h.context().geometry!.readAnchorGeometries([{ kind: 'selection' }]);
      expect(result).toMatchObject([{ ok: false, failure: { code: 'layout-unavailable' } }]);
      expect(JSON.stringify(result)).not.toContain('pending');
    } finally { h.dispose(); }
  });

  editorTest('T19c: a sheet that never paints settles after the bounded wait', async () => {
    const h = await xlsxMatrix(engine);
    try {
      await h.select(2, 1);
      await h.schedulePaint();
      expect(h.pendingPaints()).toBeGreaterThan(0);
      await h.quiet();
      expect(h.anchors).toEqual([]);
      await act(async () => { await h.clock.expire(() => h.anchors.length > 0); });
      await act(async () => {});
      expect(h.pendingPaints()).toBeGreaterThan(0);
      expect(h.anchors).toHaveLength(1);
      expect(h.context().snapshot.selectionSettled).toBe(true);
      await h.paint();
      await h.quiet(700);
      expect(h.anchors).toHaveLength(1);
    } finally { h.dispose(); }
  });

  editorTest('T7: reload drops a pending settle and refuses retained geometry', async () => {
    const h = await xlsxMatrix(engine);
    try {
      await h.select(1, 1);
      const retained = h.context();
      const generation = retained.snapshot.generation;
      h.reset();
      h.rerender([h.plugin], fixture.slice());
      await act(async () => {});
      await h.paint();
      await h.quiet(700);
      expect(h.binding().host.generation()).not.toBe(generation);
      expect(h.events.filter(event => event.type === 'selection-settle' && event.generation === generation)).toEqual([]);
      expect(retained.geometry!.getAnchorGeometry({ kind: 'selection' }))
        .toMatchObject({ ok: false, failure: { code: 'layout-unavailable' } });
    } finally { h.dispose(); }
  });

  editorTest('T17: clearing the selection settles once with missing-target', async () => {
    const h = await xlsxMatrix(engine);
    try {
      await h.select(1, 1);
      await h.paint();
      await h.quiet();
      h.reset();
      await act(async () => { h.clearSelection(); });
      await h.quiet();
      expect(h.anchors).toMatchObject([{ ok: false, failure: { code: 'missing-target' } }]);
      expect(h.context().snapshot.selection).toBeNull();
      expect(await h.context().geometry!.readAnchorGeometries([{ kind: 'selection' }]))
        .toMatchObject([{ ok: false, failure: { code: 'missing-target' } }]);
      await h.quiet(700);
      expect(h.anchors).toHaveLength(1);
    } finally { h.dispose(); }
  });

  editorTest('T20: chart selection settles once with missing-target', async () => {
    const h = await xlsxMatrix(engine, charted);
    const workbook = openWorkbook(charted.slice());
    try {
      const chart = workbook.displayList({ x: 0, y: 0, ...VIEWPORT }).charts![0]!;
      const point = { button: 0, clientX: chart.clip.x + chart.clip.w / 2, clientY: chart.clip.y + chart.clip.h / 2 };
      await act(async () => {
        fireEvent.mouseDown(h.view.getByTestId('xlsx-scroll'), point);
        fireEvent.mouseUp(window, point);
      });
      expect(h.context().snapshot.selection?.chartId).toBe(chart.id);
      await h.paint(); await h.quiet();
      expect(h.anchors).toMatchObject([{ ok: false, failure: { code: 'missing-target' } }]);
      expect(await h.context().geometry!.readAnchorGeometries([{ kind: 'selection' }]))
        .toMatchObject([{ ok: false, failure: { code: 'missing-target' } }]);
      await h.quiet(700);
      expect(h.anchors).toHaveLength(1);
    } finally { workbook.dispose(); h.dispose(); }
  });

  editorTest('T21: cell-editor caret moves do not settle', async () => {
    const h = await xlsxMatrix(engine);
    try {
      await h.select(1, 1);
      await h.paint();
      await h.quiet();
      const before = h.context().snapshot.selection;
      await act(async () => { fireEvent.keyDown(h.view.getByTestId('xlsx-scroll'), { key: 'F2' }); });
      await act(async () => {});
      const editor = h.view.getByTestId('xlsx-cell-editor') as HTMLTextAreaElement;
      expect(editor).toBeTruthy();
      h.reset();
      for (const key of ['Home', 'ArrowRight', 'ArrowLeft', 'End']) await act(async () => {
        editor.focus(); fireEvent.keyDown(editor, { key }); fireEvent.select(editor);
      });
      await h.quiet(700);
      expect(h.anchors).toEqual([]);
      expect(h.context().snapshot.selection).toEqual(before);
      expect(h.context().geometry!.getAnchorGeometry({ kind: 'selection' })).toMatchObject({ ok: true });
    } finally { h.dispose(); }
  });

  if (engine === 'XI') editorTest('T4: a remote edit under an unmoved cell selection neither unsettles nor settles', async () => {
    const h = await xlsxMatrix(engine);
    const replica = openWorkbook(fixture, { collaborative: true, clientId: 7172 });
    try {
      await h.select(1, 1); await h.paint(); await h.quiet(); h.reset();
      const states: boolean[] = [];
      const stop = h.binding().host.subscribe(() => states.push(h.context().snapshot.selectionSettled));
      try {
        replica.applyUpdate(h.api().handle.encodeStateAsUpdate());
        replica.editCell(0, 10, 5, 'remote');
        await act(async () => { h.api().handle.applyUpdate(replica.encodeStateAsUpdate(h.api().handle.encodeStateVector())); });
        await h.paint(); await h.quiet();
        expect(h.events.some(event => event.type === 'document-change')).toBe(true);
        expect(states).not.toContain(false);
        expect(h.anchors).toEqual([]);
      } finally { stop(); }
    } finally { replica.dispose(); h.dispose(); }
  });

  if (engine === 'XI') editorTest('T5: undo preserves the current cell selection without unsettling or settling', async () => {
    const h = await xlsxMatrix(engine, fixture, true);
    try {
      await h.select(1, 1); await h.paint(); await h.quiet();
      const beforeInput = input(h.api(), 1, 1);
      await act(async () => { await h.api().applyEdits(setCell(h.api().handle.version(), 'B2', 'changed')); });
      expect(input(h.api(), 1, 1)).toBe('changed');
      await h.select(2, 1); await h.paint(); await h.quiet(); h.reset();
      const beforeSelection = h.context().snapshot.selection;
      expect(beforeSelection?.cells?.focus).toEqual({ row: 2, col: 1 });
      const states: boolean[] = [];
      const stop = h.binding().host.subscribe(() => states.push(h.context().snapshot.selectionSettled));
      try {
        await act(async () => { expect(await h.api().commands.execute('undo', null)).toMatchObject({ ok: true, status: 'executed' }); });
        await h.paint(); await h.quiet();
        expect(input(h.api(), 1, 1)).toBe(beforeInput);
        expect(h.events.some(event => event.type === 'document-change')).toBe(true);
        expect(h.context().snapshot.selection).toEqual(beforeSelection);
        expect(h.context().snapshot.selectionSettled).toBe(true);
        expect(states).not.toContain(false);
        expect(h.events.filter(event => event.type === 'selection-settle')).toEqual([]);
        expect(h.anchors).toHaveLength(0);
        expect(h.context().geometry!.getAnchorGeometry({ kind: 'selection' })).toMatchObject({ ok: true });
        await h.quiet(700);
        expect(h.events.filter(event => event.type === 'selection-settle')).toEqual([]);
        expect(h.anchors).toHaveLength(0);
        expect(h.context().snapshot.selection).toEqual(beforeSelection);
        expect(states).not.toContain(false);
      } finally { stop(); }
    } finally { h.dispose(); }
  });

  if (engine === 'XI') editorTest('T6: focus change neither cancels nor restarts a pending settle', async () => {
    const h = await xlsxMatrix(engine, fixture, true);
    try {
      const selectedAt = Date.now();
      await h.select(1, 1); await h.paint(); await h.quiet(200);
      await act(async () => { const root = h.view.getByTestId('xlsx-scroll'); root.focus(); root.blur(); });
      expect(h.anchors).toEqual([]);
      await h.quiet(149);
      expect(h.anchors).toEqual([]);
      await h.quiet(1);
      await h.paint();
      await until(() => h.anchors.length > 0);
      expect(h.anchors).toHaveLength(1);
      expect(h.settledAt[0]! - selectedAt).toBe(350);
      await h.quiet(700);
      expect(h.anchors).toHaveLength(1);
      expect(h.events.some(event => event.type === 'focus-change')).toBe(true);
    } finally { h.dispose(); }
  });

  if (engine === 'XI') editorTest('T8: removing one of two plugins keeps the other pending settle; reattach does not replay', async () => {
    const h = await xlsxMatrix(engine, fixture, true);
    const events: XlsxPluginEvent[] = [];
    const other = defineXlsxPlugin({ id: 'other', createState: () => null, onEvent(_context, event) { events.push(event); } });
    try {
      await act(async () => { h.rerender([h.plugin, other]); });
      await h.select(1, 1); await h.paint(); await h.quiet(200);
      await act(async () => { h.rerender([other]); });
      await h.quiet(150);
      await h.paint();
      await until(() => events.some(event => event.type === 'selection-settle'));
      expect(h.anchors).toEqual([]);
      expect(events.filter(event => event.type === 'selection-settle')).toHaveLength(1);
      await act(async () => { h.rerender([h.plugin, other]); });
      await h.quiet(700);
      expect(h.anchors).toEqual([]);
      expect(events.filter(event => event.type === 'selection-settle')).toHaveLength(1);
    } finally { h.dispose(); }
  });

  if (engine === 'XI') editorTest('T23: continuous typing longer than the window settles once after the last key', async () => {
    const h = await xlsxMatrix(engine, fixture, true);
    try {
      await h.select(0); await h.paint(); await h.quiet(); h.reset();
      let lastKeyAt = 0;
      for (let index = 1; index <= 8; index++) {
        await act(async () => { lastKeyAt = Date.now(); fireEvent.keyDown(h.view.getByTestId('xlsx-scroll'), { key: 'x' }); });
        await act(async () => {
          const editor = h.view.getByTestId('xlsx-cell-editor');
          fireEvent.change(editor, { target: { value: `typed ${index}` } });
          fireEvent.keyDown(editor, { key: 'Enter' });
        });
        await h.paint(); await h.quiet(100);
        expect(h.anchors).toEqual([]);
      }
      expect(h.anchors).toEqual([]);
      await h.quiet(249);
      expect(h.anchors).toEqual([]);
      await h.quiet(1);
      await h.paint();
      await until(() => h.anchors.length > 0);
      expect(h.anchors).toHaveLength(1);
      expect(h.settledAt[0]! - lastKeyAt).toBeGreaterThanOrEqual(350);
    } finally { h.dispose(); }
  });
});
